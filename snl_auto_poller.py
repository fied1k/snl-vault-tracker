#!/usr/bin/env python3
"""
SNL Vault Smart Auto-Poller & Capture Scheduler
------------------------------------------------
Predicts broadcast windows for any incomplete SNL Vault volume (missing
description, runtime, or air date) by walking the 71-volume sequential rotation
from a live anchor, then polls the "On Now / Up Next" guide slots during the
exact transition windows.

Supports Plex US XMLTV EPG, Open-EPG XMLTV, and Sling Freestream / DIRECTV HTML
guide snippets. Every capture records the observed air start so the schedule can
be recalibrated on the next run.

Usage examples:
  1. Preview the predicted capture schedule:
     python3 snl_auto_poller.py --plan \
       --catalog snl_vault_catalog-v6.xlsx \
       --anchor-vol 40 --anchor-start "2026-12-16 22:00"

  2. Run the sleep-and-poll loop (auto-update + calibration output):
     python3 snl_auto_poller.py --watch \
       --catalog snl_vault_catalog-v6.xlsx \
       --anchor-vol 40 --anchor-start "2026-12-16 22:00" \
       --auto-update --calibration-out calibration.json

  3. Auto-detect the live anchor from XMLTV and watch:
     python3 snl_auto_poller.py --watch --auto-anchor \
       --catalog snl_vault_catalog-v6.xlsx --auto-update
"""

from __future__ import annotations

import argparse
import dataclasses
import datetime
import html
import os
import re
import subprocess
import sys
import time
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET

import snl_core as core

PLEX_XML_URL = "https://raw.githubusercontent.com/matthuisman/i.mjh.nz/master/Plex/us.xml"
OPEN_EPG_URL = os.environ.get(
    "OPEN_EPG_URL", "https://www.open-epg.com/generate/TzTHHwFWbQ.xml"
)
SLING_CHANNEL_URL = "https://watch.sling.com/1/channel/6dc29d6b54a24e3594a68443f7285092/browse"
DIRECTV_CHANNEL_URL = (
    "https://www.directv.com/guide/channels/"
    "SNL-Vault-HD-ch4310-1354ac42-cf21-4578-82df-9e35c0657718"
)

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)

VOLUME_RE = re.compile(r"Vol(?:ume)?\.?\s*(\d+)", re.IGNORECASE)
DESC_RE = re.compile(
    r"SNL\s+Vault:\s*Volume\s+(\d+)(?:[^<]{0,200}?\"description\"\s*:\s*\"([^\"]{10,300})\")?",
    re.IGNORECASE,
)
NETWORK_ERRORS = (urllib.error.URLError, ET.ParseError, TimeoutError)


@dataclasses.dataclass(frozen=True)
class GuideEntry:
    """A single guide listing with its observed air window."""

    vol: int
    title: str
    desc: str
    start: datetime.datetime | None
    stop: datetime.datetime | None
    runtime_min: int | None
    source: str


@dataclasses.dataclass(frozen=True)
class Window:
    """A predicted polling window for one target volume."""

    target_vol: int
    predecessor_vol: int
    target_start: datetime.datetime
    target_end: datetime.datetime
    duration_min: float
    is_estimated_rt: bool
    unknown_prior_rts: int
    poll_start: datetime.datetime
    poll_end: datetime.datetime


def compute_capture_windows(
    anchor_vol: int,
    anchor_start: datetime.datetime,
    runtimes: dict[int, int | None],
    targets: list[int],
    avg_runtime: float,
    lead_minutes: int = 6,
    trail_minutes: int = 10,
) -> list[Window]:
    """Walk the rotation from the anchor and compute a polling window per target."""
    windows: list[Window] = []
    cur_vol = anchor_vol
    cur_time = anchor_start
    unknown_in_path = 0
    target_set = set(targets)

    for _ in range(core.VOLUME_COUNT):
        rt = runtimes.get(cur_vol)
        dur_min = rt if rt is not None else avg_runtime
        end_time = cur_time + datetime.timedelta(minutes=dur_min)

        if cur_vol in target_set:
            windows.append(
                Window(
                    target_vol=cur_vol,
                    predecessor_vol=core.prev_vol(cur_vol),
                    target_start=cur_time,
                    target_end=end_time,
                    duration_min=dur_min,
                    is_estimated_rt=rt is None,
                    unknown_prior_rts=unknown_in_path,
                    poll_start=cur_time - datetime.timedelta(minutes=lead_minutes),
                    poll_end=cur_time + datetime.timedelta(minutes=trail_minutes),
                )
            )

        if rt is None:
            unknown_in_path += 1
        cur_time = end_time
        cur_vol = core.next_vol(cur_vol)

    windows.sort(key=lambda w: w.poll_start)
    return windows


def fetch_url(url: str, timeout: int = 20) -> str:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8", errors="replace")


def _parse_xmltv_time(ts: str) -> datetime.datetime | None:
    """Parse an XMLTV timestamp ('20261217060000 +0000') to a naive UTC datetime."""
    m = re.match(r"(\d{14})\s*([+-]\d{4})?", ts.strip())
    if not m:
        return None
    dt = datetime.datetime.strptime(m.group(1), "%Y%m%d%H%M%S")
    if m.group(2):
        sign = 1 if m.group(2)[0] == "+" else -1
        hh, mm = int(m.group(2)[1:3]), int(m.group(2)[3:5])
        offset = datetime.timezone(datetime.timedelta(hours=sign * hh, minutes=sign * mm))
        dt = dt.replace(tzinfo=offset).astimezone(datetime.timezone.utc).replace(tzinfo=None)
    return dt


def parse_xmltv(xml_text: str, source_name: str) -> list[GuideEntry]:
    """Extract SNL Vault programme entries from an XMLTV feed."""
    root = ET.fromstring(xml_text)
    snl_channel_ids = {
        ch.get("id")
        for ch in root.findall("channel")
        if any("snl vault" in (dn.text or "").lower() for dn in ch.findall("display-name"))
    }

    entries: list[GuideEntry] = []
    for prog in root.findall("programme"):
        ch_id = prog.get("channel")
        title = (prog.findtext("title") or "").strip()
        sub_title = (prog.findtext("sub-title") or "").strip()
        desc = (prog.findtext("desc") or "").strip()

        if snl_channel_ids and ch_id not in snl_channel_ids:
            if "snl vault" not in f"{title} {sub_title}".lower():
                continue

        combined = f"{title} {sub_title}".strip()
        m = VOLUME_RE.search(combined)
        if not m:
            continue

        start = _parse_xmltv_time(prog.get("start", ""))
        stop = _parse_xmltv_time(prog.get("stop", ""))
        runtime = round((stop - start).total_seconds() / 60) if start and stop else None
        entries.append(
            GuideEntry(int(m.group(1)), combined, desc, start, stop, runtime, source_name)
        )
    return entries


def parse_html_guide(html_text: str, source_name: str) -> list[GuideEntry]:
    """Best-effort extraction from server-rendered Sling / DIRECTV guide pages."""
    clean = html.unescape(html_text)
    entries: list[GuideEntry] = []
    for m in DESC_RE.finditer(clean):
        desc = (m.group(2) or "").strip()
        if desc and "not published" not in desc.lower():
            entries.append(
                GuideEntry(int(m.group(1)), "", desc, None, None, None, source_name)
            )
    return entries


def detect_anchor(open_epg_url: str) -> tuple[int, datetime.datetime]:
    """Find the currently airing volume from the XMLTV feeds."""
    feeds = [("Plex XML EPG", PLEX_XML_URL)]
    if open_epg_url:
        feeds.append(("Open-EPG XMLTV", open_epg_url))

    now = datetime.datetime.now()
    fallback: list[GuideEntry] = []
    for label, url in feeds:
        try:
            print(f"Fetching {label} from {url} ...")
            entries = parse_xmltv(fetch_url(url), source_name=label)
        except NETWORK_ERRORS as exc:
            print(f"  [WARN] {label} anchor lookup failed: {exc}")
            continue

        for e in entries:
            if e.start and e.stop and e.start <= now <= e.stop:
                print(
                    f"Auto-detected live anchor ({label}): Vol. {e.vol} "
                    f"(started {e.start.strftime('%Y-%m-%d %H:%M')})"
                )
                return e.vol, e.start
        if entries and not fallback:
            fallback = [e for e in entries if e.start is not None]

    if fallback:
        first = min(fallback, key=lambda e: e.start)
        print(
            f"Using earliest EPG slot as anchor ({first.source}): Vol. {first.vol} "
            f"(starts {first.start.strftime('%Y-%m-%d %H:%M')})"
        )
        return first.vol, first.start

    raise RuntimeError("No SNL Vault entries found in Plex or Open-EPG XMLTV feeds.")


def _entry_to_capture(entry: GuideEntry) -> core.Capture:
    return core.Capture(
        vol=entry.vol,
        description=entry.desc,
        source=entry.source,
        runtime_min=entry.runtime_min,
        air_start=entry.start,
    )


def poll_once_for_targets(
    target_vols: set[int], captures_dir: str, open_epg_url: str
) -> dict[int, core.Capture]:
    """Poll every source once.

    Saves a fresh capture for each targeted volume and, independently, records
    whichever slot is airing right now so the calibration anchor stays current
    even when no volumes are incomplete.
    """
    found: dict[int, core.Capture] = {}
    live: core.Capture | None = None
    now = datetime.datetime.now()

    feeds = [("Plex XML EPG", PLEX_XML_URL)]
    if open_epg_url:
        feeds.append(("Open-EPG XMLTV", open_epg_url))
    for label, url in feeds:
        try:
            entries = parse_xmltv(fetch_url(url), source_name=label)
        except NETWORK_ERRORS as exc:
            print(f"  [WARN] {label} poll failed: {exc}")
            continue
        for entry in entries:
            cap = _entry_to_capture(entry)
            if live is None and entry.start and entry.stop and entry.start <= now <= entry.stop:
                live = cap
            if entry.vol in target_vols and entry.vol not in found and cap.has_content:
                found[entry.vol] = cap

    for url, name in (
        (SLING_CHANNEL_URL, "Sling Freestream"),
        (DIRECTV_CHANNEL_URL, "DIRECTV Guide"),
    ):
        try:
            entries = parse_html_guide(fetch_url(url), name)
        except NETWORK_ERRORS as exc:
            print(f"  [WARN] {name} poll failed: {exc}")
            continue
        for entry in entries:
            cap = _entry_to_capture(entry)
            if entry.vol in target_vols and entry.vol not in found and cap.has_content:
                found[entry.vol] = cap

    for vol, cap in found.items():
        path = core.write_capture(captures_dir, cap)
        print(f"  [SAVED] {path}")

    if live is not None:
        path = core.write_capture(captures_dir, live)
        print(f"  [LIVE] Vol. {live.vol} @ {live.air_start.strftime('%Y-%m-%d %H:%M')} -> {path}")

    return found


def print_schedule(windows: list[Window], targets: list[int]) -> None:
    print("\n=== SNL Vault Targeted Capture Schedule ===")
    print(f"Target incomplete volumes: {targets}\n")
    for w in windows:
        rt_note = f"{w.duration_min:.0f}m" + (" (est.)" if w.is_estimated_rt else "")
        drift = f" [±{w.unknown_prior_rts * 5}m drift]" if w.unknown_prior_rts else ""
        print(
            f"  Vol. {w.target_vol:>2} (watch as Vol. {w.predecessor_vol:>2} finishes) | "
            f"Airs: {w.target_start.strftime('%Y-%m-%d %H:%M')} - "
            f"{w.target_end.strftime('%H:%M')} ({rt_note}) | "
            f"Poll Window: {w.poll_start.strftime('%H:%M')} -> "
            f"{w.poll_end.strftime('%H:%M')}{drift}"
        )
    print()


def _run_updater(args: argparse.Namespace) -> None:
    if not os.path.isfile(args.updater):
        return
    subprocess.run(
        [
            sys.executable,
            args.updater,
            "--input",
            args.catalog,
            "--output",
            args.output,
            "--sources",
            args.captures_dir,
        ],
        check=False,
    )


def run_watch_loop(
    windows: list[Window],
    args: argparse.Namespace,
    targets: list[int],
) -> None:
    """Sleep until each predicted window opens, then poll until captured or closed."""
    captured: set[int] = set()
    for w in windows:
        target = w.target_vol
        if target in captured:
            continue

        now = datetime.datetime.now()
        if w.poll_end < now:
            print(f"[SKIP] Window for Vol. {target} already passed.")
            continue
        if w.poll_start > now:
            sleep_sec = (w.poll_start - now).total_seconds()
            print(
                f"[SLEEP] Waiting {sleep_sec / 60:.1f} min until "
                f"{w.poll_start.strftime('%Y-%m-%d %H:%M')} for Vol. {target}..."
            )
            time.sleep(sleep_sec)

        print(f"[POLLING] Window for Vol. {target} until {w.poll_end.strftime('%H:%M')}...")
        while datetime.datetime.now() <= w.poll_end:
            hits = poll_once_for_targets({target}, args.captures_dir, args.open_epg_url)
            if target in hits:
                print(f"  [CAPTURED] Vol. {target}: {hits[target].description}")
                captured.add(target)
                if args.auto_update:
                    _run_updater(args)
                break
            time.sleep(args.interval)

    print(f"\nWatch cycle complete. Captured {len(captured)} target(s): {sorted(captured)}")


def _write_calibration(args: argparse.Namespace) -> None:
    volumes = core.read_catalog(args.catalog)
    payload = core.derive_calibration(volumes, core.read_captures(args.captures_dir))
    path = core.write_calibration(args.calibration_out, payload)
    print(f"[CALIBRATION] Wrote {path} (anchor={payload['anchor']})")


def main() -> None:
    parser = argparse.ArgumentParser(description="SNL Vault smart auto-poller & scheduler.")
    parser.add_argument("--catalog", default="snl_vault_catalog-v6.xlsx", help="Path to .xlsx catalog")
    parser.add_argument("--output", default="snl_vault_catalog-v7.xlsx", help="Output .xlsx for auto-update")
    parser.add_argument("--captures-dir", default="./captures", help="Folder for captured .md files")
    parser.add_argument("--updater", default="snl_catalog_updater-v2.py", help="Updater script path")
    parser.add_argument("--open-epg-url", default=OPEN_EPG_URL, help="Open-EPG XMLTV URL (empty to disable)")
    parser.add_argument("--anchor-vol", type=int, help="Currently airing volume number (1-71)")
    parser.add_argument("--anchor-start", help="Anchor start time: 'YYYY-MM-DD HH:MM'")
    parser.add_argument("--auto-anchor", action="store_true", help="Auto-detect anchor from XMLTV")
    parser.add_argument("--lead-min", type=int, default=6, help="Minutes before target to start polling")
    parser.add_argument("--trail-min", type=int, default=10, help="Minutes after target start to stop polling")
    parser.add_argument("--interval", type=int, default=60, help="Polling interval in seconds")
    parser.add_argument("--plan", action="store_true", help="Print predicted windows and exit")
    parser.add_argument("--watch", action="store_true", help="Run the live sleep-and-poll loop")
    parser.add_argument("--auto-update", action="store_true", help="Run updater on each capture")
    parser.add_argument("--calibration-out", default="calibration.json", help="Calibration JSON output path")
    parser.add_argument("--no-calibration", action="store_true", help="Skip writing calibration JSON")
    args = parser.parse_args()

    volumes = core.read_catalog(args.catalog)
    runtimes = {v.number: v.runtime_min for v in volumes}
    avg_rt = core.average_runtime(volumes)
    targets = [v.number for v in core.incomplete_volumes(volumes)]
    if not targets:
        print("All 71 volumes are complete. Nothing left to poll.")
        if not args.no_calibration:
            _write_calibration(args)
        return

    if args.auto_anchor:
        anchor_vol, anchor_start = detect_anchor(args.open_epg_url)
    elif args.anchor_vol and args.anchor_start:
        anchor_vol = args.anchor_vol
        anchor_start = datetime.datetime.strptime(args.anchor_start, "%Y-%m-%d %H:%M")
    else:
        parser.error("Provide either --auto-anchor or both --anchor-vol and --anchor-start.")

    windows = compute_capture_windows(
        anchor_vol,
        anchor_start,
        runtimes,
        targets,
        avg_rt,
        lead_minutes=args.lead_min,
        trail_minutes=args.trail_min,
    )
    print_schedule(windows, targets)

    if args.watch and not args.plan:
        run_watch_loop(windows, args, targets)

    if not args.no_calibration:
        _write_calibration(args)


if __name__ == "__main__":
    main()
