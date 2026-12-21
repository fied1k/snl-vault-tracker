#!/usr/bin/env python3
"""
SNL Vault Smart Auto-Poller & Capture Scheduler
------------------------------------------------
Predicts exact broadcast windows for missing SNL Vault volumes (e.g., Vols. 44,
48, 60) by walking the 71-volume sequential rotation from a live anchor volume,
then sleeps until right before each predecessor volume (Vols. 43, 47, 59)
finishes so you only poll the "On Now / Up Next" guide slot during the exact
transition windows.

Supports:
  - Plex US XMLTV EPG
  - Open-EPG XMLTV feed (configurable via OPEN_EPG_URL env var or --open-epg-url)
  - Sling Freestream & DIRECTV Guide HTML snippets

Usage examples:
  1. Preview the predicted capture schedule from a known airing:
     python3 snl_auto_poller.py --plan \
       --catalog snl_vault_catalog-v6.xlsx \
       --anchor-vol 40 --anchor-start "2026-12-16 22:00"

  2. Run the automated sleep-and-poll loop (with auto-update):
     python3 snl_auto_poller.py --watch \
       --catalog snl_vault_catalog-v6.xlsx \
       --anchor-vol 40 --anchor-start "2026-12-16 22:00" \
       --auto-update --output snl_vault_catalog-v7.xlsx

  3. Auto-detect the currently airing volume from Plex/Open-EPG XMLTV and watch:
     python3 snl_auto_poller.py --watch --auto-anchor \
       --catalog snl_vault_catalog-v6.xlsx --auto-update
"""

import argparse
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

import openpyxl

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


def load_catalog_state(catalog_path):
    """Load runtimes, statuses, and target volumes from the Excel catalog."""
    wb = openpyxl.load_workbook(catalog_path, data_only=True)
    ws = wb["SNL Vault Catalog"]

    runtimes = {}
    statuses = {}
    known_runtimes = []

    for r in range(11, 82):
        vol = ws.cell(r, 1).value
        if vol is None:
            continue
        vol = int(vol)
        rt = ws.cell(r, 3).value
        st = ws.cell(r, 6).value
        statuses[vol] = st
        if isinstance(rt, (int, float)) and rt > 0:
            runtimes[vol] = float(rt)
            known_runtimes.append(float(rt))
        else:
            runtimes[vol] = None

    avg_runtime = sum(known_runtimes) / len(known_runtimes) if known_runtimes else 56.0
    targets = sorted(
        v for v, st in statuses.items() if st in ("Missing Description", "Truncated")
    )
    return runtimes, statuses, targets, avg_runtime


def next_vol(v):
    """Sequential 1..71 rotation wrapping from Vol. 71 back to Vol. 1."""
    return 1 if v >= 71 else v + 1


def prev_vol(v):
    """Predecessor volume in sequential 1..71 rotation."""
    return 71 if v <= 1 else v - 1


def compute_capture_windows(
    anchor_vol,
    anchor_start,
    runtimes,
    targets,
    avg_runtime,
    lead_minutes=6,
    trail_minutes=10,
):
    """
    Walk sequentially from anchor_vol through the 71-volume loop and compute
    exact predicted start/end times and polling windows for each target volume.
    """
    windows = []
    cur_vol = anchor_vol
    cur_time = anchor_start
    unknown_in_path = 0
    target_set = set(targets)

    # Walk up to 71 volumes (one full loop)
    for _ in range(71):
        rt = runtimes.get(cur_vol)
        is_estimated = rt is None
        dur_min = rt if rt is not None else avg_runtime
        end_time = cur_time + datetime.timedelta(minutes=dur_min)

        if cur_vol in target_set:
            pred = prev_vol(cur_vol)
            # Optimal window: right before predecessor finishes through early target airing
            win_start = cur_time - datetime.timedelta(minutes=lead_minutes)
            win_end = cur_time + datetime.timedelta(minutes=trail_minutes)
            windows.append(
                {
                    "target_vol": cur_vol,
                    "predecessor_vol": pred,
                    "target_start": cur_time,
                    "target_end": end_time,
                    "duration_min": dur_min,
                    "is_estimated_rt": is_estimated,
                    "unknown_prior_rts": unknown_in_path,
                    "poll_start": win_start,
                    "poll_end": win_end,
                }
            )

        if is_estimated:
            unknown_in_path += 1

        cur_time = end_time
        cur_vol = next_vol(cur_vol)

    windows.sort(key=lambda w: w["poll_start"])
    return windows


def fetch_url(url, timeout=20):
    """Fetch a URL using standard-library urllib with a browser User-Agent."""
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8", errors="replace")


def parse_plex_xml(xml_text, source_name="Plex XML EPG"):
    """
    Extract SNL Vault programme entries from an XMLTV feed (Plex US, Open-EPG, etc.).
    Returns a list of dicts: {vol, title, desc, start, stop, runtime_min, source}.
    """
    entries = []
    root = ET.fromstring(xml_text)

    snl_channel_ids = set()
    for ch in root.findall("channel"):
        names = [dn.text or "" for dn in ch.findall("display-name")]
        if any("snl vault" in n.lower() for n in names):
            snl_channel_ids.add(ch.get("id"))

    for prog in root.findall("programme"):
        ch_id = prog.get("channel")
        title_el = prog.find("title")
        sub_el = prog.find("sub-title")
        desc_el = prog.find("desc")

        title = (title_el.text or "").strip() if title_el is not None else ""
        sub_title = (sub_el.text or "").strip() if sub_el is not None else ""
        desc = (desc_el.text or "").strip() if desc_el is not None else ""

        if snl_channel_ids and ch_id not in snl_channel_ids:
            if "snl vault" not in title.lower() and "snl vault" not in sub_title.lower():
                continue

        combined = f"{title} {sub_title}".strip()
        m = re.search(r"Vol(?:ume)?\.?\s*(\d+)", combined, re.IGNORECASE)
        if not m:
            continue

        vol = int(m.group(1))
        start_dt = _parse_xmltv_time(prog.get("start", ""))
        stop_dt = _parse_xmltv_time(prog.get("stop", ""))
        rt_min = None
        if start_dt and stop_dt:
            rt_min = round((stop_dt - start_dt).total_seconds() / 60)

        entries.append(
            {
                "vol": vol,
                "title": combined,
                "desc": desc,
                "start": start_dt,
                "stop": stop_dt,
                "runtime_min": rt_min,
                "source": source_name,
            }
        )
    return entries


def _parse_xmltv_time(ts):
    """Parse XMLTV timestamp like '20261217060000 +0000' to local naive datetime."""
    m = re.match(r"(\d{14})\s*([+-]\d{4})?", ts.strip())
    if not m:
        return None
    dt = datetime.datetime.strptime(m.group(1), "%Y%m%d%H%M%S")
    if m.group(2):
        sign = 1 if m.group(2)[0] == "+" else -1
        hh = int(m.group(2)[1:3])
        mm = int(m.group(2)[3:5])
        offset = datetime.timezone(datetime.timedelta(hours=sign * hh, minutes=sign * mm))
        dt = dt.replace(tzinfo=offset).astimezone().replace(tzinfo=None)
    return dt


def parse_html_guide_snippet(html_text, source_name):
    """
    Lightweight regex/HTML extractor for Sling Freestream or DIRECTV Guide pages
    when volume titles and synopses appear in server-rendered JSON/meta tags.
    """
    clean = html.unescape(html_text)
    results = []
    pattern = re.compile(
        r"SNL\s+Vault:\s*Volume\s+(\d+)(?:[^<]{0,200}?\"description\"\s*:\s*\"([^\"]{10,300})\")?",
        re.IGNORECASE,
    )
    for m in pattern.finditer(clean):
        vol = int(m.group(1))
        desc = (m.group(2) or "").strip()
        if desc and "not published" not in desc.lower():
            results.append({"vol": vol, "desc": desc, "source": source_name})
    return results


def detect_anchor_from_plex(open_epg_url=OPEN_EPG_URL):
    """Poll Plex US XML EPG (and Open-EPG fallback) to find the currently airing volume."""
    feeds = [("Plex XML EPG", PLEX_XML_URL)]
    if open_epg_url:
        feeds.append(("Open-EPG XMLTV", open_epg_url))

    now = datetime.datetime.now()
    fallback_entries = []

    for label, url in feeds:
        try:
            print(f"Fetching {label} from {url} ...")
            xml_text = fetch_url(url)
            entries = parse_plex_xml(xml_text, source_name=label)
        except (urllib.error.URLError, ET.ParseError, TimeoutError) as exc:
            print(f"  [WARN] {label} anchor lookup failed: {exc}")
            continue

        for e in entries:
            if e["start"] and e["stop"] and e["start"] <= now <= e["stop"]:
                print(
                    f"Auto-detected live anchor ({label}): Vol. {e['vol']} "
                    f"(started {e['start'].strftime('%Y-%m-%d %H:%M')})"
                )
                return e["vol"], e["start"]
        if entries and not fallback_entries:
            fallback_entries = [e for e in entries if e["start"] is not None]

    if fallback_entries:
        first = min(fallback_entries, key=lambda e: e["start"])
        print(
            f"Using earliest EPG slot as anchor ({first['source']}): Vol. {first['vol']} "
            f"(starts {first['start'].strftime('%Y-%m-%d %H:%M')})"
        )
        return first["vol"], first["start"]

    raise RuntimeError("Could not find any SNL Vault entries in Plex or Open-EPG XMLTV feeds.")


def save_capture_markdown(captures_dir, vol, desc, source, runtime_min=None):
    """Save a captured volume in the Markdown table format expected by snl_catalog_updater-v2.py."""
    os.makedirs(captures_dir, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = os.path.join(captures_dir, f"capture_vol{vol}_{ts}.md")
    rt_str = f"{runtime_min}m" if runtime_min else "—"
    content = (
        f"# Live Guide Capture: SNL Vault Volume {vol}\n\n"
        "| Episode | Description | Source | Runtime |\n"
        "| :--- | :--- | :--- | :--- |\n"
        f"| **SNL Vault: Volume {vol}** | {desc} | {source} | {rt_str} |\n"
    )
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(content)
    print(f"  [SAVED] {out_path}")
    return out_path


def poll_once_for_targets(target_vols, captures_dir, open_epg_url=OPEN_EPG_URL):
    """Poll Plex XML, Open-EPG XMLTV, Sling Freestream, and DIRECTV for target volume descriptions."""
    found = {}

    # 1. XMLTV feeds (Plex US & Open-EPG)
    xml_feeds = [("Plex XML EPG", PLEX_XML_URL)]
    if open_epg_url:
        xml_feeds.append(("Open-EPG XMLTV", open_epg_url))

    for label, url in xml_feeds:
        try:
            xml_text = fetch_url(url)
            for e in parse_plex_xml(xml_text, source_name=label):
                v = e["vol"]
                if (
                    v in target_vols
                    and v not in found
                    and e["desc"]
                    and "not published" not in e["desc"].lower()
                ):
                    found[v] = (e["desc"], e["source"], e["runtime_min"])
        except (urllib.error.URLError, ET.ParseError, TimeoutError) as exc:
            print(f"  [WARN] {label} poll failed: {exc}")

    # 2. Sling Freestream & DIRECTV Guide
    for url, name in [
        (SLING_CHANNEL_URL, "Sling Freestream"),
        (DIRECTV_CHANNEL_URL, "DIRECTV Guide"),
    ]:
        try:
            page = fetch_url(url)
            for item in parse_html_guide_snippet(page, name):
                v = item["vol"]
                if v in target_vols and v not in found:
                    found[v] = (item["desc"], item["source"], None)
        except (urllib.error.URLError, TimeoutError) as exc:
            print(f"  [WARN] {name} poll failed: {exc}")

    for v, (desc, src, rt) in found.items():
        save_capture_markdown(captures_dir, v, desc, src, rt)

    return found


def print_schedule(windows, targets):
    """Print a human-readable capture schedule."""
    print("\n=== SNL Vault Targeted Capture Schedule ===")
    print(f"Target missing/truncated volumes: {targets}\n")
    for w in windows:
        rt_note = f"{w['duration_min']:.0f}m" + (" (est.)" if w["is_estimated_rt"] else "")
        drift = f" [±{w['unknown_prior_rts'] * 5}m drift]" if w["unknown_prior_rts"] else ""
        print(
            f"  Vol. {w['target_vol']:>2} (watch as Vol. {w['predecessor_vol']:>2} finishes) | "
            f"Airs: {w['target_start'].strftime('%Y-%m-%d %H:%M')} - {w['target_end'].strftime('%H:%M')} ({rt_note}) | "
            f"Poll Window: {w['poll_start'].strftime('%H:%M')} -> {w['poll_end'].strftime('%H:%M')}{drift}"
        )
    print()


def run_watch_loop(
    windows,
    captures_dir,
    poll_interval_sec=60,
    auto_update=False,
    catalog_path=None,
    output_xlsx=None,
    updater_script="snl_catalog_updater-v2.py",
    open_epg_url=OPEN_EPG_URL,
):
    """Sleep until each predicted window opens, then poll until captured or window closes."""
    captured = set()

    for w in windows:
        target = w["target_vol"]
        if target in captured:
            continue

        now = datetime.datetime.now()
        if w["poll_end"] < now:
            print(f"[SKIP] Window for Vol. {target} already passed ({w['poll_end'].strftime('%H:%M')}).")
            continue

        if w["poll_start"] > now:
            sleep_sec = (w["poll_start"] - now).total_seconds()
            print(
                f"[SLEEP] Waiting {sleep_sec / 60:.1f} min until "
                f"{w['poll_start'].strftime('%Y-%m-%d %H:%M')} for Vol. {target} "
                f"(as Vol. {w['predecessor_vol']} finishes)..."
            )
            time.sleep(sleep_sec)

        print(f"[POLLING] Active window for Vol. {target} until {w['poll_end'].strftime('%H:%M')}...")
        while datetime.datetime.now() <= w["poll_end"]:
            hits = poll_once_for_targets({target}, captures_dir, open_epg_url=open_epg_url)
            if target in hits:
                print(f"  [CAPTURED] Vol. {target}: {hits[target][0]}")
                captured.add(target)
                if auto_update and os.path.isfile(updater_script):
                    subprocess.run(
                        [
                            sys.executable,
                            updater_script,
                            "--input",
                            catalog_path,
                            "--output",
                            output_xlsx,
                            "--sources",
                            captures_dir,
                        ],
                        check=False,
                    )
                break
            time.sleep(poll_interval_sec)

    print(f"\nWatch cycle complete. Captured {len(captured)} target volume(s): {sorted(captured)}")


def main():
    parser = argparse.ArgumentParser(description="SNL Vault smart auto-poller & scheduler.")
    parser.add_argument("--catalog", default="snl_vault_catalog-v6.xlsx", help="Path to latest .xlsx catalog")
    parser.add_argument("--output", default="snl_vault_catalog-v7.xlsx", help="Output .xlsx path for auto-update")
    parser.add_argument("--captures-dir", default="./captures", help="Folder to save captured .md files")
    parser.add_argument("--updater", default="snl_catalog_updater-v2.py", help="Path to updater script")
    parser.add_argument("--open-epg-url", default=OPEN_EPG_URL, help="Optional Open-EPG XMLTV URL (empty string to disable)")
    parser.add_argument("--anchor-vol", type=int, help="Currently airing volume number (1-71)")
    parser.add_argument("--anchor-start", help="Anchor start time: 'YYYY-MM-DD HH:MM'")
    parser.add_argument("--auto-anchor", action="store_true", help="Auto-detect anchor from Plex/Open-EPG XMLTV")
    parser.add_argument("--lead-min", type=int, default=6, help="Minutes before target starts to begin polling")
    parser.add_argument("--trail-min", type=int, default=10, help="Minutes after target starts to stop polling")
    parser.add_argument("--interval", type=int, default=60, help="Polling interval in seconds during window")
    parser.add_argument("--plan", action="store_true", help="Print predicted capture windows and exit")
    parser.add_argument("--watch", action="store_true", help="Run the live sleep-and-poll loop")
    parser.add_argument("--auto-update", action="store_true", help="Automatically run updater script on capture")
    args = parser.parse_args()

    runtimes, _, targets, avg_rt = load_catalog_state(args.catalog)
    if not targets:
        print("All 71 volumes already have descriptions! Nothing left to poll.")
        return

    if args.auto_anchor:
        anchor_vol, anchor_start = detect_anchor_from_plex(open_epg_url=args.open_epg_url)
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
        run_watch_loop(
            windows,
            args.captures_dir,
            poll_interval_sec=args.interval,
            auto_update=args.auto_update,
            catalog_path=args.catalog,
            output_xlsx=args.output,
            updater_script=args.updater,
            open_epg_url=args.open_epg_url,
        )


if __name__ == "__main__":
    main()
