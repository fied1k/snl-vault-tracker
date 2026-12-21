#!/usr/bin/env python3
"""Shared domain logic for the SNL Vault capture & calibration pipeline.

Single source of truth for:
  * catalog reading and "incomplete volume" detection
  * the 1..71 sequential rotation
  * capture files (observed description, runtime and air window)
  * calibration derivation (live anchor + per-volume runtimes + loop length)
"""

from __future__ import annotations

import dataclasses
import datetime as dt
import json
import re
from pathlib import Path
from typing import Iterable

import openpyxl

VOLUME_COUNT = 71
CATALOG_SHEET = "SNL Vault Catalog"
FIRST_DATA_ROW = 11
LAST_DATA_ROW = 81
CAPTURE_PREFIX = "capture_vol"

COL_VOL = 1
COL_RUNTIME = 3
COL_AIR_DATE = 4
COL_STATUS = 6
COL_DESC = 7

MISSING_STATUSES = ("Missing Description", "Truncated")
RUNTIME_PATTERN = re.compile(r"(\d{1,3})\s*m", re.IGNORECASE)
VOLUME_PATTERN = re.compile(r"Volume\s+(\d+)", re.IGNORECASE)
AIR_START_FORMATS = ("%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d")


@dataclasses.dataclass(frozen=True)
class Volume:
    """One catalog row."""

    number: int
    row: int
    title: str
    runtime_min: int | None
    air_date: str | None
    status: str | None
    description: str | None

    @property
    def is_described(self) -> bool:
        return bool(self.description) and self.status not in MISSING_STATUSES

    @property
    def missing(self) -> tuple[str, ...]:
        fields: list[str] = []
        if not self.is_described:
            fields.append("description")
        if self.runtime_min is None:
            fields.append("runtime")
        if not self.air_date:
            fields.append("air_date")
        return tuple(fields)

    @property
    def incomplete(self) -> bool:
        return bool(self.missing)


@dataclasses.dataclass(frozen=True)
class Capture:
    """A single observed guide listing for one volume."""

    vol: int
    description: str
    source: str
    runtime_min: int | None = None
    air_start: dt.datetime | None = None

    @property
    def has_content(self) -> bool:
        return bool(self.description) or self.runtime_min is not None


def next_vol(v: int) -> int:
    """Sequential 1..71 rotation wrapping from 71 back to 1."""
    return 1 if v >= VOLUME_COUNT else v + 1


def prev_vol(v: int) -> int:
    """Predecessor volume in the sequential rotation."""
    return VOLUME_COUNT if v <= 1 else v - 1


def offset_steps(from_vol: int, to_vol: int) -> int:
    """Number of slots ahead of ``from_vol`` that ``to_vol`` airs."""
    return (to_vol - from_vol) % VOLUME_COUNT


def _clean(value: object) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def read_catalog(path: str | Path) -> list[Volume]:
    """Read every numbered volume row from the catalog workbook."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[CATALOG_SHEET]
    volumes: list[Volume] = []
    for row in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        raw = ws.cell(row, COL_VOL).value
        if raw is None:
            continue
        runtime = ws.cell(row, COL_RUNTIME).value
        volumes.append(
            Volume(
                number=int(raw),
                row=row,
                title=_clean(ws.cell(row, 2).value) or f"SNL Vault: Volume {int(raw)}",
                runtime_min=int(runtime) if isinstance(runtime, (int, float)) else None,
                air_date=_clean(ws.cell(row, COL_AIR_DATE).value),
                status=_clean(ws.cell(row, COL_STATUS).value),
                description=_clean(ws.cell(row, COL_DESC).value),
            )
        )
    return volumes


def incomplete_volumes(volumes: Iterable[Volume]) -> list[Volume]:
    """Every volume missing a description, runtime or air date."""
    return [v for v in volumes if v.incomplete]


def average_runtime(volumes: Iterable[Volume], default: float = 56.0) -> float:
    known = [v.runtime_min for v in volumes if v.runtime_min]
    return sum(known) / len(known) if known else default


def loop_minutes(volumes: Iterable[Volume], avg: float) -> int:
    return int(round(sum(v.runtime_min or avg for v in volumes)))


def parse_air_start(text: str | None) -> dt.datetime | None:
    if not text:
        return None
    for fmt in AIR_START_FORMATS:
        try:
            return dt.datetime.strptime(text.strip(), fmt)
        except ValueError:
            continue
    return None


def parse_capture_text(text: str) -> Capture | None:
    """Parse the first data row of a capture markdown file."""
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped.startswith("|") or "SNL Vault: Volume" not in stripped:
            continue
        cols = [c.strip() for c in stripped.strip("|").split("|")]
        m = VOLUME_PATTERN.search(cols[0])
        if not m:
            continue
        runtime = None
        if len(cols) > 3:
            rt = RUNTIME_PATTERN.search(cols[3])
            runtime = int(rt.group(1)) if rt else None
        air_start = parse_air_start(cols[4]) if len(cols) > 4 else None
        return Capture(
            vol=int(m.group(1)),
            description=cols[1] if len(cols) > 1 else "",
            source=cols[2] if len(cols) > 2 else "",
            runtime_min=runtime,
            air_start=air_start,
        )
    return None


def format_capture_markdown(capture: Capture) -> str:
    """Render a capture file in the shared, updater-compatible table format."""
    rt_str = f"{capture.runtime_min}m" if capture.runtime_min else "—"
    air_str = capture.air_start.strftime("%Y-%m-%d %H:%M") if capture.air_start else "—"
    window = (
        f"{capture.air_start.strftime('%Y-%m-%d %H:%M')} UTC" if capture.air_start else "unknown"
    )
    return (
        f"# Live Guide Capture: SNL Vault Volume {capture.vol}\n\n"
        f"- Observed air start: {window}\n"
        f"- Source: {capture.source or 'unknown'}\n\n"
        "| Episode | Description | Source | Runtime | Air Start |\n"
        "| :--- | :--- | :--- | :--- | :--- |\n"
        f"| **SNL Vault: Volume {capture.vol}** | {capture.description} | "
        f"{capture.source} | {rt_str} | {air_str} |\n"
    )


def read_captures(captures_dir: str | Path) -> list[Capture]:
    """Read every capture file in a directory (best-effort, skips unreadable files)."""
    directory = Path(captures_dir)
    if not directory.is_dir():
        return []
    captures: list[Capture] = []
    for path in sorted(directory.glob(f"{CAPTURE_PREFIX}*.md")):
        try:
            capture = parse_capture_text(path.read_text(encoding="utf-8", errors="replace"))
        except OSError:
            continue
        if capture is not None and capture.has_content:
            captures.append(capture)
    return captures


def write_capture(captures_dir: str | Path, capture: Capture, when: dt.datetime | None = None) -> Path:
    """Write a capture file, replacing any earlier file for the same volume.

    Idempotent: a volume never accumulates duplicate capture files.
    """
    directory = Path(captures_dir)
    directory.mkdir(parents=True, exist_ok=True)
    for stale in directory.glob(f"{CAPTURE_PREFIX}{capture.vol}_*.md"):
        stale.unlink(missing_ok=True)
    stamp = (when or dt.datetime.now()).strftime("%Y%m%d_%H%M%S")
    out_path = directory / f"{CAPTURE_PREFIX}{capture.vol}_{stamp}.md"
    out_path.write_text(format_capture_markdown(capture), encoding="utf-8")
    return out_path


def derive_calibration(
    volumes: Iterable[Volume], captures: Iterable[Capture]
) -> dict[str, object]:
    """Combine catalog runtimes with observed captures into a calibration payload.

    The anchor is the most recent observed airing; runtimes prefer observations.
    """
    volume_list = list(volumes)
    capture_list = [c for c in captures if c.has_content]

    runtimes: dict[str, int] = {
        str(v.number): v.runtime_min for v in volume_list if v.runtime_min
    }
    for cap in capture_list:
        if cap.runtime_min:
            runtimes[str(cap.vol)] = cap.runtime_min

    known = list(runtimes.values())
    avg = sum(known) / len(known) if known else 56.0
    loop = int(round(sum(runtimes.get(str(v.number), avg) for v in volume_list)))

    anchor: dict[str, object] | None = None
    timed = [c for c in capture_list if c.air_start is not None]
    if timed:
        now = dt.datetime.now()
        started = [c for c in timed if c.air_start <= now]
        latest = max(started or timed, key=lambda c: c.air_start)
        anchor = {
            "vol": latest.vol,
            "start": latest.air_start.isoformat(sep=" "),
            "source": latest.source,
        }

    return {
        "generated": dt.datetime.now().isoformat(timespec="seconds"),
        "anchor": anchor,
        "avg_runtime": round(avg, 2),
        "loop_minutes": loop,
        "runtimes": {k: runtimes[k] for k in sorted(runtimes, key=int)},
        "observed": {
            str(c.vol): c.air_start.isoformat(sep=" ") for c in timed
        },
    }


def write_calibration(path: str | Path, payload: dict[str, object]) -> Path:
    out = Path(path)
    out.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return out
