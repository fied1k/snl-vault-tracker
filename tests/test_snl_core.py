"""Unit tests for the shared SNL Vault pipeline core."""

from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import snl_core as core  # noqa: E402


def _make_catalog(tmp_path: Path, rows: list[tuple]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = core.CATALOG_SHEET
    for i, (vol, runtime, air_date, status, desc) in enumerate(rows):
        r = core.FIRST_DATA_ROW + i
        ws.cell(r, 1, vol)
        ws.cell(r, 2, f"SNL Vault: Volume {vol}")
        ws.cell(r, 3, runtime)
        ws.cell(r, 4, air_date)
        ws.cell(r, 6, status)
        ws.cell(r, 7, desc)
    path = tmp_path / "catalog.xlsx"
    wb.save(path)
    return path


@pytest.mark.parametrize(
    "value,expected",
    [(1, 2), (70, 71), (71, 1)],
)
def test_next_vol_wraps(value, expected):
    assert core.next_vol(value) == expected


@pytest.mark.parametrize("value,expected", [(1, 71), (44, 43), (71, 70)])
def test_prev_vol_wraps(value, expected):
    assert core.prev_vol(value) == expected


def test_offset_steps_wraps_forward():
    assert core.offset_steps(70, 2) == 3
    assert core.offset_steps(5, 5) == 0


def test_volume_missing_flags_each_field():
    vol = core.Volume(1, 11, "t", None, None, "Missing Description", None)
    assert set(vol.missing) == {"description", "runtime", "air_date"}
    assert vol.incomplete


def test_volume_complete_when_all_present():
    vol = core.Volume(1, 11, "t", 55, "2021", "Described", "sketches")
    assert vol.missing == ()
    assert not vol.incomplete


def test_incomplete_volumes_selects_runtime_only_gaps(tmp_path):
    path = _make_catalog(
        tmp_path,
        [
            (1, 55, "2021", "Described", "desc"),        # complete
            (2, None, "2021", "Described", "desc"),      # runtime gap
            (3, 50, None, "Described", "desc"),          # air date gap
            (4, 50, "2021", "Missing Description", None) # description gap
        ],
    )
    numbers = [v.number for v in core.incomplete_volumes(core.read_catalog(path))]
    assert numbers == [2, 3, 4]


def test_parse_capture_text_reads_all_columns():
    text = (
        "# Live Guide Capture: SNL Vault Volume 44\n\n"
        "| Episode | Description | Source | Runtime | Air Start |\n"
        "| :--- | :--- | :--- | :--- | :--- |\n"
        "| **SNL Vault: Volume 44** | Funniest sketches | Plex XML EPG | 55m | 2026-12-17 06:00 |\n"
    )
    cap = core.parse_capture_text(text)
    assert cap is not None
    assert cap.vol == 44
    assert cap.runtime_min == 55
    assert cap.air_start == dt.datetime(2026, 12, 17, 6, 0)
    assert cap.source == "Plex XML EPG"


def test_parse_capture_text_returns_none_without_table():
    assert core.parse_capture_text("# nothing here\n") is None


def test_parse_air_start_accepts_multiple_formats():
    assert core.parse_air_start("2026-12-17 06:00") == dt.datetime(2026, 12, 17, 6, 0)
    assert core.parse_air_start("2026-12-17") == dt.datetime(2026, 12, 17)
    assert core.parse_air_start(None) is None
    assert core.parse_air_start("garbage") is None


def test_write_capture_is_idempotent(tmp_path):
    cap = core.Capture(44, "desc", "Plex", 55, dt.datetime(2026, 12, 17, 6, 0))
    first = core.write_capture(tmp_path, cap, when=dt.datetime(2026, 12, 17, 6, 0))
    second = core.write_capture(tmp_path, cap, when=dt.datetime(2026, 12, 18, 6, 0))
    files = list(tmp_path.glob("capture_vol44_*.md"))
    assert len(files) == 1
    assert files[0] == second
    assert first != second


def test_write_capture_leaves_other_volumes_untouched(tmp_path):
    core.write_capture(tmp_path, core.Capture(44, "a", "Plex", 55, None))
    core.write_capture(tmp_path, core.Capture(48, "b", "Plex", 53, None))
    assert len(list(tmp_path.glob("capture_vol44_*.md"))) == 1
    assert len(list(tmp_path.glob("capture_vol48_*.md"))) == 1


def test_read_captures_skips_blank_and_missing(tmp_path):
    core.write_capture(tmp_path, core.Capture(44, "a", "Plex", 55, None))
    (tmp_path / "capture_vol99_empty.md").write_text("# empty\n", encoding="utf-8")
    caps = core.read_captures(tmp_path)
    assert [c.vol for c in caps] == [44]
    assert core.read_captures(tmp_path / "does-not-exist") == []


def test_derive_calibration_prefers_observed_runtime_and_latest_anchor(tmp_path):
    path = _make_catalog(
        tmp_path,
        [(1, 60, "2021", "Described", "d"), (2, None, "2021", "Described", "d")],
    )
    captures = [
        core.Capture(2, "d", "Plex", 50, dt.datetime(2026, 12, 17, 6, 0)),
        core.Capture(1, "d", "Sling", 61, dt.datetime(2026, 12, 18, 7, 0)),
    ]
    payload = core.derive_calibration(core.read_catalog(path), captures)
    assert payload["runtimes"]["2"] == 50
    assert payload["runtimes"]["1"] == 61
    assert payload["anchor"]["vol"] == 1
    assert payload["anchor"]["start"].startswith("2026-12-18")
    assert payload["loop_minutes"] == 111


def test_derive_calibration_ignores_future_starts_for_anchor(tmp_path):
    path = _make_catalog(
        tmp_path,
        [(1, 55, "2021", "Described", "d"), (2, 55, "2021", "Described", "d")],
    )
    future = dt.datetime.now() + dt.timedelta(hours=5)
    past = dt.datetime.now() - dt.timedelta(hours=1)
    captures = [
        core.Capture(1, "d", "Plex", 55, future),
        core.Capture(2, "d", "Plex", 55, past),
    ]
    payload = core.derive_calibration(core.read_catalog(path), captures)
    assert payload["anchor"]["vol"] == 2


def test_derive_calibration_without_timed_capture_has_no_anchor(tmp_path):
    path = _make_catalog(tmp_path, [(1, 55, "2021", "Described", "d")])
    captures = [core.Capture(1, "d", "Plex", 55, None)]
    payload = core.derive_calibration(core.read_catalog(path), captures)
    assert payload["anchor"] is None
