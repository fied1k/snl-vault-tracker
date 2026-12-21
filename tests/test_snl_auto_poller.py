"""Unit tests for the SNL Vault auto-poller scheduling logic."""

from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import snl_auto_poller as poller  # noqa: E402


def _runtimes(values: dict[int, int | None]) -> dict[int, int | None]:
    return {v: values.get(v) for v in range(1, 72)}


def test_compute_windows_only_targets_requested_volumes():
    runtimes = _runtimes({})
    start = dt.datetime(2026, 12, 16, 22, 0)
    windows = poller.compute_capture_windows(40, start, runtimes, [42], 60.0)
    assert [w.target_vol for w in windows] == [42]
    # Vol 42 is two slots after Vol 40 -> 40 then 41 of 60m each.
    assert windows[0].target_start == start + dt.timedelta(minutes=120)
    assert windows[0].predecessor_vol == 41


def test_compute_windows_flags_estimated_runtime_and_drift():
    runtimes = _runtimes({40: 60, 41: None})
    start = dt.datetime(2026, 12, 16, 22, 0)
    windows = poller.compute_capture_windows(40, start, runtimes, [42], 50.0)
    win = windows[0]
    assert win.is_estimated_rt is True  # Vol 42 has no explicit runtime either
    # Vol 41 runtime unknown -> target start uses the 50m average, one drift unit.
    assert win.unknown_prior_rts == 1
    assert win.target_start == start + dt.timedelta(minutes=60 + 50)


def test_compute_windows_orders_by_poll_start_and_wraps_rotation():
    runtimes = _runtimes({})
    start = dt.datetime(2026, 12, 16, 22, 0)
    # Targets behind the anchor (2) must wrap around the full loop.
    windows = poller.compute_capture_windows(70, start, runtimes, [2], 60.0)
    assert len(windows) == 1
    assert windows[0].predecessor_vol == 1
    assert windows[0].target_start == start + dt.timedelta(minutes=60 * 3)


def test_compute_windows_lead_and_trail_pad_poll_window():
    runtimes = _runtimes({})
    start = dt.datetime(2026, 12, 16, 22, 0)
    windows = poller.compute_capture_windows(
        40, start, runtimes, [41], 60.0, lead_minutes=6, trail_minutes=10
    )
    win = windows[0]
    assert win.poll_start == win.target_start - dt.timedelta(minutes=6)
    assert win.poll_end == win.target_start + dt.timedelta(minutes=10)


@pytest.mark.parametrize(
    "xml,expected_vol",
    [
        (
            '<tv><channel id="x"><display-name>SNL Vault</display-name></channel>'
            '<programme channel="x" start="20261217060000 +0000" stop="20261217065500 +0000">'
            "<title>SNL Vault: Volume 44</title><desc>sketches</desc></programme></tv>",
            44,
        ),
        (
            "<tv><programme channel=\"y\" start=\"20261217060000 +0000\" "
            "stop=\"20261217065500 +0000\"><title>SNL Vault: Volume 60</title>"
            "<desc>holiday</desc></programme></tv>",
            60,
        ),
    ],
)
def test_parse_xmltv_extracts_volume_and_runtime(xml, expected_vol):
    entries = poller.parse_xmltv(xml, "test")
    assert len(entries) == 1
    assert entries[0].vol == expected_vol
    assert entries[0].runtime_min == 55


def test_parse_xmltv_skips_non_snl_programmes():
    xml = (
        '<tv><channel id="x"><display-name>Other Channel</display-name></channel>'
        '<programme channel="x" start="20261217060000 +0000" stop="20261217065500 +0000">'
        "<title>Some Other Show</title></programme></tv>"
    )
    assert poller.parse_xmltv(xml, "test") == []


def test_parse_html_guide_reads_description_payload():
    html = '{"title":"SNL Vault: Volume 44","description":"funniest sketches from season 47"}'
    entries = poller.parse_html_guide(html, "DIRECTV")
    assert entries and entries[0].vol == 44
    assert entries[0].source == "DIRECTV"
