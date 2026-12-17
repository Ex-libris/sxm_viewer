"""X-axis display units of the spectroscopy Compare window: the Auto rule
and the scaled tick locator/formatter (data stay native, only ticks and
label change)."""
import numpy as np
import pytest

from sxm_viewer.gui.dialogs.spectroscopy_dialogs import (
    _ScaledLocator,
    _auto_axis_display_unit,
    _format_length_nm,
    _scaled_tick_formatter,
)


@pytest.mark.parametrize("max_abs, expected", [
    (1.0, "Å"),        # 1 nm z sweep -> 10 Å
    (0.4, "pm"),       # 400 pm
    (163.0, "nm"),     # absolute Topo stays in nm
    (1.6, "Å"),        # relative Topo span
    (25_000.0, "µm"),
    (0.0, "nm"),       # nothing to judge: the file unit
])
def test_auto_length_unit(max_abs, expected):
    assert _auto_axis_display_unit("nm", max_abs) == expected


@pytest.mark.parametrize("base, max_abs, expected", [
    ("mV", 1000.0, "mV"),   # 1 V bias sweep keeps the familiar mV
    ("mV", 2300.0, "mV"),
    ("mV", 5.0, "µV"),
    ("V", 50.0, "V"),
])
def test_auto_voltage_unit(base, max_abs, expected):
    assert _auto_axis_display_unit(base, max_abs) == expected


def test_other_units_pass_through():
    assert _auto_axis_display_unit("s", 12.0) == "s"
    assert _auto_axis_display_unit("Hz", 3.0) == "Hz"


def test_scaled_locator_picks_ticks_in_display_unit():
    from matplotlib.ticker import MaxNLocator
    loc = _ScaledLocator(10.0)  # nm -> Å
    ticks = loc.tick_values(0.0, 1.0)
    # The same nice numbers matplotlib picks for 0..10 Å, returned in nm.
    expected = MaxNLocator(nbins="auto").tick_values(0.0, 10.0) / 10.0
    assert np.allclose(ticks, expected)


def test_scaled_formatter():
    fmt = _scaled_tick_formatter(1000.0)  # nm -> pm
    assert fmt(0.2) == "200"
    assert fmt(-0.05) == "−50"
    assert fmt(0.0) == "0"


def test_format_length_nm():
    assert _format_length_nm(-0.392, signed=True) == "−392 pm"
    assert _format_length_nm(1.25, signed=True) == "+1.250 nm"
    assert _format_length_nm(float("nan")) == ""
