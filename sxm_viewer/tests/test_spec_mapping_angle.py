"""Scan-angle sign of native Anfatec headers in sxm_viewer.geometry.spec_mapping.

Native Anfatec/SXM headers count Angle the other way round from the viewer's
transforms: positive Angle turns the scan frame counter-clockwise on the
sample, so the sample appears turned clockwise in the image. Before
``header_frame_angle`` existed every spectroscopy marker on a rotated
Anfatec scan was drawn at the mirror-rotated position.

The reference geometry (``_instrument_fraction``) is the map measured on the
instrument with the GoXY probe (sxm_points ``header_map``, 2026-11-24): with
fx, fy the fraction across the image (0, 0 = upper left),

    position = centre + (fx - 0.5) * W * (cos a, sin a)
                      + (fy - 0.5) * H * (sin a, -cos a),   a = Angle.

Qt-free, plain pytest:

    python -m pytest sxm_viewer/tests/test_spec_mapping_angle.py
"""
from __future__ import annotations

import math

import pytest

from sxm_viewer.geometry import spec_mapping as sm

# au111_cp12-ter_24.txt (2026-12-02), as parse_header returns it.
ANFATEC_HEADER = {
    "XScanRange": 11.0, "YScanRange": 11.0, "XPhysUnit": "nm", "YPhysUnit": "nm",
    "Angle": 75.0, "xPixel": 64, "yPixel": 64,
    "xCenter": 405.217, "yCenter": -528.944,
}
NX = NY = 64

# x/y-Pos of two spectra taken on that image, and where they are in it.
# 0001 sits on the centre of the molecule; 0006 near the upper-right corner,
# inside the frame (the old mapping put it off-frame, clamped to the left edge).
SPECTRA = {
    "0001": ((404.47, -529.01), (0.477, 0.436)),
    "0006": ((401.52, -522.85), (0.948, 0.032)),
}


def _instrument_fraction(header, x, y):
    """Inverse of the measured instrument map: sample (x, y) -> (fx, fy)."""
    a = math.radians(float(header["Angle"]))
    c, s = math.cos(a), math.sin(a)
    dx, dy = x - header["xCenter"], y - header["yCenter"]
    return (0.5 + (dx * c + dy * s) / header["XScanRange"],
            0.5 + (dx * s - dy * c) / header["YScanRange"])


def _viewer_fraction(header, x, y, nx, ny):
    col, row = sm.map_spec_to_pixels(
        {"x": x, "y": y, "off_frame_direction": None},
        sm.header_extent(header), sm.header_frame_angle(header), nx, ny)
    return col / (nx - 1), row / (ny - 1)


@pytest.mark.parametrize("name", sorted(SPECTRA))
def test_spectra_of_the_example_land_where_they_were_taken(name):
    (x, y), expected = SPECTRA[name]
    assert _instrument_fraction(ANFATEC_HEADER, x, y) == pytest.approx(expected, abs=1e-3)
    assert _viewer_fraction(ANFATEC_HEADER, x, y, NX, NY) == pytest.approx(expected, abs=1e-3)


@pytest.mark.parametrize("angle", [-141.0, -60.0, 30.0, 75.0, 157.0])
def test_matches_instrument_map_on_a_non_square_rotated_frame(angle):
    header = dict(ANFATEC_HEADER, Angle=angle, XScanRange=2.5, YScanRange=7.5,
                  xPixel=40, yPixel=120)
    for fx, fy in [(0.1, 0.2), (0.5, 0.5), (0.9, 0.15), (0.3, 0.95), (0.75, 0.6)]:
        a = math.radians(angle)
        c, s = math.cos(a), math.sin(a)
        u, v = (fx - 0.5) * 2.5, (fy - 0.5) * 7.5
        x = header["xCenter"] + u * c + v * s
        y = header["yCenter"] + u * s - v * c
        assert _viewer_fraction(header, x, y, 40, 120) == pytest.approx((fx, fy), abs=1e-9)


def test_pixel_to_nm_inverts_with_the_frame_angle():
    # Non-square, and large enough that both spectra are inside (no clamping).
    header = dict(ANFATEC_HEADER, XScanRange=16.0, YScanRange=24.0)
    extent = sm.header_extent(header)
    angle = sm.header_frame_angle(header)
    for x, y in [xy for xy, _ in SPECTRA.values()]:
        col, row = sm.map_spec_to_pixels({"x": x, "y": y, "off_frame_direction": None},
                                         extent, angle, NX, NY)
        assert sm.pixel_to_nm(col, row, extent, angle, NX, NY) == pytest.approx((x, y), abs=1e-9)


def test_recorded_angle_is_kept_for_display():
    assert sm.header_scan_angle(ANFATEC_HEADER) == 75.0
    assert sm.header_frame_angle(ANFATEC_HEADER) == -75.0


def test_converted_headers_keep_their_angle():
    # Nanonis/WSxM adapters write ConvertedSource; their angle is already in
    # the viewer's convention and must not change with this fix.
    converted = dict(ANFATEC_HEADER, ConvertedSource=r"C:\data\scan_001.sxm")
    assert sm.is_converted_header(converted)
    assert sm.header_frame_angle(converted) == 75.0
    assert not sm.is_converted_header(ANFATEC_HEADER)


def test_zero_and_missing_angle():
    assert sm.header_frame_angle(dict(ANFATEC_HEADER, Angle=0.0)) == 0.0
    no_angle = {k: v for k, v in ANFATEC_HEADER.items() if k != "Angle"}
    assert sm.header_frame_angle(no_angle) == 0.0
    assert sm.header_frame_angle({}) == 0.0


def test_recorded_value_passed_by_the_viewer_is_used():
    assert sm.header_frame_angle(ANFATEC_HEADER, 30.0) == -30.0
    assert sm.header_frame_angle(dict(ANFATEC_HEADER, ConvertedSource="x"), 30.0) == 30.0
