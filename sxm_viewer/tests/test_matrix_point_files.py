"""SXM point Matrix files: one spectrum per point, folded into its .dat copy.

When SXM saves an image it writes ``<image><Channel>_Matrix.dat`` per channel
with the point spectra taken since the previous image. Those spectra are the
same as the ``.dat`` files, so the viewer must show one spectrum per point:
the channel files of a point are read together, and a point that copies a
``.dat`` spectrum is folded into it (its files listed with the ``.dat``).
A true rectangular grid stays a grid map.

    python -m pytest sxm_viewer/tests/test_matrix_point_files.py
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pytest

from sxm_viewer.data import spectroscopy as sp

N = 32
BIAS_MV = np.linspace(-1800.0, 1800.0, N)


def _trace(seed: float, scale: float) -> np.ndarray:
    t = np.linspace(0.0, 1.0, N)
    return scale * (np.sin(7.0 * t + seed) + 0.3 * t * seed)


def _write_matrix(path: Path, points, columns):
    """columns[i] = trace of point i for this channel file."""
    xs = "\t".join(f"{x:.5E}" for x, _ in points)
    ys = "\t".join(f"{y:.5E}" for _, y in points)
    lines = [f"time\tdz\tBias\t{xs}", f"s\tnm\tmV\t{ys}"]
    for r in range(N):
        vals = "\t".join(f"{col[r]:.5E}" for col in columns)
        lines.append(f"{0.42 * (r + 1):.5E}\t0.00000E+00\t{BIAS_MV[r]:.5E}\t{vals}")
    path.write_text("\n".join(lines) + "\n", encoding="latin-1")


def _write_dat(path: Path, point, current, topo):
    lines = [
        "",
        f";x/y-Pos: {point[0]:.2f}/{point[1]:.2f}",
        "time\tdz\tBias\tIt_to_PC\tTopo",
    ]
    for r in range(N):
        lines.append(
            f"{0.42 * (r + 1):+.6E}\t{0.0:+.6E}\t{BIAS_MV[r]:+.6E}\t{current[r]:+.6E}\t{topo[r]:+.6E}"
        )
    path.write_text("\r\n".join(lines) + "\r\n", encoding="latin-1")


# Three points that do not form a grid (as in image 25 of the 2026-12-02 data)
POINTS = [(404.476, -529.146), (403.388, -525.385), (401.518, -522.848)]


@pytest.fixture
def point_folder(tmp_path):
    current = [_trace(i + 1.0, 1e-10) for i in range(len(POINTS))]
    topo = [_trace(i + 5.0, 90.0) for i in range(len(POINTS))]
    _write_matrix(tmp_path / "img_25It_to_PC_Matrix.dat", POINTS, current)
    _write_matrix(tmp_path / "img_25Topo_Matrix.dat", POINTS, topo)
    return tmp_path, current, topo


def test_point_list_reads_as_one_multichannel_spectrum_per_point(point_folder):
    folder, current, topo = point_folder
    first = sp.parse_spectroscopy_file(folder / "img_25It_to_PC_Matrix.dat")
    assert len(first) == 3
    for i, spec in enumerate(first):
        assert spec["matrix_point_list"] is True
        assert spec["matrix_point_index"] == i
        assert spec.get("matrix_dataset") is None and spec.get("matrix_index") is None
        assert (spec["x"], spec["y"]) == pytest.approx(POINTS[i])
        assert {"It_to_PC", "Topo"} <= set(spec["channels"])
        np.testing.assert_allclose(spec["channels"]["It_to_PC"], current[i], rtol=1e-5)
        np.testing.assert_allclose(spec["channels"]["Topo"], topo[i], rtol=1e-5)
        assert [Path(p).name for p in spec["channel_paths"]] == [
            "img_25It_to_PC_Matrix.dat", "img_25Topo_Matrix.dat"]
        assert not sp.is_matrix_file_entry(spec)
    # The other channel file of the same points adds nothing of its own.
    assert sp.parse_spectroscopy_file(folder / "img_25Topo_Matrix.dat") == []


def test_single_point_files_also_group(tmp_path):
    point = [(403.587, -527.434)]
    _write_matrix(tmp_path / "img_26It_to_PC_Matrix.dat", point, [_trace(1.0, 1e-10)])
    _write_matrix(tmp_path / "img_26Topo_Matrix.dat", point, [_trace(2.0, 90.0)])
    specs = sp.parse_spectroscopy_file(tmp_path / "img_26It_to_PC_Matrix.dat")
    assert len(specs) == 1
    assert {"It_to_PC", "Topo"} <= set(specs[0]["channels"])
    assert sp.parse_spectroscopy_file(tmp_path / "img_26Topo_Matrix.dat") == []


def test_rectangular_grid_stays_a_grid_map(tmp_path):
    grid = [(x, y) for y in (0.0, 1.0) for x in (0.0, 1.0, 2.0)]
    cols = [_trace(i + 1.0, 1e-10) for i in range(len(grid))]
    path = tmp_path / "img_30It_to_PC_Matrix.dat"
    _write_matrix(path, grid, cols)
    specs = sp.parse_spectroscopy_file(path)
    assert len(specs) == 6
    assert all(s.get("matrix_dataset") for s in specs)
    assert {s.get("grid_cols") for s in specs} == {3}
    assert {s.get("grid_rows") for s in specs} == {2}
    assert not any(s.get("matrix_point_list") for s in specs)


def test_fingerprints_tolerate_six_digit_rounding_but_not_other_data():
    a = {"channels": {"It": _trace(1.0, 1e-10), "bias": BIAS_MV}}
    rounded = {"channels": {"It": np.array([float(f"{v:.5E}") for v in a["channels"]["It"]])}}
    other = {"channels": {"It": _trace(1.3, 1e-10)}}
    fa = sp.trace_fingerprint(a)
    assert "bias" not in fa["ch"]
    assert sp.fingerprints_match(fa, sp.trace_fingerprint(rounded))
    assert not sp.fingerprints_match(fa, sp.trace_fingerprint(other))
    flat = {"channels": {"Topo": np.full(N, -93.86)}}
    assert not sp.fingerprints_match(sp.trace_fingerprint(flat), sp.trace_fingerprint(flat))


# ---- through the folder loader (needs PyQt5 importable, no window) ---------
def _load(folder: Path):
    pytest.importorskip("PyQt5")
    from sxm_viewer.gui.viewer import loader

    specs = []
    for path in sorted(folder.glob("*.dat")):
        parsed, err = loader._parse_spectro_file_payload(path, path.stat().st_mtime)
        assert err is None
        specs.extend(parsed or [])
    return loader, specs


def test_points_fold_into_the_dat_spectra_they_copy(point_folder):
    folder, current, topo = point_folder
    # 0 and 1 copy points 0 and 2; 2 is a repeat at point 0's position with
    # other data (like 0003 / 0004); point 1 has no .dat of its own.
    _write_dat(folder / "img_0000.dat", POINTS[0], current[0], topo[0])
    _write_dat(folder / "img_0001.dat", POINTS[2], current[2], topo[2])
    _write_dat(folder / "img_0002.dat", POINTS[0], _trace(9.0, 1e-10), topo[0])
    loader, specs = _load(folder)
    assert len(specs) == 6
    assert loader._consolidate_matrix_points(specs) == 2
    by_name = {Path(s["path"]).name: s for s in specs if not s.get("matrix_point_list")}
    matrix_files = ["img_25It_to_PC_Matrix.dat", "img_25Topo_Matrix.dat"]
    assert [Path(p).name for p in by_name["img_0000.dat"]["matrix_copy_paths"]] == matrix_files
    assert [Path(p).name for p in by_name["img_0001.dat"]["matrix_copy_paths"]] == matrix_files
    assert "matrix_copy_paths" not in by_name["img_0002.dat"]
    left = [s for s in specs if s.get("matrix_point_list")]
    assert [s["matrix_point_index"] for s in left] == [1]
    # Running it again changes nothing.
    assert loader._consolidate_matrix_points(specs) == 0
    assert len(specs) == 4
    assert len(by_name["img_0000.dat"]["matrix_copy_paths"]) == 2


def test_dat_cached_without_fingerprint_is_fingerprinted_from_its_file(point_folder):
    folder, current, topo = point_folder
    _write_dat(folder / "img_0000.dat", POINTS[0], current[0], topo[0])
    loader, specs = _load(folder)
    dat = next(s for s in specs if Path(s["path"]).name == "img_0000.dat")
    dat.pop("trace_fingerprint")
    dat.pop("channels")  # as restored from the metadata-only manifest
    assert loader._consolidate_matrix_points(specs) == 1
    assert dat.get("matrix_copy_paths")


def test_same_point_from_two_channel_files_is_kept_once(point_folder):
    folder, _current, _topo = point_folder
    loader, specs = _load(folder)
    # A Topo file parsed while it was the only channel file on disk.
    late = [dict(s, channel_paths=[str(folder / "img_25Topo_Matrix.dat")],
                 path=str(folder / "img_25Topo_Matrix.dat")) for s in specs]
    specs.extend(late)
    loader._consolidate_matrix_points(specs)
    assert len(specs) == 3
    assert all(len(s["channel_paths"]) == 2 for s in specs)


def test_menus_list_every_file_of_a_spectrum():
    pytest.importorskip("PyQt5")
    from sxm_viewer.gui.viewer.spectro_menu import spectrum_label, spectrum_source_paths

    dat = {"path": "a/img_0000.dat", "matrix_copy_paths": ["a/img_25It_Matrix.dat", "a/img_25Topo_Matrix.dat"]}
    assert spectrum_source_paths(dat) == ["a/img_0000.dat", "a/img_25It_Matrix.dat", "a/img_25Topo_Matrix.dat"]
    point = {"path": "a/img_25It_Matrix.dat", "channel_paths": ["a/img_25It_Matrix.dat", "a/img_25Topo_Matrix.dat"]}
    assert spectrum_source_paths(point)[0] == "a/img_25It_Matrix.dat"
    assert set(spectrum_source_paths(point)) == {"a/img_25It_Matrix.dat", "a/img_25Topo_Matrix.dat"}
    point.update(matrix_point_list=True, matrix_points_key="img_25", matrix_point_index=2)
    assert spectrum_label(point) == "img_25 point 3 (Matrix)"


# ---- single .dat spectra are never grid points ------------------------------
def test_single_dat_gets_no_index_from_its_file_name(tmp_path):
    path = tmp_path / "img_0007.dat"
    _write_dat(path, POINTS[0], _trace(1.0, 1e-10), _trace(2.0, 90.0))
    (spec,) = sp.parse_spectroscopy_file(path)
    assert spec.get("matrix_index") is None
    assert "_matrix_index_guessed" not in spec


def test_opening_a_single_spectrum_keeps_it_single():
    pytest.importorskip("PyQt5")
    from sxm_viewer.gui.viewer import loader

    target = {"path": "a/img_0007.dat", "x": 1.0, "y": 2.0}  # as classified by the scan
    stale_payload = {"path": "a/img_0007.dat", "matrix_index": 7, "V": BIAS_MV,
                     "channels": {"It": _trace(1.0, 1e-10)}}  # parsed / cached by the old parser
    loader._merge_payload_into_spec(target, stale_payload)
    assert target.get("matrix_index") is None
    grid_point = {"path": "a/img_30It_Matrix.dat", "matrix_index": 4, "matrix_dataset": "img_30"}
    loader._merge_payload_into_spec(grid_point, dict(grid_point, V=BIAS_MV))
    assert grid_point["matrix_index"] == 4
