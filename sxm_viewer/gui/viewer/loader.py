"""Loader helpers for SXMGridViewer."""
from __future__ import annotations

from datetime import timezone

import copy
import time
from functools import lru_cache
from ..._shared import (
    QtCore,
    np,
    Path,
    defaultdict,
    OrderedDict,
    datetime,
    hashlib,
    json,
    math,
    os,
    log_status,
)
from ...data.io import (
    parse_header,
)
from ...config import save_config
from ...data.spectroscopy import (
    parse_spectroscopy_file,
    SpectroscopyParseError,
    _matrix_base_name,
    consolidate_matrix_copies,
    trace_fingerprint,
)
from ...data.matrix import MatrixDataset, parse_matrix_filename, matrix_dataset_key
from ...providers import (
    convert_nanonis,
    convert_nanonis_files,
    parse_nanonis_spectroscopy,
    parse_nanonis_3ds,
    convert_wsxm,
    convert_wsxm_files,
)


# 6: SXM point Matrix files read as one multi-channel spectrum per point
# (data/spectroscopy.py "SXM point Matrix files"); older manifests hold them
# as one-channel spectra per file.
_SPECTRO_MANIFEST_VERSION = 6
_SPECTRO_CACHE_MTIME_TOLERANCE = 2.0
_SPECTRO_MANIFEST_FILE = "manifest_v2.json"
# Bumped once, alongside the _scan_spectros per-file-loop fix that stopped
# manifest-restored (metadata-only) spec lists from being written back to the
# per-file disk payload cache as false "payload_usable: False" negatives.
# _load_spectro_disk_payload only trusts a stored negative (skips reparsing)
# when it was written by a cache_format_version match, so every entry written
# before this fix - which may be a real negative or may be cache poisoning,
# indistinguishable after the fact - gets re-verified against the file once
# instead of being trusted forever.
_SPECTRO_DISK_CACHE_VERSION = 2
# Payloads of *_Matrix.dat files cached by an older parser are re-parsed
# (see _SPECTRO_MANIFEST_VERSION 6).
_SPECTRO_MATRIX_PARSER_VERSION = 2
_SPECTRO_METADATA_KEYS = {
    "path",
    "time",
    "x",
    "y",
    "source",
    "display_time",
    "available_channels",
    "trace_length",
    "unit_map",
    "AxisLabel",
    "AxisUnit",
    "AltAxisLabel",
    "AltAxisUnit",
    "order_idx",
    "matrix_dataset",
    "matrix_index",
    "grid_rows",
    "grid_cols",
    "grid_row",
    "grid_col",
    "channel_name",
    "channel_code",
    "assignment_override_image_key",
    "image_key",
    "image_path",
    "primary_image_key",
    "shared_image_keys",
    "shared_repeat_assignment",
    "site_key",
    "site_image_key",
    "site_display",
    "site_summary",
    "site_member_count",
    "site_trace_count",
    "site_channel_count",
    "site_channels",
    "site_has_matrix",
    "site_has_z_stack",
    "site_z_label",
    "site_z_min_nm",
    "site_z_max_nm",
    "site_x_nm",
    "site_y_nm",
    "xy_stack_count",
    "xy_stack_display",
    "xy_stack_key",
    "xy_stack_summary",
    "xy_stack_z_varies",
    "xy_stack_z_level_nm",
    "xy_stack_z_label",
    "xy_stack_z_min_nm",
    "xy_stack_z_max_nm",
    "z_level_nm",
    "z_level_label",
    "z_level_unit",
    "trace_fingerprint",
    "matrix_point_list",
    "matrix_points_key",
    "matrix_point_index",
    "channel_paths",
}


def _fast_abs_path(path: Path | str | None) -> str:
    try:
        raw = os.fspath(path)
    except Exception:
        raw = str(path or "")
    try:
        return os.path.abspath(raw)
    except Exception:
        return raw


def _normalize_spectro_path_key(path: Path | str | None) -> str:
    key = _fast_abs_path(path)
    return key.lower() if os.name == "nt" else key


def _spectro_relative_key(base_folder: Path | None, filepath: Path) -> str:
    if base_folder is not None:
        try:
            return os.path.relpath(_fast_abs_path(filepath), _fast_abs_path(base_folder)).replace("\\", "/")
        except Exception:
            pass
    return filepath.name


def _discover_spectro_file_records(folder_path: Path | None, files) -> list[dict]:
    records = []
    seen = set()
    valid_exts = {".dat", ".txt", ".3ds"}

    def _is_image_header_txt(path: Path) -> bool:
        if path.suffix.lower() != ".txt":
            return False
        try:
            _header, fds = parse_header(path)
        except Exception:
            return False
        return bool(fds) and any(str(fd.get("FileName") or "").strip() for fd in fds)

    if files:
        for f in files:
            if not f:
                continue
            try:
                p = Path(f)
            except Exception:
                continue
            suffix = p.suffix.lower()
            if suffix not in valid_exts:
                continue
            if suffix == ".txt" and _is_image_header_txt(p):
                continue
            norm_key = _normalize_spectro_path_key(p)
            if norm_key in seen:
                continue
            seen.add(norm_key)
            try:
                st = p.stat()
                mtime = float(st.st_mtime)
                size = int(st.st_size)
            except Exception:
                mtime = 0.0
                size = -1
            records.append(
                {
                    "path": p,
                    "norm_key": norm_key,
                    "rel_key": _spectro_relative_key(folder_path, p),
                    "suffix": suffix,
                    "mtime": mtime,
                    "size": size,
                }
            )
        records.sort(key=lambda rec: str(rec["path"]).lower())
        return records
    if folder_path is None:
        return records
    try:
        base_abs = _fast_abs_path(folder_path)
        with os.scandir(base_abs) as it:
            for entry in it:
                try:
                    if not entry.is_file():
                        continue
                except Exception:
                    continue
                suffix = Path(entry.name).suffix.lower()
                if suffix not in valid_exts:
                    continue
                full_path = Path(entry.path)
                if suffix == ".txt" and _is_image_header_txt(full_path):
                    continue
                norm_key = _normalize_spectro_path_key(full_path)
                if norm_key in seen:
                    continue
                seen.add(norm_key)
                try:
                    st = entry.stat()
                    mtime = float(st.st_mtime)
                    size = int(st.st_size)
                except Exception:
                    mtime = 0.0
                    size = -1
                records.append(
                    {
                        "path": full_path,
                        "norm_key": norm_key,
                        "rel_key": entry.name.replace("\\", "/"),
                        "suffix": suffix,
                        "mtime": mtime,
                        "size": size,
                    }
                )
    except Exception:
        try:
            fallback_files = []
            for pat in ("*.dat", "*.DAT", "*.txt", "*.TXT", "*.3ds", "*.3DS"):
                fallback_files.extend(folder_path.glob(pat))
            return _discover_spectro_file_records(folder_path, fallback_files)
        except Exception:
            return []
    records.sort(key=lambda rec: str(rec["path"]).lower())
    return records


def _spectro_payload_cache_key(base_folder: Path | None, filepath: Path, *, legacy: bool = False) -> str:
    source = filepath.name if legacy else _spectro_relative_key(base_folder, filepath)
    return hashlib.md5(source.encode("utf-8")).hexdigest()[:16]


def _spectro_payload_paths(cache_dir: Path, base_folder: Path | None, filepath: Path, *, legacy: bool = False):
    cache_key = _spectro_payload_cache_key(base_folder, filepath, legacy=legacy)
    return (
        cache_dir / f"{cache_key}_meta.json",
        cache_dir / f"{cache_key}_data.npy",
        cache_key,
    )


def _serialize_cache_value(value):
    if isinstance(value, datetime):
        return {"__datetime__": value.isoformat()}
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, np.generic):
        return value.item()
    if isinstance(value, np.ndarray):
        return None
    if isinstance(value, dict):
        out = {}
        for key, item in value.items():
            serialized = _serialize_cache_value(item)
            if serialized is not None:
                out[str(key)] = serialized
        return out
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            serialized = _serialize_cache_value(item)
            if serialized is not None:
                out.append(serialized)
        return out
    return value


def _deserialize_cache_value(value):
    if isinstance(value, dict):
        if set(value.keys()) == {"__datetime__"}:
            try:
                return datetime.fromisoformat(str(value["__datetime__"]))
            except Exception:
                return None
        return {key: _deserialize_cache_value(item) for key, item in value.items()}
    if isinstance(value, list):
        return [_deserialize_cache_value(item) for item in value]
    return value


def _sanitize_metadata_value(value):
    """Deep-copy `value` while dropping numpy arrays and normalizing numpy
    scalars/Paths, in a single recursive pass.

    Equivalent in net effect to `_deserialize_cache_value(_serialize_cache_value(value))`,
    but without round-tripping every value (including plain scalars that need
    no conversion at all) through a JSON-style intermediate form. That
    round-trip was the dominant cost of loading a folder's spectroscopy
    metadata (datetime values were being formatted to ISO strings and
    immediately re-parsed back to the exact same datetime, for example).
    """
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, np.generic):
        return value.item()
    if isinstance(value, np.ndarray):
        return None
    if isinstance(value, dict):
        out = {}
        for key, item in value.items():
            sanitized = _sanitize_metadata_value(item)
            if sanitized is not None:
                out[str(key)] = sanitized
        return out
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            sanitized = _sanitize_metadata_value(item)
            if sanitized is not None:
                out.append(sanitized)
        return out
    return value


def _spec_channel_names(spec) -> list[str]:
    names = []
    channels = spec.get("channels") or {}
    if isinstance(channels, dict):
        names.extend(str(name) for name in channels.keys() if str(name).strip())
    if not names:
        names.extend(str(name) for name in (spec.get("available_channels") or []) if str(name).strip())
    deduped = []
    seen = set()
    for name in names:
        if name in seen:
            continue
        seen.add(name)
        deduped.append(name)
    return deduped


def _spec_points_per_trace(spec) -> int | None:
    trace_length = spec.get("trace_length")
    if trace_length is not None:
        try:
            return int(trace_length)
        except Exception:
            pass
    vals = spec.get("V")
    if vals is not None:
        try:
            arr = np.asarray(vals)
            if arr.size:
                return int(arr.size)
        except Exception:
            pass
    channels = spec.get("channels") or {}
    if isinstance(channels, dict):
        for values in channels.values():
            try:
                arr = np.asarray(values)
                if arr.size:
                    return int(arr.size)
            except Exception:
                continue
    return None


def _spec_has_payload_data(spec) -> bool:
    try:
        vals = spec.get("V")
        if vals is not None and np.asarray(vals).size:
            return True
    except Exception:
        pass
    try:
        alt_vals = spec.get("AltAxis")
        if alt_vals is not None and np.asarray(alt_vals).size:
            return True
    except Exception:
        pass
    channels = spec.get("channels") or {}
    if isinstance(channels, dict):
        for values in channels.values():
            try:
                if values is not None and np.asarray(values).size:
                    return True
            except Exception:
                continue
    for axis in spec.get("AxisChoices") or []:
        if not isinstance(axis, dict):
            continue
        try:
            if np.asarray(axis.get("values", [])).size:
                return True
        except Exception:
            continue
    return False


def _payload_specs_usable(specs) -> bool:
    specs = list(specs or [])
    if not specs:
        return False
    return any(_spec_has_payload_data(spec) for spec in specs)


_SPEC_METADATA_SIMPLE_SCALAR_TYPES = (str, int, float, bool)


def _spec_metadata_entry(spec):
    entry = {}
    spec_dict = dict(spec or {})
    for key in _SPECTRO_METADATA_KEYS:
        if key not in spec_dict:
            continue
        value = spec_dict.get(key)
        if key == "AxisChoices":
            axes = []
            for axis in value or []:
                if not isinstance(axis, dict):
                    continue
                axis_meta = {}
                for axis_key in ("key", "label", "unit"):
                    axis_val = axis.get(axis_key)
                    if axis_val not in (None, ""):
                        axis_meta[axis_key] = axis_val
                if axis_meta:
                    axes.append(axis_meta)
            if axes:
                entry["AxisChoices"] = axes
            continue
        # Most metadata values are already plain, cache-safe scalars
        # (str/int/float/bool) needing no conversion at all; datetimes also
        # need none here (only the on-disk manifest form needs the ISO-string
        # round trip). Skipping straight to the value, and using the
        # single-pass sanitizer for the remaining container/numpy/Path cases,
        # is what turned this from the dominant cost of loading a folder's
        # spectroscopy cache (~2900 specs x ~55 keys each) into a minor one.
        if isinstance(value, _SPEC_METADATA_SIMPLE_SCALAR_TYPES) or isinstance(value, datetime):
            entry[key] = value
            continue
        sanitized = _sanitize_metadata_value(value)
        if sanitized is not None:
            entry[key] = sanitized
    axis_choices = spec_dict.get("AxisChoices")
    if axis_choices:
        axes = []
        for axis in axis_choices or []:
            if not isinstance(axis, dict):
                continue
            axis_meta = {}
            for axis_key in ("key", "label", "unit"):
                axis_val = axis.get(axis_key)
                if axis_val not in (None, ""):
                    axis_meta[axis_key] = axis_val
            if axis_meta:
                axes.append(axis_meta)
        if axes:
            entry["AxisChoices"] = axes
    entry["available_channels"] = _spec_channel_names(spec)
    trace_length = _spec_points_per_trace(spec)
    if trace_length is not None:
        entry["trace_length"] = int(trace_length)
    entry["_payload_hydrated"] = False
    return entry


def _spec_metadata_list(specs):
    return [_spec_metadata_entry(spec) for spec in list(specs or [])]


def _restore_spec_metadata(entry):
    # Mirrors _spec_metadata_entry's fast path on the save side (see its
    # docstring): most values are already plain, cache-safe scalars needing
    # no conversion - _deserialize_cache_value's own body is a no-op for
    # those (falls through dict/list checks straight to `return value`), so
    # skipping the call for them entirely is exactly equivalent, just
    # without the isinstance checks and recursive-call overhead repeated
    # ~54x per spec. Only dict/list values (site_channels, AxisChoices, the
    # {"__datetime__": ...} markers on time/display_time, etc.) need the
    # real recursive pass. This was the dominant remaining cost of loading a
    # folder's spectroscopy manifest (measured ~54 recursive calls/spec on a
    # real 17885-spec manifest).
    entry = entry or {}
    spec = {}
    for key, value in entry.items():
        if isinstance(value, _SPEC_METADATA_SIMPLE_SCALAR_TYPES):
            spec[key] = value
        else:
            spec[key] = _deserialize_cache_value(value)
    spec["_payload_hydrated"] = bool(spec.get("_payload_hydrated", False))
    return spec


def _restore_spec_metadata_list(entry):
    """Restore a manifest entry's "specs" list, merging back any
    per-file-constant fields hoisted out into "file_meta" at write time
    (see _hoist_constant_spec_fields - a real .3ds grid entry had ~51% of
    its per-spec bytes exactly this kind of duplication: image_key,
    image_path, channel_name, AxisLabel, grid_rows/grid_cols, etc. repeated
    identically on every single grid point). Each returned spec is a fully
    independent dict - file_meta's contribution is deep-copied per spec so
    a mutable field (e.g. shared_image_keys, a list) can never be silently
    shared and mutated across every point in a grid."""
    entry = entry or {}
    spec_entries = entry.get("specs") or []
    file_meta = entry.get("file_meta")
    if not file_meta:
        return [_restore_spec_metadata(spec_entry) for spec_entry in spec_entries]
    restored_file_meta = _restore_spec_metadata(file_meta)
    return [
        {**copy.deepcopy(restored_file_meta), **_restore_spec_metadata(spec_entry)}
        for spec_entry in spec_entries
    ]


def _restore_spectro_payload_specs(entries):
    specs = []
    for entry_dict in entries or []:
        spec = dict(entry_dict)
        if "channels" in spec and isinstance(spec["channels"], dict):
            spec["channels"] = {k: np.array(v) for k, v in spec["channels"].items()}
        if "V" in spec:
            spec["V"] = np.array(spec["V"])
        spec["available_channels"] = _spec_channel_names(spec)
        trace_length = _spec_points_per_trace(spec)
        if trace_length is not None:
            spec["trace_length"] = int(trace_length)
        spec["_payload_hydrated"] = True
        specs.append(spec)
    return specs


def _clone_payload_spec_entry(spec):
    clone = dict(spec or {})
    channels = spec.get("channels")
    if isinstance(channels, dict):
        clone["channels"] = {
            key: (np.array(value) if value is not None else value)
            for key, value in channels.items()
        }
    if "V" in spec:
        try:
            clone["V"] = np.array(spec["V"])
        except Exception:
            clone["V"] = spec.get("V")
    axis_choices = spec.get("AxisChoices")
    if isinstance(axis_choices, (list, tuple)):
        rebuilt = []
        for axis in axis_choices:
            if not isinstance(axis, dict):
                continue
            axis_clone = dict(axis)
            if "values" in axis:
                try:
                    axis_clone["values"] = np.array(axis.get("values"))
                except Exception:
                    axis_clone["values"] = axis.get("values")
            rebuilt.append(axis_clone)
        clone["AxisChoices"] = rebuilt
    clone["available_channels"] = _spec_channel_names(clone)
    clone["_payload_hydrated"] = True
    return clone


def _spec_identity_token(spec):
    base = _normalize_spectro_path_key(spec.get("path") or "")
    matrix_index = spec.get("matrix_index")
    if matrix_index is not None:
        return f"{base}#idx:{matrix_index}"
    point_index = spec.get("matrix_point_index")
    if point_index is not None:
        return f"{base}#pt:{point_index}"
    x_val = spec.get("x")
    y_val = spec.get("y")
    if x_val is not None or y_val is not None:
        try:
            return f"{base}#pos:{round(float(x_val), 6)}:{round(float(y_val), 6)}"
        except Exception:
            return f"{base}#pos:{x_val}:{y_val}"
    order_idx = spec.get("order_idx")
    if order_idx is not None:
        return f"{base}#order:{order_idx}"
    return base


def _merge_payload_into_spec(target, payload):
    if target is payload:
        return target
    # off_frame_direction/off_frame_distance_nm are computed once by
    # _assign_spectros_to_images and meant to be authoritative everywhere
    # downstream (see CLAUDE.md) - but None is itself a meaningful,
    # deliberately-computed result here ("checked, and it's confirmed not
    # off-frame"), not "never set". The generic `preserved` dict below skips
    # None values (right for every other field, where None genuinely means
    # "not applicable yet"), so these two need their own None-safe
    # preservation - captured before target.clear() and re-applied
    # unconditionally afterward, but only when the key actually existed
    # (so a spec that was truly never assigned stays that way, and
    # _map_spec_to_pixels's "off-frame status unknown -> use the fallback"
    # branch still applies to it, not just to unhydrated/never-scanned specs).
    # A spectrum the folder scan classified as a single (no matrix_index)
    # stays one: payloads parsed or cached before the parser stopped
    # guessing an index from the file name ("..._0007.dat" -> 7) would
    # otherwise turn it into a one-point grid on the preview once opened.
    scanned_single = target.get("matrix_index") is None and not target.get("matrix_dataset")
    had_off_frame_direction = "off_frame_direction" in target
    had_off_frame_distance = "off_frame_distance_nm" in target
    off_frame_direction_val = target.get("off_frame_direction")
    off_frame_distance_val = target.get("off_frame_distance_nm")
    preserved = {
        # grid_row/grid_col are derived once at scan time by
        # _ensure_grid_indices (from matrix_index, for formats like Nanonis
        # .3ds whose own raw parser never sets them) - a fresh re-parse via
        # hydrate_spectro_file never re-runs that derivation, so without
        # preserving these here, opening a lazily-loaded grid (which
        # triggers exactly this hydration path) silently wiped grid_row/
        # grid_col back to missing on every point. Confirmed on real data:
        # most call sites happen to fall back to re-deriving the same values
        # from matrix_index anyway, but at least one (_map_spec_by_grid,
        # main_window.py) does not and just silently no-ops - real,
        # if usually invisible, data loss on every hydration.
        "grid_row": target.get("grid_row"),
        "grid_col": target.get("grid_col"),
        "assignment_override_image_key": target.get("assignment_override_image_key"),
        "image_key": target.get("image_key"),
        "image_path": target.get("image_path"),
        "primary_image_key": target.get("primary_image_key"),
        "shared_image_keys": target.get("shared_image_keys"),
        "shared_repeat_assignment": target.get("shared_repeat_assignment"),
        "assignment_reason": target.get("assignment_reason"),
        "assignment_reason_label": target.get("assignment_reason_label"),
        "assignment_confidence": target.get("assignment_confidence"),
        "assignment_summary": target.get("assignment_summary"),
        "display_time": target.get("display_time"),
        "site_key": target.get("site_key"),
        "site_image_key": target.get("site_image_key"),
        "site_display": target.get("site_display"),
        "site_summary": target.get("site_summary"),
        "site_member_count": target.get("site_member_count"),
        "site_trace_count": target.get("site_trace_count"),
        "site_channel_count": target.get("site_channel_count"),
        "site_channels": target.get("site_channels"),
        "site_has_matrix": target.get("site_has_matrix"),
        "site_has_z_stack": target.get("site_has_z_stack"),
        "site_z_label": target.get("site_z_label"),
        "site_z_min_nm": target.get("site_z_min_nm"),
        "site_z_max_nm": target.get("site_z_max_nm"),
        "site_x_nm": target.get("site_x_nm"),
        "site_y_nm": target.get("site_y_nm"),
        "xy_stack_summary": target.get("xy_stack_summary"),
        "xy_stack_display": target.get("xy_stack_display"),
        "xy_stack_count": target.get("xy_stack_count"),
        "xy_stack_key": target.get("xy_stack_key"),
        "xy_stack_z_level_nm": target.get("xy_stack_z_level_nm"),
        # Set by consolidate_matrix_copies across files, not by the parser.
        "matrix_copy_paths": target.get("matrix_copy_paths"),
    }
    target.clear()
    target.update(payload)
    if scanned_single and not payload.get("matrix_dataset") and payload.get("source") != "nanonis_3ds":
        target["matrix_index"] = None
    for key, value in preserved.items():
        if value not in (None, "", []):
            target[key] = value
    if had_off_frame_direction:
        target["off_frame_direction"] = off_frame_direction_val
    if had_off_frame_distance:
        target["off_frame_distance_nm"] = off_frame_distance_val
    target["available_channels"] = _spec_channel_names(target)
    trace_length = _spec_points_per_trace(target)
    if trace_length is not None:
        target["trace_length"] = int(trace_length)
    target["_payload_hydrated"] = True
    return target


def _load_spectro_manifest(cache_dir: Path | None):
    if cache_dir is None:
        return {}
    manifest_path = cache_dir / _SPECTRO_MANIFEST_FILE
    if not manifest_path.exists():
        return {}
    try:
        with open(manifest_path, "r", encoding="utf-8") as handle:
            payload = json.load(handle)
        if int(payload.get("version", 0)) != _SPECTRO_MANIFEST_VERSION:
            return {}
        entries = payload.get("entries")
        if not isinstance(entries, dict):
            return {}
        return entries
    except Exception:
        return {}


def _save_spectro_manifest(cache_dir: Path | None, manifest_entries: dict):
    if cache_dir is None:
        return
    try:
        cache_dir.mkdir(parents=True, exist_ok=True)
        manifest_path = cache_dir / _SPECTRO_MANIFEST_FILE
        payload = {
            "version": _SPECTRO_MANIFEST_VERSION,
            "saved_at": datetime.now(timezone.utc).replace(tzinfo=None).isoformat(),
            "entries": manifest_entries,
        }
        with open(manifest_path, "w", encoding="utf-8") as handle:
            # Not meant to be human-read; on a real folder this file was
            # 49.6MB pretty-printed vs 34.7MB compact (40% smaller) and
            # json.dump was 5x faster (666ms vs 3333ms measured).
            json.dump(payload, handle, separators=(',', ':'))
    except Exception:
        pass


def save_spectro_manifest_snapshot(folder: Path | None, manifest_entries: dict):
    try:
        folder_path = Path(folder) if folder else None
    except Exception:
        folder_path = None
    if folder_path is None:
        return
    cache_dir = folder_path / ".sxmviewer_spectro_cache"
    _save_spectro_manifest(cache_dir, manifest_entries or {})


def _manifest_entry_valid(entry, *, mtime: float, fsize: int) -> bool:
    if not isinstance(entry, dict):
        return False
    meta_mtime = entry.get("mtime")
    meta_size = entry.get("size")
    if meta_mtime is None or meta_size is None:
        return False
    try:
        drift = abs(float(meta_mtime) - float(mtime))
    except Exception:
        return False
    try:
        size_ok = int(meta_size) == int(fsize)
    except Exception:
        return False
    return drift <= _SPECTRO_CACHE_MTIME_TOLERANCE and size_ok


def collect_folder_image_paths(viewer, folder: Path) -> list[Path]:
    """Return the image header files implied by a folder load."""
    folder = Path(folder)
    txts = sorted(folder.glob("*.txt"))
    if getattr(viewer, "convert_nanonis_enabled", True):
        t_conv0 = time.perf_counter()
        converted = convert_nanonis(folder)
        conv_ms = (time.perf_counter() - t_conv0) * 1000.0
        if converted:
            txts = sorted(list(txts) + list(converted), key=lambda p: str(p).lower())
            log_status(f"Converted {len(converted)} Nanonis scan(s)")
            log_status(
                f"[Perf] Nanonis conversion: {conv_ms:.0f} ms total, "
                f"{conv_ms / max(1, len(converted)):.1f} ms/file avg"
            )
    else:
            log_status("Skipping Nanonis .sxm conversion (disabled in config)")
    if getattr(viewer, "convert_wsxm_enabled", True):
        t_conv0 = time.perf_counter()
        converted = convert_wsxm(folder)
        conv_ms = (time.perf_counter() - t_conv0) * 1000.0
        if converted:
            txts = sorted(list(txts) + list(converted), key=lambda p: str(p).lower())
            log_status(f"Converted {len(converted)} WSxM scan(s)")
            log_status(
                f"[Perf] WSxM conversion: {conv_ms:.0f} ms total, "
                f"{conv_ms / max(1, len(converted)):.1f} ms/file avg"
            )
    else:
        log_status("Skipping WSxM .wsxm conversion (disabled in config)")
    return txts


def classify_dropped_paths(viewer, paths):
    """Split explicit drops into image headers and spectroscopy files."""
    image_paths = []
    spectro_paths = []
    seen = set()
    for raw in paths or []:
        path = Path(raw)
        if not path.exists() or path.is_dir():
            continue
        try:
            key = str(path.resolve()).lower()
        except Exception:
            key = str(path).lower()
        if key in seen:
            continue
        seen.add(key)
        suffix = path.suffix.lower()
        if suffix in {".dat", ".3ds"}:
            spectro_paths.append(path)
            continue
        if suffix in {".sxm", ".wsxm"}:
            image_paths.append(path)
            continue
        if suffix == ".txt":
            try:
                _header, fds = parse_header(path)
            except Exception:
                fds = []
            header_like = bool(fds) and any(
                str(fd.get("FileName") or "").strip() for fd in fds
            )
            if header_like:
                image_paths.append(path)
            else:
                spectro_paths.append(path)
    return image_paths, spectro_paths


def _collect_explicit_image_paths(viewer, paths) -> list[Path]:
    """Return header files for an explicit file drop without scanning the folder."""
    collected: list[Path] = []
    sxm_paths = []
    wsxm_paths = []
    seen = set()
    for raw in paths or []:
        path = Path(raw)
        if not path.exists() or path.is_dir():
            continue
        try:
            key = str(path.resolve()).lower()
        except Exception:
            key = str(path).lower()
        if key in seen:
            continue
        seen.add(key)
        suffix = path.suffix.lower()
        if suffix == ".txt":
            collected.append(path)
        elif suffix == ".sxm":
            sxm_paths.append(path)
        elif suffix == ".wsxm":
            wsxm_paths.append(path)
    if sxm_paths:
        if getattr(viewer, "convert_nanonis_enabled", True):
            converted = convert_nanonis_files(sxm_paths)
            if converted:
                collected.extend(converted)
        else:
            log_status("Skipping Nanonis .sxm conversion (disabled in config)")
    if wsxm_paths:
        if getattr(viewer, "convert_wsxm_enabled", True):
            converted = convert_wsxm_files(wsxm_paths)
            if converted:
                collected.extend(converted)
        else:
            log_status("Skipping WSxM .wsxm conversion (disabled in config)")
    return sorted(collected, key=lambda p: str(p).lower())


def _auto_popup_wsxm_series(viewer, keys):
    """Open each WSxM-session image in its own popup, mirroring how WSxM
    itself presents a session as separate windows rather than a single
    shared preview pane. Reuses the exact same show-then-copy-into-popup
    dance as a manual thumbnail double-click (`handle_thumbnail_double_
    clicked` in thumbnail_controller.py) so these popups behave identically
    to ones the user opens by hand - undo/redo, drag, close, etc. all work
    the same way. Runs after thumbnails exist (called from the deferred
    `_finish_load_ui`), since `show_file_channel` needs the channel dropdown
    and thumbnail state already populated.
    """
    for key in keys:
        try:
            header, fds = viewer.headers.get(key, (None, None))
            if not header or not fds:
                continue
            viewer.show_file_channel(key, 0)
            views = getattr(viewer.preview_canvas, "views", None)
            if not views:
                continue
            copied = [viewer._copy_view_for_popup(v) for v in views]
            title = viewer._friendly_view_title(views[0], default=Path(key).name)
            dlg = viewer._spawn_preview_popup(copied, title=title)
            if dlg is not None:
                try:
                    dlg.move(viewer._next_popup_pos())
                except Exception:
                    pass
        except Exception:
            continue


def load_files(
    viewer,
    files,
    folder_hint: Path | None = None,
    source_label: str = "files",
    *,
    append: bool = False,
    refresh_spectros: bool = True,
):
    files = [Path(p) for p in (files or []) if p]
    if not files:
        return
    log_status(f"Loading {source_label}: {len(files)} file(s)")
    t0 = time.perf_counter()
    viewer._update_toolbar_actions(False)
    prev_last_dir = getattr(viewer, 'last_dir', None)
    existing_files = list(getattr(viewer, "files", []) or []) if append else []
    existing_headers = dict(getattr(viewer, "headers", {}) or {}) if append else None
    folder = Path(folder_hint) if folder_hint is not None else None
    if folder is None:
        parents = {p.parent for p in files if p.parent}
        if len(parents) == 1:
            folder = next(iter(parents))
        # Mixed-folder drops should not force a synthetic root path into the UI.
    if folder is not None:
        viewer.last_dir = folder
        try:
            viewer.path_le.setText(str(folder))
        except Exception:
            pass
        viewer.config['last_dir'] = str(folder)
        viewer._record_recent_dir(folder)

    txts = _collect_explicit_image_paths(viewer, files)
    log_status(f"Found {len(txts)} header file(s)")
    if append:
        merged_files = []
        seen = set()
        for path in existing_files + txts:
            key = str(path)
            if key in seen:
                continue
            seen.add(key)
            merged_files.append(path)
        viewer.files = merged_files
        viewer.headers = existing_headers if existing_headers is not None else viewer.headers
    else:
        viewer.files = txts
        viewer.headers.clear()
        viewer._invalidate_thumbnail_cache()
        viewer._invalidate_channel_cache()
        viewer.thumb_multi_select = set()
    cache_hits = 0
    cache_miss = 0
    # One batched lookup for the folder instead of reading every header ever
    # cached; new/changed headers are written back in one transaction.
    store = getattr(viewer, "header_cache_store", None)
    pending = [t for t in txts if not (append and str(t) in (existing_headers or {}))]
    cached_headers = store.lookup_many(pending) if store is not None else {}
    to_store = []
    for t in pending:
        key = str(t)
        cached = cached_headers.get(key)
        if cached:
            hdr, fds = cached
            cache_hits += 1
        else:
            try:
                hdr, fds = parse_header(t)
                cache_miss += 1
            except Exception:
                continue
            try:
                to_store.append((t, Path(t).stat().st_mtime, hdr, fds))
            except Exception:
                pass
        viewer.headers[key] = (hdr, fds)
    if store is not None:
        store.store_many(to_store)
        store.prune_folders({Path(t).parent for t in txts}, keep_paths=txts)
    log_status(f"Headers loaded (hits={cache_hits}, miss={cache_miss})")
    wsxm_popup_keys = []
    if getattr(viewer, "wsxm_auto_popup_enabled", True):
        for t in txts:
            key = str(t)
            header, fds = viewer.headers.get(key, (None, None))
            if header and fds and header.get("WsxmSessionFile"):
                wsxm_popup_keys.append(key)
    if not viewer.headers:
        viewer.meta_box.setPlainText("No valid .txt headers found")
        viewer.clear_thumbs(); return
    viewer._build_image_timestamp_index()
    viewer._rebuild_frame_map_entries()
    t_headers = time.perf_counter()

    # build channel dropdown from first header
    first_key = next(iter(viewer.headers))
    _, first_fds = viewer.headers[first_key]
    labels = []
    for idx, fd in enumerate(first_fds):
        cap = fd.get('Caption', fd.get('FileName', f"chan{idx}"))
        labels.append(f"{idx}: {cap}")
    max_channels = max(len(v[1]) for v in viewer.headers.values())
    if max_channels > len(labels):
        for idx in range(len(labels), max_channels):
            labels.append(f"{idx}: chan{idx}")

    viewer.channel_dropdown.blockSignals(True)
    viewer.channel_dropdown.clear()
    for lab in labels:
        viewer.channel_dropdown.addItem(lab)
        viewer.channel_dropdown.setItemData(viewer.channel_dropdown.count()-1, lab, QtCore.Qt.ToolTipRole)
    viewer.channel_dropdown.setMinimumWidth(240)
    if 0 <= viewer.last_channel_index < viewer.channel_dropdown.count():
        viewer.channel_dropdown.setCurrentIndex(viewer.last_channel_index)
    else:
        viewer.last_channel_index = 0; viewer.channel_dropdown.setCurrentIndex(0)
    viewer.channel_dropdown.setEnabled(True)
    viewer.channel_dropdown.blockSignals(False)
    try:
        viewer._sync_channel_nav_buttons()
    except Exception:
        pass

    # set cmaps
    try: viewer.thumb_cmap_combo.setCurrentText(viewer.thumb_cmap)
    except: pass
    try: viewer.preview_cmap_combo.setCurrentText(viewer.preview_cmap)
    except: pass
    # set icon sizes for cmap combos
    try:
        viewer.thumb_cmap_combo.setIconSize(QtCore.QSize(96, 14))
        viewer.preview_cmap_combo.setIconSize(QtCore.QSize(96, 14))
    except Exception:
        pass

    # auto-detect tags for files not already tagged (can be disabled via config)
    should_tag = getattr(viewer, "auto_detect_tags", True)
    if should_tag:
        log_status("Auto-detecting tags...")
        viewer._auto_detect_tags_for_folder()
    else:
        log_status("Skipping auto-detect tags (disabled in config)")
    t_tags = time.perf_counter()

    if refresh_spectros:
        # Keep spectroscopy folder aligned only when opening a real folder.
        if folder is not None:
            try:
                spec_path = Path(getattr(viewer, 'spec_folder_path', folder))
            except Exception:
                spec_path = folder
            auto_follow = False
            if not spec_path.exists():
                auto_follow = True
            elif prev_last_dir and spec_path.resolve() == Path(prev_last_dir).resolve():
                auto_follow = True
            if auto_follow:
                viewer.spec_folder_path = folder
                viewer.config['spectra_folder'] = str(folder)
                save_config(viewer.config)
                try:
                    viewer.spec_folder_le.setText(str(folder))
                except Exception:
                    pass

        defer_spectros = bool(
            getattr(viewer, "lazy_spectros_enabled", False)
            and source_label == "folder"
        )
        if defer_spectros:
            log_status("Deferring spectroscopy references until after initial folder load...")
            viewer._spectros_loaded = False
            viewer._spectros_pending = True
            viewer._spectros_loading = False
            viewer.spectros = []
            viewer.matrix_spectros = []
            viewer.matrix_datasets = {}
            viewer.spectros_by_image = defaultdict(list)
            viewer.files_with_matrix = set()
            viewer.files_with_spectra = set()
            try:
                viewer._clear_multi_spec_selection()
            except Exception:
                pass
            try:
                viewer._update_spectro_stats_label()
            except Exception:
                pass
            if hasattr(viewer, "_schedule_pending_spectro_load"):
                try:
                    viewer._schedule_pending_spectro_load(delay_ms=1200)
                except Exception:
                    pass
        else:
            log_status("Loading spectroscopy references...")
            viewer._spectros_pending = False
            viewer._reload_spectros(refresh=False)
        t_specs = time.perf_counter()
    else:
        log_status("Skipping spectroscopy reload for explicit file drop")
        t_specs = time.perf_counter()

    def _finish_load_ui():
        viewer.populate_thumbnails_for_channel(viewer.channel_dropdown.currentIndex())
        if wsxm_popup_keys:
            _auto_popup_wsxm_series(viewer, wsxm_popup_keys)
    QtCore.QTimer.singleShot(0, _finish_load_ui)
    # Refresh toolbar action state now that files are loaded: no image is
    # previewed yet (that path passes True), but the folder report only needs
    # a loaded folder, so this enables it without requiring a thumbnail click.
    try:
        viewer._update_toolbar_actions(False)
    except Exception:
        pass
    log_status(f"{source_label.capitalize()} load complete.")
    log_status(
        f"[Perf] Load stages: headers { (t_headers - t0)*1000:.0f} ms | "
        f"tags { (t_tags - t_headers)*1000:.0f} ms | "
        f"spectros { (t_specs - t_tags)*1000:.0f} ms | "
        f"total { (t_specs - t0)*1000:.0f} ms"
    )


def load_folder(viewer, folder:Path):
    folder = Path(folder)
    log_status(f"Loading folder: {folder}")
    files = collect_folder_image_paths(viewer, folder)
    return load_files(viewer, files, folder_hint=folder, source_label="folder")


def load_spectroscopy_files(viewer, files, folder_hint: Path | None = None, *, append: bool = True, refresh: bool = True):
    files = [Path(p) for p in (files or []) if p]
    if not files:
        return
    log_status(f"Loading spectroscopy files: {len(files)} file(s)")
    prev_specs = list(getattr(viewer, "spectros", []) or []) if append else []
    prev_matrix = dict(getattr(viewer, "matrix_datasets", {}) or {}) if append else {}
    t0 = time.perf_counter()
    viewer._update_toolbar_actions(False)
    if folder_hint is not None:
        try:
            viewer.last_dir = Path(folder_hint)
            viewer.config["last_dir"] = str(viewer.last_dir)
            viewer._record_recent_dir(viewer.last_dir)
        except Exception:
            pass
    scan_folder = Path(folder_hint) if folder_hint is not None else None
    if scan_folder is not None and not scan_folder.exists():
        scan_folder = None
    new_specs, spec_stats = _scan_spectros(
        viewer,
        scan_folder,
        files=files,
        image_paths=[str(p) for p in getattr(viewer, "files", []) or []],
        image_meta=getattr(viewer, "image_meta", None),
    )
    if append:
        merged_specs = prev_specs + list(new_specs or [])
    else:
        merged_specs = list(new_specs or [])
    if append:
        # A .dat and its SXM Matrix copy may arrive in different loads.
        _consolidate_matrix_points(merged_specs)
    # Rebuild the session cache from the merged spectroscopy set.
    viewer.spectros = merged_specs
    merged_matrix = dict(prev_matrix)
    for key, ds in (getattr(viewer, "matrix_datasets", {}) or {}).items():
        if key in merged_matrix:
            try:
                merged_matrix[key].channels.extend(list(getattr(ds, "channels", []) or []))
            except Exception:
                merged_matrix[key] = ds
        else:
            merged_matrix[key] = ds
    viewer.matrix_datasets = merged_matrix
    viewer._spectros_loaded = False
    viewer._spectros_pending = False
    viewer._assign_spectros_to_images()
    try:
        refresh_spectro_manifest_from_viewer(viewer)
    except Exception:
        pass
    viewer.matrix_spectros = [spec for spec in viewer.spectros if spec.get('matrix_index') is not None]
    viewer._update_spectro_stats_label(spec_stats)
    viewer._spectros_loaded = True
    viewer._update_matrix_summary_banner()
    if refresh:
        viewer.populate_thumbnails_for_channel(viewer.channel_dropdown.currentIndex())
        if viewer.last_preview:
            try:
                viewer.show_file_channel(viewer.last_preview[0], viewer.last_preview[1])
            except Exception:
                pass
    scan_ms = (time.perf_counter() - t0) * 1000.0
    log_status(f"[Perf] Spectroscopy files: {scan_ms:.0f} ms | appended={append}")
    return merged_specs


@lru_cache(maxsize=4096)
def _resolve_effective_mtime_cached(path_str: str) -> float:
    path = Path(path_str)
    try:
        meta_path = path.parent / "meta.json"
        if meta_path.exists():
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
            src_mtime = meta.get("mtime")
            if src_mtime is not None:
                return float(src_mtime)
    except Exception:
        pass
    return path.stat().st_mtime


def _resolve_effective_mtime(path: Path | str) -> float:
    """Real-world mtime for time-based image sorting/matching (used for
    'sort by file time' mode and as a tie-breaker for ambiguous header dates).

    For a Nanonis-converted header, the header .txt file's own on-disk mtime
    is when the conversion cache was last (re)written - completely unrelated
    to acquisition time, and it changes every time the cache gets rebuilt
    (e.g. after a cache-version bump or a stale/missing cache), which used to
    make every converted image look like it was acquired "now". The converter
    writes a sibling meta.json recording the ORIGINAL .sxm source file's
    mtime at conversion time (providers/nanonis/adapter.py); prefer that
    when present. Native (non-Nanonis) headers have no such sidecar and fall
    through to the plain file mtime unchanged.

    Cached: this is queried per-file on every thumbnail repopulate when
    sorting by date (star/filter/tag changes, dialog closes, ...), so an
    uncached version means re-reading and re-parsing meta.json off disk for
    every image on every single repopulate. Nanonis cache paths already
    embed a content hash, so a changed file gets a brand-new path rather than
    reusing this one - a plain path-keyed cache is safe for the session."""
    return _resolve_effective_mtime_cached(str(Path(path)))


def _parse_header_datetime(viewer, header, path: Path | str | None = None):
    """Return a sortable key (float timestamp) parsed from header Date/Time if possible; otherwise 0.0.
    Accepts common formats and uses file mtime as a tie-breaker for ambiguous day/month formats."""
    try:
        if path and getattr(viewer, "image_time_source", None) == "mtime":
            try:
                return _resolve_effective_mtime(path)
            except Exception:
                pass
        date = str(header.get('Date', '') or '').strip()
        time = str(header.get('Time', '') or '').strip()
        if not date and not time:
            return 0.0
        candidates = []
        if date and time:
            candidates.append(f"{date} {time}")
        if date:
            candidates.append(date)
        fmts = [
            '%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y/%m/%d %H:%M:%S',
            '%m/%d/%Y %H:%M:%S', '%m/%d/%Y %H:%M', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M',
            '%d-%m-%Y %H:%M:%S', '%d-%m-%Y %H:%M',
            '%Y-%m-%d', '%d/%m/%Y', '%m/%d/%Y'
        ]
        parsed = []
        for s in candidates:
            for fmt in fmts:
                try:
                    dt = datetime.strptime(s, fmt)
                    parsed.append(dt)
                except Exception:
                    continue
        if not parsed:
            return 0.0
        file_dt = None
        if path:
            try:
                file_dt = datetime.fromtimestamp(_resolve_effective_mtime(path))
            except Exception:
                file_dt = None
        if file_dt:
            parsed.sort(key=lambda dt: abs((dt - file_dt).total_seconds()))
        return parsed[0].timestamp()
    except Exception:
        return 0.0


def _load_spectro_disk_payload(cache_dir: Path | None, base_folder: Path | None, filepath: Path, mtime: float, fsize: int):
    if not cache_dir or not cache_dir.exists():
        return None, None
    candidate_paths = [
        _spectro_payload_paths(cache_dir, base_folder, filepath, legacy=False),
        _spectro_payload_paths(cache_dir, base_folder, filepath, legacy=True),
    ]
    seen = set()
    for meta_file, data_file, cache_key in candidate_paths:
        token = (str(meta_file), str(data_file))
        if token in seen:
            continue
        seen.add(token)
        if not meta_file.exists() or not data_file.exists():
            continue
        try:
            with open(meta_file, "r", encoding="utf-8") as handle:
                cache_meta = json.load(handle)
            if not _manifest_entry_valid(cache_meta, mtime=mtime, fsize=fsize):
                continue
            if ("matrix" in filepath.name.lower()
                    and cache_meta.get("matrix_parser_version") != _SPECTRO_MATRIX_PARSER_VERSION):
                continue
            cache_data = np.load(data_file, allow_pickle=True)
            specs = _restore_spectro_payload_specs(cache_data)
            return specs, {
                "payload_meta": meta_file.name,
                "payload_data": data_file.name,
                "cache_key": cache_key,
                "stored_unusable": (
                    cache_meta.get("payload_usable") is False
                    and cache_meta.get("cache_format_version") == _SPECTRO_DISK_CACHE_VERSION
                ),
            }
        except Exception:
            continue
    return None, None


def _store_spectro_disk_payload(cache_dir: Path | None, base_folder: Path | None, filepath: Path, mtime: float, fsize: int, specs):
    if not cache_dir:
        return None
    try:
        cache_dir.mkdir(parents=True, exist_ok=True)
        meta_file, data_file, cache_key = _spectro_payload_paths(cache_dir, base_folder, filepath, legacy=False)
        cache_meta = {
            "filename": filepath.name,
            "mtime": float(mtime),
            "size": int(fsize),
            "cached_at": datetime.now(timezone.utc).replace(tzinfo=None).isoformat(),
            "spec_count": len(specs or []),
            # Recorded so cache reads can tell "this file genuinely has no
            # drawable data" (serve from cache) apart from "a usable payload
            # got corrupted" (re-parse to heal).
            "payload_usable": bool(_payload_specs_usable(specs)),
            "cache_format_version": _SPECTRO_DISK_CACHE_VERSION,
            "matrix_parser_version": _SPECTRO_MATRIX_PARSER_VERSION,
            "relative_path": _spectro_relative_key(base_folder, filepath),
        }
        with open(meta_file, "w", encoding="utf-8") as handle:
            json.dump(cache_meta, handle, separators=(',', ':'))
        serializable_specs = []
        for spec in specs or []:
            entry = dict(spec)
            if "channels" in entry and isinstance(entry["channels"], dict):
                entry["channels"] = {
                    key: (value.tolist() if hasattr(value, "tolist") else value)
                    for key, value in entry["channels"].items()
                }
            if "V" in entry and hasattr(entry["V"], "tolist"):
                entry["V"] = entry["V"].tolist()
            serializable_specs.append(entry)
        np.save(data_file, np.array(serializable_specs, dtype=object), allow_pickle=True)
        return {
            "payload_meta": meta_file.name,
            "payload_data": data_file.name,
            "cache_key": cache_key,
        }
    except Exception as exc:
        try:
            log_status(f"  - spectroscopy cache store failed: {exc}")
        except Exception:
            pass
        return None


def _hoist_constant_spec_fields(spec_entries):
    """Split a list of already-serialized (_serialize_cache_value'd) spec
    metadata dicts into (file_meta, trimmed_specs): any key whose value is
    identical across every spec in the file gets pulled out once into
    file_meta and removed from each individual spec dict, instead of being
    duplicated once per point. Real .3ds grid files had ~51% of their
    per-spec manifest bytes be exactly this kind of duplication (image_key,
    image_path, channel_name, AxisLabel, grid_rows/grid_cols, ...
    identical on every grid point). Equality is checked explicitly per key
    (not assumed from a hardcoded list) so a field that happens to vary for
    some file - e.g. site_key, which encodes each point's own XY position -
    is never incorrectly hoisted; reconstruction (_restore_spec_metadata_list)
    is correct by construction regardless of which keys end up hoisted.
    No-ops (returns ({}, spec_entries) unchanged) for 0-1 spec entries,
    where hoisting has no benefit."""
    if len(spec_entries) < 2:
        return {}, spec_entries
    common_keys = None
    for spec in spec_entries:
        keys = set(spec.keys())
        common_keys = keys if common_keys is None else (common_keys & keys)
    if not common_keys:
        return {}, spec_entries
    first = spec_entries[0]
    rest = spec_entries[1:]
    constant_keys = {
        key for key in common_keys
        if all(spec[key] == first[key] for spec in rest)
    }
    if not constant_keys:
        return {}, spec_entries
    file_meta = {key: first[key] for key in constant_keys}
    trimmed = [
        {key: value for key, value in spec.items() if key not in constant_keys}
        for spec in spec_entries
    ]
    return file_meta, trimmed


def _build_manifest_entry(base_folder: Path | None, filepath: Path, mtime: float, fsize: int, specs, payload_info=None):
    info = payload_info or {}
    serialized_specs = [_serialize_cache_value(spec) for spec in _spec_metadata_list(specs or [])]
    file_meta, trimmed_specs = _hoist_constant_spec_fields(serialized_specs)
    return {
        "relpath": _spectro_relative_key(base_folder, filepath),
        "filename": filepath.name,
        "extension": filepath.suffix.lower(),
        "mtime": float(mtime),
        "size": int(fsize),
        "payload_meta": info.get("payload_meta"),
        "payload_data": info.get("payload_data"),
        "cache_key": info.get("cache_key"),
        "spec_count": len(specs or []),
        "source_type": str((specs or [{}])[0].get("source") or ""),
        "file_meta": file_meta,
        "specs": trimmed_specs,
    }


def _parse_spectro_file_payload(filepath: Path, mtime: float):
    spec_list = None
    parse_error = None
    ext = filepath.suffix.lower()
    if ext == ".dat":
        try:
            spec_list = parse_nanonis_spectroscopy(filepath)
        except Exception:
            spec_list = None
        if not spec_list:
            spec_list = None
    elif ext == ".3ds":
        try:
            spec_list = parse_nanonis_3ds(filepath)
        except Exception:
            spec_list = None
    if spec_list is None and ext not in (".3ds",):
        try:
            spec_list = parse_spectroscopy_file(filepath)
        except SpectroscopyParseError as exc:
            parse_error = exc
            spec_list = None
        except Exception:
            spec_list = None
    if not spec_list:
        return spec_list, parse_error
    anfatec_pos = False
    if ext == ".dat" and any(s.get("x") is None or s.get("y") is None for s in spec_list):
        try:
            with open(filepath, "r", encoding="latin-1") as handle:
                for _ in range(30):
                    line = handle.readline()
                    if not line:
                        break
                    if "x/y-Pos:" not in line:
                        continue
                    parts = line.split(":", 1)[1].strip().split("/")
                    if len(parts) != 2:
                        break
                    try:
                        x_nm = _coerce_pos_to_nm(float(parts[0]))
                        y_nm = _coerce_pos_to_nm(float(parts[1]))
                        for spec in spec_list:
                            if spec.get("x") is None:
                                spec["x"] = x_nm
                            if spec.get("y") is None:
                                spec["y"] = y_nm
                        anfatec_pos = True
                    except ValueError:
                        pass
                    break
        except Exception:
            pass
    for spec in spec_list or []:
        if "path" not in spec or not spec.get("path"):
            spec["path"] = str(filepath)
        time_value = spec.get("time")
        use_mtime = False
        if time_value is None:
            use_mtime = True
        elif isinstance(time_value, datetime):
            if time_value.year < 1990:
                use_mtime = True
        elif isinstance(time_value, (int, float)):
            try:
                spec["time"] = datetime.fromtimestamp(float(time_value))
            except Exception:
                use_mtime = True
        elif isinstance(time_value, str):
            if not time_value.strip():
                use_mtime = True
            else:
                try:
                    spec["time"] = datetime.fromisoformat(time_value)
                except Exception:
                    use_mtime = True
        if use_mtime:
            try:
                spec["time"] = datetime.fromtimestamp(mtime)
            except Exception:
                pass
        spec["available_channels"] = _spec_channel_names(spec)
        trace_length = _spec_points_per_trace(spec)
        if trace_length is not None:
            spec["trace_length"] = int(trace_length)
        spec["_payload_hydrated"] = True
        if anfatec_pos or spec.get("matrix_point_list"):
            # Kept in the metadata so SXM Matrix copies of this spectrum are
            # recognised without loading its data (_consolidate_matrix_points).
            spec["trace_fingerprint"] = trace_fingerprint(spec)
    return spec_list, parse_error


def _fingerprint_from_file(spec):
    """Fingerprint of ``spec`` parsed from its file: for spectra cached before
    fingerprints were stored. Only asked for a spectrum at the position of an
    SXM Matrix point, so a few files per folder at most."""
    try:
        path = Path(spec.get("path"))
        parsed, _err = _parse_spectro_file_payload(path, path.stat().st_mtime)
    except Exception:
        return None
    if not parsed:
        return None
    token = _spec_identity_token(spec)
    match = next((entry for entry in parsed if _spec_identity_token(entry) == token), parsed[0])
    return match.get("trace_fingerprint") or trace_fingerprint(match)


def _consolidate_matrix_points(specs):
    """One spectrum per SXM Matrix point: points copying a ``.dat`` spectrum
    are folded into it (see data/spectroscopy.py consolidate_matrix_copies).
    Edits ``specs`` in place; returns the number of points folded."""
    before = len(specs)
    specs[:] = consolidate_matrix_copies(specs, fingerprint=_fingerprint_from_file)
    return before - len(specs)


def _reconcile_spectro_path(viewer, filepath):
    """Recover a spectrum whose recorded absolute path no longer exists.

    Data copied between machines/locations (e.g. an old ``C:\\DATA\\...``
    path after the folder was moved under the user profile) leaves specs
    pointing at dead absolute paths, so hydration reads nothing -> the
    Spectrum popup shows "No channels". Fall back to the same *filename*
    inside a folder we currently know about (the loaded spec folder, the
    last opened dir, or the parent of any already-resolved spectrum).
    Returns a real ``Path`` or ``None``. This keeps spectroscopy openable
    across moves without wiping the disk cache each time.
    """
    try:
        name = filepath.name
    except Exception:
        name = ""
    if not name:
        return None
    candidates = []
    for attr in ("spec_folder_path", "last_dir"):
        folder = getattr(viewer, attr, None)
        if folder:
            candidates.append(folder)
    for spec in (getattr(viewer, "spectros", None) or []):
        p = spec.get("path") if isinstance(spec, dict) else None
        if p:
            candidates.append(Path(p).parent)
    seen = set()
    for folder in candidates:
        try:
            folder = Path(folder)
            key = str(folder).lower()
            if key in seen:
                continue
            seen.add(key)
            cand = folder / name
            if cand.exists():
                return cand
        except Exception:
            continue
    return None


def hydrate_spectro_file(viewer, spec_or_path, *, log_perf: bool = True, return_stage: bool = False):
    if not spec_or_path:
        return None
    try:
        filepath = Path(spec_or_path.get("path")) if isinstance(spec_or_path, dict) else Path(spec_or_path)
    except Exception:
        return None
    if not filepath:
        return None
    # Self-heal stale absolute paths from a moved/synced data folder before
    # anything keys off them (norm_key, caches, parse). Only pays the cost
    # when the recorded file is actually missing.
    try:
        if not filepath.exists():
            reconciled = _reconcile_spectro_path(viewer, filepath)
            if reconciled is not None:
                filepath = reconciled
                if isinstance(spec_or_path, dict):
                    spec_or_path["path"] = str(filepath)
    except Exception:
        pass
    norm_key = _normalize_spectro_path_key(filepath)
    try:
        st = filepath.stat()
        mtime = st.st_mtime
        fsize = st.st_size
    except Exception:
        mtime = 0.0
        fsize = -1
    cached = (getattr(viewer, "_spectro_cache", {}) or {}).get(norm_key)
    full_specs = None
    hydrate_stage = "memory"
    t_hydrate = time.perf_counter()
    if cached and not cached.get("deferred"):
        try:
            if abs(float(cached.get("mtime", 0.0)) - float(mtime)) <= _SPECTRO_CACHE_MTIME_TOLERANCE:
                if cached.get("empty") and not (cached.get("data") or []):
                    # Cached negative result - the file has no drawable payload.
                    return (None, "memory") if return_stage else None
                candidate_specs = [_clone_payload_spec_entry(spec) for spec in (cached.get("data") or [])]
                if _payload_specs_usable(candidate_specs):
                    full_specs = candidate_specs
                elif cached.get("usable") is False:
                    # Stored straight from a parse that found no data arrays:
                    # dataless is this file's true state, not cache corruption.
                    full_specs = candidate_specs
                else:
                    viewer._spectro_cache.pop(norm_key, None)
            else:
                viewer._spectro_cache.pop(norm_key, None)
        except Exception:
            full_specs = None
    # Prefer the spectrum's own real parent folder for cache placement - a single global
    # (spec_folder_path/last_dir) is wrong for a spectrum whose file lives elsewhere, e.g. a
    # cross-folder collection. Falls back to the global only when the file's own parent isn't
    # resolvable (matches prior behavior exactly for the plain single-folder case, where the
    # file's parent and the global folder are the same directory anyway).
    folder = None
    try:
        if filepath.parent.exists():
            folder = filepath.parent
    except Exception:
        folder = None
    if folder is None:
        folder = getattr(viewer, "spec_folder_path", None) or getattr(viewer, "last_dir", None)
        try:
            folder = Path(folder) if folder else filepath.parent
        except Exception:
            folder = filepath.parent
    disk_cache_dir = None
    if getattr(viewer, "spectro_disk_cache_enabled", True):
        try:
            disk_cache_dir = folder / ".sxmviewer_spectro_cache"
        except Exception:
            disk_cache_dir = None
    if full_specs is None:
        hydrate_stage = "disk"
        full_specs, payload_info = _load_spectro_disk_payload(disk_cache_dir, folder, filepath, mtime, fsize)
        if full_specs is not None and len(full_specs) == 0:
            # Cached negative result: this file is already known to contain no
            # drawable payload - answer without re-parsing it.
            viewer._spectro_cache[norm_key] = {"mtime": float(mtime), "data": [], "empty": True}
            return (None, hydrate_stage) if return_stage else None
        if full_specs is not None and not _payload_specs_usable(full_specs):
            if (payload_info or {}).get("stored_unusable"):
                # The payload was already dataless when it was stored, i.e. the
                # file genuinely has no drawable data (metadata-only spectra).
                # Serve it from cache instead of re-parsing on every request.
                pass
            else:
                # Legacy or corrupted cache entry that should have had data -
                # drop it and re-parse to heal.
                full_specs = None
        if full_specs is None:
            hydrate_stage = "parse"
            full_specs, parse_error = _parse_spectro_file_payload(filepath, mtime)
            if parse_error is not None:
                raise parse_error
            if not full_specs:
                # Remember the empty outcome in both cache tiers. Without this,
                # every payload-less .dat (e.g. aborted/limit-only KPFM curves)
                # was re-parsed from scratch on every thumbnail repopulate -
                # ~40 ms x hundreds of files froze the UI for over a minute.
                viewer._spectro_cache[norm_key] = {"mtime": float(mtime), "data": [], "empty": True}
                _store_spectro_disk_payload(disk_cache_dir, folder, filepath, mtime, fsize, [])
                return (None, hydrate_stage) if return_stage else None
            payload_info = _store_spectro_disk_payload(disk_cache_dir, folder, filepath, mtime, fsize, full_specs)
        if full_specs:
            viewer._spectro_cache[norm_key] = {
                "mtime": float(mtime),
                "data": [_clone_payload_spec_entry(spec) for spec in full_specs],
                "usable": bool(_payload_specs_usable(full_specs)),
            }
            if getattr(viewer, "spectro_manifest_cache_enabled", True):
                manifest = getattr(viewer, "_spectro_manifest_entries", {}) or {}
                rel_key = _spectro_relative_key(folder, filepath)
                manifest[rel_key] = _build_manifest_entry(folder, filepath, mtime, fsize, full_specs, payload_info=payload_info)
                viewer._spectro_manifest_entries = manifest
                if hasattr(viewer, "_schedule_spectro_manifest_save"):
                    viewer._schedule_spectro_manifest_save()
                else:
                    _save_spectro_manifest(disk_cache_dir, manifest)
    elapsed_ms = (time.perf_counter() - t_hydrate) * 1000.0
    if log_perf and (hydrate_stage != "memory" or elapsed_ms >= 5.0):
        try:
            log_status(f"[Perf] Spectro hydrate {filepath.name}: {hydrate_stage} {elapsed_ms:.0f} ms")
        except Exception:
            pass
    full_specs = list(full_specs or [])
    target_specs = [spec for spec in getattr(viewer, "spectros", []) or [] if _normalize_spectro_path_key(spec.get("path")) == norm_key]
    payload_by_id = {_spec_identity_token(spec): spec for spec in full_specs}
    for target in target_specs:
        payload = payload_by_id.get(_spec_identity_token(target))
        if payload is None and full_specs:
            payload = full_specs[0]
        if payload is not None:
            _merge_payload_into_spec(target, dict(payload))
    if isinstance(spec_or_path, dict):
        payload = payload_by_id.get(_spec_identity_token(spec_or_path))
        if payload is None and full_specs:
            payload = full_specs[0]
        if payload is not None:
            _merge_payload_into_spec(spec_or_path, dict(payload))
            return (spec_or_path, hydrate_stage) if return_stage else spec_or_path
    return (full_specs, hydrate_stage) if return_stage else full_specs


def hydrate_spectro_entries(viewer, specs):
    hydrated = []
    by_path = OrderedDict()
    stages = {"memory": 0, "disk": 0, "parse": 0}
    for spec in list(specs or []):
        path = spec.get("path")
        if not path:
            continue
        norm_key = _normalize_spectro_path_key(path)
        by_path.setdefault(norm_key, []).append(spec)
    for grouped_specs in by_path.values():
        seed = grouped_specs[0]
        full_specs, stage = hydrate_spectro_file(viewer, seed.get("path"), log_perf=False, return_stage=True)
        if full_specs is None:
            continue
        stages[str(stage or "memory")] = stages.get(str(stage or "memory"), 0) + 1
        payload_by_id = {
            _spec_identity_token(entry): entry for entry in (full_specs or [])
        }
        for spec in grouped_specs:
            payload = payload_by_id.get(_spec_identity_token(spec))
            if payload is None and full_specs:
                payload = full_specs[0]
            if payload is not None:
                _merge_payload_into_spec(spec, _clone_payload_spec_entry(payload))
                hydrated.append(spec)
    total = sum(stages.values())
    if total > 1:
        try:
            log_status(
                f"[Perf] Spectro hydrate batch: files={total} | memory={stages['memory']} | disk={stages['disk']} | parsed={stages['parse']}"
            )
        except Exception:
            pass
    return hydrated


def refresh_spectro_manifest_from_viewer(viewer):
    if not getattr(viewer, "spectro_manifest_cache_enabled", True):
        return
    global_folder = getattr(viewer, "spec_folder_path", None) or getattr(viewer, "last_dir", None)
    try:
        global_folder = Path(global_folder) if global_folder else None
    except Exception:
        global_folder = None
    if global_folder is None:
        return
    cache_dir = global_folder / ".sxmviewer_spectro_cache"
    manifest = dict(getattr(viewer, "_spectro_manifest_entries", {}) or {})
    grouped = defaultdict(list)
    for spec in getattr(viewer, "spectros", []) or []:
        path = spec.get("path")
        if not path:
            continue
        grouped[_normalize_spectro_path_key(path)].append(spec)
    updated = False
    for norm_key, spec_list in grouped.items():
        try:
            filepath = Path(spec_list[0].get("path"))
        except Exception:
            continue
        # Key each entry relative to the spectrum's own real parent folder when possible, not a
        # single global folder - avoids misattributing/colliding cross-folder entries in a
        # collection under one folder's relative-path namespace. The on-disk manifest file itself
        # is still saved under the single global folder (see _flush_spectro_manifest_save in
        # main_window.py); a fully per-folder manifest is out of scope here, so a cross-folder
        # collection loses the bulk-manifest fast-path on reopen but never gets wrong data - it
        # falls back to the per-file disk cache (already folder-correct, see hydrate_spectro_file)
        # or a fresh parse.
        try:
            folder = filepath.parent if filepath.parent.exists() else global_folder
        except Exception:
            folder = global_folder
        rel_key = _spectro_relative_key(folder, filepath)
        previous = manifest.get(rel_key, {})
        mtime = previous.get("mtime")
        fsize = previous.get("size")
        if mtime is None or fsize is None:
            try:
                st = filepath.stat()
                mtime = st.st_mtime
                fsize = st.st_size
            except Exception:
                mtime = 0.0 if mtime is None else mtime
                fsize = -1 if fsize is None else fsize
        payload_info = {
            "payload_meta": previous.get("payload_meta"),
            "payload_data": previous.get("payload_data"),
            "cache_key": previous.get("cache_key"),
        }
        manifest[rel_key] = _build_manifest_entry(folder, filepath, float(mtime), int(fsize), spec_list, payload_info=payload_info)
        updated = True
    if updated:
        viewer._spectro_manifest_entries = manifest
        if hasattr(viewer, "_schedule_spectro_manifest_save"):
            viewer._schedule_spectro_manifest_save()
        else:
            _save_spectro_manifest(cache_dir, manifest)


def _scan_spectros(
    viewer,
    folder: Path | None,
    files: list[Path] | None = None,
    *,
    image_paths=None,
    image_meta=None,
    use_disk_cache: bool = True,
):
    specs = []
    stats = {
        'display_count': 0,
        'matrix_files': 0,   # matrix-format files (true grids)
        'matrix_specs': 0,   # spectra originating from matrix files
        'total_specs': 0,
        'matrix_samples': [],
        'dat_files': 0,
        'txt_files': 0,
        'matrix_dat_files': 0,
        'single_dat_files': 0,
        'empty_files': 0,
        'single_entries': 0,
        'deferred_files': 0,
        'invalid_files': 0,
        'manifest_ms': 0.0,
        'disk_cache_ms': 0.0,
        'parse_ms': 0.0,
    }
    prefer_grid_as_matrix = bool(getattr(viewer, "spectro_single_grid_as_matrix", False))
    force_single_mode = bool(getattr(viewer, "spectro_force_single_mode", False))

    def _points_per_trace_for_list(spec_list):
        for spec in spec_list:
            points = _spec_points_per_trace(spec)
            if points:
                return int(points)
        return None

    def _derive_grid_from_specs(spec_list):
        col_candidates = [spec.get('grid_col') for spec in spec_list if spec.get('grid_col') is not None]
        row_candidates = [spec.get('grid_row') for spec in spec_list if spec.get('grid_row') is not None]
        matrix_indices = [spec.get('matrix_index') for spec in spec_list if spec.get('matrix_index') is not None]
        grid_cols = grid_rows = None
        zero_based = True
        if col_candidates and row_candidates:
            grid_cols = max(col_candidates) + 1
            grid_rows = max(row_candidates) + 1
        elif matrix_indices:
            min_idx = min(matrix_indices)
            max_idx = max(matrix_indices)
            # detect 1-based indexing
            if min_idx >= 1:
                zero_based = False
                max_idx -= 1
            side = int(round(math.sqrt(max_idx + 1)))
            if side > 0:
                grid_cols = grid_rows = side
        if not grid_cols or not grid_rows:
            total = len(spec_list)
            grid_cols = int(round(math.sqrt(total))) or 1
            grid_rows = int(math.ceil(total / grid_cols)) or 1
        return grid_rows, grid_cols, zero_based

    def _ensure_grid_indices(spec_list, grid_rows, grid_cols, zero_based=True):
        for idx, spec in enumerate(spec_list):
            row = spec.get('grid_row')
            col = spec.get('grid_col')
            if row is None or col is None:
                matrix_index = spec.get('matrix_index')
                if matrix_index is not None:
                    try:
                        val = int(matrix_index)
                        if not zero_based:
                            val -= 1
                        row = val // grid_cols
                        col = val % grid_cols
                    except Exception:
                        row = col = None
                if row is None or col is None:
                    row = idx // grid_cols
                    col = idx % grid_cols
            spec['grid_row'] = int(row)
            spec['grid_col'] = int(col)
            spec['matrix_index'] = int(row * grid_cols + col)

    def _clone_spec_entry(spec):
        clone = dict(spec)
        channels = spec.get("channels")
        if isinstance(channels, dict):
            clone["channels"] = dict(channels)
        axis_choices = spec.get("AxisChoices")
        if isinstance(axis_choices, (list, tuple)):
            clone["AxisChoices"] = [dict(ax) for ax in axis_choices]
        return clone

    def _reset_spec_classification(spec):
        # Preserve nanonis .3ds matrix metadata so grids are classified correctly.
        if spec.get("source") == "nanonis_3ds":
            return
        for key in ("matrix_dataset", "grid_rows", "grid_cols", "matrix_index", "grid_row", "grid_col", "channel_name", "channel_code"):
            if key in spec:
                spec.pop(key, None)

    def _rebuild_matrix_datasets_from_specs(spec_list):
        datasets = {}
        grouped = defaultdict(list)
        for spec in list(spec_list or []):
            if spec.get("matrix_index") is None:
                continue
            dataset_key = spec.get("matrix_dataset") or Path(spec.get("path") or "").stem
            grouped[(str(dataset_key), _normalize_spectro_path_key(spec.get("path") or ""))].append(spec)
        for (dataset_key, _path_key), members in grouped.items():
            if not members:
                continue
            first = members[0]
            rows = int(first.get("grid_rows") or 1)
            cols = int(first.get("grid_cols") or 1)
            ds = datasets.get(dataset_key)
            if ds is None:
                ds = MatrixDataset(dataset_key, rows, cols)
                datasets[dataset_key] = ds
            filename = Path(first.get("path") or "").name or str(first.get("path") or dataset_key)
            ds.add_channel(
                filename,
                channel_code=first.get("channel_code"),
                label=first.get("channel_name") or first.get("channel_code"),
                spectra_count=len(members),
                path=first.get("path"),
                points_per_trace=_points_per_trace_for_list(members),
            )
        viewer.matrix_datasets = datasets
        return datasets

    def _classify_file(spec_list, path_obj: Path):
        info = {
            "is_matrix": False,
            "dataset_key": None,
            "channel_code": None,
            "channel_label": None,
            "grid_rows": None,
            "grid_cols": None,
            "zero_based": True,
            "points_per_trace": None,
        }
        if not spec_list:
            return info
        # Force nanonis .3ds to be treated as matrix datasets
        if any(s.get("source") == "nanonis_3ds" for s in spec_list):
            grid_rows = spec_list[0].get("grid_rows") or spec_list[0].get("grid_row") or 0
            grid_cols = spec_list[0].get("grid_cols") or spec_list[0].get("grid_col") or 0
            if not grid_rows or not grid_cols:
                grid_rows, grid_cols, zero_based = _derive_grid_from_specs(spec_list)
            else:
                zero_based = True
            points_per_trace = _points_per_trace_for_list(spec_list)
            dataset_key = path_obj.stem
            info.update(
                {
                    "is_matrix": True,
                    "dataset_key": dataset_key,
                    "channel_code": None,
                    "channel_label": None,
                    "grid_rows": grid_rows,
                    "grid_cols": grid_cols,
                    "zero_based": zero_based,
                    "points_per_trace": points_per_trace,
                }
            )
            return info
        grid_rows, grid_cols, zero_based = _derive_grid_from_specs(spec_list)
        points_per_trace = _points_per_trace_for_list(spec_list)
        base, channel_code, ch_label = parse_matrix_filename(path_obj.name)
        dataset_key, display_label = matrix_dataset_key(base, channel_code)
        stem_base = _matrix_base_name(path_obj.stem)
        has_grid = grid_rows and grid_cols and (grid_rows * grid_cols == len(spec_list))
        single_point_matrix = bool(has_grid and grid_rows == 1 and grid_cols == 1 and len(spec_list) == 1)
        has_matrix_meta = any(
            (s.get('matrix_dataset') or (s.get('grid_cols') and s.get('grid_rows')))
            for s in spec_list
        )
        is_named_matrix = "matrix" in path_obj.name.lower()
        if any(s.get("matrix_point_list") for s in spec_list):
            is_matrix = False
        elif force_single_mode:
            is_matrix = False
        elif single_point_matrix:
            is_matrix = False
        elif has_matrix_meta:
            is_matrix = True
        elif prefer_grid_as_matrix and has_grid and len(spec_list) > 1:
            is_matrix = True
        elif is_named_matrix and (has_grid or len(spec_list) > 1):
            is_matrix = True
        else:
            is_matrix = False
        ds_key = None
        if is_matrix:
            ds_key = (
                spec_list[0].get('matrix_dataset')
                or dataset_key
                or (f"{base}_{channel_code}" if base and channel_code else None)
                or stem_base
                or path_obj.stem
            )
        info.update(
            {
                "is_matrix": is_matrix,
                "dataset_key": ds_key,
                "channel_code": channel_code,
                "channel_label": display_label or ch_label or channel_code,
                "grid_rows": grid_rows,
                "grid_cols": grid_cols,
                "zero_based": zero_based,
                "points_per_trace": points_per_trace,
            }
        )
        return info

    def _image_before_reference(candidates, ref_epoch):
        if not candidates:
            return None
        if ref_epoch is None:
            return candidates[0]
        last_before = None
        for item in candidates:
            epoch = item.get("epoch")
            if epoch is None:
                continue
            if epoch <= ref_epoch:
                last_before = item
            else:
                break
        if last_before is not None:
            return last_before
        try:
            return min(
                candidates,
                key=lambda item: abs(float(item.get("epoch")) - float(ref_epoch)) if item.get("epoch") is not None else float("inf"),
            )
        except Exception:
            return candidates[0]

    def _assign_matrix_reference(spec_list, headers, ref_mtime: float, image_paths=None, image_meta=None):
        """Attach a single reference image_key to all spectra in a matrix dataset.
        We only anchor to actual loaded images (thumbnails). If none exist, we skip anchoring.
        """
        if not spec_list:
            return None
        candidates = []
        try:
            if image_meta:
                for img in image_meta:
                    p = str(img.get("path"))
                    if not p or "commands" in p.lower():
                        continue
                    candidates.append({"path": p, "time": img.get("time")})
        except Exception:
            candidates = []
        if not candidates:
            try:
                if image_paths:
                    for p in image_paths:
                        if p and "commands" not in str(p).lower():
                            candidates.append({"path": str(p), "time": None})
            except Exception:
                candidates = []
        if not candidates:
            return None
        valid_paths_lower = {str(item["path"]).lower(): str(item["path"]) for item in candidates}
        ref_epoch = None
        try:
            st = spec_list[0].get("time")
            if isinstance(st, datetime):
                ref_epoch = st.timestamp()
        except Exception:
            ref_epoch = None
        if ref_epoch is None:
            ref_epoch = ref_mtime if ref_mtime is not None else None
        enriched = []
        for item in candidates:
            pth = str(item.get("path") or "")
            if not pth:
                continue
            epoch = None
            tval = item.get("time")
            try:
                if isinstance(tval, datetime):
                    epoch = float(tval.timestamp())
                elif tval is not None:
                    epoch = float(tval)
            except Exception:
                epoch = None
            if epoch is None:
                try:
                    epoch = float(Path(pth).stat().st_mtime)
                except Exception:
                    epoch = None
            try:
                header, _fds = headers.get(str(pth), (None, None))
                extent = viewer._header_extent(header or {}) if header is not None else None
                angle = viewer._header_frame_angle(header or {}) if header is not None else 0.0
            except Exception:
                extent = None
                angle = 0.0
            enriched.append({"path": pth, "epoch": epoch, "extent": extent, "angle": angle})
        enriched.sort(key=lambda item: item.get("epoch") if item.get("epoch") is not None else float("-inf"))

        best_key = None
        xy_specs = []
        for spec in spec_list:
            try:
                xy_specs.append((float(spec.get("x")), float(spec.get("y"))))
            except Exception:
                continue
        if xy_specs:
            # Vectorized containment check: this loop runs once per candidate
            # reference image (commonly 100s in a folder), and used to check
            # every spectrum in the matrix (100s-1000s) one at a time in pure
            # Python, an uncached O(images x spectra) cost paid on every load
            # regardless of how "warm" the spectro cache is. Building the xy
            # array once and testing all spectra per candidate in one numpy
            # call instead turns that inner loop into a single vectorized op.
            #
            # Rotation-aware: a naive axis-aligned bbox test (the previous
            # version of this check) silently misjudges any candidate whose
            # scan Angle is non-zero, since a rotated image's real footprint
            # is a rotated parallelogram, not the box XScanRange/YScanRange
            # describe when centered unrotated. Confirmed on real data: a
            # grid genuinely acquired just after a small rotated zoom scan
            # was anchored instead to an unrelated, much larger, older
            # overview scan whose oversized unrotated bbox happened to
            # geometrically swallow the grid's points, repeatedly, across
            # many different grids in the same folder. Mirrors the same
            # rotate-then-normalize convention as _spec_within_extent
            # (gui/spectroscopy/controller.py) - kept as a separate
            # vectorized copy here rather than calling that per-point
            # function in a loop, since this runs once per (candidate image
            # x whole grid) pair, not once per point.
            xy_arr = np.asarray(xy_specs, dtype=float)
            xs = xy_arr[:, 0]
            ys = xy_arr[:, 1]
            n_specs = float(xs.size)
            margin_frac = 0.02
            scored = []
            for item in enriched:
                extent = item.get("extent")
                if not extent:
                    continue
                try:
                    x0, x1, y1, y0 = extent
                    xspan = x1 - x0
                    yspan = y1 - y0
                    if xspan <= 0 or yspan <= 0:
                        continue
                    cx = 0.5 * (x0 + x1)
                    cy = 0.5 * (y0 + y1)
                    dx = xs - cx
                    dy = ys - cy
                    angle_deg = item.get("angle") or 0.0
                    if angle_deg:
                        theta = math.radians(angle_deg)
                        cos_t, sin_t = math.cos(theta), math.sin(theta)
                        u = dx * cos_t - dy * sin_t
                        v = dx * sin_t + dy * cos_t
                    else:
                        u, v = dx, dy
                    bound = 0.5 + margin_frac
                    mask = (
                        (u >= -bound * xspan) & (u <= bound * xspan)
                        & (v >= -bound * yspan) & (v <= bound * yspan)
                    )
                    hits = int(np.count_nonzero(mask))
                except Exception:
                    continue
                if hits > 0:
                    scored.append((hits / n_specs, hits, item))
            if scored:
                # Prefer candidates that contain (nearly) the whole grid over
                # whichever candidate merely has the highest raw hit count -
                # otherwise a big, older overview scan that happens to
                # geometrically overlap part of many different grids
                # systematically outranks the small, correct, just-preceding
                # zoom scan that actually and fully contains any one of them.
                # Only fall back to "best partial coverage" when nothing
                # comes close to full containment (e.g. the grid genuinely
                # straddles an image edge).
                FULL_COVERAGE = 0.98
                full_candidates = [item for coverage, _hits, item in scored if coverage >= FULL_COVERAGE]
                if full_candidates:
                    chosen = _image_before_reference(full_candidates, ref_epoch)
                else:
                    max_hits = max(hits for _coverage, hits, _item in scored)
                    spatial_candidates = [item for _coverage, hits, item in scored if hits == max_hits]
                    chosen = _image_before_reference(spatial_candidates, ref_epoch)
                if chosen is not None:
                    best_key = chosen.get("path")
        if not best_key:
            chosen = _image_before_reference(enriched, ref_epoch)
            if chosen is not None:
                best_key = chosen.get("path")
        if not best_key and enriched:
            best_key = enriched[0]["path"]
        if best_key:
            key_norm = best_key
            if key_norm.lower() in valid_paths_lower:
                key_norm = valid_paths_lower[key_norm.lower()]
            for s in spec_list:
                s["image_key"] = key_norm
                s["image_path"] = key_norm
        return best_key

    viewer.matrix_datasets = {}
    if not folder and not files:
        return specs, stats
    folder_path = Path(folder) if folder else None
    if folder_path is not None and not folder_path.exists():
        folder_path = None
    # persistent spectroscopy cache directory (per folder)
    disk_cache_dir = None
    if use_disk_cache and folder_path is not None and getattr(viewer, "spectro_disk_cache_enabled", True):
        disk_cache_dir = folder_path / ".sxmviewer_spectro_cache"
        try:
            disk_cache_dir.mkdir(exist_ok=True)
        except Exception:
            disk_cache_dir = None
    manifest_enabled = bool(getattr(viewer, "spectro_manifest_cache_enabled", True))
    lazy_payload = bool(getattr(viewer, "spectro_lazy_payload_enabled", True))
    _manifest_load_t0 = time.perf_counter()
    manifest_entries = _load_spectro_manifest(disk_cache_dir) if manifest_enabled else {}
    stats["manifest_load_ms"] = (time.perf_counter() - _manifest_load_t0) * 1000.0
    manifest_changed = False
    cache = viewer._spectro_cache
    seen_keys = set()
    cache_miss_logged = 0
    discovery_start = time.perf_counter()
    file_records = _discover_spectro_file_records(folder_path, files)
    files = [record["path"] for record in file_records]
    stats["discovery_ms"] = (time.perf_counter() - discovery_start) * 1000.0
    total = len(files)
    if total:
        log_status(f"Scanning {total} spectroscopy file(s)...")
    progress_step = max(1, total // 20) if total else 1
    # Use the known image files (thumbnails) as anchoring targets.
    # Prefer thumbnail metadata paths (image_meta), then files, then headers (skipping commands).
    image_paths = []
    try:
        image_paths = [str(img.get("path")) for img in (getattr(viewer, "image_meta", []) or []) if img.get("path")]
    except Exception:
        image_paths = []
    if image_paths is None:
        image_paths = []
        try:
            image_paths = [str(img.get("path")) for img in (getattr(viewer, "image_meta", []) or []) if img.get("path")]
        except Exception:
            image_paths = []
        if not image_paths:
            try:
                image_paths = [str(p) for p in getattr(viewer, "files", []) or []]
            except Exception:
                image_paths = []
        # Debug log removed for normal operation
        if not image_paths:
            try:
                image_paths = [
                    str(Path(k))
                    for k in (viewer.headers.keys() if getattr(viewer, "headers", None) else [])
                    if "commands" not in str(k).lower()
                ]
            except Exception:
                image_paths = []
    if not image_paths:
        try:
            image_paths = [str(p) for p in getattr(viewer, "files", []) or []]
        except Exception:
            image_paths = []

    bulk_manifest_ready = False
    if manifest_enabled and lazy_payload and file_records:
        try:
            invalid_records = [
                record for record in file_records
                if not _manifest_entry_valid(manifest_entries.get(record["rel_key"]), mtime=record["mtime"], fsize=record["size"])
            ]
            bulk_manifest_ready = not invalid_records
            if invalid_records:
                log_status(
                    f"[Perf] Bulk manifest path skipped ({len(invalid_records)}/{len(file_records)} file(s) "
                    f"invalidated it): {', '.join(r['path'].name for r in invalid_records[:5])}"
                    + (" ..." if len(invalid_records) > 5 else "")
                )
        except Exception:
            bulk_manifest_ready = False

    if bulk_manifest_ready:
        t_manifest = time.perf_counter()
        for record in file_records:
            p = record["path"]
            norm_key = record["norm_key"]
            ext = record["suffix"]
            if ext == ".dat":
                stats['dat_files'] += 1
                stats['single_dat_files'] += 1
            elif ext == ".txt":
                stats['txt_files'] += 1
            elif ext == ".3ds":
                stats['dat_files'] += 1
            seen_keys.add(norm_key)
            entry = manifest_entries.get(record["rel_key"]) or {}
            spec_list = _restore_spec_metadata_list(entry)
            specs.extend(spec_list)
            stats["manifest_hits"] = stats.get("manifest_hits", 0) + 1
        stats["manifest_ms"] += (time.perf_counter() - t_manifest) * 1000.0
        stats['display_count'] = len(specs)
        stats['single_entries'] = sum(1 for spec in specs if spec.get("matrix_index") is None)
        stats['matrix_specs'] = sum(1 for spec in specs if spec.get("matrix_index") is not None)
        matrix_datasets = _rebuild_matrix_datasets_from_specs(specs)
        stats['matrix_dat_files'] = sum(len(ds.channels) for ds in matrix_datasets.values())
        stats['matrix_files'] = len(matrix_datasets)
        try:
            log_status("  - spectroscopy finalize metadata...")
            log_status("  - spectroscopy finalize ordering...")
        except Exception:
            pass
        stale = [k for k in list(cache.keys()) if k not in seen_keys]
        for k in stale:
            cache.pop(k, None)
        current_rel_keys = {record["rel_key"] for record in file_records}
        stale_manifest = [key for key in list(manifest_entries.keys()) if key not in current_rel_keys]
        if stale_manifest:
            for key in stale_manifest:
                manifest_entries.pop(key, None)
            manifest_changed = True
        viewer._spectro_manifest_entries = manifest_entries
        if manifest_changed:
            # Don't call viewer._schedule_spectro_manifest_save() directly here:
            # _scan_spectros can run on a background thread (see
            # _run_pending_spectro_load_async in main_window.py), and that
            # method starts a QTimer owned by the GUI thread - unsafe to
            # start from any other thread. Callers apply this flag back on
            # the main thread once _scan_spectros returns.
            if hasattr(viewer, "_schedule_spectro_manifest_save"):
                viewer._spectro_manifest_pending_save = True
            else:
                _save_spectro_manifest(disk_cache_dir, manifest_entries)
        stats['matrix_points_folded'] = _consolidate_matrix_points(specs)
        specs.sort(key=lambda s: s.get('time') or datetime.min)
        stats['total_specs'] = len(specs)
        log_status("Spectroscopy scan summary:")
        log_status(
            f"  Files: {len(file_records)} total  |  singles: {stats['single_dat_files']}  |  matrices: {stats['matrix_dat_files']}  |  empty/deferred: {stats['empty_files']}/{stats['deferred_files']}  |  invalid: {stats['invalid_files']}"
        )
        log_status(
            f"  Spectra: {stats['total_specs']} total  |  from singles: {stats['single_entries']} traces  |  from matrices: {stats['matrix_specs']} traces"
        )
        log_status(
            f"  [Perf] Cache: {len(file_records)}/{len(file_records)} files (100% hit rate)  |  memory: 0  |  manifest: {stats.get('manifest_hits', 0)}  |  disk: 0  |  parsed: 0"
        )
        log_status(
            f"  [Perf] Timings: manifest load {stats.get('manifest_load_ms', 0.0):.0f} ms  |  discovery {stats.get('discovery_ms', 0.0):.0f} ms  |  "
            f"manifest {stats.get('manifest_ms', 0.0):.0f} ms  |  disk payload 0 ms  |  raw parse 0 ms  |  matrix anchor {stats.get('anchor_ms', 0.0):.0f} ms"
        )
        try:
            json_line = {
                "folder": str(folder_path) if folder_path is not None else "",
                "files_scanned": len(file_records),
                "spectra_total": stats.get("total_specs", 0),
                "single_files": stats.get("single_dat_files", 0),
                "single_entries": stats.get("single_entries", 0),
                "matrix_datasets": len(matrix_datasets),
                "matrix_spectra": stats.get("matrix_specs", 0),
                "empty_files": stats.get("empty_files", 0),
                "invalid_files": stats.get("invalid_files", 0),
            }
            log_status(f"[SXMViewer-JSON] {json.dumps(json_line)}")
        except Exception:
            pass
        return specs, stats

    _loop_t0 = time.perf_counter()
    for idx, record in enumerate(file_records, 1):
        spec_list = None
        parse_error = None
        disk_cached = None
        p = record["path"]
        norm_key = record["norm_key"]
        ext = record["suffix"]
        if ext == ".dat":
            stats['dat_files'] += 1
        elif ext == ".txt":
            stats['txt_files'] += 1
        elif ext == ".3ds":
            stats['dat_files'] += 1
        if norm_key in seen_keys:
            continue
        seen_keys.add(norm_key)
        mtime = float(record.get("mtime", 0.0))
        fsize = int(record.get("size", -1))
        cached = cache.get(norm_key)
        rel_key = record["rel_key"]
        manifest_entry = manifest_entries.get(rel_key) if manifest_enabled else None
        payload_info = None
        # eager parse limit (0 means no deferral)
        if viewer.spectro_eager_limit and idx > viewer.spectro_eager_limit:
            if manifest_entry and _manifest_entry_valid(manifest_entry, mtime=mtime, fsize=fsize):
                t_manifest = time.perf_counter()
                spec_list = _restore_spec_metadata_list(manifest_entry)
                stats["manifest_ms"] += (time.perf_counter() - t_manifest) * 1000.0
                stats["manifest_hits"] = stats.get("manifest_hits", 0) + 1
            elif disk_cache_dir:
                t_disk = time.perf_counter()
                disk_cached, payload_info = _load_spectro_disk_payload(disk_cache_dir, folder_path, p, mtime, fsize)
                stats["disk_cache_ms"] += (time.perf_counter() - t_disk) * 1000.0
                if disk_cached is not None:
                    manifest_entries[rel_key] = _build_manifest_entry(folder_path, p, mtime, fsize, disk_cached, payload_info=payload_info)
                    manifest_changed = True
                    spec_list = _spec_metadata_list(disk_cached) if lazy_payload else [_clone_spec_entry(entry) for entry in disk_cached]
                    stats["disk_cache_hits"] = stats.get("disk_cache_hits", 0) + 1
            if not spec_list:
                stats['deferred_files'] += 1
                cache[norm_key] = {'mtime': mtime, 'deferred': True, 'path': str(p)}
                continue

        if cached and abs(cached.get('mtime', 0.0) - mtime) <= _SPECTRO_CACHE_MTIME_TOLERANCE and not cached.get('deferred'):
            raw_list = cached.get('data') or []
            restored = [_clone_payload_spec_entry(entry) for entry in raw_list]
            spec_list = _spec_metadata_list(restored) if lazy_payload else [_clone_spec_entry(entry) for entry in restored]
            stats["cache_hits"] = stats.get("cache_hits", 0) + 1
        else:
            # Tracks whether spec_list came from the manifest or the per-file
            # disk cache (both already-persisted, metadata-only-or-better
            # sources) as opposed to a genuine fresh parse. Only a fresh parse
            # may be written (back) to the in-memory cache / disk payload
            # cache below - manifest restores are metadata-only by design
            # (never carry channels/V), so writing one to the disk payload
            # cache would permanently overwrite a file's real cached curve
            # data with a false "no usable payload" negative. This was a real
            # bug: it silently poisoned the disk cache (and this run's
            # in-memory viewer._spectro_cache, since `cache` is that same
            # dict) for the vast majority of files on affected folders,
            # making previously-working spectra fail to open.
            restored_from_persisted_source = False
            if manifest_entry and _manifest_entry_valid(manifest_entry, mtime=mtime, fsize=fsize):
                t_manifest = time.perf_counter()
                spec_list = _restore_spec_metadata_list(manifest_entry)
                stats["manifest_ms"] += (time.perf_counter() - t_manifest) * 1000.0
                stats["manifest_hits"] = stats.get("manifest_hits", 0) + 1
                restored_from_persisted_source = True
            elif disk_cache_dir:
                t_disk = time.perf_counter()
                disk_cached, payload_info = _load_spectro_disk_payload(disk_cache_dir, folder_path, p, mtime, fsize)
                stats["disk_cache_ms"] += (time.perf_counter() - t_disk) * 1000.0
                if disk_cached is not None:
                    manifest_entries[rel_key] = _build_manifest_entry(folder_path, p, mtime, fsize, disk_cached, payload_info=payload_info)
                    manifest_changed = True
                    spec_list = _spec_metadata_list(disk_cached) if lazy_payload else [_clone_spec_entry(entry) for entry in disk_cached]
                    stats["disk_cache_hits"] = stats.get("disk_cache_hits", 0) + 1
                    restored_from_persisted_source = True
            if spec_list is None and disk_cache_dir and cache_miss_logged < 10:
                cache_miss_logged += 1
                try:
                    log_status(f"  - spectroscopy cache miss: {p.name}")
                except Exception:
                    pass
            if spec_list is None:
                stats["cache_miss"] = stats.get("cache_miss", 0) + 1
                t_parse = time.perf_counter()
                parsed_specs, parse_error = _parse_spectro_file_payload(p, mtime)
                stats["parse_ms"] += (time.perf_counter() - t_parse) * 1000.0
                spec_list = parsed_specs
            if parse_error is not None:
                stats['invalid_files'] += 1
                try:
                    log_status(f"Spectroscopy parse rejected: {parse_error}")
                except Exception:
                    pass
                continue
            if not spec_list:
                stats['empty_files'] += 1
                if not restored_from_persisted_source:
                    # Remember the empty outcome so the next folder load's bulk
                    # manifest path (see bulk_manifest_ready above) doesn't treat
                    # this file as "never scanned" and fall back to the slow
                    # per-file loop for the whole folder just because of it.
                    cache[norm_key] = {'mtime': mtime, 'data': [], 'empty': True}
                    if manifest_enabled:
                        manifest_entries[rel_key] = _build_manifest_entry(folder_path, p, mtime, fsize, [])
                        manifest_changed = True
                continue
            if not restored_from_persisted_source:
                cache[norm_key] = {'mtime': mtime, 'data': [_clone_payload_spec_entry(spec) for spec in spec_list]}
                if disk_cache_dir:
                    payload_info = _store_spectro_disk_payload(disk_cache_dir, folder_path, p, mtime, fsize, spec_list)
                if manifest_enabled:
                    manifest_entries[rel_key] = _build_manifest_entry(folder_path, p, mtime, fsize, spec_list, payload_info=payload_info)
                    manifest_changed = True
                if lazy_payload:
                    spec_list = _spec_metadata_list(spec_list)
        for spec in spec_list or []:
            _reset_spec_classification(spec)
        specs.extend(spec_list or [])
        info = _classify_file(spec_list, p)
        if info.get("is_matrix"):
            grid_rows = info.get("grid_rows") or 1
            grid_cols = info.get("grid_cols") or 1
            _ensure_grid_indices(spec_list, grid_rows, grid_cols, zero_based=info.get("zero_based", True))
            # Anchor all points of the matrix to a single reference image to avoid scatter.
            # This is an uncached O(candidate_images x spectra_in_matrix) scan (see
            # _assign_matrix_reference's inner containment loop) that reruns in full
            # on every load regardless of how "warm" the spectro cache is.
            t_anchor = time.perf_counter()
            chosen_key = _assign_matrix_reference(spec_list, viewer.headers, mtime, image_paths=image_paths, image_meta=getattr(viewer, "image_meta", None))
            stats["anchor_ms"] = stats.get("anchor_ms", 0.0) + (time.perf_counter() - t_anchor) * 1000.0
            if not chosen_key and image_paths:
                fallback_key = image_paths[0]
                for s in spec_list:
                    s["image_key"] = fallback_key
                    s["image_path"] = fallback_key
                chosen_key = fallback_key
            if chosen_key:
                try:
                    log_status(f"  - matrix anchored to: {Path(chosen_key).name} ({len(spec_list)} pts, {grid_cols}x{grid_rows})")
                except Exception:
                    pass
                # Warn if anchor is not among known image paths (may prevent markers from drawing)
                # No extra debug here; anchor info is logged above
            stats['matrix_files'] += 1
            stats['matrix_specs'] += len(spec_list)
            stats['display_count'] += 1
            if ext == ".dat":
                stats['matrix_dat_files'] += 1
            ds_key = info.get("dataset_key") or Path(p).stem
            ds = viewer.matrix_datasets.get(ds_key)
            if ds is None:
                ds = MatrixDataset(ds_key, grid_rows, grid_cols)
                viewer.matrix_datasets[ds_key] = ds
            label = info.get("channel_label") or info.get("channel_code") or Path(p).stem
            ds.add_channel(
                p.name,
                channel_code=info.get("channel_code"),
                label=label,
                spectra_count=len(spec_list),
                path=p,
                points_per_trace=info.get("points_per_trace"),
            )
            for spec in spec_list or []:
                spec.setdefault('matrix_dataset', ds_key)
                if label:
                    spec.setdefault('channel_name', label)
                if info.get("channel_code"):
                    spec.setdefault('channel_code', info.get("channel_code"))
                spec.setdefault('grid_rows', grid_rows)
                spec.setdefault('grid_cols', grid_cols)
            if len(stats['matrix_samples']) < 3:
                grid_desc = f"{grid_cols}x{grid_rows}"
                pts = info.get("points_per_trace")
                pts_txt = f", {pts} pts/trace" if pts else ""
                stats['matrix_samples'].append(f"{p.name}: {grid_desc} ({len(spec_list)} spectra{pts_txt})")
        else:
            if spec_list:
                stats['single_dat_files'] += 1
                stats['single_entries'] += len(spec_list)
                stats['display_count'] += len(spec_list)
            else:
                stats['empty_files'] += 1
        if total and (idx % progress_step == 0 or idx == total):
            pct = idx / total * 100.0
            log_status(f"  - spectroscopy load {idx}/{total} ({pct:4.0f}%)")
    stats["loop_total_ms"] = (time.perf_counter() - _loop_t0) * 1000.0
    try:
        log_status("  - spectroscopy finalize metadata...")
    except Exception:
        pass
    stale = [k for k in list(cache.keys()) if k not in seen_keys]
    for k in stale:
        cache.pop(k, None)
    if manifest_enabled:
        current_rel_keys = {record["rel_key"] for record in file_records}
        stale_manifest = [key for key in list(manifest_entries.keys()) if key not in current_rel_keys]
        for key in stale_manifest:
            manifest_entries.pop(key, None)
            manifest_changed = True
        viewer._spectro_manifest_entries = manifest_entries
        if manifest_changed:
            # See the matching comment above in the bulk-manifest-path branch:
            # deferred to a flag since this can run on a background thread.
            if hasattr(viewer, "_schedule_spectro_manifest_save"):
                viewer._spectro_manifest_pending_save = True
            else:
                _save_spectro_manifest(disk_cache_dir, manifest_entries)
    try:
        log_status("  - spectroscopy finalize ordering...")
    except Exception:
        pass
    stats['matrix_points_folded'] = _consolidate_matrix_points(specs)
    specs.sort(key=lambda s: s.get('time') or datetime.min)
    stats['total_specs'] = len(specs)
    # logging summary
    single_files = stats.get('single_dat_files', 0)
    empty_files = stats.get('empty_files', 0)
    invalid_files = stats.get('invalid_files', 0)
    matrix_count = len(viewer.matrix_datasets)
    matrix_specs = stats.get('matrix_specs', 0)
    single_entries = stats.get('single_entries', single_files)
    log_status("Spectroscopy scan summary:")
    log_status(
        f"  Files: {total} total  |  singles: {single_files}  |  matrices: {stats.get('matrix_files', matrix_count)}  |  empty/deferred: {empty_files}/{stats.get('deferred_files',0)}  |  invalid: {invalid_files}"
    )
    log_status(
        f"  Spectra: {stats['total_specs']} total  |  from singles: {single_entries} traces  |  from matrices: {matrix_specs} traces"
    )
    cache_hits = stats.get("cache_hits", 0)
    manifest_hits = stats.get("manifest_hits", 0)
    disk_hits = stats.get("disk_cache_hits", 0)
    cache_miss = stats.get("cache_miss", 0)
    total_cached = cache_hits + manifest_hits + disk_hits
    if total:
        cache_pct = (total_cached / max(total, 1)) * 100
        log_status(
            f"  [Perf] Cache: {total_cached}/{total} files ({cache_pct:.0f}% hit rate)  |  memory: {cache_hits}  |  manifest: {manifest_hits}  |  disk: {disk_hits}  |  parsed: {cache_miss}"
        )
        log_status(
            f"  [Perf] Timings: manifest load {stats.get('manifest_load_ms', 0.0):.0f} ms  |  discovery {stats.get('discovery_ms', 0.0):.0f} ms  |  "
            f"manifest {stats.get('manifest_ms', 0.0):.0f} ms  |  disk payload {stats.get('disk_cache_ms', 0.0):.0f} ms  |  "
            f"raw parse {stats.get('parse_ms', 0.0):.0f} ms  |  matrix anchor {stats.get('anchor_ms', 0.0):.0f} ms  |  "
            f"per-file loop total {stats.get('loop_total_ms', 0.0):.0f} ms"
        )
    if viewer.matrix_datasets:
        log_status("  Matrix datasets:")
        for key, ds in sorted(viewer.matrix_datasets.items(), key=lambda kv: kv[0]):
            chans = []
            spectra_per_ch = []
            points_per_trace = []
            mtimes = []
            for ch in ds.channels:
                label = ch.get('label') or ch.get('channel_code') or Path(ch.get('filename', '')).stem
                chans.append(label)
                try:
                    spectra_per_ch.append(int(ch.get('spectra_count', 0)))
                except Exception:
                    pass
                pts = ch.get('points_per_trace')
                if pts:
                    try:
                        points_per_trace.append(int(pts))
                    except Exception:
                        pass
                try:
                    mtimes.append(Path(ch.get('path')).stat().st_mtime)
                except Exception:
                    continue
            chan_txt = ", ".join(chans) if chans else "1 channel"
            spectra_txt = ""
            if spectra_per_ch:
                spectra_txt = f" | spectra/ch: {max(spectra_per_ch)}"
            points_txt = ""
            if points_per_trace:
                points_txt = f" | points/trace: {max(points_per_trace)}"
            acq_txt = ""
            if mtimes:
                try:
                    acq_txt = f" | acquired: {datetime.fromtimestamp(min(mtimes)).strftime('%Y-%m-%d %H:%M')}"
                except Exception:
                    pass
            label = key or ds.base or "matrix"
            if ds.base and key and key.startswith(f"{ds.base}_"):
                suffix = key[len(ds.base) + 1 :]
                label = f"{ds.base}_{suffix}"
            log_status(
                f"    - {label}: {ds.cols}x{ds.rows} px | channels: {chan_txt}{spectra_txt}{points_txt}{acq_txt}"
            )
    try:
        verbose = os.environ.get("SXM_VERBOSE")
        json_line = {
            "folder": str(folder),
            "files_scanned": total,
            "spectra_total": stats['total_specs'],
            "single_files": single_files,
            "single_entries": single_entries,
            "matrix_datasets": matrix_count,
            "matrix_spectra": matrix_specs,
            "empty_files": empty_files,
            "invalid_files": invalid_files,
        }
        log_status(f"[SXMViewer-JSON] {json.dumps(json_line)}")
        if verbose:
            log_status("Matrix datasets:")
            for key, ds in viewer.matrix_datasets.items():
                log_status(
                    f"  - {ds.base}: {len(ds.channels)} channel(s)  {ds.rows}x{ds.cols} -> "
                    f"{sum(c.get('spectra_count',0) for c in ds.channels)} spectra"
                )
                for ch in ds.channels:
                    log_status(
                        f"      * {Path(ch['path']).name} ({ch.get('channel_code')}) {ch.get('label','')} "
                        f"-> {ch.get('spectra_count')} spectra"
                    )
    except Exception:
        pass
    return specs, stats


def _coerce_pos_to_nm(value: float) -> float:
    """
    Best-effort unit coercion for spectroscopy positions.

    Heuristic:
    - |v| < 1e-6 -> assume meters, convert to nm.
    - Otherwise assume already in nm.
    """
    try:
        v = float(value)
    except Exception:
        return value
    if abs(v) < 1e-6:
        return v * 1e9
    return v
__all__ = [
    "load_folder",
    "_parse_header_datetime",
    "_scan_spectros",
]
