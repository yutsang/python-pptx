"""Offline picture context for a single XLSX/XLSM sheet; never financial evidence.

``get_sheet_image_support(path, sheet, workbook_bytes=uploaded_bytes, ocr=True)``
returns JSON-compatible metadata and optional *untrusted* OCR text. It does not
modify the workbook, call a provider, download linked pictures, or parse numbers.
OCR is opt-in and uses only an already-installed Tesseract CLI (Windows supported).
An explicit ``tesseract_cmd`` overrides ``config['tesseract_cmd']`` (or
``config['tesseract_path']``), then FDD_TESSERACT_CMD / TESSERACT_CMD, then PATH.
The command is a single executable path, not a shell command. Language is always
chi_sim+eng; install those language files locally if OCR reports failure.

Ranges describe drawing anchor markers, NOT table association or exact rendered
coverage. One-cell anchors report only their origin; absolute anchors have no
cell range. Legacy VML, header/footer and modern in-cell pictures are not covered.
Results and OCR are memoized in bounded process-local caches; no image bytes are
retained. ``clear_image_support_cache()`` clears both. No integration side effects.
"""
from __future__ import annotations

from collections import OrderedDict
from copy import deepcopy
from dataclasses import dataclass
import hashlib
import io
import os
from pathlib import Path
import posixpath
import shutil
import subprocess
import tempfile
import threading
import time
from typing import Any, Mapping
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

__all__ = ["ImageSupportLimits", "get_sheet_image_support", "clear_image_support_cache"]

_LANGUAGE = "chi_sim+eng"
_CACHE_LOCK = threading.RLock()
_INVENTORY_CACHE: OrderedDict = OrderedDict()
_OCR_CACHE: OrderedDict = OrderedDict()


@dataclass(frozen=True)
class ImageSupportLimits:
    """Per-call budgets. Values can be reduced, but never exceed these defaults."""

    max_images: int = 16
    max_ocr_images: int = 8
    max_workbook_bytes: int = 128 * 1024 * 1024
    max_zip_entries: int = 20000
    max_xml_bytes: int = 16 * 1024 * 1024
    max_image_bytes: int = 8 * 1024 * 1024
    max_total_read_bytes: int = 64 * 1024 * 1024
    max_image_pixels: int = 20_000_000
    max_ocr_chars: int = 4000
    ocr_timeout_seconds: float = 10.0
    max_ocr_seconds: float = 30.0

    def __post_init__(self):
        for name, field in self.__dataclass_fields__.items():
            value = getattr(self, name)
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                raise ValueError(f"{name} must be a positive number")
            if not 0 < value <= field.default:
                raise ValueError(f"{name} must be > 0 and <= {field.default}")
            if not name.endswith("seconds") and not isinstance(value, int):
                raise ValueError(f"{name} must be an integer")


def _get(cache, key):
    with _CACHE_LOCK:
        if key not in cache:
            return None
        cache.move_to_end(key)
        return deepcopy(cache[key])


def _put(cache, key, value, capacity):
    with _CACHE_LOCK:
        cache[key] = deepcopy(value)
        cache.move_to_end(key)
        while len(cache) > capacity:
            cache.popitem(last=False)


def clear_image_support_cache() -> None:
    """Clear process-local metadata and OCR memoization, e.g. after an OCR update."""
    with _CACHE_LOCK:
        _INVENTORY_CACHE.clear()
        _OCR_CACHE.clear()


class _BudgetExceeded(ValueError):
    pass


class _Package:
    def __init__(self, archive, limits):
        self.archive, self.limits = archive, limits
        self.remaining = limits.max_total_read_bytes
        if len(archive.infolist()) > limits.max_zip_entries:
            raise _BudgetExceeded("zip_entry_limit")

    def read(self, name, maximum):
        size = self.archive.getinfo(name).file_size
        if size > maximum or size > self.remaining:
            raise _BudgetExceeded("package_read_limit")
        self.remaining -= size
        return self.archive.read(name)

    def xml(self, name):
        data = self.read(name, self.limits.max_xml_bytes)
        # Do not allow entity expansion or DTDs in supplied workbook XML.
        upper = data.upper()
        if b"<!DOCTYPE" in upper or b"<!ENTITY" in upper or b"\x00" in data:
            raise ValueError("unsupported_xml")
        return ET.fromstring(data)


def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _attr(element, name):
    return next((v for k, v in element.attrib.items() if _local(k) == name), None)


def _child(element, name):
    return next((c for c in element if _local(c.tag) == name), None)


def _target(part, target):
    """Resolve package-relative names without filesystem extraction or URLs."""
    if not target or ":" in target or "\\" in target:
        return None
    path = posixpath.normpath(target.lstrip("/") if target.startswith("/")
                              else posixpath.join(posixpath.dirname(part), target))
    return path if path.startswith("xl/") and "/../" not in path else None


def _relationships(package, part):
    relpath = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    try:
        root = package.xml(relpath)
    except KeyError:
        return {}
    return {r.get("Id"): {"type": r.get("Type", "").rsplit("/", 1)[-1],
                           "external": r.get("TargetMode", "").lower() == "external",
                           "target": _target(part, r.get("Target", ""))}
            for r in root if _local(r.tag) == "Relationship"}


def _integer(value, maximum=2**53 - 1, minimum=0):
    try:
        number = int(value)
        return number if minimum <= number <= maximum else None
    except (ValueError, TypeError):
        return None


def _cell(row, column):
    if row is None or column is None:
        return None
    letters = ""
    number = column + 1
    while number:
        number, rem = divmod(number - 1, 26)
        letters = chr(65 + rem) + letters
    return f"{letters}{row + 1}"


def _marker(anchor, name):
    element = _child(anchor, name)
    if element is None:
        return None
    values = {_local(c.tag): c.text for c in element}
    row = _integer(values.get("row"), 1048575)
    col = _integer(values.get("col"), 16383)
    return {"row": row + 1 if row is not None else None,
            "column": col + 1 if col is not None else None,
            "cell": _cell(row, col),
            "row_offset_emu": _integer(values.get("rowOff"), minimum=-(2**53 - 1)),
            "column_offset_emu": _integer(values.get("colOff"), minimum=-(2**53 - 1))}


def _anchor_record(anchor):
    start, end = _marker(anchor, "from"), _marker(anchor, "to")
    cell_range = start["cell"] if start else None
    if cell_range and end and end["cell"]:
        cell_range += ":" + end["cell"]
    pos, ext = _child(anchor, "pos"), _child(anchor, "ext")
    return {"type": _local(anchor.tag), "from": start, "to": end,
            "position_emu": {k: _integer(pos.get(k), minimum=-(2**53 - 1)) for k in ("x", "y")} if pos is not None else None,
            "extent_emu": {k: _integer(ext.get(k)) for k in ("cx", "cy")} if ext is not None else None,
            "cell_range": cell_range, "range_is_approximate": True}


def _ocr_record(status, text="", truncated=False):
    return {"status": status, "text": text, "language": _LANGUAGE,
            "truncated": truncated, "trusted": False, "use_as_financial_evidence": False}


def _warning(result, message):
    if message not in result["warnings"] and len(result["warnings"]) < 8:
        result["warnings"].append(message)


def _inventory(package, sheet_name, result):
    root = package.xml("xl/workbook.xml")
    sheets = next((e for e in root if _local(e.tag) == "sheets"), [])
    sheet = next((e for e in sheets if e.get("name") == sheet_name), None)
    if sheet is None:
        result["status"] = "missing_sheet"
        return
    relations = _relationships(package, "xl/workbook.xml")
    rel = relations.get(_attr(sheet, "id"), {})
    part = rel.get("target")
    if not part or rel.get("external"):
        raise ValueError("invalid_sheet_relationship")
    state = sheet.get("state", "visible")
    result["sheet_state"] = state if state in {"visible", "hidden", "veryHidden"} else "unknown"
    sheet_root = package.xml(part)
    sheet_rels = _relationships(package, part)
    for reference in sheet_root.iter():
        if _local(reference.tag) != "drawing":
            continue
        drawing_rel = sheet_rels.get(_attr(reference, "id"), {})
        drawing = drawing_rel.get("target")
        if drawing_rel.get("external") or not drawing:
            _warning(result, "unavailable_drawing")
            continue
        drawing_root = package.xml(drawing)
        picture_rels = _relationships(package, drawing)
        for anchor in drawing_root:
            if _local(anchor.tag) not in {"oneCellAnchor", "twoCellAnchor", "absoluteAnchor"}:
                continue
            for picture in anchor.iter():
                if _local(picture.tag) != "pic":
                    continue
                if len(result["images"]) >= package.limits.max_images:
                    result["truncated"] = True
                    result["status"] = "limited"
                    return
                blip = next((e for e in picture.iter() if _local(e.tag) == "blip"), None)
                rid = (_attr(blip, "embed") or _attr(blip, "link")) if blip is not None else None
                image_rel = picture_rels.get(rid, {})
                media = image_rel.get("target")
                linked = image_rel.get("external", False)
                record = {"image_id": f"image_{len(result['images']) + 1}",
                          "sheet": sheet_name, "drawing_part": drawing[:512],
                          "media_part": media[:512] if media and not linked else None,
                          "anchor": _anchor_record(anchor), "size_bytes": None,
                          "sha256": None, "format": None,
                          "status": "external_link" if linked else "missing_media",
                          "trusted": False, "use_as_financial_evidence": False,
                          "ocr": _ocr_record("not_requested")}
                result["images"].append(record)
                if media and not linked:
                    try:
                        info = package.archive.getinfo(media)
                        record["size_bytes"] = info.file_size
                        record["format"] = posixpath.splitext(media)[1].lstrip(".").lower()[:16]
                        data = package.read(media, package.limits.max_image_bytes)
                        record["sha256"] = hashlib.sha256(data).hexdigest()
                        record["status"] = "available"
                    except _BudgetExceeded:
                        record["status"] = "image_size_limit"
                    except KeyError:
                        pass


def _resolve_tesseract(command, config):
    chosen = command or (config or {}).get("tesseract_cmd") or (config or {}).get("tesseract_path")
    chosen = chosen or os.environ.get("FDD_TESSERACT_CMD") or os.environ.get("TESSERACT_CMD") or "tesseract"
    executable = shutil.which(os.fspath(chosen))
    if not executable:
        return None
    return str(Path(executable).resolve())


def _run_ocr(data, executable, limits, timeout):
    """Decode locally and run without a shell; close all files before Windows CLI use."""
    try:
        from PIL import Image, UnidentifiedImageError
    except ImportError:
        return _ocr_record("decoder_unavailable")
    try:
        with Image.open(io.BytesIO(data)) as image:
            if image.width * image.height > limits.max_image_pixels:
                return _ocr_record("pixel_limit")
            with tempfile.TemporaryDirectory(prefix="fdd_ocr_") as tmp:
                source = Path(tmp) / "picture.png"
                image.convert("RGB").save(source)
                with (Path(tmp) / "output.txt").open("w+b") as output:
                    kwargs = {"creationflags": subprocess.CREATE_NO_WINDOW} if os.name == "nt" else {}
                    run = subprocess.run([executable, str(source), "stdout", "-l", _LANGUAGE, "--psm", "6"],
                                         stdout=output, stderr=subprocess.DEVNULL, timeout=timeout,
                                         check=False, **kwargs)
                    if run.returncode:
                        return _ocr_record("failed")
                    output.seek(0)
                    raw = output.read(limits.max_ocr_chars * 4 + 1)
                    text = raw.decode("utf-8", errors="replace").strip()
                    # Strip controls that can confuse downstream rendering; retain tabs/newlines.
                    text = "".join(c for c in text if c in "\n\t" or ord(c) >= 32)
                    truncated = len(text) > limits.max_ocr_chars or len(raw) > limits.max_ocr_chars * 4
                    return _ocr_record("ok" if text else "empty", text[:limits.max_ocr_chars], truncated)
    except subprocess.TimeoutExpired:
        return _ocr_record("timeout")
    except (FileNotFoundError, PermissionError):
        return _ocr_record("unavailable")
    except (UnidentifiedImageError, OSError, ValueError, Image.DecompressionBombError):
        return _ocr_record("unsupported_image")


def get_sheet_image_support(
    workbook_path: str | os.PathLike,
    sheet_name: str,
    *,
    workbook_bytes: bytes | None = None,
    ocr: bool = False,
    tesseract_cmd: str | os.PathLike | None = None,
    config: Mapping[str, Any] | None = None,
    limits: ImageSupportLimits | None = None,
) -> dict[str, Any]:
    """Return bounded picture records for an exact sheet name, optionally with OCR.

    Available uploaded ``workbook_bytes`` take precedence over the path (which
    need not exist). No bytes/base64/PIL objects are returned. Errors in a file
    become status/warnings, not financial data. Invalid API budgets raise
    ValueError. ``status`` is ok, limited, missing_sheet, unavailable or error;
    ``images`` can contain partial inventory when status is limited/error.
    Every picture and OCR result explicitly forbids use as financial evidence.
    """
    limits = limits or ImageSupportLimits()
    result = {"schema_version": 1, "workbook_path": os.fspath(workbook_path)[:1024],
              "sheet": sheet_name, "sheet_state": None, "status": "ok",
              "images": [], "truncated": False, "warnings": [],
              "trusted": False, "use_as_financial_evidence": False}
    if not isinstance(sheet_name, str) or len(sheet_name) > 31:
        raise ValueError("sheet_name must be an Excel sheet name (at most 31 characters)")
    try:
        if workbook_bytes is not None:
            if not isinstance(workbook_bytes, bytes):
                raise TypeError("workbook_bytes must be bytes")
            if len(workbook_bytes) > limits.max_workbook_bytes:
                raise _BudgetExceeded("workbook_size_limit")
            source_key = ("bytes", hashlib.sha256(workbook_bytes).hexdigest())
            source = io.BytesIO(workbook_bytes)
        else:
            path = Path(workbook_path).resolve()
            stat = path.stat()
            if stat.st_size > limits.max_workbook_bytes:
                raise _BudgetExceeded("workbook_size_limit")
            source_key = ("path", str(path), stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns)
            source = path
        inventory_key = (source_key, sheet_name, limits)
        cached = _get(_INVENTORY_CACHE, inventory_key)
        if cached is None:
            with ZipFile(source) as archive:
                package = _Package(archive, limits)
                _inventory(package, sheet_name, result)
                read_remaining = package.remaining
            _put(_INVENTORY_CACHE, inventory_key, result, 16)
        else:
            result = cached
            result["workbook_path"] = os.fspath(workbook_path)[:1024]
            read_remaining = limits.max_total_read_bytes
        if not ocr or not result["images"]:
            return result
        executable = _resolve_tesseract(tesseract_cmd, config)
        if not executable:
            for record in result["images"]:
                record["ocr"] = _ocr_record("unavailable" if record["status"] == "available" else "not_eligible")
            return result
        stat = Path(executable).stat()
        executable_key = (executable, stat.st_size, stat.st_mtime_ns)
        deadline = time.monotonic() + limits.max_ocr_seconds
        attempted = 0
        with ZipFile(source) as archive:
            package = _Package(archive, limits)
            package.remaining = read_remaining
            for record in result["images"]:
                if record["status"] != "available":
                    record["ocr"] = _ocr_record("not_eligible")
                    continue
                key = (record["sha256"], executable_key, limits.max_image_pixels, limits.max_ocr_chars)
                recognized = _get(_OCR_CACHE, key)
                if recognized is not None:
                    record["ocr"] = recognized
                    continue
                remaining = deadline - time.monotonic()
                if attempted >= limits.max_ocr_images or remaining <= 0:
                    record["ocr"] = _ocr_record("budget_limit")
                    continue
                attempted += 1
                try:
                    data = package.read(record["media_part"], limits.max_image_bytes)
                    # Refuse a concurrent workbook replacement between inventory and OCR.
                    if hashlib.sha256(data).hexdigest() != record["sha256"]:
                        record["ocr"] = _ocr_record("source_changed")
                        continue
                    record["ocr"] = _run_ocr(data, executable, limits, min(remaining, limits.ocr_timeout_seconds))
                    if record["ocr"]["status"] in {"ok", "empty", "unsupported_image", "pixel_limit"}:
                        _put(_OCR_CACHE, key, record["ocr"], 128)
                except _BudgetExceeded:
                    record["ocr"] = _ocr_record("budget_limit")
        return result
    except _BudgetExceeded as exc:
        result["status"], result["truncated"] = "limited", True
        result["warnings"].append(str(exc))
    except (FileNotFoundError, PermissionError):
        result["status"] = "unavailable"
        result["warnings"].append("workbook_or_executable_unavailable")
    except (BadZipFile, ET.ParseError, KeyError, OSError, ValueError):
        result["status"] = "error"
        result["warnings"].append("invalid_or_unsupported_workbook")
    result["warnings"] = list(dict.fromkeys(result["warnings"]))[:8]
    return result
