"""Offline image inventory/OCR regressions. No providers or installation required.

Run: .venv/bin/python ad-hoc/workbench/test_image_support.py
Creates genuine XLSX pictures in a temporary directory and inspects local real
workbooks read-only. Actual OCR runs only if Tesseract + chi_sim + eng exist.
"""
from __future__ import annotations

from dataclasses import replace
import io
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZIP_DEFLATED

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.drawing.spreadsheet_drawing import (
    AbsoluteAnchor, AnchorMarker, OneCellAnchor, TwoCellAnchor,
)
from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
from PIL import Image, ImageDraw, ImageFont

from fdd_utils.workbook import image_support as I


def make_book(directory, count=3):
    path = Path(directory) / "embedded.xlsx"
    png = Path(directory) / "image.png"
    image = Image.new("RGB", (800, 180), "white")
    draw = ImageDraw.Draw(image)
    draw.text((20, 40), "Revenue 12345", fill="black", font=ImageFont.load_default(size=48))
    image.save(png)
    book = Workbook()
    sheet = book.active
    sheet.title = "明细"
    sheet["A1"] = "Text is not an OCR-verified figure"
    anchors = [
        OneCellAnchor(_from=AnchorMarker(col=2, row=3, colOff=1234, rowOff=5678),
                      ext=XDRPositiveSize2D(cx=7620000, cy=1714500)),
        TwoCellAnchor(_from=AnchorMarker(col=1, row=9), to=AnchorMarker(col=5, row=15)),
        AbsoluteAnchor(pos=XDRPoint2D(x=2000, y=3000), ext=XDRPositiveSize2D(cx=7620000, cy=1714500)),
    ]
    for n in range(count):
        picture = ExcelImage(str(png))
        picture.anchor = anchors[n % len(anchors)]
        sheet.add_image(picture)
    empty = book.create_sheet("Empty")
    empty["A1"] = "No pictures"
    hidden = book.create_sheet("Hidden")
    hidden.sheet_state = "hidden"
    hidden.add_image(ExcelImage(str(png)), "D7")
    book.save(path)
    book.close()
    return path


def one_cell(result):
    return next(r for r in result["images"] if r["anchor"]["type"] == "oneCellAnchor")


def rewrite_package(path, replacements):
    with ZipFile(path) as source:
        members = {info.filename: source.read(info.filename) for info in source.infolist()}
    for name, transform in replacements.items():
        members[name] = transform(members[name])
    buffer = io.BytesIO()
    with ZipFile(buffer, "w", ZIP_DEFLATED) as output:
        for name, data in members.items():
            output.writestr(name, data)
    return buffer.getvalue()


class ImageSupportTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = make_book(self.tmp.name)
        I.clear_image_support_cache()

    def tearDown(self):
        self.tmp.cleanup()
        I.clear_image_support_cache()

    def call(self, **kwargs):
        return I.get_sheet_image_support(self.path, "明细", **kwargs)

    def test_genuine_embedded_images_and_exact_sheet_mapping(self):
        book = load_workbook(self.path)
        try:
            self.assertEqual(len(book["明细"]._images), 3)
            self.assertEqual(len(book["Hidden"]._images), 1)
        finally:
            book.close()
        result = self.call()
        self.assertEqual(result["status"], "ok")
        self.assertEqual(len(result["images"]), 3)
        self.assertEqual(result["sheet_state"], "visible")
        self.assertEqual([r["anchor"]["cell_range"] for r in result["images"]], ["B10:F16", "C4", None])
        self.assertEqual(one_cell(result)["anchor"]["from"],
                         {"row": 4, "column": 3, "cell": "C4", "row_offset_emu": 5678, "column_offset_emu": 1234})
        self.assertEqual(result["images"][2]["anchor"]["position_emu"], {"x": 2000, "y": 3000})
        for record in result["images"]:
            self.assertEqual(record["status"], "available")
            self.assertGreater(record["size_bytes"], 0)
            self.assertEqual(len(record["sha256"]), 64)
            self.assertEqual(record["format"], "png")
            self.assertFalse(record["trusted"])
            self.assertFalse(record["use_as_financial_evidence"])
            self.assertTrue(record["anchor"]["range_is_approximate"])
            self.assertEqual(record["ocr"]["status"], "not_requested")
        hidden = I.get_sheet_image_support(self.path, "Hidden")
        self.assertEqual(hidden["sheet_state"], "hidden")
        self.assertEqual(hidden["images"][0]["anchor"]["cell_range"], "D7")
        self.assertEqual(I.get_sheet_image_support(self.path, "Empty")["images"], [])
        self.assertEqual(I.get_sheet_image_support(self.path, "Absent")["status"], "missing_sheet")
        json.dumps(result, ensure_ascii=False, allow_nan=False)

    def test_uploaded_bytes_precede_missing_path(self):
        result = I.get_sheet_image_support("not-on-disk.xlsx", "明细", workbook_bytes=self.path.read_bytes())
        self.assertEqual(len(result["images"]), 3)
        self.assertEqual(result["status"], "ok")
        self.assertEqual(result["workbook_path"], "not-on-disk.xlsx")

    def test_inventory_is_memoized_without_mutable_results_or_bytes(self):
        with patch.object(I, "_inventory", wraps=I._inventory) as inventory:
            first = self.call()
            one_cell(first)["anchor"]["from"]["cell"] = "WRONG"
            second = self.call()
            self.assertEqual(inventory.call_count, 1)
            self.assertEqual(one_cell(second)["anchor"]["from"]["cell"], "C4")
        self.assertNotIn('"data"', json.dumps(second))
        self.assertNotIn('"base64"', json.dumps(second))

    def test_bytes_cache_does_not_confuse_different_workbooks(self):
        data = self.path.read_bytes()
        first = I.get_sheet_image_support("upload", "明细", workbook_bytes=data)
        new = rewrite_package(self.path, {"xl/drawings/drawing1.xml": lambda b: b.replace(b"<row>3</row>", b"<row>4</row>", 1)})
        second = I.get_sheet_image_support("upload", "明细", workbook_bytes=new)
        self.assertEqual(one_cell(first)["anchor"]["cell_range"], "C4")
        self.assertEqual(one_cell(second)["anchor"]["cell_range"], "C5")

    def test_file_cache_invalidates_after_replacement(self):
        self.call()
        new = rewrite_package(self.path, {"xl/drawings/drawing1.xml": lambda b: b.replace(b"<row>3</row>", b"<row>4</row>", 1)})
        self.path.write_bytes(new)
        self.assertEqual(one_cell(self.call())["anchor"]["cell_range"], "C5")

    def test_signed_emu_offsets_and_bounded_sheet_state(self):
        new = rewrite_package(self.path, {
            "xl/drawings/drawing1.xml": lambda b: b.replace(b"<colOff>1234</colOff>", b"<colOff>-1234</colOff>"),
            "xl/workbook.xml": lambda b: b.replace(b'state="visible"', b'state="' + b"x" * 10000 + b'"', 1),
        })
        result = self.call(workbook_bytes=new)
        self.assertEqual(result["sheet_state"], "unknown")
        self.assertEqual(one_cell(result)["anchor"]["from"]["column_offset_emu"], -1234)
        self.assertLess(len(json.dumps(result)), 20000)

    def test_unavailable_tesseract_is_graceful_and_inventory_does_not_run_ocr(self):
        with patch.object(I, "_run_ocr") as recognize:
            self.call()
            recognize.assert_not_called()
            result = self.call(ocr=True, tesseract_cmd=str(Path(self.tmp.name) / "missing tesseract.exe"))
            recognize.assert_not_called()
        self.assertEqual(result["status"], "ok")
        self.assertTrue(all(r["ocr"]["status"] == "unavailable" for r in result["images"]))

    def test_command_config_environment_path_precedence(self):
        with patch.object(I.shutil, "which", side_effect=lambda cmd: cmd), patch.dict(os.environ, {"FDD_TESSERACT_CMD": "env", "TESSERACT_CMD": "legacy"}):
            self.assertEqual(Path(I._resolve_tesseract("explicit", {"tesseract_cmd": "config"})).name, "explicit")
            self.assertEqual(Path(I._resolve_tesseract(None, {"tesseract_cmd": "config"})).name, "config")
            self.assertEqual(Path(I._resolve_tesseract(None, {"tesseract_path": "config-path"})).name, "config-path")
            self.assertEqual(Path(I._resolve_tesseract(None, None)).name, "env")
        with patch.object(I.shutil, "which", return_value=None) as which, patch.dict(os.environ, {}, clear=True):
            self.assertIsNone(I._resolve_tesseract(None, None))
            which.assert_called_once_with("tesseract")

    def test_ocr_is_memoized_by_image_content_and_never_trusted(self):
        with patch.object(I, "_resolve_tesseract", return_value=sys.executable), patch.object(I, "_run_ocr", return_value=I._ocr_record("ok", "Revenue 12345")) as recognize:
            result = self.call(ocr=True)
            self.assertEqual(recognize.call_count, 1)  # identical picture bytes at three anchors
            result["images"][0]["ocr"]["text"] = "mutated"
            second = self.call(ocr=True)
            self.assertEqual(recognize.call_count, 1)
        for record in second["images"]:
            self.assertEqual(record["ocr"]["text"], "Revenue 12345")
            self.assertFalse(record["ocr"]["trusted"])
            self.assertFalse(record["ocr"]["use_as_financial_evidence"])
            self.assertNotIn("figures", record)
        json.dumps(second, allow_nan=False)

    def test_image_count_and_byte_and_xml_budgets(self):
        result = self.call(limits=replace(I.ImageSupportLimits(), max_images=1))
        self.assertEqual(len(result["images"]), 1)
        self.assertEqual(result["status"], "limited")
        self.assertTrue(result["truncated"])
        result = self.call(limits=replace(I.ImageSupportLimits(), max_image_bytes=1))
        self.assertTrue(all(r["status"] == "image_size_limit" for r in result["images"]))
        result = self.call(limits=replace(I.ImageSupportLimits(), max_xml_bytes=1))
        self.assertEqual(result["status"], "limited")
        result = self.call(limits=replace(I.ImageSupportLimits(), max_workbook_bytes=1))
        self.assertEqual(result["warnings"], ["workbook_size_limit"])
        result = self.call(limits=replace(I.ImageSupportLimits(), max_zip_entries=1))
        self.assertEqual(result["warnings"], ["zip_entry_limit"])
        for kwargs in [{"max_images": 0}, {"max_images": 17}, {"max_images": 1.5}, {"ocr_timeout_seconds": float("nan")}]:
            with self.assertRaises(ValueError):
                I.ImageSupportLimits(**kwargs)

    def test_ocr_attempt_and_time_limits(self):
        with patch.object(I, "_resolve_tesseract", return_value=sys.executable), patch.object(I, "_run_ocr", return_value=I._ocr_record("failed")) as recognize:
            result = self.call(ocr=True, limits=replace(I.ImageSupportLimits(), max_ocr_images=1))
            self.assertEqual(recognize.call_count, 1)
            self.assertEqual([r["ocr"]["status"] for r in result["images"]], ["failed", "budget_limit", "budget_limit"])
        with patch.object(I, "_resolve_tesseract", return_value=sys.executable), patch.object(I.time, "monotonic", side_effect=[0, 31, 32, 33]), patch.object(I, "_run_ocr") as recognize:
            result = self.call(ocr=True)
            recognize.assert_not_called()
            self.assertTrue(all(r["ocr"]["status"] == "budget_limit" for r in result["images"]))

    def test_subprocess_is_local_bounded_and_chinese_english(self):
        with ZipFile(self.path) as archive:
            data = archive.read("xl/media/image1.png")

        def fake_run(command, **kwargs):
            self.assertEqual(command[0], "C:/Program Files/Tesseract-OCR/tesseract.exe")
            self.assertEqual(command[2:], ["stdout", "-l", "chi_sim+eng", "--psm", "6"])
            self.assertTrue(Path(command[1]).exists())
            self.assertEqual(kwargs["timeout"], 1.5)
            self.assertNotIn("shell", kwargs)
            kwargs["stdout"].write("利润 12345\x00\nignored".encode("utf-8"))
            return subprocess.CompletedProcess(command, 0)

        limits = replace(I.ImageSupportLimits(), max_ocr_chars=7)
        with patch.object(I.subprocess, "run", side_effect=fake_run):
            recognized = I._run_ocr(data, "C:/Program Files/Tesseract-OCR/tesseract.exe", limits, 1.5)
        self.assertEqual(recognized["text"], "利润 1234")
        self.assertTrue(recognized["truncated"])
        with patch.object(I.subprocess, "run", side_effect=subprocess.TimeoutExpired("tesseract", 1)):
            self.assertEqual(I._run_ocr(data, "tesseract", limits, 1)["status"], "timeout")
        self.assertEqual(I._run_ocr(b"not an image", "tesseract", limits, 1)["status"], "unsupported_image")
        self.assertEqual(I._run_ocr(data, "tesseract", replace(limits, max_image_pixels=1), 1)["status"], "pixel_limit")

    def test_external_and_missing_media_are_not_fetched(self):
        rels = "xl/drawings/_rels/drawing1.xml.rels"
        external = rewrite_package(self.path, {rels: lambda b: b.replace(b'Target="/xl/media/image1.png"', b'Target="https://example.invalid/image.png" TargetMode="External"')})
        result = self.call(workbook_bytes=external, ocr=True)
        self.assertEqual(one_cell(result)["status"], "external_link")
        self.assertIsNone(one_cell(result)["media_part"])
        missing = rewrite_package(self.path, {rels: lambda b: b.replace(b'image1.png', b'absent.png')})
        self.assertEqual(one_cell(self.call(workbook_bytes=missing))["status"], "missing_media")

    def test_bad_files_dtd_and_path_traversal_are_graceful(self):
        self.assertEqual(self.call(workbook_bytes=b"not zip")["status"], "error")
        self.assertEqual(I.get_sheet_image_support(Path(self.tmp.name) / "absent.xlsx", "Data")["status"], "unavailable")
        malicious = rewrite_package(self.path, {"xl/workbook.xml": lambda b: b'<!DOCTYPE workbook [<!ENTITY x "bomb">]>' + b})
        self.assertEqual(self.call(workbook_bytes=malicious)["status"], "error")
        self.assertIsNone(I._target("xl/drawings/drawing1.xml", "../../../etc/passwd"))
        self.assertIsNone(I._target("xl/drawings/drawing1.xml", "https://example.invalid/pic.png"))
        self.assertEqual(I._target("xl/drawings/drawing1.xml", "../media/image1.png"), "xl/media/image1.png")

    def test_process_caches_are_bounded(self):
        for n in range(150):
            I._put(I._INVENTORY_CACHE, n, {"n": n}, 16)
            I._put(I._OCR_CACHE, n, {"n": n}, 128)
        self.assertEqual(len(I._INVENTORY_CACHE), 16)
        self.assertEqual(len(I._OCR_CACHE), 128)
        I.clear_image_support_cache()
        self.assertFalse(I._INVENTORY_CACHE)
        self.assertFalse(I._OCR_CACHE)

    def test_actual_local_workbooks_read_only(self):
        available = sorted({p.resolve(): p for p in ROOT.glob("*databook*.xlsx")}.values())      # every real databook in the checkout (gitignored), by whatever name
        if not available:
            self.skipTest("real databooks not present in this checkout")
        for path in available:
            before = path.stat()
            book = load_workbook(path, read_only=True)
            try:
                title = book.sheetnames[0]
            finally:
                book.close()
            result = I.get_sheet_image_support(path, title)
            self.assertEqual(result["status"], "ok", f"{path.name}: {result['warnings']}")
            with ZipFile(path) as archive:
                if not any(i.filename.startswith("xl/media/") for i in archive.infolist()):
                    self.assertEqual(result["images"], [])
            after = path.stat()
            self.assertEqual((before.st_size, before.st_mtime_ns), (after.st_size, after.st_mtime_ns))

    def test_actual_local_tesseract_when_already_available(self):
        executable = I._resolve_tesseract(None, None)
        if not executable:
            self.skipTest("Tesseract is not locally installed/on PATH; no installation or external call")
        try:
            run = subprocess.run([executable, "--list-langs"], capture_output=True, text=True, timeout=5, check=False)
        except (OSError, subprocess.TimeoutExpired):
            self.skipTest("local Tesseract language inventory unavailable")
        languages = set(run.stdout.splitlines())
        if not {"chi_sim", "eng"}.issubset(languages):
            self.skipTest("local Tesseract needs chi_sim and eng language data; not installing")
        result = self.call(ocr=True, tesseract_cmd=executable)
        recognized = result["images"][0]["ocr"]
        self.assertEqual(recognized["status"], "ok")
        self.assertIn("12345", recognized["text"])
        self.assertFalse(recognized["trusted"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
