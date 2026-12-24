import email.message
from pathlib import Path
import tempfile
import threading
import unittest
from unittest.mock import patch
from zipfile import ZipFile

import openpyxl
import checker


class WorkbookTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.src = Path(self.temp.name) / "links.xlsx"
        self.dst = Path(self.temp.name) / "results.xlsx"
        book = openpyxl.Workbook()
        sheet = book.active
        sheet["G1"] = "URL"
        sheet["H1"] = "Status"
        sheet["A2"] = "Keep this"
        sheet["G2"] = "https://example.com/a"
        sheet["I2"] = "=1+2"
        sheet["G3"] = "Click"
        sheet["G3"].hyperlink = "https://example.org/b"
        sheet["H3"] = "old status"
        sheet["H4"] = "unchanged"
        sheet["G5"] = '=HYPERLINK("https://example.net/c","Open")'
        sheet["G6"] = "https://example.org/"
        extra = book.create_sheet("Other")
        extra["G1"] = "URL"
        extra["G2"] = "https://example.net/another"
        book.save(self.src)

    def test_reads_g_and_patches_only_h(self):
        original = self.src.read_bytes()
        workbook = checker.Workbook(self.src)
        rows = list(workbook.rows.items())
        self.assertEqual(len(rows), 5)
        self.assertEqual([x["url"] for _, x in rows], [
            "https://example.com/a", "https://example.org/b",
            "https://example.net/c", "https://example.org/", "https://example.net/another"])
        workbook.save(self.dst, dict(zip((k for k, _ in rows), [
            checker.OK, checker.BAD, checker.UNKNOWN, checker.OK, checker.BAD])))
        result = openpyxl.load_workbook(self.dst)
        self.assertEqual(result.active["H2"].value, checker.OK)
        self.assertEqual(result.active["H3"].value, checker.BAD)
        self.assertEqual(result.active["H4"].value, "unchanged")
        self.assertEqual(result.active["H5"].value, checker.UNKNOWN)
        self.assertEqual(result.active["H6"].value, checker.OK)
        self.assertEqual(result.active["A2"].value, "Keep this")
        self.assertEqual(result.active["I2"].value, "=1+2")
        self.assertEqual(result.active["G3"].hyperlink.target, "https://example.org/b")
        self.assertEqual(result["Other"]["H2"].value, checker.BAD)
        self.assertEqual(self.src.read_bytes(), original)
        with ZipFile(self.src) as src, ZipFile(self.dst) as dst:
            for name in src.namelist():
                if name not in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"):
                    self.assertEqual(src.read(name), dst.read(name), name)

    def test_formula_in_h_is_protected(self):
        book = openpyxl.load_workbook(self.src)
        book.active["H2"] = "=3+4"
        book.save(self.src)
        workbook = checker.Workbook(self.src)
        with self.assertRaises(ValueError):
            workbook.save(self.dst, {next(iter(workbook.rows)): checker.OK})
        self.assertFalse(self.dst.exists())

    def test_run_writes_uncertain_status(self):
        workbook = checker.Workbook(self.src)
        with patch.object(checker, "check_url", return_value=(checker.UNKNOWN, "Inconclusive")), \
             patch.object(checker, "SPACING", 0):
            checker.run(workbook, self.dst, {}, False, False, threading.Event(), lambda _: None)
        result = openpyxl.load_workbook(self.dst)
        self.assertEqual(result.active["H2"].value, checker.UNKNOWN)


class ContentTests(unittest.TestCase):
    def check(self, code, mime, body):
        headers = email.message.Message()
        headers["Content-Type"] = mime
        with patch.object(checker, "fetch", return_value=(code, "https://example.com/resource", headers, body)):
            return checker.inspect("https://example.com/resource", threading.Event())[0]

    def test_pdf_signature(self):
        self.assertEqual(self.check(200, "application/pdf", b"%PDF-1.7 " + b"example" * 8), checker.OK)

    def test_missing_resource(self):
        self.assertEqual(self.check(404, "text/html", b""), checker.BAD)

    def test_temporary_failure(self):
        self.assertEqual(self.check(503, "text/html", b""), checker.UNKNOWN)

    def test_html_content(self):
        html = b"<html><main>" + b"This is meaningful sample content for the test of the link checker. " * 4 + b"</main></html>"
        self.assertEqual(self.check(200, "text/html", html), checker.OK)

    def test_html_missing_message(self):
        self.assertEqual(self.check(200, "text/html", b"<html><title>Page not found</title></html>"), checker.BAD)

    def test_only_empty_links_are_skipped(self):
        self.assertTrue(checker.skip_url(" "))
        self.assertFalse(checker.skip_url("https://example.org/"))


if __name__ == "__main__":
    unittest.main()
