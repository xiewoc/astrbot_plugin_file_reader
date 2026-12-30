"""Regression tests for resource-limited document parsing in separate workers."""

from __future__ import annotations

import asyncio
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

from test_document_formats import _create_pdf
from test_plugin_hooks import FakeEvent, FileSegment, _load_plugin

WORKSPACE = Path(__file__).resolve().parents[1]


class ResourceLimitTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.main = _load_plugin()

    def setUp(self):
        (WORKSPACE / ".local").mkdir(exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(dir=WORKSPACE / ".local")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.xlsx = self.root / "report.xlsx"
        if self.main.PANDAS_AVAILABLE:
            from openpyxl import Workbook

            workbook = Workbook()
            workbook.active["A1"] = "XLSX_RESOURCE_MARKER"
            workbook.save(self.xlsx)
        self.pdf = self.root / "report.pdf"
        _create_pdf(self.pdf, "PDF_RESOURCE_MARKER")
        self.txt = self.root / "healthy.txt"
        self.txt.write_text("BOT_STILL_ALIVE", encoding="utf-8")

    def _reader(self, **limits):
        return self.main.FileReader(max_file_size=20 * 1024 * 1024, **limits)

    def test_document_parsing_happens_in_worker_not_bot_process(self):
        """Parent-side parser monkeypatches cannot affect the separate worker."""
        if not self.main.PANDAS_AVAILABLE:
            self.skipTest("pandas not installed")
        import document_parsers as parsers

        reader = self._reader()
        # These in-process canaries would fire if any parser were still executed
        # in the bot process instead of the fresh interpreter spawned below.
        with (
            patch.object(parsers, "parse_excel", side_effect=AssertionError("parent parsed xlsx")),
            patch.object(parsers, "parse_pdf", side_effect=AssertionError("parent parsed pdf")),
        ):
            workbook_text = reader.read_file(self.xlsx, max_length=40000)
            pdf_text = reader.read_file(self.pdf, max_length=40000)
        self.assertFalse(hasattr(self.main, "pd"))
        self.assertFalse(hasattr(self.main, "pdf_extract_pages"))
        self.assertIn("XLSX_RESOURCE_MARKER", workbook_text)
        self.assertIn("PDF_RESOURCE_MARKER", pdf_text)

    def test_cpu_limit_stops_expensive_document_and_parent_survives(self):
        if not self.main.PANDAS_AVAILABLE:
            self.skipTest("pandas not installed")
        reader = self._reader(
            cpu_limit_seconds=0.02, wall_timeout_seconds=20,
            memory_limit_bytes=512 * 1024 * 1024,
        )
        started = time.monotonic()
        with self.assertRaises(self.main.ResourceLimitError) as caught:
            reader.read_file(self.xlsx, max_length=40000)
        self.assertEqual(caught.exception.resource, "cpu")
        self.assertLess(time.monotonic() - started, 8)
        # The exact same process still parses a well-behaved document.
        healthy = self._reader().read_file(self.txt, max_length=40000)
        self.assertIn("BOT_STILL_ALIVE", healthy)

    def test_memory_limit_stops_document_before_it_can_exhaust_parent(self):
        if not self.main.PANDAS_AVAILABLE:
            self.skipTest("pandas not installed")
        reader = self._reader(
            cpu_limit_seconds=20, wall_timeout_seconds=20,
            memory_limit_bytes=32 * 1024 * 1024,
        )
        started = time.monotonic()
        with self.assertRaises(self.main.ResourceLimitError) as caught:
            reader.read_file(self.xlsx, max_length=40000)
        self.assertEqual(caught.exception.resource, "memory")
        self.assertLess(time.monotonic() - started, 10)
        self.assertIn("BOT_STILL_ALIVE", self._reader().read_file(self.txt, max_length=40000))

    def test_wall_clock_limit_reaps_worker_without_waiting_for_parser(self):
        if not self.main.PANDAS_AVAILABLE:
            self.skipTest("pandas not installed")
        reader = self._reader(
            cpu_limit_seconds=20, wall_timeout_seconds=0.05,
            memory_limit_bytes=512 * 1024 * 1024,
        )
        started = time.monotonic()
        with self.assertRaises(self.main.ResourceLimitError) as caught:
            reader.read_file(self.xlsx, max_length=40000)
        self.assertEqual(caught.exception.resource, "wall")
        self.assertLess(time.monotonic() - started, 5)
        self.assertIn("BOT_STILL_ALIVE", self._reader().read_file(self.txt, max_length=40000))

    def test_upload_resource_failure_is_discarded_and_not_cached(self):
        if not self.main.PANDAS_AVAILABLE:
            self.skipTest("pandas not installed")
        plugin = self.main.astrbot_plugin_file_reader(context=None)
        plugin.file_reader = self._reader(
            cpu_limit_seconds=0.02, wall_timeout_seconds=20,
            memory_limit_bytes=512 * 1024 * 1024,
        )
        event = FakeEvent("group-R", "user-1", [FileSegment(str(self.xlsx), "report.xlsx")])
        asyncio.run(plugin.on_receive_msg(event))
        self.assertEqual(plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-R"), [])
        self.assertEqual(plugin.reading_history, [])
        # A normal upload in the same plugin instance is still accepted.
        plugin.file_reader = self._reader()
        healthy = FakeEvent("group-R", "user-1", [FileSegment(str(self.txt), "healthy.txt")])
        asyncio.run(plugin.on_receive_msg(healthy))
        self.assertEqual(len(plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-R")), 1)


if __name__ == "__main__":
    unittest.main()
