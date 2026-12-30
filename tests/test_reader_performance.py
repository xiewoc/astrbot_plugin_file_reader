"""Performance/structure regressions: lazy imports, cache hits and bounded concurrency."""

from __future__ import annotations

import asyncio
import os
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

from test_plugin_hooks import FakeEvent, FileSegment, _load_plugin

WORKSPACE = Path(__file__).resolve().parents[1]


class FakeReader:
    """Thread-safe stand-in for the process-isolated parser."""

    max_file_size = 20 * 1024 * 1024

    def __init__(self, delays: dict[str, float] | None = None, default_delay: float = 0.0):
        self.delays = delays or {}
        self.default_delay = default_delay
        self.calls: list[str] = []
        self.active = 0
        self.peak = 0
        self._lock = threading.Lock()

    def read_file(self, path: str, max_length: int | None = None) -> str:
        name = Path(path).name
        with self._lock:
            self.calls.append(name)
            self.active += 1
            self.peak = max(self.peak, self.active)
        try:
            time.sleep(self.delays.get(name, self.default_delay))
            return "TEXT:" + Path(path).read_text(encoding="utf-8")
        finally:
            with self._lock:
                self.active -= 1


class PipelinePerformanceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.main = _load_plugin()

    def setUp(self):
        (WORKSPACE / ".local").mkdir(exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(dir=WORKSPACE / ".local")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        for name, text in (("alpha.txt", "ALPHA"), ("beta.txt", "BETA"), ("gamma.txt", "GAMMA"), ("delta.txt", "DELTA")):
            (self.root / name).write_text(text, encoding="utf-8")

    def _plugin(self, reader: FakeReader, **kwargs):
        plugin = self.main.astrbot_plugin_file_reader(context=None, **kwargs)
        plugin.file_reader = reader
        return plugin

    def test_reader_core_does_not_load_heavy_parsers_into_bot_process(self):
        code = (
            "import sys\n"
            f"sys.path.insert(0, {str(WORKSPACE.parent)!r})\n"
            "import astrbot_plugin_file_reader.document_reader\n"
            "loaded = [name for name in ('pandas', 'numpy', 'pdfminer', 'docx', 'pptx', 'chardet') if name in sys.modules]\n"
            "assert not loaded, loaded\n"
            "assert astrbot_plugin_file_reader.document_reader.PANDAS_AVAILABLE is not None\n"
        )
        env = os.environ.copy()
        env.pop("PYTHONPATH", None)
        result = subprocess.run(
            [sys.executable, "-c", code], capture_output=True, text=True,
            timeout=30, env=env, cwd=str(WORKSPACE),
        )
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_duplicate_upload_hits_cache_without_reparsing(self):
        reader = FakeReader()
        plugin = self._plugin(reader)
        path = str(self.root / "alpha.txt")
        asyncio.run(plugin.on_receive_msg(FakeEvent("group-P", "u1", [FileSegment(path, "alpha.txt")])))
        self.assertEqual(reader.calls, ["alpha.txt"])
        renamed = FakeEvent("group-P", "u2", [FileSegment(path, "renamed.txt")])
        asyncio.run(plugin.on_receive_msg(renamed))
        scope = "qq_official\x1fqq1\x1fgroup\x1fgroup-P"
        docs = plugin.cache.list(scope)
        self.assertEqual(reader.calls, ["alpha.txt"])
        self.assertEqual(len(docs), 1)
        self.assertEqual(docs[0].filename, "renamed.txt")
        self.assertIn("alpha.txt", docs[0].aliases)
        self.assertEqual(docs[0].text, "TEXT:ALPHA")
        self.assertEqual(len(plugin.reading_history), 1)
        # Same content in another group is deliberately parsed again: cache is
        # isolated by chat and never reused across scopes.
        other = FakeEvent("group-Q", "u1", [FileSegment(path, "alpha.txt")])
        asyncio.run(plugin.on_receive_msg(other))
        self.assertEqual(reader.calls, ["alpha.txt", "alpha.txt"])
        self.assertEqual(len(plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-Q")), 1)

    def test_identical_concurrent_uploads_share_one_parse(self):
        reader = FakeReader(default_delay=0.12)
        plugin = self._plugin(reader)
        path = str(self.root / "alpha.txt")

        async def run():
            first = FakeEvent("group-C", "u1", [FileSegment(path, "first.txt")])
            second = FakeEvent("group-C", "u2", [FileSegment(path, "second.txt")])
            await asyncio.gather(plugin.on_receive_msg(first), plugin.on_receive_msg(second))

        asyncio.run(run())
        docs = plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-C")
        self.assertEqual(reader.calls, ["alpha.txt"])
        self.assertEqual(len(docs), 1)
        self.assertEqual(set(docs[0].filenames), {"first.txt", "second.txt"})
        self.assertEqual(len(plugin.reading_history), 1)
        self.assertEqual(plugin._inflight_parses, {})

    def test_concurrency_is_bounded_and_uses_available_slots(self):
        reader = FakeReader(default_delay=0.08)
        plugin = self._plugin(reader, max_concurrent_parses=2)
        names = ("alpha.txt", "beta.txt", "gamma.txt", "delta.txt")

        async def run():
            events = [FakeEvent(f"group-{name}", "u1", [FileSegment(str(self.root / name), name)]) for name in names]
            await asyncio.gather(*(plugin.on_receive_msg(event) for event in events))

        started = time.monotonic()
        asyncio.run(run())
        elapsed = time.monotonic() - started
        self.assertEqual(reader.peak, 2)
        self.assertEqual(sorted(reader.calls), sorted(names))
        # Four 80 ms parses need ~160 ms at concurrency two instead of ~320 ms.
        self.assertLess(elapsed, 0.30)
        self.assertEqual(plugin._inflight_parses, {})

    def test_multiple_attachments_in_one_message_run_in_parallel_but_keep_order(self):
        reader = FakeReader(delays={"alpha.txt": 0.10, "beta.txt": 0.01})
        plugin = self._plugin(reader, max_concurrent_parses=2)
        event = FakeEvent("group-Order", "u1", [
            FileSegment(str(self.root / "alpha.txt"), "alpha.txt"),
            FileSegment(str(self.root / "beta.txt"), "beta.txt"),
        ])
        asyncio.run(plugin.on_receive_msg(event))
        docs = plugin.cache.list("qq_official\x1fqq1\x1fgroup\x1fgroup-Order")
        self.assertEqual(reader.peak, 2)
        self.assertEqual([doc.filename for doc in docs], ["alpha.txt", "beta.txt"])
        self.assertEqual([doc.text for doc in docs], ["TEXT:ALPHA", "TEXT:BETA"])

    def test_invalid_concurrency_configuration_is_rejected(self):
        for value in (0, -1, True):
            with self.assertRaises(ValueError):
                self.main.astrbot_plugin_file_reader(context=None, max_concurrent_parses=value)


if __name__ == "__main__":
    unittest.main()
