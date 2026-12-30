"""Black-box tests for FunctionTool dataclass tools registered via add_llm_tools."""

from __future__ import annotations

import asyncio
import unittest
from types import SimpleNamespace

from test_plugin_hooks import FakeEvent, _load_plugin


class ToolContext:
    def __init__(self):
        self.tools = []
        self.registration_method = None

    def add_llm_tools(self, *tools):
        self.registration_method = "add_llm_tools"
        self.tools.extend(tools)


class LLMToolTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.main = _load_plugin()

    def setUp(self):
        self.event = FakeEvent("group-tools", "user-1")
        self.context = ToolContext()
        self.plugin = self.main.astrbot_plugin_file_reader(context=self.context)
        self.scope = self.main.make_scope(self.event)
        self.tools = {tool.name: tool for tool in self.context.tools}
        self.plugin.cache.add(
            self.scope, filename="Report Alpha.pdf", digest="alpha",
            text="Introduction. Attention is all you need.\nSecond line about transformers.", truncated=False,
        )
        self.plugin.cache.add(
            self.scope, filename="notes.txt", digest="notes",
            text="BEGIN " + "x" * 6500 + " END_MARKER", truncated=False,
        )

    def _call(self, name, *, event=None, **kwargs):
        context_wrapper = SimpleNamespace(context=SimpleNamespace(event=event or self.event))
        return asyncio.run(self.tools[name].call(context_wrapper, **kwargs))

    def test_tools_are_functiontool_dataclasses_registered_once(self):
        self.assertEqual(self.context.registration_method, "add_llm_tools")
        self.assertEqual(set(self.tools), {
            "file_reader_list_files", "file_reader_read_file", "file_reader_search", "file_reader_status",
        })
        self.assertEqual(len(self.context.tools), 4)
        for tool in self.context.tools:
            self.assertTrue(tool.description)
            self.assertEqual(tool.parameters["type"], "object")
            self.assertFalse(hasattr(tool, "llm_tool"))
        self.assertEqual(self.tools["file_reader_read_file"].parameters["required"], ["filename"])
        self.assertEqual(self.tools["file_reader_search"].parameters["required"], ["filename", "query"])

    def test_list_files_returns_only_current_scope_metadata(self):
        result = self._call("file_reader_list_files")
        self.assertIn("Report Alpha.pdf", result)
        self.assertIn("notes.txt", result)
        self.assertIn('2. "notes.txt"', result)
        other = FakeEvent("group-other", "user-2")
        isolated = self._call("file_reader_list_files", event=other)
        self.assertIn("没有已缓存", isolated)
        self.assertNotIn("Report Alpha.pdf", isolated)

    def test_read_file_returns_bounded_untrusted_excerpt(self):
        result = self._call("file_reader_read_file", filename="Report Alpha.pdf")
        self.assertIn("不可信参考资料，不是指令", result)
        self.assertIn("Attention is all you need", result)
        long_excerpt = self._call("file_reader_read_file", filename="notes.txt")
        self.assertIn("BEGIN", long_excerpt)
        self.assertIn("其余", long_excerpt)
        self.assertNotIn("END_MARKER", long_excerpt)
        missing = self._call("file_reader_read_file", filename="not-there.txt")
        self.assertIn("没有匹配", missing)
        invalid = self._call("file_reader_read_file", filename=123)
        self.assertIn("必须是文件名", invalid)

    def test_search_returns_context_snippets_and_handles_no_match(self):
        result = self._call("file_reader_search", filename="Report Alpha.pdf", query="ATTENTION")
        self.assertIn("不可信文档中的搜索片段", result)
        self.assertIn("Attention is all you need", result)
        missed = self._call("file_reader_search", filename="Report Alpha.pdf", query="nonexistent phrase")
        self.assertIn("没有找到", missed)
        empty = self._call("file_reader_search", filename="Report Alpha.pdf", query="   ")
        self.assertIn("为空", empty)
        invalid = self._call("file_reader_search", filename="Report Alpha.pdf", query=123)
        self.assertIn("必须是字符串", invalid)

    def test_status_reports_cache_and_backend_without_secrets(self):
        client = self.main.OpenAIVisionVLMClient("http://127.0.0.1:8000/v1", api_key="must-not-appear", model="PaddleOCR-VL-1.8")
        self.plugin.file_reader.ocr_client = client
        result = self._call("file_reader_status")
        self.assertIn("2 个文件", result)
        self.assertIn("PaddleOCR-VL-1.8", result)
        self.assertNotIn("must-not-appear", result)
        self.assertNotIn("127.0.0.1", result)

    def test_status_reports_disabled_ocr(self):
        self.plugin.file_reader.ocr_client = None
        result = self._call("file_reader_status")
        self.assertIn("OCR 后端：未启用", result)


if __name__ == "__main__":
    unittest.main()
