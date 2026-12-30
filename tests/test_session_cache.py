"""Regression tests for safe per-chat file cache; runs with stdlib unittest."""

from __future__ import annotations

import unittest
from unittest.mock import patch

from session_cache import (
    SessionFileCache,
    build_file_context,
    make_scope,
    mentions_file,
)


class Event:
    def __init__(self, group="", user="u1", platform="qq_official", adapter="bot1"):
        self.group = group
        self.user = user
        self.platform = platform
        self.adapter = adapter

    def get_platform_name(self):
        return self.platform

    def get_platform_id(self):
        return self.adapter

    def get_group_id(self):
        return self.group

    def get_sender_id(self):
        return self.user


class CacheTests(unittest.TestCase):
    def test_same_group_shared_but_other_groups_isolated(self):
        cache = SessionFileCache()
        group_a = make_scope(Event(group="group-A"))
        same_group_member = make_scope(Event(group="group-A", user="u2"))
        group_b = make_scope(Event(group="group-B"))
        other_bot = make_scope(Event(group="group-A", adapter="bot2"))
        self.assertEqual(group_a, same_group_member)
        self.assertNotEqual(group_a, group_b)
        self.assertNotEqual(group_a, other_bot)
        cache.add(
            group_a, filename="report.txt", digest="one", text="hello", truncated=False
        )
        self.assertEqual(len(cache.list(same_group_member)), 1)
        self.assertEqual(cache.list(group_b), [])
        self.assertEqual(cache.list(other_bot), [])

    def test_private_and_platform_isolation(self):
        a = make_scope(Event(user="u1"))
        b = make_scope(Event(user="u2"))
        c = make_scope(Event(user="u1", platform="weixin_oc"))
        self.assertNotEqual(a, b)
        self.assertNotEqual(a, c)

    def test_duplicate_and_file_count(self):
        cache = SessionFileCache(max_files_per_scope=2)
        self.assertTrue(
            cache.add("group", filename="a", digest="x", text="first", truncated=False)
        )
        self.assertFalse(
            cache.add("group", filename="a", digest="x", text="first", truncated=False)
        )
        cache.add("group", filename="b", digest="y", text="second", truncated=False)
        cache.add("group", filename="c", digest="z", text="third", truncated=False)
        self.assertEqual([item.filename for item in cache.list("group")], ["b", "c"])

    def test_ttl(self):
        cache = SessionFileCache(lifetime_seconds=60)
        cache.add("g", filename="a", digest="a", text="hello", truncated=False, now=10)
        with patch("session_cache.time.monotonic", return_value=69):
            self.assertEqual(len(cache.list("g")), 1)
        with patch("session_cache.time.monotonic", return_value=70):
            self.assertEqual(cache.list("g"), [])

    def test_global_char_budget(self):
        cache = SessionFileCache(max_total_chars=1000)
        cache.add(
            "a", filename="a", digest="a", text="a" * 700, truncated=False, now=10
        )
        cache.add(
            "b", filename="b", digest="b", text="b" * 700, truncated=False, now=20
        )
        with patch("session_cache.time.monotonic", return_value=25):
            self.assertEqual(len(cache.list("a")), 1)
            self.assertFalse(cache.list("b"))

    def test_ambiguous_and_explicit_selection(self):
        cache = SessionFileCache()
        cache.add("g", filename="A.pdf", digest="a", text="alpha", truncated=False)
        cache.add("g", filename="B.pdf", digest="b", text="beta", truncated=False)
        selected, ambiguous = cache.choose("g", "帮我看看文件")
        self.assertEqual(selected, [])
        self.assertTrue(ambiguous)
        selected, ambiguous = cache.choose("g", "分析 A.pdf")
        self.assertEqual([d.filename for d in selected], ["A.pdf"])
        self.assertFalse(ambiguous)
        selected, ambiguous = cache.choose("g", "分析最新文件")
        self.assertEqual([d.filename for d in selected], ["B.pdf"])
        self.assertFalse(ambiguous)

    def test_no_secret_in_unrelated_prompt(self):
        self.assertFalse(mentions_file("今天天气怎么样", ["report.pdf"]))
        self.assertTrue(mentions_file("总结 report.pdf", ["report.pdf"]))
        cache = SessionFileCache()
        cache.add("g", filename="a", digest="a", text="SECRET", truncated=True)
        output = build_file_context(cache.list("g"))
        self.assertIn("SECRET", output)
        self.assertIn("不完整", output)

    def test_generic_summary_does_not_reference_document(self):
        self.assertFalse(mentions_file("帮我总结刚刚说的话", ["a.pdf"]))
        self.assertFalse(mentions_file("帮我分析天气", ["a.pdf"]))
        self.assertTrue(mentions_file("分析这几份", ["a.pdf"]))
        self.assertTrue(mentions_file("请分析其他.pdf", ["a.pdf"]))

    def test_unknown_filename_is_not_replaced_by_cached_file(self):
        cache = SessionFileCache()
        cache.add(
            "g", filename="report.txt", digest="x", text="SECRET", truncated=False
        )
        chosen, ambiguous = cache.choose("g", "请分析 another.txt")
        self.assertFalse(chosen)
        self.assertTrue(ambiguous)
        chosen, ambiguous = cache.choose("g", "请分析 myreport.txt")
        self.assertFalse(chosen)
        self.assertTrue(ambiguous)

    def test_similar_names_are_selected_only_when_explicit(self):
        cache = SessionFileCache()
        cache.add("g", filename="report.txt", digest="x", text="x", truncated=False)
        cache.add("g", filename="myreport.txt", digest="y", text="y", truncated=False)
        chosen, ambiguous = cache.choose("g", "看 myreport.txt")
        self.assertEqual([doc.filename for doc in chosen], ["myreport.txt"])
        self.assertFalse(ambiguous)
        chosen, ambiguous = cache.choose("g", "分析这些文件")
        self.assertEqual(len(chosen), 2)
        self.assertFalse(ambiguous)

    def test_duplicate_updates_filename_and_ttl(self):
        cache = SessionFileCache(lifetime_seconds=60)
        cache.add(
            "g",
            filename="original.txt",
            digest="same",
            text="hi",
            truncated=False,
            now=10,
        )
        self.assertFalse(
            cache.add(
                "g",
                filename="renamed.txt",
                digest="same",
                text="hi",
                truncated=False,
                now=60,
            )
        )
        with patch("session_cache.time.monotonic", return_value=100):
            docs = cache.list("g")
            self.assertEqual(len(docs), 1)
            self.assertEqual(docs[0].filename, "renamed.txt")
            self.assertIn("original.txt", docs[0].filenames)
            chosen, ambiguous = cache.choose("g", "分析 renamed.txt")
            self.assertEqual(len(chosen), 1)
            self.assertFalse(ambiguous)

    def test_refresh_existing_extends_ttl_and_alias_without_reparsing(self):
        cache = SessionFileCache(lifetime_seconds=60)
        cache.add("g", filename="a.txt", digest="same", text="cached", truncated=False, now=10)
        self.assertFalse(cache.refresh_existing("g", digest="missing", filename="x", now=20))
        self.assertTrue(cache.refresh_existing("g", digest="same", filename="renamed.txt", now=69))
        with patch("session_cache.time.monotonic", return_value=120):
            docs = cache.list("g")
        self.assertEqual(len(docs), 1)
        self.assertEqual(docs[0].text, "cached")
        self.assertEqual(docs[0].filename, "renamed.txt")
        self.assertEqual(docs[0].aliases, ("a.txt",))

    def test_receipt_order_not_completion_order(self):
        cache = SessionFileCache()
        cache.add(
            "g",
            filename="last.txt",
            digest="second",
            text="last",
            truncated=False,
            now=20,
            received_at=15,
        )
        cache.add(
            "g",
            filename="first.txt",
            digest="first",
            text="first",
            truncated=False,
            now=21,
            received_at=10,
        )
        # choose() sweeps against the real monotonic clock; pin it just after the
        # synthetic insertion times so this test does not depend on host uptime.
        with patch("session_cache.time.monotonic", return_value=21):
            chosen, ambiguous = cache.choose("g", "帮我看看最新文件")
        self.assertEqual(chosen[0].filename, "last.txt")
        self.assertFalse(ambiguous)

    def test_scope_quota_and_no_cross_scope_eviction(self):
        cache = SessionFileCache(
            max_total_chars=2500, max_scope_chars=1500, max_scopes=2
        )
        self.assertTrue(
            cache.add("a", filename="a", digest="a", text="a" * 900, truncated=False)
        )
        self.assertTrue(
            cache.add("b", filename="b", digest="b", text="b" * 900, truncated=False)
        )
        self.assertFalse(
            cache.add("c", filename="c", digest="c", text="c", truncated=False)
        )
        self.assertEqual(len(cache.list("a")), 1)
        self.assertEqual(len(cache.list("b")), 1)
        # A second upload cannot evict another scope.
        self.assertFalse(
            cache.add(
                "a", filename="huge", digest="h", text="X" * 1600, truncated=False
            )
        )
        self.assertEqual(len(cache.list("b")), 1)

    def test_failed_admission_keeps_previous_docs(self):
        cache = SessionFileCache(
            max_files_per_scope=2,
            max_scope_chars=1500,
            max_total_chars=2200,
        )
        self.assertTrue(
            cache.add(
                "other", filename="a", digest="a", text="a" * 650, truncated=False
            )
        )
        self.assertTrue(
            cache.add("g", filename="b", digest="b", text="b" * 650, truncated=False)
        )
        # Replacing b would make the total exceed the budget, so b must remain.
        self.assertFalse(
            cache.add("g", filename="c", digest="c", text="c" * 1100, truncated=False)
        )
        self.assertEqual([doc.filename for doc in cache.list("g")], ["b"])
        self.assertEqual([doc.filename for doc in cache.list("other")], ["a"])


if __name__ == "__main__":
    unittest.main()
