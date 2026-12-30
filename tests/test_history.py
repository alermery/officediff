from __future__ import annotations

import unittest

from officediff.history import History, HistoryError, doc_id_for

from helpers import TmpCase

OLD = b"old-" + b"x" * 400
NEW = b"new-" + b"y" * 400


class HistoryTests(TmpCase):
    def make(self, **kw):
        return History(self.tmp / "hist", **kw)

    def test_create_commit_dedupe_and_reload(self):
        hist = self.make()
        key = "word|file:///C:/docs/report.docx"
        meta, created = hist.create(key, "report.docx", "docx", OLD)
        self.assertTrue(created)
        self.assertEqual(meta["doc_id"], doc_id_for(key))
        self.assertEqual([v["v"] for v in meta["versions"]], [1])
        self.assertEqual(hist.read_blob(meta["versions"][0]["hash"]), OLD)

        again, created2 = hist.create(key, "report.docx", "docx", b"different")
        self.assertFalse(created2)
        self.assertEqual(again["versions"][0]["hash"], meta["versions"][0]["hash"])

        same, prev, created_doc = hist.commit(key, "report.docx", "docx", OLD)
        self.assertIsNone(prev)
        self.assertFalse(created_doc)
        self.assertEqual(len(same["versions"]), 1)

        meta2, prev2, created_doc = hist.commit(key, "report.docx", "docx", NEW)
        self.assertFalse(created_doc)
        self.assertEqual(prev2["v"], 1)
        self.assertEqual([v["v"] for v in meta2["versions"]], [1, 2])
        self.assertEqual(hist.version(meta2, 2)["hash"], History.digest(NEW))
        self.assertEqual(hist.read_blob(hist.version(meta2, 2)["hash"]), NEW)

        # reverting to the original content creates v3 that reuses v1's blob
        meta3, prev3, _ = hist.commit(key, "report.docx", "docx", OLD)
        self.assertEqual(prev3["v"], 2)
        self.assertEqual(hist.version(meta3, 3)["hash"], hist.version(meta3, 1)["hash"])
        blobs = [p for p in hist.blobs.glob("*/*") if p.is_file()]
        self.assertEqual(len(blobs), 2, "identical content must be stored once")

        # everything survives a restart (new History instance on the same dir)
        hist2 = self.make()
        reloaded = hist2.get_by_key(key)
        self.assertIsNotNone(reloaded)
        self.assertEqual([v["v"] for v in reloaded["versions"]], [1, 2, 3])
        self.assertEqual(reloaded["name"], "report.docx")

        with self.assertRaises(HistoryError):
            hist2.version(reloaded, 9)

    def test_new_doc_commit_creates_baseline(self):
        hist = self.make()
        meta, prev, created = hist.commit("word|u", "a.docx", "docx", OLD)
        self.assertTrue(created)
        self.assertIsNone(prev)
        self.assertEqual(len(meta["versions"]), 1)

    def test_keep_versions_and_gc(self):
        hist = self.make(keep_versions=2)
        key = "word|u"
        hist.create(key, "a.docx", "docx", b"v1")
        hist.commit(key, "a.docx", "docx", b"v2")
        meta, _, _ = hist.commit(key, "a.docx", "docx", b"v3")
        self.assertEqual([v["v"] for v in meta["versions"]], [2, 3])
        blobs = sorted(p.read_bytes() for p in hist.blobs.glob("*/*"))
        self.assertEqual(blobs, [b"v2", b"v3"], "pruned blob must be garbage collected")

    def test_budget_prunes_oldest_versions_but_keeps_head(self):
        hist = self.make(max_total_bytes=1500)
        key_a, key_b = "word|a", "word|b"
        hist.create(key_a, "a.docx", "docx", b"a" * 600)
        hist.commit(key_a, "a.docx", "docx", b"b" * 600)   # 1200 total
        hist.commit(key_b, "b.docx", "docx", b"c" * 600)   # 1800 -> must prune
        self.assertLessEqual(hist._blob_total(), 1500)
        meta_a = hist.get_by_key(key_a)
        meta_b = hist.get_by_key(key_b)
        self.assertIsNotNone(meta_b)
        self.assertEqual(meta_b["versions"][-1]["v"], 1)
        self.assertEqual(len(meta_a["versions"]), 1, "oldest non-head version dropped")
        self.assertEqual(meta_a["versions"][-1]["v"], 2, "head preserved")

    def test_forget_and_session_cleanup(self):
        hist = self.make()
        url_key = "word|https://contoso.sharepoint.com/sites/demo/report.docx"
        sess_key = "session|word|123"
        hist.create(url_key, "report.docx", "docx", OLD)
        hist.create(sess_key, "当前文档.docx", "docx", NEW)
        self.assertTrue(hist.forget(url_key))
        self.assertFalse(hist.forget(url_key))
        self.assertIsNone(hist.get_by_key(url_key))
        # only the session doc's blob remains after forgetting the url doc
        self.assertEqual([p.read_bytes() for p in hist.blobs.glob("*/*")], [NEW])
        # session docs are dropped when the store is reopened
        hist2 = self.make()
        self.assertIsNone(hist2.get_by_key(sess_key))
        self.assertEqual([p for p in hist2.blobs.glob("*/*") if p.is_file()], [])

    def test_forget_missing_and_doc_id(self):
        hist = self.make()
        self.assertFalse(hist.forget("word|missing"))
        self.assertNotEqual(doc_id_for("word|a"), doc_id_for("word|b"))
        self.assertEqual(len(doc_id_for("word|a")), 16)


if __name__ == "__main__":
    unittest.main()
