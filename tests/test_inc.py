"""Tests for the incremental command-line mode, doc2kb_inc.py, run directly (as on Windows).
doc2kb.sh only starts it; test_doc2kb.ShellTest covers the same flows through the script.
Standard library only: python3 -m unittest discover tests"""
import datetime
import io
import os
import re
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TESTS = os.path.dirname(os.path.abspath(__file__))
INC = os.path.join(ROOT, "doc2kb_inc.py")
sys.path.insert(0, TESTS)
sys.path.insert(0, ROOT)
import doc2kb_core as core  # noqa: E402
import doc2kb_fixtures as fx  # noqa: E402
import doc2kb_inc as inc  # noqa: E402


def read(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


class IncTest(unittest.TestCase):
    def setUp(self):
        self._t = tempfile.TemporaryDirectory()
        self.d = self._t.name
        self.addCleanup(self._t.cleanup)
        self.src, self.out = os.path.join(self.d, "src"), os.path.join(self.d, "out")
        os.makedirs(self.src)

    def inc(self, *args, lang="en", env=None):
        e = dict(os.environ, PYTHONIOENCODING="utf-8", LOG_LEVEL="WARNING", DOC2KB_LANG=lang)
        e.update(env or {})
        return subprocess.run([sys.executable, INC, *args], capture_output=True, text=True, encoding="utf-8",
                              errors="replace", env=e)

    def scan(self, days):
        """What an incremental run finds since `days` from now, without opening a document."""
        since = (datetime.datetime.now() + datetime.timedelta(days=days)).strftime("%Y-%m-%d %H:%M")
        opened = AssertionError("a document was opened to decide whether it changed")
        with mock.patch.object(core, "read_doc_modified", side_effect=opened), \
                mock.patch.object(core.ArchiveCache, "local", side_effect=opened), \
                mock.patch.object(core.subprocess, "run", side_effect=opened):
            found, legacy, old = core.scan_dir(self.src, since=since, time_basis="newest")
        return ([it["rel"].replace(os.sep, "/") for it in found], [it["old"] for it in legacy],
                [it["rel"].replace(os.sep, "/") for it in old])

    def test_changes_are_found_without_opening_files(self):
        src = lambda name: os.path.join(self.src, name)  # noqa: E731
        fx.docx(src("a.docx"), english=True)
        fx.pdf(src("b.pdf"), ["Text."])
        fx.mail_with(src("c.eml"), "Subject", "Body", [])
        with open(src("d.zip"), "wb") as f:
            f.write(fx.zip_bytes({"in/e.docx": fx.docx_bytes(["Text."])}))
        with open(src("f.msg"), "wb") as f:
            f.write(b"x")
        names = ["a.docx", "b.pdf", "c.eml", "d.zip/in/e.docx"]
        self.assertEqual(self.scan(-1), (names, [False], []))
        self.assertEqual(self.scan(1), ([], [True], names))

    def test_only_file_system_times_decide(self):
        copied, ahead = os.path.join(self.src, "copied.docx"), os.path.join(self.src, "ahead.docx")
        fx.docx(copied, english=True, modified="2020-01-01T00:00:00Z")
        os.utime(copied, (1577836800, 1577836800))      # last edited long ago, copied in now
        fx.docx(ahead, english=True, modified="2099-01-01T00:00:00Z")
        self.assertEqual(self.scan(-1)[0], ["ahead.docx", "copied.docx"])
        self.assertEqual(self.scan(1)[0], [])

    def test_watermark_flow(self):
        for i in range(2):
            fx.docx(os.path.join(self.src, "a%d.docx" % i), english=True, intro="Text %d." % i)
        p = self.inc("-s", self.src, "-o", self.out)
        self.assertEqual(p.returncode, 3, p.stderr)
        self.assertIn("no watermark", p.stderr)
        p = self.inc("-s", self.src, "-o", self.out, "-n", "-d", "30")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("to process: 2", p.stdout)
        self.assertFalse([n for n in os.listdir(self.out) if n.endswith(".md")])
        p = self.inc("-s", self.src, "-o", self.out, "-d", "30")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertRegex(p.stdout, r"Wrote .*src_\d{8}_incremental\.md \(2 documents")
        names = os.listdir(self.out)
        self.assertTrue(any(n.endswith("_incremental_report.txt") for n in names), names)
        self.assertIn("last_run=", read(os.path.join(self.out, ".doc2kb_watch_state")))
        self.assertFalse([n for n in names if n.startswith(".doc2kb_watch_only")], names)
        p = self.inc("-s", self.src, "-o", self.out)
        self.assertEqual((p.returncode, p.stdout), (0, ""))
        self.assertIn("nothing new", read(os.path.join(self.out, "_watch.log")))
        fx.docx(os.path.join(self.src, "b.docx"), english=True, intro="Later text.")
        p = self.inc("-s", self.src, "-o", self.out)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertRegex(p.stdout, r"src_\d{8}-\d{4}_incremental\.md \(1 documents")

    def test_failed_file_is_retried_then_given_up(self):
        fx.docx(os.path.join(self.src, "good.docx"), english=True, intro="Good.")
        with open(os.path.join(self.src, "bad.docx"), "wb") as f:
            f.write(b"not a zip")
        p = self.inc("-s", self.src, "-o", self.out, "-t", "2000-01-01")
        self.assertEqual(p.returncode, 0, p.stderr)
        retry = os.path.join(self.out, ".doc2kb_watch_retry")
        self.assertEqual(read(retry), "bad.docx\t1\n")
        self.assertNotIn("bad.docx", read(os.path.join(self.out, ".doc2kb_watch_done")))
        p = self.inc("-s", self.src, "-o", self.out)
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("retried files failed again", p.stdout)
        self.assertEqual(read(retry), "bad.docx\t2\n")
        self.inc("-s", self.src, "-o", self.out)
        self.assertEqual(read(retry), "")
        self.assertIn("giving up after 3 failures", read(os.path.join(self.out, "_watch.log")))

    def test_option_errors_and_messages(self):
        p = self.inc("-s", os.path.join(self.d, "nowhere"), "-o", self.out, lang="zh")
        self.assertEqual(p.returncode, 1)
        self.assertIn("源目录不存在", p.stderr)
        for args, text in ((("-b", "x"), "--batch-size"), (("-a", "x"), "-a/--attach-max-chars"),
                           (("-d", "1", "-t", "2000-01-01"), "cannot be used together"), (("-q",), "unknown option")):
            p = self.inc("-s", self.src, "-o", self.out, *args)
            self.assertEqual(p.returncode, 1, args)
            self.assertIn(text, p.stderr)
        p = self.inc("—help")
        self.assertEqual(p.returncode, 0)
        self.assertIn("Exit codes", p.stdout)
        self.assertIn("schtasks", p.stdout)
        p = self.inc("-h", lang="zh")
        self.assertIn("任务计划程序", p.stdout)

    def test_progress_lines(self):
        for i in range(3):
            fx.docx(os.path.join(self.src, "a%d.docx" % i), english=True, intro="Text %d." % i)
        p = self.inc("-s", self.src, "-o", self.out, "-t", "2000-01-01", "-b", "2", env={"DOC2KB_PROGRESS": "1"})
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("[1/3] a0.docx", p.stdout)
        self.assertIn("BATCH\t2\t2", p.stdout)
        self.assertNotIn("STAT\t", p.stdout)
        self.assertIn(" … ", p.stdout)

    def test_source_tag(self):
        self.assertEqual(inc.source_tag(os.path.join(self.d, "My (old) 文档【A】")), "My_old_文档_A_")
        self.assertEqual(inc.source_tag(os.path.join(self.d, "()")), "")


if __name__ == "__main__":
    unittest.main()
