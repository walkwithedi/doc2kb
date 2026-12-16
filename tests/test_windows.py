"""Windows branches of the browser interface. The status checks run on every system with IS_WIN
patched; the service started for real is checked on Windows only (CI: windows-latest).
Standard library only: python3 -m unittest discover tests"""
import ast
import os
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TESTS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, TESTS)
sys.path.insert(0, ROOT)
import doc2kb_web as web  # noqa: E402


class PatchedTest(unittest.TestCase):
    def test_no_upgrade_on_windows(self):
        with mock.patch.object(web, "IS_WIN", True):
            st = web.WebState(1, "t")
            self.assertIsNone(st.upgrade)
            self.assertEqual(web.main(["--rollback", "--yes"]), 1)

    def test_language_without_locale_variables(self):
        env = {k: v for k, v in os.environ.items() if k not in ("DOC2KB_LANG", "LC_ALL", "LC_MESSAGES", "LANG")}
        with mock.patch.dict(os.environ, env, clear=True):
            self.assertEqual(web.detect_lang(), "en")
            with mock.patch.object(web, "IS_WIN", True):
                self.assertIn(web.detect_lang(), ("en", "zh"))      # no ctypes.windll here: falls back to en

    def test_launcher_compiles(self):
        with open(os.path.join(ROOT, "文档转知识库.pyw"), encoding="utf-8") as f:
            ast.parse(f.read())


@unittest.skipUnless(os.name == "nt", "Windows only")
class RealWindowsTest(unittest.TestCase):
    def test_status(self):
        from test_web import Server
        srv = Server()
        try:
            st, d = srv.request("GET", "/api/status")
            self.assertEqual(st, 200, d)
            self.assertEqual(d["sep"], "\\")
            self.assertIn("Upgrade in place is not available on Windows", d["upgrade_off"])
            self.assertTrue(d["tools"]["xdg-open"])
            self.assertTrue(all(r.endswith(":\\") for r in d["roots"][1:]), d["roots"])
            self.assertEqual(srv.request("GET", "/api/upgrade")[0], 404)
        finally:
            srv.stop()


if __name__ == "__main__":
    unittest.main()
