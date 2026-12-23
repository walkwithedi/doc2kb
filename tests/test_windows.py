"""Windows branches of the browser interface. The status checks run on every system with IS_WIN
patched; the service started for real is checked on Windows only (CI: windows-latest).
Standard library only: python3 -m unittest discover tests"""
import ast
import os
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TESTS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, TESTS)
sys.path.insert(0, ROOT)
import doc2kb_web as web  # noqa: E402


class PatchedTest(unittest.TestCase):
    def test_upgrade_offered_on_windows(self):
        with mock.patch.object(web, "IS_WIN", True):
            self.assertIsNotNone(web.WebState(1, "t").upgrade)

    def test_bundled_poppler_first_on_path(self):
        d = tempfile.mkdtemp()
        try:
            with mock.patch.dict(os.environ, {"PATH": "x"}):
                web.core.use_bundled_tools(d)
                self.assertEqual(os.environ["PATH"], "x")
                bindir = os.path.join(d, "win-poppler", "Library", "bin")
                os.makedirs(bindir)
                for _ in range(2):
                    web.core.use_bundled_tools(d)
                    self.assertEqual(os.environ["PATH"], bindir + os.pathsep + "x")
        finally:
            shutil.rmtree(d, ignore_errors=True)

    def test_language_without_locale_variables(self):
        env = {k: v for k, v in os.environ.items() if k not in ("DOC2KB_LANG", "LC_ALL", "LC_MESSAGES", "LANG")}
        with mock.patch.dict(os.environ, env, clear=True):
            self.assertEqual(web.detect_lang(), "en")
            with mock.patch.object(web, "IS_WIN", True):
                self.assertIn(web.detect_lang(), ("en", "zh"))      # no ctypes.windll here: falls back to en

    def test_launcher_compiles(self):
        with open(os.path.join(ROOT, "文档转知识库.pyw"), encoding="utf-8") as f:
            ast.parse(f.read())

    def test_bat_is_ascii_with_crlf(self):
        with open(BAT, "rb") as f:
            data = f.read()
        data.decode("ascii")                               # cmd reads it in the OEM code page
        self.assertNotIn(b"\n", data.replace(b"\r\n", b""))   # every line ends in CRLF


BAT = os.path.join(ROOT, "文档转知识库.bat")
FAKE_WEB = "import os, sys\nopen(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'started.txt'), 'w').write(sys.executable)\n"


@unittest.skipUnless(os.name == "nt", "Windows only")
class RealWindowsTest(unittest.TestCase):
    def test_status(self):
        from test_web import Server
        srv = Server()
        try:
            st, d = srv.request("GET", "/api/status")
            self.assertEqual(st, 200, d)
            self.assertEqual(d["sep"], "\\")
            self.assertTrue(d["tools"]["xdg-open"])
            self.assertTrue(all(r.endswith(":\\") for r in d["roots"][1:]), d["roots"])
            self.assertEqual(srv.request("GET", "/api/upgrade")[0], 200)
        finally:
            srv.stop()

    def test_bat_starts_the_interface_with_pythonw(self):
        d = tempfile.mkdtemp(prefix="doc2kb 文档 ")
        try:
            bat = os.path.join(d, os.path.basename(BAT))
            shutil.copy(BAT, bat)
            with open(os.path.join(d, "doc2kb_web.py"), "w", encoding="utf-8") as f:
                f.write(FAKE_WEB)
            r = subprocess.run(["cmd", "/c", bat], stdin=subprocess.DEVNULL, capture_output=True, timeout=60)
            self.assertEqual(r.returncode, 0, r)
            marker = os.path.join(d, "started.txt")
            for _ in range(100):
                if os.path.exists(marker) and os.path.getsize(marker):
                    break
                time.sleep(0.2)
            with open(marker, encoding="utf-8") as f:
                self.assertEqual(os.path.basename(f.read()).lower(), "pythonw.exe")
        finally:
            shutil.rmtree(d, ignore_errors=True)

    def test_bat_without_web_script(self):
        d = tempfile.mkdtemp()
        try:
            bat = os.path.join(d, "start.bat")
            shutil.copy(BAT, bat)
            r = subprocess.run(["cmd", "/c", bat], stdin=subprocess.DEVNULL, capture_output=True, timeout=60)
            self.assertEqual(r.returncode, 1, r)
            self.assertIn(b"doc2kb_web.py was not found", r.stdout)
        finally:
            shutil.rmtree(d, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
