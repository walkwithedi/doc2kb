#!/usr/bin/env python3
"""Build the Windows package: the release zip plus Python and poppler, so nothing has to be installed.

  windows_bundle.py RELEASE.zip OUT.zip

win-python/   the embeddable package of python.org, with its LICENSE.txt. Its ._pth file is left out: with it
              Python ignores environment variables and does not put the script's folder on the search path.
win-poppler/  the poppler command-line programs (packaged by oschwartz10612/poppler-windows from conda-forge),
              started as separate programs, with the licence and where the source code is.
Both are fetched at the pinned version and refused when the SHA-256 differs. To update one, change its
version, URL and SHA-256 together.
"""
import argparse
import hashlib
import io
import logging
import os
import sys
import urllib.request
import zipfile

LOG_FORMAT = "%(asctime)s [%(levelname)s] %(name)s.%(funcName)s:%(lineno)d - %(message)s"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TOP = "doc2kb"
PYTHON = "3.12.10"
PYTHON_URL = "https://www.python.org/ftp/python/%s/python-%s-embed-amd64.zip" % (PYTHON, PYTHON)
PYTHON_SHA256 = "4acbed6dd1c744b0376e3b1cf57ce906f9dc9e95e68824584c8099a63025a3c3"
POPPLER = "24.08.0"
POPPLER_URL = ("https://github.com/oschwartz10612/poppler-windows/releases/download/v%s-0/Release-%s-0.zip"
               % (POPPLER, POPPLER))
POPPLER_SHA256 = "58a6f9ae269756231d2f9aa6cba39d75fec6deacaf3c4a50683383b5f3d5a527"
SKIP = ("Library/include/", "Library/lib/", "Library/share/man/", "Library/share/doc/", "Library/share/gtk-doc/")
NOTICE = """poppler %(v)s, command-line programs for Windows

poppler is free software under the GNU General Public License, version 2 or later (GPL-2.txt).
doc2kb starts these programs as separate processes; it is not part of them and has its own licence.

Source code of poppler:   https://poppler.freedesktop.org/poppler-%(v)s.tar.xz
Windows packaging:        https://github.com/oschwartz10612/poppler-windows (release v%(v)s-0)
Libraries beside it:      built by conda-forge (https://conda-forge.org), each under its own licence;
                          their sources and build recipes are at https://github.com/conda-forge
The files are unchanged; headers, import libraries and manuals are left out.
"""
log = logging.getLogger("windows_bundle")


def fetch(url, sha256):
    log.info("download %s", url)
    with urllib.request.urlopen(url, timeout=300) as r:
        data = r.read()
    got = hashlib.sha256(data).hexdigest()
    log.info("%d bytes, sha256 %s", len(data), got)
    if got != sha256:
        raise SystemExit("SHA-256 differs for %s\nexpected %s\ngot      %s" % (url, sha256 or "(not set)", got))
    return zipfile.ZipFile(io.BytesIO(data))


def main():
    ap = argparse.ArgumentParser(description="Build the Windows package from the release zip.")
    ap.add_argument("release")
    ap.add_argument("out")
    ap.add_argument("--log-level", default="INFO", choices=["DEBUG", "INFO", "WARNING", "ERROR"])
    a = ap.parse_args()
    logging.basicConfig(level=a.log_level, format=LOG_FORMAT, stream=sys.stderr)
    python, poppler = fetch(PYTHON_URL, PYTHON_SHA256), fetch(POPPLER_URL, POPPLER_SHA256)
    with zipfile.ZipFile(a.release) as src, zipfile.ZipFile(a.out, "w", zipfile.ZIP_DEFLATED) as out:
        for item in src.infolist():
            out.writestr(item, src.read(item), zipfile.ZIP_DEFLATED)
        for item in python.infolist():
            if not item.is_dir() and not item.filename.endswith("._pth"):
                out.writestr("%s/win-python/%s" % (TOP, item.filename), python.read(item))
        for item in poppler.infolist():
            rel = item.filename.partition("/")[2]       # without the top folder poppler-<version>
            if item.is_dir() or not rel or rel.startswith(SKIP):
                log.debug("left out: %s", item.filename)
                continue
            out.writestr("%s/win-poppler/%s" % (TOP, rel), poppler.read(item))
        out.writestr(TOP + "/win-poppler/NOTICE.txt", NOTICE % {"v": POPPLER})
        with open(os.path.join(ROOT, "scripts", "licenses", "GPL-2.txt"), "rb") as f:
            out.writestr(TOP + "/win-poppler/GPL-2.txt", f.read())
        names = out.namelist()
        total = sum(i.file_size for i in out.infolist())
    if TOP + "/win-poppler/Library/bin/pdftotext.exe" not in names:
        raise SystemExit("pdftotext.exe is not where doc2kb looks for it")
    log.info("%s: %d entries, %d bytes, %d unpacked", a.out, len(names), os.path.getsize(a.out), total)


if __name__ == "__main__":
    main()
