"""Check the Windows package on Windows: python tests/smoke_windows.py doc2kb-<tag>-windows.zip

Unpacks it into a folder with a space and Chinese letters, starts the interface with the .bat, converts a docx
and a PDF with a Chinese name, saves the logs, then reinstalls the same package and rolls back; each time the
service has to come back on the same port with the same token.
"""
import http.client
import json
import os
import subprocess
import sys
import tempfile
import time
import urllib.parse
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import doc2kb_fixtures as fx  # noqa: E402

BUNDLE = os.path.abspath(sys.argv[1])
ROOT = os.path.realpath(tempfile.mkdtemp(prefix="doc2kb 文档 "))
TOOL = os.path.join(ROOT, "doc2kb")
URL = os.path.join(ROOT, "url.txt")
HOOK = """import webbrowser
def _open(url, *a, **k):
    with open(%r, 'w') as f:
        f.write(url)
    return True
webbrowser.open = _open
""" % URL


def read(*p):
    with open(os.path.join(*p), encoding="utf-8", errors="replace") as f:
        return f.read()


def attached_pdf(path, outside):
    """A PDF whose two attachments are named with .. and with an absolute path."""
    fx.pdf(path, ["PDF host text line"] * 5, files={"../" + os.path.basename(outside): fx.docx_bytes(["Attached one"]),
                                                    outside.replace(os.sep, "/"): fx.docx_bytes(["Attached two"])})


def text_pdf(path, line):
    """A one-page PDF with one line of text ten times, enough to count as a text PDF."""
    body = "BT /F1 12 Tf 50 750 Td 14 TL " + " ".join("(%s) Tj T*" % line for _ in range(10)) + " ET"
    objs = ["<</Type/Catalog/Pages 2 0 R>>", "<</Type/Pages/Count 1/Kids[3 0 R]>>",
            "<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>",
            "<</Length %d>>stream\n%s\nendstream" % (len(body), body), "<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>"]
    out, at = "%PDF-1.4\n", []
    for i, o in enumerate(objs):
        at.append(len(out))
        out += "%d 0 obj%sendobj\n" % (i + 1, o)
    xref = len(out)
    out += "xref\n0 6\n0000000000 65535 f \n" + "".join("%010d 00000 n \n" % x for x in at)
    out += "trailer<</Size 6/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % xref
    with open(path, "wb") as f:
        f.write(out.encode("ascii"))


def wait(what, check, seconds=120):
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        try:
            got = check()
        except (OSError, ValueError, http.client.HTTPException):
            got = None
        if got:
            print("OK", what)
            return got
        time.sleep(0.3)
    for name in ("doc2kb_web.log", "tool_upgrade.log"):
        if os.path.exists(os.path.join(TOOL, name)):
            print("=====", name, "\n", read(TOOL, name)[-8000:])
    raise SystemExit("timed out: " + what)


def main():
    with zipfile.ZipFile(BUNDLE) as z:
        z.extractall(ROOT)
    os.mkdir(os.path.join(ROOT, "hook"))
    with open(os.path.join(ROOT, "hook", "sitecustomize.py"), "w", encoding="utf-8") as f:
        f.write(HOOK)
    src, out = os.path.join(ROOT, "来源"), os.path.join(ROOT, "输出")
    os.mkdir(src)
    fx.docx(os.path.join(src, "示例.docx"), english=True, intro="Riverside Clinic")
    text_pdf(os.path.join(src, "示例 文档.pdf"), "Project Atlas in a PDF")
    outside = os.path.join(tempfile.gettempdir(), "doc2kb-outside.docx")
    attached_pdf(os.path.join(src, "attached.pdf"), outside)
    env = dict(os.environ, PYTHONPATH=os.path.join(ROOT, "hook"), DOC2KB_LANG="en")
    subprocess.run(["cmd", "/c", os.path.join(TOOL, "文档转知识库.bat")], env=env, check=True, timeout=60)
    url = urllib.parse.urlsplit(wait("the .bat starts the interface", lambda: read(URL)))
    token = urllib.parse.parse_qs(url.query)["t"][0]

    def call(path, data=None, raw=None):
        c = http.client.HTTPConnection(url.netloc, timeout=60)
        body = raw if raw is not None else (json.dumps(data).encode("utf-8") if data is not None else None)
        c.request("GET" if body is None else "POST", path, body=body, headers={"X-Token": token})
        r = c.getresponse()
        got = r.read()
        c.close()
        if r.status != 200:
            raise SystemExit("%s: %d %s" % (path, r.status, got.decode("utf-8", "replace")))
        return got if path == "/api/logs" else json.loads(got.decode("utf-8"))

    status = call("/api/status")
    print(status)
    assert status["tools"]["pdftotext"], "the bundled poppler was not found"
    r = subprocess.run([os.path.join(TOOL, "win-python", "python.exe"), os.path.join(TOOL, "doc2kb_core.py"), "--batch",
                        src, "-o", out, "--lang", "en", "--log-level", "DEBUG"], stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                       env=dict(env, PYTHONIOENCODING="utf-8"), timeout=120)
    print(r.stdout.decode("utf-8", "replace")[-3000:])
    made = "".join(read(d, n) for d, _, names in os.walk(out) for n in names if n.endswith(".md"))
    assert "Riverside Clinic" in made and "Project Atlas in a PDF" in made, made[-2000:]
    print("OK docx and PDF converted")
    assert "Attached one" in made and "Attached two" in made, made[-2000:]
    assert not os.path.exists(outside), "an attachment was written outside the folder"
    print("OK attachments read, nothing written outside")
    paths = json.loads(subprocess.run([os.path.join(TOOL, "win-python", "python.exe"), "-c",
                                       "import ctypes, json, ssl, sys; print(json.dumps(sys.path))"],
                                      stdout=subprocess.PIPE, check=True).stdout.decode("ascii"))
    print(paths)
    assert all(p == "" or p.startswith(ROOT) or os.path.realpath(p).startswith(ROOT) for p in paths), paths
    assert call("/api/logs").startswith(b"PK")

    marker = os.path.join(TOOL, "marker.txt")
    with open(BUNDLE, "rb") as f:
        rep = call("/api/upgrade/check", raw=f.read())
    assert rep["ok"] and rep["kind"] == "reinstall", rep
    with open(marker, "w") as f:
        f.write("only in the old folder")
    call("/api/upgrade/apply", {"id": rep["id"]})
    wait("back after the upgrade", lambda: not os.path.exists(marker) and call("/api/upgrade")["state"] == "idle")
    call("/api/upgrade/rollback", raw=b"{}")
    wait("back after the roll-back", lambda: os.path.exists(marker) and call("/api/upgrade")["state"] == "idle")
    call("/api/quit", {})
    print(read(TOOL, "tool_upgrade.log")[-3000:])
    print("all passed")


if __name__ == "__main__":
    main()
