"""Tests for the converter (doc2kb_core.py), the entry script and the dedup tool.
Standard library only: python3 -m unittest discover tests"""
import json
import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TESTS = os.path.dirname(os.path.abspath(__file__))
CORE = os.path.join(ROOT, "doc2kb_core.py")
TOOL = ROOT
sys.path.insert(0, TESTS)
sys.path.insert(0, ROOT)
import doc2kb_core as core  # noqa: E402
import doc2kb_fixtures as fx  # noqa: E402

HAS_PDF = shutil.which("pdftotext") is not None


def run(args, check=True, env=None, cwd=None):
    e = dict(os.environ, PYTHONIOENCODING="utf-8", LOG_LEVEL="WARNING")
    e.update(env or {})
    p = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace", env=e, cwd=cwd)
    if check and p.returncode != 0:
        raise AssertionError(f"{args} exited {p.returncode}\n{p.stdout}\n{p.stderr}")
    return p


def read(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


def read_bytes(path):
    with open(path, "rb") as f:
        return f.read()


def stats(out):
    return {m.group(1): int(m.group(2)) for m in re.finditer(r"^STAT\t(\w+)\t(\d+)$", out, re.M)}


class Tmp(unittest.TestCase):
    def setUp(self):
        self._t = tempfile.TemporaryDirectory()
        self.d = self._t.name
        core.set_lang("en")

    def tearDown(self):
        core.set_lang("en")
        self._t.cleanup()

    def p(self, *parts):
        return os.path.join(self.d, *parts)


class ConverterTest(Tmp):
    def batch(self, lang, *extra):
        src = self.p("src")
        fx.build_all(src, english=(lang == "en"))
        os.makedirs(self.p("src", "sub"), exist_ok=True)
        shutil.copy(self.p("src", f"report-{lang}.docx"), self.p("src", "sub", f"report-{lang}.docx"))
        out = self.p("out")
        p = run([sys.executable, CORE, "--batch", src, "-o", out, "--lang", lang, *extra])
        return out, p.stdout

    def test_english_merged(self):
        out, stdout = self.batch("en", "--merge", "--merge-name", "all")
        md = read(os.path.join(out, "all.md"))
        s = stats(stdout)
        self.assertEqual(s["legacy"], 1)
        self.assertEqual(s["dup"], 1)          # sub/report-en.docx is a copy
        self.assertEqual(s["failed"], 0 if HAS_PDF else 1)
        # docx: headings by three style conventions, content control, merged and nested cells
        for text in ("## Project Atlas report", "### Scope", "#### Details", "Cover text",
                     "| x\\|y |   | inner1 / inner2 |"):
            self.assertIn(text, md)
        # pictures: the described one has no orphan mark, the other has
        self.assertIn("[Image 001: Scope, see images/report-en/img_001.png]\n", md)
        self.assertIn("[Image 002: Details, see images/report-en/img_002.png]  ← orphan image", md)
        self.assertTrue(os.path.isfile(os.path.join(out, "images", "report-en", "img_002.png")))
        # embedded workbook once, with a date; embedded document; legacy object as a gap
        self.assertEqual(md.count("**Inline attachment: book1.xlsx**"), 1)
        self.assertIn("same content as \"book1.xlsx\" above", md)
        self.assertIn("| d | 2026-01-02 |", md)
        self.assertIn("**Inline attachment (Word): inner.docx**", md)
        self.assertIn("could not be opened automatically", md)
        # workbook: blank rows dropped, trailing empty column trimmed
        self.assertIn("## Sheet: Data", md)
        self.assertIn("| Name | Date |\n| --- | --- |\n| a | 2026-01-02 |\n| b | 7 |\n| c | 8 |", md)
        # slides and mail
        self.assertIn("## Slide 2", md)
        self.assertIn("*(no text on this slide)*", md)
        self.assertIn("# Weekly sync", md)
        self.assertIn("Hello team\nLine two & more", md)
        self.assertIn("picture in the mail (chart.png)", md)
        self.assertNotIn("logo.png", md)
        self.assertIn("| 1 | plan.docx |", md)
        # report
        report = read(os.path.join(out, "_batch-report.txt"))
        self.assertIn("charts drawn with shapes", report)
        self.assertIn("Need a new format first", report)
        self.assertIn("legacy-en.msg", report)
        self.assertIn("Duplicate files", report)
        self.assertTrue(os.path.isfile(os.path.join(out, "_image-list.md")))

    def test_chinese_labels_and_files(self):
        out, stdout = self.batch("zh")
        md = read(os.path.join(out, "report-zh.md"))
        self.assertTrue(md.startswith("> 来源文件：report-zh.docx\n> 文档最后修改："))
        self.assertIn("（来源：文档属性）", md)
        self.assertIn("[图 001：范围，见 images/report-zh/img_001.png]\n", md)
        self.assertIn("← 孤儿图（周围无文字描述）", md)
        self.assertIn("> 注：本目录下另有 1 份内容相同的副本，已略去：" + os.path.join("sub", "report-zh.docx"), md)
        for name in ("_知识库索引.md", "_批量处理报告.txt", "_图片清单.md"):
            self.assertTrue(os.path.isfile(os.path.join(out, name)), name)
        self.assertIn("建议优先人工查看", read(os.path.join(out, "_图片清单.md")))
        self.assertIn("批量完成。", stdout)
        self.assertFalse(os.path.exists(os.path.join(out, "report-zh_2.md")))

    def test_incremental_skip_rebuilds_entries(self):
        out, _ = self.batch("en")
        p = run([sys.executable, CORE, "--batch", self.p("src"), "-o", out, "--lang", "en"])
        self.assertIn("skipped (exists)", p.stdout)
        index = read(os.path.join(out, "_kb-index.md"))
        self.assertIn("| report-en.md |", index)
        self.assertGreater(stats(p.stdout)["kept"], 0)

    def test_fingerprint_across_runs(self):
        src = self.p("src")
        fx.build_all(src, english=True)
        db = self.p("out", ".fp")
        os.makedirs(self.p("out"))
        args = [sys.executable, CORE, "--batch", src, "-o", self.p("out"), "--merge", "--fp-db", db, "--no-images"]
        run(args + ["--merge-name", "one"])
        # the same documents in another folder: text known, only listed as moved
        shutil.move(src, self.p("moved"))
        p = run([sys.executable, CORE, "--batch", self.p("moved"), "-o", self.p("out"), "--merge", "--fp-db", db,
                 "--no-images", "--merge-name", "two"])
        s = stats(p.stdout)
        self.assertEqual(s["written"], 0)
        self.assertGreater(s["moved"], 0)
        self.assertIn("## Documents moved, content unchanged", read(self.p("out", "two.md")))

    def test_scan_only_and_no_match(self):
        src = self.p("src")
        fx.build_all(src, english=True)
        p = run([sys.executable, CORE, "--batch", src, "--scan-only"])
        self.assertIn("LEGACY\tlegacy-en.msg", p.stdout)
        self.assertEqual(len(re.findall(r"^OK\t", p.stdout, re.M)), 5)
        p = run([sys.executable, CORE, "--batch", src, "--since", "2999-01-01", "-o", self.p("o")], check=False)
        self.assertEqual(p.returncode, core.NO_MATCH)

    @unittest.skipUnless(HAS_PDF, "pdftotext not installed")
    def test_pdf(self):
        path = fx.pdf(self.p("n.pdf"), ["Project Atlas notes", "second line"])
        p = run([sys.executable, CORE, path, "-o", self.p("o")])
        md = read(self.p("o", "n.md"))
        self.assertIn("Project Atlas notes", md)
        self.assertIn("PDF is a lossy", read(self.p("o", "_batch-report.txt")))
        self.assertEqual(stats(p.stdout)["new"], 1)

    def test_helpers(self):
        raw = "报告".encode("gbk")
        broken = raw.decode("utf-8", "surrogateescape")
        self.assertEqual(core.fs_text("目录/" + broken), "目录/报告")
        self.assertEqual(core.src_code("文档属性"), "doc")
        self.assertEqual(core.src_code("mail"), "mail")
        self.assertEqual(core.excel_serial_to_text("46024", "date"), "2026-01-02")
        self.assertEqual(core.classify_numfmt("[h]:mm"), None)
        self.assertEqual(core.classify_numfmt("yyyy-mm-dd hh:mm"), "datetime")
        # a single md and its merged section give the same text fingerprint, in either language
        for lang, anchor in (("zh", "见"), ("en", "see")):
            core.set_lang(lang)
            single = core.T("header", "a.docx", "2026-01-01 00:00", "x", "", "now") + \
                f"# Title\n\nBody\n\n[Image 001: s, {anchor} images/a/img_001.png]\n"
            merged = f"## Title\n\nBody\n\n[Image 001: s, {anchor} images/b/c/img_001.png]\n"
            self.assertEqual(core.text_fingerprint(single), core.text_fingerprint(merged))


class ArchiveTest(Tmp):
    """Archives read like folders, and identical files parsed once."""

    def build(self):
        import io
        import tarfile
        import zipfile
        src = self.p("src")
        os.makedirs(src)
        report = read_bytes(fx.docx(os.path.join(src, "report.docx"), english=True))
        book = read_bytes(fx.xlsx(self.p("book.xlsx"), english=True))
        slides = read_bytes(fx.pptx(self.p("slides.pptx"), english=True))
        inner = io.BytesIO()
        with zipfile.ZipFile(inner, "w") as z:
            z.writestr("deep/slides.pptx", slides)
        pack = os.path.join(src, "pack.zip")
        with zipfile.ZipFile(pack, "w") as z:
            z.writestr("a/report.docx", report)          # same bytes as the file outside
            z.writestr("../../escape.xlsx", book)         # must not leave the temporary folder
            z.writestr("inner.zip", inner.getvalue())
            z.writestr("old.msg", b"\xd0\xcf\x11\xe0")
            z.writestr("__MACOSX/._x.docx", b"junk")
            z.writestr("notes.7z", b"7z")
            z.writestr("locked.docx", b"x")
            z.writestr("ABCD.pptx", read_bytes(fx.pptx(self.p("zh.pptx"))))
        # a name stored as GBK without the UTF-8 flag, the way Chinese Windows writes it
        raw = read_bytes(pack).replace(b"ABCD.pptx", "报告".encode("gbk") + b".pptx")
        # mark locked.docx encrypted (zipfile cannot write encrypted members)
        name = b"locked.docx"
        for sig, flag_at, name_at in ((b"PK\x03\x04", 6, 30), (b"PK\x01\x02", 8, 46)):
            i = raw.find(sig)
            while i >= 0:
                if raw[i + name_at:i + name_at + len(name)] == name:
                    raw = raw[:i + flag_at] + bytes([raw[i + flag_at] | 1]) + raw[i + flag_at + 1:]
                i = raw.find(sig, i + 4)
        with open(pack, "wb") as f:
            f.write(raw)
        with tarfile.open(os.path.join(src, "b.tar.gz"), "w:gz") as t:
            for name, data in (("x/book.xlsx", book), ("x/slides2.pptx", slides)):
                ti = tarfile.TarInfo(name)
                ti.size = len(data)
                ti.mtime = 1700000000
                t.addfile(ti, io.BytesIO(data))
        with open(os.path.join(src, "broken.zip"), "wb") as f:
            f.write(b"not a zip")
        return src

    def arc_tmp(self):
        import tempfile as tf
        return {n for n in os.listdir(tf.gettempdir()) if n.startswith("doc2kb-arc-")}

    def test_batch(self):
        src = self.build()
        before = self.arc_tmp()
        p = run([sys.executable, CORE, "--batch", src, "--scan-only"])
        for rel in ("pack.zip/a/report.docx", "pack.zip/inner.zip/deep/slides.pptx", "pack.zip/escape.xlsx",
                    "pack.zip/报告.pptx", "b.tar.gz/x/book.xlsx", "broken.zip"):
            self.assertIn("OK\t" + rel + "\t", p.stdout)
        self.assertIn("LEGACY\tpack.zip/old.msg", p.stdout)
        self.assertNotIn("__MACOSX", p.stdout)

        out = self.p("out")
        p = run([sys.executable, CORE, "--batch", src, "-o", out, "--no-images"])
        s = stats(p.stdout)
        self.assertEqual((s["new"], s["dup"], s["legacy"]), (4, 3, 1))
        self.assertIn("not parsed again: pack.zip/a/report.docx", p.stdout)
        # the copy outside the archive is kept and keeps its plain name
        self.assertIn("pack.zip/a/report.docx", read(os.path.join(out, "report.md")))
        self.assertTrue(os.path.isfile(os.path.join(out, "报告.md")))
        report = read(os.path.join(out, "_batch-report.txt"))
        self.assertIn("kept     → b.tar.gz/x/book.xlsx", report)
        self.assertIn("left out   pack.zip/escape.xlsx", report)
        self.assertIn("left out   pack.zip/inner.zip/deep/slides.pptx", report)
        for reason in ("archive damaged or not readable", ".7z archives need a tool",
                       "encrypted inside the archive"):
            self.assertIn(reason, report)
        failed = set(re.findall(r"^FAILED\t(.*)$", p.stdout, re.M))
        self.assertEqual(failed, {"broken.zip", "pack.zip/notes.7z", "pack.zip/locked.docx"})
        self.assertIn("| b.tar.gz/x/slides2.pptx |", read(os.path.join(out, "_kb-index.md")))
        self.assertFalse(os.path.exists(self.p("escape.xlsx")))
        self.assertEqual(self.arc_tmp(), before)

        # second run: existing output is kept, the archive copies are still left out
        p = run([sys.executable, CORE, "--batch", src, "-o", out, "--no-images"])
        s = stats(p.stdout)
        self.assertEqual((s["new"], s["kept"], s["dup"]), (0, 4, 3))

        # -D keeps every copy
        p = run([sys.executable, CORE, "--batch", src, "-o", self.p("all"), "--no-images", "-D"])
        self.assertEqual(stats(p.stdout)["new"], 7)

    def test_named_archive_and_only(self):
        src = self.build()
        p = run([sys.executable, CORE, os.path.join(src, "b.tar.gz"), "-o", self.p("o1"), "--no-images"])
        self.assertEqual(stats(p.stdout)["new"], 2)
        self.assertIn("| b.tar.gz/x/book.xlsx |", read(self.p("o1", "_kb-index.md")))
        only = self.p("only.txt")
        with open(only, "w", encoding="utf-8") as f:
            f.write("pack.zip/inner.zip/deep/slides.pptx\n")
        p = run([sys.executable, CORE, "--batch", src, "-o", self.p("o2"), "--only", only, "--no-images"])
        self.assertEqual(stats(p.stdout)["new"], 1)
        self.assertTrue(os.path.isfile(self.p("o2", "slides.md")))
        # members carry the time stored in the archive; the date filter uses it
        p = run([sys.executable, CORE, "--batch", src, "--scan-only", "--since", "2026-01-06"])
        self.assertIn("FILTERED\tb.tar.gz/x/slides2.pptx", p.stdout)
        self.assertIn("OK\tb.tar.gz/x/book.xlsx", p.stdout)

    def test_limits(self):
        import io
        import zipfile
        data = read_bytes(fx.xlsx(self.p("book.xlsx"), english=True))
        for level in range(4):      # four archives deep
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w") as z:
                z.writestr("big.xlsx" if level == 0 else "l%d.zip" % level, data)
                if level == 0:
                    z.writestr("small.xlsx", data[:10])
            data = buf.getvalue()
        os.makedirs(self.p("src"))
        with open(self.p("src", "top.zip"), "wb") as f:
            f.write(data)
        ok, _, _ = core.scan_dir(self.p("src"))
        self.assertEqual([it["rel"] for it in ok], ["top.zip/l3.zip/l2.zip/l1.zip"])
        self.assertIn("nested more than 3", ok[0]["error"])
        old = core.ARC_MAX_MEMBER
        core.ARC_MAX_MEMBER = 100
        try:
            inner = zipfile.ZipFile(io.BytesIO(data)).read("l3.zip")
            with open(self.p("src", "top.zip"), "wb") as f:
                f.write(inner)
            ok, _, _ = core.scan_dir(self.p("src"))
        finally:
            core.ARC_MAX_MEMBER = old
        self.assertEqual(len(ok), 1)
        self.assertIn("larger than", ok[0]["error"])


class AttachmentTest(Tmp):
    """Attachments in every carrier: converted, placed by length, counted once per run."""

    PLAN = ["Plan of the Atlas pilot", "Second plan line"]

    def build(self):
        src = self.p("src")
        os.makedirs(src)
        plan = fx.docx_bytes(self.PLAN)
        book = fx.xlsx_bytes({"Costs": [["item", "cost"], ["desk", 3]]})
        legacy_xls = fx.cfb_bytes(fx.xls_bytes(streams_only=True))
        with open(os.path.join(src, "host.docx"), "wb") as f:
            f.write(fx.docx_bytes(["Host text"], {
                "legacy.xls": legacy_xls, "pkg.bin": fx.ole_package("note.docx", fx.docx_bytes(["Packaged note"])),
                "book.xlsx": book}))
        fx.pptx_with_object(os.path.join(src, "deck.pptx"), "inner.docx", fx.docx_bytes(["Slide object text"]))
        fx.xlsx_with_object(os.path.join(src, "sheet.xlsx"), "inner.docx", fx.docx_bytes(["Sheet object text"]))
        pool = {"ObjectPool/_1/" + k: v for k, v in fx.xls_bytes(streams_only=True).items()}
        with open(os.path.join(src, "old.doc"), "wb") as f:
            f.write(fx.doc_bytes(extra=pool))
        with open(os.path.join(src, "older.ppt"), "wb") as f:
            f.write(fx.ppt_bytes(obj=fx.cfb_bytes({"Package": fx.docx_bytes(["Legacy slide object"])})))
        fx.pdf(os.path.join(src, "withfile.pdf"), ["PDF host text line"] * 5,
               files={"att.docx": fx.docx_bytes(["Inside the PDF attachment"])})
        inner = fx.mail_with(self.p("inner.tmp"), "Inner mail", "Inner body text", [], boundary="IN")
        inner_mail = read_bytes(inner)
        os.remove(inner)
        deep = fx.zip_bytes({"lvl1.zip": fx.zip_bytes({"deep.docx": fx.docx_bytes(["Deep doc"], {"x.xlsx": book})})})
        fx.mail_with(os.path.join(src, "mail-a.eml"), "Mail A", "Body A", [
            ("plan.docx", plan), ("pack.zip", fx.zip_bytes({"c.docx": fx.docx_bytes(["Zipped doc"])})),
            (None, inner_mail), ("old.msg", b"\xd0\xcf\x11\xe0junk"), ("deep.zip", deep)])
        fx.mail_with(os.path.join(src, "mail-b.eml"), "Mail B", "Body B", [("plan-copy.docx", plan)])
        return src

    def convert(self, *extra, lang="en"):
        out = self.p("out")
        p = run([sys.executable, CORE, "--batch", self.build(), "-o", out, "--lang", lang, *extra])
        return out, p.stdout

    def all_text(self, out):
        texts = []
        for root, _, files in os.walk(out):
            texts += [read(os.path.join(root, f)) for f in files if f.endswith(".md")]
        return "\n".join(texts)

    def test_every_carrier(self):
        out, _ = self.convert()
        host = read(os.path.join(out, "host.md"))
        self.assertIn("**Inline attachment: legacy.xls**", host)          # legacy workbook in a docx
        self.assertIn("Riverside Clinic supplies list", host)
        self.assertIn("pkg.bin (holds note.docx)", host)                   # OLE package unwrapped
        self.assertIn("Packaged note", host)
        self.assertIn("| desk | 3 |", host)
        self.assertNotIn("could not be opened automatically", host)
        self.assertIn("| No. | Attachment | Size | Type | Result |", host)
        deck = read(os.path.join(out, "deck.md"))
        self.assertLess(deck.index("Slide with object"), deck.index("Slide object text"))
        self.assertIn("Sheet object text", read(os.path.join(out, "sheet.md")))
        self.assertIn("embedded object _1", read(os.path.join(out, "old.md")))
        ppt = read(os.path.join(out, "older.md"))
        self.assertLess(ppt.index("中文第二页"), ppt.index("Legacy slide object"))   # after its slide
        if shutil.which("pdfdetach") and HAS_PDF:
            self.assertIn("Inside the PDF attachment", read(os.path.join(out, "withfile.md")))
        mail = read(os.path.join(out, "mail-a.md"))
        body = mail[mail.index("## Body"):mail.index("## Attachments")]
        self.assertNotIn("Inner body text", body)                          # an attached mail stays apart
        self.assertIn("**Inline attachment: Inner mail.eml**", mail)
        self.assertIn("Inner body text", mail)
        self.assertIn("Zipped doc", mail)
        self.assertIn("| old.msg | 8 B | msg | not opened: legacy binary format", mail)
        self.assertIn("Deep doc", mail)
        self.assertIn("(x.xlsx, nested more than 3 levels)", mail)
        # markers stay out of the index summaries
        self.assertNotIn("doc2kb:att", read(os.path.join(out, "_kb-index.md")))

    @unittest.skipUnless(shutil.which("pdfdetach") and HAS_PDF, "needs poppler-utils")
    def test_pdf_attachment_names_cannot_choose_the_path(self):
        """Names with .. or an absolute path: the attachments are read, nothing is written outside."""
        src, out = self.p("src"), self.p("out")
        os.makedirs(src)
        absolute = self.p("absolute.docx")
        up = "doc2kb-outside-%d.docx" % os.getpid()
        fx.pdf(os.path.join(src, "names.pdf"), ["PDF host text line"] * 5, files={
            "../" + up: fx.docx_bytes(["Text one"]),
            absolute.replace(os.sep, "/"): fx.docx_bytes(["Text two"]),
            "..": fx.docx_bytes(["Text three"])})
        run([sys.executable, CORE, "--batch", src, "-o", out, "--lang", "en"])
        self.assertFalse(os.path.exists(os.path.join(tempfile.gettempdir(), up)))
        self.assertFalse(os.path.exists(absolute))
        text = read(os.path.join(out, "names.md"))
        self.assertIn("Text one", text)
        self.assertIn("Text two", text)
        self.assertIn("**Inline attachment (Word): %s**" % up, text)
        self.assertIn("**Inline attachment (Word): absolute.docx**", text)
        self.assertIn("attachment-", text)

    def test_pdf_attachment_list_parsing(self):
        listing = b"3 embedded files\n1: ../../a.docx\n2: C:\\dir\\b\x07.txt\n3: ..\n"  # sensitive-scan: ignore
        with mock.patch.object(core.subprocess, "run",
                               lambda *a, **k: subprocess.CompletedProcess(a, 0, listing, b"")):
            self.assertEqual(core.pdf_att_names("x.pdf"), [(1, "a.docx"), (2, "b.txt"), (3, "attachment-3")])

    def test_same_attachment_once_per_run(self):
        out, _ = self.convert()
        self.assertEqual(self.all_text(out).count("Plan of the Atlas pilot"), 1)
        b = read(os.path.join(out, "mail-b.md"))
        self.assertIn('has exactly the same content as the one in mail-a.eml (attachment "plan.docx")', b)
        self.assertIn('| same as in mail-a.eml, attachment "plan.docx"', b)

    def test_long_attachments_in_their_own_file(self):
        out, _ = self.convert("--attach-max-chars", "30", lang="zh")
        d = os.path.join(out, "附件")
        files = sorted(os.listdir(d))
        self.assertIn("mail-a-1-plan.md", files)
        own = read(os.path.join(d, "mail-a-1-plan.md"))
        self.assertTrue(own.startswith("> mail-a.eml 中的附件：plan.docx\n\nPlan of the Atlas pilot"))
        a = read(os.path.join(out, "mail-a.md"))
        self.assertIn("已单独成文件：[mail-a-1-plan.md](附件/mail-a-1-plan.md)", a)
        self.assertIn("| 单独文件：[mail-a-1-plan.md](附件/mail-a-1-plan.md)", a)
        # the copy in the other mail points to that file; no second file was kept
        b = read(os.path.join(out, "mail-b.md"))
        self.assertIn("（[单独文件](附件/mail-a-1-plan.md)）", b)
        self.assertEqual(self.all_text(out).count("Plan of the Atlas pilot"), 1)
        self.assertFalse([f for f in files if f.startswith("mail-b-")])
        # a short one stays in the text
        self.assertIn("Sheet object text", read(os.path.join(out, "sheet.md")))

    def test_merged_volumes(self):
        out, _ = self.convert("--merge", "--merge-name", "all", "--batch-size", "2")
        vols = sorted(f for f in os.listdir(out) if re.match(r"all-\d+\.md$", f))
        self.assertGreater(len(vols), 2)
        text = "".join(read(os.path.join(out, v)) for v in vols)
        self.assertEqual(text.count("Plan of the Atlas pilot"), 1)
        self.assertIn('the one in mail-a.eml (attachment "plan.docx")', text)

    def test_merged_long_attachments_in_a_folder_of_their_own(self):
        out, _ = self.convert("--merge", "--merge-name", "all", "--attach-max-chars", "30")
        d = os.path.join(out, "attachments", "all")
        self.assertIn("mail-a-1-plan.md", os.listdir(d))
        text = read(os.path.join(out, "all.md"))
        self.assertIn("[mail-a-1-plan.md](attachments/all/mail-a-1-plan.md)", text)
        self.assertIn("[own file](attachments/all/mail-a-1-plan.md)", text)
        self.assertEqual(self.all_text(out).count("Plan of the Atlas pilot"), 1)

    def test_kept_copy_holds_the_full_attachment(self):
        """Two documents with the same text: the newer one is kept, and it has the attachment in
        full even though the older one came first."""
        src = self.p("src")
        os.makedirs(src)
        emb = {"spec.docx": fx.docx_bytes(["Specification body"])}
        for name, when in (("a.docx", "2026-01-01T00:00:00Z"), ("b.docx", "2026-05-01T00:00:00Z")):
            with open(os.path.join(src, name), "wb") as f:
                f.write(fx.docx_bytes(["Same text"], emb, modified=when))
        out = self.p("out")
        run([sys.executable, CORE, "--batch", src, "-o", out, "--lang", "en"])
        self.assertFalse(os.path.exists(os.path.join(out, "a.md")))
        b = read(os.path.join(out, "b.md"))
        self.assertIn("Specification body", b)
        self.assertIn("1 more copies with the same content", b)

    def test_switched_off(self):
        out, _ = self.convert("--no-inline")
        text = self.all_text(out)
        self.assertNotIn("Inline attachment", text)
        self.assertFalse(os.path.exists(os.path.join(out, "attachments")))
        mail = read(os.path.join(out, "mail-a.md"))
        self.assertIn("> Attachments were not read in this run; they are only listed here.", mail)
        self.assertIn("| docx | not read |", mail)
        self.assertIn("| legacy.xls |", read(os.path.join(out, "host.md")))

    def test_fingerprint_ignores_placement(self):
        full = ("x\n<!-- doc2kb:att id=a1 key=abc name=n -->\nlong text\n<!-- /doc2kb:att id=a1 -->\n"
                "| 1 | n | 1 B | docx | inline <!-- doc2kb:att-row id=a1 --> |\n")
        ptr = ("x\n<!-- doc2kb:att id=a1 key=abc name=n ref -->\n> pointer\n<!-- /doc2kb:att id=a1 -->\n"
               "| 1 | n | 1 B | docx | same as … <!-- doc2kb:att-row id=a1 --> |\n")
        self.assertEqual(core.text_fingerprint(full), core.text_fingerprint(ptr))
        self.assertEqual(core.content_fingerprint(full, []), core.content_fingerprint(ptr, []))

    def test_library_convert(self):
        path = self.p("lib.docx")
        with open(path, "wb") as f:
            f.write(fx.docx_bytes(["Lib"], {"e.docx": fx.docx_bytes(["Embedded in library call"])}))
        md, _ = core.convert(path, ".docx", self.d, core.Report())
        self.assertIn("Embedded in library call", md)
        md, _ = core.convert(path, ".docx", self.d, core.Report(), inline_excel=False)
        self.assertNotIn("Embedded in library call", md)
        self.assertIn("| e.docx |", md)


class LegacyOfficeTest(Tmp):
    """Legacy binary Office files built by the fixtures: text, tables, slides, metadata, errors."""

    def convert(self, path):
        ext = os.path.splitext(path)[1]
        report = core.Report()
        md, manifest = core.convert(path, ext, self.d, report, save_images=False)
        self.assertEqual(manifest, [])
        return md, report

    def test_xls(self):
        md, report = self.convert(fx.xls(self.p("book.xls")))
        self.assertIn("## Sheet: 数据", md)
        self.assertIn("## Sheet: Second", md)
        self.assertNotIn("Chart1", md)
        self.assertIn("| Item | Amount | 日期 |", md)
        self.assertIn("| " + "苹果和香蕉的长名称" * 3 + " | 3.5 | 2026-03-04 |", md)   # cut across CONTINUE
        self.assertIn("| Riverside Clinic supplies list | -12 | 2026-03-05 |", md)  # MULRK, custom date
        self.assertIn("| 合计 | TRUE | #DIV/0! |", md)                                 # formula text, boolean, error
        self.assertIn("| 1.25 |", md)
        self.assertEqual(report.warnings, [])

    def test_doc(self):
        md, _ = self.convert(fx.doc(self.p("memo.doc")))
        self.assertTrue(md.startswith("Intro paragraph\n"))
        self.assertIn("| c1 first c1 second | B1 |   |\n| --- | --- | --- |\n|   | B2 | C2 |", md)
        self.assertIn("Page 7 of the report", md)       # field code dropped, result kept
        self.assertNotIn("PAGE", md)

    def test_ppt(self):
        md, _ = self.convert(fx.ppt(self.p("deck.ppt")))
        self.assertIn("## Slide 1\n\n- Project Atlas 概览\n- Second line\n", md)
        self.assertIn("## Slide 2\n\n- Plain bytes text\n- 中文第二页", md)
        self.assertNotIn("Old version", md)             # an unreferenced older copy of a slide
        self.assertNotIn("## Slide 3", md)

    def test_errors(self):
        for name, build in (("e.xls", fx.xls), ("e.doc", fx.doc), ("e.ppt", fx.ppt)):
            with self.assertRaisesRegex(ValueError, "password protected"):
                self.convert(build(self.p(name), encrypted=True))
        with open(self.p("bad.xls"), "wb") as f:
            f.write(bytes.fromhex("d0cf11e0a1b11ae1") + bytes(600))
        with self.assertRaisesRegex(ValueError, "not a readable xls file"):
            self.convert(self.p("bad.xls"))
        data = fx.doc_bytes()
        with open(self.p("cut.doc"), "wb") as f:
            f.write(data[:len(data) // 2])
        with self.assertRaises(ValueError):
            self.convert(self.p("cut.doc"))

    def test_metadata(self):
        x = fx.xls(self.p("a.xls"), author="张三", last_author="Riverside Clinic")
        self.assertEqual(core.doc_authors(x), ("张三", "Riverside Clinic"))
        # 2026-03-04 05:06:07 UTC as a FILETIME
        saved = (1772600767 + 11644473600) * 10 ** 7
        d = fx.doc(self.p("a.doc"), author="李四", saved=saved)
        self.assertEqual(core.doc_authors(d), ("李四", ""))
        t, src = core.read_doc_modified(d)
        self.assertEqual(src, "doc")
        self.assertEqual(t, core.datetime.datetime.fromtimestamp(1772600767).strftime("%Y-%m-%d %H:%M"))
        self.assertEqual(core.doc_authors(fx.ppt(self.p("a.ppt"))), ("", ""))
        self.assertEqual(core.doc_authors(fx.xlsx(self.p("a.xlsx"))), ("", ""))
        with open(self.p("n.txt"), "w") as f:
            f.write("plain")
        self.assertEqual(core.doc_authors(self.p("n.txt")), ("", ""))

    def test_batch(self):
        src = self.p("src")
        os.makedirs(src)
        fx.xls(self.p("src", "book.xls"))
        fx.doc(self.p("src", "memo.doc"))
        fx.ppt(self.p("src", "deck.ppt"))
        fx.ppt(self.p("src", "locked.ppt"), encrypted=True)
        import zipfile
        with zipfile.ZipFile(self.p("src", "pack.zip"), "w") as z:
            z.writestr("in/old.xls", fx.xls_bytes(author="Riverside Clinic"))     # not a byte copy of book.xls
        out = self.p("out")
        p = run([sys.executable, CORE, "--batch", src, "-o", out, "--no-images"])
        s = stats(p.stdout)
        # the workbook in the archive has the same text as book.xls, so it counts as a duplicate
        self.assertEqual((s["new"], s["dup"], s["failed"], s["legacy"]), (3, 1, 1, 0))
        self.assertIn("pack.zip/in/old.xls", p.stdout)
        self.assertIn("| 合计 | TRUE | #DIV/0! |", read(self.p("out", "book.md")))
        self.assertIn("## Slide 2", read(self.p("out", "deck.md")))
        self.assertIn("| c1 first c1 second | B1 |", read(self.p("out", "memo.md")))
        self.assertIn("password protected", read(self.p("out", "_batch-report.txt")))


class VisioTest(Tmp):
    def test_vsdx(self):
        src = fx.vsdx(self.p("flow.vsdx"), english=True)
        report = core.Report()
        md, manifest = core.convert(src, ".vsdx", self.p("out"), report, imgdir=self.p("img"))
        self.assertTrue(md.startswith("\n## Page 1: Flow\n\n- Start\n  - Owner: Riverside Clinic\n  - Cost: 12\n"
                                      "- Review v2\n- Group child\n- Decision\n"))   # field value, group, master text
        self.assertNotIn("Secret", md)                                      # hidden shape data row
        self.assertNotIn("- OK", md)                                        # connector text only on its link
        self.assertIn("Connections:\n\n- Start → Review v2 (OK)\n- Review v2 → Group child\n", md)
        self.assertIn("[Image: page 1, see images/page01_img01.png]", md)
        self.assertIn("## Page 2: Empty\n\n*(no text on this page)*", md)     # pages.xml order, not part names
        self.assertIn("## Page 3: Back (background)\n\n- Footer", md)
        self.assertEqual([m["file"] for m in manifest], ["page01_img01.png"])
        self.assertTrue(os.path.isfile(self.p("img", "page01_img01.png")))
        self.assertEqual(report.warnings, [])
        self.assertEqual(core.read_doc_modified(src), ("2026-02-03 04:05", "doc"))

    def test_stencil_and_chinese(self):
        core.set_lang("zh")
        md, _ = core.convert(fx.vsdx(self.p("s.vssx"), stencil=True), ".vssx", self.d, core.Report(),
                             save_images=False)
        self.assertEqual(md, "\n## 主控形状 1：Decision\n\n- Decision")
        md, _ = core.convert(fx.vsdx(self.p("f.vsdm")), ".vsdm", self.d, core.Report(), save_images=False)
        self.assertIn("## 第 1 页：Flow\n\n- 开始\n  - Owner：Riverside Clinic", md)
        self.assertIn("连接：\n\n- 开始 → 审核 v2（OK）", md)
        self.assertIn("[图：第 1 页，", md)

    def test_vsd_is_legacy(self):
        os.makedirs(self.p("src"))
        fx.vsdx(self.p("src", "a.vsdx"))
        with open(self.p("src", "old.vsd"), "wb") as f:
            f.write(bytes.fromhex("d0cf11e0a1b11ae1") + bytes(600))
        ok, legacy, _ = core.scan_dir(self.p("src"))
        self.assertEqual([it["rel"] for it in ok], ["a.vsdx"])
        self.assertEqual([it["rel"] for it in legacy], ["old.vsd"])


class DedupToolTest(Tmp):
    def make(self, lang):
        src = self.p(lang, "src")
        fx.build_all(src, english=(lang == "en"))
        run([sys.executable, CORE, "--batch", src, "-o", self.p(lang, "base"), "--merge", "--merge-name", "full",
             "--no-images", "--lang", lang])
        os.makedirs(self.p(lang, "inc"))
        shutil.copy(self.p(lang, "base", "full.md"), self.p(lang, "inc", "big.md"))
        return self.p(lang, "inc", "big.md")

    def test_both_languages(self):
        for lang in ("en", "zh"):
            with self.subTest(lang=lang):
                target = self.make(lang)
                dedup = os.path.join(TOOL, "doc2kb_dedup.py")
                p = run([sys.executable, dedup, target, "-b", self.p(lang, "base"), "-n"])
                self.assertIn("dry run" if lang == "en" else "试运行", p.stdout)
                before = read(target)
                run([sys.executable, dedup, target, "-b", self.p(lang, "base")])
                after = read(target)
                self.assertLess(len(after), len(before))
                self.assertIn(core.both("moved_heading")[0 if lang == "en" else 1], after)
                self.assertTrue(os.path.isfile(self.p(lang, "inc", ".doc2kb_watch_fp")))
                self.assertTrue(any(n.startswith("big.md.bak-") for n in os.listdir(self.p(lang, "inc"))))


class LibraryTest(Tmp):
    """build_parser() and the writer hook of run_batch() / run_files()."""

    def writer(self, calls):
        def write(entries, md_dir, ts, src_root, out_name):
            path = os.path.join(md_dir, out_name + "_custom.md")
            with open(path, "w", encoding="utf-8") as f:
                for e in entries:
                    f.write("## %s\n%s\n" % (e["rel"], e["body"]))
            calls["entries"] = entries
            calls["out_name"] = out_name
            return path, {e["rel"]: "custom-" + e["rel"] for e in entries}, lambda rp: calls.setdefault("finish", rp)
        return write

    def test_batch_with_writer(self):
        src = self.p("src")
        os.remove(fx.build_all(src, english=True)["pdf"])
        out, db = self.p("out"), self.p("fp.tsv")
        args = core.build_parser().parse_args(["--batch", src, "-o", out, "--merge", "--no-images", "--fp-db", db])
        calls = {}
        self.assertEqual(core.run_batch(args, writer=self.writer(calls)), 0)
        names = sorted(os.listdir(out))
        self.assertIn("src_custom.md", names)
        self.assertNotIn("src.md", names)                     # the merged file is not written
        self.assertEqual(calls["out_name"], "src")
        self.assertTrue(calls["entries"] and all({"rel", "body", "stat"} <= set(e) for e in calls["entries"]))
        self.assertTrue(calls["finish"].endswith(".txt") and os.path.isfile(calls["finish"]))
        rows = [ln.split("\t") for ln in read(db).splitlines() if ln and not ln.startswith("#")]
        self.assertTrue(rows and all(r[-1] == "custom-" + r[-2] for r in rows), rows)

    def test_writer_per_volume(self):
        src = self.p("src")
        os.makedirs(src)
        for i in range(5):
            fx.docx(self.p("src", "doc%d.docx" % i), english=True, intro="Volume text %d." % i)
        args = core.build_parser().parse_args(["--batch", src, "-o", self.p("out"), "--merge", "--no-images",
                                               "--batch-size", "2"])
        names = []

        def write(entries, md_dir, ts, src_root, out_name):
            names.append((out_name, sorted(e["rel"] for e in entries), all(e["body"] for e in entries)))
            return None, {}, None
        self.assertEqual(core.run_batch(args, writer=write), 0)
        self.assertEqual(names, [("src-01", ["doc0.docx", "doc1.docx"], True),
                                 ("src-02", ["doc2.docx", "doc3.docx"], True),
                                 ("src-03", ["doc4.docx"], True)])

    def test_files_with_writer(self):
        src = self.p("src")
        made = fx.build_all(src, english=True)
        args = core.build_parser().parse_args([made["docx"], "-o", self.p("out")])
        calls = {}
        core.run_files(args, writer=self.writer(calls))
        self.assertEqual(len(calls["entries"]), 1)
        self.assertTrue(os.path.isfile(calls["finish"]))
        self.assertTrue(any(n.endswith("_custom.md") for n in os.listdir(self.p("out"))))


class BatchTest(Tmp):
    """--batch-size: volumes, duplicates across batches, continuing an unfinished merged run."""

    def make(self, n):
        src = self.p("src")
        os.makedirs(src, exist_ok=True)
        for i in range(n):
            fx.docx(self.p("src", "doc%02d.docx" % i), english=True, intro="Text of document %d." % i)
        return src

    def args(self, src, *extra):
        return [sys.executable, CORE, "--batch", src, "-o", self.p("out"), "--merge", "--merge-name", "kb",
                "--no-images", "--no-sources", "--batch-size", "3", *extra]

    def test_volumes_and_duplicates_across_batches(self):
        src = self.make(7)
        # the text of doc00 again, other bytes and a newer document time, in the last batch
        fx.docx(self.p("src", "zz-copy.docx"), english=True, intro="Text of document 0.",
                modified="2026-05-01T00:00:00Z")
        p = run(self.args(src))
        names = sorted(os.listdir(self.p("out")))
        self.assertEqual(names, ["_batch-report.txt", "_image-list.md", "kb-01.md", "kb-02.md", "kb-03.md",
                                 "kb-index.md"])
        self.assertIn("3 volumes: kb-01.md … kb-03.md", p.stdout)
        self.assertEqual(stats(p.stdout)["dup"], 1)
        self.assertNotIn("# doc00\n", read(self.p("out", "kb-01.md")))    # the newer copy is kept
        self.assertIn("# zz-copy\n", read(self.p("out", "kb-03.md")))
        self.assertIn("doc00.docx", read(self.p("out", "kb-03.md")))       # the note on the other copy
        index = read(self.p("out", "kb-index.md"))
        self.assertIn("| zz-copy.md | kb-03.md |", index)
        self.assertIn("| doc03.md | kb-02.md |", index)
        self.assertIn("Volumes: 3 of up to 3 documents each", read(self.p("out", "_batch-report.txt")))
        self.assertFalse(os.path.exists(self.p("out", core.WORK_DIR)))

    def test_one_batch_keeps_the_plain_name(self):
        src = self.make(3)
        run(self.args(src))
        self.assertEqual(sorted(os.listdir(self.p("out"))), ["_batch-report.txt", "_image-list.md", "kb.md"])

    @unittest.skipIf(os.name == "nt", "interrupts the run with SIGINT, which Windows cannot send to a child")
    def test_continue_unfinished_run(self):
        src = self.make(9)
        env = dict(os.environ, PYTHONIOENCODING="utf-8", LOG_LEVEL="ERROR")
        p = subprocess.Popen(self.args(src), stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True,
                             encoding="utf-8", env=env)
        for line in p.stdout:
            if line.startswith("BATCH\t2\t"):
                p.send_signal(signal.SIGINT)
                break
        p.communicate(timeout=60)
        state = json.loads(read(self.p("out", core.WORK_DIR, "kb", core.STATE_FILE)))
        self.assertEqual([b["done"] for b in state["batches"]], [True, False, False])
        fx.docx(self.p("src", "zz-new.docx"), english=True, intro="A document added later.")
        r = run(self.args(src))
        self.assertIn("batch 1/4 finished in an earlier run, kept (3 files)", r.stdout)
        self.assertIn("Batch 2/4: 3 files", r.stdout)
        self.assertIn("Batch 4/4: 1 files", r.stdout)
        self.assertEqual(stats(r.stdout)["written"], 10)
        self.assertIn("Continued an unfinished run: 1 batches (3 files) kept",
                      read(self.p("out", "_batch-report.txt")))
        self.assertIn("# zz-new\n", read(self.p("out", "kb-04.md")))
        self.assertIn("# doc00\n", read(self.p("out", "kb-01.md")))       # text kept from the first run
        self.assertFalse(os.path.exists(self.p("out", core.WORK_DIR)))

    def test_plan_batches(self):
        k = [1, 1]
        old = [{"id": 1, "members": ["a", "b"], "keys": {"a": k, "b": k}, "done": True},
               {"id": 2, "members": ["c", "d"], "keys": {"c": k, "d": k}, "done": True},
               {"id": 3, "members": ["e"], "keys": {"e": k}, "done": True}]
        now = [("a", k), ("b", k), ("c", [2, 2]), ("d", k), ("f", k), ("g", k), ("h", k)]
        got = [(b["id"], b["members"], b["done"]) for b in core.plan_batches(old, now, 2)]
        # unchanged: kept; changed file: done again in place; no file left: dropped; new files: at the end
        self.assertEqual(got, [(1, ["a", "b"], True), (4, ["c", "d"], False),
                               (5, ["f", "g"], False), (6, ["h"], False)])
        got = [(b["members"], b["done"]) for b in core.plan_batches(old, [("a", k), ("c", k), ("d", k)], 2)]
        self.assertEqual(got, [(["a"], False), (["c", "d"], True)])            # a file removed
        self.assertEqual([b["members"] for b in core.plan_batches([], now, 0)], [[r for r, _ in now]])

    def test_one_file_per_document(self):
        src = self.make(5)
        p = run([sys.executable, CORE, "--batch", src, "-o", self.p("out"), "--no-images", "--batch-size", "2"])
        names = sorted(n for n in os.listdir(self.p("out")) if n.endswith(".md"))
        self.assertEqual(names, ["_image-list.md", "_kb-index.md"] + ["doc%02d.md" % i for i in range(5)])
        self.assertEqual(stats(p.stdout)["new"], 5)
        self.assertNotIn("Batch 1/3", read(self.p("out", "_batch-report.txt")))
        self.assertFalse(os.path.exists(self.p("out", core.WORK_DIR)))


@unittest.skipIf(os.name == "nt", "doc2kb.sh needs bash; on Windows doc2kb_inc.py is run directly (test_inc.py)")
class ShellTest(Tmp):
    def sh(self, *args, lang="en"):
        return run(["bash", os.path.join(TOOL, "doc2kb.sh"), *args], check=False, env={"DOC2KB_LANG": lang})

    def test_incremental_flow(self):
        src = self.p("src")
        os.remove(fx.build_all(src, english=True)["pdf"])   # needs poppler; a failure would be retried
        out = self.p("out")
        p = self.sh("-s", src, "-o", out)
        self.assertEqual(p.returncode, 3, p.stderr)
        self.assertIn("no watermark", p.stderr)
        p = self.sh("-s", src, "-o", out, "-t", "2000-01-01")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("_incremental.md", p.stdout)
        names = os.listdir(out)
        self.assertTrue(any(n.endswith("_incremental_report.txt") for n in names), names)
        self.assertIn("last_run=", read(os.path.join(out, ".doc2kb_watch_state")))
        p = self.sh("-s", src, "-o", out)          # nothing new since the run above
        self.assertEqual((p.returncode, p.stdout), (0, ""))
        self.assertIn("nothing new", read(os.path.join(out, "_watch.log")))

    def test_attachment_length_option(self):
        src, out = self.p("src"), self.p("out")
        os.makedirs(src)
        with open(self.p("src", "a.docx"), "wb") as f:
            f.write(fx.docx_bytes(["Host"], {"e.docx": fx.docx_bytes(["Embedded text for the option"])}))
        p = self.sh("-s", src, "-o", out, "-t", "2000-01-01", "-a", "x")
        self.assertEqual(p.returncode, 1)
        self.assertIn("-a/--attach-max-chars", p.stderr)
        p = self.sh("-s", src, "-o", out, "-t", "2000-01-01", "-a", "5")
        self.assertEqual(p.returncode, 0, p.stderr)
        sub = os.listdir(os.path.join(out, "attachments"))
        self.assertEqual(len(sub), 1)
        self.assertTrue(sub[0].endswith("_incremental"), sub)
        self.assertIn("Embedded text for the option", self.all_md(out))

    def all_md(self, out):
        texts = []
        for root, _, files in os.walk(out):
            texts += [read(os.path.join(root, f)) for f in files if f.endswith(".md")]
        return "\n".join(texts)

    def test_incremental_volumes_progress_and_same_day_name(self):
        src, out = self.p("src"), self.p("out")
        os.makedirs(src)
        for i in range(5):
            fx.docx(self.p("src", "a%d.docx" % i), english=True, intro="First run text %d." % i)
        sh = os.path.join(TOOL, "doc2kb.sh")
        p = run(["bash", sh, "-s", src, "-o", out, "-t", "2000-01-01", "-b", "2"], check=False,
                env={"DOC2KB_LANG": "en", "DOC2KB_PROGRESS": "1"})
        self.assertEqual(p.returncode, 0, p.stderr)
        # started by the browser interface: progress lines as they come, not the rest of the output
        self.assertIn("[1/5] a0.docx", p.stdout)
        self.assertIn("BATCH\t3\t3", p.stdout)
        self.assertNotIn("STAT\t", p.stdout)
        first = sorted(n for n in os.listdir(out) if n.endswith(".md") and "image-list" not in n)
        self.assertEqual(len(first), 4, first)                   # three volumes and their index
        self.assertTrue(first[0].endswith("_incremental-01.md") and first[3].endswith("_incremental-index.md"))
        self.assertIn(first[0] + " … " + first[2], p.stdout)
        before = {n: read(os.path.join(out, n)) for n in first}
        for i in range(3):
            fx.docx(self.p("src", "b%d.docx" % i), english=True, intro="Second run text %d." % i)
        p = self.sh("-s", src, "-o", out, "-b", "2")             # the same day: a name of its own
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertNotIn("[1/", p.stdout)                        # cron output stays short
        self.assertEqual({n: read(os.path.join(out, n)) for n in first}, before)
        second = sorted(n for n in os.listdir(out)
                        if n.endswith(".md") and "image-list" not in n and n not in first)
        self.assertEqual(len(second), 3, second)
        self.assertTrue(re.search(r"_\d{8}-\d{4}_incremental-01\.md$", second[0]), second)
        p = self.sh("-s", src, "-o", out, "-b", "x")
        self.assertEqual(p.returncode, 1)
        self.assertIn("--batch-size", p.stderr)

    def test_chinese_messages_and_dash_options(self):
        p = self.sh("-s", self.p("nowhere"), "-o", self.p("out"), lang="zh")
        self.assertEqual(p.returncode, 1)
        self.assertIn("源目录不存在", p.stderr)
        p = self.sh("—help")
        self.assertEqual(p.returncode, 0)
        self.assertIn("Exit codes", p.stdout)

    def test_without_arguments_starts_browser_interface(self):
        # BROWSER=true: the "browser" is a command that does nothing, so no window opens
        env = dict(os.environ, BROWSER="true", PYTHONIOENCODING="utf-8", DOC2KB_LANG="en")
        p = subprocess.Popen(["bash", os.path.join(TOOL, "doc2kb.sh")], stdout=subprocess.PIPE,
                             stderr=subprocess.DEVNULL, universal_newlines=True, encoding="utf-8", env=env)
        try:
            line = p.stdout.readline()
        finally:
            p.kill()
            p.wait(10)
            p.stdout.close()
        self.assertIn("http://127.0.0.1:", line)
        self.assertIn("/?t=", line)

    def test_help_names_the_browser_interface(self):
        p = self.sh("-h")
        self.assertEqual(p.returncode, 0)
        self.assertIn("browser", p.stdout)
        self.assertNotIn("zenity", p.stdout)


if __name__ == "__main__":
    unittest.main()
