"""Tests for packing the source files whose content is not all in the Markdown (SPEC 3.10).
Standard library only: python3 -m unittest discover tests"""
import csv
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import unittest.mock as mock
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TESTS = os.path.dirname(os.path.abspath(__file__))
CORE = os.path.join(ROOT, "doc2kb_core.py")
INC = os.path.join(ROOT, "doc2kb_inc.py")
sys.path.insert(0, TESTS)
sys.path.insert(0, ROOT)
import doc2kb_core as core  # noqa: E402
import doc2kb_fixtures as fx  # noqa: E402

HAS_PDF = bool(shutil.which("pdftotext") and shutil.which("pdfimages"))
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"


def run(*args, env=None):
    e = dict(os.environ, PYTHONIOENCODING="utf-8", LOG_LEVEL="WARNING", DOC2KB_LANG="en")
    e.update(env or {})
    return subprocess.run([sys.executable, *args], capture_output=True, text=True, encoding="utf-8",
                          errors="replace", env=e)


def pptx(path, body, media=(), text="Text of the page"):
    rels = [("rId%d" % (i + 1), "../media/image%d.png" % (i + 1)) for i in range(len(media))]
    slide = (f'<p:sld xmlns:p="{fx.P}" xmlns:a="{fx.A}" xmlns:r="{fx.R}"><p:cSld><p:spTree>'
             f"<p:sp><p:nvSpPr><p:nvPr><p:ph/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>{text}</a:t></a:r></a:p>"
             f"</p:txBody></p:sp>{body}</p:spTree></p:cSld></p:sld>")
    parts = {"ppt/slides/slide1.xml": slide, "ppt/slides/_rels/slide1.xml.rels": fx._rels(rels)}
    parts.update({"ppt/media/image%d.png" % (i + 1): m for i, m in enumerate(media)})
    return fx._zip(path, parts)


def blip(n):
    return f'<p:pic><p:blipFill><a:blip r:embed="rId{n}"/></p:blipFill></p:pic>'


def picture_pdf(path, width, height, text=()):
    """A one-page PDF with one grey picture."""
    data = bytes([90]) * (width * height)
    content = ("q 200 0 0 200 100 100 cm /Im1 Do Q BT /F1 12 Tf 72 720 Td 14 TL " +  # sensitive-scan: ignore
               " ".join("(" + t + ") '" for t in text) + " ET")
    page = (b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> "
            b"/XObject << /Im1 6 0 R >> >> /Contents 5 0 R >>")
    image = (b"<< /Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace /DeviceGray /BitsPerComponent 8 "
             b"/Length %d >>\nstream\n" % (width, height, len(data)))
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            page,
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            b"<< /Length %d >>\nstream\n%s\nendstream" % (len(content), content.encode()),
            image + data + b"\nendstream"]
    out, offsets = b"%PDF-1.4\n", []
    for i, o in enumerate(objs, 1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % i + o + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1) + b"".join(b"%010d 00000 n \n" % o for o in offsets)
    out += b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, xref)
    with open(path, "wb") as f:
        f.write(out)
    return path


class Tmp(unittest.TestCase):
    def setUp(self):
        self._t = tempfile.TemporaryDirectory()
        self.addCleanup(self._t.cleanup)
        self.d = self._t.name
        self.addCleanup(core.set_lang, "en")
        core.set_lang("en")
        self.src, self.out = self.p("src"), self.p("out")
        os.makedirs(self.src)

    def p(self, *parts):
        return os.path.join(self.d, *parts)

    def s(self, *parts):
        path = os.path.join(self.src, *parts)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        return path

    def zips(self, out=None):
        out = out or self.out
        return sorted(os.path.join(out, n) for n in os.listdir(out) if n.endswith(".zip"))

    def rows(self, path, name="list.csv"):
        with zipfile.ZipFile(path) as z:
            self.assertIsNone(z.testzip())
            return list(csv.DictReader(io.StringIO(z.read(name).decode("utf-8-sig"))))

    def batch(self, *extra, src=None, out=None, ok=0):
        p = run(CORE, "--batch", src or self.src, "-o", out or self.out, "--no-images", *extra)
        self.assertEqual(p.returncode, ok, p.stdout + p.stderr)
        return p

    def stat(self, p, key):
        return int(re.search(r"^STAT\t%s\t(\d+)$" % key, p.stdout, re.M).group(1))


class LookTest(Tmp):
    """What counts as a picture or a drawing."""

    def look(self, path):
        v = core.Visuals()
        core.look_file(path, os.path.splitext(path)[1], v)
        self.assertFalse(v.unknown)
        return len(v.shown()), v.drawings

    def test_pictures(self):
        big, icon, line = fx.png(400, 300), fx.png(100, 100), fx.png(900, 4)
        p = self.p("a.pptx")
        self.assertEqual(self.look(pptx(p, "")), (0, 0))
        self.assertEqual(self.look(pptx(p, blip(1), [big])), (1, 0))
        self.assertEqual(self.look(pptx(p, blip(1) + blip(2), [icon, line])), (0, 0))
        self.assertEqual(self.look(pptx(p, blip(1) * 2, [big])), (1, 0))
        self.assertEqual(self.look(pptx(p, blip(1) * 3, [big])), (0, 0))         # a repeated logo
        self.assertEqual(self.look(pptx(p, blip(1), [b"no header"])), (1, 0))    # size unknown: counts
        self.assertEqual(core._pic_size(b"BM" + b"\0" * 16 + (300).to_bytes(4, "little") + (200).to_bytes(4, "little")
                                        + b"\0" * 8), (300, 200))

    def test_drawings(self):
        p, box = self.p("a.pptx"), "<p:sp><p:nvSpPr><p:cNvSpPr/></p:nvSpPr></p:sp>"
        text = '<p:sp><p:nvSpPr><p:cNvSpPr txBox="1"/></p:nvSpPr></p:sp>'
        self.assertEqual(self.look(pptx(p, box * 2 + text * 5)), (0, 0))
        self.assertEqual(self.look(pptx(p, box * 3)), (0, 1))
        self.assertEqual(self.look(pptx(p, "<p:cxnSp/>")), (0, 0))               # a plain line
        self.assertEqual(self.look(pptx(p, "<p:cxnSp><a:stCxn/></p:cxnSp>")), (0, 1))
        self.assertEqual(self.look(pptx(p, '<p:cxnSp><a:ln><a:tailEnd type="arrow"/></a:ln></p:cxnSp>')), (0, 1))
        for kind in ("drawingml/2006/chart", "drawingml/2006/diagram"):
            self.assertEqual(self.look(pptx(p, f'<a:graphicData uri="http://schemas.example.com/{kind}"/>')), (0, 1))
        # the preview of an embedded object is no picture
        self.assertEqual(self.look(pptx(p, f"<p:oleObj>{blip(1)}</p:oleObj>", [fx.png(400, 300)])), (0, 0))

    def test_word_shapes_and_cells(self):
        shape = "<wps:wsp><wps:cNvSpPr/></wps:wsp>"
        body = "".join(f'<mc:AlternateContent><mc:Choice Requires="wps">{shape}</mc:Choice><mc:Fallback>'
                       "<v:rect/></mc:Fallback></mc:AlternateContent>" for _ in range(2))
        doc = (f'<w:document xmlns:w="{fx.W}" xmlns:mc="{MC}" xmlns:wps="{WPS}" xmlns:v="urn:schemas-microsoft-com:vml">'
               "<w:body><w:p>%s</w:p></w:body></w:document>")
        p = fx._zip(self.p("a.docx"), {"word/document.xml": doc % body})
        self.assertEqual(self.look(p), (0, 0))              # both copies of a shape count once
        p = fx._zip(self.p("a.docx"), {"word/document.xml": doc % (body + "<v:rect/>")})
        self.assertEqual(self.look(p), (0, 1))
        # pictures in cells, both ways programs store them
        cells = f'<e:cellImages xmlns:e="x" xmlns:a="{fx.A}" xmlns:r="{fx.R}"><a:blip r:embed="rId1"/></e:cellImages>'
        p = fx._zip(self.p("a.xlsx"), {
            "xl/cellimages.xml": cells, "xl/_rels/cellimages.xml.rels": fx._rels([("rId1", "media/image1.png")]),
            "xl/richData/_rels/richValueRel.xml.rels": fx._rels([("rId1", "../media/image2.png")]),
            "xl/media/image1.png": fx.png(400, 300, 1), "xl/media/image2.png": fx.png(400, 300, 2)})
        self.assertEqual(self.look(p), (2, 0))

    def test_legacy_streams(self):
        def blip_rec(vi, kind, body):
            return vi.to_bytes(2, "little") + kind.to_bytes(2, "little") + len(body).to_bytes(4, "little") + body

        def shape(kind, flags=0xA00):
            return ((kind << 4) | 2).to_bytes(2, "little") + b"\x0a\xf0\x08\0\0\0" + b"\1\4\0\0" + flags.to_bytes(4, "little")
        emf = b"u" * 16 + b"\0" * 20 + (400 * 9525).to_bytes(4, "little") + (300 * 9525).to_bytes(4, "little") + b"z" * 20
        tiny = b"u" * 16 + b"\0" * 20 + (40 * 9525).to_bytes(4, "little") + (30 * 9525).to_bytes(4, "little") + b"z" * 20
        data = (blip_rec(0x6E00, 0xF01E, b"u" * 17 + fx.png(400, 300)) + blip_rec(0x6E00, 0xF01E, b"v" * 17 + fx.png(30, 30))
                + blip_rec(0x3D40, 0xF01A, emf) + blip_rec(0x3D40, 0xF01A, tiny))
        v = core.Visuals()
        core._look_blips(data, v)
        self.assertEqual(len(v.shown()), 2)
        # connectors and boxes make a drawing; picture frames, text boxes and deleted shapes do not
        for kinds, drawn in (((1, 1, 32), 1), ((75, 75, 202, 202, 1), 0)):
            v = core.Visuals()
            ole = mock.Mock()
            ole.exists = lambda s: s == "1Table"
            ole.stream = lambda s, k=kinds: b"".join(shape(x) for x in k) + shape(1, 0x8)
            core._look_ole(ole, v)
            self.assertEqual(v.drawings, drawn)

    def test_pdf_rows(self):
        def row(page, num, w, h, obj):
            return (page, num, w, h, obj, "9K")
        rows = [row(1, 0, 600, 400, "a"), row(1, 1, 50, 50, "b"), row(1, 2, 900, 3, "c")]
        rows += [row(i, 9, 300, 200, "logo") for i in range(1, 5)]
        self.assertEqual([r[4] for r in core.pdf_pictures(rows)], ["a"])
        strips = [row(2, i, 900, 8, "s%d" % i) for i in range(40)]      # one picture cut into strips
        self.assertEqual(len(core.pdf_pictures(strips)), 1)


class PackTest(Tmp):
    def build(self):
        fx.xlsx(self.s("plain.xlsx"), english=True)
        pptx(self.s("deck", "pic.pptx"), blip(1), [fx.png(400, 300)])
        with open(self.s("old.msg"), "wb") as f:
            f.write(b"mail")
        with open(self.s("bad.docx"), "wb") as f:
            f.write(b"broken")
        with open(self.s("deck", "x.7z"), "wb") as f:
            f.write(b"7z")

    def test_batch(self):
        self.build()
        p = self.batch("--merge", "--merge-name", "kb")
        z, = self.zips()
        self.assertRegex(os.path.basename(z), r"^kb_sources_\d{8}-\d{4}\.zip$")
        self.assertIn(os.path.basename(z), p.stdout)
        self.assertEqual((self.stat(p, "sources"), self.stat(p, "sources_failed")), (4, 0))
        rows = {r["Source path"].replace("\\", "/"): r for r in self.rows(z)}
        self.assertEqual({k: r["Code"] for k, r in rows.items()},
                         {"bad.docx": "failed", "deck/pic.pptx": "pictures", "deck/x.7z": "format", "old.msg": "format"})
        pic = rows["deck/pic.pptx"]
        self.assertEqual((pic["Markdown file"], pic["Document in it"], pic["Pictures"], pic["File in the zip"]),
                         ("kb.md", "pic", "1", "sources/deck/pic.pptx"))
        self.assertEqual(rows["bad.docx"]["Markdown file"], "")
        with zipfile.ZipFile(z) as zf, open(self.s("deck", "pic.pptx"), "rb") as f:
            self.assertEqual(zf.read("sources/deck/pic.pptx"), f.read())
            self.assertEqual(len(zf.namelist()), 5)
        with open(os.path.join(self.out, "_batch-report.txt"), encoding="utf-8") as f:
            self.assertIn("Source files collected", f.read())
        self.assertFalse([n for n in os.listdir(self.out) if n.endswith(".part") or n == core.SRC_PENDING])

    def test_switched_off_nothing_to_keep_and_library_use(self):
        fx.xlsx(self.s("plain.xlsx"), english=True)
        p = self.batch()
        self.assertEqual((self.zips(), self.stat(p, "sources")), ([], 0))
        self.build()
        self.batch("--no-sources", out=self.p("o2"))
        self.assertEqual(self.zips(self.p("o2")), [])
        args = core.build_parser().parse_args(["--batch", self.src, "-o", self.p("o3"), "--no-images"])
        with mock.patch("sys.stdout", io.StringIO()):
            core.run_batch(args, writer=lambda entries, md_dir, ts, root, name: (None, {}, None))
        self.assertEqual(self.zips(self.p("o3")), [])

    def test_chinese(self):
        pptx(self.s("图.pptx"), blip(1), [fx.png(400, 300)])
        self.batch("--lang", "zh")
        z, = self.zips()
        self.assertIn("_原文件_", z)
        r, = self.rows(z, "清单.csv")
        self.assertEqual((r["包内文件"], r["对应md"], r["原因代码"]), ("原文件/图.pptx", "图.md", "pictures"))

    def test_archive_members(self):
        inner = self.p("m.pptx")
        pptx(inner, blip(1), [fx.png(400, 300)])
        with open(inner, "rb") as f:
            deck = f.read()
        with zipfile.ZipFile(self.s("a.zip"), "w") as z:
            z.writestr("x/deck.pptx", deck)
            z.writestr("x/mail.msg", b"m")
            z.writestr("n.7z", b"7")
        with zipfile.ZipFile(self.s("b.zip"), "w") as z:
            z.writestr("deck2.pptx", deck + b"")
            z.writestr("locked.docx", b"x")
        with open(self.s("b.zip"), "rb") as f:
            raw = f.read()
        i = raw.rfind(b"PK\x01\x02")       # locked.docx: mark it encrypted
        with open(self.s("b.zip"), "wb") as f:
            f.write(raw[:i + 8] + b"\x01" + raw[i + 9:])
        with open(self.s("c.zip"), "wb") as f:
            f.write(b"not a zip")
        self.batch("--no-dedup")
        z, = self.zips()
        rows = {r["Source path"]: r["File in the zip"] for r in self.rows(z)}
        self.assertEqual(rows, {
            "a.zip/x/deck.pptx": "sources/a.zip/x/deck.pptx", "a.zip/x/mail.msg": "sources/a.zip/x/mail.msg",
            "a.zip/n.7z": "sources/a.zip/n.7z",
            # a member that cannot be opened: the archive as a whole, once, for its other members too
            "b.zip/deck2.pptx": "sources/b.zip", "b.zip/locked.docx": "sources/b.zip", "c.zip": "sources/c.zip"})
        with zipfile.ZipFile(z) as zf:
            self.assertEqual(len(zf.namelist()), 6)

    def test_duplicates(self):
        a, b = fx.png(400, 300, 1), fx.png(400, 300, 2)
        pptx(self.s("1.pptx"), blip(1), [a])
        shutil.copy(self.s("1.pptx"), self.s("2.pptx"))                 # same bytes
        pptx(self.s("3.pptx"), blip(1) + "<p:x/>", [a])                 # same text and picture
        pptx(self.s("4.pptx"), blip(1), [b])                            # same text, another picture
        self.batch("--merge", "--merge-name", "kb")
        z, = self.zips()
        rows = self.rows(z)
        self.assertEqual(len(rows), 2)
        kept, other = ("1.pptx", "4.pptx")
        got = {r["Source path"]: r for r in rows}
        self.assertIn(other, got)
        self.assertTrue(got[other]["Note"] or [r for r in rows if r["Note"]])
        self.assertEqual({r["Document in it"] for r in rows}, {rows[0]["Document in it"]})
        self.assertIn(kept[0], "".join(got))

    def test_attachments(self):
        pic = self.p("pic.pptx")
        pptx(pic, blip(1), [fx.png(400, 300)])
        with open(pic, "rb") as f:
            deck = f.read()
        fx.mail_with(self.s("deck.eml"), "One", "Hello", [("deck.pptx", deck)])
        fx.mail_with(self.s("odd.eml"), "Two", "Hello again", [("data.bin", b"123")])
        fx.mail_with(self.s("signed.eml"), "Three", "Third", [("smime.p7s", b"123")])
        self.batch()
        z, = self.zips()
        self.assertEqual({r["Source path"]: r["Code"] for r in self.rows(z)},
                         {"deck.eml": "pictures", "odd.eml": "attachment"})
        self.batch("--no-inline", out=self.p("o2"))
        z, = self.zips(self.p("o2"))
        self.assertEqual({r["Source path"]: r["Code"] for r in self.rows(z)},
                         {"deck.eml": "attachment", "odd.eml": "attachment"})

    def test_split(self):
        for i in range(5):
            pptx(self.s("d%d.pptx" % i), blip(1), [fx.png(300, 200, i)], text="Text %d" % i)
        size = max(os.path.getsize(self.s("d%d.pptx" % i)) for i in range(5))
        args = core.build_parser().parse_args(["--batch", self.src, "-o", self.out, "--merge", "--merge-name", "kb"])
        with mock.patch.object(core, "SRC_ZIP_MAX", size * 2 + 20), mock.patch("sys.stdout", io.StringIO()):
            self.assertEqual(core.run_batch(args), 0)
        zips = self.zips()
        self.assertEqual([re.sub(r"\d{8}-\d{4}", "T", os.path.basename(z)) for z in zips],
                         ["kb_sources_T-01.zip", "kb_sources_T-02.zip", "kb_sources_T-03.zip"])
        self.assertEqual([len(self.rows(z)) for z in zips], [2, 2, 1])

    def test_failure_keeps_the_conversion_and_is_made_up_for(self):
        self.build()
        args = core.build_parser().parse_args(["--batch", self.src, "-o", self.out, "--no-images"])
        buf = io.StringIO()
        with mock.patch.object(core.shutil, "disk_usage", return_value=mock.Mock(free=10)), \
                mock.patch("sys.stdout", buf):
            self.assertEqual(core.run_batch(args), 0)
        self.assertIn("STAT\tsources_failed\t1", buf.getvalue())
        self.assertIn("not enough disk space", buf.getvalue())
        self.assertTrue(os.path.isfile(os.path.join(self.out, "pic.md")))
        self.assertEqual(self.zips(), [])
        p = self.batch()                    # everything converted already; the files are packed now
        self.assertEqual(self.stat(p, "kept"), 2)
        z, = self.zips()
        self.assertIn("deck/pic.pptx", {r["Source path"].replace("\\", "/") for r in self.rows(z)})
        self.assertFalse(os.path.exists(os.path.join(self.out, core.SRC_PENDING)))
        self.batch()                        # the unreadable ones fail again, the packed ones are left out
        self.assertNotIn("pic.pptx", str(self.rows(self.zips()[-1])))

    def test_cancelled_run(self):
        for i in range(3):
            pptx(self.s("d%d.pptx" % i), blip(1), [fx.png(300, 200, i)], text="Text %d" % i)
        real, seen = core.process_one, []

        def stop(src, *a, **k):
            if len(seen) == 2:
                raise KeyboardInterrupt
            seen.append(src)
            return real(src, *a, **k)
        args = core.build_parser().parse_args(["--batch", self.src, "-o", self.out, "--no-images"])
        with mock.patch.object(core, "process_one", stop), mock.patch("sys.stdout", io.StringIO()):
            self.assertRaises(KeyboardInterrupt, core.run_batch, args)
        self.assertEqual(self.zips(), [])
        with open(os.path.join(self.out, core.SRC_PENDING), "a", encoding="utf-8") as f:
            f.write('{"rel": "cut o')       # a line the interruption cut off
        self.batch()
        z, = self.zips()
        self.assertEqual([r["Markdown file"] for r in self.rows(z)], ["d2.md", "d0.md", "d1.md"])

    def test_source_gone(self):
        pptx(self.s("a.pptx"), blip(1), [fx.png(300, 200)])
        row = {"rel": "gone.pptx", "md": "gone.md", "title": "gone", "why": [["pictures", 1]], "mtime": "", "note": "",
               "item": {"path": self.p("gone.pptx"), "arc": None, "outer": "gone.pptx"}}
        os.makedirs(self.out)
        with open(os.path.join(self.out, core.SRC_PENDING), "w", encoding="utf-8") as f:
            f.write(json.dumps(row) + "\n")
        p = self.batch()
        self.assertIn("could not be read: 1", p.stdout)
        self.assertEqual(len(self.rows(self.zips()[0])), 1)

    def test_same_minute_and_names(self):
        used = set()
        names = [core._src_arc_name(r, used) for r in ("a/b.docx", "A/B.docx", "a:c?.docx", "../x.docx", "p.zip/q.docx", "p.zip")]
        self.assertEqual(names, ["sources/a/b.docx", "sources/A/B_2.docx", "sources/a_c_.docx", "sources/x.docx",
                                 "sources/p.zip/q.docx", "sources/p_2.zip"])
        pptx(self.s("a.pptx"), blip(1), [fx.png(300, 200)])
        self.batch("--force")
        self.batch("--force")
        self.assertEqual(len(self.zips()), 2)

    @unittest.skipUnless(HAS_PDF, "poppler not installed")
    def test_pdf(self):
        lines = ["Project Atlas notes, long enough to be a text page", "with a second line of text"]
        fx.pdf(self.s("text.pdf"), lines)
        picture_pdf(self.s("figure.pdf"), 400, 300, lines + ["figure"])
        picture_pdf(self.s("icon.pdf"), 40, 30, lines + ["icon"])
        picture_pdf(self.s("scan1.pdf"), 500, 700)
        picture_pdf(self.s("scan2.pdf"), 500, 701)
        p = self.batch("--merge", "--merge-name", "kb")
        self.assertEqual(self.stat(p, "images"), 3)         # counted though not exported
        self.assertEqual(self.stat(p, "dup"), 0)            # two scans have no text to compare
        self.assertEqual({r["Source path"]: r["Code"] for r in self.rows(self.zips()[0])},
                         {"figure.pdf": "pictures", "scan1.pdf": "pictures;scan", "scan2.pdf": "pictures;scan"})
        with mock.patch.object(core, "have", lambda c: c != "pdfimages"):
            v = core.Visuals()
            core.look_file(self.s("text.pdf"), ".pdf", v)
        self.assertTrue(v.unknown)

    def test_long_sheet(self):
        fx._zip(self.s("long.xlsx"), {})
        with open(self.s("long.xlsx"), "wb") as f:
            f.write(fx.xlsx_bytes({"S": [["r%d" % i, "v"] for i in range(2100)]}, dates=False))
        self.batch()
        self.assertEqual(self.rows(self.zips()[0])[0]["Code"], "cut")


class FilesTest(Tmp):
    def test_named_files(self):
        for d in ("a", "b"):
            pptx(self.p("src", d + ".tmp"), "")
            pptx(self.s(d, "deck.pptx"), blip(1), [fx.png(300, 200, ord(d))], text="Text " + d)
        with open(self.s("m.msg"), "wb") as f:
            f.write(b"mail")
        lst = self.p("list.txt")
        with open(lst, "w", encoding="utf-8") as f:
            f.write("\n".join([self.s("a", "deck.pptx"), self.s("b", "deck.pptx"), self.s("m.msg")]) + "\n")
        p = run(CORE, "--files", lst, "-o", self.out, "--no-images", "--merge", "--merge-name", "kb")
        self.assertEqual(p.returncode, 0, p.stderr)
        rows = {r["Source path"]: (r["Markdown file"], r["Document in it"]) for r in self.rows(self.zips()[0])}
        self.assertEqual(rows, {"a/deck.pptx": ("kb.md", "deck"), "b/deck.pptx": ("kb.md", "deck_2"), "m.msg": ("", "")})
        # only files that cannot be converted: they are packed all the same
        p = run(CORE, self.s("m.msg"), "-o", self.p("o2"))
        self.assertEqual(p.returncode, 2)
        self.assertEqual(len(self.zips(self.p("o2"))), 1)


class IncrementalTest(Tmp):
    def inc(self, *extra, **k):
        p = run(INC, "-s", self.src, "-o", self.out, *extra, **k)
        self.assertEqual(p.returncode, 0, p.stdout + p.stderr)
        return p

    def log(self):
        with open(os.path.join(self.out, "_watch.log"), encoding="utf-8") as f:
            return f.read()

    def test_flow(self):
        pptx(self.s("a.pptx"), blip(1), [fx.png(300, 200)])
        with open(self.s("bad.docx"), "wb") as f:
            f.write(b"broken")
        p = self.inc("-t", "2000-01-01")
        self.assertIn("source files", p.stdout)
        z, = self.zips()
        self.assertRegex(os.path.basename(z), r"^src_\d{8}_incremental_sources_\d{8}-\d{4}\.zip$")
        self.assertEqual({r["Source path"] for r in self.rows(z)}, {"a.pptx", "bad.docx"})
        self.assertRegex(self.rows(z)[0]["Markdown file"], r"^src_\d{8}_incremental\.md$")
        self.inc()                              # bad.docx is tried again, but it was packed
        self.assertEqual(len(self.zips()), 1)
        os.makedirs(self.s("moved"), exist_ok=True)
        os.replace(self.s("a.pptx"), self.s("moved", "a.pptx"))
        self.inc()                              # moved, text and file known
        self.assertEqual(len(self.zips()), 1)

    def test_only_an_unreadable_format(self):
        fx.docx(self.s("a.docx"), english=True)
        self.inc("-t", "2000-01-01", "-S")
        self.assertEqual(self.zips(), [])
        with open(self.s("late.msg"), "wb") as f:
            f.write(b"mail")
        p = self.inc()
        z, = self.zips()
        self.assertEqual([r["Source path"] for r in self.rows(z)], ["late.msg"])
        self.assertIn(os.path.basename(z), p.stdout)
        self.assertIn(os.path.basename(z), self.log())
        self.assertEqual(self.inc().stdout, "")     # quiet again
        self.assertEqual(len(self.zips()), 1)

    def test_left_over_files_are_packed_with_nothing_new(self):
        pptx(self.s("a.pptx"), blip(1), [fx.png(300, 200)])
        self.inc("-t", "2000-01-01", "--no-sources")
        row = {"rel": "a.pptx", "md": "kb.md", "title": "a", "why": [["pictures", 1]], "mtime": "", "note": "",
               "item": {"path": self.s("a.pptx"), "arc": None, "outer": "a.pptx"}}
        with open(os.path.join(self.out, core.SRC_PENDING), "w", encoding="utf-8") as f:
            f.write(json.dumps(row) + "\n")
        self.inc()
        self.assertEqual(self.rows(self.zips()[0])[0]["Markdown file"], "kb.md")


if __name__ == "__main__":
    unittest.main()
