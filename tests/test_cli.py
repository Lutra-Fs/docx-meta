import json
import os
import shutil
import subprocess
import sys
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree

CLI = Path(__file__).resolve().parents[1] / "docx_meta.py"
sys.path.insert(0, str(CLI.parent))

import docx_meta  # noqa: E402

# 2024-06-01T00:00:00Z, a fixed moment well in the past.
OLD_NS = 1_717_200_000_000_000_000

NS = {"cp": "cp", "dc": "dc", "dcterms": "dt", "xsi": "xsi"}
CORE = (
    '<cp:coreProperties xmlns:cp="cp" xmlns:dc="dc" xmlns:dcterms="dt" xmlns:xsi="xsi">'
    "<cp:revision>3</cp:revision><dc:title>Old</dc:title>"
    '<dcterms:created xsi:type="dcterms:W3CDTF">2024-01-01T10:00:00Z</dcterms:created>'
    '<dcterms:modified xsi:type="dcterms:W3CDTF">2024-06-01T10:00:00Z</dcterms:modified>'
    "</cp:coreProperties>"
)
APP = (
    '<Properties xmlns="x"><Application>Microsoft Office Word</Application>'
    "<TotalTime>5</TotalTime></Properties>"
)


def run(*args):
    return subprocess.run(
        [sys.executable, str(CLI), *args], capture_output=True, text=True
    )


def core_xml(path):
    with zipfile.ZipFile(path) as zf:
        return zf.read("docProps/core.xml").decode("utf-8")


class TestXmlHelpers(unittest.TestCase):
    def test_set_tag_escapes_text(self):
        self.assertEqual(
            docx_meta.set_tag("<r><t>old</t></r>", "t", "a & b <c>"),
            "<r><t>a &amp; b &lt;c&gt;</t></r>",
        )

    def test_set_tag_keeps_attributes_on_paired_tag(self):
        self.assertEqual(
            docx_meta.set_tag('<r><t a="1">old</t></r>', "t", "new"), '<r><t a="1">new</t></r>'
        )

    def test_set_tag_turns_self_closing_tag_into_paired_one(self):
        self.assertEqual(docx_meta.set_tag("<r><t/></r>", "t", "x"), "<r><t>x</t></r>")
        self.assertEqual(docx_meta.set_tag('<r><t a="1"/></r>', "t", "x"), '<r><t a="1">x</t></r>')
        self.assertEqual(docx_meta.set_tag('<r><t a="1" /></r>', "t", "x"), '<r><t a="1">x</t></r>')

    def test_set_tag_inserts_absent_tag_after_root(self):
        self.assertEqual(
            docx_meta.set_tag('<cp:coreProperties xmlns:cp="cp"><s/></cp:coreProperties>', "dc:title", "R&D"),
            '<cp:coreProperties xmlns:cp="cp"><dc:title>R&amp;D</dc:title><s/></cp:coreProperties>',
        )

    def test_find_tag_decodes_entities(self):
        self.assertEqual(docx_meta.find_tag("<r><t>a &amp; b &lt;c&gt;</t></r>", "t"), "a & b <c>")
        self.assertIsNone(docx_meta.find_tag("<r><t/></r>", "t"))


class TestCli(unittest.TestCase):
    def setUp(self):
        import tempfile

        self.dir = Path(tempfile.mkdtemp())
        self.doc = self.dir / "t.docx"
        with zipfile.ZipFile(self.doc, "w") as z:
            z.writestr("[Content_Types].xml", "ct")
            z.writestr("docProps/core.xml", CORE)
            z.writestr("docProps/app.xml", APP)
            z.writestr("word/document.xml", "doc")

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_doctor(self):
        r = run("doctor", "--json")
        self.assertEqual(r.returncode, 0)
        self.assertTrue(json.loads(r.stdout)["ok"])

    def test_show_json(self):
        r = run("show", str(self.doc), "--json")
        meta = json.loads(r.stdout)
        self.assertEqual(meta["revision"], "3")
        self.assertEqual(meta["total_time_min"], "5")

    def test_set_revision_and_time(self):
        r = run("set", str(self.doc), "--revision", "42", "--total-time", "180")
        self.assertEqual(r.returncode, 0, r.stderr)
        meta = json.loads(run("show", str(self.doc), "--json").stdout)
        self.assertEqual(meta["revision"], "42")
        self.assertEqual(meta["total_time_min"], "180")

    def test_set_missing_tag_creates_it(self):
        r = run("set", str(self.doc), "--author", "Alice")
        self.assertEqual(r.returncode, 0, r.stderr)
        meta = json.loads(run("show", str(self.doc), "--json").stdout)
        self.assertEqual(meta["author"], "Alice")

    def test_dry_run_writes_nothing(self):
        before = self.doc.read_bytes()
        r = run("set", str(self.doc), "--revision", "9", "--dry-run")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(self.doc.read_bytes(), before)

    def test_output_new_file(self):
        out = self.dir / "out.docx"
        r = run("set", str(self.doc), "--title", "New", "--output", str(out))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(out.exists())
        meta = json.loads(run("show", str(out), "--json").stdout)
        self.assertEqual(meta["title"], "New")

    def test_error_not_docx(self):
        bad = self.dir / "bad.docx"
        bad.write_text("nope")
        r = run("show", str(bad), "--json")
        self.assertEqual(r.returncode, 1)
        self.assertFalse(json.loads(r.stderr)["ok"])

    def test_raw(self):
        r = run("raw", str(self.doc), "docProps/app.xml")
        self.assertIn("TotalTime", r.stdout)

    def test_backup(self):
        r = run("set", str(self.doc), "--revision", "7", "--backup")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(Path(str(self.doc) + ".bak").exists())

    def test_set_in_place_keeps_inode_and_fs_times(self):
        os.utime(self.doc, ns=(OLD_NS - 3_600_000_000_000, OLD_NS))
        birth = None
        if sys.platform == "darwin":
            birth = OLD_NS - 86_400_000_000_000
            docx_meta._set_birthtime(self.doc, birth)
            self.assertLess(abs(self.doc.stat().st_birthtime * 1e9 - birth), 10_000, "birth time setup failed")
        ino = self.doc.stat().st_ino
        r = run("set", str(self.doc), "--revision", "11", "--total-time", "7")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["fs_times"], "preserved")
        after = self.doc.stat()
        self.assertEqual(after.st_ino, ino, "an in-place edit must keep the inode")
        self.assertEqual(after.st_mtime_ns, OLD_NS)
        self.assertEqual(after.st_atime_ns, OLD_NS - 3_600_000_000_000)
        if birth is not None:
            self.assertLess(abs(after.st_birthtime * 1e9 - birth), 10_000)
        with zipfile.ZipFile(self.doc) as zf:
            self.assertIsNone(zf.testzip())
            self.assertEqual(zf.namelist().count("docProps/core.xml"), 1, "no duplicate entries")
            self.assertEqual(zf.read("word/document.xml"), b"doc", "untouched parts stay as they were")
        self.assertFalse((self.dir / "t.docx.tmp").exists(), "no temp file left behind")

    def test_set_readonly_file_is_left_untouched(self):
        before = self.doc.read_bytes()
        os.chmod(self.doc, 0o444)
        try:
            r = run("set", str(self.doc), "--revision", "12")
        finally:
            os.chmod(self.doc, 0o644)
        self.assertNotEqual(r.returncode, 0)
        self.assertFalse(json.loads(r.stderr)["ok"])
        self.assertEqual(self.doc.read_bytes(), before)
        self.assertFalse((self.dir / "t.docx.tmp").exists())

    def test_output_new_file_gets_fresh_times(self):
        os.utime(self.doc, ns=(OLD_NS, OLD_NS))
        out = self.dir / "fresh.docx"
        r = run("set", str(self.doc), "--revision", "5", "--output", str(out))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["fs_times"], "fresh")
        self.assertNotEqual(out.stat().st_mtime_ns, OLD_NS)
        self.assertNotEqual(out.stat().st_ino, self.doc.stat().st_ino)

    def test_top_level_json_flag(self):
        r = run("--json", "show", str(self.doc))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(json.loads(r.stdout)["revision"], "3")
        r = run("--json", "parts", str(self.doc))
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertIn("docProps/core.xml", json.loads(r.stdout)["parts"])
        r = run("--json", "doctor")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertTrue(json.loads(r.stdout)["ok"])

    def test_set_missing_total_time_creates_it(self):
        doc_no_tt = self.dir / "no_tt.docx"
        app_no_tt = '<Properties xmlns="x"><Application>Microsoft Office Word</Application></Properties>'
        with zipfile.ZipFile(doc_no_tt, "w") as z:
            z.writestr("[Content_Types].xml", "ct")
            z.writestr("docProps/core.xml", CORE)
            z.writestr("docProps/app.xml", app_no_tt)
            z.writestr("word/document.xml", "doc")
        r = run("set", str(doc_no_tt), "--total-time", "45")
        self.assertEqual(r.returncode, 0, r.stderr)
        meta = json.loads(run("show", str(doc_no_tt), "--json").stdout)
        self.assertEqual(meta["total_time_min"], "45")

    def test_set_special_characters_round_trip(self):
        title, author = "Q&A <draft> & R&D", "Tom & Jerry"
        r = run("set", str(self.doc), "--title", title, "--author", author, "--modified", "2025-01-01T00:00:00Z")
        self.assertEqual(r.returncode, 0, r.stderr)
        root = ElementTree.fromstring(core_xml(self.doc))
        self.assertEqual(root.find("dc:title", NS).text, title)
        self.assertEqual(root.find("dc:creator", NS).text, author)
        modified = root.find("dcterms:modified", NS)
        self.assertEqual(modified.text, "2025-01-01T00:00:00Z")
        self.assertEqual(modified.get("{xsi}type"), "dcterms:W3CDTF", "a paired tag keeps its attributes")
        meta = json.loads(run("show", str(self.doc), "--json").stdout)
        self.assertEqual((meta["title"], meta["author"]), (title, author))

    def test_set_replaces_self_closing_tags_in_place(self):
        doc = self.dir / "empty.docx"
        core = (
            '<cp:coreProperties xmlns:cp="cp" xmlns:dc="dc" xmlns:dcterms="dt" xmlns:xsi="xsi">'
            '<dc:title/><dc:creator xsi:type="x"/><cp:revision>1</cp:revision></cp:coreProperties>'
        )
        with zipfile.ZipFile(doc, "w") as z:
            z.writestr("[Content_Types].xml", "ct")
            z.writestr("docProps/core.xml", core)
            z.writestr("docProps/app.xml", APP)
        r = run("set", str(doc), "--title", "New", "--author", "Ann")
        self.assertEqual(r.returncode, 0, r.stderr)
        xml = core_xml(doc)
        root = ElementTree.fromstring(xml)
        self.assertEqual([e.text for e in root.findall("dc:title", NS)], ["New"], "exactly one dc:title")
        self.assertEqual([e.text for e in root.findall("dc:creator", NS)], ["Ann"], "exactly one dc:creator")
        self.assertEqual(root.find("dc:creator", NS).get("{xsi}type"), "x", "attributes before /> are kept")
        self.assertEqual((xml.count("<dc:title"), xml.count("<dc:creator")), (1, 1), "no duplicate tags")
        meta = json.loads(run("show", str(doc), "--json").stdout)
        self.assertEqual((meta["title"], meta["author"]), ("New", "Ann"))

    def test_invalid_counts_are_rejected_without_touching_the_file(self):
        before = self.doc.read_bytes()
        for value in ("abc", "-1", "1.5", ""):
            r = run("set", str(self.doc), "--revision", value)
            self.assertEqual(r.returncode, 2, value)
            self.assertIn("argument --revision", r.stderr)
            self.assertEqual(r.stdout, "")
            r = run("set", str(self.doc), "--revision", value, "--json")
            self.assertEqual(r.returncode, 2, value)
            self.assertFalse(json.loads(r.stderr)["ok"])
            self.assertEqual(self.doc.read_bytes(), before)
        r = run("--json", "set", str(self.doc), "--total-time", "-5")
        self.assertEqual(r.returncode, 2)
        self.assertFalse(json.loads(r.stderr)["ok"])
        self.assertEqual(self.doc.read_bytes(), before)
        self.assertFalse((self.dir / "t.docx.tmp").exists())

    def test_zero_is_a_valid_count(self):
        r = run("set", str(self.doc), "--revision", "0", "--total-time", "0")
        self.assertEqual(r.returncode, 0, r.stderr)
        meta = json.loads(run("show", str(self.doc), "--json").stdout)
        self.assertEqual((meta["revision"], meta["total_time_min"]), ("0", "0"))

    def test_raw_json(self):
        for argv in (
            ["raw", str(self.doc), "docProps/app.xml", "--json"],
            ["--json", "raw", str(self.doc), "docProps/app.xml"],
        ):
            r = run(*argv)
            self.assertEqual(r.returncode, 0, r.stderr)
            out = json.loads(r.stdout)
            self.assertTrue(out["ok"])
            self.assertEqual(out["part"], "docProps/app.xml")
            self.assertEqual(out["content"], APP, "content is the part verbatim")
        r = run("raw", str(self.doc), "nope.xml", "--json")
        self.assertEqual(r.returncode, 1)
        self.assertFalse(json.loads(r.stderr)["ok"])
        bad = self.dir / "bad.docx"
        bad.write_text("nope")
        r = run("raw", str(bad), "docProps/app.xml", "--json")
        self.assertEqual(r.returncode, 1)
        self.assertFalse(json.loads(r.stderr)["ok"], "no traceback on a non-zip file")
        r = run("raw", self.dir / "missing.docx", "docProps/app.xml", "--json")
        self.assertEqual(r.returncode, 1)
        self.assertFalse(json.loads(r.stderr)["ok"], "no traceback on a missing file")


if __name__ == "__main__":
    unittest.main()
