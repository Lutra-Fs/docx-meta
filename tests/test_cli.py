import json
import os
import subprocess
import sys
import unittest
import zipfile
from pathlib import Path

CLI = Path(__file__).resolve().parents[1] / "docx_meta.py"
sys.path.insert(0, str(CLI.parent))

# 2024-06-01T00:00:00Z, a fixed moment well in the past.
OLD_NS = 1_717_200_000_000_000_000

CORE = (
    '<cp:coreProperties xmlns:cp="cp" xmlns:dc="dc" xmlns:dcterms="dt">'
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
            import docx_meta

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


if __name__ == "__main__":
    unittest.main()
