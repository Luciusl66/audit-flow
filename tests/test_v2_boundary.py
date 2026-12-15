from contextlib import redirect_stderr, redirect_stdout
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from core.schema import AuditError
from core.v2.boundary import entries, inspect_xlsx, local, protected_root, read_json
from run import load_adapter, main


class BoundaryTests(TestCase):
    def test_raw_and_dynamic_import_denied(self):
        output = StringIO()
        with redirect_stdout(output), redirect_stderr(output):
            self.assertEqual(main(["profile", "--input", "data/raw/SECRET.csv"]), 2)
            self.assertEqual(main(["--adapter", "demo_kingdee", "--tb", "data/raw/SECRET.xlsx",
                                   "--gl", "data/mock/demo_gl.csv"]), 2)
        self.assertNotIn("SECRET", output.getvalue())
        with self.assertRaises(AuditError):
            load_adapter("base_adapter")

    def test_protected_entry_denied_before_file_access(self):
        with patch("sys.platform", "win32"), patch.object(Path, "open") as opened:
            with self.assertRaises(AuditError):
                protected_root()
            opened.assert_not_called()

    def test_escape_and_hardlink(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            for name in ("../raw", "a/../../raw", "C:foo", "//host/share", r"..\foo", "a:stream", "/tmp"):
                with self.subTest(name=name), self.assertRaises(AuditError):
                    local(root, name)
            (root / "a").write_text('{"x":0,"x":1}')
            with self.assertRaises(AuditError):
                read_json(root / "a")
            (root / "b").hardlink_to(root / "a")
            with self.assertRaises(AuditError):
                local(root, "b")

    def test_hostile_archives(self):
        for name in ("../unsafe", "xl/vbaProject.bin", "xl/connections.xml", "xl/externalLinks/a",
                     "xl/embeddings/x", "_rels/.rels"):
            buf = BytesIO()
            with ZipFile(buf, "w") as archive:
                archive.writestr(name, '<Relationships><r TargetMode="External"/></Relationships>')
            with self.subTest(name=name), self.assertRaises(AuditError):
                inspect_xlsx(buf)
        buf = BytesIO()
        with ZipFile(buf, "w", compression=8) as archive:
            archive.writestr("a.xlsx", "X" * 1000000)
        with ZipFile(buf) as archive, self.assertRaises(AuditError):
            list(entries(archive))
