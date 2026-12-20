"""Temporary V1 test workbooks. Never regenerate the signed mock inputs."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from yaml import safe_load

from core.blueprint import BLUEPRINT_PATH
from scripts.generate_demo import DEMO_TEMPLATES, batch_template, template


class SyntheticBlueprintCase(TestCase):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        folder = Path(cls.enterClassContext(TemporaryDirectory())).resolve()
        path = folder / "blueprint.yaml"
        path.write_bytes(BLUEPRINT_PATH.read_bytes())
        papers = safe_load(path.read_text(encoding="utf8"))["workpapers"]
        cls.ar_template = folder / "ar_template.xlsx"
        template(cls.ar_template)
        for code, filename in DEMO_TEMPLATES.items():
            batch_template(folder / filename, papers[code])
        cls.enterClassContext(patch("core.blueprint.BLUEPRINT_PATH", path))
