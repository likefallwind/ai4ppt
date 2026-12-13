import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch as mock_patch

from .build import extract
from .generate import ROOT, prompt_for
from .master import pages_from
from .repair import patch
from .review import inspect
from .suite import run


class LabTests(unittest.TestCase):
    def test_languages(self):
        self.assertEqual(
            extract("```python\nimport pptx\n```", "auto"), ("py", "import pptx\n")
        )
        self.assertEqual(extract("import P from 'pptxgenjs'", "auto")[0], "mjs")
        with self.assertRaises(ValueError):
            extract("not a program", "auto")

    def test_repair(self):
        self.assertEqual(patch("aaa", '[{"old":"a","new":"b"}]'), "bbb")
        with self.assertRaises(ValueError):
            patch("aaa", '[{"old":"c","new":"b"}]')

    def test_master_pages(self):
        page = "<svg><text>中文</text></svg><notes>备注</notes>"
        self.assertEqual(pages_from(page, 1)[0][1], "备注")
        for bad in [
            page + page,
            page.replace("备注", ""),
            page.replace("中文", '<image href="file:///invalid"/>'),
        ]:
            with self.assertRaises(ValueError):
                pages_from(bad, 1)

    def test_dry_run(self):
        config = json.loads((ROOT / "lab/p0.json").read_text())
        with TemporaryDirectory() as d, mock_patch("lab.suite.subprocess.run") as cmd:
            output = Path(d) / "new"
            run(config, output, False, ["free"])
            cmd.assert_not_called()
            self.assertFalse(output.exists())

    def test_samples(self):
        gallery = ROOT / "runs/gallery.json"
        for case in json.loads(gallery.read_text())["cases"]:
            dest = gallery.parent / case["path"]
            run_meta = json.loads((dest.parent / "run.json").read_text())
            expected = json.loads((dest / "review.json").read_text())
            with self.subTest(case=case["path"]):
                deck = inspect(dest / "deck.pptx")
                self.assertEqual(deck["pages"], expected["pages"])
                self.assertEqual(len(deck["pages"]), run_meta["pages"])
                self.assertTrue(all(p["notes"].strip() for p in deck["pages"]))
                self.assertGreaterEqual(len(deck["workbooks"]), 1)
                self.assertGreaterEqual(deck["pages"][2]["tbl"], 1)
                self.assertEqual(deck["pages"][7]["chart"], 1)
                self.assertEqual(len(list(dest.glob("*.jpg"))), len(deck["pages"]))

    @unittest.skipUnless(
        (ROOT / ".upstream/skills/skills/pptx/SKILL.md").exists(), "requires upstream"
    )
    def test_recorded_prompts(self):
        for manifest in (ROOT / "runs").glob("*/run.json"):
            meta = json.loads(manifest.read_text())
            prompt = prompt_for(
                meta["config"],
                (manifest.parent / "lesson.md").read_text(),
                meta["pages"],
            )
            request = json.loads((manifest.parent / "01/request.json").read_text())
            self.assertEqual(request["messages"][0]["content"], prompt)
