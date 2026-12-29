import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "can-ai-do" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import capabilities as c


class Catalog(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.home = Path(directory.name)
        swap = patch.object(c, "HOME", self.home)
        swap.start()
        self.addCleanup(swap.stop)
        self.r = dict(
            c.read(c.ROOT / "reports" / "excel-1.json"),
            task="new-1",
            software="Demo",
            observed="Synthetic only",
        )

    def test_lookup(self):
        self.assertGreaterEqual(len(c.catalog()), 52)
        self.assertEqual(c.search("Excel 报表")[0]["id"], "excel-1")
        self.assertEqual(c.search("7-Zip")[0]["id"], "7zip-zip")
        for name, script in c.WORKFLOWS.items():
            self.assertTrue((SCRIPTS / "workflows" / script).is_file())
            self.assertEqual(
                c.read(c.ROOT / "reports" / (name + ".json"))["task"], name
            )

    def test_local(self):
        path = c.register(self.r)
        self.assertEqual(path, c.register(self.r))
        self.assertEqual(len(c.catalog(True)["new-1"]["reports"]), 1)
        self.assertNotIn("new-1", c.catalog())
        self.assertFalse(c.catalog(True)["new-1"]["workflow"])
        with self.assertRaises(ValueError):
            c.register(dict(self.r, software="Other"))

    def test_invalid(self):
        for changes in (
            dict(task="../bad"),
            dict(status="good"),
            dict(token="private"),
            dict(steps=""),
            dict(tested_at="yesterday"),
        ):
            with self.assertRaises(ValueError):
                c.register(dict(self.r, **changes))
        self.assertFalse((self.home / "reports").exists())

    def test_transfer(self):
        c.register(self.r)

        def cli(home, *args):
            return json.loads(
                subprocess.check_output(
                    [sys.executable, str(SCRIPTS / "capabilities.py"), *args],
                    cwd=self.home,
                    env=dict(os.environ, CAN_AI_DO_HOME=str(home)),
                )
            )

        cli(self.home, "export", "new-1", "share.json")
        other = self.home / "other user"
        cli(other, "learn", "share.json")
        self.assertEqual(
            cli(other, "search", "new-1")[0]["reports"][0]["observed"], "Synthetic only"
        )
        self.assertEqual(cli(other, "search", "new-1", "--public"), [])
