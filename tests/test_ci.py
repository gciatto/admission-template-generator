import tempfile
import tomllib
import unittest
from pathlib import Path

import yaml

from tools.generate import ROOT


class ReleaseTests(unittest.TestCase):
    def test_downloaded_examples_are_selected_as_release_assets(self):
        workflow = yaml.load(
            (ROOT / ".github/workflows/check.yml").read_text(), Loader=yaml.BaseLoader
        )
        config = tomllib.loads((ROOT / "pyproject.toml").read_text())
        artifacts = {
            "applicant-templates": ["programme.xlsx", "programme.ods"],
            "applicant-examples": ["example-one.xlsx", "example-two.xlsx", "validation.yml"],
        }
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for step in workflow["jobs"]["release"]["steps"]:
                if step.get("uses", "").startswith("actions/download-artifact@"):
                    destination = root / step["with"]["path"]
                    destination.mkdir(parents=True, exist_ok=True)
                    for filename in artifacts[step["with"]["name"]]:
                        (destination / filename).touch()
            assets = {
                path.name
                for pattern in config["tool"]["semantic_release"]["publish"]["dist_glob_patterns"]
                for path in root.glob(pattern)
            }
        self.assertEqual(
            assets, {"programme.xlsx", "programme.ods", "example-one.xlsx", "example-two.xlsx"}
        )


if __name__ == "__main__":
    unittest.main()
