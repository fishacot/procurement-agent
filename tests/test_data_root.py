import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class DataRootConfigurationTests(unittest.TestCase):
    def test_run_dotenv_is_loaded_before_data_root_is_resolved(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "separate procurement data"
            env_file = Path(directory) / ".env"
            env_file.write_text(f"PROCUREMENT_DATA_ROOT={root}\n", encoding="utf-8")
            code = (
                "import sys; from app.env_loader import load_dotenv; "
                "load_dotenv(sys.argv[1], override=True); "
                "from app.config import DATA_ROOT; "
                "from agent.storage import DATA_ROOT as PROC_ROOT; "
                "from app.operator.settings import INBOX_ROOT; "
                "from app.operator.quality_review import REVIEW_DIR; "
                "print(DATA_ROOT); print(PROC_ROOT); print(INBOX_ROOT); print(REVIEW_DIR)"
            )
            result = subprocess.run(
                [sys.executable, "-c", code, str(env_file)],
                cwd=ROOT,
                env={**os.environ, "PROCUREMENT_DATA_ROOT": ""},
                check=True,
                capture_output=True,
                text=True,
            )
        paths = [Path(line) for line in result.stdout.splitlines()]
        self.assertEqual(paths, [root.resolve(), root.resolve() / "proc", root.resolve() / "inbox", root.resolve() / "reviews"])


if __name__ == "__main__":
    unittest.main()
