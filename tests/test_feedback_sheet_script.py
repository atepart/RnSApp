"""The Google Apps Script of the feedback sheet (tools/feedback_sheet/Code.gs), run in
Node against an imitation of the Google services: tests/feedback_sheet_harness.js.
"""

import shutil
import subprocess
import unittest
from pathlib import Path

HARNESS = Path(__file__).with_name("feedback_sheet_harness.js")
NODE = shutil.which("node")


@unittest.skipUnless(NODE, "Node.js is needed to run the Apps Script")
class FeedbackSheetScriptTests(unittest.TestCase):
    def test_script_scenarios(self) -> None:
        command = [NODE, str(HARNESS)]
        result = subprocess.run(command, capture_output=True, text=True, timeout=60)
        assert result.returncode == 0, result.stdout + result.stderr
        assert " 0 failed" in result.stdout


if __name__ == "__main__":
    unittest.main()
