import io
from contextlib import redirect_stdout
from pathlib import Path
import runpy
import sys
import unittest
from unittest.mock import Mock, patch


SCRIPT = Path(__file__).resolve().parents[1] / "change_pptslide_with_gest.py"


class SelfTestCLI(unittest.TestCase):
    def invoke(self, platform, modules):
        output = io.StringIO()
        with patch.dict(sys.modules, modules), patch.object(sys, "platform", platform), \
                patch.object(sys, "argv", [str(SCRIPT), "--self-test"]), redirect_stdout(output):
            with self.assertRaises(SystemExit) as exit_info:
                runpy.run_path(str(SCRIPT), run_name="__main__")
        return exit_info.exception.code, output.getvalue().splitlines()

    def test_all_pass(self):
        cv2, com = Mock(), Mock()
        camera = cv2.VideoCapture.return_value
        camera.read.return_value = (True, object())
        code, lines = self.invoke("win32", {"cv2": cv2, "mediapipe": Mock(),
                                          "win32com": com, "win32com.client": com.client})
        self.assertEqual(code, 0)
        self.assertEqual(len(lines), 4)
        self.assertTrue(all(line.startswith("PASS:") for line in lines))
        camera.release.assert_called_once_with()
        com.client.GetActiveObject.assert_called_once_with("PowerPoint.Application")

    def test_missing_dependencies(self):
        code, lines = self.invoke("linux", {"cv2": None, "mediapipe": None})
        self.assertNotEqual(code, 0)
        self.assertEqual(len(lines), 4)
        self.assertTrue(all(line.startswith("FAIL:") for line in lines))
