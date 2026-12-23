import tempfile
import unittest
from unittest.mock import patch

import pandas as pd
from fastapi.testclient import TestClient

from app.main import app
from app.services import precheck_service, progress
from app.services.material_prechecks import SECTIONS


class ProgressTests(unittest.TestCase):
    def test_nested_parts_and_cleanup(self) -> None:
        with progress.track("a"):
            with progress.part(0.5, 1), progress.part(0, 0.5):
                progress.report(0.5, "half", 1, 10)
                self.assertEqual(progress.get("a"), {"done": 0.625, "until": 0.75, "seconds": 10, "message": "half"})
        self.assertIsNone(progress.get("a"))

    def test_nothing_recorded_without_job(self) -> None:
        with progress.track(""):
            progress.report(0.5, "x")
        progress.report(0.5, "x")
        self.assertEqual(progress._jobs, {})

    def test_profile_reports_in_order(self) -> None:
        seen = []
        record = progress.report

        def spy(*args, **kwargs):
            record(*args, **kwargs)
            seen.append(progress.get("job1"))

        text = "MATNR,MTART\n1,HALB\n2,HALB\n"
        with patch.object(progress, "report", spy), \
                patch("app.routers.eda._resolve_project", return_value={"project_id": "p"}), \
                patch("app.routers.eda.eda_store.save_profile", return_value={}), \
                patch("app.routers.eda.fill_field_meanings"):
            response = TestClient(app).post("/eda/profile", data={"job": "job1"}, files={"file": ("a.csv", text)})
        self.assertEqual(response.status_code, 200, response.text)
        done = [s["done"] for s in seen]
        self.assertEqual(done, sorted(done))
        self.assertTrue(all(0 <= s["done"] <= s["until"] <= 1.0000001 for s in seen))
        self.assertEqual(seen[0]["message"], "Reading the file")
        self.assertIn('Sheet "Sheet1": checked column 2 of 2', [s["message"] for s in seen])
        self.assertIn("saved in the background", seen[-1]["message"])
        self.assertIsNone(progress.get("job1"))

    def test_checks_report_every_step(self) -> None:
        frames = {"MARA": pd.DataFrame({"MATNR": ["1", "2"], "MTART": ["HALB", "ROH"]}, dtype=object)}
        rules = [{"rule_id": str(n), "field_name": "MATNR", "table_name": "MARA", "condition": "NOT NULL", "rule_name": "x"}
                 for n in range(14)]
        seen = []
        with tempfile.TemporaryDirectory() as folder, progress.track("c"):
            for _ in precheck_service.evaluate("r", frames, True, rules, folder, workers=1):
                seen.append(progress.get("c"))
        self.assertEqual(len(seen), len(SECTIONS) + 3)     # sections, two rule steps, counting the fields
        self.assertEqual(seen[0]["message"], "Pre-checks: material number (step 1 of 12)")
        self.assertEqual(seen[-2]["message"], "SAP rules 13-14 of 14 (step 11 of 12)")
        self.assertEqual(seen[-1]["message"], "Counting filled values per field (step 12 of 12)")
        self.assertAlmostEqual(seen[-1]["until"], 1)
        self.assertEqual([s["done"] for s in seen], sorted(s["done"] for s in seen))


if __name__ == "__main__":
    unittest.main()
