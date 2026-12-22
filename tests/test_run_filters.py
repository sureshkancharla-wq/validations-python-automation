"""Run checks filters: rules of which SAP Rules sheets and which saved rules (switched on, off or all) are run."""
import unittest
from unittest.mock import patch

import pandas as pd

from app.services import precheck_service as ps

FRAMES = {
    "MARA": pd.DataFrame({"MATNR": ["1", "2", "3"], "MTART": ["FERT", "XXXX", "HALB"]}, dtype=object),
    "MARC": pd.DataFrame({"MATNR": ["1", "2"], "WERKS": ["1000", ""]}, dtype=object),
}
RULES = [
    {"rule_id": "a", "error_number": "MM-001", "rule_name": "Type allowed", "field_name": "MTART", "table_name": "MARA",
     "sheet_name": "Basic Data", "condition": "IN ('FERT','HALB')", "is_active": True, "domain": "material_master"},
    {"rule_id": "b", "error_number": "MM-002", "rule_name": "Plant filled", "field_name": "WERKS", "table_name": "MARC",
     "sheet_name": "Plant Data ", "condition": "NOT NULL", "is_active": True, "domain": "material_master"},
    {"rule_id": "c", "error_number": "MM-003", "rule_name": "Plant in MARA", "field_name": "MATNR", "table_name": "MARC",
     "sheet_name": "Plant Data", "condition": "EXISTS IN MARA", "is_active": True, "domain": "material_master"},
    {"rule_id": "d", "error_number": "MM-004", "rule_name": "Old check", "field_name": "MTART", "table_name": "MARA",
     "sheet_name": "", "condition": "NOT NULL", "is_active": False, "domain": "material_master"},
]


def run(**kw):
    """Run the checks with the database replaced; returns (options, rule results, fields counted)."""
    seen = {}

    def save_run(run_id, project_id, profile_id, options, parts):
        seen["options"] = options
        seen["parts"] = list(parts)

    with patch.object(ps.RulesService, "list_rules", return_value=[dict(r) for r in RULES]), \
            patch.object(ps.precheck_store, "save_run", side_effect=save_run), \
            patch.object(ps.precheck_store, "get_run", return_value={}):
        ps.run("p", "prof", dict(FRAMES), False, True, "", {}, **kw)
    results = [r for p in seen["parts"] for r in p.results]
    fields = {f["sheet"] for p in seen["parts"] for f in p.fields}
    return seen["options"], {r["id"]: r for r in results}, fields


class RunFilterTests(unittest.TestCase):
    def test_default_runs_every_switched_on_rule(self):
        options, results, fields = run()
        self.assertEqual(sorted(results), ["MM-001", "MM-002", "MM-003"])
        self.assertEqual(fields, {"MARA", "MARC"})
        self.assertIsNone(options["rule_sheets"])
        self.assertEqual(options["rule_status"], "active")
        self.assertTrue(any("switched off" in n for n in options["notes"]))

    def test_only_switched_off_rules(self):
        options, results, _ = run(rule_status="inactive")
        self.assertEqual(sorted(results), ["MM-004"])
        self.assertTrue(any("Only the 1 switched-off (struck through) SAP rule was run" in n for n in options["notes"]))

    def test_all_rules(self):
        _, results, _ = run(rule_status="all")
        self.assertEqual(sorted(results), ["MM-001", "MM-002", "MM-003", "MM-004"])

    def test_rules_of_one_rule_sheet(self):
        options, results, fields = run(rule_sheets=["Plant Data"])
        self.assertEqual(sorted(results), ["MM-002", "MM-003"])   # "Plant Data " with a trailing space is the same sheet
        self.assertEqual(fields, {"MARA", "MARC"})                 # the file is still counted in full
        self.assertEqual(results["MM-003"]["status"], "passed")
        self.assertTrue(any("SAP rules of 1 of 3 rule sheets were run: Plant Data." in n for n in options["notes"]))

    def test_rules_with_no_sheet_and_status_together(self):
        options, results, _ = run(rule_sheets=[""], rule_status="all")
        self.assertEqual(sorted(results), ["MM-004"])
        self.assertTrue(any("run: (No sheet)." in n for n in options["notes"]))

    def test_no_rule_sheet_picked_runs_no_rules(self):
        options, results, _ = run(rule_sheets=[])
        self.assertEqual(results, {})
        self.assertTrue(any("No switched on SAP rules found" in n for n in options["notes"]))

if __name__ == "__main__":
    unittest.main()
