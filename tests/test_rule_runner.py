import unittest

import pandas as pd

from app.services.precheck_core import ResultBuilder, SourceWorkbook
from app.services.rule_runner import run_rules


class RuleRunnerTests(unittest.TestCase):
    def setUp(self):
        self.frames = {
            "MARA": pd.DataFrame({
                "MATNR": ["A1", "b2", None, "A1"], "MEINS": ["EA", "KG", "EA", "EA"],
                "BRGEW": [5, 0, "x", None], "NTGEW": [6, 0, 1, 1], "GEWEI": ["KG", None, None, None],
                "FLAG": ["Y", "N", "Y", None], "LABEL": ["Y", None, None, None],
                "DAT": ["2020-01-01", "20991231", "2020-13-01", None]}, dtype=object),
            "MARM": pd.DataFrame({"MATNR": ["A1", "b2", "C3"], "MEINH": ["EA", "BOX", "EA"]}, dtype=object),
            "T006": pd.DataFrame({"MSEHI": ["EA"]}, dtype=object),
        }

    def run_rule(self, condition, field="MATNR", table="MARA", **extra):
        out = ResultBuilder(SourceWorkbook(self.frames))
        run_rules(out.wb, [{"rule_id": "1", "field_name": field, "table_name": table, "condition": condition, **extra}], out)
        self.result = out.results[0]
        return [r.row_no for r in out.records] if self.result["status"] != "not_run" else "not_run"

    def test_conditions(self):
        cases = [
            ("NOT NULL", "MATNR", [4]),
            ("NOT NULL AND LENGTH(TRIM(MATNR)) > 0", "MATNR", [4]),
            ("REGEX MATCH ^[A-Z0-9]{1,18}$", "MATNR", [3]),
            ("REGEX MATCH '^[A-Z0-9 ]{1,18}$'", "MATNR", [3]),
            ("NULL OR REGEX MATCH ^[A-Z][0-9]$", "MATNR", [3]),
            ("MATNR = UPPER(MATNR)", "MATNR", [3]),
            ("UNIQUE (MATNR, MEINS)", "MATNR", [2, 5]),
            ("LENGTH <= 1", "MATNR", [2, 3, 5]),
            ("LENGTH(MATNR) BETWEEN 1 AND 2", "MATNR", []),
            ("IN ('EA', 'ST')", "MEINS", [3]),
            ("VALUE IN ('Y','') OR NULL", "FLAG", [3]),
            ("> 0", "BRGEW", [3, 4]),                      # text is not a number, so it violates
            ("NTGEW <= BRGEW", "NTGEW", [2, 4]),
            ("BETWEEN 0 AND 5.5", "NTGEW", [2]),
            ("IF BRGEW > 0 OR NTGEW > 0 THEN GEWEI IS NOT NULL", "GEWEI", [4, 5]),
            ("IF FLAG = 'Y' THEN LABEL = 'Y'", "LABEL", [4]),  # required after THEN, so blank fails
            ("<= CURRENT_DATE", "DAT", [3, 4]),
            ("DAT >= '2021-01-01'", "DAT", [2, 4]),
            ("IS_VALID_DATE", "DAT", [4]),
            ("EXISTS IN T006 WHERE T006.MSEHI = MEINS", "MEINS", [3]),
            ("EXISTS IN T006", "MEINS", [3]),
            ("EXISTS IN MARM (MATNR)", "MATNR", []),
        ]
        for condition, field, expected in cases:
            with self.subTest(condition=condition):
                self.assertEqual(self.run_rule(condition, field), expected)

    def test_other_sheet_is_joined_by_material(self):
        self.assertEqual(self.run_rule("MEINH <> MARA-MEINS", "MEINH", "MARM"), [2])

    def test_unknown_things_are_not_run_with_a_reason(self):
        for condition, field, reason in [
            ("EXISTS IN T134", "MATNR", "T134"),
            ("NOT NULL", "NOPE", "NOPE"),
            ("BRGEW <= NTGEW (or <= OTHER where applicable)", "BRGEW", "not understood"),
            ("MEABM dimension = MEINS dimension", "MEINS", "not"),
            ("REGEX MATCH ^[A-$", "MATNR", "regular expression"),
        ]:
            with self.subTest(condition=condition):
                self.assertEqual(self.run_rule(condition, field), "not_run")
                self.assertIn(reason, self.result["reason"])
        self.assertEqual(self.run_rule("NOT NULL", "LIFNR", "LFA1"), "not_run")
        self.assertIn("LFA1 is not in this file", self.result["reason"])

    def test_rules_of_other_objects_do_not_run_on_a_shared_column(self):
        data = pd.DataFrame({"MATNR": ["1", "2"], "SPART": ["10", None]}, dtype=object)
        self.frames = {"MARA_MAKT": data}
        self.assertEqual(self.run_rule("NOT NULL", "SPART", "MARA"), [3])
        self.assertEqual(self.run_rule("NOT NULL", "SPART", "KNVV"), "not_run")
        self.assertEqual(self.run_rule("NOT NULL", "SPART", "MVKE"), "not_run")
        self.frames = {"Sheet1": data}
        self.assertEqual(self.run_rule("NOT NULL", "SPART", "MARA"), [3])
        self.assertEqual(self.run_rule("NOT NULL", "SPART", "KNVV"), "not_run")

    def test_missing_condition_falls_back_to_rule_type(self):
        self.assertEqual(self.run_rule("", rule_type="mandatory"), [4])
        self.assertEqual(self.run_rule("", rule_type="custom"), "not_run")


if __name__ == "__main__":
    unittest.main()
