import unittest

import pandas as pd

from app.services import sap_fields
from app.services.eda_quality import column_findings
from app.services.eda_relations import analyze
from app.services.eda_service import prompt_header, sheet_prompt_block
from app.services.precheck_core import SourceWorkbook
from app.services.rule_generation import column_name, split_columns
from app.services.rule_runner import ConditionEvaluator


def _found(column: str, values: list) -> dict[str, dict]:
    findings, _ = column_findings("S", column, pd.Series(values, dtype=object))
    return {f["issue"]: f for f in findings}


def _count(found: dict[str, dict], start: str) -> int:
    return sum(f["count"] for issue, f in found.items() if issue.startswith(start))


class ColumnCheckTests(unittest.TestCase):
    def test_damaged_and_dummy_text(self) -> None:
        found = _found("REMARK", ["Stra\u00c3\u00bfe", "A &amp; B", "one\ntwo", "\u201cPump\u201d", "TEST", "DO NOT USE", "'0012"]
                       + ["Steel pump", "Ball valve", "Gasket"] * 5)
        self.assertEqual(_count(found, "Damaged characters"), 1)
        self.assertEqual(_count(found, "HTML or XML"), 1)
        self.assertEqual(_count(found, "Line breaks"), 1)
        self.assertEqual(_count(found, "Typographic"), 1)
        self.assertEqual(_count(found, "Test, dummy"), 2)
        self.assertEqual(_count(found, "Value wrapped"), 1)

    def test_several_values_in_one_cell(self) -> None:
        found = _found("BISMT", ["141479,151808", "A100;B200"] + [f"{i}" for i in range(140000, 140030)])
        self.assertEqual(_count(found, "Several values"), 2)
        text = _found("REMARK", ["Bolt, long", "See note; then check", "1,234"] * 10)
        self.assertEqual(_count(text, "Several values"), 0)

    def test_number_with_unit(self) -> None:
        found = _found("WEIGHT", ["12 KG", "3.5kg"] + [str(i) for i in range(1, 30)])
        self.assertEqual(_count(found, "Number and unit"), 2)

    def test_sap_field_limits(self) -> None:
        self.assertEqual(_count(_found("MAKTX", ["x" * 41, "x" * 40]), "Longer than"), 1)
        self.assertEqual(_count(_found("MEINS", ["EA", "ea"]), "Lower-case letters"), 1)
        self.assertEqual(_count(_found("LVORM", ["X", "Y"]), "SAP flag"), 1)
        self.assertEqual(_count(_found("NTGEW", [1.25, 1.23456, 2.0]), "More than 3 decimal"), 1)
        self.assertEqual(_found("SOMETHING", [("Long text " * 6).strip(), "ea"]), {})

    def test_similar_spellings(self) -> None:
        codes = [f"PX{i}" for i in range(1000, 1060)]
        found = _found("BISMT", codes + ["PXI005", "PX-1010"])
        self.assertEqual(_count(found, "Codes that differ only"), 1)
        self.assertEqual(_count(found, "Same value apart from punctuation"), 1)
        typo = _found("GROUPNAME", ["Bearings"] * 40 + ["Gaskets"] * 40 + ["Bearigns"])
        self.assertEqual(_count(typo, "Rare spelling"), 1)

    def test_sizes_with_decimals_are_not_the_same_value(self) -> None:
        found = _found("GROES", ["13.5X5", "135X5"] + [f"SIZE {i}" for i in range(20)])
        self.assertEqual(_count(found, "Same value apart from punctuation"), 0)

    def test_skewed_measures_are_compared_by_magnitude(self) -> None:
        weights = [round(0.1 * 1.05 ** i, 3) for i in range(200)]
        found = _found("BRGEW", weights + [1e12])
        outliers = [f for i, f in found.items() if i.startswith("Statistical outliers")]
        self.assertEqual([f["count"] for f in outliers], [1])

    def test_zero_and_filler_numbers(self) -> None:
        found = _found("BRGEW", [round(1.5 + i * 0.7, 2) for i in range(60)] + [0, 0, 999, 999])
        self.assertEqual(_count(found, "Zero in a column"), 2)
        self.assertEqual(_count(found, "Filler numbers"), 2)

    def test_one_date_for_many_rows(self) -> None:
        days = [pd.Timestamp("2020-01-01") + pd.Timedelta(days=i) for i in range(40)]
        found = _found("ERSDA", days + [pd.Timestamp("2015-05-05")] * 40)
        self.assertEqual(_count(found, "One date (2015-05-05)"), 40)


def _sheet() -> pd.DataFrame:
    rows = 400
    groups = [f"G{i % 8}" for i in range(rows)]
    frame = pd.DataFrame({
        "MATNR": [f"M{i:05d}" for i in range(rows)],
        "MAKTX": [f"Part number {i}" for i in range(rows)],
        "MATKL": groups,
        "WGBEZ": [f"Group text {g}" for g in groups],
        "NTGEW": [float(i % 37 + 1) if i % 2 else None for i in range(rows)],
        "BRGEW": [float(i % 37 + 1 + i % 3) if i % 2 else None for i in range(rows)],
        "GEWEI": ["KG" if i % 2 else None for i in range(rows)],
    }, dtype=object)
    return frame


class RelationTests(unittest.TestCase):
    def test_reliable_relationships_become_runnable_conditions(self) -> None:
        frame = _sheet()
        findings, relations = analyze("MARA", frame, ["MATNR"])
        conditions = {r["condition"] for r in relations}
        self.assertIn("NTGEW <= BRGEW", conditions)
        self.assertTrue(any("THEN GEWEI IS NOT NULL" in c for c in conditions), conditions)
        self.assertIn("WGBEZ", " ".join(f["issue"] for f in findings if f["category"] == "Normalization"))
        for condition in conditions - {""}:
            ConditionEvaluator(SourceWorkbook({"MARA": frame}), "MARA", "MARA", "MATNR").evaluate(condition)

    def test_exceptions_are_reported_with_their_rows(self) -> None:
        frame = _sheet()
        frame.loc[5, "GEWEI"] = None
        frame.loc[7, "NTGEW"] = 5000.0
        frame.loc[10, "WGBEZ"] = "Wrong text"
        findings, _ = analyze("MARA", frame, ["MATNR"])
        rows = {f["category"]: f["rows"] for f in findings}
        self.assertEqual(rows["Conditional completeness"], [7])
        self.assertEqual(rows["Cross-field conflict"], [9])
        self.assertEqual(rows["Inconsistent lookup"], [12])

    def test_records_that_differ_only_in_the_key(self) -> None:
        frame = _sheet()
        copy = frame.iloc[[3]].assign(MATNR="M99999")
        frame = pd.concat([frame, copy], ignore_index=True)
        findings, _ = analyze("MARA", frame, ["MATNR"])
        self.assertEqual([f["rows"] for f in findings if f["category"] == "Potential duplicate"], [[5, 402]])

    def test_small_or_unrelated_sheets_give_nothing(self) -> None:
        self.assertEqual(analyze("S", _sheet().head(20), []), ([], []))


class PromptTests(unittest.TestCase):
    def test_sap_field_is_found_by_its_aliases(self) -> None:
        self.assertEqual(sap_fields.lookup("MAKTX2").length, 40)
        self.assertEqual(sap_fields.lookup("MEINS").check_table, "T006")
        self.assertIsNone(sap_fields.lookup("ZZ_UNKNOWN_COLUMN"))

    def test_column_lines_can_be_split_for_the_ai(self) -> None:
        from app.services.eda_service import _profile_sheet
        frame = _sheet()
        frame["REMARK"] = ["- first\nsecond"] + ["Text"] * 399
        frame["MEINS"] = ["EA"] * 398 + ["ea", "PIECES"]
        profile, findings = _profile_sheet("MARA", frame, {}, {})
        block = sheet_prompt_block(profile)
        head, groups = split_columns(block, 3)
        self.assertEqual([column_name(line) for g in groups for line in g], list(frame.columns))
        self.assertIn("RELATIONSHIPS", head)
        self.assertIn("IN ('EA')", block)
        self.assertIn("check table T006", block)
        header = prompt_header({"filename": "a.xlsx", "quality": {"findings": findings}})
        self.assertNotIn("\n- ", header)


if __name__ == "__main__":
    unittest.main()
