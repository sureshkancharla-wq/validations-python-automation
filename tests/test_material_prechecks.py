import csv
import io
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

from app.services.eda_service import load_frames, profile_file
from app.services.material_prechecks import pattern_of, run_material_prechecks
from app.services.precheck_core import ResultBuilder, SourceWorkbook, summarize
from app.services.precheck_service import evaluate
from app.services.rule_runner import run_rules
from app.utils.eda_report_excel import build_quality_workbook

HEADERS = ["MATNR", "MAKTX", "MTART", "MBRSH", "MATKL", "MEINS", "BSTME", "BRGEW", "NTGEW", "GEWEI"]


def workbook_bytes(sheets):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, rows in sheets.items():
        sheet = workbook.create_sheet(name)
        for row in rows:
            sheet.append(row)
    content = io.BytesIO()
    workbook.save(content)
    return content.getvalue()


def execute(content, name, rules=()):
    """All checks in one process, without the database."""
    out = ResultBuilder(SourceWorkbook(load_frames(content, name)[0]))
    found = run_material_prechecks(out.wb, out)
    run_rules(out.wb, rules, out)
    return out, found


def material(matnr, text="PART", mtart="HALB", mbrsh="M", matkl="100", meins="EA", bstme=None,
             gross=2, net=1, unit="KG"):
    return [matnr, text, mtart, mbrsh, matkl, meins, bstme, gross, net, unit]


class MaterialPrecheckTests(unittest.TestCase):
    def run_checks(self, rows, extra=None):
        self.out, _ = execute(workbook_bytes({"MARA": [HEADERS, *rows], **(extra or {})}), "m.xlsx")
        return {r["id"]: r for r in self.out.results}

    def rows_of(self, key, bucket=""):
        return [r.row_no for r in self.out.records if r.check_key == key and r.bucket == bucket]

    def test_patterns(self):
        cases = {"123": "Numeric", "ABC": "Alphabetic", "A1": "Alphanumeric", "1-2": "Numeric + hyphen",
                 "A-B": "Alphabetic + hyphen", "A1-B": "Alphanumeric + hyphen", "1 2": "Numeric + space",
                 "A1-B C": "Alphanumeric + hyphen + space", "A/1": "Alphanumeric + special character"}
        for value, expected in cases.items():
            self.assertEqual(pattern_of(value), expected)

    def test_text_nulls_are_not_read_as_blank(self):
        checks = self.run_checks([material("NULL"), material("N/A"), material(None), material("#N/A"), material("A")])
        self.assertEqual(checks["MAT_C001"]["error_count"], 1)
        self.assertEqual(checks["MAT_C002"]["error_count"], 1)
        self.assertEqual(self.rows_of("MAT_C003"), [3, 5])

    def test_duplicates_are_compared_after_trimming_and_conflicts_named(self):
        checks = self.run_checks([
            material("M1", "PUMP"), material(" M1 ", "PUMP 2", meins="KG"), material("M2"), material("M2"),
        ])
        self.assertEqual(self.rows_of("MAT_D001"), [2, 3, 4, 5])
        self.assertEqual(self.rows_of("MAT_D002"), [4, 5])
        self.assertEqual(self.rows_of("MAT_D011"), [2, 3])
        self.assertEqual(self.rows_of("MAT_D014"), [2, 3])
        self.assertEqual(checks["MAT_D013"]["status"], "passed")
        self.assertEqual(checks["MAT_D012"]["status"], "not_run")  # no revision column
        self.assertEqual(self.rows_of("MAT_C005"), [3])
        group = next(g for g in self.out.groups if g["check_id"] == "MAT_D001" and g["key"] == "M1")
        self.assertEqual(group["compared"]["MAKTX"], "Different: PUMP, PUMP 2")
        self.assertEqual(group["compared"]["MTART"], "Same")

    def test_base_number_before_first_hyphen(self):
        self.run_checks([material("10-A-1"), material("10-B"), material("10"), material("20-A"), material("30"),
                         material("20-A")])
        self.assertEqual(self.rows_of("MAT_D005"), [2, 3, 4])  # repeated 20-A is an exact duplicate, not a variant

    def test_description_checks(self):
        self.run_checks([
            material("1", "X" * 41), material("2", "DO NOT USE - OLD"), material("3", "Dichtung f\u00fcr \u00d6l"),
            material("4", "f\u00c3\u00bcr"), material("5", "SAME"), material("6", "SAME"),
        ])
        self.assertEqual(self.rows_of("DES_C004"), [2])
        self.assertEqual(self.rows_of("DES_C007"), [3])
        self.assertEqual(self.rows_of("DES_C005"), [4, 5])
        self.assertEqual(self.rows_of("DES_C006"), [5])
        self.assertEqual(self.rows_of("DES_D001"), [6, 7])

    def test_weights_and_units(self):
        self.run_checks([
            material("1", gross=1, net=2), material("2", gross=1.2345), material("3", gross="abc"),
            material("4", bstme="EA"), material("5", bstme="BOX"), material("6", gross=0.1 + 0.2, net=0.1),
            material("7", gross=10, net=9),
        ])
        self.assertEqual(self.rows_of("QTY_W001"), [2])
        self.assertEqual(self.rows_of("QTY_BRGEW_2"), [3])
        self.assertEqual(self.rows_of("QTY_BRGEW_1"), [4])
        self.assertEqual(self.rows_of("UOM_C002"), [5])

    def test_results_are_split_by_material_type_and_joined_from_mara(self):
        marm = [["MATNR", "MEINH", "LAENG", "BREITT"], ["1", "EA", 1.23456, 1], ["2", "EA", 2.34567, 1], ["9", "EA", 1, 1]]
        checks = self.run_checks([material("1", mtart="ROH"), material("2", mtart="ROH1")], {"MARM": marm})
        types = {t["type"]: (t["total"], t["errors"]) for t in checks["TYP_C001"]["by_type"]}
        self.assertEqual(types, {"ROH": (1, 1), "ROH1": (1, 0)})
        length = {t["type"]: t["errors"] for t in checks["QTY_LAENG_2"]["by_type"]}
        self.assertEqual(length, {"ROH": 1, "ROH1": 1, "(type unknown)": 0})
        self.assertEqual(checks["QTY_BREIT_2"]["status"], "passed")

    def test_config_tables_are_used_when_present_and_never_assumed(self):
        rows = [material("1", meins="EA"), material("2", meins="ZZ")]
        checks = self.run_checks(rows)
        self.assertEqual(checks["UOM_R001"]["status"], "not_run")
        self.assertEqual(checks["TYP_R001"]["status"], "not_run")
        self.run_checks(rows, {"T006": [["MSEHI", "ISOCODE"], ["EA", "EA"], ["ZZ", None]]})
        self.assertEqual(self.rows_of("UOM_R001"), [3])

    def test_description_row_is_skipped_and_row_numbers_kept(self):
        labels = ["Material Number", "Description", "Material Type", "Industry sector", "Material Group",
                  "Base Unit", "Order Unit", "Gross Weight", "Net Weight", "Weight Unit"]
        checks = self.run_checks([labels, material("1"), material("2", mtart="X")])
        self.assertEqual(checks["MAT_C001"]["total"], 2)
        self.assertEqual(self.rows_of("TYP_C001"), [4])

    def test_real_data_is_not_mistaken_for_a_description_row(self):
        frames, skipped = load_frames(workbook_bytes({"KNA1": [
            ["NAME1", "ORT01"], ["Acme Corp", "Berlin"], ["Beta Gmbh", "Munich"], ["Gamma Ltd", "London"]]}), "c.xlsx")
        self.assertEqual((len(frames["KNA1"]), skipped), (3, set()))

    def test_file_without_materials_is_explained(self):
        out, found = execute(workbook_bytes({"KNA1": [["KUNNR"], ["1"]]}), "c.xlsx")
        self.assertEqual((out.results, found), ([], False))

    def test_parallel_tasks_give_the_same_results_as_one_process(self):
        rows = [material(f"{i % 9}-{i % 25}", f"T{i % 4}", mtart=f"ROH{i % 2}", bstme="EA", gross=i) for i in range(30)]
        rows = [[*row, "P", None, "PD", "A", "DO NOT USE", "x"] for row in rows]
        content = workbook_bytes({
            "MARA": [[*HEADERS, "PRDHA", "BISMT", "MSTAE", "Revision", "MATKL_DESC", "UNRELATED"], *rows],
            "MARM": [["MATNR", "MEINH", "LAENG", "MEABM"], ["1-1", "EA", 1.23456, "MM"], ["2-2", "KG", 1, "MM"]],
            "T006": [["MSEHI", "ISOCODE"], ["KG", "KGM"]], "T134": [["MTART"], ["ROH1"]],
        })
        conditions = [("MEINS", "EXISTS IN T006"), ("BRGEW", "IF NTGEW > 0 THEN BRGEW > 2"), ("BISMT", "NOT NULL"),
                      ("MATNR", "UNIQUE (MATNR, MSTAE)"), ("NOPE", "NOT NULL")]
        rules = [{"rule_id": str(i), "field_name": f, "table_name": "MARA", "condition": c}
                 for i, (f, c) in enumerate(conditions * 4)]
        expected, _ = execute(content, "m.xlsx", rules)
        with tempfile.TemporaryDirectory() as folder:
            parts = list(evaluate("run", load_frames(content, "m.xlsx")[0], True, rules, folder, workers=2))
            stored = []
            for part in parts:
                with open(part.records_path, encoding="utf-8", newline="") as handle:
                    stored += [tuple(row[2:]) for row in csv.reader(handle)]
        results = [r for part in parts for r in part.results]
        self.assertEqual({r["key"]: r for r in results}, {r["key"]: r for r in expected.results})
        self.assertEqual(len(results), len(expected.results))
        self.assertEqual(sorted(stored), sorted(tuple(map(str, r)) for r in expected.records))
        self.assertEqual([g for part in parts for g in part.groups], expected.groups)

    def test_excel_report_links_and_keeps_formulas_as_text(self):
        content = workbook_bytes({"MARA": [HEADERS, material("'=1+1"), material("M1", net=5)]})
        rules = [{"rule_id": "r1", "rule_name": "Type", "field_name": "MTART", "table_name": "MARA",
                  "condition": "IN ('FERT')", "severity": "critical", "domain": "Material"}]
        out, _ = execute(content, "m.xlsx", rules)
        failing = [r._asdict() for r in out.records if not r.bucket]
        failing[0]["value"] = "=1+1"
        run = {"results": out.results, "summary": summarize(out.results), "dup_groups": out.groups,
               "created_at": "2026-01-01T10:00:00"}
        book = load_workbook(io.BytesIO(build_quality_workbook(profile_file(content, "m.xlsx"), run, failing)))
        self.assertEqual(book.sheetnames[:7], ["Summary", "Material Pre-checks", "By Material Type", "Patterns & Counts",
                                               "Duplicate Groups", "SAP Rules", "Failing Records"])
        records = book["Failing Records"]
        self.assertEqual(records.max_row, 4 + len(failing))
        self.assertFalse(any(c.data_type == "f" for row in records for c in row))
        link = book["SAP Rules"]["L5"].hyperlink.location
        self.assertEqual(records[link.split("!")[1]].value, "r1")


if __name__ == "__main__":
    unittest.main()
