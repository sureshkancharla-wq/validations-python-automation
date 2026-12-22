"""Field count summary, Excel links to the SAP Rules sheet, and struck-off rules feeding back into generation."""

import io
import tempfile
import unittest
from unittest.mock import AsyncMock, patch

import numpy as np
import pandas as pd
from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

from app.main import app
from app.services import precheck_service
from app.services import rule_generation as g
from app.services.precheck_core import count_column, field_summary, summarize
from app.utils.precheck_report_excel import add_precheck_sheets


def _rule(rule_id, field, condition, active=True, number="", name=None):
    return {"rule_id": rule_id, "rule_name": name or f"{field} {condition}", "field_name": field, "condition": condition,
            "severity": "high", "domain": "material_master", "error_number": number, "table_name": "MARA",
            "sheet_name": "", "is_active": active}


class FieldCountTests(unittest.TestCase):
    def test_nulls_blanks_and_zero_only_values_are_not_counted(self) -> None:
        text = pd.Series(["A", " ", None, "0", "000", "0.00", "0,0", "-0", "0.5", "B", "A", np.nan], dtype=object)
        self.assertEqual(count_column(text), {"rows": 12, "filled": 4, "zero": 5, "blank": 3, "distinct": 3})
        self.assertEqual(count_column(pd.Series([0, 1.5, np.nan, 0.0, 2])),
                         {"rows": 5, "filled": 2, "zero": 2, "blank": 1, "distinct": 2})
        self.assertEqual(count_column(pd.Series([0, 0, 0]))["filled"], 0)

    def test_every_column_of_every_sheet_is_counted_in_file_order(self) -> None:
        frames = {"Basic": pd.DataFrame({"MATNR": ["1", "2"], "MTART": ["HALB", ""]}),
                  "Plant": pd.DataFrame({"MATNR": ["1"], "WERKS": ["0000"]})}
        with patch.object(precheck_service, "_COUNT_CELLS_PER_TASK", 2), tempfile.TemporaryDirectory() as folder:
            parts = list(precheck_service.evaluate("run", frames, False, [], folder, workers=1))
        fields = [f for p in parts for f in p.fields]
        self.assertGreater(len(parts), 1)
        self.assertEqual([(f["sheet"], f["field"], f["filled"]) for f in fields],
                         [("Basic", "MATNR", 2), ("Basic", "MTART", 1), ("Plant", "MATNR", 1), ("Plant", "WERKS", 0)])

    def test_checks_are_counted_on_the_field_under_any_name(self) -> None:
        results = [{"field": "Material Type", "sheet": "", "status": "failed", "error_count": 3, "source": "rule"},
                   {"field": "MTART", "sheet": "Other", "status": "failed", "error_count": 9, "source": "precheck"}]
        item = field_summary([{"sheet": "Basic", "field": "MTART"}], results)[0]
        self.assertEqual((item["checks"], item["failed"], item["errors"], item["rules"]), (1, 1, 3, 1))


def _result(key, field, status="failed", source="rule", check_id="X"):
    return {"key": key, "source": source, "kind": "check", "status": status, "id": check_id, "group": "material_master",
            "field": field, "name": f"check {field}", "severity": "high", "sheet": "Basic", "total": 2, "unique": 2,
            "error_count": 1 if status == "failed" else 0, "by_type": [], "reason": "", "fix": "", "condition": "NOT NULL"}


class ExcelLinkTests(unittest.TestCase):
    def _book(self, results, fields, library=None):
        run = {"results": results, "summary": {**summarize(results), "fields": fields}, "created_at": "2026-12-22T10:00",
               "options": {}}
        wb = Workbook()
        add_precheck_sheets(wb, run, [], "file.xlsx", {"sheet"}, library)
        buf = io.BytesIO()
        wb.save(buf)
        return load_workbook(buf)

    def test_links_open_the_field_group_on_the_sap_rules_sheet(self) -> None:
        results = [_result("rule:1", "MTART"), _result("rule:2", "BRGEW"), _result("rule:3", "Material Type", "passed"),
                   _result("pc:1", "MATNR + MTART", source="precheck", check_id="PC-1")]
        fields = [{"sheet": "Basic", "field": "MTART", "rows": 2, "filled": 1, "zero": 0, "blank": 1, "distinct": 1}]
        wb = self._book(results, fields)
        rules = wb["SAP Rules"]
        by_row = {row: rules.cell(row=row, column=5).value for row in range(5, 8)}
        self.assertEqual(by_row, {5: "BRGEW", 6: "MTART", 7: "Material Type"})     # one field's rules side by side
        self.assertEqual(rules.cell(row=7, column=7).value, "2 of 2 on Material Type")
        summary = wb["Field Summary"].cell(row=5, column=14)
        self.assertEqual((summary.value, summary.hyperlink.location), ("MTART: 2 rules", "'SAP Rules'!A6"))
        pre = wb["Material Pre-checks"].cell(row=5, column=7)
        self.assertEqual((pre.value, pre.hyperlink.location), ("MTART: 2 rules", "'SAP Rules'!A6"))
        links = [c.hyperlink for ws in wb for row in ws.iter_rows() for c in row if c.hyperlink]
        self.assertTrue(links)
        self.assertFalse([h for h in links if h.target], "no links may leave the workbook")

    def test_saved_rules_fill_the_sheet_when_the_run_had_none(self) -> None:
        results = [_result("pc:1", "MTART", source="precheck")]
        wb = self._book(results, [], [_rule("r1", "MTART", "NOT NULL", number="MM-001")])
        self.assertEqual([c.value for c in wb["SAP Rules"][5]][1:3], ["Not run", "MM-001"])
        self.assertEqual(wb["Material Pre-checks"].cell(row=5, column=7).hyperlink.location, "'SAP Rules'!A5")

    def test_a_field_without_rules_says_so(self) -> None:
        wb = self._book([_result("pc:1", "WERKS", source="precheck")], [])
        cell = wb["Material Pre-checks"].cell(row=5, column=7)
        self.assertEqual((cell.value, cell.hyperlink), ("SAP rules not in this report", None))


class FeedbackTests(unittest.TestCase):
    def test_struck_off_rules_and_their_kind_are_not_suggested_again(self) -> None:
        library = [_rule("a", "MTART", "IN ('HALB','FERT')", active=False), _rule("b", "MEINS", "NOT NULL", active=False)]
        new = [g.clean_rule(_rule("", "MTART", "IN ('HALB','FERT','ROH')")), g.clean_rule(_rule("", "MEINS", "NOT NULL")),
               g.clean_rule(_rule("", "MTART", "LENGTH <= 4"))]
        merged = g.merge(new, library)
        self.assertEqual([r["condition"] for r in merged.rules], ["LENGTH <= 4"])
        self.assertEqual((merged.switched_off, merged.known, merged.updates), (2, 0, 0))

    def test_new_values_update_the_saved_rule_and_keep_its_number(self) -> None:
        library = [_rule("a", "MTART", "MTART IN ('HALB','FERT')", number="MM-007"), _rule("b", "BRGEW", "BRGEW >= 0")]
        new = [g.clean_rule(_rule("", "MTART", "IN ('HALB','FERT','ROH')")), g.clean_rule(_rule("", "BRGEW", "BRGEW >= NTGEW")),
               g.clean_rule(_rule("", "MAKTX", "NOT NULL"))]
        merged = g.merge(new, library)
        self.assertEqual(merged.updates, 1)
        self.assertEqual(merged.rules[0]["updates"]["rule_id"], "a")
        self.assertNotIn("updates", merged.rules[1])        # a comparison with another column is a new rule
        g.number(merged.rules, "material_master", library)
        self.assertEqual([r["error_number"] for r in merged.rules], ["MM-007", "MM-008", "MM-009"])

    def test_the_ai_is_told_what_was_struck_off_for_its_columns(self) -> None:
        library = [_rule("a", "MTART", "NOT NULL", active=False, name="Type filled"), _rule("b", "WERKS", "NOT NULL", active=False)]
        note = g.switched_off_note(library, ["Material Type"])
        self.assertIn("Type filled", note)
        self.assertNotIn("WERKS", note)
        self.assertEqual(g.switched_off_note(library[:0], ["MTART"]), "")

    def test_saving_an_update_changes_the_saved_rule_instead_of_adding_one(self) -> None:
        saved = {**_rule("a", "MTART", "IN ('HALB')"), "project_id": "p1"}
        with patch("app.routers.rules._resolve_project", return_value={"project_id": "p1"}), \
             patch("app.routers.rules.rules_service") as service:
            service.get_rule.return_value = saved
            service.update_rule.return_value = {**saved, "condition": "IN ('HALB','ROH')"}
            service.bulk_create_rules.side_effect = lambda rules: rules
            body = TestClient(app).post("/rules/save-generated", json={"project_id": "p1", "domain": "material_master", "rules": [
                {**_rule("", "MTART", "IN ('HALB','ROH')"), "updates": {"rule_id": "a"}, "check_note": ""},
                _rule("", "MAKTX", "NOT NULL")]}).json()
        service.update_rule.assert_called_once()
        self.assertEqual(service.update_rule.call_args[0][1]["condition"], "IN ('HALB','ROH')")
        self.assertEqual((body["created"], body["updated"]), (1, 1))

    def test_generation_reports_struck_off_rules(self) -> None:
        library = [_rule("a", "FIELD1", "NOT NULL", active=False)]
        llm = AsyncMock(return_value=[{"rule_name": "Filled", "field_name": "FIELD1", "condition": "NOT NULL", "severity": "high"}])
        tables = [{"name": "T134", "row_count": 3, "columns": ["MTART", "MTBEZ"]}]
        with patch("app.routers.rules._call_llm_for_rules", llm), patch("app.routers.rules._library_rules", return_value=library), \
             patch("app.routers.rules._config_tables", return_value=tables):
            body = TestClient(app).post("/rules/generate", json={"domain": "material_master", "prompt": "check FIELD1",
                                                                 "project_id": "p1"}).json()
        self.assertEqual((body["data"], body["switched_off"]), ([], 1))
        self.assertIn("SWITCHED OFF BY THE USER", llm.call_args_list[0][0][1])
        self.assertIn("- T134 (3 rows): MTART, MTBEZ", llm.call_args_list[0][0][1])


class ConfigTableTests(unittest.TestCase):
    def _run(self, frames, rules, references):
        with tempfile.TemporaryDirectory() as folder:
            parts = list(precheck_service.evaluate("run", frames, False, rules, folder, workers=1, references=references))
        return {r["id"]: (r["status"], r["error_count"], r["reason"]) for p in parts for r in p.results}

    def test_rules_look_values_up_in_config_tables(self) -> None:
        frames = {"Sheet1": pd.DataFrame({"MATNR": ["1", "2", "3"], "MTART": ["HALB", "XXXX", ""]}, dtype=object)}
        rules = [{**_rule("r1", "MTART", "EXISTS IN T134", number="MM-001"), "table_name": "MARA"}]
        self.assertEqual(self._run(frames, rules, {})["MM-001"][0], "not_run")
        t134 = pd.DataFrame({"MTART": ["HALB", "FERT"], "MTBEZ": ["Semi", "Finished"]})
        # the one-sheet file is still found as the rule's sheet: config tables are not sheets to check
        self.assertEqual(self._run(frames, rules, {"T134": t134})["MM-001"][:2], ("failed", 1))

    def test_a_sheet_of_the_file_wins_over_a_config_table(self) -> None:
        from app.services.precheck_core import SourceWorkbook
        wb = SourceWorkbook({"MARA": pd.DataFrame({"MTART": ["A"]}), "T134": pd.DataFrame({"MTART": ["A"]})},
                            {"t134": pd.DataFrame({"MTART": ["B"]}), "T006": pd.DataFrame({"MSEHI": ["KG"]})})
        self.assertEqual((wb.find_reference("T134"), wb.find_reference("T006"), wb.find_sheet("T006")), ("T134", "T006", None))
        self.assertEqual(list(wb.field("T006", "MSEHI")), ["KG"])

    def test_upload_naming_and_leading_zeros(self) -> None:
        from app.services import config_tables as ct
        one = {"Sheet1": pd.DataFrame({"SPART": ["01", "10"]})}
        self.assertEqual(list(ct._tables_in_upload(one, "tspa.xlsx", "")), ["TSPA"])
        self.assertEqual(list(ct._tables_in_upload(one, "x.csv", ct.clean_name(" t134 "))), ["T134"])
        many = {"T134": pd.DataFrame({"MTART": ["HALB"]}), "T006": pd.DataFrame({"MSEHI": ["KG"]}), "Empty": pd.DataFrame()}
        self.assertEqual(sorted(ct._tables_in_upload(many, "config.xlsx", "ignored")), ["T006", "T134"])
        data, columns = ct._encode(pd.DataFrame({"SPART": ["01", None], "N": [1.0, 2.5]}))
        back = ct._decode(data)
        self.assertEqual((columns, list(back["SPART"]), list(back["N"])), (["SPART", "N"], ["01", ""], ["1", "2.5"]))


if __name__ == "__main__":
    unittest.main()
