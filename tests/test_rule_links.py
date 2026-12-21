import unittest
from unittest.mock import patch
from urllib.parse import parse_qs, urlsplit

from fastapi.testclient import TestClient
from openpyxl import Workbook

from app.main import app
from app.services.precheck_core import rule_ref, same_field
from app.utils.precheck_report_excel import add_precheck_sheets


def _result(source: str, key: str, **extra) -> dict:
    return {"key": key, "id": key[-8:], "name": "A & B", "field": "MATNR + MAKTX", "sheet": "MARA", "severity": "high",
            "source": source, "group": "material_master", "kind": "check", "status": "passed", "reason": "", "fix": "",
            "total": 5, "unique": 5, "error_count": 0, "by_type": [], "breakdown": [], "condition": "", **extra}


class RuleLinkTests(unittest.TestCase):
    def test_same_field_uses_known_names_and_combinations(self) -> None:
        self.assertTrue(same_field("MATNR + MAKTX", "MAKTX2"))
        self.assertTrue(same_field("MTART", "Material Type"))
        self.assertTrue(same_field("MTPOS_MARA", "MTPOS_MARA"))
        self.assertFalse(same_field("MATNR", "MATKL"))
        self.assertFalse(same_field("MATNR", ""))

    def test_reference_of_precheck_and_rule(self) -> None:
        query = parse_qs(urlsplit(rule_ref("p1", _result("precheck", "MAT_D002"))).query)
        self.assertEqual(query, {"project": ["p1"], "domain": ["material_master"], "field": ["MATNR + MAKTX"],
                                 "check": ["MAT_D002"], "name": ["A & B"]})
        query = parse_qs(urlsplit(rule_ref("p1", _result("rule", "rule:abc-1"))).query)
        self.assertEqual(query, {"project": ["p1"], "domain": ["material_master"], "rule": ["abc-1"]})

    def test_rules_filtered_by_field(self) -> None:
        rules = [{"rule_id": n, "field_name": f} for n, f in enumerate(["MAKTX2", "MATKL", None])]
        with patch("app.routers.rules._resolve_project", return_value={"project_id": "p"}), \
                patch("app.routers.rules.rules_service.list_rules", return_value=rules):
            data = TestClient(app).get("/rules/", params={"field": "MAKTX"}).json()
        self.assertEqual([r["rule_id"] for r in data["data"]], [0])

    def test_links_in_the_report(self) -> None:
        book = Workbook()
        results = [_result("precheck", "MAT_D002", rule_ref="http://host/sap-rules?a=1&b=2"),
                   _result("rule", "rule:abc-1", rule_ref="http://host/sap-rules?rule=abc-1")]
        add_precheck_sheets(book, {"results": results, "created_at": "2026-12-22T00:00"}, [], "f.xlsx", set())
        for name, url in (("Material Pre-checks", results[0]["rule_ref"]), ("SAP Rules", results[1]["rule_ref"])):
            sheet = book[name]
            self.assertEqual([sheet.cell(4, c).value for c in (7, 8, 12, 13)],
                             ["SAP Rules Link", "Severity", "Error Count", "Error %"])
            self.assertEqual(sheet.cell(5, 7).hyperlink.target, url)
            self.assertEqual((sheet.cell(5, 8).value, sheet.cell(5, 13).number_format), ("High", "0.0%"))


if __name__ == "__main__":
    unittest.main()
