import io
import unittest

from openpyxl import Workbook

from app.services.eda_service import duplicate_combinations, profile_file


class SapPrimaryKeyProfilingTests(unittest.TestCase):
    @staticmethod
    def _workbook_bytes(sheet_name, headers, rows):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = sheet_name
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
        content = io.BytesIO()
        workbook.save(content)
        return content.getvalue()

    def test_composite_sap_key_reports_only_duplicate_combinations(self):
        content = self._workbook_bytes(
            "MARC",
            ["MATNR", "WERKS"],
            [["M-1", "1000"], ["M-1", "2000"], ["M-1", "1000"], ["M-2", "1000"]],
        )

        profile = profile_file(content, "materials.xlsx")

        sheet = profile["sheets"][0]
        findings = [f for f in profile["quality"]["findings"] if f["category"] == "Duplicate key"]
        self.assertEqual(sheet["primary_key_columns"], ["MATNR", "WERKS"])
        self.assertEqual(sheet["duplicate_key_rows"], 2)
        self.assertEqual(sheet["duplicate_keys"], [{
            "fields": ["MATNR", "WERKS"],
            "key": "MATNR=M-1 | WERKS=1000",
            "count": 2,
            "rows": [2, 4],
            "rows_truncated": False,
        }])
        self.assertEqual(len(findings), 1)
        self.assertEqual(findings[0]["count"], 2)
        self.assertEqual(findings[0]["rows"], [2, 4])
        self.assertIn("MATNR=M-1", findings[0]["examples"][0]["value"])
        self.assertIn("1 duplicate key", findings[0]["issue"])

    def test_sap_identifier_field_is_flagged_on_unrecognized_sheet(self):
        content = self._workbook_bytes(
            "Data",
            ["MATNR", "Description"],
            [["M-1", "First"], ["M-1", "Second"]],
        )

        profile = profile_file(content, "materials.xlsx")

        sheet = profile["sheets"][0]
        findings = [f for f in profile["quality"]["findings"] if f["category"] == "Duplicate key"]
        self.assertEqual(sheet["primary_key_source"], "SAP key-field heuristic")
        self.assertEqual(sheet["primary_key_columns"], ["MATNR"])
        self.assertEqual(sheet["duplicate_key_rows"], 2)
        self.assertEqual(findings[0]["rows"], [2, 3])

    def test_missing_known_key_fields_are_reported_as_unchecked(self):
        content = self._workbook_bytes(
            "MARC",
            ["MATNR"],
            [["M-1"], ["M-1"]],
        )

        profile = profile_file(content, "materials.xlsx")

        sheet = profile["sheets"][0]
        self.assertEqual(sheet["primary_key_columns"], [])
        self.assertEqual(sheet["primary_key_missing_fields"], ["WERKS"])
        self.assertEqual(sheet["duplicate_key_rows"], 0)

    def test_inferred_mast_schema_checks_the_complete_composite_key(self):
        content = self._workbook_bytes(
            "Checks",
            ["MANDT", "MATNR", "WERKS", "STLAN", "STLAL", "DATUV", "STLST"],
            [
                ["230", "MAT-1", "3035", "K", "1", "20250620", "1"],
                ["230", "MAT-1", "3036", "K", "1", "20250620", "1"],
                ["230", "MAT-2", "3035", "K", "1", "20250620", "1"],
                ["230", "MAT-2", "3035", "K", "1", "20250620", "1"],
            ],
        )

        profile = profile_file(content, "bom.xlsx")

        sheet = profile["sheets"][0]
        self.assertEqual(sheet["primary_key_source"], "SAP table definition")
        self.assertEqual(sheet["primary_key_columns"], ["MANDT", "MATNR", "WERKS", "STLAN", "STLAL"])
        self.assertEqual(sheet["primary_key_missing_fields"], [])
        self.assertEqual(sheet["duplicate_key_rows"], 2)
        self.assertEqual(sheet["duplicate_keys"], [{
            "fields": ["MANDT", "MATNR", "WERKS", "STLAN", "STLAL"],
            "key": "MANDT=230 | MATNR=MAT-2 | WERKS=3035 | STLAN=K | STLAL=1",
            "count": 2,
            "rows": [4, 5],
            "rows_truncated": False,
        }])

    def test_custom_duplicate_check_uses_selected_composite_fields(self):
        content = self._workbook_bytes(
            "MARC",
            ["MATNR", "WERKS"],
            [
                ["000000000000000001", "1000"],
                ["000000000000000001", "2000"],
                ["000000000000000001", "1000"],
                ["", "1000"],
            ],
        )

        result = duplicate_combinations(
            content, "materials.xlsx", "MARC", ["MATNR", "WERKS"],
        )

        self.assertEqual(result["duplicate_group_count"], 1)
        self.assertEqual(result["affected_row_count"], 2)
        self.assertEqual(result["duplicate_groups"], [{
            "key": "MATNR=000000000000000001 | WERKS=1000",
            "count": 2,
            "rows": [2, 4],
            "rows_truncated": False,
        }])

    def test_custom_duplicate_check_rejects_missing_key_selection(self):
        content = self._workbook_bytes("Data", ["ID"], [["1"]])

        with self.assertRaisesRegex(ValueError, "at least one key field"):
            duplicate_combinations(content, "data.xlsx", "Data", [])

    def test_customer_and_vendor_keys_are_recognized(self):
        customer_content = self._workbook_bytes(
            "KNA1",
            ["KUNNR", "NAME1"],
            [["0000100001", "Acme"], ["0000100001", "Acme"], ["0000100002", "Beta"]],
        )
        customer_profile = profile_file(customer_content, "customers.xlsx")
        customer_sheet = customer_profile["sheets"][0]
        self.assertEqual(customer_sheet["primary_key_columns"], ["KUNNR"])
        self.assertEqual(customer_sheet["duplicate_key_rows"], 2)

        vendor_content = self._workbook_bytes(
            "LFB1",
            ["LIFNR", "BUKRS"],
            [["0000200001", "1000"], ["0000200001", "1000"]],
        )
        vendor_profile = profile_file(vendor_content, "vendors.xlsx")
        vendor_sheet = vendor_profile["sheets"][0]
        self.assertEqual(vendor_sheet["primary_key_columns"], ["LIFNR", "BUKRS"])
        self.assertEqual(vendor_sheet["duplicate_key_rows"], 2)

    def test_potential_business_duplicate_is_reported_for_review(self):
        content = self._workbook_bytes(
            "Customer Import",
            ["Customer Name", "Country", "City", "Tax Number"],
            [
                ["ACME GmbH", "DE", "Berlin", "DE123"],
                ["ACME GmbH.", "DE", "Berlin", "DE123"],
                ["Beta GmbH", "US", "Austin", "US456"],
            ],
        )

        profile = profile_file(content, "customers.xlsx")
        sheet = profile["sheets"][0]
        findings = profile["quality"]["findings"]

        self.assertTrue(sheet["duplicate_business_keys"])
        self.assertTrue(any(f["category"] == "Potential duplicate" for f in findings))

    def test_fuzzy_name_duplicate_is_reported_for_review(self):
        content = self._workbook_bytes(
            "Customer Import",
            ["Customer Name", "Country", "City", "Postal Code"],
            [
                ["Acme Technologies GmbH", "DE", "Berlin", "10115"],
                ["Acme Technology GmbH", "DE", "Berlin", "10115"],
                ["Beta Industries Ltd", "US", "Austin", "78701"],
            ],
        )

        profile = profile_file(content, "customers.xlsx")
        sheet = profile["sheets"][0]
        findings = profile["quality"]["findings"]

        fuzzy_findings = [finding for finding in findings if finding["category"] == "Fuzzy duplicate"]
        self.assertEqual(len(fuzzy_findings), 1)
        self.assertIn("Acme Technologies GmbH", fuzzy_findings[0]["examples"][0]["value"])
        fuzzy_report = sheet["duplicate_business_keys"]
        self.assertTrue(any(report["match"] == "fuzzy name" for report in fuzzy_report))


if __name__ == "__main__":
    unittest.main()
