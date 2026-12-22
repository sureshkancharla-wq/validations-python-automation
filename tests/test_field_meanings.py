"""SAP meanings of fields the built-in dictionary does not know: asked from the AI once, stored, shown in the report."""
import json
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from app.services import field_meanings as fm
from app.utils import precheck_report_excel as rx


class FakeTable:
    """Stands in for the database table."""

    def __init__(self, rows=None):
        self.rows = {fm.key(r["column"]): r for r in rows or []}

    def load(self, columns):
        out = {}
        for c in columns:
            r = self.rows.get(fm.key(c))
            if r:
                out[fm.key(c)] = {"technical_name": r.get("technical_name", ""), "table_name": r.get("table", ""),
                                  "meaning": r.get("meaning", ""), "source": r.get("source", "ai")}
        return out

    def save(self, rows, source="ai"):
        for r in rows:
            k = fm.key(r["column"])
            if self.rows.get(k, {}).get("source") == "user" and source != "user":
                continue
            self.rows[k] = {**r, "source": source}
        return len(rows)


def answer(known):
    """An AI that knows the given headers and nothing else."""
    calls = []

    def ask(system, user):
        calls.append(user)
        asked = [line[2:].split("  (sheet")[0] for line in user.splitlines() if line.startswith("- ")]
        return fm.parse(json.dumps({"fields": [{"column": c, **known.get(c, {})} for c in asked]}))
    return ask, calls


class MeaningTests(unittest.TestCase):
    def setUp(self):
        self.table = FakeTable()
        for name in ("load", "save"):
            p = patch.object(fm, name, getattr(self.table, name))
            p.start()
            self.addCleanup(p.stop)

    def test_built_in_meaning_comes_first_and_is_not_asked(self):
        ask, calls = answer({})
        self.assertEqual(fm.fill([("MATNR", "MARA"), ("MAKTX2", "MAKT")], ask), 0)
        self.assertEqual(calls, [])
        self.assertEqual(fm.meanings(["MATNR"])["MATNR"], "MARA: Material number")

    def test_unknown_fields_are_asked_once_and_stored(self):
        ask, calls = answer({"VPSTA": {"technical_name": "VPSTA", "table": "MARA", "meaning": "Maintenance status of complete material"},
                             "Revision Valid From": {"technical_name": "AEDAT", "table": "MARA", "meaning": "Revision valid-from date"}})
        found = fm.fill([("VPSTA", "MARA_MAKT"), ("Revision Valid From", "MARA_MAKT"), ("Odd Col", "MARA_MAKT"),
                         ("VPSTA", "Basic Data")], ask)
        self.assertEqual(found, 2)
        self.assertEqual(len(calls), 1)
        self.assertIn("- VPSTA  (sheet MARA_MAKT)", calls[0])
        self.assertEqual(calls[0].count("VPSTA"), 1)              # the same header on two sheets is asked once
        shown = fm.meanings(["VPSTA", "Revision Valid From", "Odd Col"])
        self.assertEqual(shown["VPSTA"], "MARA-VPSTA: Maintenance status of complete material (AI)")
        self.assertEqual(shown["Revision Valid From"], "MARA-AEDAT: Revision valid-from date (AI)")
        self.assertEqual(shown["Odd Col"], "")                     # unknown stays empty ...
        fm.fill([("VPSTA", "x"), ("Odd Col", "x"), ("revision valid from", "x")], ask)
        self.assertEqual(len(calls), 1)                            # ... and nothing is asked a second time

    def test_a_meaning_typed_by_the_user_is_kept(self):
        fm.save([{"column": "PSTAT", "meaning": "Maintenance status"}], source="user")
        fm.save([{"column": "PSTAT", "meaning": "something else"}])
        self.assertEqual(fm.meanings(["PSTAT"])["PSTAT"], "Maintenance status")

    def test_no_ai_leaves_fields_to_ask_later(self):
        def down(system, user):
            raise RuntimeError("no provider")
        self.assertEqual(fm.fill([("VPSTA", "MARA")], down), 0)
        self.assertEqual(fm.missing(["VPSTA"]), ["VPSTA"])

    def test_answer_parsing(self):
        self.assertEqual(fm.parse('```json\n{"fields": [{"column": "A", "meaning": "x"}, {"meaning": "no column"}]}\n```'),
                         [{"column": "A", "meaning": "x"}])
        with self.assertRaises(ValueError):
            fm.parse('{"rules": []}')


class ReportColumnTests(unittest.TestCase):
    def test_field_summary_shows_the_stored_meaning(self):
        ws = Workbook().active
        field = {"sheet": "MARA_MAKT", "field": "VPSTA", "rows": 10, "filled": 10, "blank": 0, "zero": 0, "distinct": 3,
                 "meaning": "MARA-VPSTA: Maintenance status"}
        rx._field_summary_sheet(ws, "sub", [field, {**field, "field": "MATNR", "meaning": None}], None)
        values = [[c.value for c in row] for row in ws.iter_rows()]
        self.assertTrue(any(r[2] == "VPSTA" and r[3] == "MARA-VPSTA: Maintenance status" for r in values))
        self.assertTrue(any(r[2] == "MATNR" and r[3] == "MARA: Material number" for r in values))


class TableContentTests(unittest.TestCase):
    def test_every_column_of_a_profile_is_listed_with_its_sheet(self):
        profile = {"sheets": [{"name": "MARA_MAKT", "columns": [{"name": "MATNR"}, {"name": "KZUMW"}, {"name": " "}]},
                              {"name": "Basic Data", "columns": [{"name": "Cons Indicator"}]}]}
        self.assertEqual(fm.profile_pairs(profile),
                         [("MATNR", "MARA_MAKT"), ("KZUMW", "MARA_MAKT"), ("Cons Indicator", "Basic Data")])

    def test_built_in_fields_are_copied_into_the_table_with_their_aliases(self):
        class Cursor:
            rows = []

            def executemany(self, sql, rows):
                self.rows = rows
        cur = Cursor()
        fm._seed_builtin(cur)
        by_key = {r[0]: r for r in cur.rows}
        self.assertEqual(by_key["MATNR"][2:], ("MATNR", "MARA", "Material number"))
        self.assertEqual(by_key["MAKTX2"][2:], ("MAKTX", "MAKT", "Material description"))   # alias of MAKTX
        self.assertGreaterEqual(len(by_key), len(fm.sap_fields.FIELDS))


if __name__ == "__main__":
    unittest.main()
