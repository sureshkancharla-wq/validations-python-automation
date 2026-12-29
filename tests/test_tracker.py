"""Data trackers: operations, value types, reading an old template, the assistant (LLM mocked), the API, Excel."""

import io
import json
import unittest
from datetime import datetime
from unittest import mock

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from app.main import app
from app.services import ai, tracker as tk, tracker_excel, tracker_store, tracker_template


def _template() -> bytes:
    """An old project's tracker: a title, 'Mock 1' over Planned | Actual, dropdowns from a hidden sheet, colours."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Object Tracker"
    ws["A1"] = "ACME S/4 Migration — Data Object Tracker"
    ws.merge_cells("A1:G1")
    ws["E2"] = "Mock 1"
    ws.merge_cells("E2:F2")
    for c, h in enumerate(["Object", "Owner", "Status", "% Complete", "Planned", "Actual", "Records"], 1):
        ws.cell(3, c, h)
    rows = [("Customer master", "Anna", "Done", 1.0, datetime(2024, 3, 1), datetime(2024, 3, 2), 12000),
            ("Vendor master", "Raj", "In progress", 0.5, datetime(2024, 3, 5), None, 800),
            ("Material master", "Anna", "Blocked", 0.1, datetime(2024, 3, 9), None, 45000)]
    colours = {"Done": "C6EFCE", "In progress": "FFEB9C", "Blocked": "FFC7CE"}
    for r, row in enumerate(rows, 4):
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        ws.cell(r, 3).fill = PatternFill("solid", fgColor=colours[row[2]])
        ws.cell(r, 4).number_format = "0%"
    lists = wb.create_sheet("Lists")
    for i, v in enumerate(["Not started", "In progress", "Done", "Blocked"], 1):
        lists.cell(i, 1, v)
    lists.sheet_state = "hidden"
    dv = DataValidation(type="list", formula1="Lists!$A$1:$A$4")
    ws.add_data_validation(dv)
    dv.add("C4:C200")
    issues = wb.create_sheet("Issues")
    issues.append(["ID", "Issue", "Severity", "Raised on"])
    dv2 = DataValidation(type="list", formula1='"High,Medium,Low"')
    issues.add_data_validation(dv2)
    dv2.add("C2:C100")
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _fake_ai(answer: dict, seen: list | None = None):
    def complete(system, user, **kw):
        if seen is not None:
            seen.append(user)
        return kw["accept"](json.dumps(answer))
    return complete


class OpsTests(unittest.TestCase):
    def setUp(self):
        self.doc = tk.empty("p1", "T")
        tk.apply_ops(self.doc, [{"op": "add_sheet", "sheet": "Objects", "columns": [
            {"name": "Object"}, {"name": "Status", "type": "status", "options": ["Not started", "Done"]},
            {"name": "Target", "type": "date"}, {"name": "Loaded", "type": "number"}]}])

    def test_rows_columns_and_where(self):
        done, skipped = tk.apply_ops(self.doc, [
            {"op": "add_rows", "sheet": "objects", "rows": [{"Object": "Customers", "status": "done", "Target": "31.03.2025"},
                                                            {"Object": "Vendors", "Loaded": "1,200"}, {"Nope": 1}]},
            {"op": "update_rows", "sheet": "Objects", "where": {"Object": "vendors"}, "set": {"Status": "Blocked"}},
            {"op": "add_column", "sheet": "Objects", "name": "Owner", "type": "person", "after": "Object"},
            {"op": "delete_rows", "sheet": "Objects", "where": {"Object": "Customers"}},
            {"op": "explode", "sheet": "Objects"}])
        s = self.doc["sheets"][0]
        self.assertEqual([c["name"] for c in s["columns"]], ["Object", "Owner", "Status", "Target", "Loaded"])
        self.assertEqual(len(s["rows"]), 1)
        row = {c["name"]: s["rows"][0].get(c["key"]) for c in s["columns"]}
        self.assertEqual((row["Object"], row["Status"], row["Loaded"]), ("Vendors", "Blocked", 1200))
        status = tk.column_of(s, "Status")
        self.assertEqual([o["label"] for o in status["options"]], ["Not started", "Done", "Blocked"])
        self.assertEqual(status["options"][2]["color"], "#F8D7DA")          # a new status gets the usual colour
        self.assertIn("added 2 rows", " ".join(done))                        # the row of an unknown column is dropped
        self.assertTrue(any("explode" in x for x in skipped))

    def test_values_follow_the_column_type(self):
        col = lambda t: {"type": t, "options": []}
        self.assertEqual(tk.coerce(col("date"), "31/03/2025"), "2025-03-31")
        self.assertEqual(tk.coerce(col("date"), "TBD"), "TBD")
        self.assertEqual(tk.coerce(col("percent"), "45%"), 45)
        self.assertEqual(tk.coerce(col("check"), "Yes"), True)
        self.assertEqual(tk.coerce(col("text"), 12.0), "12")
        tk.apply_ops(self.doc, [{"op": "update_column", "sheet": "Objects", "column": "Loaded", "type": "text"}])
        self.assertEqual(tk.column_of(self.doc["sheets"][0], "Loaded")["type"], "text")

    def test_page_document_is_checked(self):
        doc = tk.clean({"name": "  X ", "sheets": [{"name": "S", "columns": [{"key": "a", "name": "N", "type": "weird"},
                                                                          {"key": "a", "name": "M", "type": "number"}],
                                                   "rows": [{"_id": "r", "a": "7"}]}]})
        cols = doc["sheets"][0]["columns"]
        self.assertEqual((cols[0]["type"], len({c["key"] for c in cols})), ("text", 2))


class TemplateTests(unittest.TestCase):
    def test_old_tracker_is_recreated(self):
        t = tracker_template.read(_template(), "acme_tracker.xlsx")
        doc = tk.empty("p", "x")
        tk.apply_ops(doc, t["ops"])
        objects, issues = doc["sheets"]
        self.assertEqual([s["name"] for s in doc["sheets"]], ["Object Tracker", "Issues"])   # the hidden list sheet is left out
        cols = {c["name"]: c for c in objects["columns"]}
        self.assertEqual(list(cols), ["Object", "Owner", "Status", "% Complete", "Mock 1 – Planned", "Mock 1 – Actual", "Records"])
        self.assertEqual(cols["Status"]["type"], "status")
        self.assertEqual([o["label"] for o in cols["Status"]["options"]], ["Not started", "In progress", "Done", "Blocked"])
        self.assertEqual((cols["Owner"]["type"], cols["% Complete"]["type"], cols["Mock 1 – Planned"]["type"],
                          cols["Records"]["type"]), ("person", "percent", "date", "number"))
        self.assertEqual(t["colours"][("Object Tracker", "Status", "Blocked")], "#FFC7CE")
        self.assertIn("Data Object Tracker", objects["description"])
        row = {c["name"]: objects["rows"][1].get(c["key"]) for c in objects["columns"]}
        self.assertEqual((row["% Complete"], row["Mock 1 – Planned"]), (50, "2024-03-05"))
        sev = tk.column_of(issues, "Severity")
        self.assertEqual(([o["label"] for o in sev["options"]], tk.column_of(issues, "Raised on")["type"]),
                         (["High", "Medium", "Low"], "date"))
        self.assertTrue(any("hidden sheet Lists" in n for n in t["source"]["notes"]))

    def test_csv_template(self):
        t = tracker_template.read("Object;Status;Owner\nCustomers;Done;Anna\nVendors;Open;Raj\n".encode(), "old.csv")
        self.assertEqual([c["name"] for c in t["ops"][0]["columns"]], ["Object", "Status", "Owner"])
        self.assertEqual(t["ops"][0]["columns"][1]["type"], "status")


class CreateTests(unittest.TestCase):
    def test_template_adapted_by_the_assistant(self):
        seen: list = []
        answer = {"summary": "Adapted to Globex", "questions": [{"question": "How many mock loads?", "choices": ["2", "3"]}],
                  "ops": [{"op": "add_rows", "sheet": "Object Tracker", "rows": [{"Object": "Business partner"}]},
                          {"op": "add_column", "sheet": "Object Tracker", "name": "Mock 2 – Planned", "type": "date",
                           "after": "Mock 1 – Actual"}]}
        with mock.patch.object(ai, "complete", _fake_ai(answer, seen)):
            doc, out = tk.create("p", "Globex", "Globex tracker", "S/4 for Globex",
                                 tracker_template.read(_template(), "acme.xlsx"), keep_rows=False)
        objects = doc["sheets"][0]
        self.assertEqual(len(objects["rows"]), 1)                       # old rows not kept, the new one added
        self.assertIn("Mock 2 – Planned", [c["name"] for c in objects["columns"]])
        self.assertEqual(tk.column_of(objects, "Status")["options"][3]["color"], "#FFC7CE")   # template colour kept
        self.assertEqual([q["question"] for q in doc["questions"]], ["How many mock loads?"])
        self.assertTrue(out["ai"])
        self.assertIn("OLD TEMPLATE", seen[0])
        self.assertIn("Customer master", seen[0])                       # examples of the old rows reach the assistant

    def test_without_ai_the_standard_tracker(self):
        def unavailable(*a, **kw):
            raise ai.AIUnavailable("no keys")
        with mock.patch.object(ai, "complete", unavailable):
            doc, out = tk.create("p", "", "T", "customers and vendors", None, keep_rows=False)
        self.assertEqual([s["name"] for s in doc["sheets"]], ["Objects", "Issues", "Load cycles"])
        self.assertTrue(doc["questions"])
        self.assertIn("not available", out["notice"])

    def test_answers_go_to_the_assistant_once(self):
        doc = tk.empty("p", "T")
        tk.apply_ops(doc, tk.default_ops())
        tk.merge_questions(doc, [{"question": "Which objects?"}])
        q = doc["questions"][0]
        tk.answer_questions(doc, {q["id"]: "Customers, Vendors"})
        seen: list = []
        answer = {"summary": "Added objects", "ops": [{"op": "add_rows", "sheet": "Objects", "rows": [
            {"Object": "Customers"}, {"Object": "Vendors"}]}], "questions": [{"question": "Which objects?"}]}
        with mock.patch.object(ai, "complete", _fake_ai(answer, seen)):
            out = tk.run_ai(doc, "P")
        self.assertIn("A: Customers, Vendors", seen[0])
        self.assertEqual(doc["questions"][0]["status"], "done")
        self.assertEqual(len(doc["questions"]), 1)                     # the same question is not asked again
        self.assertEqual(out["changes"], ["Objects: added 2 rows"])


class ApiTests(unittest.TestCase):
    def setUp(self):
        self.store = mock.patch.object(tracker_store, "store", tracker_store.MemoryStore())
        self.store.start()
        self.configured = mock.patch.object(ai, "configured", lambda: ["bedrock"])
        self.configured.start()
        self.c = TestClient(app)

    def tearDown(self):
        mock.patch.stopall()

    def test_flow(self):
        answer = {"summary": "ok", "ops": [], "questions": [{"question": "Go-live date?"}]}
        with mock.patch.object(ai, "complete", _fake_ai(answer)):
            r = self.c.post("/tracker/create", data={"name": "", "project_id": "p1", "purpose": "S/4", "keep_rows": "true"},
                            files={"file": ("acme.xlsx", _template())})
        self.assertEqual(r.status_code, 200, r.text)
        doc = r.json()["data"]
        tid = doc["id"]
        self.assertEqual((doc["name"], doc["version"], len(doc["sheets"][0]["rows"])), ("acme", 1, 3))
        self.assertEqual(self.c.get("/tracker/list?project_id=p1").json()["data"][0]["open_questions"], 1)

        doc["sheets"][0]["rows"][0][doc["sheets"][0]["columns"][0]["key"]] = "Customer BP"
        r = self.c.put(f"/tracker/{tid}", json={"doc": doc, "version": 1})
        self.assertEqual(r.json()["data"]["version"], 2)
        self.assertEqual(self.c.put(f"/tracker/{tid}", json={"doc": doc, "version": 1}).status_code, 409)   # stale

        q = r.json()["data"]["questions"][0]
        answer = {"summary": "Go-live noted", "ops": [{"op": "update_sheet", "sheet": "Object Tracker",
                                                       "description": "Go-live 1 April"}], "questions": []}
        with mock.patch.object(ai, "complete", _fake_ai(answer)):
            r = self.c.post(f"/tracker/{tid}/assistant", json={"answers": {q["id"]: "1 April"}, "version": 2})
        self.assertEqual(r.status_code, 200, r.text)
        self.assertEqual((r.json()["data"]["version"], r.json()["data"]["sheets"][0]["description"]), (3, "Go-live 1 April"))
        self.assertEqual(self.c.post(f"/tracker/{tid}/assistant", json={"version": 3}).status_code, 400)

        versions = self.c.get(f"/tracker/{tid}/versions").json()["data"]
        self.assertEqual([v["version"] for v in versions], [3, 2, 1])
        r = self.c.post(f"/tracker/{tid}/restore/1")
        self.assertEqual((r.json()["data"]["version"], r.json()["data"]["sheets"][0]["rows"][0][doc["sheets"][0]["columns"][0]["key"]]),
                         (4, "Customer master"))

        x = self.c.get(f"/tracker/{tid}/excel")
        wb = load_workbook(io.BytesIO(x.content))
        self.assertEqual(wb.sheetnames, ["Overview", "Object Tracker", "Issues"])
        ws = wb["Object Tracker"]
        self.assertEqual(ws["A1"].value, "Object")
        self.assertEqual(ws["D3"].value, 0.5)                            # percent as an Excel percent
        self.assertTrue(any("C2" in str(dv.sqref) for dv in ws.data_validations.dataValidation))

        self.assertEqual(self.c.delete(f"/tracker/{tid}").status_code, 200)
        self.assertEqual(self.c.get(f"/tracker/{tid}").status_code, 404)

    def test_ai_down_on_change(self):
        doc, _ = tk.create("p1", "", "T", "", None, keep_rows=False, use_ai=False)
        doc = tracker_store.store.save(doc, "created")

        def unavailable(*a, **kw):
            raise ai.AIUnavailable("no keys")
        with mock.patch.object(ai, "complete", unavailable):
            r = self.c.post(f"/tracker/{doc['id']}/assistant", json={"instruction": "add a column"})
        self.assertEqual(r.status_code, 503)

    def test_page(self):
        self.assertIn("Data Tracker", self.c.get("/data-tracker").text)


class ExcelTests(unittest.TestCase):
    def test_long_lists_go_to_a_hidden_sheet(self):
        doc = tk.empty("p", "T")
        tk.apply_ops(doc, [{"op": "add_sheet", "sheet": "S", "columns": [
            {"name": "Object", "type": "choice", "options": [f"Option number {i}" for i in range(40)]}]},
            {"op": "add_rows", "sheet": "S", "rows": [{"Object": "Option number 3"}]}])
        wb = load_workbook(io.BytesIO(tracker_excel.build(doc)))
        self.assertIn("Lists", wb.sheetnames)
        self.assertEqual(wb["Lists"].sheet_state, "hidden")


if __name__ == "__main__":
    unittest.main()
