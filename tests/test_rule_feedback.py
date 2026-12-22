"""Bulk feedback from pasted text: full strike → strike off, partial strike → update, unknown line → create."""

import unittest
from unittest.mock import AsyncMock, patch

from fastapi.testclient import TestClient

from app.main import app
from app.services import rule_feedback as f

_LIBRARY = [
    {"rule_id": "a", "rule_name": "Material type must be filled", "field_name": "MTART", "condition": "NOT NULL",
     "is_active": True, "error_number": "MM-001", "project_id": "p1"},
    {"rule_id": "b", "rule_name": "Material type allowed values", "field_name": "MTART", "condition": "MTART IN ('HALB','FERT','ROH')",
     "is_active": True, "error_number": "MM-002", "expected_value": "HALB, FERT, ROH", "project_id": "p1"},
    {"rule_id": "c", "rule_name": "Gross weight must not be negative", "field_name": "BRGEW", "condition": "BRGEW >= 0",
     "is_active": False, "error_number": "MM-003", "project_id": "p1"},
    {"rule_id": "d", "rule_name": "Base unit of measure is filled", "field_name": "MEINS", "condition": "NOT NULL",
     "is_active": True, "error_number": "MM-004", "project_id": "p1"},
]
_TEXT = """1. ~~Material type must be filled~~
- MM-002 Material type allowed values: HALB, FERT, ~~ROH~~
Gross weight must not be negative
Base unit of measure is filled ~~only for ROH~~
Net weight must not exceed gross weight
~~Old rule nobody knows~~
"""


class ParseTests(unittest.TestCase):
    def test_struck_parts_bullets_and_combining_strokes(self) -> None:
        lines = f.parse(_TEXT + "\n\n   \nBase unit R\u0336O\u0336H\u0336 check")
        self.assertEqual(len(lines), 7)
        self.assertEqual((lines[0].full, lines[0].text), (True, "Material type must be filled"))
        self.assertEqual((lines[1].full, lines[1].struck, lines[1].kept),
                         (False, ["ROH"], "MM-002 Material type allowed values: HALB, FERT"))
        self.assertEqual((lines[6].struck, lines[6].kept), (["ROH"], "Base unit check"))

    def test_lines_match_by_number_or_similar_name_once(self) -> None:
        lines = f.parse("MM-003\nmaterial type must be filled in\nMaterial type must be filled\nSomething else entirely")
        found = {n: rule["rule_id"] for n, (rule, _) in f.match(lines, _LIBRARY).items()}
        self.assertEqual(found, {1: "c", 3: "a"})      # the exact name wins, each rule answers one line


class PlanTests(unittest.TestCase):
    def test_actions_for_each_kind_of_line(self) -> None:
        plan = {a["line"]: a for a in f.plan(f.parse(_TEXT), _LIBRARY)}
        self.assertEqual({n: a["action"] for n, a in plan.items()},
                         {1: "strike", 2: "update", 3: "reactivate", 4: "update", 5: "create", 6: "skip"})
        self.assertEqual(plan[2]["after"]["condition"], "MTART IN ('HALB', 'FERT')")   # done without the AI
        self.assertEqual(plan[2]["after"]["expected_value"], "HALB, FERT")
        self.assertFalse(plan[2]["needs_ai"])
        self.assertTrue(plan[4]["needs_ai"] and plan[5]["needs_ai"])

    def test_unchanged_lines_and_already_struck_rules(self) -> None:
        plan = f.plan(f.parse("MM-004 Base unit of measure is filled\n~~Gross weight must not be negative~~"), _LIBRARY)
        self.assertEqual([(a["action"], a["note"]) for a in plan],
                         [("none", "Same as the saved rule."), ("none", "Already struck off.")])

    def test_quick_update_only_when_struck_values_are_in_the_list(self) -> None:
        rule = _LIBRARY[1]
        self.assertIsNone(f.quick_update(rule, f.parse("Material type allowed values ~~VERP~~")[0]))
        self.assertIsNone(f.quick_update(rule, f.parse("~~HALB, FERT,~~ ~~ROH~~ allowed")[0]))   # nothing left


class EndpointTests(unittest.TestCase):
    def setUp(self) -> None:
        self.client = TestClient(app)
        self.patches = [patch("app.routers.rules._resolve_project", return_value={"project_id": "p1"}),
                        patch("app.routers.rules._library_rules", return_value=[dict(r) for r in _LIBRARY])]
        for p in self.patches:
            p.start()

    def tearDown(self) -> None:
        for p in self.patches:
            p.stop()

    def test_plan_asks_the_ai_only_for_free_text_changes(self) -> None:
        async def llm(_, message):
            if "marked up saved validation rules" in message:
                return [{"ref": 4, "rule_name": "Base unit of measure is filled", "field_name": "MEINS", "condition": "NOT NULL"}]
            return [{"ref": "5", "rule_name": "Net weight not above gross", "field_name": "NTGEW", "condition": "NTGEW <= BRGEW",
                     "severity": "high"}]
        with patch("app.routers.rules._call_llm_for_rules", AsyncMock(side_effect=llm)) as mock:
            body = self.client.post("/rules/feedback/plan", json={"domain": "material_master", "text": _TEXT}).json()
        self.assertEqual(mock.await_count, 2)
        actions = {a["line"]: a for a in body["data"]}
        self.assertEqual(actions[4]["action"], "none")            # the AI found nothing to change
        self.assertEqual(actions[5]["after"]["condition"], "NTGEW <= BRGEW")
        self.assertEqual(body["counts"], {"strike": 1, "update": 1, "create": 1, "reactivate": 1, "none": 1, "skip": 1})

    def test_plan_without_the_ai_still_strikes_and_updates_lists(self) -> None:
        with patch("app.routers.rules._call_llm_for_rules", AsyncMock(side_effect=Exception("down"))):
            body = self.client.post("/rules/feedback/plan", json={"domain": "material_master", "text": _TEXT}).json()
        actions = {a["line"]: a["action"] for a in body["data"]}
        self.assertEqual(actions, {1: "strike", 2: "update", 3: "reactivate", 4: "skip", 5: "skip", 6: "skip"})

    def test_apply_carries_out_the_confirmed_actions(self) -> None:
        with patch("app.routers.rules.rules_service") as service:
            service.get_rule.side_effect = lambda rid: next((dict(r) for r in _LIBRARY if r["rule_id"] == rid), None)
            service.list_rules.return_value = [dict(r) for r in _LIBRARY]
            service.bulk_create_rules.side_effect = lambda rules: rules
            body = self.client.post("/rules/feedback/apply", json={"domain": "material_master", "actions": [
                {"action": "strike", "rule_id": "a"}, {"action": "reactivate", "rule_id": "c"},
                {"action": "update", "rule_id": "b", "after": {"condition": "MTART IN ('HALB','FERT')", "is_active": False}},
                {"action": "create", "after": {"rule_name": "Net weight not above gross", "field_name": "NTGEW",
                                               "condition": "NTGEW <= BRGEW"}},
                {"action": "strike", "rule_id": "elsewhere"}, {"action": "none", "rule_id": "d"}]}).json()
        self.assertEqual(body["data"], {"strike": 1, "reactivate": 1, "update": 1, "create": 1})
        calls = [c.args for c in service.update_rule.call_args_list]
        self.assertEqual(calls, [("a", {"is_active": False}), ("c", {"is_active": True}),
                                 ("b", {"condition": "MTART IN ('HALB','FERT')"})])     # an update cannot switch a rule off
        created = service.bulk_create_rules.call_args.args[0][0]
        self.assertEqual((created["error_number"], created["project_id"], created["domain"]), ("MM-005", "p1", "material_master"))


if __name__ == "__main__":
    unittest.main()
