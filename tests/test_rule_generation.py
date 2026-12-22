import re
import unittest
from unittest.mock import AsyncMock, patch

from fastapi import HTTPException
from fastapi.testclient import TestClient

from app.main import app
from app.services import rule_generation as g

_COLUMNS = [f"FIELD{i}" for i in range(23)] + ["NTGEW", "GEWEI"]
_PROFILE = "DATA PROFILE of a.xlsx\n\n" + "\n".join(
    ['### Sheet "MARA" — 100 rows × 25 columns', "RELATIONSHIPS found between columns:",
     "* GEWEI is filled when NTGEW is → IF NTGEW <> 0 THEN GEWEI IS NOT NULL"]
    + [f"- {c} | code | filled 100% | 9 distinct" for c in _COLUMNS])


def _rule(**values) -> dict:
    return {"rule_name": "Name", "description": "", "field_name": "FIELD1", "table_name": "MARA", "rule_type": "format",
            "condition": "LENGTH <= 4", "expected_value": "", "severity": "high", **values}


def _generate(llm, **body) -> tuple[int, dict, AsyncMock]:
    with patch("app.routers.rules._call_llm_for_rules", llm):
        response = TestClient(app).post("/rules/generate", json={"domain": "material_master", "prompt": "rules for all columns", **body})
    return response.status_code, response.json(), llm


class PlanTests(unittest.TestCase):
    def _plan(self, prompt: str, count: int = 0) -> list[g.Call]:
        block = _PROFILE[_PROFILE.index("###"):]
        return g.plan_profile_calls("REQUEST", "HEADER", [("MARA", block)], prompt, count)

    def test_every_column_is_covered_once_plus_a_call_across_columns(self) -> None:
        calls = self._plan("generate rules")
        self.assertEqual(len(calls), 4)
        asked = [m for c in calls[:-1] for m in re.findall(r"^- (\w+) \|", c.message, re.M)]
        self.assertEqual(asked, _COLUMNS)
        self.assertIn("IF NTGEW <> 0", calls[-1].message)
        self.assertNotIn("IF NTGEW <> 0", calls[0].message)

    def test_only_the_columns_the_user_names(self) -> None:
        calls = self._plan("check the net weight")
        self.assertEqual(re.findall(r"^- (\w+) \|", calls[0].message, re.M), ["NTGEW"])
        self.assertEqual(len(calls), 1)

    def test_requested_number_is_shared_over_the_calls(self) -> None:
        self.assertIn("Return the 5 most valuable", self._plan("", 20)[0].message)

    def test_without_a_profile_the_sub_topics_are_shared(self) -> None:
        topics = ["A", "B", "C", "D", "E"]
        self.assertEqual(len(g.plan_general_calls("R", topics, "material rules", 0)), 3)
        self.assertEqual(len(g.plan_general_calls("R", topics, "check MATNR", 0)), 1)


class CleanUpTests(unittest.TestCase):
    def test_conditions_the_runner_accepts(self) -> None:
        columns = ["FIELD1", "NTGEW", "BRGEW", "GEWEI", "MATNR", "WERKS", "MTART"]
        examples = re.search(r"CONDITION LANGUAGE.*?Parts can be", g.SYSTEM_PROMPT, re.S).group(0)
        conditions = [c.strip() for line in examples.splitlines()[1:-1] for c in re.split(r"\s{4,}", line.split("   (")[0])
                      if c.strip()]
        self.assertGreater(len(conditions), 12)
        for condition in conditions:
            condition = condition.split(";")[0]
            if condition.startswith("other columns"):
                continue
            rule = g.clean_rule(_rule(condition=condition))
            self.assertEqual(g.condition_problem(rule, columns), "", condition)

    def test_conditions_that_cannot_run(self) -> None:
        for condition in ("", "must be a valid code", "REGEX MATCH ^[A-", "NTGEW <= NOSUCH"):
            self.assertTrue(g.condition_problem(g.clean_rule(_rule(condition=condition)), ["FIELD1", "NTGEW"]), condition)

    def test_pattern_given_as_expected_value(self) -> None:
        rule = g.clean_rule(_rule(condition="REGEX MATCH", expected_value="^[A-Z]{2}$", severity="URGENT", rule_type="Other"))
        self.assertEqual((rule["condition"], rule["severity"], rule["rule_type"]), ("REGEX MATCH ^[A-Z]{2}$", "medium", "custom"))
        self.assertIsNone(g.clean_rule({"rule_name": "no field"}))
        self.assertIsNone(g.clean_rule("text"))

    def test_repeats_and_saved_rules_are_left_out(self) -> None:
        rules = [g.clean_rule(r) for r in (
            _rule(), _rule(rule_name="Again", condition="FIELD1  length <= 4"), _rule(condition="NOT NULL"),
            _rule(condition="REGEX MATCH ^a$"), _rule(condition="REGEX MATCH ^A$"))]
        kept, known, _, _ = g.merge(rules, [{"field_name": "FIELD1", "condition": "FIELD1 IS NOT NULL"}])
        self.assertEqual([r["condition"] for r in kept], ["LENGTH <= 4", "REGEX MATCH ^a$", "REGEX MATCH ^A$"])
        self.assertEqual(known, 1)

    def test_limit_keeps_the_most_severe_and_numbers_continue(self) -> None:
        rules = [g.clean_rule(_rule(severity=s, rule_name=s)) for s in ("low", "critical", "medium", "high")]
        kept = g.limit(rules, 2)
        self.assertEqual([r["severity"] for r in kept], ["critical", "high"])
        g.number(kept, "material_master", [{"error_number": "MM-041"}, {"error_number": "OLD"}])
        self.assertEqual([r["error_number"] for r in kept], ["MM-042", "MM-043"])


class EndpointTests(unittest.TestCase):
    def test_every_part_adds_its_rules(self) -> None:
        async def llm(_, message):
            return [_rule(field_name=c, rule_name=c) for c in re.findall(r"^- (\w+) \|", message, re.M)]
        status, body, _ = _generate(AsyncMock(side_effect=llm), data_profile=_PROFILE)
        self.assertEqual(status, 200)
        self.assertEqual([r["field_name"] for r in body["data"]], _COLUMNS)
        self.assertEqual({r["sheet_name"] for r in body["data"]}, {"MARA"})
        self.assertEqual(body["failed_sheets"], [])

    def test_a_failed_part_is_named_and_the_rest_is_kept(self) -> None:
        async def llm(_, message):
            if "- FIELD12 " in message and "one column" in message:
                raise HTTPException(503, "down")
            return [_rule()]
        _, body, _ = _generate(AsyncMock(side_effect=llm), data_profile=_PROFILE)
        self.assertEqual(body["failed_sheets"], ["MARA (2/3)"])
        self.assertEqual(len(body["data"]), 1)

    def test_all_parts_failing_is_an_error(self) -> None:
        self.assertEqual(_generate(AsyncMock(side_effect=HTTPException(503, "down")), data_profile=_PROFILE)[0], 503)

    def test_unusable_condition_is_repaired_or_marked(self) -> None:
        async def llm(_, message):
            if message.startswith("Columns of the file") or "cannot be run" in message[:200]:
                return [_rule(rule_name="Fixable", condition="LENGTH <= 9")]
            return [_rule(rule_name="Fixable", condition="must be short"), _rule(rule_name="Hopeless", condition="ask the plant")]
        _, body, _ = _generate(AsyncMock(side_effect=llm), data_profile=_PROFILE, prompt="check FIELD1")
        notes = {r["rule_name"]: (r["condition"], bool(r["check_note"])) for r in body["data"]}
        self.assertEqual(notes, {"Fixable": ("LENGTH <= 9", False), "Hopeless": ("ask the plant", True)})
        self.assertEqual(body["not_runnable"], 1)

    def test_long_profiles_are_accepted(self) -> None:
        status, _, _ = _generate(AsyncMock(return_value=[_rule()]), data_profile=_PROFILE + " " * 90_000)
        self.assertEqual(status, 200)


class SaveTwiceTests(unittest.TestCase):
    """Saving a rule that the library already has must not add a copy with another error number."""

    def test_rule_already_saved_is_skipped(self):
        library = [{"rule_id": "1", "field_name": "MATNR", "condition": "NOT NULL", "error_number": "MM-001", "is_active": True},
                   {"rule_id": "2", "field_name": "VOLEH", "condition": "EXISTS IN T006", "error_number": "MM-002", "is_active": False}]
        rules = [{"rule_name": "a", "field_name": "MATNR", "condition": "matnr is not null", "error_number": "MM-007"},
                 {"rule_name": "b", "field_name": "VOLEH", "condition": "EXISTS IN  T006", "error_number": "MM-008"},
                 {"rule_name": "c", "field_name": "BRGEW", "condition": "BRGEW >= 0", "error_number": "MM-009"},
                 {"rule_name": "c again", "field_name": "BRGEW", "condition": "BRGEW >= 0", "error_number": "MM-010"},
                 {"rule_name": "d", "field_name": "MATNR", "condition": "NOT NULL", "updates": {"rule_id": "1"}}]
        kept, skipped = g.drop_saved(rules, library)
        self.assertEqual([r["rule_name"] for r in kept], ["c", "d"])
        self.assertEqual([(r["rule_name"], r["saved_as"], r["saved_active"]) for r in skipped],
                         [("a", "MM-001", True), ("b", "MM-002", False), ("c again", "", True)])

    def test_clashing_numbers_move_to_the_next_free_one(self):
        library = [{"error_number": "MM-001"}, {"error_number": "MM-004"}]
        rules = [{"error_number": "MM-001"}, {"error_number": "MM-002"}, {"error_number": "MM-002"}, {}]
        g.free_numbers(rules, "material_master", library)
        self.assertEqual([r["error_number"] for r in rules], ["MM-005", "MM-002", "MM-006", "MM-007"])


if __name__ == "__main__":
    unittest.main()
