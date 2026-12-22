"""How library changes are recorded: kinds, labels and batches (undoing is checked against the database separately)."""

import unittest

from app.services import rule_history as h


class _Cursor:
    def __init__(self):
        self.rows = []

    def execute(self, sql, params):
        self.rows.append(dict(zip(("batch", "project", "domain", "label", "kind", "rule", "before", "after"), params)))


def _rule(**values):
    return {"rule_id": "r1", "project_id": "p1", "domain": "material_master", "rule_name": "x", "condition_expr": "NOT NULL",
            "is_active": True, **values}


class RecordTests(unittest.TestCase):
    def test_kinds_and_default_labels(self) -> None:
        cur = _Cursor()
        h.record(cur, "create", None, _rule())
        h.record(cur, "update", _rule(), _rule(is_active=False))
        h.record(cur, "update", _rule(is_active=False), _rule())
        h.record(cur, "update", _rule(), _rule(condition_expr="LENGTH <= 4"))
        h.record(cur, "update", _rule(), _rule())                 # nothing changed: not recorded
        h.record(cur, "delete", _rule(), None)
        self.assertEqual([(r["kind"], r["label"]) for r in cur.rows],
                         [("create", "Rule added"), ("strike", "Rule struck off"), ("reactivate", "Rule switched on"),
                          ("update", "Rule edited"), ("delete", "Rule deleted")])
        self.assertEqual(len({r["batch"] for r in cur.rows}), 5)    # each on its own
        self.assertEqual(cur.rows[3]["before"].adapted["condition"], "NOT NULL")   # stored under the API's name

    def test_one_batch_per_action(self) -> None:
        cur = _Cursor()
        with h.batch("Feedback applied (3 lines)") as batch_id:
            h.record(cur, "create", None, _rule(rule_id="a"))
            with h.batch("inner"):                               # nested: stays in the outer batch
                h.record(cur, "update", _rule(rule_id="b"), _rule(rule_id="b", is_active=False))
        h.record(cur, "create", None, _rule(rule_id="c"))
        self.assertEqual([r["batch"] for r in cur.rows][:2], [batch_id, batch_id])
        self.assertEqual({r["label"] for r in cur.rows[:2]}, {"Feedback applied (3 lines)"})
        self.assertNotEqual(cur.rows[2]["batch"], batch_id)


if __name__ == "__main__":
    unittest.main()
