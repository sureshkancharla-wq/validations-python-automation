import threading
import time
import unittest
from unittest.mock import patch

from fastapi.testclient import TestClient

from app.main import app
from app.routers import eda


class HeavyQueueTests(unittest.TestCase):
    def test_large_jobs_run_one_at_a_time_in_order(self) -> None:
        running, order, waits = [], [], {}
        lock = threading.Lock()

        def job(name: str) -> None:
            with eda.heavy_slot(name, eda.HEAVY_BYTES, lambda p: waits.setdefault(name, set()).add(p)):
                with lock:
                    running.append(name)
                    self.assertEqual(len(running), 1, "two large jobs ran together")
                    order.append(name)
                time.sleep(0.3)
                with lock:
                    running.remove(name)

        threads = []
        for name in ("a", "b", "c"):
            threads.append(threading.Thread(target=job, args=(name,)))
            threads[-1].start()
            time.sleep(0.05)          # start in this order
        for t in threads:
            t.join(10)
        self.assertEqual(order, ["a", "b", "c"])
        self.assertIn(2, waits["c"])  # c saw itself 2nd in line while a ran
        self.assertEqual(eda._line, [])

    def test_small_jobs_do_not_wait(self) -> None:
        with eda.heavy_slot("big", eda.HEAVY_BYTES, lambda p: None):
            started = time.perf_counter()
            with eda.heavy_slot("small", 1000, lambda p: self.fail("a small job waited")):
                pass
            self.assertLess(time.perf_counter() - started, 0.5)

    def test_ordinals(self) -> None:
        self.assertEqual([eda._ordinal(n) for n in (1, 2, 3, 4, 11, 12, 13, 21, 22, 101)],
                         ["1st", "2nd", "3rd", "4th", "11th", "12th", "13th", "21st", "22nd", "101st"])


class ChecksJobTests(unittest.TestCase):
    def test_checks_run_as_a_server_job(self) -> None:
        item = {"profile_id": "pid", "project_id": "p", "filename": "a.xlsx", "file_size": 10, "file_hash": "h"}
        run = {"run_id": "r1", "summary": {"fields": [{"field": "MATNR", "sheet": "S", "meaning": "Material"}]}}

        async def found(*args):
            return item, b""

        with patch("app.routers.eda._profile_and_upload", side_effect=found), \
                patch("app.routers.eda._check", return_value=run) as check, \
                patch("app.routers.eda.fill_field_meanings"):
            client = TestClient(app)
            start = client.post("/eda/history/pid/prechecks/start",
                                data={"job": "chk" + str(time.time_ns()), "material": "true", "sap_rules": "false"})
            self.assertEqual(start.status_code, 200, start.text)
            for _ in range(100):
                state = client.get(f"/eda/jobs/{start.json()['job']}").json()["data"]
                if state["state"] not in ("running", "queued"):
                    break
                time.sleep(0.05)
        self.assertEqual(state["state"], "done")
        self.assertEqual(state["run"], run)
        self.assertEqual(state["kind"], "checks")
        self.assertEqual(check.call_args.args[:4], (item, b"", True, False))

    def test_checks_start_refuses_nothing_selected(self) -> None:
        r = TestClient(app).post("/eda/history/pid/prechecks/start", data={"material": "false", "sap_rules": "false"})
        self.assertEqual(r.status_code, 400)


if __name__ == "__main__":
    unittest.main()
