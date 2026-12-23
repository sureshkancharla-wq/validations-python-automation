import threading
import time
import unittest
from unittest.mock import patch

from fastapi.testclient import TestClient

from app.main import app
from app.services import progress, saves

TEXT = "MATNR,MTART\n1,HALB\n2,HALB\n"


class BackgroundSaveTests(unittest.TestCase):
    def _profile(self, save):
        with patch("app.routers.eda._resolve_project", return_value={"project_id": "p"}), \
                patch("app.routers.eda.eda_store.save_profile", side_effect=save) as saved, \
                patch("app.routers.eda.fill_field_meanings"):
            client = TestClient(app)
            response = client.post("/eda/profile", files={"file": ("a.csv", TEXT)})
            # TestClient runs the background tasks before it returns
            self.assertEqual(response.status_code, 200, response.text)
            body = response.json()
            status = client.get(f"/eda/save-status/{body['saving']['profile_id']}").json()
        return body, status, saved

    def test_profile_comes_back_first_and_is_saved_after(self) -> None:
        body, status, saved = self._profile(lambda *a, **k: {"profile_id": k["profile_id"], "file_hash": "h"})
        self.assertIsNone(body["history"])
        self.assertEqual(body["data"]["sheets"][0]["name"], "Sheet1")
        self.assertEqual(body["saving"]["server"], progress.SERVER_ID)
        profile_id = body["saving"]["profile_id"]
        self.assertEqual(saved.call_args.kwargs["profile_id"], profile_id)
        self.assertEqual(status["data"], {"state": "saved", "history": {"profile_id": profile_id, "file_hash": "h"}})

    def test_a_failed_save_is_reported(self) -> None:
        def broken(*a, **k):
            raise RuntimeError("disk full")
        with self.assertLogs("app.routers.eda", "ERROR"):
            body, status, _ = self._profile(broken)
        self.assertEqual(body["status"], "success")
        self.assertEqual(status["data"], {"state": "failed", "error": "disk full"})

    def test_unknown_id_after_a_restart(self) -> None:
        status = TestClient(app).get("/eda/save-status/nothing").json()
        self.assertIsNone(status["data"])
        self.assertEqual(status["server"], progress.SERVER_ID)

    def test_state_moves_from_saving_to_saved(self) -> None:
        saves.start("x1")
        self.assertEqual(saves.get("x1"), {"state": "saving"})
        saves.finish("x1", {"profile_id": "x1"})
        self.assertEqual(saves.get("x1")["state"], "saved")


class ProfileJobTests(unittest.TestCase):
    def _run(self, files, save=None):
        save = save or (lambda *a, **k: {"profile_id": k["profile_id"], "file_hash": "h"})
        with patch("app.routers.eda._resolve_project", return_value={"project_id": "p"}), \
                patch("app.routers.eda.eda_store.save_profile", side_effect=save) as saved, \
                patch("app.routers.eda.fill_field_meanings") as meanings:
            client = TestClient(app)
            start = client.post("/eda/profile/start", data={"job": "jobA" + str(time.time_ns())}, files=files)
            self.assertEqual(start.status_code, 200, start.text)
            job = start.json()["job"]
            for _ in range(200):          # the job runs in a server thread, not in the request
                result = client.get(f"/eda/profile/result/{job}").json()["data"]
                if result["state"] != "running":
                    break
                time.sleep(0.05)
            for _ in range(200):          # the save comes after the result is ready
                status = client.get(f"/eda/save-status/{start.json()['profile_id']}").json()["data"]
                if status is None or status["state"] != "saving":
                    break
                time.sleep(0.05)
        return start.json(), result, status, saved, meanings

    def test_job_profiles_and_saves_without_the_page(self) -> None:
        start, result, status, saved, meanings = self._run({"file": ("a.csv", TEXT)})
        self.assertEqual(result["state"], "done")
        self.assertEqual(result["profile_id"], start["profile_id"])
        if result.get("saved"):       # saved before it was asked for: History has it, memory does not keep it
            self.assertIsNone(result["profile"])
        else:
            self.assertEqual(result["profile"]["sheets"][0]["name"], "Sheet1")
            self.assertIn("prompt", result)
        self.assertEqual(status["state"], "saved")
        self.assertEqual(saved.call_args.kwargs["profile_id"], start["profile_id"])
        meanings.assert_called_once()

    def test_profile_is_kept_until_it_is_saved(self) -> None:
        release = threading.Event()

        def slow_save(*a, **k):
            release.wait(5)
            return {"profile_id": k["profile_id"], "file_hash": "h"}

        with patch("app.routers.eda._resolve_project", return_value={"project_id": "p"}), \
                patch("app.routers.eda.eda_store.save_profile", side_effect=slow_save), \
                patch("app.routers.eda.fill_field_meanings"):
            client = TestClient(app)
            job = client.post("/eda/profile/start", files={"file": ("a.csv", TEXT)}).json()["job"]
            for _ in range(200):
                result = client.get(f"/eda/jobs/{job}").json()["data"]
                if result["state"] == "done":
                    break
                time.sleep(0.05)
            self.assertEqual(result["profile"]["sheets"][0]["name"], "Sheet1")   # still saving: here in full
            release.set()
            for _ in range(200):
                result = client.get(f"/eda/jobs/{job}").json()["data"]
                if result.get("saved"):
                    break
                time.sleep(0.05)
        self.assertTrue(result["saved"])
        self.assertIsNone(result["profile"])

    def test_unreadable_file_fails_the_job(self) -> None:
        with self.assertLogs("app.routers.eda", "ERROR"):
            _, result, status, saved, _ = self._run({"file": ("a.xlsx", b"not a workbook")})
        self.assertEqual(result["state"], "failed")
        self.assertIn("Excel file format", result["error"])
        self.assertIsNone(status)
        saved.assert_not_called()

    def test_wrong_file_type_is_refused_at_once(self) -> None:
        with patch("app.routers.eda._resolve_project", return_value={"project_id": "p"}):
            r = TestClient(app).post("/eda/profile/start", files={"file": ("a.txt", "x")})
        self.assertEqual(r.status_code, 400)

    def test_unknown_job(self) -> None:
        self.assertIsNone(TestClient(app).get("/eda/profile/result/nothing").json()["data"])


if __name__ == "__main__":
    unittest.main()
