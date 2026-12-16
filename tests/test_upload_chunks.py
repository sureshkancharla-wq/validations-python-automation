import io
import tempfile
import unittest
import uuid
from pathlib import Path
from unittest.mock import patch

from fastapi import FastAPI
from fastapi.testclient import TestClient
from openpyxl import Workbook

from app.routers import upload
from app.services import storage


class ChunkedUploadTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        root = Path(self.temp_dir.name)
        self.chunk_dir = root / "chunks"
        self.upload_dir = root / "uploads"
        self.chunk_dir.mkdir()
        self.upload_dir.mkdir()
        self.metadata_file = root / "metadata.json"

        self.chunk_dir_patch = patch.object(upload, "UPLOAD_CHUNK_DIR", self.chunk_dir)
        self.upload_dir_patch = patch.object(storage, "UPLOAD_DIR", self.upload_dir)
        self.metadata_patch = patch.object(storage, "METADATA_FILE", self.metadata_file)
        self.chunk_dir_patch.start()
        self.upload_dir_patch.start()
        self.metadata_patch.start()

        app = FastAPI()
        app.include_router(upload.router)
        self.client = TestClient(app)

    def tearDown(self):
        self.metadata_patch.stop()
        self.upload_dir_patch.stop()
        self.chunk_dir_patch.stop()
        self.temp_dir.cleanup()

    @staticmethod
    def _xlsx_bytes():
        workbook = Workbook()
        workbook.active.append(["Material", "Quantity"])
        workbook.active.append(["M-100", 12])
        content = io.BytesIO()
        workbook.save(content)
        return content.getvalue()

    def test_chunks_are_reassembled_and_stored(self):
        content = self._xlsx_bytes()
        part_size = max(1, len(content) // 3)
        chunks = [content[i:i + part_size] for i in range(0, len(content), part_size)]
        upload_id = uuid.uuid4().hex

        for index, chunk_data in enumerate(chunks):
            response = self.client.post(
                "/files/upload/chunk",
                data={
                    "upload_id": upload_id,
                    "filename": "large.xlsx",
                    "chunk_index": str(index),
                    "total_chunks": str(len(chunks)),
                },
                files={"chunk": ("large.xlsx", chunk_data)},
            )
            self.assertEqual(response.status_code, 200, response.text)

        response = self.client.post(
            "/files/upload/complete",
            json={
                "upload_id": upload_id,
                "filename": "large.xlsx",
                "total_chunks": len(chunks),
            },
        )

        self.assertEqual(response.status_code, 200, response.text)
        metadata = response.json()["data"]
        stored_path = next(self.upload_dir.iterdir())
        self.assertEqual(stored_path.read_bytes(), content)
        self.assertEqual(metadata["file_size_bytes"], len(content))
        self.assertEqual(metadata["sheet_names"], ["Sheet"])
        self.assertFalse((self.chunk_dir / upload_id).exists())

    def test_complete_rejects_missing_chunks(self):
        upload_id = uuid.uuid4().hex
        response = self.client.post(
            "/files/upload/chunk",
            data={
                "upload_id": upload_id,
                "filename": "large.xlsx",
                "chunk_index": "0",
                "total_chunks": "2",
            },
            files={"chunk": ("large.xlsx", b"first")},
        )
        self.assertEqual(response.status_code, 200, response.text)

        response = self.client.post(
            "/files/upload/complete",
            json={
                "upload_id": upload_id,
                "filename": "large.xlsx",
                "total_chunks": 2,
            },
        )

        self.assertEqual(response.status_code, 400)
        self.assertIn("missing chunks", response.json()["detail"])


if __name__ == "__main__":
    unittest.main()
