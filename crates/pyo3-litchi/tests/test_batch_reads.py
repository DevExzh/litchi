"""Read the current revision from a batch of OfficeCLI items."""

import unittest

import litchi_py as litchi
from litchi_py.types import BatchItem


class BatchReads(unittest.TestCase):
    def test_interleaved_reads(self) -> None:
        file = litchi.create(litchi.FileFormat.Xlsx)
        items: list[BatchItem] = [
            {"command": "set", "path": "/Sheet1/A1", "props": {"value": "draft"}},
            {"command": "get", "path": "/Sheet1/A1"},
            {"command": "view", "mode": "text"},
            {"command": "set", "path": "/Sheet1/A1", "props": {"value": "final"}},
        ]
        draft = file.batch(items[:1]).file
        for mode in (litchi.BatchMode.Atomic, litchi.BatchMode.BestEffort):
            commit = file.batch(items, mode=mode)
            results = commit.results or []
            self.assertIsNone(results[0].output)
            self.assertEqual(results[1].output, draft.get("/Sheet1/A1"))
            self.assertEqual(results[2].output, draft.view(litchi.ViewMode.Text, json=True))
            self.assertEqual(commit.operations, 2)
            self.assertEqual(commit.file.get("/Sheet1/A1").get("text"), "final")
