"""Batch write tools and the trusted-database list, against the same fake COM
object model as test_profile_documents (imported from there, which also
installs the pywin32 stand-ins before notes_mcp is imported).

Run with `python -m unittest discover -s tests` from the repo root.
"""

from __future__ import annotations

import os
import unittest
from unittest import mock

from test_profile_documents import FakeBackend, FakeDB, FakeDoc, FakeItem

from mcp.server.mcpserver import Elicit
from mcp.server.mcpserver.exceptions import ToolError

from notes_mcp import server as srv
from notes_mcp.notes_backend import NotesConnectionError
from notes_mcp.tools import write


def _db(*docs):
    return FakeDB([("x", d) for d in docs])


def _doc(unid, **items):
    return FakeDoc("", {"Form": "dblink", **items}, unid=unid)


class UpdateDocumentsTests(unittest.TestCase):
    def test_writes_every_document_with_its_own_fields(self):
        a, b = _doc("A"), _doc("B")
        result = write.update_documents(
            FakeBackend(_db(a, b)),
            "srv",
            "db.nsf",
            [{"unid": "A", "fields": {"wiflo_migration": "Y"}}, {"unid": "B", "fields": {"code": 3}}],
        )
        self.assertEqual(a.writes, [("wiflo_migration", "Y")])
        self.assertEqual(b.writes, [("code", 3)])
        self.assertEqual((a.saved, a.computed, b.saved), (1, 1, 1))
        self.assertEqual((result["total"], result["succeeded"], result["failed"]), (2, 2, 0))
        self.assertEqual([r["unid"] for r in result["results"]], ["A", "B"])

    def test_one_failure_does_not_stop_the_rest(self):
        dated = _doc("A", Due=FakeItem("Due", "2026/10/19", 1024))
        ok = _doc("C")
        result = write.update_documents(
            FakeBackend(_db(dated, ok)),
            "srv",
            "db.nsf",
            [
                {"unid": "A", "fields": {"Due": "2026/10/20"}},
                {"unid": "MISSING", "fields": {"x": 1}},
                {"unid": "C", "fields": {"x": 1}},
            ],
        )
        statuses = [(r["unid"], r["status"]) for r in result["results"]]
        self.assertEqual(statuses, [("A", "error"), ("MISSING", "error"), ("C", "ok")])
        self.assertIn("date/time item", result["results"][0]["error"])
        self.assertIn("No document with UNID", result["results"][1]["error"])
        self.assertEqual((result["succeeded"], result["failed"], result["skipped"]), (1, 2, 0))
        self.assertEqual(ok.saved, 1)

    def test_database_error_skips_the_rest(self):
        backend = FakeBackend(_db(_doc("A")))
        backend.session.GetDatabase = mock.Mock(side_effect=NotesConnectionError("no access"))
        result = write.update_documents(
            backend, "srv", "db.nsf", [{"unid": "A", "fields": {"x": 1}}, {"unid": "B", "fields": {"x": 1}}]
        )
        self.assertEqual([r["status"] for r in result["results"]], ["error", "skipped"])
        self.assertIn("no access", result["aborted"])

    def test_compute_with_form_off(self):
        a = _doc("A")
        write.update_documents(
            FakeBackend(_db(a)), "srv", "db.nsf", [{"unid": "A", "fields": {"x": 1}}], compute_with_form=False
        )
        self.assertEqual((a.saved, a.computed), (1, 0))

    def test_rejects_malformed_batches_before_writing(self):
        a = _doc("A")
        for updates, message in (
            ([], "empty"),
            ([{"fields": {"x": 1}}], "no unid"),
            ([{"unid": "A", "fields": {}}], "no fields"),
            ([{"unid": "A", "fields": {"x": 1}}, {"unid": "a", "fields": {"y": 1}}], "more than once"),
        ):
            with self.assertRaisesRegex(ValueError, message):
                write.update_documents(FakeBackend(_db(a)), "srv", "db.nsf", updates)
        self.assertEqual(a.saved, 0)


class CreateDocumentsTests(unittest.TestCase):
    def test_creates_in_order_and_reports_index(self):
        made = []

        def create():
            doc = FakeDoc("", unid=f"NEW{len(made)}")
            doc.NoteID = f"N{len(made)}"
            made.append(doc)
            return doc

        db = _db()
        db.CreateDocument = create
        result = write.create_documents(
            FakeBackend(db), "srv", "db.nsf", "dblink", [{"db_title": "a"}, {"db_title": "b"}]
        )
        self.assertEqual([(r["index"], r["unid"]) for r in result["results"]], [(0, "NEW0"), (1, "NEW1")])
        self.assertEqual([d.writes for d in made], [[("Form", "dblink"), ("db_title", "a")], [("Form", "dblink"), ("db_title", "b")]])
        self.assertEqual(result["succeeded"], 2)

    def test_rejects_empty_document(self):
        with self.assertRaisesRegex(ValueError, r"documents\[1\]"):
            write.create_documents(FakeBackend(_db()), "srv", "db.nsf", "dblink", [{"a": 1}, {}])


class TrustedDbTests(unittest.TestCase):
    def _env(self, value):
        return mock.patch.dict(os.environ, {"NOTES_MCP_TRUSTED_DBS": value})

    def test_matches_canonical_server_and_either_slash(self):
        with self._env("mail01/acme!!global/db_list.nsf; other/acme!!x.nsf"):
            self.assertTrue(srv._is_trusted("CN=Mail01/O=Acme", "global\\DB_List.nsf"))
            self.assertTrue(srv._is_trusted("other/acme", "x.nsf"))
            self.assertFalse(srv._is_trusted("mail01/acme", "global/other.nsf"))

    def test_empty_setting_trusts_nothing(self):
        with self._env(""):
            self.assertFalse(srv._is_trusted("", ""))

    def test_trusted_db_skips_every_document_write_question(self):
        with self._env("srv/acme!!db.nsf"):
            self.assertIs(srv._ask_update("srv/acme", "db.nsf", "A", {"x": 1}), srv._SKIP_CONFIRMATION)
            self.assertIs(srv._ask_create("srv/acme", "db.nsf", "F", {"x": 1}), srv._SKIP_CONFIRMATION)
            self.assertIs(
                srv._ask_update_batch("srv/acme", "db.nsf", [{"unid": "A", "fields": {"x": 1}}]),
                srv._SKIP_CONFIRMATION,
            )
            self.assertIs(srv._ask_create_batch("srv/acme", "db.nsf", "F", [{"x": 1}]), srv._SKIP_CONFIRMATION)
            # Profile documents are always confirmed.
            self.assertIsInstance(
                srv._ask_update_profile("srv/acme", "db.nsf", "Profile", {"x": 1}, None), Elicit
            )

    def test_trusted_db_still_validates_the_batch(self):
        with self._env("srv/acme!!db.nsf"), self.assertRaisesRegex(ToolError, "empty"):
            srv._ask_update_batch("srv/acme", "db.nsf", [])


class BatchPreviewTests(unittest.TestCase):
    def setUp(self):
        patcher = mock.patch.dict(os.environ, {"NOTES_MCP_TRUSTED_DBS": ""})
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_update_preview_shows_counts_and_before_after(self):
        docs = [_doc(f"U{i}", wiflo_migration="N") for i in range(7)]
        updates = [{"unid": f"U{i}", "fields": {"wiflo_migration": "Y"}} for i in range(7)]
        updates[0]["fields"]["wiflo_form_code"] = "F01"
        updates.append({"unid": "GONE", "fields": {"wiflo_migration": "Y"}})
        with mock.patch.object(srv, "backend", FakeBackend(_db(*docs))):
            ask = srv._ask_update_batch("mail01/acme", "global/db_list.nsf", updates)
        msg = ask.message
        self.assertIn("Update 8 documents in mail01/acme!!global/db_list.nsf", msg)
        self.assertIn("wiflo_migration (8), wiflo_form_code (1)", msg)
        self.assertIn("wiflo_migration: 'N' -> 'Y'", msg)
        self.assertIn("wiflo_form_code: (absent) -> 'F01'", msg)
        self.assertIn("... and 3 more documents", msg)
        self.assertNotIn("U5", msg)
        self.assertEqual(sum(d.saved for d in docs), 0)

    def test_update_preview_flags_missing_document(self):
        with mock.patch.object(srv, "backend", FakeBackend(_db())):
            ask = srv._ask_update_batch("s", "d.nsf", [{"unid": "GONE", "fields": {"x": 1}}])
        self.assertIn("GONE: (no such document", ask.message)

    def test_malformed_batch_is_a_tool_error(self):
        with self.assertRaisesRegex(ToolError, "more than once"):
            srv._ask_update_batch(
                "s", "d.nsf", [{"unid": "A", "fields": {"x": 1}}, {"unid": "A", "fields": {"y": 1}}]
            )

    def test_create_preview(self):
        ask = srv._ask_create_batch("s", "d.nsf", "dblink", [{"db_title": "x" * 100}] * 6)
        self.assertIn("Create 6 new 'dblink' documents in s!!d.nsf", ask.message)
        self.assertIn("db_title (6)", ask.message)
        self.assertIn("…", ask.message)
        self.assertIn("... and 1 more documents", ask.message)


class BatchRegistrationTests(unittest.TestCase):
    def test_batch_tools_are_write_tier_and_hide_confirmation(self):
        import asyncio

        from mcp.server.mcpserver import MCPServer

        orig = srv.server
        try:
            for profile, expected in (("read", False), ("write", True), ("all", True)):
                srv.server = MCPServer(name="test")
                srv.register_tools(profile)
                tools = {t.name: t for t in asyncio.run(srv.server.list_tools())}
                self.assertEqual("update_documents" in tools, expected, profile)
                self.assertEqual("create_documents" in tools, expected, profile)
            schema = tools["update_documents"].input_schema
            self.assertNotIn("confirmation", schema["properties"])
            self.assertEqual(set(schema["required"]), {"server_name", "file_path", "updates"})
        finally:
            srv.server = orig


if __name__ == "__main__":
    unittest.main()
