"""Profile document tools, against a fake COM object model.

Run with `python -m unittest discover -s tests` from the repo root (src/ is
put on sys.path below, so no install is needed). Nothing here touches Notes:
the fakes implement only the slice of NotesDatabase/NotesDocument the code
under test calls, and fail loudly on the calls it must never make -
GetProfileDocument above all, since that creates the profile it is asked for.
"""

from __future__ import annotations

import asyncio
import inspect
import sys
import types
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

# notes_backend imports win32com at module level; let the tests run where
# pywin32 is absent. Nothing below dispatches a real COM object.
if "win32com" not in sys.modules:
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        _pkg = types.ModuleType("win32com")
        _pkg.client = types.ModuleType("win32com.client")
        sys.modules["win32com"] = _pkg
        sys.modules["win32com.client"] = _pkg.client

# sta_worker imports pythoncom (also pywin32) at module level; same reason.
# If a test ever starts the STA thread, these no-ops keep it from crashing.
if "pythoncom" not in sys.modules:
    try:
        import pythoncom  # noqa: F401
    except ImportError:
        _pc = types.ModuleType("pythoncom")
        _pc.CoInitialize = _pc.CoUninitialize = _pc.PumpWaitingMessages = lambda: None
        sys.modules["pythoncom"] = _pc

from notes_mcp.tools import databases, write


class FakeItem:
    def __init__(self, name, value, item_type=1280, encrypted=False):
        self.Name = name
        self.value = value
        self.Type = item_type
        self.IsEncrypted = encrypted

    @property
    def Text(self):
        if isinstance(self.value, list):
            return ";".join(str(v) for v in self.value)
        return str(self.value)


class FakeDoc:
    def __init__(self, dollar_name, items=None, unid="U1", last_modified="2026-01-01"):
        self._items = {"$Name": FakeItem("$Name", dollar_name)}
        for name, value in (items or {}).items():
            self._items[name] = value if isinstance(value, FakeItem) else FakeItem(name, value)
        self.UniversalID = unid
        self.LastModified = last_modified
        self.Created = "2013-06-28"
        self.IsNewNote = False
        self.saved = 0
        self.computed = 0
        self.writes = []

    @property
    def Items(self):
        return list(self._items.values())

    def HasItem(self, name):
        return any(k.casefold() == name.casefold() for k in self._items)

    def GetItemValue(self, name):
        for k, item in self._items.items():
            if k.casefold() == name.casefold():
                return item.value if isinstance(item.value, list) else [item.value]
        return [""]

    def GetFirstItem(self, name):
        for k, item in self._items.items():
            if k.casefold() == name.casefold():
                return item
        return None

    def ReplaceItemValue(self, name, value):
        self.writes.append((name, value))
        self._items[name] = FakeItem(name, value)

    def ComputeWithForm(self, *_):
        self.computed += 1

    def Save(self, *_):
        self.saved += 1
        return True

    # Wrong on purpose, the way they are over real COM - see
    # databases._profile_identity. Nothing should rely on them while $Name
    # parses.
    NameOfProfile = "garbled"
    Key = "garbled"


class FakeCollection:
    def __init__(self, docs):
        self._docs = list(docs)

    def GetFirstDocument(self):
        return self._docs[0] if self._docs else None

    def GetNextDocument(self, doc):
        i = self._docs.index(doc) + 1
        return self._docs[i] if i < len(self._docs) else None


class FakeNoteCollection:
    def __init__(self, db):
        self._db = db
        self.SelectProfiles = False
        self._ids = []

    def BuildCollection(self):
        self._ids = list(self._db.profiles_by_id) if self.SelectProfiles else []

    def GetFirstNoteID(self):
        return self._ids[0] if self._ids else ""

    def GetNextNoteID(self, note_id):
        i = self._ids.index(note_id) + 1
        return self._ids[i] if i < len(self._ids) else ""


class FakeDB:
    IsOpen = True
    IsDocumentLockingEnabled = False

    def __init__(self, profiles, hidden_from_collection=()):
        # profiles: list of (profile name as GetProfileDocCollection knows it, doc)
        self.profiles = profiles
        self.hidden = set(hidden_from_collection)
        self.profiles_by_id = {f"NT{i:04d}": doc for i, (_, doc) in enumerate(profiles)}

    def GetProfileDocCollection(self, name):
        return FakeCollection(
            doc for pname, doc in self.profiles if pname.casefold() == name.casefold() and pname not in self.hidden
        )

    def GetProfileDocument(self, *_):
        raise AssertionError("GetProfileDocument creates missing profiles and must never be called")

    def CreateNoteCollection(self, _select_all):
        return FakeNoteCollection(self)

    def GetDocumentByID(self, note_id):
        return self.profiles_by_id.get(note_id)

    def GetDocumentByUNID(self, unid):
        for _, doc in self.profiles:
            if doc.UniversalID == unid:
                return doc
        return None


class FakeName:
    def __init__(self, name):
        parts = name.split("/")
        self.Canonical = "/".join(
            [f"CN={parts[0]}"] + [f"OU={p}" for p in parts[1:-1]] + [f"O={parts[-1]}"]
        )


class FakeSession:
    def __init__(self, db):
        self.db = db

    def GetDatabase(self, _server, _path):
        return self.db

    def CreateName(self, name):
        return FakeName(name)

    def CreateDateTime(self, value):
        return ("datetime", value)


class FakeBackend:
    def __init__(self, db):
        self.session = FakeSession(db)

    def run(self, fn):
        return fn(self.session)


def _shared_profile():
    return FakeDoc(
        "$profile_007profile_",
        {
            "Form": "Profile",
            "LessonDB": "Apps01/Acme;hr/training.nsf",
            "IntLessonCategory_1": "WI-75-04-CT-*",
            "HR_pw": "hunter2",
            "FTP_PW": "s3cret",
            "Empty_pw": "",
            "Sealed": FakeItem("Sealed", "classified", encrypted=True),
            "FlowDoc": FakeItem("FlowDoc", "", item_type=1),
        },
        unid="4711E5E153A4FA7348257B98001ED0A3",
    )


def _per_user_profile():
    return FakeDoc(
        "$profile_012breakpoints_cn=jane doe/ou=sales/o=acme",
        {"$Breakpoints": "x"},
        unid="CCF23AF12505D671482583F2000B5003",
    )


class ProfileIdentityTests(unittest.TestCase):
    def test_keyless_ascii(self):
        self.assertEqual(databases._profile_identity(FakeDoc("$profile_007profile_")), ("profile", ""))

    def test_cjk_name_length_counts_lmbcs_bytes(self):
        doc = FakeDoc("$profile_026每週建立內訓課程ag_")
        self.assertEqual(databases._profile_identity(doc), ("每週建立內訓課程ag", ""))

    def test_key_without_separator(self):
        self.assertEqual(
            databases._profile_identity(_per_user_profile()),
            ("breakpoints_", "cn=jane doe/ou=sales/o=acme"),
        )

    def test_falls_back_to_properties_without_dollar_name(self):
        doc = FakeDoc("not a profile name")
        self.assertEqual(databases._profile_identity(doc), ("garbled", "garbled"))


class ReadProfileDocumentTests(unittest.TestCase):
    def setUp(self):
        self.doc = _shared_profile()
        self.backend = FakeBackend(FakeDB([("Profile", self.doc), ("BreakPoints_", _per_user_profile())]))

    def test_fields_filter_and_missing_fields(self):
        result = databases.read_profile_document(
            self.backend, "srv", "ap/isodoc.nsf", "Profile", fields=["lessondb", "IntLessonCategory_1", "Nope"]
        )
        self.assertEqual(
            result["items"],
            {"LessonDB": "Apps01/Acme;hr/training.nsf", "IntLessonCategory_1": "WI-75-04-CT-*"},
        )
        self.assertEqual(result["missing_fields"], ["Nope"])
        self.assertEqual(result["unid"], "4711E5E153A4FA7348257B98001ED0A3")
        self.assertEqual((result["profile_name"], result["unique_key"]), ("profile", ""))

    def test_secrets_masked_by_default(self):
        result = databases.read_profile_document(self.backend, "srv", "ap/isodoc.nsf", "profile")
        items = result["items"]
        self.assertEqual(items["HR_pw"], "********")
        self.assertEqual(items["FTP_PW"], "********")
        self.assertEqual(items["Sealed"], "********")
        self.assertEqual(items["Empty_pw"], "")  # empty: "not set" is the useful answer
        self.assertEqual(sorted(result["masked_items"]), ["FTP_PW", "HR_pw", "Sealed"])
        self.assertEqual(result["rich_text_items"], ["FlowDoc"])

    def test_reveal_secrets(self):
        result = databases.read_profile_document(
            self.backend, "srv", "ap/isodoc.nsf", "Profile", reveal_secrets=True
        )
        self.assertEqual(result["items"]["HR_pw"], "hunter2")
        self.assertEqual(result["masked_items"], [])

    def test_missing_profile_raises_and_never_creates(self):
        with self.assertRaisesRegex(ValueError, "list_profile_documents"):
            databases.read_profile_document(self.backend, "srv", "ap/isodoc.nsf", "NoSuchProfile")

    def test_wrong_key_lists_existing_keys(self):
        with self.assertRaisesRegex(ValueError, r"exist with unique_key: \[''\]"):
            databases.read_profile_document(self.backend, "srv", "ap/isodoc.nsf", "Profile", unique_key="nobody")

    def test_abbreviated_key_matches_canonical(self):
        result = databases.read_profile_document(
            self.backend, "srv", "ap/isodoc.nsf", "breakpoints_", unique_key="Jane Doe/Sales/Acme"
        )
        self.assertEqual(result["unique_key"], "cn=jane doe/ou=sales/o=acme")

    def test_named_lookup_falls_back_when_collection_misses(self):
        backend = FakeBackend(FakeDB([("BreakPoints_", _per_user_profile())], hidden_from_collection={"BreakPoints_"}))
        result = databases.read_profile_document(
            backend, "srv", "ap/isodoc.nsf", "breakpoints_", unique_key="CN=Jane Doe/OU=Sales/O=Acme"
        )
        self.assertEqual(result["unid"], "CCF23AF12505D671482583F2000B5003")


class ListProfileDocumentsTests(unittest.TestCase):
    def setUp(self):
        self.backend = FakeBackend(FakeDB([("Profile", _shared_profile()), ("BreakPoints_", _per_user_profile())]))

    def test_list_all(self):
        rows = databases.list_profile_documents(self.backend, "srv", "ap/isodoc.nsf")
        self.assertEqual(
            [(r["profile_name"], r["unique_key"]) for r in rows],
            [("profile", ""), ("breakpoints_", "cn=jane doe/ou=sales/o=acme")],
        )
        self.assertEqual(rows[0]["item_count"], 9)
        self.assertEqual(rows[0]["form"], "Profile")
        self.assertNotIn("items", rows[0])

    def test_list_by_name(self):
        rows = databases.list_profile_documents(self.backend, "srv", "ap/isodoc.nsf", "PROFILE")
        self.assertEqual([r["unid"] for r in rows], ["4711E5E153A4FA7348257B98001ED0A3"])


class UpdateProfileDocumentTests(unittest.TestCase):
    def setUp(self):
        self.doc = _shared_profile()
        self.backend = FakeBackend(FakeDB([("Profile", self.doc)]))

    def test_writes_only_named_items_without_compute(self):
        result = write.update_profile_document(
            self.backend, "srv", "ap/isodoc.nsf", "Profile", {"LessonDB": "x", "Due": "2026-03-05", "N": 3}
        )
        self.assertEqual(self.doc.saved, 1)
        self.assertEqual(self.doc.computed, 0)
        self.assertEqual(
            self.doc.writes, [("LessonDB", "x"), ("Due", ("datetime", "2026-03-05")), ("N", 3)]
        )
        self.assertEqual(result["unid"], "4711E5E153A4FA7348257B98001ED0A3")

    def test_refuses_missing_profile(self):
        with self.assertRaisesRegex(ValueError, "No profile document named 'Profle'"):
            write.update_profile_document(self.backend, "srv", "ap/isodoc.nsf", "Profle", {"LessonDB": "x"})
        self.assertEqual(self.doc.saved, 0)

    def test_refuses_missing_key(self):
        with self.assertRaises(ValueError):
            write.update_profile_document(
                self.backend, "srv", "ap/isodoc.nsf", "Profile", {"LessonDB": "x"}, unique_key="someone"
            )
        self.assertEqual(self.doc.saved, 0)

    def test_refuses_new_note(self):
        self.doc.IsNewNote = True
        with self.assertRaisesRegex(ValueError, "refusing to create"):
            write.update_profile_document(self.backend, "srv", "ap/isodoc.nsf", "Profile", {"LessonDB": "x"})
        self.assertEqual(self.doc.saved, 0)

    def test_concurrent_edit_reapplies_onto_current_copy(self):
        db = self.backend.session.db
        fresh = _shared_profile()
        fresh.LastModified = "2026-02-02"
        calls = {"n": 0}

        def by_unid(_unid):
            calls["n"] += 1
            return self.doc if calls["n"] == 1 else fresh

        db.GetDocumentByUNID = by_unid
        write.update_profile_document(self.backend, "srv", "ap/isodoc.nsf", "Profile", {"LessonDB": "x"})
        self.assertEqual(self.doc.saved, 0)
        self.assertEqual(fresh.saved, 1)
        self.assertEqual(fresh.writes, [("LessonDB", "x")])


class UpdateDocumentRegressionTests(unittest.TestCase):
    """update_document now shares _save_with_conflict_check with the profile
    tool; it must still compute the form and save."""

    def test_update_document_still_computes_and_saves(self):
        doc = FakeDoc("", {"Form": "Memo"}, unid="ABC")
        backend = FakeBackend(FakeDB([("x", doc)]))
        result = write.update_document(backend, "srv", "db.nsf", "ABC", {"Subject": "hi"})
        self.assertEqual((doc.saved, doc.computed), (1, 1))
        self.assertEqual(result["unid"], "ABC")

    def test_update_document_can_skip_compute(self):
        doc = FakeDoc("", {"Form": "Memo"}, unid="ABC")
        backend = FakeBackend(FakeDB([("x", doc)]))
        write.update_document(
            backend, "srv", "db.nsf", "ABC", {"Subject": "hi"}, compute_with_form=False
        )
        self.assertEqual((doc.saved, doc.computed), (1, 0))

    def _dated_doc(self):
        return FakeDoc(
            "", {"PublishDate": FakeItem("PublishDate", "2026/10/19 10:03:17", 1024)}, unid="ABC"
        )

    def test_update_document_refuses_locale_text_into_date_item(self):
        doc = self._dated_doc()
        backend = FakeBackend(FakeDB([("x", doc)]))
        with self.assertRaisesRegex(ValueError, "date/time item"):
            write.update_document(
                backend, "srv", "db.nsf", "ABC", {"publishdate": "2026/09/22 10:03:17"}
            )
        self.assertEqual((doc.saved, doc.writes), (0, []))

    def test_update_document_accepts_iso_or_empty_into_date_item(self):
        for value, stored in (
            ("2026-09-22 10:03:17", ("datetime", "2026-09-22 10:03:17")),
            ("", ""),
        ):
            doc = self._dated_doc()
            backend = FakeBackend(FakeDB([("x", doc)]))
            write.update_document(backend, "srv", "db.nsf", "ABC", {"PublishDate": value})
            self.assertEqual(doc.writes, [("PublishDate", stored)])

    def test_read_document_reports_non_text_item_types(self):
        doc = self._dated_doc()
        doc._items["Subject"] = FakeItem("Subject", "hi")
        result = databases._document_to_dict(doc)
        self.assertEqual(result["item_types"], {"PublishDate": "datetime"})

    def _create(self, **kwargs):
        doc = FakeDoc("", unid="NEW")
        doc.NoteID = "N1"
        db = FakeDB([])
        db.CreateDocument = lambda: doc
        order = []
        doc.ComputeWithForm = lambda *_: order.append("compute")
        replace = doc.ReplaceItemValue
        doc.ReplaceItemValue = lambda n, v: (order.append(n), replace(n, v))
        write.create_document(FakeBackend(db), "srv", "db.nsf", "Memo", {"Subject": "hi"}, **kwargs)
        self.assertEqual(doc.saved, 1)
        return order

    def test_create_document_computes_before_and_after_by_default(self):
        self.assertEqual(self._create(), ["Form", "compute", "Subject", "compute"])

    def test_create_document_compute_steps_are_independent(self):
        self.assertEqual(
            self._create(compute_before_fields=False), ["Form", "Subject", "compute"]
        )
        self.assertEqual(
            self._create(compute_after_fields=False), ["Form", "compute", "Subject"]
        )
        self.assertEqual(
            self._create(compute_before_fields=False, compute_after_fields=False),
            ["Form", "Subject"],
        )

    def test_update_document_missing_unid(self):
        backend = FakeBackend(FakeDB([]))
        with self.assertRaisesRegex(ValueError, "No document with UNID"):
            write.update_document(backend, "srv", "db.nsf", "NOPE", {"Subject": "hi"})


class RegistrationTests(unittest.TestCase):
    def setUp(self):
        from mcp.server.mcpserver import MCPServer

        from notes_mcp import server as srv

        self.srv = srv
        self._orig = srv.server
        srv.server = MCPServer(name="test")

    def tearDown(self):
        self.srv.server = self._orig

    def _tools(self, profile):
        self.srv.register_tools(profile)
        return {t.name: t for t in asyncio.run(self.srv.server.list_tools())}

    def test_read_profile_has_reads_only(self):
        tools = self._tools("read")
        self.assertIn("read_profile_document", tools)
        self.assertIn("list_profile_documents", tools)
        self.assertNotIn("update_profile_document", tools)

    def test_write_tool_where_update_document_lives(self):
        for profile in ("read", "design", "write", "all"):
            self.srv.server = type(self._orig)(name="test")
            tools = self._tools(profile)
            self.assertEqual("update_profile_document" in tools, "update_document" in tools, profile)
            self.assertIn("read_profile_document", tools)
        self.assertIn("update_profile_document", tools)
        schema = tools["update_profile_document"].input_schema
        self.assertNotIn("confirmation", schema["properties"])
        self.assertEqual(set(schema["required"]), {"server_name", "file_path", "profile_name", "items"})

    def test_write_tool_wrapper_stays_async(self):
        # The bug dfbfefb fixed: a plain wrapper around a coroutine tool hands
        # the SDK an un-awaited coroutine.
        wrapped = self.srv._labelled("update_profile_document", self.srv.update_profile_document)
        self.assertTrue(inspect.iscoroutinefunction(wrapped))

    def test_declined_confirmation_writes_nothing(self):
        from mcp.server.elicitation import DeclinedElicitation

        called = []
        orig = write.update_profile_document
        write.update_profile_document = lambda *a, **k: called.append(a)
        try:
            result = asyncio.run(
                self.srv.update_profile_document(
                    "srv", "db.nsf", "Profile", {"A": 1}, confirmation=DeclinedElicitation()
                )
            )
        finally:
            write.update_profile_document = orig
        self.assertEqual(result, {"status": "cancelled"})
        self.assertEqual(called, [])


if __name__ == "__main__":
    unittest.main()
