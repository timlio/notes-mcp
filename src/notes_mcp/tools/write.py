"""Write tools: create/update documents and profile documents.

These do their entire COM interaction inside one NotesBackend.run() closure,
same as the read-only tools (see notes_backend.open_database). Unlike the
read tools, every one of these is exposed to the MCP client behind an
elicitation confirmation (see server.py) - this module itself does not
confirm anything; it assumes the caller already got the user's go-ahead.
"""

from __future__ import annotations

import datetime
from typing import Any

from ..notes_backend import NotesBackend, NotesBusyError, NotesConnectionError, open_database
from .databases import _ITEM_TYPE_DATETIME, _missing_profile_error, find_profile_document


def _to_notes_value(session, value: Any) -> Any:
    """Convert a JSON-friendly field value into whatever ReplaceItemValue
    needs to produce the right Notes item type.

    Confirmed by hand: plain Python int/float/bool/list/str already marshal
    correctly via COM into Number/Number/Number/Text-multivalue/Text items
    respectively - no conversion needed. The one exception is dates: a raw
    ISO string just becomes a Text item (confirmed: "2026-01-15" stored as
    plain text, not a date/time item), it needs an actual NotesDateTime
    object instead. Auto-detect ISO-8601 date/datetime strings and convert
    those via session.CreateDateTime(); every other string is left as plain
    text, which does mean a legitimate text value that happens to look like
    an ISO date/datetime gets converted too - an accepted trade-off for not
    needing a separate wrapper syntax for dates.
    """
    if isinstance(value, str):
        try:
            datetime.datetime.fromisoformat(value)
        except ValueError:
            pass
        else:
            return session.CreateDateTime(value)
    return value


def _check_date_item(doc, name: str, value: Any, converted: Any) -> None:
    """Refuse to turn an existing date/time item into text by accident.

    read_document shows a date/time item through `.Text`, in the client's
    locale ("2026/10/19 10:03:17"); echoing that back is not ISO-8601, so
    _to_notes_value leaves it a string and the item silently becomes Text -
    which breaks every view that sorts or selects on it. An empty string is
    let through: that is how a date field gets cleared."""
    if not doc.HasItem(name) or doc.GetFirstItem(name).Type != _ITEM_TYPE_DATETIME:
        return
    values = converted if isinstance(converted, list) else [converted]
    if any(isinstance(v, str) and v != "" for v in values):
        raise ValueError(
            f"Item {name!r} is a date/time item, but {value!r} would be stored as "
            "text. Pass an ISO-8601 string instead, e.g. \"2026-09-22 10:03:17\"."
        )


def create_document(
    backend: NotesBackend,
    server: str,
    file_path: str,
    form: str,
    fields: dict[str, Any],
    compute_before_fields: bool = True,
    compute_after_fields: bool = True,
) -> dict:
    def _op(session):
        db = open_database(session, server, file_path)
        doc = db.CreateDocument()
        doc.ReplaceItemValue("Form", form)
        # Plain ReplaceItemValue() never runs the form's own field logic (default
        # value / translation / computed-for-display formulas) - confirmed by
        # hand: without this, a computed field like `doc_url` on the "dblink"
        # form comes back completely absent. Two calls, not one: the first
        # (right after setting Form, before our own field values) populates
        # default-value/hidden computed fields that later formulas may depend
        # on; the second (after our field values are set) recomputes anything
        # that depends on those values. (False, False): not a doc-mod compute,
        # don't raise on a validation formula failure - a create succeeding but
        # a display-only formula erroring shouldn't lose the write.
        # Each call can be turned off on its own; with both off only Form and
        # the given fields are written.
        if compute_before_fields:
            doc.ComputeWithForm(False, False)
        for name, value in fields.items():
            doc.ReplaceItemValue(name, _to_notes_value(session, value))
        if compute_after_fields:
            doc.ComputeWithForm(False, False)
        doc.Save(False, False)  # new document, nothing to conflict with
        return {"unid": doc.UniversalID, "note_id": doc.NoteID}

    return backend.run(_op)


class DocumentLockedError(RuntimeError):
    pass


class SaveConflictError(RuntimeError):
    pass


def _save_with_conflict_check(
    session, db, fetch, label: str, fields: dict[str, Any], compute_with_form: bool
):
    """Apply `fields` to the document `fetch()` returns and save it, refusing
    to clobber a concurrent edit or a held lock. `fetch` re-reads the
    document from disk on every call; `label` names it in error messages.
    Shared by update_document and update_profile_document. Returns the saved
    document - a COM object, so it stays inside the run() closure."""

    def _apply(doc):
        converted = {name: _to_notes_value(session, value) for name, value in fields.items()}
        for name, value in fields.items():
            _check_date_item(doc, name, value, converted[name])
        for name, value in converted.items():
            doc.ReplaceItemValue(name, value)
        if compute_with_form:
            doc.ComputeWithForm(False, False)

    doc = fetch()

    # Document Locking (a database-level feature, off by default - confirmed
    # by hand it raises "Document Locking not enabled or no Master Lock
    # Database specified" if the database doesn't have it configured, even
    # with provisionalok=True) is the only way Notes itself can tell us
    # "someone else is editing this." Only check/acquire it when the
    # database actually has it enabled; there's nothing to check otherwise.
    locking_enabled = db.IsDocumentLockingEnabled
    if locking_enabled:
        if not doc.Lock("", True):
            holders = [h for h in doc.LockHolders if h]
            holder_text = f" (locked by: {', '.join(holders)})" if holders else ""
            raise DocumentLockedError(
                f"{label} is locked and cannot be modified{holder_text}. "
                "Ask them to release the lock, or try again later."
            )

    try:
        # Save() does NOT detect or refuse a stale write on its own -
        # confirmed by hand: two independent in-memory copies of the same
        # document both saved successfully with Save(False, False), the
        # second silently overwriting the first with no error and no
        # conflict document created. That's a front-end (NotesUIDocument)
        # behavior, not this backend class. So conflict detection has to be
        # manual: capture LastModified before editing, then re-check it
        # right before saving - if it changed, someone else saved a change
        # in between. Never save over that; reload fresh and reapply our
        # fields once (fields is a declarative "set these to X", not a
        # diff, so reapplying it onto the now-current document preserves
        # the other editor's other field changes). If it races a second
        # time, give up rather than loop.
        last_modified_before = doc.LastModified
        _apply(doc)

        current = fetch()
        if current.LastModified != last_modified_before:
            doc = current
            last_modified_before = doc.LastModified
            _apply(doc)
            recheck = fetch()
            if recheck.LastModified != last_modified_before:
                raise SaveConflictError(
                    f"Save conflict: {label} keeps being modified by "
                    "someone else while updating it. Not saving - please "
                    "re-read it and retry."
                )

        doc.Save(False, False)
        return doc
    finally:
        if locking_enabled:
            doc.Unlock()


def update_document(
    backend: NotesBackend,
    server: str,
    file_path: str,
    unid: str,
    fields: dict[str, Any],
    compute_with_form: bool = True,
) -> dict:
    def _op(session):
        db = open_database(session, server, file_path)

        def _fetch():
            doc = db.GetDocumentByUNID(unid)
            if doc is None:
                raise ValueError(f"No document with UNID {unid!r}")
            return doc

        doc = _save_with_conflict_check(
            session, db, _fetch, f"Document {unid}", fields, compute_with_form
        )
        return {"unid": doc.UniversalID, "last_modified": str(doc.LastModified)}

    return backend.run(_op)


# Errors that mean nothing further in the batch can succeed either: the
# database itself won't open, or the STA thread is stuck behind another call.
# Everything else is about one document and the batch carries on past it.
_BATCH_ABORT = (NotesConnectionError, NotesBusyError)


def check_updates(updates: list[dict]) -> None:
    """Reject a malformed update_documents batch before anything is asked or
    written: every entry needs a unid and a non-empty fields dict, and no
    unid may appear twice (the second write would silently undo the first's
    intent, and the confirmation preview would only show one of them)."""
    if not updates:
        raise ValueError("updates is empty - nothing to write.")
    seen: set[str] = set()
    for i, entry in enumerate(updates):
        unid = entry.get("unid") if isinstance(entry, dict) else None
        fields = entry.get("fields") if isinstance(entry, dict) else None
        if not isinstance(unid, str) or not unid:
            raise ValueError(f"updates[{i}] has no unid.")
        if not isinstance(fields, dict) or not fields:
            raise ValueError(f"updates[{i}] ({unid}) has no fields to set.")
        if unid.upper() in seen:
            raise ValueError(f"UNID {unid} appears more than once in updates - merge its fields into one entry.")
        seen.add(unid.upper())


def check_new_documents(documents: list[dict]) -> None:
    if not documents:
        raise ValueError("documents is empty - nothing to create.")
    for i, fields in enumerate(documents):
        if not isinstance(fields, dict) or not fields:
            raise ValueError(f"documents[{i}] has no fields to set.")


def current_values(
    backend: NotesBackend, server: str, file_path: str, updates: list[dict]
) -> list[dict[str, str] | None]:
    """The values `updates` would overwrite, as `.Text`, for a before/after
    preview - None for a UNID that doesn't resolve. Absent items come back
    as None inside the dict, so "empty" and "not there" stay distinct."""

    def _op(session):
        db = open_database(session, server, file_path)
        out: list[dict[str, str] | None] = []
        for entry in updates:
            doc = db.GetDocumentByUNID(entry["unid"])
            if doc is None:
                out.append(None)
                continue
            values = {}
            for name in entry["fields"]:
                item = doc.GetFirstItem(name) if doc.HasItem(name) else None
                values[name] = item.Text if item is not None else None
            out.append(values)
        return out

    return backend.run(_op)


def _run_batch(keys: list, write_one) -> dict:
    """Call write_one(key) for every key, collecting per-entry outcomes
    instead of stopping at the first failure. Each write_one is its own
    backend.run(), so other tool calls can still get onto the STA thread
    between documents of a long batch."""
    results = []
    aborted: Exception | None = None
    for key in keys:
        if aborted is not None:
            results.append({"key": key, "status": "skipped"})
            continue
        try:
            results.append({"key": key, "status": "ok", **write_one(key)})
        except _BATCH_ABORT as exc:
            aborted = exc
            results.append({"key": key, "status": "error", "error": str(exc)})
        except Exception as exc:  # noqa: BLE001 - one bad document must not hide the rest
            results.append({"key": key, "status": "error", "error": str(exc) or type(exc).__name__})
    counts = {s: sum(r["status"] == s for r in results) for s in ("ok", "error", "skipped")}
    summary = {
        "total": len(results),
        "succeeded": counts["ok"],
        "failed": counts["error"],
        "skipped": counts["skipped"],
    }
    if aborted is not None:
        summary["aborted"] = f"Stopped after a database-level error: {aborted}"
    return {**summary, "results": results}


def update_documents(
    backend: NotesBackend,
    server: str,
    file_path: str,
    updates: list[dict],
    compute_with_form: bool = True,
) -> dict:
    """update_document for many documents of one database. Each document is
    written exactly as update_document would (value typing, date check, lock
    and conflict handling) and saved on its own; a failure is recorded
    against that UNID and the batch moves on."""
    check_updates(updates)
    fields_by_unid = {entry["unid"]: entry["fields"] for entry in updates}

    def _one(unid):
        result = update_document(
            backend, server, file_path, unid, fields_by_unid[unid], compute_with_form
        )
        return {"last_modified": result["last_modified"]}

    batch = _run_batch(list(fields_by_unid), _one)
    for r in batch["results"]:
        r["unid"] = r.pop("key")
    return batch


def create_documents(
    backend: NotesBackend,
    server: str,
    file_path: str,
    form: str,
    documents: list[dict[str, Any]],
    compute_before_fields: bool = True,
    compute_after_fields: bool = True,
) -> dict:
    """create_document for many documents of one form; results are in input
    order, each with its `index` into `documents`."""
    check_new_documents(documents)

    def _one(index):
        return create_document(
            backend,
            server,
            file_path,
            form,
            documents[index],
            compute_before_fields,
            compute_after_fields,
        )

    batch = _run_batch(list(range(len(documents))), _one)
    for r in batch["results"]:
        r["index"] = r.pop("key")
    return batch


def update_profile_document(
    backend: NotesBackend,
    server: str,
    file_path: str,
    profile_name: str,
    items: dict[str, Any],
    unique_key: str | None = None,
) -> dict:
    """Set items on an *existing* profile document, with the same value
    typing, lock check and conflict detection as update_document.

    Refuses when the profile does not exist rather than creating it:
    NotesDatabase.GetProfileDocument would hand back a brand-new in-memory
    profile here and Save would write it, so a typo in profile_name or
    unique_key would silently mint a second, unused settings document
    instead of failing. The lookup goes through find_profile_document,
    which never creates one.

    Unlike update_document this does not run ComputeWithForm. A profile is a
    settings store that LotusScript writes item by item, often items the
    profile form has no field for at all; recomputing the form from the
    backend - with no UI context, so @UserName-style formulas see this
    session instead of whoever normally edits it - could rewrite settings
    nobody asked to change. Only the named items are written."""

    def _op(session):
        db = open_database(session, server, file_path)
        label = f"Profile document {profile_name!r}" + (
            f" (unique_key {unique_key!r})" if unique_key else ""
        )
        found = find_profile_document(session, db, profile_name, unique_key)
        if found is None:
            raise _missing_profile_error(db, profile_name, unique_key)
        if found.IsNewNote:
            # Cannot happen through GetProfileDocCollection; checked anyway,
            # since saving a new note here is exactly the failure this
            # function exists to prevent.
            raise ValueError(f"{label} does not exist yet - refusing to create it.")
        unid = found.UniversalID

        def _fetch():
            # Re-read by UNID, not through the profile collection: Notes
            # caches profile documents per session, so the collection can
            # keep handing back the copy this session already holds and the
            # LastModified comparison would never see someone else's save.
            doc = db.GetDocumentByUNID(unid)
            if doc is None:
                raise ValueError(f"{label} disappeared while updating it.")
            return doc

        doc = _save_with_conflict_check(session, db, _fetch, label, items, compute_with_form=False)
        return {
            "profile_name": profile_name,
            "unique_key": unique_key or "",
            "unid": doc.UniversalID,
            "last_modified": str(doc.LastModified),
        }

    return backend.run(_op)
