"""
Audit trail of imports (the same module can log exports).

One JSON document per import, rewritten at each step of that import and stored in a managed folder:
no concurrent append problem when several users import at the same time. A recipe can then
consolidate the folder into datasets (see to_frames).
Pure functions, except write_record / read_record which need Dataiku.
"""
import hashlib
import json
import uuid
from datetime import datetime, timezone


def now_iso():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def new_import_id():
    return str(uuid.uuid4())


def sha256(data):
    return hashlib.sha256(data).hexdigest()


# ----------------------------------------------------------------------------
# Building the record
# ----------------------------------------------------------------------------
def start_record(report, *, import_id, uid, dss_user, asset_type, mode, filename, file_bytes,
                 entities, environment):
    """Record created when the import test is run. `report` comes from import_core.validate_import."""
    record = {
        "import_id": import_id,
        "created_at": now_iso(),
        "uid": uid,                      # who launched it (identity from SSO, never from the browser)
        "dss_user": dss_user,
        "entities": list(entities),
        "environment": environment,      # dev / staging / prod
        "asset_type": asset_type,
        "mode": mode,
        "file": {"name": filename, "sha256": sha256(file_bytes), "size": len(file_bytes)},
        "status": "CHECKED" if report.get("ok_to_continue") else "BLOCKED",
        "file_errors": report.get("file_errors", []),
        "summary": report.get("summary") or {},
        "rejected": [{"row": r["row"], "errors": r["errors"]}
                     for r in report.get("rows", []) if r["status"] == "REJECTED"],
        "changes": _changes(report),
        "collibra": {},
        "events": [],
    }
    add_event(record, "CHECKED", uid, ok_to_continue=bool(report.get("ok_to_continue")))
    return record


def _changes(report):
    """One entry per changed value. Only for what will actually be uploaded."""
    plan = report.get("upload_plan") or []
    if not plan:
        return []
    rows = [r for r in report["rows"] if r["status"] in ("UPDATE", "CREATE")]
    if len(rows) != len(plan):
        raise ValueError("The report and the upload plan do not match.")
    out = []
    for r, p in zip(rows, plan):
        base = {"row": r["row"], "asset_id": p.get("asset_id"), "community": r.get("community"),
                "domain": r.get("domain"), "data_id": r.get("data_id"), "outcome": "PLANNED"}
        if r["status"] == "UPDATE":
            for col, ch in r["changes"].items():
                out.append({**base, "operation": "CLEAR" if ch["new"] is None else "SET",
                            "column": col, "old_value": ch["old"], "new_value": ch["new"]})
        else:   # CREATE
            out.append({**base, "operation": "CREATE", "column": "Name", "old_value": None, "new_value": p["name"]})
            for col, v in p["attributes"].items():
                out.append({**base, "operation": "CREATE", "column": col, "old_value": None, "new_value": v})
    return out


def add_event(record, event, uid, **details):
    record["events"].append({"event": event, "at": now_iso(), "by": uid, "details": details})


def finalize(record, status, uid, *, collibra=None, failed_rows=()):
    """status: SUCCEEDED / PARTIAL / FAILED. failed_rows: Excel row numbers that Collibra rejected."""
    failed = set(failed_rows)
    for c in record["changes"]:
        if c["row"] in failed:
            c["outcome"] = "FAILED"          # rejected by Collibra
        elif status == "FAILED":
            c["outcome"] = "NOT_APPLIED"     # the whole job failed: nothing was written
        else:
            c["outcome"] = "APPLIED"
    record["status"] = status
    record["collibra"] = collibra or {}
    add_event(record, status, uid)


# ----------------------------------------------------------------------------
# Flat tables (for a consolidation recipe or a dashboard)
# ----------------------------------------------------------------------------
def to_frames(records):
    import pandas as pd
    imports, changes = [], []
    for r in records:
        s = r.get("summary") or {}
        imports.append({
            "import_id": r["import_id"], "created_at": r["created_at"], "uid": r["uid"],
            "dss_user": r.get("dss_user"), "environment": r.get("environment"),
            "asset_type": r["asset_type"], "mode": r["mode"], "entities": ", ".join(r.get("entities", [])),
            "file_name": r["file"]["name"], "file_sha256": r["file"]["sha256"], "status": r["status"],
            "rows": s.get("rows"), "to_update": s.get("to_update"), "to_create": s.get("to_create"),
            "unchanged": s.get("unchanged"), "rejected": s.get("rejected"), "values_cleared": s.get("values_cleared"),
        })
        for c in r["changes"]:
            changes.append({"import_id": r["import_id"], "uid": r["uid"], "created_at": r["created_at"],
                            "asset_type": r["asset_type"], "mode": r["mode"], **c})
    return pd.DataFrame(imports), pd.DataFrame(changes)


# ----------------------------------------------------------------------------
# Storage (needs Dataiku, UNTESTED outside it)
# ----------------------------------------------------------------------------
def _clean(record):
    """Makes sure everything is JSON-serializable (dates, numpy values...)."""
    return json.loads(json.dumps(record, default=str))


def write_record(folder_name, record):
    import dataiku
    dataiku.Folder(folder_name).write_json(f"{record['import_id']}.json", _clean(record))


def read_record(folder_name, import_id):
    import dataiku
    return dataiku.Folder(folder_name).read_json(f"{import_id}.json")
