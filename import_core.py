"""
Import core, step 1 and 2: file conformity checks + import test (dry-run).
NOTHING is written to Collibra here. The result is a report, and an upload plan if allowed.
No `dataiku` import: testable outside Dataiku.

Two modes (see "modes" in the content type config):
  - "update": modify existing assets. A row targets an asset through its key
              Community + Domain + Data Id, looked up in the source restricted to the user's BL.
  - "create": add NEW assets from the creation template (DQR, DQL, DQIR only).
Security does not rely on the file: everything is checked against the source dataset.
"""
import io
from datetime import date, datetime, timezone

import pandas as pd
from openpyxl import load_workbook

import export_core as ec

# ----------------------------------------------------------------------------
# CONFIG - TO CONFIRM
# ----------------------------------------------------------------------------
MAX_ROWS = 20000       # larger files are refused (use a batch instead)
ALLOW_PARTIAL = False  # decision #4: if some rows are rejected, upload the valid ones anyway?


def _err(code, message):
    return {"code": code, "message": message}


# ----------------------------------------------------------------------------
# Value normalization (same representation for the file and for the source dataset)
# ----------------------------------------------------------------------------
def _date_iso(v):
    if isinstance(v, datetime):                       # also pandas Timestamp
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)) and not isinstance(v, bool) and v > 1e11:   # epoch in ms
        return datetime.fromtimestamp(v / 1000, tz=timezone.utc).date().isoformat()
    s = str(v).strip()
    if s == "":
        return None
    if len(s) >= 10 and (len(s) == 10 or s[10] in " T"):
        try:
            return date.fromisoformat(s[:10]).isoformat()
        except ValueError:
            pass
    raise ValueError(f"invalid date '{s}' (expected YYYY-MM-DD)")


def _norm(cfg, col, v):
    """Normalize one value. Raises ValueError if the value is invalid for its column."""
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if col in cfg.get("boolean", []):
        t = ec.to_bool_text(v)
        if t not in (None, "true", "false"):
            raise ValueError(f"expected true or false, got '{v}'")
        return t
    if col in cfg.get("date", []):
        return _date_iso(v)
    s = str(v).strip()
    return s or None


def _norm_safe(cfg, col, v):
    """Same, but never raises (used for the source side, and to display a bad value)."""
    try:
        return _norm(cfg, col, v)
    except ValueError:
        return str(v)


def _has_formula(row):
    return any(isinstance(v, str) and v.lstrip().startswith("=") for v in row.values())


def _load_sheet(xlsx_bytes, asset_type):
    """Reads the data sheet. Returns (header, rows, error)."""
    try:
        wb = load_workbook(io.BytesIO(xlsx_bytes), read_only=False, data_only=False)
    except Exception:
        return None, None, _err("E_FILE", "The file is unreadable (an .xlsx file is expected).")
    if asset_type not in wb.sheetnames:
        return None, None, _err("E_ASSET_TYPE", f"No sheet named '{asset_type}': this file does not match the selected content type.")
    try:
        it = wb[asset_type].iter_rows(values_only=True)
        header = [str(h).strip() if h is not None else "" for h in next(it)]
        rows = []
        for i, r in enumerate(it, start=2):
            if all(v is None or (isinstance(v, str) and v.strip() == "") for v in r):
                continue
            rows.append((i, dict(zip(header, r))))
    except Exception:
        return None, None, _err("E_FILE", "The data sheet could not be read.")
    if len(rows) > MAX_ROWS:
        return None, None, _err("E_SIZE", f"Too many rows ({len(rows)}, max {MAX_ROWS}).")
    if not rows:
        return None, None, _err("E_EMPTY", "The file contains no data rows.")
    return header, rows, None


# ----------------------------------------------------------------------------
# Main entry point
# ----------------------------------------------------------------------------
def validate_import(xlsx_bytes, df, gov, uid, asset_type, mode="update"):
    """
    Returns a report:
      file_errors : blocking errors on the file itself (nothing else is evaluated)
      summary     : counts
      rows        : one entry per row, with status and errors (and changes, in update mode)
      ok_to_continue, upload_plan
    Raises PermissionError if the user is not mapped to any entity.
    """
    if asset_type not in ec.ASSET_TYPES:
        return _fail([_err("E_ASSET_TYPE", "Unknown content type.")])
    cfg = ec.ASSET_TYPES[asset_type]
    if mode not in cfg.get("modes", ["update"]):
        return _fail([_err("E_MODE", f"'{mode}' is not available for this content type.")])
    entities = ec.get_user_entities(gov, uid)   # deny by default

    header, data_rows, error = _load_sheet(xlsx_bytes, asset_type)
    if error:
        return _fail([error])
    if mode == "create":
        return _validate_create(header, data_rows, df, gov, uid, asset_type, cfg)
    return _validate_update(header, data_rows, df, entities, asset_type, cfg)


# ----------------------------------------------------------------------------
# UPDATE: modify existing assets
# ----------------------------------------------------------------------------
def _validate_update(header, data_rows, df, entities, asset_type, cfg):
    unknown = [c for c in header if c and c not in cfg["columns"]]
    missing = [c for c in ec.ID_COLUMNS if c not in header]
    if unknown or missing:
        return _fail([_err("E_COLUMNS", f"Invalid columns. Unknown or renamed: {unknown or 'none'}. Missing key columns: {missing or 'none'}.")])

    # Source restricted to the user's BL, indexed by key
    mine = ec.apply_rls(ec.normalize_columns(df, asset_type), entities)
    mine = mine.assign(_key=[ec.make_key(c, d, i) for c, d, i in zip(mine["Community"], mine["Domain"], mine["Data Id"])])
    counts = mine["_key"].value_counts()
    ambiguous = set(counts[counts > 1].index)
    index = mine[mine["_key"].notna() & ~mine["_key"].isin(ambiguous)].set_index("_key")

    editable = [c for c in header if c in cfg["editable"]]
    readonly = [c for c in header if c and c not in editable and c not in ec.ID_COLUMNS]

    results, plan, seen = [], [], set()
    for row_num, row in data_rows:
        errs, changes = [], {}
        key = ec.make_key(row.get("Community"), row.get("Domain"), row.get("Data Id"))

        if _has_formula(row):
            errs.append("formulas are not allowed")
        if key is None:
            errs.append("Community, Domain and Data Id are all required")
        elif key in seen:
            errs.append("duplicate row for this Community + Domain + Data Id")
        elif key in ambiguous:
            errs.append("Community + Domain + Data Id matches several assets in the source: cannot be targeted safely")
        elif key not in index.index:
            # Same message whether it does not exist or belongs to another BL: reveals nothing.
            errs.append("Community + Domain + Data Id not found or not allowed")
        if key is not None:
            seen.add(key)

        if not errs:
            for col in readonly:   # read-only columns must still equal the source
                if _norm_safe(cfg, col, row.get(col)) != _norm_safe(cfg, col, index.at[key, col]):
                    errs.append(f"'{col}' is read-only (modified, or the source changed since the export)")
            for col in editable:
                try:
                    new = _norm(cfg, col, row.get(col))
                except ValueError as e:
                    errs.append(f"'{col}': {e}")
                    continue
                if new is None and col in cfg.get("required", []):
                    errs.append(f"'{col}' is required")
                    continue
                old = _norm_safe(cfg, col, index.at[key, col])
                if new != old:
                    changes[col] = {"old": old, "new": new}

        status = "REJECTED" if errs else ("UPDATE" if changes else "UNCHANGED")
        results.append({"row": row_num, "community": row.get("Community"), "domain": row.get("Domain"),
                        "data_id": row.get("Data Id"), "status": status,
                        "changes": changes if not errs else {}, "errors": errs})
        if status == "UPDATE":
            plan.append({"asset_id": str(index.at[key, "Asset Id"]).strip(),
                         "key": {"community": row.get("Community"), "domain": row.get("Domain"), "data_id": row.get("Data Id")},
                         "changes": {c: v["new"] for c, v in changes.items()}})

    c = {s: sum(1 for r in results if r["status"] == s) for s in ("UPDATE", "UNCHANGED", "REJECTED")}
    proceed = c["UPDATE"] > 0 and (c["REJECTED"] == 0 or ALLOW_PARTIAL)
    return {
        "mode": "update", "file_errors": [],
        "summary": {"rows": len(results), "to_update": c["UPDATE"], "unchanged": c["UNCHANGED"], "rejected": c["REJECTED"],
                    # values emptied by the user: present column + empty cell = the value is deleted in Collibra
                    "values_cleared": sum(1 for r in results for v in r["changes"].values() if v["new"] is None)},
        "rows": results, "ok_to_continue": proceed, "upload_plan": plan if proceed else [],
    }


# ----------------------------------------------------------------------------
# CREATE: add new assets from the creation template
# ----------------------------------------------------------------------------
def _validate_create(header, data_rows, df, gov, uid, asset_type, cfg):
    create_cols, required = cfg["create_columns"], cfg["create_required"]
    unknown = [c for c in header if c and c not in create_cols]
    missing = [c for c in required if c not in header]
    if unknown or missing:
        return _fail([_err("E_COLUMNS", f"Invalid columns. Unknown or renamed: {unknown or 'none'}. Missing required columns: {missing or 'none'}.")])

    targets = {(ec._k(c), ec._k(d)) for c, d in ec.allowed_targets(df, gov, uid, asset_type)}
    full = ec.normalize_columns(df, asset_type)   # ALL assets (any BL): names must be unique in a domain
    existing_names = {(ec._k(c), ec._k(d), ec._k(n)) for c, d, n in zip(full["Community"], full["Domain"], full["Name"])}
    existing_ids = {(ec._k(c), ec._k(d), ec._k(i)) for c, d, i in zip(full["Community"], full["Domain"], full["Data Id"])}
    identity = ("Community", "Domain", "Name")

    results, plan, seen_names, seen_ids = [], [], set(), set()
    for row_num, row in data_rows:
        errs, attrs = [], {}
        if _has_formula(row):
            errs.append("formulas are not allowed")
        for col in required:
            if _norm_safe(cfg, col, row.get(col)) is None:
                errs.append(f"'{col}' is required")

        comm, dom, name = row.get("Community"), row.get("Domain"), row.get("Name")
        if ec._k(comm) and ec._k(dom) and (ec._k(comm), ec._k(dom)) not in targets:
            # Same message whether it does not exist or belongs to another BL.
            errs.append("Community + Domain not found or not allowed")
        nkey = (ec._k(comm), ec._k(dom), ec._k(name))
        if all(nkey):
            if nkey in seen_names:
                errs.append("duplicate row (same Community, Domain and Name)")
            elif nkey in existing_names:
                errs.append("an asset with this name already exists in this Domain")
            seen_names.add(nkey)
        if "Data Id" in header and ec._k(row.get("Data Id")):
            ikey = (ec._k(comm), ec._k(dom), ec._k(row.get("Data Id")))
            if ikey in seen_ids:
                errs.append("duplicate Data Id in the file for this Domain")
            elif ikey in existing_ids:
                errs.append("this Data Id is already used in this Domain")
            seen_ids.add(ikey)

        for col in header:
            if not col or col in identity:
                continue
            try:
                v = _norm(cfg, col, row.get(col))
            except ValueError as e:
                errs.append(f"'{col}': {e}")
                continue
            if v is not None:
                attrs[col] = v

        status = "REJECTED" if errs else "CREATE"
        results.append({"row": row_num, "community": comm, "domain": dom, "name": name,
                        "status": status, "errors": errs})
        if status == "CREATE":
            plan.append({"community": str(comm).strip(), "domain": str(dom).strip(),
                         "name": str(name).strip(), "attributes": attrs})

    c = {s: sum(1 for r in results if r["status"] == s) for s in ("CREATE", "REJECTED")}
    proceed = c["CREATE"] > 0 and (c["REJECTED"] == 0 or ALLOW_PARTIAL)
    return {
        "mode": "create", "file_errors": [],
        "summary": {"rows": len(results), "to_create": c["CREATE"], "rejected": c["REJECTED"]},
        "rows": results, "ok_to_continue": proceed, "upload_plan": plan if proceed else [],
    }


def _fail(errors):
    return {"mode": None, "file_errors": errors, "summary": None, "rows": [], "ok_to_continue": False, "upload_plan": []}
