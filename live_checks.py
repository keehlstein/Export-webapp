"""
Checks on your REAL data, from a Dataiku notebook. READ-ONLY: nothing is written, Collibra is not called.

    import live_checks; live_checks.run()                 # uses the current Dataiku user as the test user
    live_checks.run(uid="1f86604")                         # or a given uid of your users table

Each line starts with OK, KO (something to fix) or INFO (to look at).
"""
import io
import json

import pandas as pd
from openpyxl import load_workbook

import export_core as ec
import import_core as ic

# ----------------------------------------------------------------------------
# CONFIG - same names as in webapp_backend.py
# ----------------------------------------------------------------------------
ASSET_TYPE = "BDD"
DATASET = "KPI_view_outputmodule"
GOV_DATASET = "governance_uid_community"

_results = []


def _say(level, name, detail=""):
    _results.append(level)
    print(f"{level:4} {name}" + (f"   ->   {detail}" if detail != "" else ""))


def _edit(xlsx, fn):
    wb = load_workbook(io.BytesIO(xlsx))
    fn(wb[ASSET_TYPE])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def run(uid=None):
    import dataiku
    _results.clear()
    cfg = ec.ASSET_TYPES[ASSET_TYPE]
    df = dataiku.Dataset(DATASET).get_dataframe()
    gov = dataiku.Dataset(GOV_DATASET).get_dataframe()
    uid = uid or dataiku.api_client().get_auth_info()["authIdentifier"]
    print(f"Source: {len(df)} rows | users table: {len(gov)} rows | test user: {uid}\n")

    # 1. Columns of the source dataset
    try:
        data = ec.normalize_columns(df, ASSET_TYPE)
        _say("OK", "source dataset has every expected column (incl. BL and Asset Id)")
    except ValueError as e:
        _say("KO", "source dataset columns", f"{e}\n     Columns found: {list(df.columns)}")
        return _summary()

    # 2. Users table
    missing = [c for c in (ec.GOV_UID_COL, ec.GOV_ENTITY_COL) if c not in gov.columns]
    if missing:
        _say("KO", "users table columns", f"missing {missing}; found {list(gov.columns)}")
        return _summary()
    _say("OK", "users table has the uid and community columns")
    try:
        entities = ec.get_user_entities(gov, uid)
        _say("OK", f"test user is mapped to {len(entities)} entity(ies)", entities)
    except PermissionError:
        _say("KO", "test user not found in the users table",
             f"uid '{uid}' (compare with /whoami). Example of uid values in the table: {gov[ec.GOV_UID_COL].head(3).tolist()}")
        return _summary()

    # 3. BL values vs users table
    bl_counts = data[ec.ENTITY_COLUMN].fillna("").map(ec._n).value_counts()
    no_rows = [e for e in sorted(gov[ec.GOV_ENTITY_COL].dropna().astype(str).unique()) if ec._n(e) not in bl_counts.index]
    (_say("KO", "users-table entities that match NO row of the BL column", no_rows) if no_rows
     else _say("OK", "every entity of the users table matches rows of the BL column"))
    known = {ec._n(e) for e in gov[ec.GOV_ENTITY_COL].dropna().astype(str)}
    orphan = int(sum(n for v, n in bl_counts.items() if v not in known))
    _say("INFO", f"{orphan} source rows belong to a BL absent from the users table (nobody can export them)")
    _say("INFO", "rows without any BL", int((bl_counts.get("", 0))))

    # 4. Key quality: Community + Domain + Data Id
    keys = [ec.make_key(c, d, i) for c, d, i in zip(data["Community"], data["Domain"], data["Data Id"])]
    empty = sum(k is None for k in keys)
    counts = pd.Series([k for k in keys if k is not None]).value_counts()
    dup_keys = int((counts > 1).sum())
    dup_rows = int(counts[counts > 1].sum())
    (_say("OK", "every row has a Community, Domain and Data Id") if empty == 0
     else _say("KO", "rows with an empty Community, Domain or Data Id (cannot be imported)", empty))
    (_say("OK", "the key Community + Domain + Data Id is unique") if dup_keys == 0
     else _say("KO", "duplicated keys (those rows can never be imported)", f"{dup_keys} keys, {dup_rows} rows"))
    if dup_keys:
        sample = data.loc[[k in set(counts[counts > 1].index[:3]) for k in keys], ["Community", "Domain", "Data Id", "Name"]].head(6)
        print(sample.to_string(index=False))

    # 5. Boolean and date columns
    for c in cfg.get("boolean", []):
        if c in data.columns:
            _say("INFO", f"'{c}' dtype={data[c].dtype}", data[c].astype(str).value_counts(dropna=False).head(5).to_dict())
    for c in cfg.get("date", []):
        if c in data.columns:
            _say("INFO", f"'{c}' dtype={data[c].dtype}, examples", data[c].dropna().astype(str).head(3).tolist())

    # 6. Export for the test user
    xlsx, rep = ec.build_export(df, gov, uid, ASSET_TYPE, cfg["columns"])
    (_say("OK", f"export built: {rep['rows']} rows, {len(xlsx) // 1024} KB, entities {rep['entities']}") if rep["rows"]
     else _say("KO", "export is empty for this user", "check the BL values"))
    if rep["unusable_rows"]:
        _say("INFO", "exported rows an import could not target", rep["unusable_rows"])
    if not rep["rows"]:
        return _summary()

    # 7. Import round trip, in memory (nothing is sent anywhere)
    r = ic.validate_import(xlsx, df, gov, uid, ASSET_TYPE)
    s = r["summary"]
    if r["file_errors"]:
        _say("KO", "untouched export is refused by the import", r["file_errors"])
    else:
        (_say("OK", "untouched export: nothing to update" + ("" if not s["rejected"] else f" (the {s['rejected']} rejected rows are the unusable-key rows)"), s)
         if s["to_update"] == 0 and s["rejected"] == rep["unusable_rows"]
         else _say("KO", "untouched export should give no change and no rejection (except unusable-key rows)", s))
        bad = [x for x in r["rows"] if x["status"] == "REJECTED"][:3]
        if bad:
            _say("INFO", "first rejected rows of the untouched export", [(x["row"], x["errors"]) for x in bad])

    ws0 = load_workbook(io.BytesIO(xlsx))[ASSET_TYPE]
    header = [c.value for c in ws0[1]]
    ok_rows = [i + 2 for i in range(ws0.max_row - 1)
               if ec.make_key(ws0.cell(row=i + 2, column=1).value, ws0.cell(row=i + 2, column=2).value, ws0.cell(row=i + 2, column=3).value) in set(counts[counts == 1].index)]
    if ok_rows:
        row = ok_rows[0]
        text_cols = [c for c in cfg["editable"] if c in header and c not in cfg.get("boolean", []) and c not in cfg.get("date", [])]
        if text_cols:
            tc = text_cols[0]
            r = ic.validate_import(_edit(xlsx, lambda w: w.cell(row=row, column=header.index(tc) + 1).__setattr__("value", "TEST MODIFIED")),
                                   df, gov, uid, ASSET_TYPE)
            seen = [x["changes"] for x in r["rows"] if x["status"] == "UPDATE"]
            _say("OK" if r["summary"]["to_update"] == 1 else "KO", f"one edit on '{tc}' is detected as exactly 1 update", seen)
        clearable = [c for c in cfg["editable"] if c in header and c not in cfg.get("required", [])
                     and pd.notna(ws0.cell(row=row, column=header.index(c) + 1).value)]
        if clearable:
            cc = clearable[0]
            r = ic.validate_import(_edit(xlsx, lambda w: w.cell(row=row, column=header.index(cc) + 1).__setattr__("value", None)), df, gov, uid, ASSET_TYPE)
            _say("OK" if r["summary"]["values_cleared"] == 1 else "KO", f"emptying '{cc}' is seen as 1 value cleared", r["summary"])
        r = ic.validate_import(_edit(xlsx, lambda w: w.cell(row=row, column=header.index("Data Id") + 1).__setattr__("value", "ZZ-NOT-A-DATA-ID")),
                               df, gov, uid, ASSET_TYPE)
        _say("OK" if r["summary"]["rejected"] >= 1 and r["summary"]["to_update"] == 0 else "KO", "a wrong Data Id is rejected", r["summary"])

    # 8. Another BL must get nothing from this file
    others = [u for u in gov[ec.GOV_UID_COL].astype(str).unique()
              if not (set(ec._n(e) for e in ec.get_user_entities(gov, u)) & set(ec._n(e) for e in entities))]
    if others:
        r = ic.validate_import(xlsx, df, gov, others[0], ASSET_TYPE)
        s = r["summary"] or {}
        _say("OK" if s and s.get("to_update") == 0 and s.get("unchanged") == 0 else "KO",
             f"a user of another BL (uid {others[0]}) gets nothing from this file", s)
    else:
        _say("INFO", "no user of a different BL in the users table: cross-BL test skipped")
    return _summary()


def _summary():
    ko = _results.count("KO")
    print(f"\n{_results.count('OK')} OK, {ko} KO, {_results.count('INFO')} INFO" + ("  - nothing to fix" if not ko else "  - fix the KO lines first"))
    return ko == 0
