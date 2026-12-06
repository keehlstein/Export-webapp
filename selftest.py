"""
Automatic self-test of everything built so far, on FAKE data. No Collibra, no network.

Dataiku: put all the .py files of the "libraries" folder in  Code > Libraries > python,
then in a notebook:    import selftest; selftest.main()
Elsewhere:             python selftest.py
"""
import contextlib
import io
import json
from datetime import datetime
from unittest import mock

import pandas as pd
from openpyxl import load_workbook

import api_connexion as wc
import audit_core as au
import collibra_import as ci
import export_core as ec
import import_core as ic

RESULTS = []


def check(name, condition, detail=""):
    RESULTS.append((bool(condition), name, detail))


def raises(exc, fn, *a, **k):
    try:
        fn(*a, **k)
    except exc:
        return True
    except Exception:
        return False
    return False


# ----------------------------------------------------------------------------
# Fake data
# ----------------------------------------------------------------------------
def make_bdd(with_ambiguous=False):
    rows = [  # asset id, community, domain, data id, name, BL, applicability, date, lead filiere
        ("a0", "ComA", "Dom1", "D1", "n0", "Arval", True, "2026-01-01", "L"),
        ("a1", "ComA", "Dom2", "D1", "n1", "Arval", True, "2026-01-01", "L"),   # same Data Id, other Domain: valid
        ("a2", "ComA", "Dom1", "D2", "n2", "Arval", False, "2026-01-01", "L"),
        ("a3", "ComA", "Dom1", "D3", "n3", "Arval", None, None, None),          # empty values
        ("a6", "ComB", "Dom1", "D1", "n6", "Other", True, "2026-01-01", "L"),   # another BL
    ]
    if with_ambiguous:
        rows += [("a4", "ComA", "Dom3", "D9", "n4", "Arval", True, "2026-01-01", "L"),
                 ("a5", "ComA", "Dom3", "D9", "n5", "Arval", True, "2026-01-01", "L")]   # same key twice
    n = len(rows)
    return pd.DataFrame({
        "Asset Id": [r[0] for r in rows], "Community": [r[1] for r in rows], "Domain": [r[2] for r in rows],
        "Data Id": [r[3] for r in rows], "Name": [r[4] for r in rows],
        "Full Name": [f"{r[1]}>{r[2]}>{r[4]}" for r in rows], "BL": [r[5] for r in rows], "asset Type": ["BDD"] * n,
        "Data Domain Manager last name": ["x"] * n, "Data Domain Frist Name": ["y"] * n,
        "Data DomainManager UserName": ["u"] * n, "Applicability": [r[6] for r in rows],
        "Senio management validation date": [r[7] for r in rows], "Lead Filières": [r[8] for r in rows]})


GOV = pd.DataFrame({"uid": ["u1", "u2"], "community": ["Arval", "Other"]})
BDD_COLS = ec.ASSET_TYPES["BDD"]["columns"]


def col(ws, name):
    return [c.value for c in ws[1]].index(name) + 1


def find(ws, domain, data_id):
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=col(ws, "Domain")).value == domain and ws.cell(row=r, column=col(ws, "Data Id")).value == data_id:
            return r


def edit(xlsx, sheet, fn):
    wb = load_workbook(io.BytesIO(xlsx))
    fn(wb[sheet])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def update(x, df, uid="u1", asset="BDD"):
    return ic.validate_import(x, df, GOV, uid, asset, mode="update")


# ----------------------------------------------------------------------------
# 1. Export
# ----------------------------------------------------------------------------
def test_export():
    df = make_bdd(with_ambiguous=True)
    x, rep = ec.build_export(df, GOV, "u1", "BDD", BDD_COLS)
    ws = load_workbook(io.BytesIO(x))["BDD"]
    header = [c.value for c in ws[1]]
    check("export: only the BL's rows (6 of 7)", rep["rows"] == 6, rep["rows"])
    check("export: key columns first", header[:3] == ["Community", "Domain", "Data Id"], header[:3])
    check("export: rows with unusable key counted (2)", rep["unusable_rows"] == 2, rep["unusable_rows"])
    check("export: no other BL in the file", "n6" not in [c.value for c in ws[col(ws, "Name")]])
    check("export: sheet protected, key locked, editable unlocked",
          ws.protection.sheet and ws.cell(row=2, column=1).protection.locked and not ws.cell(row=2, column=col(ws, "Name")).protection.locked)
    check("export: Applicability as true/false + dropdown",
          ws.cell(row=2, column=col(ws, "Applicability")).value in ("true", "false") and len(ws.data_validations.dataValidation) == 1)
    check("export: key columns frozen", ws.freeze_panes == "D2", ws.freeze_panes)
    x2, rep2 = ec.build_export(df, GOV, "u1", "BDD", ["Name"])
    check("export: subset of columns keeps the key", [c.value for c in load_workbook(io.BytesIO(x2))["BDD"][1]] == ["Community", "Domain", "Data Id", "Name"])
    check("export: other BL user gets only his rows", ec.build_export(df, GOV, "u2", "BDD", ["Name"])[1]["rows"] == 1)
    check("export: unmapped user refused", raises(PermissionError, ec.build_export, df, GOV, "nobody", "BDD", ["Name"]))
    check("export: entity not allowed refused", raises(PermissionError, ec.build_export, df, GOV, "u1", "BDD", ["Name"], "Other"))
    check("export: unknown column refused", raises(ValueError, ec.build_export, df, GOV, "u1", "BDD", ["Hack"]))
    check("export: uid case-insensitive", ec.build_export(df, GOV, " U1 ", "BDD", ["Name"])[1]["rows"] == 6)
    df_bl = df.copy()
    df_bl.loc[df_bl["Asset Id"] == "a0", "BL"] = "  ARVAL "
    check("export: BL case/space tolerant", ec.build_export(df_bl, GOV, "u1", "BDD", ["Name"])[1]["rows"] == 6)
    check("export: missing source column explained", raises(ValueError, ec.build_export, df.drop(columns="BL"), GOV, "u1", "BDD", ["Name"]))


# ----------------------------------------------------------------------------
# 2. Import, update mode
# ----------------------------------------------------------------------------
def test_update():
    df = make_bdd()
    xl, _ = ec.build_export(df, GOV, "u1", "BDD", BDD_COLS)
    r = update(xl, df)
    check("update: untouched export = nothing to do", r["summary"]["to_update"] == 0 and r["summary"]["rejected"] == 0, r["summary"])

    def e1(ws):
        ws.cell(row=find(ws, "Dom2", "D1"), column=col(ws, "Name")).value = "NEW"
        ws.cell(row=find(ws, "Dom1", "D2"), column=col(ws, "Applicability")).value = "true"
        ws.cell(row=find(ws, "Dom1", "D3"), column=col(ws, "Senior Management Validation Date")).value = datetime(2026, 5, 1)
        ws.delete_rows(find(ws, "Dom1", "D1"))                       # a row removed: allowed
    r = update(edit(xl, "BDD", e1), df)
    check("update: 3 edits found, deleted row ignored", r["summary"]["to_update"] == 3 and r["summary"]["rejected"] == 0, r["summary"])
    check("update: same Data Id in another Domain hits the right asset",
          any(p["asset_id"] == "a1" and p["changes"] == {"Name": "NEW"} for p in r["upload_plan"]))
    check("update: ok_to_continue", r["ok_to_continue"])

    def e2(ws):
        ws.cell(row=find(ws, "Dom1", "D1"), column=col(ws, "Lead Filières")).value = None
    r = update(edit(xl, "BDD", e2), df)
    check("update: present column + empty cell = value cleared", r["summary"]["values_cleared"] == 1, r["summary"])

    def e3(ws): ws.delete_cols(col(ws, "Lead Filières"))
    check("update: absent column = nothing changes", update(edit(xl, "BDD", e3), df)["summary"]["to_update"] == 0)

    def e4(ws): ws.cell(row=find(ws, "Dom1", "D1"), column=col(ws, "Name")).value = None
    r = update(edit(xl, "BDD", e4), df)
    check("update: required field cannot be emptied", r["summary"]["rejected"] == 1 and "'Name' is required" in r["rows"][0]["errors"])

    def e5(ws): ws.cell(row=find(ws, "Dom1", "D2"), column=col(ws, "Full Name")).value = "tampered"
    check("update: read-only column modified is rejected", update(edit(xl, "BDD", e5), df)["summary"]["rejected"] == 1)

    def e6(ws): ws.cell(row=find(ws, "Dom1", "D2"), column=col(ws, "Data Id")).value = "D3"
    check("update: redirecting to another asset is rejected", update(edit(xl, "BDD", e6), df)["summary"]["rejected"] >= 1)

    def e7(ws):
        r_ = ws.max_row + 1
        for name, v in (("Community", "ComB"), ("Domain", "Dom1"), ("Data Id", "D1")):
            ws.cell(row=r_, column=col(ws, name)).value = v
    r = update(edit(xl, "BDD", e7), df)
    check("update: another BL's asset rejected, generic message",
          r["summary"]["rejected"] == 1 and r["rows"][-1]["errors"] == ["Community + Domain + Data Id not found or not allowed"])
    check("update: user of another BL rejected on every row", update(xl, df, uid="u2")["summary"]["rejected"] == 4)

    def e8(ws):
        r_ = find(ws, "Dom1", "D1")
        ws.cell(row=r_, column=col(ws, "Community")).value = "  comA "
        ws.cell(row=r_, column=col(ws, "Domain")).value = "DOM1"
        ws.cell(row=r_, column=col(ws, "Name")).value = "chg"
    check("update: key tolerant to case and spaces", update(edit(xl, "BDD", e8), df)["summary"]["to_update"] == 1)

    def e9(ws): ws.append([c.value for c in ws[find(ws, "Dom1", "D3")]])
    check("update: duplicate row rejected", update(edit(xl, "BDD", e9), df)["summary"]["rejected"] >= 1)

    def e10(ws):
        ws.cell(row=find(ws, "Dom1", "D1"), column=col(ws, "Applicability")).value = "maybe"
        ws.cell(row=find(ws, "Dom2", "D1"), column=col(ws, "Senior Management Validation Date")).value = "03/12/2026"
        ws.cell(row=find(ws, "Dom1", "D2"), column=col(ws, "Lead Filières")).value = "=1+1"
    r = update(edit(xl, "BDD", e10), df)
    check("update: bad boolean, bad date, formula rejected", r["summary"]["rejected"] == 3, r["summary"])

    def e11(ws): ws.cell(row=1, column=col(ws, "Name")).value = "Nom"
    check("update: renamed column refused (file error)", update(edit(xl, "BDD", e11), df)["file_errors"][0]["code"] == "E_COLUMNS")
    def e12(ws): ws.delete_cols(col(ws, "Domain"))
    check("update: missing key column refused", update(edit(xl, "BDD", e12), df)["file_errors"][0]["code"] == "E_COLUMNS")
    check("update: wrong sheet name refused", update(edit(xl, "BDD", lambda ws: setattr(ws, "title", "Sheet1")), df)["file_errors"][0]["code"] == "E_ASSET_TYPE")
    check("update: garbage file refused", update(b"not an excel", df)["file_errors"][0]["code"] == "E_FILE")
    check("update: unmapped user refused", raises(PermissionError, ic.validate_import, xl, df, GOV, "nobody", "BDD"))
    check("update: creation not available for BDD", ic.validate_import(xl, df, GOV, "u1", "BDD", mode="create")["file_errors"][0]["code"] == "E_MODE")

    def e13(ws):
        ws.cell(row=find(ws, "Dom2", "D1"), column=col(ws, "Name")).value = "OK CHANGE"
        ws.cell(row=find(ws, "Dom1", "D1"), column=col(ws, "Data Id")).value = "UNKNOWN"
    x13 = edit(xl, "BDD", e13)
    r = update(x13, df)
    check("update: one rejected row blocks the whole upload by default",
          ic.ALLOW_PARTIAL is False and r["ok_to_continue"] is False and r["upload_plan"] == [], r["summary"])
    saved_partial = ic.ALLOW_PARTIAL
    ic.ALLOW_PARTIAL = True
    try:
        r = update(x13, df)
    finally:
        ic.ALLOW_PARTIAL = saved_partial
    check("update: ALLOW_PARTIAL uploads only the valid rows",
          r["ok_to_continue"] and [p["asset_id"] for p in r["upload_plan"]] == ["a1"], r["upload_plan"])

    dfa = make_bdd(with_ambiguous=True)
    xa, _ = ec.build_export(dfa, GOV, "u1", "BDD", BDD_COLS)
    r = update(xa, dfa)
    check("update: ambiguous key in the source rejected", r["summary"]["rejected"] == 2, r["summary"])
    xs, _ = ec.build_export(df, GOV, "u1", "BDD", ["Name"])
    r = update(edit(xs, "BDD", lambda ws: ws.cell(row=2, column=col(ws, "Name")).__setattr__("value", "chg")), df)
    check("update: export of a subset of columns imports fine", r["summary"]["to_update"] == 1)


# ----------------------------------------------------------------------------
# 3. Import, creation mode (fake DQR config: the real columns are still to be provided)
# ----------------------------------------------------------------------------
def test_create():
    saved = dict(ec.ASSET_TYPES)
    ec.ASSET_TYPES["DQR"] = {
        "modes": ["update", "create"],
        "columns": ["Community", "Domain", "Data Id", "Name", "Full Name", "Description", "Critical", "Review Date"],
        "editable": ["Name", "Description", "Critical", "Review Date"], "boolean": ["Critical"], "date": ["Review Date"],
        "required": ["Name"], "create_columns": ["Community", "Domain", "Name", "Data Id", "Description", "Critical", "Review Date"],
        "create_required": ["Community", "Domain", "Name", "Description"]}
    try:
        dq = pd.DataFrame({"Asset Id": ["r0", "r1", "r2"], "Community": ["ComA", "ComA", "ComB"], "Domain": ["Dom1", "Dom2", "DomX"],
                           "Data Id": ["R1", "R2", "R3"], "Name": ["Rule one", "Rule two", "Rule three"], "Full Name": ["x"] * 3,
                           "BL": ["Arval", "Arval", "Other"], "Description": ["d"] * 3, "Critical": [True] * 3, "Review Date": ["2026-01-01"] * 3})
        t, rep = ec.build_template(dq, GOV, "u1", "DQR")
        wb = load_workbook(io.BytesIO(t))
        targets = [[c.value for c in r] for r in wb["Allowed targets"].iter_rows(min_row=2)]
        check("create: template lists only the BL's targets", sorted(targets) == [["ComA", "Dom1"], ["ComA", "Dom2"]], targets)
        check("create: template has required/optional headers and a dropdown", len(wb["DQR"].data_validations.dataValidation) == 1)
        check("create: no template for BDD", raises(ValueError, ec.build_template, make_bdd(), GOV, "u1", "BDD"))

        def fill(rows):
            return edit(t, "DQR", lambda ws: [ws.append([d.get(c.value) for c in ws[1]]) for d in rows])

        def run(rows): return ic.validate_import(fill(rows), dq, GOV, "u1", "DQR", mode="create")
        good = [{"Community": "ComA", "Domain": "Dom1", "Name": "New A", "Description": "x", "Critical": "true", "Review Date": datetime(2026, 6, 1)},
                {"Community": "ComA", "Domain": "Dom2", "Name": "New B", "Description": "y", "Data Id": "R99"}]
        r = run(good)
        check("create: 2 valid rows planned", r["summary"]["to_create"] == 2 and r["ok_to_continue"], r["summary"])
        check("create: plan carries name and attributes", r["upload_plan"][0]["name"] == "New A" and r["upload_plan"][0]["attributes"]["Critical"] == "true", r["upload_plan"][0])
        check("create: required fields enforced", run([{"Community": "ComA", "Domain": "Dom1", "Name": "", "Description": ""}])["summary"]["rejected"] == 1)
        r = run([{"Community": "ComB", "Domain": "DomX", "Name": "n", "Description": "d"}, {"Community": "ComZ", "Domain": "DomZ", "Name": "n2", "Description": "d"}])
        check("create: target of another BL or unknown rejected, same message",
              r["summary"]["rejected"] == 2 and {tuple(x["errors"]) for x in r["rows"]} == {("Community + Domain not found or not allowed",)})
        check("create: existing name (case/spaces) rejected", run([{"Community": "ComA", "Domain": "Dom1", "Name": "  RULE ONE ", "Description": "d"}])["summary"]["rejected"] == 1)
        check("create: duplicate rows in the file rejected", run([good[0], good[0]])["summary"]["rejected"] == 1)
        check("create: Data Id already used rejected", run([{"Community": "ComA", "Domain": "Dom1", "Name": "n", "Description": "d", "Data Id": "r1"}])["summary"]["rejected"] == 1)
        r = run([{"Community": "ComA", "Domain": "Dom1", "Name": "n", "Description": "=1+1", "Critical": "maybe", "Review Date": "03/12/2026"}])
        check("create: formula, bad boolean, bad date rejected", len(r["rows"][0]["errors"]) == 3, r["rows"][0]["errors"])
        check("create: unknown column refused", ic.validate_import(edit(t, "DQR", lambda ws: (ws.cell(row=1, column=1).__setattr__("value", "Comunity"), ws.append(["a", "b", "c", "d"]))), dq, GOV, "u1", "DQR", mode="create")["file_errors"][0]["code"] == "E_COLUMNS")
        check("create: empty template refused", ic.validate_import(t, dq, GOV, "u1", "DQR", mode="create")["file_errors"][0]["code"] == "E_EMPTY")
        x, _ = ec.build_export(dq, GOV, "u1", "DQR", ec.ASSET_TYPES["DQR"]["columns"])
        r = edit(x, "DQR", lambda ws: ws.cell(row=2, column=col(ws, "Description")).__setattr__("value", "edited"))
        check("create: update mode also works for DQR", ic.validate_import(r, dq, GOV, "u1", "DQR")["summary"]["to_update"] == 1)
    finally:
        ec.ASSET_TYPES.clear()
        ec.ASSET_TYPES.update(saved)


# ----------------------------------------------------------------------------
# 4. Audit trail
# ----------------------------------------------------------------------------
def test_audit():
    df = make_bdd()
    xl, _ = ec.build_export(df, GOV, "u1", "BDD", BDD_COLS)

    def e(ws):
        ws.cell(row=find(ws, "Dom1", "D1"), column=col(ws, "Name")).value = "NEW"
        ws.cell(row=find(ws, "Dom2", "D1"), column=col(ws, "Lead Filières")).value = None
    fb = edit(xl, "BDD", e)
    rep = update(fb, df)
    rec = au.start_record(rep, import_id=au.new_import_id(), uid="u1", dss_user="login1", asset_type="BDD", mode="update",
                          filename="f.xlsx", file_bytes=fb, entities=["Arval"], environment="dev")
    ops = sorted((c["operation"], c["column"], c["old_value"], c["new_value"]) for c in rec["changes"])
    check("audit: who, status and file hash recorded", rec["uid"] == "u1" and rec["status"] == "CHECKED" and len(rec["file"]["sha256"]) == 64)
    check("audit: every change with old and new value", ops == [("CLEAR", "Lead Filières", "L", None), ("SET", "Name", "n0", "NEW")], ops)
    au.add_event(rec, "CONFIRMED", "u1")
    au.finalize(rec, "PARTIAL", "u1", collibra={"job_id": "J1"}, failed_rows=[rec["changes"][0]["row"]])
    check("audit: outcome per change", {c["outcome"] for c in rec["changes"]} == {"APPLIED", "FAILED"})
    check("audit: events trace", [x["event"] for x in rec["events"]] == ["CHECKED", "CONFIRMED", "PARTIAL"])
    check("audit: JSON serializable", bool(json.dumps(au._clean(rec))))
    im, ch = au.to_frames([rec])
    check("audit: flat tables", im.shape[0] == 1 and ch.shape[0] == 2)
    bad = update(edit(xl, "BDD", lambda ws: ws.cell(row=2, column=col(ws, "Data Id")).__setattr__("value", "ZZ")), df)
    rb = au.start_record(bad, import_id=au.new_import_id(), uid="u1", dss_user="l", asset_type="BDD", mode="update",
                         filename="x", file_bytes=b"x", entities=["Arval"], environment="dev")
    check("audit: blocked import traced without changes", rb["status"] == "BLOCKED" and rb["changes"] == [] and len(rb["rejected"]) == 1)
    for st, fr, exp in (("SUCCEEDED", [], ["APPLIED"]), ("FAILED", [], ["NOT_APPLIED"])):
        r2 = {"changes": [{"row": 2, "outcome": "PLANNED"}], "events": [], "status": "x"}
        au.finalize(r2, st, "u1", failed_rows=fr)
        check(f"audit: finalize {st}", [c["outcome"] for c in r2["changes"]] == exp)


# ----------------------------------------------------------------------------
# 5. Collibra import client (fake answers, as in the Wedata slides)
# ----------------------------------------------------------------------------
class _R:
    def __init__(self, status=200, body=None, text=None):
        self.status_code, self._b, self.ok = status, body, 200 <= status < 300
        self.text = text if text is not None else json.dumps(body)

    def json(self): return self._b


class _Api:
    def __init__(self, answers): self.answers, self.calls = list(answers), []
    def request(self, method, path, **kw): self.calls.append((method, path, kw)); return self.answers.pop(0)


def test_collibra_import():
    msg = json.dumps({"type": "SIMULATION_REPORT", "types": {"Data Concept": {"ADD": 0, "UPDATE": 2, "REMOVE": 0, "IDS": ["x"]}},
                      "attributes": {"Applicability": {"ADD": 0, "UPDATE": 1, "REMOVE": 1}}})
    done = {"id": "J1", "state": "COMPLETED", "result": "SUCCESS", "message": msg}
    nosleep = lambda s: None
    a = _Api([_R(200, {"id": "J1"})])
    ci.start_import(a, b"x", {"k": 1}, simulation=True)
    d = a.calls[0][2]["data"]
    check("import api: POST import/excel-job with simulation + headerRow",
          a.calls[0][:2] == ("POST", "import/excel-job") and d["simulation"] == "true" and d["headerRow"] == "true" and isinstance(d["template"], str))
    check("import api: waits WAITING > RUNNING > COMPLETED",
          ci.wait_for_job(_Api([_R(200, {"state": "WAITING"}), _R(200, {"state": "RUNNING"}), _R(200, done)]), "J1", sleep=nosleep)["state"] == "COMPLETED")
    imp, core = _Api([_R(200, {"id": "J1"})]), _Api([_R(200, {"state": "WAITING"}), _R(200, done)])
    orig = ci.wait_for_job
    ci.wait_for_job = lambda api, jid, **k: orig(api, jid, sleep=nosleep, **k)
    try:
        r = ci.run_job(imp, b"x", {}, simulation=True, api_jobs=core)
    finally:
        ci.wait_for_job = orig
    check("import api: import call on the import client, polling on the core client",
          r["ok"] and [c[1] for c in imp.calls] == ["import/excel-job"] and [c[1] for c in core.calls] == ["jobs/J1"] * 2)
    check("import api: ADD/UPDATE/REMOVE counters read", {(s["path"], s["remove"]) for s in r["summary"]} >= {("attributes > Applicability", 1)}, r["summary"])
    for st in (401, 403, 404, 500):
        check(f"import api: HTTP {st} on import refused", raises(ci.ImportApiError, ci.start_import, _Api([_R(st, text="body")]), b"x", {}, simulation=True))
    check("import api: HTTP 403 on jobs explained", raises(ci.ImportApiError, orig, _Api([_R(403, text="no")]), "J"))
    check("import api: timeout", raises(ci.ImportApiError, orig, _Api([_R(200, {"state": "RUNNING"})] * 5), "J", timeout_s=-1, sleep=nosleep))
    err = _Api([_R(200, {"id": "J3"}), _R(200, {"state": "COMPLETED", "result": "ERROR", "message": "not json"})])
    check("import api: failed job reported as not ok", ci.run_job(err, b"x", {}, simulation=True)["ok"] is False)


# ----------------------------------------------------------------------------
# 6. Gateway connexion (mocked HTTP, nothing is sent)
# ----------------------------------------------------------------------------
def test_connexion():
    import base64
    saved = dict(wc.CONFIG)
    for prof, cid in (("export", "C-EXP"), ("import", "C-IMP"), ("core", "C-COR")):
        wc.CONFIG[("t", prof)] = {"url_base": f"https://gw/{prof}", "url_auth": "https://gw/token", "client_id": cid}
    secrets = {"C-EXP": "s1", "C-IMP": "s2", "C-COR": "s3"}
    look = lambda k: secrets[k]
    conn = lambda prof: wc.WedataConnexion("t", prof, secret_lookup=look)
    sent = []

    def fake_post(url, data=None, headers=None, **k):
        sent.append(base64.b64decode(headers["Authorization"].split()[1]).decode())
        return _R(200, {"access_token": f"tok{len(sent)}", "expires_in": 3600})

    out = io.StringIO()
    try:
        with contextlib.redirect_stdout(out):
            with mock.patch.object(wc.requests, "post", side_effect=fake_post), \
                    mock.patch.object(wc.requests, "request", return_value=_R(200, {})) as rq:
                for prof in ("export", "import", "core"):
                    conn(prof).request("GET", "x")
                creds, urls = list(sent), [c.args[1] for c in rq.call_args_list]
                sent.clear()
                c = conn("import")
                for _ in range(3):
                    c.request("GET", "x")
                n_cached = len(sent)
                c._expires_at = 0
                c.request("GET", "x")
                n_renewed = len(sent)
            calls = []
            sent.clear()

            def fake_request(m, u, headers=None, **k):
                calls.append(headers["Authorization"])
                return _R(401) if len(calls) == 1 else _R(200, {})

            with mock.patch.object(wc.requests, "post", side_effect=fake_post), \
                    mock.patch.object(wc.requests, "request", side_effect=fake_request):
                r = conn("export").request("GET", "x")
            n_retry_tokens = len(sent)
            with mock.patch.object(wc.requests, "post", return_value=_R(401, text="BODY s2")):
                try:
                    conn("import").request("GET", "x")
                    msg = ""
                except wc.WedataError as e:
                    msg = str(e)
        check("connexion: each profile sends its own client id and secret", creds == ["C-EXP:s1", "C-IMP:s2", "C-COR:s3"], creds)
        check("connexion: each profile calls its own base url", urls == ["https://gw/export/x", "https://gw/import/x", "https://gw/core/x"], urls)
        check("connexion: token cached (1 request for 3 calls)", n_cached == 1, n_cached)
        check("connexion: token renewed after expiry", n_renewed == 2, n_renewed)
        check("connexion: one retry with a new token after a 401", r.status_code == 200 and n_retry_tokens == 2 and calls[0] != calls[1], calls)
        check("connexion: refused token explained without body or secret", "401" in msg and "s2" not in msg and "BODY" not in msg, msg)
        check("connexion: unfilled configuration refused", raises(ValueError, wc.WedataConnexion, "prod", "import"))
        check("connexion: nothing printed (no secret, no token)", out.getvalue() == "", repr(out.getvalue()))
    finally:
        wc.CONFIG.clear()
        wc.CONFIG.update(saved)


# ----------------------------------------------------------------------------
def main():
    RESULTS.clear()
    for name, fn in (("Export", test_export), ("Import - update", test_update), ("Import - create", test_create),
                     ("Audit", test_audit), ("Import API client", test_collibra_import), ("Gateway connexion", test_connexion)):
        before = len(RESULTS)
        try:
            fn()
        except Exception as e:   # a crash is a failure, with its cause
            RESULTS.append((False, f"{name}: the test crashed", repr(e)))
        group = RESULTS[before:]
        print(f"\n== {name}: {sum(1 for r in group if r[0])}/{len(group)}")
        for ok, label, detail in group:
            print(("  OK  " if ok else "  KO  ") + label + ("" if ok or detail == "" else f"   -> {detail}"))
    failed = [r for r in RESULTS if not r[0]]
    print(f"\nRESULT: {len(RESULTS) - len(failed)}/{len(RESULTS)} checks passed" + ("  - ALL GOOD" if not failed else f"  - {len(failed)} FAILED"))
    return not failed


if __name__ == "__main__":
    raise SystemExit(0 if main() else 1)
