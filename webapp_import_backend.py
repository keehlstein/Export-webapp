# Python backend of the IMPORT webapp (Dataiku STANDARD webapp: the `app` Flask object already exists).
# Needs only connexion_api.py in Libraries > python.
#
# WARNING: no check of the file content for now. Whoever can open this webapp can send ANY file to Collibra
# with the technical account. Use it only in DEV, with a few trusted testers.

import hashlib
import json
import re
import secrets
import time
import traceback

import dataiku
from flask import request, jsonify

from connexion_api import ImportApiError, check_template, run_import, test_import

# ----------------------------------------------------------------------------
# CONFIG
# ----------------------------------------------------------------------------
ENV = "dev_marketplace"        # dev_marketplace / staging_marketplace / prod_marketplace
ALLOW_PROD = False             # safety: the REAL import is refused on a prod_* environment unless True
GOV_DATASET = "governance_uid_community"
GOV_UID_COL, GOV_BL_COL = "uid", "community"
SHEET_NAME = None              # name of the sheet of the file; None = the API default
MAX_BYTES = 15 * 1024 * 1024
TOKEN_TTL_S = 3600             # a tested file can be imported within this delay
DEBUG = True                   # True: technical errors in the browser AND raw gateway answers in the log. False in production.

# Paste YOUR import template here (dict or JSON text). Column numbers ${n} follow the columns of the file.
# It is refused until the placeholders (ATTRIBUTE-TYPE..., RELATION-TYPE...) are replaced.
TEMPLATE = [
    {
        "resourceType": "Asset",
        "identifier": {"id": "${2}"},
        "name": "${4}",
        "attributes": {
            "ATTRIBUTE-TYPE-APPLICABILITY": [{"value": "${10}"}],
            "ATTRIBUTE-TYPE-SENIOR-MANAGEMENT-VALIDATION-DATE": [{"value": "${11}"}],
        },
        "relations": {
            "RELATION-TYPE-ID-LEAD-FILIERE:SOURCE": [
                {"name": "${13}", "domain": {"name": "${18}", "community": {"name": "${16}"}}}
            ]
        },
    }
]

PENDING = {}   # tested files waiting for confirmation, in memory (one process): token -> entry


# ----------------------------------------------------------------------------
def current_uid():
    """Identity comes from Dataiku (SSO), never from the browser."""
    info = dataiku.api_client().get_auth_info_from_browser_headers(dict(request.headers))
    return info["authIdentifier"]


def user_bls(uid):
    """BL(s) of the user, from the users table. Raises PermissionError if there is none."""
    gov = dataiku.Dataset(GOV_DATASET).get_dataframe()
    mask = gov[GOV_UID_COL].astype(str).str.strip().str.lower() == str(uid).strip().lower()
    bls = sorted(gov.loc[mask, GOV_BL_COL].dropna().astype(str).unique())
    if not bls:
        raise PermissionError("not mapped")
    return bls


def real_import_allowed():
    return ALLOW_PROD or not ENV.startswith("prod")


def cleanup():
    limit = time.time() - TOKEN_TTL_S
    for token in [t for t, e in PENDING.items() if e["created"] < limit]:
        del PENDING[token]


def error_response():
    tb = traceback.format_exc()
    print(tb)
    return jsonify({"error": tb[-400:] if DEBUG else "Internal error"}), 500


def public(result, **extra):
    """What the browser receives: counters and the report (truncated), never the raw gateway answers."""
    text = json.dumps(result["report"], indent=2, ensure_ascii=False)
    return {"job_id": result["job_id"], "state": result["state"], "result": result["result"], "ok": result["ok"],
            "summary": result["summary"], "report_text": text[:20000], "report_truncated": len(text) > 20000, **extra}


def log(action, uid, sha, **kw):
    # Traceability in the webapp Log tab: who, what file (hash), which job. No secret, no data.
    print(f"IMPORT {action} env={ENV} uid={uid} file_sha256={sha[:16]} " + " ".join(f"{k}={v}" for k, v in kw.items()))


# ----------------------------------------------------------------------------
@app.route("/me")
def me():
    try:
        uid = current_uid()
        bls = user_bls(uid)
    except PermissionError:
        return jsonify({"error": "not authorized"}), 403
    except Exception:
        return error_response()
    return jsonify({"uid": uid, "entities": bls, "env": ENV, "real_import_allowed": real_import_allowed()})


@app.route("/import/test", methods=["POST"])
def import_test():
    try:
        uid = current_uid()
        user_bls(uid)
    except PermissionError:
        return jsonify({"error": "not authorized"}), 403
    except Exception:
        return error_response()

    f = request.files.get("file")
    data = f.read() if f else b""
    if not f or not data:
        return jsonify({"error": "No file received."}), 400
    if not (f.filename or "").lower().endswith(".xlsx") or data[:2] != b"PK":
        return jsonify({"error": "An Excel file (.xlsx) is expected."}), 400
    if len(data) > MAX_BYTES:
        return jsonify({"error": f"File too large (max {MAX_BYTES // 1024 // 1024} MB)."}), 400
    try:
        template = check_template(TEMPLATE)
    except ValueError as e:
        return jsonify({"error": f"Import template not ready: {e}"}), 500

    sha = hashlib.sha256(data).hexdigest()
    job_name = f"webapp_{re.sub(r'[^A-Za-z0-9_-]', '', str(uid))}_{sha[:8]}"
    try:
        result = test_import(ENV, data, template, file_name=job_name + "_test", sheet_name=SHEET_NAME)
    except ImportApiError as e:
        print("IMPORT API ERROR (test):", e, "| answer:", e.body if DEBUG else "(hidden, DEBUG is False)")
        return jsonify({"error": str(e)}), 502
    except Exception:
        return error_response()

    cleanup()
    token = secrets.token_urlsafe(16)
    PENDING[token] = {"uid": uid, "bytes": data, "sha": sha, "filename": f.filename, "job_name": job_name,
                      "test_ok": result["ok"], "used": False, "created": time.time()}
    log("TEST", uid, sha, job=result["job_id"], ok=result["ok"])
    return jsonify(public(result, token=token, filename=f.filename, sha256=sha))


@app.route("/import/run", methods=["POST"])
def import_run():
    try:
        uid = current_uid()
        user_bls(uid)
    except PermissionError:
        return jsonify({"error": "not authorized"}), 403
    except Exception:
        return error_response()

    cleanup()
    entry = PENDING.get((request.get_json(force=True) or {}).get("token"))
    if not entry or entry["uid"] != uid:
        return jsonify({"error": "Unknown or expired test: run the test import again."}), 404
    if not entry["test_ok"]:
        return jsonify({"error": "The test import did not succeed: the real import is refused."}), 400
    if entry["used"]:
        return jsonify({"error": "This file was already imported. Run a new test to import again."}), 409
    if not real_import_allowed():
        return jsonify({"error": f"Real import is disabled on {ENV}."}), 403
    entry["used"] = True   # one shot, even if it fails: a new test is required
    try:
        result = run_import(ENV, entry["bytes"], check_template(TEMPLATE),
                            file_name=entry["job_name"] + "_run", sheet_name=SHEET_NAME)
    except ImportApiError as e:
        print("IMPORT API ERROR (run):", e, "| answer:", e.body if DEBUG else "(hidden, DEBUG is False)")
        return jsonify({"error": str(e)}), 502
    except Exception:
        return error_response()
    finally:
        entry["bytes"] = None   # the file is no longer kept in memory
    log("RUN", uid, entry["sha"], job=result["job_id"], ok=result["ok"])
    return jsonify(public(result, filename=entry["filename"], sha256=entry["sha"]))
