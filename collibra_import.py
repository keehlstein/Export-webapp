"""
Collibra Import API (Excel) client: start a job, wait for it, read its report.
Written from the Wedata slides (POST import/excel-job, then GET jobs/{jobId}).
UNTESTED against a real Wedata: paths, states and report layout must be confirmed (see CONFIG).
Uses api.request(...), the raw call of WedataConnexion (api_connexion.py). No Dataiku import here.
"""
import json
import time

# ----------------------------------------------------------------------------
# CONFIG - TO CONFIRM WITH THE WEDATA TEAM
# ----------------------------------------------------------------------------
IMPORT_PATH = "import/excel-job"    # the gateway may expose it under another path / API product
JOB_PATH = "jobs/{job_id}"          # job API: documented as part of the "Core API" product
TERMINAL_STATES = {"COMPLETED", "CANCELED", "CANCELLED", "ERROR", "FAILED"}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class ImportApiError(Exception):
    def __init__(self, message, body=""):
        super().__init__(message)
        self.body = body   # raw answer, for the server logs only (never show it to the user)


def start_import(api, xlsx_bytes, template, *, simulation, sheet_name="Import",
                 file_name="import_file", batch_size=1000, continue_on_error=False):
    """Starts the job and returns its id. The same file and template are used for the simulation and the real import."""
    data = {
        "template": template if isinstance(template, str) else json.dumps(template),
        "simulation": str(bool(simulation)).lower(),
        "continueOnError": str(bool(continue_on_error)).lower(),
        "headerRow": "true",
        "sheetName": sheet_name,
        "fileName": file_name,
        "batchSize": str(batch_size),
        "sendNotification": "false",
        "saveResult": "false",
        "deleteFile": "false",
    }
    resp = api.request("POST", IMPORT_PATH,
                       files={"file": (f"{file_name}.xlsx", xlsx_bytes, XLSX_MIME)}, data=data)
    if not resp.ok:
        hint = {401: "token rejected", 403: "client not subscribed to the Import API product?",
                404: "check the import path"}.get(resp.status_code, "")
        raise ImportApiError(f"Import request refused (HTTP {resp.status_code}). {hint}".strip(), resp.text[:500])
    job = resp.json()
    if not job.get("id"):
        raise ImportApiError("No job id in the answer", resp.text[:500])
    return job["id"]


def wait_for_job(api, job_id, *, timeout_s=600, poll_s=2, sleep=time.sleep):
    """Polls the job until it reaches a terminal state, and returns the job."""
    deadline = time.time() + timeout_s
    while True:
        resp = api.request("GET", JOB_PATH.format(job_id=job_id))
        if not resp.ok:
            hint = " Client subscribed to the Core API product (jobs)?" if resp.status_code in (401, 403) else ""
            raise ImportApiError(f"Job status unavailable (HTTP {resp.status_code}).{hint}", resp.text[:500])
        job = resp.json()
        if str(job.get("state", "")).upper() in TERMINAL_STATES:
            return job
        if time.time() > deadline:
            raise ImportApiError("Timeout while waiting for the job")
        sleep(poll_s)


def parse_report(job):
    """The summary is a JSON text stored in the job's `message`."""
    msg = job.get("message")
    if isinstance(msg, dict):
        return msg
    try:
        return json.loads(msg) if msg else {}
    except (TypeError, ValueError):
        return {"raw": str(msg)[:2000]}


def summarize(report):
    """Every block carrying ADD / UPDATE / REMOVE counts, with its path. Tolerant: exact layout to confirm."""
    out = []

    def walk(node, path):
        if isinstance(node, dict):
            if {"ADD", "UPDATE", "REMOVE"} <= set(node):
                out.append({"path": " > ".join(path), "add": node["ADD"],
                            "update": node["UPDATE"], "remove": node["REMOVE"]})
            for k, v in node.items():
                if k != "IDS":
                    walk(v, path + [str(k)])
        elif isinstance(node, list):
            for v in node:
                walk(v, path)

    walk(report, [])
    return out


def run_job(api, xlsx_bytes, template, *, simulation, api_jobs=None, **kwargs):
    """Start + wait + read. `api` = the "import" connexion; `api_jobs` = the "core" connexion used to follow the job
    (same object if the import client is subscribed to both products). Returns what the webapp needs."""
    job_id = start_import(api, xlsx_bytes, template, simulation=simulation, **kwargs)
    job = wait_for_job(api_jobs or api, job_id)
    report = parse_report(job)
    return {"job_id": job_id, "simulation": simulation, "state": job.get("state"),
            "result": job.get("result"), "ok": job.get("state") == "COMPLETED" and job.get("result") == "SUCCESS",
            "report": report, "summary": summarize(report)}
