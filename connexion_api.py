"""
connexion_api.py - ONE file: gateway connexion + Excel import (test import and real import).

Same logic as the existing APIConnexion class (same name, same constructor idea, same methods:
get_credentiels, init_token, get_json_data, get_base, post_json_data, post_json), plus:
  - one OAuth client per API product ("profile"): export / import / core (jobs)
  - request(): raw call (no CSV parsing), needed for the import API
  - start_excel_import / get_job / wait_job
  - test_import() = simulation, run_import() = real import
  - no secret and no token is ever printed
No check of the file content here (on purpose, for now): see the warning in the import webapp.
"""
import base64
import json
import time
from io import StringIO

import pandas as pd
import requests

# ----------------------------------------------------------------------------
# CONFIG - COPY THE VALUES FROM YOUR CURRENT LIBRARY, ADD THE IMPORT ONES
# ----------------------------------------------------------------------------
PROXY_URL = "PUT-YOUR-PROXY-URL-HERE"          # same proxy as in your current library
PROXIES = {"https": PROXY_URL}
VERIFY_TLS = False   # same as your library today. SECURITY TODO: replace with the path of the corporate CA bundle.

# One block per (environment, profile). The client id is not a secret. The SECRET stays in the
# Dataiku user secrets, under the key = client id (same convention as your library).
#   "export": Output Module (what your library already does)
#   "import": Import API (own client id + secret, since it is another API product)
#   "core"  : Core API, used to follow the job. Optional: leave it as FILL if the import client can read jobs.
PROFILES = {
    ("dev_marketplace", "export"): {"url_base": "FILL", "url_auth": "FILL", "client_id": "FILL"},
    ("dev_marketplace", "import"): {"url_base": "FILL", "url_auth": "FILL", "client_id": "FILL"},
    ("dev_marketplace", "core"):   {"url_base": "FILL", "url_auth": "FILL", "client_id": "FILL"},
    # ("staging_marketplace", "export"): {...}, ("staging_marketplace", "import"): {...}, ...
    # ("prod_marketplace", "export"): {...},    ("prod_marketplace", "import"): {...}, ...
}

IMPORT_PATH = "import/excel-job"   # the gateway may expose it under another path
JOB_PATH = "jobs/{job_id}"
TERMINAL_STATES = {"COMPLETED", "CANCELED", "CANCELLED", "ERROR", "FAILED"}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TEMPLATE_PLACEHOLDERS = ("ATTRIBUTE-TYPE", "RELATION-TYPE", "PUT-", "FILL")   # a template still holding these is refused


class ImportApiError(Exception):
    def __init__(self, message, body=""):
        super().__init__(message)
        self.body = body   # raw answer: for the server log only, never for the user


def _configured(env, profile):
    cfg = PROFILES.get((env, profile))
    return bool(cfg) and "FILL" not in cfg.values()


class APIConnexion:
    def __init__(self, env, profile="export", secret_lookup=None):
        if not _configured(env, profile):
            raise ValueError(f"No configuration filled in for ({env}, {profile}) in PROFILES.")
        cfg = PROFILES[(env, profile)]
        self.env, self.profile = env, profile
        self.url_base, self.url_auth, self.client_id = cfg["url_base"], cfg["url_auth"], cfg["client_id"]
        self._secret_lookup = secret_lookup or self.get_credentiels
        self.token, self._expires_at = None, 0.0
        self.init_token()

    # ---- credentials and token (same logic as before, without any print of secrets) ----
    def get_credentiels(self, username):
        import dataiku
        info = dataiku.api_client().get_auth_info(with_secrets=True)
        for secret in info["secrets"]:
            if secret["key"] == username:
                return secret["value"]
        raise Exception("secret not found")

    def init_token(self):
        secret = self._secret_lookup(self.client_id)
        authorization = base64.b64encode(bytes(self.client_id + ":" + secret, "ISO-8859-1")).decode("ascii")
        headers = {"Authorization": f"Basic {authorization}", "Content-Type": "application/x-www-form-urlencoded"}
        response = requests.post(self.url_auth, data={"grant_type": "client_credentials"}, headers=headers,
                                 verify=VERIFY_TLS, proxies=PROXIES, timeout=30)
        if not response.ok:   # the body is NOT shown: it may echo credentials
            raise Exception(f"Token request refused for profile '{self.profile}' (HTTP {response.status_code}).")
        body = response.json()
        self.token = body["access_token"]
        self._expires_at = time.time() + int(body.get("expires_in", 300))

    # ---- raw call: renews the token when expired, and once on a 401 ----
    def request(self, method, path, **kwargs):
        if not self.token or time.time() > self._expires_at - 30:
            self.init_token()
        timeout = kwargs.pop("timeout", 60)
        for attempt in (1, 2):
            resp = requests.request(method, f"{self.url_base}/{path}",
                                    headers={"Authorization": f"Bearer {self.token}"},
                                    verify=VERIFY_TLS, proxies=PROXIES, timeout=timeout, **kwargs)
            if resp.status_code == 401 and attempt == 1:
                self.init_token()
                continue
            return resp

    # ---- same methods as your current library (Output Module answers in CSV) ----
    def get_json_data(self, table_filter):
        return self.request("GET", table_filter).json()

    def get_base(self):
        return self.request("GET", "")

    def post_json_data(self, table_filter, json_data):
        response = self.request("POST", table_filter, data=json_data)
        response.encoding = "utf-8"
        return pd.read_csv(StringIO(response.text), sep=";", quotechar='"', escapechar="\\")

    def post_json(self, table_filter, json_data):
        response = self.request("POST", table_filter, json=json_data)
        response.encoding = "utf-8"
        return pd.read_csv(StringIO(response.text), sep=";", quotechar='"', escapechar="\\")

    # ---- Excel import ----
    def start_excel_import(self, xlsx_bytes, template, simulation=True, file_name="import_file",
                           sheet_name=None, batch_size=1000, continue_on_error=False):
        """Starts the import job and returns its id. Same file and same template for the test and the real import."""
        data = {
            "template": template if isinstance(template, str) else json.dumps(template),
            "simulation": str(bool(simulation)).lower(),
            "continueOnError": str(bool(continue_on_error)).lower(),
            "headerRow": "true",
            "fileName": file_name,
            "batchSize": str(batch_size),
            "sendNotification": "false",
            "saveResult": "false",
            "deleteFile": "false",
        }
        if sheet_name:
            data["sheetName"] = sheet_name
        resp = self.request("POST", IMPORT_PATH, files={"file": (f"{file_name}.xlsx", xlsx_bytes, XLSX_MIME)}, data=data)
        if not resp.ok:
            hint = {401: "token rejected", 403: "client not subscribed to the Import API product?",
                    404: "check the import path"}.get(resp.status_code, "")
            raise ImportApiError(f"Import request refused (HTTP {resp.status_code}). {hint}".strip(), resp.text[:500])
        job = resp.json()
        if not job.get("id"):
            raise ImportApiError("No job id in the answer", resp.text[:500])
        return job["id"]

    def get_job(self, job_id):
        resp = self.request("GET", JOB_PATH.format(job_id=job_id))
        if not resp.ok:
            hint = " Client subscribed to the Core API product (jobs)?" if resp.status_code in (401, 403) else ""
            raise ImportApiError(f"Job status unavailable (HTTP {resp.status_code}).{hint}", resp.text[:500])
        return resp.json()

    def wait_job(self, job_id, timeout_s=600, poll_s=2, sleep=time.sleep):
        deadline = time.time() + timeout_s
        while True:
            job = self.get_job(job_id)
            if str(job.get("state", "")).upper() in TERMINAL_STATES:
                return job
            if time.time() > deadline:
                raise ImportApiError("Timeout while waiting for the job")
            sleep(poll_s)


# ----------------------------------------------------------------------------
# Report of the job
# ----------------------------------------------------------------------------
def parse_report(job):
    """The summary of the job is a JSON text stored in `message`."""
    msg = job.get("message")
    if isinstance(msg, dict):
        return msg
    try:
        return json.loads(msg) if msg else {}
    except (TypeError, ValueError):
        return {"raw": str(msg)[:2000]}


def summarize(report):
    """Every block carrying ADD / UPDATE / REMOVE counters, with its path. Tolerant: exact layout to confirm."""
    out = []

    def walk(node, path):
        if isinstance(node, dict):
            if {"ADD", "UPDATE", "REMOVE"} <= set(node):
                out.append({"path": " > ".join(path), "add": node["ADD"], "update": node["UPDATE"], "remove": node["REMOVE"]})
            for k, v in node.items():
                if k != "IDS":
                    walk(v, path + [str(k)])
        elif isinstance(node, list):
            for v in node:
                walk(v, path)

    walk(report, [])
    return out


# ----------------------------------------------------------------------------
# What you call: test_import(...) then run_import(...)
# ----------------------------------------------------------------------------
def check_template(template):
    """Returns the template as JSON text. Refuses an invalid JSON or a template that still holds placeholders."""
    text = template if isinstance(template, str) else json.dumps(template)
    try:
        json.loads(text)
    except ValueError:
        raise ValueError("The template is not valid JSON.")
    found = [p for p in TEMPLATE_PLACEHOLDERS if p in text]
    if found:
        raise ValueError(f"The template is not filled in yet (still contains {found}).")
    return text


def excel_import(env, xlsx_bytes, template, *, simulation, file_name="import_file", sheet_name=None,
                 timeout_s=600, **kwargs):
    api_import = APIConnexion(env, "import")
    api_jobs = APIConnexion(env, "core") if _configured(env, "core") else api_import
    job_id = api_import.start_excel_import(xlsx_bytes, check_template(template), simulation=simulation,
                                           file_name=file_name, sheet_name=sheet_name, **kwargs)
    job = api_jobs.wait_job(job_id, timeout_s=timeout_s)
    report = parse_report(job)
    return {"job_id": job_id, "simulation": simulation, "state": job.get("state"), "result": job.get("result"),
            "ok": job.get("state") == "COMPLETED" and job.get("result") == "SUCCESS",
            "report": report, "summary": summarize(report)}


def test_import(env, xlsx_bytes, template, **kwargs):
    """Simulation: nothing is changed in Collibra. Returns the job, the report and the ADD/UPDATE/REMOVE counters."""
    return excel_import(env, xlsx_bytes, template, simulation=True, **kwargs)


def run_import(env, xlsx_bytes, template, **kwargs):
    """REAL import: changes Collibra. Use the same file and template as the test import."""
    return excel_import(env, xlsx_bytes, template, simulation=False, **kwargs)
