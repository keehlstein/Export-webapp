"""
Connexion to the Wedata gateway: ONE OAuth client per API product ("profile").

  profile "export" : Output Module (read)          -> used by the export webapp
  profile "import" : Import API (write)            -> used by the import webapp only
  profile "core"   : Core API, needed for the jobs  -> follow-up of an import job

Why separate clients: least privilege (the export side can never write), and each API product
is subscribed separately on the gateway.

Compared with the previous class: no secret or token is ever printed, the token is cached and
renewed (expiry, and once on a 401), a raw `request()` method exists for the import API, and
TLS verification is one setting (VERIFY_TLS) instead of verify=False scattered in the code.
"""
import base64
import time
from io import StringIO

import pandas as pd
import requests

# ----------------------------------------------------------------------------
# CONFIG - TO FILL IN
# ----------------------------------------------------------------------------
PROXY_URL = "PUT-THE-SAME-PROXY-URL-AS-IN-YOUR-CURRENT-CLASS"
PROXIES = {"https": PROXY_URL}
VERIFY_TLS = False   # SECURITY TODO: replace with the path of the corporate CA bundle (verify=False disables the check)

# One entry per (environment, profile). The client id is not a secret; the SECRET stays in the
# Dataiku user secrets, under the key = client id (same convention as today).
# Copy your existing export values, and add the import / core ones once the subscriptions are done.
# The import product may have its own base URL: take it from the API portal.
CONFIG = {
    ("dev_marketplace", "export"): {"url_base": "FILL", "url_auth": "FILL", "client_id": "FILL"},
    ("dev_marketplace", "import"): {"url_base": "FILL", "url_auth": "FILL", "client_id": "FILL"},
    ("dev_marketplace", "core"):   {"url_base": "FILL", "url_auth": "FILL", "client_id": "FILL"},
    # ("staging_marketplace", "export"): {...}, ("prod_marketplace", "import"): {...}, ...
    # To isolate business lines later, profiles can carry the BL: ("prod_marketplace", "import:BL1")
}

HINTS = {
    401: "Authentication failed (token rejected).",
    403: "Access denied: is the client subscribed to this API product on the gateway?",
    404: "Path not found: check the base URL of this API product.",
}


class WedataError(Exception):
    pass


def dataiku_secret(key):
    """Reads a secret from the Dataiku user secrets. Never prints it."""
    import dataiku
    info = dataiku.api_client().get_auth_info(with_secrets=True)
    for secret in info.get("secrets", []):
        if secret["key"] == key:
            return secret["value"]
    raise WedataError("Secret not found in the Dataiku user secrets.")


class WedataConnexion:
    def __init__(self, env, profile="export", secret_lookup=dataiku_secret):
        cfg = CONFIG.get((env, profile))
        if not cfg or "FILL" in cfg.values():
            raise ValueError(f"No configuration filled in for ({env}, {profile}).")
        self.env, self.profile = env, profile
        self.url_base, self.url_auth, self.client_id = cfg["url_base"], cfg["url_auth"], cfg["client_id"]
        self._secret_lookup = secret_lookup
        self._token, self._expires_at = None, 0.0

    # ---- token ---------------------------------------------------------------
    def _fetch_token(self):
        secret = self._secret_lookup(self.client_id)
        basic = base64.b64encode(f"{self.client_id}:{secret}".encode("iso-8859-1")).decode("ascii")
        resp = requests.post(
            self.url_auth, data={"grant_type": "client_credentials"},
            headers={"Authorization": f"Basic {basic}", "Content-Type": "application/x-www-form-urlencoded"},
            proxies=PROXIES, verify=VERIFY_TLS, timeout=30)
        if not resp.ok:   # the body is NOT included: it may echo credentials
            raise WedataError(f"Token request refused for profile '{self.profile}' (HTTP {resp.status_code}).")
        body = resp.json()
        self._token = body["access_token"]
        self._expires_at = time.time() + int(body.get("expires_in", 300))

    def _ensure_token(self):
        if not self._token or time.time() > self._expires_at - 30:
            self._fetch_token()

    # ---- calls ---------------------------------------------------------------
    def request(self, method, path, **kwargs):
        """Raw call, no parsing: for the import API (file upload, JSON answers). Renews the token once on a 401."""
        self._ensure_token()
        for attempt in (1, 2):
            resp = requests.request(
                method, f"{self.url_base}/{path}", headers={"Authorization": f"Bearer {self._token}"},
                proxies=PROXIES, verify=VERIFY_TLS, timeout=kwargs.pop("timeout", 60), **kwargs)
            if resp.status_code == 401 and attempt == 1:
                self._fetch_token()
                continue
            return resp

    # ---- same behaviour as the previous class (Output Module returns CSV) ------
    def get_json_data(self, path):
        return self.request("GET", path).json()

    def post_json_data(self, path, json_data):
        resp = self.request("POST", path, data=json_data)
        resp.encoding = "utf-8"
        return pd.read_csv(StringIO(resp.text), sep=";", quotechar='"', escapechar="\\")


def explain(resp):
    """Short, safe message for an unsuccessful answer (never the raw body)."""
    return f"HTTP {resp.status_code}. {HINTS.get(resp.status_code, '')}".strip()
