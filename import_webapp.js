// Front end of the IMPORT webapp (JS tab of a Dataiku Standard webapp).
// Talks to the Python backend: GET /me, POST /import/test (the file), POST /import/run (the token of a tested file).

const EXPORT_WEBAPP_URL = "";   // optional: URL of the export webapp, shows a "Go to the export" link

const $ = (id) => document.getElementById(id);
const state = { token: null, file: null };

function showStatus(message, kind) {
  const el = $("status");
  el.textContent = message;
  el.className = "status" + (kind === "error" ? " error" : "");
  el.hidden = !message;
}

async function callBackend(path, options) {
  const resp = await fetch(getWebAppBackendUrl(path), options);
  let body = {};
  try { body = await resp.json(); } catch (_) {}
  if (!resp.ok) {
    const msg = resp.status === 403 ? "You are not authorized to use this tool." : (body.error || "Request failed (HTTP " + resp.status + ").");
    throw new Error(msg);
  }
  return body;
}

function renderSummary(result) {
  const box = $("summary");
  box.innerHTML = "";
  if (!result.summary.length) {
    const p = document.createElement("p");
    p.className = "hint";
    p.textContent = "No ADD / UPDATE / REMOVE counters found in the report: see the full report below.";
    box.appendChild(p);
    return;
  }
  const table = document.createElement("table");
  table.className = "sum";
  const head = table.insertRow();
  ["Item", "Added", "Updated", "Removed"].forEach((t) => {
    const th = document.createElement("th");
    th.textContent = t;
    head.appendChild(th);
  });
  result.summary.forEach((s) => {
    const row = table.insertRow();
    const label = row.insertCell();
    label.textContent = s.path || "(total)";
    [s.add, s.update, s.remove].forEach((n, i) => {
      const cell = row.insertCell();
      cell.className = "n" + (i === 2 && n > 0 ? " remove-on" : "");
      cell.textContent = n;
    });
  });
  box.appendChild(table);
}

function resetResults() {
  state.token = null;
  $("testCard").hidden = true;
  $("runCard").hidden = true;
  $("confirm").checked = false;
  $("run").disabled = true;
  $("runStatus").textContent = "";
  showStatus("");
}

function onFile(file) {
  resetResults();
  state.file = file || null;
  const drop = $("drop");
  drop.classList.toggle("filled", !!file);
  $("dropText").textContent = file ? file.name + " (" + Math.round(file.size / 1024) + " KB)" : "Drop your Excel file here, or click to browse";
  $("test").disabled = !file;
}

async function testImport() {
  if (!state.file) return;
  resetResults();
  $("test").disabled = true;
  showStatus("Testing the import... this can take a moment.");
  try {
    const form = new FormData();
    form.append("file", state.file);
    const result = await callBackend("/import/test", { method: "POST", body: form });
    state.token = result.token;
    $("testCard").hidden = false;
    $("testStatus").textContent = (result.ok ? "Test completed. " : "The test did not succeed. ") +
      "State: " + result.state + ", result: " + result.result + ". Nothing was changed in Collibra.";
    renderSummary(result);
    $("raw").textContent = result.report_text + (result.report_truncated ? "\n... (truncated)" : "");
    $("runCard").hidden = !result.ok;
    showStatus(result.ok ? "" : "The test import failed: the real import is not available for this file.", result.ok ? "" : "error");
  } catch (e) {
    showStatus(e.message, "error");
  } finally {
    $("test").disabled = !state.file;
  }
}

async function runImport() {
  if (!state.token) return;
  $("run").disabled = true;
  $("test").disabled = true;
  $("runStatus").textContent = "Running the import...";
  try {
    const result = await callBackend("/import/run", {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ token: state.token }),
    });
    state.token = null;
    $("runStatus").textContent = (result.ok ? "Import completed. " : "The import did not succeed. ") +
      "State: " + result.state + ", result: " + result.result + ". Job " + result.job_id + ".";
    renderSummary(result);
    $("raw").textContent = result.report_text + (result.report_truncated ? "\n... (truncated)" : "");
    showStatus(result.ok ? "Import done." : "The import failed: check the report.", result.ok ? "" : "error");
  } catch (e) {
    $("runStatus").textContent = "";
    showStatus(e.message, "error");
  } finally {
    $("test").disabled = !state.file;
  }
}

async function init() {
  const drop = $("drop");
  // Clearing the value on click lets the user pick the SAME file again (the browser would not fire "change" otherwise)
  $("file").addEventListener("click", (e) => { e.target.value = ""; });
  $("file").addEventListener("change", (e) => onFile(e.target.files[0]));
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => { if (e.dataTransfer.files.length) onFile(e.dataTransfer.files[0]); });
  $("test").addEventListener("click", testImport);
  $("run").addEventListener("click", runImport);
  $("confirm").addEventListener("change", () => { $("run").disabled = !($("confirm").checked && state.token); });
  if (EXPORT_WEBAPP_URL) { $("exportLink").href = EXPORT_WEBAPP_URL; $("exportLink").hidden = false; }
  try {
    const me = await callBackend("/me");
    $("scope").textContent = "Business line(s): " + me.entities.join(", ") + " (user " + me.uid + ")";
    const badge = $("envBadge");
    badge.textContent = me.env.replace("_marketplace", "").toUpperCase();
    badge.className = "badge" + (me.env.startsWith("prod") ? " prod" : "");
    badge.hidden = false;
    if (!me.real_import_allowed) showStatus("Real import is disabled on this environment: you can only test.");
  } catch (e) {
    $("scope").textContent = "";
    showStatus(e.message, "error");
    $("file").disabled = true;
  }
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init);
} else {
  init();
}
