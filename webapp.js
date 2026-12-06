// Front end of the export webapp (JS tab of a Dataiku Standard webapp).
// Talks to the Python backend: GET /me and POST /export (see webapp_backend.py).

const LABELS = {
  BDD: "Business Data Dictionary",
  DQR: "Data Quality Rules",
  DQL: "Data Labeling",
  DQIR: "Data Quality Issues Register",
};

const $ = (id) => document.getElementById(id);
const state = { meta: null, type: null };

function showStatus(message, kind) {
  const el = $("status");
  el.textContent = message;
  el.className = "status" + (kind === "error" ? " error" : "");
  el.hidden = !message;
}

function renderTypes() {
  const box = $("types");
  box.innerHTML = "";
  const available = Object.keys(state.meta.asset_types);
  Object.entries(LABELS).forEach(([key, label]) => {
    const enabled = available.includes(key);
    const wrap = document.createElement("label");
    wrap.className = "type" + (enabled ? "" : " disabled");
    const text = document.createElement("span");
    text.textContent = label;
    const input = document.createElement("input");
    input.type = "radio";
    input.name = "ctype";
    input.value = key;
    input.disabled = !enabled;
    input.addEventListener("change", () => selectType(key));
    wrap.append(text, input);
    box.appendChild(wrap);
  });
  if (available.length) {
    const first = box.querySelector("input:not(:disabled)");
    first.checked = true;
    selectType(first.value);
  }
}

function selectType(key) {
  state.type = key;
  const { columns, mandatory } = state.meta.asset_types[key];
  const box = $("attrs");
  box.innerHTML = "";
  columns.forEach((col) => {
    const isMandatory = mandatory.includes(col);
    const wrap = document.createElement("label");
    wrap.className = "attr" + (isMandatory ? " mandatory" : "");
    const input = document.createElement("input");
    input.type = "checkbox";
    input.value = col;
    input.checked = true;
    input.disabled = isMandatory;
    const text = document.createElement("span");
    text.textContent = col;
    wrap.append(input, text);
    box.appendChild(wrap);
  });
  $("generate").disabled = false;
}

function renderEntities() {
  const entities = state.meta.entities;
  const row = $("entityRow");
  const select = $("entity");
  select.innerHTML = "";
  if (entities.length > 1) {
    const all = document.createElement("option");
    all.value = "";
    all.textContent = "All my entities (" + entities.length + ")";
    select.appendChild(all);
  }
  entities.forEach((e) => {
    const opt = document.createElement("option");
    opt.value = e;
    opt.textContent = e;
    select.appendChild(opt);
  });
  row.hidden = false;
}

function resetSelection() {
  document.querySelectorAll("#attrs input:not(:disabled)").forEach((i) => (i.checked = false));
  showStatus("");
}

async function generateExport() {
  const btn = $("generate");
  const columns = [...document.querySelectorAll("#attrs input:checked")].map((i) => i.value);
  btn.disabled = true;
  showStatus("Generating your export...");
  try {
    const resp = await fetch(getWebAppBackendUrl("/export"), {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        asset_type: state.type,
        columns: columns,
        entity: $("entity").value || null,
      }),
    });
    if (!resp.ok) {
      let msg = "Export failed.";
      try { msg = (await resp.json()).error || msg; } catch (_) {}
      throw new Error(resp.status === 403 ? "You are not authorized for this export." : msg);
    }
    const blob = await resp.blob();
    const disp = resp.headers.get("Content-Disposition") || "";
    const match = disp.match(/filename=([^;]+)/);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = match ? match[1].replace(/"/g, "") : state.type + "_export.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(a.href);
    showStatus("Export downloaded.");
  } catch (e) {
    showStatus(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

async function init() {
  $("reset").addEventListener("click", resetSelection);
  $("generate").addEventListener("click", generateExport);
  try {
    const resp = await fetch(getWebAppBackendUrl("/me"));
    if (!resp.ok) {
      let detail = "";
      try { detail = (await resp.json()).error || ""; } catch (_) {}
      throw new Error(resp.status === 403
        ? "You are not authorized to use this tool."
        : "Could not load your profile (HTTP " + resp.status + "). " + detail);
    }
    state.meta = await resp.json();
    renderEntities();
    renderTypes();
  } catch (e) {
    showStatus(e.message, "error");
  }
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init);
} else {
  init();
}
