"""
Export core: RLS + column selection + Excel generation.

No `dataiku` import here on purpose: the module can be unit-tested outside Dataiku.
The Dataiku-specific part (datasets, user identity) lives in webapp_backend.py.
"""
import uuid
from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ----------------------------------------------------------------------------
# CONFIG - TO CONFIRM / ADAPT
# ----------------------------------------------------------------------------

# Actual column names in KPI_view_outputmodule -> canonical names used below.
# Keys are my best reading of your list (typos included): adapt them to the real headers.
RENAME = {
    "asset Type": "Asset Type",
    "Data Domain Manager last name": "Data Domain Manager Last Name",
    "Data Domain Frist Name": "Data Domain Manager First Name",
    "Data DomainManager UserName": "Data Domain Manager Username",
    "Senio management validation date": "Senior Management Validation Date",
}

# Key of a row = Community + Domain + Data Id: always exported, never editable.
# "Asset Id" stays in the source dataset (needed later to write to Collibra) but is NOT in the Excel file.
ID_COLUMNS = ["Community", "Domain", "Data Id"]
# RLS mapping: column "BL" of the output module dataset  <->  column "community" of the users table.
# NB: the "Community" column of the output module is NOT used for the mapping (export display only).
ENTITY_COLUMN = "BL"
SOURCE_REQUIRED = [ENTITY_COLUMN, "Asset Id"]   # must exist in the source dataset, even if not exported

# Users table (UID -> BL): one row per (uid, community). Adapt to the real headers.
GOV_UID_COL = "uid"
GOV_ENTITY_COL = "community"

ASSET_TYPES = {
    "BDD": {
        "columns": [
            "Community", "Domain", "Data Id", "Name", "Full Name", "Asset Type",
            "Data Domain Manager Last Name", "Data Domain Manager First Name",
            "Data Domain Manager Username", "Applicability",
            "Senior Management Validation Date", "Lead Filières",
        ],
        # Decision #1 of the deck: which columns can be modified. DEFAULT = my guess, to confirm.
        "editable": ["Name", "Applicability", "Senior Management Validation Date", "Lead Filières"],
        # Boolean columns: exported as the text "true"/"false" (+ dropdown), as Collibra expects them.
        "boolean": ["Applicability"],
        # Used by the import checks
        "date": ["Senior Management Validation Date"],
        "required": ["Name"],
        # BDD: edition of existing attributes only (no creation of assets)
        "modes": ["update"],
    },
    # DQR, DQL, DQIR: same structure + creation of new assets. Fill with the REAL columns of each dataset:
    # "DQR": {
    #     "modes": ["update", "create"],
    #     "columns": ["Community", "Domain", "Data Id", "Name", ...],
    #     "editable": [...], "boolean": [...], "date": [...], "required": [...],
    #     # Creation template: the columns the user fills in for a NEW asset
    #     "create_columns": ["Community", "Domain", "Name", ...],
    #     "create_required": ["Community", "Domain", "Name", ...],
    # },
}

NAVY, TEAL, GREY = "1B2A41", "0F9D8A", "8A949C"


# ----------------------------------------------------------------------------
# Data preparation
# ----------------------------------------------------------------------------
def _n(value):
    """Normalized form used to compare BL values (ignores case and surrounding spaces)."""
    return str(value).strip().casefold()


def _k(value):
    """Normalized form of one key part: ignores case, surrounding/double spaces, and Excel's 12 -> 12.0."""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split()).casefold()


def make_key(community, domain, data_id):
    """Key identifying an asset: Community + Domain + Data Id. None if any part is empty."""
    parts = [_k(community), _k(domain), _k(data_id)]
    return None if "" in parts else "\x1f".join(parts)


def normalize_columns(df, asset_type):
    """Rename to canonical names and check every expected column (and the RLS column) is present."""
    df = df.rename(columns=RENAME)
    missing = [c for c in ASSET_TYPES[asset_type]["columns"] + SOURCE_REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"Missing columns in dataset: {missing}. Check the RENAME mapping.")
    return df


_TRUE = {"true", "1", "yes", "y", "oui", "vrai", "t"}
_FALSE = {"false", "0", "no", "n", "non", "faux", "f"}


def to_bool_text(value):
    """True/False/'Yes'/1... -> 'true'/'false'. Empty -> None. Unknown values are kept as-is (never hidden)."""
    if pd.isna(value):
        return None
    text = str(value).strip().lower()
    if text == "":
        return None
    if text in _TRUE:
        return "true"
    if text in _FALSE:
        return "false"
    return str(value)  # unexpected value: kept visible, the import conformity check will flag it


def get_user_entities(gov, uid):
    """Entities the user is allowed to see. Raises if none (deny by default)."""
    mask = gov[GOV_UID_COL].astype(str).str.strip().str.lower() == str(uid).strip().lower()
    entities = sorted(gov.loc[mask, GOV_ENTITY_COL].dropna().astype(str).unique())
    if not entities:
        raise PermissionError("User is not mapped to any entity.")
    return entities


def apply_rls(df, entities, entity=None):
    """Keep only the rows whose BL is one of the user's entities. `entity` narrows to one of them."""
    if entity is not None:
        if _n(entity) not in {_n(e) for e in entities}:
            raise PermissionError("Entity not allowed for this user.")
        entities = [entity]
    allowed = {_n(e) for e in entities}
    return df[df[ENTITY_COLUMN].fillna("").map(_n).isin(allowed)].copy()


def validate_columns(asset_type, selected):
    """Never trust the client: only known columns, ID columns always forced in."""
    allowed = ASSET_TYPES[asset_type]["columns"]
    unknown = [c for c in selected if c not in allowed]
    if unknown:
        raise ValueError(f"Unknown columns: {unknown}")
    chosen = set(selected) | set(ID_COLUMNS)
    return [c for c in allowed if c in chosen]  # keeps the canonical order


# ----------------------------------------------------------------------------
# Excel generation
# ----------------------------------------------------------------------------
def build_export(df, gov, uid, asset_type, selected_columns, entity=None):
    """
    Returns (xlsx_bytes, report).
    Order matters: RLS first, then column selection, then file generation.
    """
    cfg = ASSET_TYPES[asset_type]
    entities = get_user_entities(gov, uid)
    data = apply_rls(normalize_columns(df, asset_type), entities, entity)
    cols = validate_columns(asset_type, selected_columns)
    keys = [make_key(c, d, i) for c, d, i in zip(data["Community"], data["Domain"], data["Data Id"])]
    counts = pd.Series([k for k in keys if k is not None]).value_counts()
    unusable = sum(1 for k in keys if k is None or counts.get(k, 0) > 1)   # rows that an import could not target
    data = data[cols].copy()
    bool_cols = [c for c in cfg.get("boolean", []) if c in cols]
    for c in bool_cols:
        data[c] = data[c].map(to_bool_text)
    data = data.astype(object).where(data.notna(), None)
    editable = [c for c in cols if c in cfg["editable"]]

    wb = Workbook()
    ws = wb.active
    ws.title = asset_type
    ws.append(cols)
    for row in data.itertuples(index=False):
        ws.append(list(row))

    # Header colours: teal = editable, navy = read-only
    for j, name in enumerate(cols, start=1):
        c = ws.cell(row=1, column=j)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=TEAL if name in editable else NAVY)
        c.alignment = Alignment(vertical="center")
        width = max([len(str(name))] + [len(str(v)) for v in data[name].head(200)]) + 2
        ws.column_dimensions[get_column_letter(j)].width = min(width, 50)

    # Soft guard: lock everything except editable data cells (real control = server-side import checks)
    n = len(data)
    for name in editable:
        j = cols.index(name) + 1
        for r in range(2, n + 2):
            ws.cell(row=r, column=j).protection = Protection(locked=False)
    # Dropdown true/false on editable boolean columns
    if n > 0:
        for name in bool_cols:
            if name in editable:
                letter = get_column_letter(cols.index(name) + 1)
                dv = DataValidation(type="list", formula1='"true,false"', allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f"{letter}2:{letter}{n + 1}")
    ws.protection.sheet = True
    ws.protection.autoFilter = False   # allow filtering and sorting
    ws.protection.sort = False
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{n + 1}"
    ws.freeze_panes = "D2"   # keeps the 3 key columns visible

    export_id = str(uuid.uuid4())   # only used for the file name and the audit log

    buf = BytesIO()
    wb.save(buf)
    report = {"export_id": export_id, "rows": n, "entities": entities,
              "columns": cols, "editable": editable, "unusable_rows": unusable}
    return buf.getvalue(), report


# ----------------------------------------------------------------------------
# Creation: allowed targets + Excel template
# ----------------------------------------------------------------------------
def allowed_targets(df, gov, uid, asset_type):
    """(Community, Domain) pairs where the user's BL already has assets: where new assets may be created."""
    mine = apply_rls(normalize_columns(df, asset_type), get_user_entities(gov, uid))
    pairs = {}
    for c, d in zip(mine["Community"], mine["Domain"]):
        if _k(c) and _k(d):
            pairs.setdefault((_k(c), _k(d)), (str(c).strip(), str(d).strip()))
    return sorted(pairs.values())


def build_template(df, gov, uid, asset_type, rows=500):
    """Empty Excel template to create NEW assets. Returns (xlsx_bytes, report)."""
    cfg = ASSET_TYPES[asset_type]
    if "create" not in cfg.get("modes", []):
        raise ValueError("Creation is not available for this content type.")
    cols, required = cfg["create_columns"], cfg["create_required"]
    targets = allowed_targets(df, gov, uid, asset_type)

    wb = Workbook()
    ws = wb.active
    ws.title = asset_type
    ws.append(cols)
    for j, name in enumerate(cols, start=1):   # orange = required, teal = optional
        c = ws.cell(row=1, column=j)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="D9822B" if name in required else TEAL)
        ws.column_dimensions[get_column_letter(j)].width = max(len(name) + 2, 18)
    for name in cfg.get("boolean", []):
        if name in cols:
            letter = get_column_letter(cols.index(name) + 1)
            dv = DataValidation(type="list", formula1='"true,false"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{letter}2:{letter}{rows + 1}")
    ws.freeze_panes = "A2"

    wt = wb.create_sheet("Allowed targets")   # reference sheet, ignored by the import
    wt.append(["Community", "Domain"])
    for c in wt[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
    for pair in targets:
        wt.append(list(pair))
    wt.column_dimensions["A"].width = 35
    wt.column_dimensions["B"].width = 35

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue(), {"targets": len(targets), "columns": cols, "required": required}

