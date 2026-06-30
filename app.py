"""
TicketVault / QBO A/R reconciliation — backend.

Upload one or more **TicketVault invoice** exports (.xlsx) and one or more **QBO
A/R Aging** exports (.xlsx / .csv). For each invoice file, the app rebuilds its
**Summary** tab so that every TicketVault Company/Client balance is lined up
against the matching QBO customer balance, with a Difference column — the
"Goldy" layout. The **All Invoices** and **Non-Sales Queue** tabs are passed
through untouched. One output file is produced per uploaded invoice file.

QBO data from every uploaded report is pooled into one lookup keyed by entity.
A report may be a single-entity A/R Aging Summary (entity = the title row) or a
Consolidated A/R Aging (entity = each "<name>" group header, closed by its
"Total for <name>" row). Each TicketVault Company maps to a QBO entity via the
editable COMPANY_TO_ENTITY table below; client names match QBO customers after
normalizing case and stripping a trailing " (C)" (Default Vendor == Default
Customer). QBO customers with no TicketVault client are appended inside the same
company block so each block reconciles in full.
"""

import io
import os
import re
import csv
import time
import uuid
import shutil
import zipfile
import tempfile
from urllib.parse import quote

from flask import Flask, request, jsonify, send_file, send_from_directory, abort
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

app = Flask(__name__, static_folder=None)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STORE_DIR = os.path.join(tempfile.gettempdir(), "recon_store")
os.makedirs(STORE_DIR, exist_ok=True)


# =========================================================================== #
# MAPPING CONFIG — edit these to tune how TicketVault names line up with QBO
# =========================================================================== #

# TicketVault "Company" (Summary indent-0 label)  ->  QBO entity name.
# The QBO entity name must match the report's title row (single-entity report)
# or a group header (consolidated report). A company not listed here falls back
# to matching a QBO entity of the same name. Add/correct pairs freely.
COMPANY_TO_ENTITY = {
    # --- YS book (Consolidated A/R Aging) ---
    "GK LLC":         "YSKG Tickets",
    "Jacks YS":       "YS Chase Tickets",
    "Levovitz":       "YS Levovitz Tickets",
    "Yoni Levine":    "YS Levine Tickets",
    "YS Katz":        "YS Katz Tickets",
    "YS Tickets":     "Y&S Tickets",
    "YS TL":          "YS TL Tickets",
    "YSM Tickets":    "YSM Tickets",
    "YSS Tickets":    "YSS Tickets",
    "Pollak Tickets": "YSP Tickets",
    "YSA":            "YS Asher Tickets",
    "YSW":            "YSW Tickets",
    # --- Non-YS book (single-entity A/R Aging reports) ---
    "The Ticket Guy": "The Ticket Guy LLC",
    "YourTickets":    "YourTickets",
}

# Client-name aliases: variants that should be treated as the same customer.
# Each set collapses to one key. Case/spacing/" (C)" are already handled.
CLIENT_ALIASES = [
    {"default vendor", "default customer", "default"},
]


# =========================================================================== #
# Normalization helpers
# =========================================================================== #

def _norm_entity(s):
    return re.sub(r"\s+", " ", str(s or "").strip().lower())


# Precompute normalized company -> target entity (display + normalized)
_COMPANY_MAP = {_norm_entity(k): v for k, v in COMPANY_TO_ENTITY.items()}

_ALIAS_LOOKUP = {}
for _grp in CLIENT_ALIASES:
    canon = sorted(_grp)[0]
    for member in _grp:
        _ALIAS_LOOKUP[member] = canon


def _client_key(name):
    """Normalize a client/customer name for matching."""
    s = str(name or "").strip().lower()
    s = re.sub(r"\s*\(c\)\s*$", "", s)        # strip trailing " (C)"
    s = re.sub(r"\s+", " ", s).strip()
    return _ALIAS_LOOKUP.get(s, s)


def _strip_c(name):
    """Display form without the trailing ' (C)'."""
    return re.sub(r"\s*\(C\)\s*$", "", str(name or "").strip())


# =========================================================================== #
# Reading uploads
# =========================================================================== #

def _csv_rows(data):
    text = data.decode("utf-8-sig", errors="replace")
    return [list(r) for r in csv.reader(io.StringIO(text))]


def _pick_sheet(wb):
    best, best_score = None, -1
    for ws in wb.worksheets:
        score = (ws.max_row or 0) * (ws.max_column or 1)
        if score > best_score:
            best, best_score = ws, score
    return best


# ---- TicketVault invoice file ------------------------------------------------

def read_ticketvault(filename, data):
    """Return (workbook, summary_sheet_name, blocks, grand_total).

    blocks: list of {company, tv_total, clients:[(name, balance), ...]}.
    The workbook is returned open so the Summary sheet can be rebuilt in place
    while All Invoices / Non-Sales Queue are preserved.
    """
    wb = load_workbook(io.BytesIO(data))  # full load: need indent + values
    ws = wb["Summary"] if "Summary" in wb.sheetnames else wb.worksheets[0]

    # locate the pivot header ("Row Labels" | "Sum of Bal.")
    header_row = None
    for r in range(1, min(ws.max_row, 20) + 1):
        a = ws.cell(row=r, column=1).value
        if isinstance(a, str) and a.strip().lower() == "row labels":
            header_row = r
            break
    if header_row is None:
        header_row = 1

    blocks = []
    grand_total = None
    cur = None
    for r in range(header_row + 1, ws.max_row + 1):
        c = ws.cell(row=r, column=1)
        name = c.value
        if name is None or (isinstance(name, str) and not name.strip()):
            continue
        name = str(name).strip()
        bal = ws.cell(row=r, column=2).value
        bal = float(bal) if isinstance(bal, (int, float)) else None
        try:
            indent = int(round(c.alignment.indent or 0))
        except (TypeError, ValueError):
            indent = 0

        if name.lower() == "grand total":
            grand_total = bal
            continue
        if indent == 0:
            cur = {"company": name, "tv_total": bal, "clients": []}
            blocks.append(cur)
        else:
            if cur is None:
                cur = {"company": "(ungrouped)", "tv_total": None, "clients": []}
                blocks.append(cur)
            cur["clients"].append((name, bal))

    return wb, ws.title, blocks, grand_total


# ---- QBO A/R Aging report (single-entity OR consolidated) --------------------

def read_qbo(filename, data):
    """Return dict: entity_norm -> {"display": entity_display,
                                     "customers": {client_key: (display, total)}}."""
    low = filename.lower()
    if low.endswith(".csv"):
        rows = _csv_rows(data)
    else:
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        ws = _pick_sheet(wb)
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()

    # find header row (contains "current")
    header_idx = None
    for i, row in enumerate(rows):
        if any(isinstance(v, str) and v.strip().lower() == "current" for v in row):
            header_idx = i
            break
    if header_idx is None:
        return {}

    header = rows[header_idx]
    cur_col = next(i for i, v in enumerate(header)
                   if isinstance(v, str) and v.strip().lower() == "current")
    total_col = next((i for i, v in enumerate(header)
                      if isinstance(v, str) and v.strip().lower() == "total"), len(header) - 1)
    name_col = cur_col - 1 if cur_col > 0 else 0

    # title = first non-empty text cell above the header (single-entity entity name)
    title = None
    for row in rows[:header_idx]:
        for v in row:
            if isinstance(v, str) and v.strip():
                title = v.strip()
                break
        if title:
            break

    entities = {}

    def ensure(name):
        key = _norm_entity(name)
        if key not in entities:
            entities[key] = {"display": name, "customers": {}}
        return entities[key]

    current = None      # created lazily: title for single-entity, group headers for consolidated

    for row in rows[header_idx + 1:]:
        if name_col >= len(row):
            continue
        name = row[name_col]
        if name is None or (isinstance(name, str) and not name.strip()):
            continue
        name = str(name).strip()
        low_name = name.lower()

        numeric = any(isinstance(row[c], (int, float))
                      for c in range(cur_col, min(total_col, len(row) - 1) + 1))

        if low_name == "total":                 # grand total -> stop (skip footer)
            break
        if low_name.startswith("total for"):     # close a consolidated group
            continue
        if low_name in ("elimination",):
            continue
        if not numeric:                           # group header (consolidated)
            current = ensure(name)
            continue

        if current is None:                       # safety net
            current = ensure(title or "Unknown")
        t = row[total_col] if total_col < len(row) else None
        if not isinstance(t, (int, float)):
            t = sum(v for v in row[cur_col:total_col] if isinstance(v, (int, float)))
        key = _client_key(name)
        custs = current["customers"]
        if key in custs:
            prev = custs[key]
            custs[key] = (prev[0], prev[1] + float(t))
        else:
            custs[key] = (name, float(t))

    return entities


def merge_pools(pools):
    """Combine several QBO report dicts into one entity pool."""
    out = {}
    conflicts = []
    for pool in pools:
        for k, v in pool.items():
            if k not in out:
                out[k] = {"display": v["display"], "customers": dict(v["customers"])}
            else:
                for ck, cv in v["customers"].items():
                    if ck in out[k]["customers"]:
                        conflicts.append(f"{v['display']} / {cv[0]}")
                    out[k]["customers"][ck] = cv
    return out, conflicts


# =========================================================================== #
# Build the reconciled Summary
# =========================================================================== #

MONEY = '"$"#,##0.00'
H_FONT = Font(bold=True)
IND0 = Alignment(indent=0)
IND1 = Alignment(indent=1)


def _entity_for(company):
    key = _norm_entity(company)
    target = _COMPANY_MAP.get(key, company)   # fallback: same-name entity
    return target, _norm_entity(target)


def rebuild_summary(wb, summary_name, blocks, grand_total, pool):
    """Replace the Summary sheet with the 7-column reconciliation layout."""
    idx = wb.sheetnames.index(summary_name)
    del wb[summary_name]
    ws = wb.create_sheet(summary_name, index=idx)

    warnings, notes = [], []
    used_entities = set()

    # header
    ws["A1"] = "Row Labels"
    ws["B1"] = "Sum of Bal."
    ws["D1"] = "QBO Balances"
    ws["G1"] = "Difference"
    ws["D1"].font = H_FONT
    ws["G1"].font = H_FONT

    r = 2
    company_e_cells = []   # for the grand-total QBO sum

    for blk in blocks:
        company = blk["company"]
        target_disp, target_key = _entity_for(company)
        ent = pool.get(target_key)
        present = ent is not None
        if present:
            used_entities.add(target_key)
        custs = dict(ent["customers"]) if present else {}

        company_row = r
        ws.cell(row=r, column=1, value=company)
        if blk["tv_total"] is not None:
            ws.cell(row=r, column=2, value=blk["tv_total"]).number_format = MONEY
        ws.cell(row=r, column=1).alignment = IND0
        r += 1

        first_client = r
        matched = tv_only = 0
        for cname, cbal in blk["clients"]:
            ws.cell(row=r, column=1, value=cname).alignment = IND1
            if cbal is not None:
                ws.cell(row=r, column=2, value=cbal).number_format = MONEY
            key = _client_key(cname)
            if present and key in custs:
                disp, total = custs.pop(key)
                ws.cell(row=r, column=4, value=disp)
                ws.cell(row=r, column=5, value=total).number_format = MONEY
                ws.cell(row=r, column=7, value=f"=B{r}-E{r}").number_format = MONEY
                matched += 1
            elif present:
                # TicketVault client with no QBO customer in this entity (= $0)
                ws.cell(row=r, column=7, value=f"=B{r}-E{r}").number_format = MONEY
                tv_only += 1
            r += 1

        # QBO customers with no TicketVault client -> append inside the block
        # (skip exact-zero balances: they add nothing to reconcile)
        qbo_only = sorted((v for v in custs.values() if round(v[1], 2) != 0),
                          key=lambda x: x[0].lower())
        for disp, total in qbo_only:
            ws.cell(row=r, column=1, value=_strip_c(disp)).alignment = IND1
            ws.cell(row=r, column=4, value=disp)
            ws.cell(row=r, column=5, value=total).number_format = MONEY
            ws.cell(row=r, column=7, value=f"=B{r}-E{r}").number_format = MONEY
            r += 1
        last_client = r - 1

        # company-row QBO subtotal + difference (only when we have QBO data)
        if present and last_client >= first_client:
            ce = f"E{company_row}"
            ws.cell(row=company_row, column=5,
                    value=f"=SUM(E{first_client}:E{last_client})").number_format = MONEY
            ws.cell(row=company_row, column=7,
                    value=f"=B{company_row}-E{company_row}").number_format = MONEY
            company_e_cells.append(ce)

        if not present:
            warnings.append(
                f"No QBO data for \u201c{company}\u201d (looked for entity "
                f"\u201c{target_disp}\u201d).")
        else:
            bits = []
            if tv_only:
                bits.append(f"{tv_only} TicketVault-only client(s)")
            if qbo_only:
                bits.append(f"{len(qbo_only)} QBO-only customer(s)")
            if bits:
                notes.append(f"{company}: " + ", ".join(bits) + ".")

    # grand total
    ws.cell(row=r, column=1, value="Grand Total").alignment = IND0
    if grand_total is not None:
        ws.cell(row=r, column=2, value=grand_total).number_format = MONEY
    if company_e_cells:
        ws.cell(row=r, column=5,
                value="=" + "+".join(company_e_cells)).number_format = MONEY
        ws.cell(row=r, column=7, value=f"=B{r}-E{r}").number_format = MONEY

    # widths
    for col, w in {"A": 26, "B": 14, "C": 3, "D": 28, "E": 14, "F": 3, "G": 14}.items():
        ws.column_dimensions[col].width = w

    return warnings, notes, used_entities


# =========================================================================== #
# Orchestration
# =========================================================================== #

def process(tv_files, qbo_files):
    pools = [read_qbo(fn, data) for fn, data in qbo_files]
    pool, conflicts = merge_pools(pools)

    outputs = []        # (filename, bytes)
    all_warnings = []
    all_notes = []
    used_entities = set()
    if conflicts:
        all_notes.append("Duplicate QBO customers across reports (last wins): "
                         + ", ".join(sorted(set(conflicts))[:8]))

    for fn, data in tv_files:
        wb, sname, blocks, grand = read_ticketvault(fn, data)
        w, n, used = rebuild_summary(wb, sname, blocks, grand, pool)
        buf = io.BytesIO()
        wb.save(buf)
        wb.close()
        out_name = re.sub(r"\.xlsx$", "", fn, flags=re.I) + " (Reconciled).xlsx"
        outputs.append((out_name, buf.getvalue()))
        all_warnings.extend(w)
        all_notes.extend(n)
        used_entities |= used

    # entities present in QBO but not mapped to any TicketVault company (once)
    for k, v in pool.items():
        if k not in used_entities:
            all_notes.append(f"QBO entity \u201c{v['display']}\u201d had no "
                             f"TicketVault company.")

    return outputs, all_warnings, all_notes


# =========================================================================== #
# Store / cleanup
# =========================================================================== #

def _cleanup_old(max_age_seconds=12 * 3600):
    now = time.time()
    for name in os.listdir(STORE_DIR):
        path = os.path.join(STORE_DIR, name)
        try:
            if os.path.isdir(path) and now - os.path.getmtime(path) > max_age_seconds:
                shutil.rmtree(path, ignore_errors=True)
        except OSError:
            pass


def _safe(s):
    return re.sub(r'[\\/:*?"<>|]+', " ", s).strip()


# =========================================================================== #
# Routes
# =========================================================================== #

@app.route("/")
def index():
    return send_from_directory(BASE_DIR, "index.html")


@app.route("/process", methods=["POST"])
def process_route():
    tv = [(f.filename, f.read()) for f in request.files.getlist("ticketvault") if f.filename]
    qbo = [(f.filename, f.read()) for f in request.files.getlist("qbo") if f.filename]
    if not tv:
        return jsonify({"error": "Please upload at least one TicketVault invoice file."}), 400
    if not qbo:
        return jsonify({"error": "Please upload at least one QBO A/R Aging report."}), 400

    try:
        outputs, warnings, notes = process(tv, qbo)
    except Exception as exc:
        return jsonify({"error": f"{type(exc).__name__}: {exc}"}), 500

    token = uuid.uuid4().hex
    folder = os.path.join(STORE_DIR, token)
    os.makedirs(folder, exist_ok=True)
    files_meta = []
    for name, data in outputs:
        safe = _safe(name)
        with open(os.path.join(folder, safe), "wb") as fh:
            fh.write(data)
        files_meta.append({"name": safe,
                           "url": f"/download/{token}/{quote(safe)}"})
    _cleanup_old()

    return jsonify({
        "files": files_meta,
        "zip_url": f"/download/{token}?zip=1" if len(files_meta) > 1 else None,
        "warnings": warnings,
        "notes": notes,
    })


@app.route("/download/<token>")
@app.route("/download/<token>/<path:fname>")
def download(token, fname=None):
    folder = os.path.join(STORE_DIR, os.path.basename(token))
    if not os.path.isdir(folder):
        abort(404)
    xlsx = [f for f in os.listdir(folder) if f.lower().endswith(".xlsx")]
    if not xlsx:
        abort(404)

    if request.args.get("zip") == "1":
        mem = io.BytesIO()
        with zipfile.ZipFile(mem, "w", zipfile.ZIP_DEFLATED) as z:
            for f in xlsx:
                z.write(os.path.join(folder, f), arcname=f)
        mem.seek(0)
        return send_file(mem, mimetype="application/zip",
                         as_attachment=True, download_name="Reconciled.zip")

    pick = fname if (fname and fname in xlsx) else xlsx[0]
    return send_file(
        os.path.join(folder, pick),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=pick)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
