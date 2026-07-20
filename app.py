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
from datetime import datetime
from urllib.parse import quote

from flask import Flask, request, jsonify, send_file, send_from_directory, abort
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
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

# The 10 marketplace "networks". This set drives two things:
#   1. QBO Upload tab: ONLY these clients produce upload entries. Everything else
#      (offsite / direct invoices) is skipped and instead highlighted yellow on
#      the Summary tab as a visible "no entry created" flag.
#   2. Naming fallback: a TicketVault-only client in this set gets a synthesized
#      " (C)" QBO name when it isn't present in any uploaded QBO report.
# Keys are normalized (lowercase, trailing " (C)" stripped). Edit this list to
# change which clients are treated as networks.
NETWORKS = {
    "gametime",
    "gotickets",
    "seatgeek",
    "stubhub",
    "ticketnetwork",
    "ticketsnow",
    "tickpick",
    "vivid seats",
    "ticket evolution",
    "mercury",
}
# Not currently counted as networks (add to NETWORKS above if they should be):
# "fanxchange", "axs.com", "songkick", "vendor exchange".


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


def _date_from_filename(fn):
    """Pull a M-D-YYYY style date out of a filename (e.g. 'Invoices_6-30-2026...')."""
    m = re.search(r"(\d{1,2})[-_/.](\d{1,2})[-_/.](\d{4})", fn or "")
    if not m:
        return None
    mo, da, yr = (int(x) for x in m.groups())
    try:
        return datetime(yr, mo, da)
    except ValueError:
        return None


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
BOLD = Font(bold=True)
CENTER = Alignment(horizontal="center", vertical="center")
TOP_THIN = Border(top=Side(style="thin"))
TOP_DOUBLE = Border(top=Side(style="double"))
YELLOW = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")


def _is_network(name):
    """True if this client/customer is one of the 10 marketplace networks."""
    return _client_key(name) in NETWORKS


def _flag_non_network(ws, r, last_col=7):
    """Highlight a full client row yellow (cols A..G) to flag that no QBO Upload
    entry is created for it."""
    for c in range(1, last_col + 1):
        ws.cell(row=r, column=c).fill = YELLOW


def _set(ws, r, c, value=None, money=False, bold=False, border=None):
    """Write a centered cell with optional money format / bold / top border."""
    cell = ws.cell(row=r, column=c, value=value)
    cell.alignment = CENTER
    if money:
        cell.number_format = MONEY
    if bold:
        cell.font = BOLD
    if border is not None:
        cell.border = border
    return cell


def _entity_for(company):
    key = _norm_entity(company)
    target = _COMPANY_MAP.get(key, company)   # fallback: same-name entity
    return target, _norm_entity(target)


def _qbo_name_index(pool):
    """Map client_key -> a representative QBO display name across all entities
    (preferring a ' (C)' form), so a TicketVault-only client can borrow the
    exact name QBO uses for that customer elsewhere."""
    idx = {}
    for ent in pool.values():
        for key, (disp, _total) in ent["customers"].items():
            if key not in idx or ("(C)" in disp and "(C)" not in idx[key]):
                idx[key] = disp
    return idx


def _synth_qbo_name(cname, qbo_index):
    """What this client's QBO customer would be called if it existed."""
    key = _client_key(cname)
    if key in qbo_index:
        return qbo_index[key]
    return f"{cname} (C)" if key in NETWORKS else cname


def rebuild_summary(wb, summary_name, blocks, grand_total, pool):
    """Replace the Summary sheet with the reconciliation layout:
    a bold company header, centered client rows, a bold/underlined subtotal at
    the bottom of each block, and a blank row between blocks."""
    idx = wb.sheetnames.index(summary_name)
    del wb[summary_name]
    ws = wb.create_sheet(summary_name, index=idx)
    qbo_index = _qbo_name_index(pool)

    # header row (centered, bold, grouped over the two value columns)
    ws.merge_cells("A1:B1")
    ws.merge_cells("D1:E1")
    _set(ws, 1, 1, "TicketVault Balances", bold=True)
    _set(ws, 1, 4, "QBO Balances", bold=True)
    _set(ws, 1, 7, "Difference", bold=True)

    r = 2
    sub_B, sub_E = [], []          # subtotal cell refs, for the grand total
    upload_rows = []               # (company, qbo customer, difference) for the QBO Upload tab

    for i, blk in enumerate(blocks):
        if i > 0:
            r += 1                  # blank spacer between blocks

        company = blk["company"]
        _, target_key = _entity_for(company)
        ent = pool.get(target_key)
        custs = dict(ent["customers"]) if ent else {}   # empty when entity absent (e.g. YSW)

        _set(ws, r, 1, company, bold=True)     # company header
        r += 1

        first_client = r
        for cname, cbal in blk["clients"]:
            _set(ws, r, 1, cname)
            if cbal is not None:
                _set(ws, r, 2, cbal, money=True)
            key = _client_key(cname)
            if key in custs:
                disp, total = custs.pop(key)
                _set(ws, r, 4, disp)
                _set(ws, r, 5, total, money=True)
                _set(ws, r, 7, f"=B{r}-E{r}", money=True)
                diff = round((cbal or 0) - total, 2)
            else:                               # no QBO customer (missing, or whole entity absent)
                synth = _synth_qbo_name(cname, qbo_index)
                _set(ws, r, 4, synth)
                _set(ws, r, 5, 0, money=True)   # it would be $0 in QBO
                _set(ws, r, 7, f"=B{r}-E{r}", money=True)
                disp = synth
                diff = round((cbal or 0), 2)
            # QBO Upload entries are created for the 10 networks only; offsite /
            # direct invoices are skipped and flagged yellow on this Summary tab.
            if _is_network(cname):
                upload_rows.append((company, disp, diff))
            else:
                _flag_non_network(ws, r)
            r += 1

        # QBO customers with no TicketVault client -> append inside the block
        # (skip exact-zero balances: they add nothing to reconcile)
        qbo_only = sorted((v for v in custs.values() if round(v[1], 2) != 0),
                          key=lambda x: x[0].lower())
        for disp, total in qbo_only:
            _set(ws, r, 1, _strip_c(disp))
            _set(ws, r, 2, 0, money=True)       # $0 TicketVault balance
            _set(ws, r, 4, disp)
            _set(ws, r, 5, total, money=True)
            _set(ws, r, 7, f"=B{r}-E{r}", money=True)
            if _is_network(disp):
                upload_rows.append((company, disp, round(-total, 2)))
            else:
                _flag_non_network(ws, r)
            r += 1
        last_client = r - 1

        # subtotal row at the bottom of the block (bold, underlined, no label)
        if last_client >= first_client:
            _set(ws, r, 2, f"=SUM(B{first_client}:B{last_client})",
                 money=True, bold=True, border=TOP_THIN)
            _set(ws, r, 5, f"=SUM(E{first_client}:E{last_client})",
                 money=True, bold=True, border=TOP_THIN)
            _set(ws, r, 7, f"=B{r}-E{r}", money=True, bold=True, border=TOP_THIN)
            sub_B.append(f"B{r}")
            sub_E.append(f"E{r}")
            r += 1

    # grand total
    r += 1
    _set(ws, r, 1, "Grand Total", bold=True)
    if sub_B:
        _set(ws, r, 2, "=" + "+".join(sub_B), money=True, bold=True, border=TOP_DOUBLE)
    if sub_E:
        _set(ws, r, 5, "=" + "+".join(sub_E), money=True, bold=True, border=TOP_DOUBLE)
        _set(ws, r, 7, f"=B{r}-E{r}", money=True, bold=True, border=TOP_DOUBLE)

    # widths
    for col, w in {"A": 26, "B": 14, "C": 3, "D": 28, "E": 14, "F": 3, "G": 14}.items():
        ws.column_dimensions[col].width = w

    ws.freeze_panes = "A2"          # keep the header row visible
    return upload_rows


def build_qbo_upload(wb, rows, index, date=None):
    """Flat tab: Company | Date | Customer (QBO) | Difference. Centered,
    non-zero only, no subtotals/blanks. Date is the month-end from the filename."""
    if "QBO Upload" in wb.sheetnames:
        del wb["QBO Upload"]
    ws = wb.create_sheet("QBO Upload", index=index)

    _set(ws, 1, 1, "Company", bold=True)
    _set(ws, 1, 2, "Date", bold=True)
    _set(ws, 1, 3, "Customer", bold=True)
    _set(ws, 1, 4, "Difference", bold=True)

    r = 2
    for company, customer, diff in rows:
        if round(diff, 2) == 0:                 # skip $0 entries
            continue
        _set(ws, r, 1, company)
        dc = _set(ws, r, 2, date)
        if date is not None:
            dc.number_format = "m/d/yyyy"
        _set(ws, r, 3, customer)
        _set(ws, r, 4, diff, money=True)
        r += 1

    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 14
    return ws


# =========================================================================== #
# Orchestration
# =========================================================================== #

def _sanitize_xlsx(data):
    """Strip empty ``<v></v>`` / ``<v/>`` cached-value elements that openpyxl
    emits after a formula (``<f>...</f>``) when the formula has no cached result.

    Excel reads that empty value as the formula's cached number, fails to parse
    "" as a double, and shows the "We found a problem with some content… recover"
    dialog — whose repair pass silently drops cell data (e.g. the TicketVault
    column). Removing the empty ``<v>`` leaves a bare ``<f>``; because the
    workbook is written with fullCalcOnLoad, Excel recomputes every formula on
    open. Everything else in the package is preserved byte-for-byte.
    """
    src, dst = io.BytesIO(data), io.BytesIO()
    empty_v = re.compile(r"(</f>)<v\s*/>|(</f>)<v>\s*</v>")
    with zipfile.ZipFile(src) as zin, \
            zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            content = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and \
                    item.filename.endswith(".xml"):
                text = content.decode("utf-8")
                text = empty_v.sub(lambda m: m.group(1) or m.group(2), text)
                content = text.encode("utf-8")
            zout.writestr(item, content)
    return dst.getvalue()


def process(tv_files, qbo_files):
    pools = [read_qbo(fn, data) for fn, data in qbo_files]
    pool, _ = merge_pools(pools)

    outputs = []        # (filename, bytes)
    for fn, data in tv_files:
        wb, sname, blocks, grand = read_ticketvault(fn, data)
        upload_rows = rebuild_summary(wb, sname, blocks, grand, pool)
        build_qbo_upload(wb, upload_rows, index=wb.sheetnames.index(sname) + 1,
                         date=_date_from_filename(fn))
        buf = io.BytesIO()
        wb.save(buf)
        wb.close()
        out_name = re.sub(r"\.xlsx$", "", fn, flags=re.I) + " (Reconciled).xlsx"
        outputs.append((out_name, _sanitize_xlsx(buf.getvalue())))

    return outputs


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
        outputs = process(tv, qbo)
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

    return jsonify({"files": files_meta})


@app.route("/download/<token>")
@app.route("/download/<token>/<path:fname>")
def download(token, fname=None):
    folder = os.path.join(STORE_DIR, os.path.basename(token))
    if not os.path.isdir(folder):
        abort(404)
    xlsx = [f for f in os.listdir(folder) if f.lower().endswith(".xlsx")]
    if not xlsx:
        abort(404)

    pick = fname if (fname and fname in xlsx) else xlsx[0]
    return send_file(
        os.path.join(folder, pick),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True, download_name=pick)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
