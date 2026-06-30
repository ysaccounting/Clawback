# A/R Reconciliation

Web app: upload **TicketVault invoice** exports and the matching **QBO A/R Aging**
reports (`.xlsx` / `.csv`). For each invoice file you get back the same workbook
with its **Summary** tab rebuilt so every Company/Client balance is lined up
against its QBO balance, with a **Difference** column — the "Goldy" layout.

## What it does

1. **Reads the TicketVault Summary pivot** (Company at indent 0, Client at indent
   1, `Sum of Bal.`) from each invoice file.
2. **Pools every QBO report** into one lookup keyed by entity. A report can be a
   single-entity *A/R Aging Summary* (entity = the title row) or a *Consolidated
   A/R Aging* (entity = each group header, closed by its `Total for …` row).
   Each customer's balance is its **Total** column.
3. **Lines them up.** Each TicketVault Company maps to a QBO entity (see the
   mapping table in `app.py`); each Client matches a QBO customer after
   normalizing case and stripping a trailing ` (C)` (with `Default Vendor` ==
   `Default Customer`). QBO customers with no TicketVault client are appended
   inside the same company block, so each block reconciles in full.

### Output Summary tab

Each company becomes a block: a **bold company-name header**, centered client
rows, and a **bold, underlined subtotal row at the bottom**, with a blank row
between blocks. Columns:

| Col | Content |
|-----|---------|
| A | Client (and the company name as the block header) |
| B | TicketVault balance |
| D | Matched QBO customer (keeps its ` (C)`) |
| E | QBO balance (customer Total in the matched entity) |
| G | Difference — `=B−E` |

Subtotals are live `=SUM(...)` per block; a double-underlined **Grand Total**
closes the sheet. All values are centered and money-formatted. **All Invoices**
and **Non-Sales Queue** are passed through untouched. One reconciled file is
produced per uploaded invoice file (YS and Non-YS stay separate, downloaded
individually or as a `.zip`).

## The mapping

The TicketVault Company → QBO entity mapping lives in `COMPANY_TO_ENTITY` at the
top of `app.py`. Edit it to add or correct pairs. A company not listed there
falls back to matching a QBO entity of the same name. If a company's entity isn't
present in any uploaded report (e.g. it currently has no QBO receivables, like
`YSW`), the QBO columns for that block are simply left blank — no prompt.

Client-name aliases (e.g. `Default Vendor` / `Default Customer`) live in
`CLIENT_ALIASES` just below it.

## Input format

- **TicketVault invoices** — the raw export with `Summary`, `All Invoices`, and
  `Non-Sales Queue` tabs. The Summary is the Company/Client pivot.
- **QBO A/R Aging** — the raw export. Customer/Total are matched by header name,
  so column order doesn't matter; the title or group headers supply the entity.

## Run locally

```bash
pip install -r requirements.txt
python app.py        # http://localhost:5000
```

## Deploy: GitHub → Railway

1. Push this folder to a GitHub repo.
2. Railway → New Project → Deploy from GitHub repo → pick it.
3. Railway auto-detects Python (Nixpacks) and uses the start command in
   `railway.json`. No env vars needed; `$PORT` is provided automatically.

## Files

| File | Purpose |
|------|---------|
| `app.py` | Flask backend — parsing, matching, workbook rebuild |
| `index.html` | Single-page upload UI |
| `requirements.txt` | Python dependencies |
| `Procfile` / `railway.json` | Start command for Railway |
