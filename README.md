# excel-automator

Local-first Python CLI for cleaning, deduplicating, merging, reconciling, formatting, and reporting on messy Excel/CSV files.

- **100% local** — zero cloud services, zero SaaS SDKs, zero paid APIs, low RAM.
- **Read-only inputs** — raw files are never overwritten; results land in timestamped folders under `data/output/`.
- **Audit-friendly** — SQLite run history, SHA-256 duplicate detection, conditional formatting, PDF summaries, and a review queue for ambiguous values.

## Setup & verification (Windows PowerShell)

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\pytest.exe -q
.\.venv\Scripts\excel-automator.exe version
```

Optional Windows-only Excel COM PDF export (`--pdf-engine excel-com`) requires `pywin32` (`pip install -e ".[excel-com]"` in a system Python, never via `pywin32_postinstall` inside `.venv`). Without it, the pipeline falls back cleanly to ReportLab.

## CLI reference

All commands are invoked through `.\.venv\Scripts\excel-automator.exe`.

### `version`
```powershell
.\.venv\Scripts\excel-automator.exe version
```

### `clean`
Cleans, deduplicates, profiles, formats, and optionally generates PDFs.

| Flag | Default | Purpose |
|---|---|---|
| `--config`, `-c` | `configs/clean_default.yaml` | Clean job YAML config |
| `--input`, `-i` | config `input.path` | Input file or folder (`data/inbox/` by default) |
| `--output-dir`, `-o` | `data/output` | Base directory for timestamped runs |
| `--dry-run` | off | Preview metrics; writes no DB rows, PDFs, or moves |
| `--allow-formulas` | off | Permit workbooks containing formulas |
| `--pdf-engine` | config | `none`, `reportlab`, or `excel-com` |
| `--statements` | off | Generate per-record statement packets PDF |
| `--ledger-db` | `data/run_ledger.db` | SQLite run history DB |
| `--no-ledger` | off | Disable ledger logging |
| `--move-files` | off | Route `inbox -> processing -> processed/quarantine` |
| `--skip-seen` | off | Skip files whose SHA-256 already succeeded in the ledger |
| `--notify` | off | Send opt-in SMTP summary (see below) |

```powershell
# Preview first
.\.venv\Scripts\excel-automator.exe clean --dry-run

# Full run with PDF summary + statement packets
.\.venv\Scripts\excel-automator.exe clean --statements

# Folder lifecycle mode with duplicate suppression
.\.venv\Scripts\excel-automator.exe clean --move-files --skip-seen

# No ledger, no PDFs
.\.venv\Scripts\excel-automator.exe clean --input tests\fixtures\messy_clients.xlsx --no-ledger --pdf-engine none
```

### `merge`
```powershell
.\.venv\Scripts\excel-automator.exe merge --all-sheets --dry-run
.\.venv\Scripts\excel-automator.exe merge --input data\inbox --all-sheets --no-ledger
```
Options: `--config`, `--input`, `--output-dir`, `--all-sheets`, `--dry-run`, `--allow-formulas`, `--ledger-db`, `--no-ledger`.

### `reconcile`
```powershell
.\.venv\Scripts\excel-automator.exe reconcile --dry-run
.\.venv\Scripts\excel-automator.exe reconcile --file-a data\inbox\a.xlsx --file-b data\inbox\b.xlsx
```
Options: `--config`, `--file-a`, `--file-b`, `--output-dir`, `--dry-run`, `--allow-formulas`, `--ledger-db`, `--no-ledger`.

### `history`
```powershell
.\.venv\Scripts\excel-automator.exe history
.\.venv\Scripts\excel-automator.exe history --mode clean --limit 10
.\.venv\Scripts\excel-automator.exe history --ledger-db data\run_ledger.db
```

## Configuration files

- `configs/clean_default.yaml` — cleaning rules, dedup keys, archive-by-status, PDF engine, notify flag.
- `configs/merge_monthly.yaml` — source directory, extensions, alias/drop/expected column rules.
- `configs/reconcile_sample.yaml` — file A/B, key and compare columns, labels.
- `configs/report_theme.yaml` — navy/slate/amber/red hex colors, font sizes, column width limits.

## Folder lifecycle

```
data/inbox/        # drop raw inputs here (never modified)
data/processing/   # transient staging when --move-files is used
data/output/       # timestamped <YYYYMMDD_HHMMSS>_<job>/ folders: .xlsx, charts/, PDFs
data/processed/    # successfully processed input copies (--move-files)
data/quarantine/   # skipped/error inputs + <name>.reason.txt sidecars (--move-files)
data/run_ledger.db # SQLite run history + SHA-256 hashes
```

Never place or write files into `tests/fixtures/` or `data/inbox/` from adapters: both are explicitly protected by safety guards.

## Safety defaults

- Raw input files are read-only; `PermissionError` on Excel-locked files is handled gracefully.
- Formula detection protects workbooks unless `--allow-formulas` is passed.
- Ambiguous fuzzy duplicates and unparseable values go to `Review_Queue`, never silently deleted.
- `notify.email_enabled: false` by default; SMTP credentials live only in `.env` (gitignored).
- Only synthetic fixtures from `scripts/generate_fixtures.py` live in `tests/fixtures/`.

## Troubleshooting

- **Locked Excel file**: close it in Excel, then rerun; the file is left untouched if it cannot be read or moved.
- **Legacy CSV encoding**: CSVs are read with `utf-8-sig` → `cp1252` → `latin1` fallback.
- **Unsure before writing**: run with `--dry-run` first to preview metrics.
- **Optional SMTP**: copy `.env.example` to `.env`, fill `SMTP_HOST`, `SMTP_PORT`, `SMTP_USERNAME`, `SMTP_PASSWORD`, `SMTP_FROM` (and `SMTP_USE_TLS`), set `email_enabled: true` and add recipients in your config, then run with `--notify`. Failures are reported as a note and never stop the data pipeline.
- **Port 465** uses implicit SSL; other ports use `STARTTLS` with a verified context.
