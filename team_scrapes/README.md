# Team Scrapes — distributed LinkedIn data collection

A lightweight pattern for aggregating LinkedIn scrapes across multiple teammates,
each running the LinkedIn MCP server on their own desktop with their own
LinkedIn account, driven by a per-teammate queue.

There are two ways to use this pipeline today:

1. **Automated worker (recommended)** — `sheet_worker.py`. Each teammate runs a
   long-lived process on their desktop that watches a queue, scrapes one profile
   every ~15 minutes from the queue, writes results back, and drops a raw JSON
   envelope into a OneDrive folder for engineering rollup. The queue lives in
   **either** an Excel file on OneDrive (recommended for Outlook / Microsoft 365
   shops) **or** a Google Sheet (for Gmail / Google Workspace shops). One CLI,
   one set of column conventions, two backends.
   **For recruiter setup walkthrough, see [`SETUP_FOR_RECRUITERS.md`](SETUP_FOR_RECRUITERS.md).**
2. **Interactive (legacy)** — each teammate scrapes manually via an MCP client
   and uses `save_scrape.py` (if present) to write a JSON envelope. Useful for
   one-off scrapes or curated cases.

Both paths write to the same on-disk layout, so `rollup.py` (if present)
consolidates them identically.

## File layout

```
<source-root>/                          # e.g. C:\OneDrive\linkedin-scrapes
├── <teammate-name>/                    # one folder per scraping operator
│   ├── raw/
│   │   ├── 2026-06-10__roshni-kumari-6b0ba1245.json     # raw envelope
│   │   └── ...
│   └── notes/
│       ├── roshni-kumari-6b0ba1245.notes.json           # optional curated overlay
│       └── ...
└── ...
```

`source-root` can be any directory the rollup script can read — a OneDrive
folder, SharePoint sync, network share, or git checkout. Each teammate writes
under their own subfolder.

## Automated worker (`sheet_worker.py`)

The worker reads pending rows from a queue, scrapes one profile per 15-minute tick
(±90s jitter), writes:

- one row to the **Output** worksheet inside the same workbook / sheet
- one raw JSON envelope into `--raw-output-dir` (if set, e.g. the OneDrive
  `<teammate>/raw/` folder)

…and marks the source row **Done**.

### Quick reference — Excel + OneDrive backend (recommended for Outlook shops)

```powershell
uv sync --group automation
uv run patchright install chromium
uv run -m linkedin_mcp_server --login          # once per desktop

# First run creates the .xlsx (with Input + Output sheets) if it doesn't exist.
uv run python team_scrapes\sheet_worker.py `
  --excel-file "$env:OneDrive\linkedin-scrapes\queue.xlsx" `
  --scraper-account <YOUR_LINKEDIN_USERNAME> `
  --raw-output-dir "$env:OneDrive\linkedin-scrapes\$env:USERNAME\raw"
```

### Quick reference — Google Sheets backend (Gmail / Workspace shops)

```powershell
uv sync --group automation
uv run patchright install chromium
uv run -m linkedin_mcp_server --login          # once per desktop

uv run python team_scrapes\sheet_worker.py `
  --spreadsheet-id <GOOGLE_SHEET_ID> `
  --credentials .\service-account.json `
  --scraper-account <YOUR_LINKEDIN_USERNAME> `
  --raw-output-dir "$env:USERPROFILE\OneDrive\linkedin-scrapes\$env:USERNAME\raw"
```

Useful flags (apply to both backends):

- `--once` — process one pending row and exit (handy for first dry-runs and for
  creating the Excel file on first launch).
- `--sections "experience,education,certifications,skills,projects,posts"`.
- `--interval-seconds 900 --jitter-seconds 90` — defaults; tune downward only
  if you fully understand LinkedIn rate-limit risk.
- `--input-sheet Input --output-sheet Output` — change worksheet tab names.

`--excel-file` and `--spreadsheet-id` are mutually exclusive; the CLI errors if
both are passed.

### Sheet schema (created on first run if absent)

**Input** worksheet (`A1:E1`):

| A             | B      | C          | D     | E     |
|---------------|--------|------------|-------|-------|
| LinkedIn URL  | Status | Scraped At | Notes | Error |

The worker picks the first row whose Status is empty or `Pending`. Allowed
status transitions: empty/Pending → `Done` (on success) or `Error` (on
failure, with column E populated). Clear B–E to retry a row.

**Output** worksheet (one row per successful scrape):

| Scraped At | LinkedIn Username | LinkedIn URL | Name | Headline | Location | Connections | Followers | Sections Scraped | Scraped By | Scraper Account | Sections JSON |

The `Sections JSON` cell carries the verbatim section bodies for downstream
parsing. The worker clips it to stay below the active backend's cell cap
(49 000 chars for Google Sheets, 32 000 for Excel — both below their respective
hard caps of 50 000 and 32 767). Profiles that overflow are still complete in
the raw JSON envelope.

### Auth

- **Excel backend**: no auth at all. The worker reads and writes a local
  `.xlsx` file; OneDrive's normal sync mechanism handles cross-machine
  propagation transparently. Recruiters never see a service-account JSON,
  Azure AD client ID, or Microsoft Graph token.
- **Google Sheets backend**: standard **service-account** JSON. Recruiters
  must share their sheet with the service account's `client_email` as
  **Editor**.
- **LinkedIn**: either backend, each teammate logs in once via
  `uv run -m linkedin_mcp_server --login`. The session lives in
  `~/.linkedin-mcp/profile/` on that desktop and is never shared.

### Excel backend — concurrency notes

The Excel backend uses an **atomic write** pattern: openpyxl writes to a
`.tmp` sibling file and then `os.replace`s it to the final path. That keeps
the workbook from being left half-written if the worker is killed during a
save.

The pain point is **Windows file locking** when the recruiter has the file
open in Excel desktop:

- **Read** (`find_next_pending`) goes through `load_workbook(read_only=True)`,
  which usually succeeds even when Excel desktop holds an advisory lock.
- **Write** (`mark_input_row`, `append_output_row`) needs to replace the
  file; that raises `PermissionError`, which the worker translates to a
  custom `ExcelLockedError`. The worker logs a friendly warning, leaves the
  row at `Pending`, and retries on the next tick.

Tell recruiters: either (a) close the file in Excel desktop after editing,
or (b) edit in Excel Online (browser) which does not take a lock. Both work.

## Raw envelope schema

Written by `sheet_worker.py` (and by `save_scrape.py` if present). Identical
shape so `rollup.py` consumes both.

```json
{
  "version": 1,
  "scraped_at": "2026-06-11T11:00:00Z",
  "scraped_by": "walkingtree",
  "scraper_account": "nanii-undefined",
  "scraper_host": "RECRUIT-DESK-04",
  "linkedin_username": "roshni-kumari-6b0ba1245",
  "linkedin_url": "https://www.linkedin.com/in/roshni-kumari-6b0ba1245/",
  "tool_result": { "url": "...", "sections": { ... } }
}
```

`tool_result` is the verbatim object returned by `extractor.scrape_person()`
(equivalent to the MCP `get_person_profile` tool result).

## Notes-overlay schema (optional, all fields optional)

```json
{
  "version": 1,
  "linkedin_username": "roshni-kumari-6b0ba1245",
  "updated_at": "2026-06-10T11:05:00Z",
  "updated_by": "walkingtree",
  "tier": "Tier-2 Vizag HR/recruiting",
  "stage": "Junior-to-mid",
  "current_title": "On-Boarding Associate",
  "current_company": "SRI Tech Solutions Inc.",
  "...": "any field from the rollup candidate row"
}
```

Curated judgement lives here, not in raw envelopes. Place at
`<source-root>/<teammate>/notes/<username>.notes.json`.

## Operational notes for engineering

- **Pacing**: 15 min interval × multiple operators = collective ceiling is
  `operators × 96` profiles/day. Communicate this to recruiters before they
  paste 500 URLs and expect same-day results.
- **Account hygiene**: if an operator's worker logs repeated `Authentication
  failed` or rate-limit errors, stop their worker, have them rerun
  `--login`, wait several hours, then resume.
- **Cell-size caveat**: profiles with very long `posts` sections can blow past
  Excel's 32 767-char cell limit (or Google Sheets' 50 000-char limit). The
  Output sheet is clipped per-backend; the raw envelope on disk is complete
  and is the source of truth for rollup.
- **Sections to enable**: defaults (`experience, education, certifications,
  skills, posts`) cover ~95 % of recruiter needs. Add `projects, honors,
  languages, contact_info` only when explicitly required — each adds a page
  navigation that costs time and rate-limit budget.
- **Crash recovery**: the worker is idempotent at the **row** level. A crash
  mid-scrape leaves the input row at `Pending`/empty and the next tick will
  re-attempt it. Worst case is a duplicate Output row, which is easy to dedupe
  later by `(LinkedIn Username, Scraped At)`. The Excel backend additionally
  saves the raw envelope **before** writing to the Output sheet, so if a write
  is blocked by a file lock the envelope is already on disk and rollup still
  has the data.
- **Backend choice**: prefer Excel + OneDrive whenever the team is on
  Microsoft 365. It removes an entire authentication surface (no service
  accounts, no key rotation, no per-recruiter "I forgot to share the sheet"
  failures) and OneDrive handles change tracking and cross-device sync for
  free. Reach for the Google Sheets backend only when the team is already
  living in Google Workspace.

## See also

- [`SETUP_FOR_RECRUITERS.md`](SETUP_FOR_RECRUITERS.md) — zero-jargon, step-by-step
  desktop setup. Send this to every recruiter onboarding to the pipeline.
- `sheet_worker.py --help` — full CLI reference.
- `../CLAUDE.md` / `../AGENTS.md` — repo-wide scraping rules (one section = one
  navigation, locale-independent detection, etc.).
