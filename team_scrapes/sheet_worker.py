"""Long-running automation: read LinkedIn URLs from a queue, scrape one profile per
~15-minute tick, append the result to an output sheet and a raw JSON envelope, then
mark the input row as Done.

Two storage backends are supported:

1. **Excel + OneDrive (recommended for Microsoft/Outlook shops)** — point ``--excel-file``
   at an .xlsx file that lives in a OneDrive-synced folder. The worker reads and writes
   the file directly; OneDrive handles cross-machine syncing. No API keys.
2. **Google Sheets** — pass ``--spreadsheet-id`` and ``--credentials path/to/sa.json``
   (a Google service-account key) for shops on Gmail / Google Workspace.

Either way, the file/sheet must contain two worksheets:

- ``Input``  columns A..E: LinkedIn URL | Status | Scraped At | Notes | Error
- ``Output`` (the worker creates / appends rows here)

The worker picks the first Input row whose Status is empty or ``Pending``, scrapes it,
writes a row to Output, optionally drops a raw JSON envelope into ``--raw-output-dir``,
and updates the Input row to ``Done`` (or ``Error`` + reason).

See ``team_scrapes/SETUP_FOR_RECRUITERS.md`` for the recruiter-facing setup walkthrough.
"""

from __future__ import annotations

import argparse
import asyncio
import getpass
import json
import logging
import os
import platform
import random
import re
import sys
import time
from datetime import UTC, datetime
from pathlib import Path
from typing import Any, Protocol

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from linkedin_mcp_server.core.exceptions import (  # noqa: E402
    AuthenticationError,
    LinkedInScraperException,
)
from linkedin_mcp_server.drivers.browser import (  # noqa: E402
    close_browser,
    ensure_authenticated,
    get_or_create_browser,
    set_headless,
)
from linkedin_mcp_server.scraping import (  # noqa: E402
    LinkedInExtractor,
    parse_person_sections,
)


def _prime_mcp_config() -> None:
    """Force ``linkedin_mcp_server`` to cache its config before any browser code runs.

    The MCP server's config loader calls ``argparse.parse_args(sys.argv)`` from
    inside ``load_from_args()`` (linkedin_mcp_server/config/loaders.py). When that
    runs in a process whose ``sys.argv`` is our worker's CLI, the MCP-server
    argparse rejects our ``--excel-file`` etc. and SystemExits.

    Workaround: temporarily replace ``sys.argv`` with just the script name so
    the MCP config loads with defaults, then restore our real argv. Because
    ``get_config()`` caches its result, subsequent internal calls will reuse
    the cached config and never re-parse argv.
    """
    from linkedin_mcp_server.config import get_config

    saved_argv = sys.argv
    sys.argv = [saved_argv[0]] if saved_argv else [""]
    try:
        get_config()
    finally:
        sys.argv = saved_argv


LOG = logging.getLogger("sheet_worker")

USERNAME_RE = re.compile(r"linkedin\.com/in/([^/?#]+)", re.IGNORECASE)

DEFAULT_SECTIONS = "experience,education,certifications,skills,posts"
DEFAULT_INTERVAL_SECONDS = 15 * 60
DEFAULT_JITTER_SECONDS = 90
DEFAULT_INPUT_SHEET = "Input"
DEFAULT_OUTPUT_SHEET = "Output"

INPUT_HEADERS = ["LinkedIn URL", "Status", "Scraped At", "Notes", "Error"]
OUTPUT_HEADERS = [
    "Scraped At",
    "LinkedIn Username",
    "LinkedIn URL",
    "Name",
    "Headline",
    "Location",
    "Connections",
    "Followers",
    "Sections Scraped",
    "Scraped By",
    "Scraper Account",
    "Sections JSON",
]

GOOGLE_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

GSHEETS_CELL_CAP = 49_000  # Google Sheets hard cap is 50_000 chars; leave headroom
EXCEL_CELL_CAP = 32_000  # Excel hard cap is 32_767 chars; leave headroom


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------


def utcnow_iso() -> str:
    return datetime.now(UTC).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def extract_username(url: str) -> str | None:
    """Pull the vanity slug out of a LinkedIn URL.

    Accepts /in/<slug>/ paths only. Returns None for /company/, /school/, search URLs etc.
    """
    if not url:
        return None
    m = USERNAME_RE.search(url)
    if not m:
        return None
    slug = m.group(1).strip().strip("/")
    return slug or None


def extract_summary(main_text: str) -> dict[str, str]:
    """Best-effort summary fields from the main_profile section."""
    lines = [line.strip() for line in (main_text or "").splitlines() if line.strip()]
    name = lines[0] if lines else ""
    headline = lines[2] if len(lines) > 2 and not lines[2].startswith("·") else ""
    location = ""
    connections = ""
    followers = ""
    for i, line in enumerate(lines[:10]):
        if line.endswith(" connections") or line.endswith("+ connections"):
            connections = line.replace(" connections", "").strip()
        if "followers" in line.lower() and any(ch.isdigit() for ch in line):
            followers = line.replace(" followers", "").strip()
        if (
            not location
            and i < 8
            and "," in line
            and any(
                c in line
                for c in (
                    "India",
                    "United States",
                    "United Kingdom",
                    "Canada",
                    "Germany",
                )
            )
        ):
            location = line
    return {
        "name": name,
        "headline": headline,
        "location": location,
        "connections": connections,
        "followers": followers,
    }


def clip(text: str, cap: int) -> str:
    if len(text) <= cap:
        return text
    return text[: cap - 32] + "\n…[truncated for cell limit]"


# ---------------------------------------------------------------------------
# Raw envelope helpers (self-contained so the worker doesn't depend on
# team_scrapes/save_scrape.py existing).
# ---------------------------------------------------------------------------


ENVELOPE_SCHEMA_VERSION = 1


def build_envelope(
    *,
    username: str,
    tool_result: dict[str, Any],
    scraped_by: str,
    scraper_account: str,
) -> dict[str, Any]:
    return {
        "version": ENVELOPE_SCHEMA_VERSION,
        "scraped_at": utcnow_iso(),
        "scraped_by": scraped_by,
        "scraper_account": scraper_account,
        "scraper_host": platform.node(),
        "linkedin_username": username,
        "linkedin_url": f"https://www.linkedin.com/in/{username}/",
        "tool_result": tool_result,
    }


def save_envelope(envelope: dict[str, Any], output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    date_part = envelope["scraped_at"][:10]
    filename = f"{date_part}__{envelope['linkedin_username']}.json"
    path = output_dir / filename
    path.write_text(
        json.dumps(envelope, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return path


# ---------------------------------------------------------------------------
# Backend abstraction
# ---------------------------------------------------------------------------


class Backend(Protocol):
    """Read/write interface for the queue.

    Implementations are responsible for ensuring the Input/Output sheets exist
    with the correct header rows.
    """

    cell_cap: int

    def setup(self) -> None:
        """Create the sheets and headers if they don't already exist."""

    def find_next_pending(self) -> tuple[int, str] | None:
        """First Input row whose Status is empty or 'Pending'.

        Returns (1-indexed row number, URL) or None.
        """

    def mark_input_row(self, row: int, *, status: str, error: str = "") -> None:
        """Set Status / Scraped At / Error on the given Input row, preserving Notes."""

    def append_output_row(
        self,
        *,
        scraped_at: str,
        username: str,
        url: str,
        result: dict[str, Any],
        scraped_by: str,
        scraper_account: str,
    ) -> None:
        """Append one row to the Output sheet."""


def _build_output_row(
    backend: Backend,
    *,
    scraped_at: str,
    username: str,
    url: str,
    result: dict[str, Any],
    scraped_by: str,
    scraper_account: str,
) -> list[str]:
    sections = result.get("sections", {}) or {}
    summary = extract_summary(sections.get("main_profile", "") or "")
    sections_scraped = ", ".join(sorted(sections.keys()))
    sections_json = clip(json.dumps(sections, ensure_ascii=False), backend.cell_cap)
    return [
        scraped_at,
        username,
        url,
        summary["name"],
        summary["headline"],
        summary["location"],
        summary["connections"],
        summary["followers"],
        sections_scraped,
        scraped_by,
        scraper_account,
        sections_json,
    ]


# ---------------------------------------------------------------------------
# Google Sheets backend
# ---------------------------------------------------------------------------


def _import_gspread():
    """Lazy import so the worker can be installed without gspread for `--help`."""
    try:
        import gspread  # noqa: F401
        from google.oauth2.service_account import Credentials  # noqa: F401
    except ImportError as exc:
        raise SystemExit(
            "Missing automation dependencies. Install with:\n"
            "    uv sync --group automation\n"
            f"(import error: {exc})"
        )
    import gspread as _gspread
    from google.oauth2.service_account import Credentials as _Credentials

    return _gspread, _Credentials


class GoogleSheetsBackend:
    cell_cap = GSHEETS_CELL_CAP

    def __init__(
        self,
        *,
        spreadsheet_id: str,
        credentials_path: Path,
        input_sheet: str,
        output_sheet: str,
    ) -> None:
        gspread, Credentials = _import_gspread()
        creds = Credentials.from_service_account_file(
            str(credentials_path), scopes=GOOGLE_SCOPES
        )
        gc = gspread.authorize(creds)
        self._spreadsheet = gc.open_by_key(spreadsheet_id)
        self._input_sheet_name = input_sheet
        self._output_sheet_name = output_sheet
        LOG.info(
            "Opened Google Sheet %s (title=%r) via service account",
            spreadsheet_id,
            self._spreadsheet.title,
        )

    def _get_or_create(self, title: str, headers: list[str]):
        try:
            ws = self._spreadsheet.worksheet(title)
        except Exception:
            ws = self._spreadsheet.add_worksheet(
                title=title, rows=1000, cols=max(12, len(headers))
            )
        self._ensure_headers(ws, headers)
        return ws

    @staticmethod
    def _ensure_headers(ws, expected: list[str]) -> None:
        current = ws.row_values(1)
        if current[: len(expected)] == expected:
            return
        LOG.info("Writing header row to %s: %s", ws.title, expected)
        end_col = chr(ord("A") + len(expected) - 1)
        ws.update(values=[expected], range_name=f"A1:{end_col}1")

    def setup(self) -> None:
        self._input_ws = self._get_or_create(self._input_sheet_name, INPUT_HEADERS)
        self._output_ws = self._get_or_create(self._output_sheet_name, OUTPUT_HEADERS)

    def find_next_pending(self) -> tuple[int, str] | None:
        values = self._input_ws.get_all_values()
        for idx, row in enumerate(values[1:], start=2):
            url = row[0].strip() if len(row) > 0 else ""
            status = row[1].strip().lower() if len(row) > 1 else ""
            if url and status in ("", "pending"):
                return idx, url
        return None

    def mark_input_row(self, row: int, *, status: str, error: str = "") -> None:
        now = utcnow_iso()
        notes = ""
        try:
            existing = self._input_ws.row_values(row)
            notes = existing[3] if len(existing) > 3 else ""
        except Exception:
            notes = ""
        self._input_ws.update(
            values=[[status, now, notes, error[:1500]]],
            range_name=f"B{row}:E{row}",
            value_input_option="RAW",
        )

    def append_output_row(self, **kwargs: Any) -> None:
        row = _build_output_row(self, **kwargs)
        self._output_ws.append_row(row, value_input_option="RAW")


# ---------------------------------------------------------------------------
# Excel + OneDrive backend
# ---------------------------------------------------------------------------


def _import_openpyxl():
    try:
        import openpyxl  # noqa: F401
    except ImportError as exc:
        raise SystemExit(
            "Missing automation dependencies. Install with:\n"
            "    uv sync --group automation\n"
            f"(import error: {exc})"
        )
    from openpyxl import Workbook, load_workbook

    return Workbook, load_workbook


class ExcelLockedError(RuntimeError):
    """Raised when the Excel file is locked (typically opened in Excel desktop)."""


class ExcelBackend:
    """Local .xlsx file backend. Designed for a file inside a OneDrive-synced folder.

    File access pattern:
      - Reads use ``load_workbook(read_only=True)`` so we never need a write lock to
        find the next pending row.
      - Writes use ``load_workbook()`` -> modify -> save to a sibling .tmp file ->
        ``os.replace`` to the final name. This is the standard atomic-replace pattern
        and avoids leaving a half-written xlsx on disk if the process dies mid-save.
      - If Windows holds an exclusive lock on the file (which Excel desktop does while
        the file is open in the foreground), the write raises ``PermissionError``. We
        translate that into ``ExcelLockedError`` so the caller can log a friendly
        message and skip the tick; the row stays Pending and is retried next time.
    """

    cell_cap = EXCEL_CELL_CAP

    def __init__(
        self,
        *,
        file_path: Path,
        input_sheet: str,
        output_sheet: str,
    ) -> None:
        self._Workbook, self._load_workbook = _import_openpyxl()
        self._path = Path(file_path).expanduser().resolve()
        self._input_sheet_name = input_sheet
        self._output_sheet_name = output_sheet
        LOG.info("Using Excel file %s", self._path)

    # ----- internal helpers ------------------------------------------------

    def _save(self, wb) -> None:
        tmp = self._path.with_suffix(self._path.suffix + ".tmp")
        try:
            wb.save(tmp)
        except PermissionError as exc:
            raise ExcelLockedError(
                f"Cannot write Excel file (looks like it's open in Excel desktop): {exc}"
            ) from exc
        try:
            os.replace(tmp, self._path)
        except PermissionError as exc:
            # Replace can also fail if the target is locked by Excel desktop.
            try:
                tmp.unlink(missing_ok=True)
            except Exception:
                pass
            raise ExcelLockedError(
                f"Cannot replace Excel file (looks like it's open in Excel desktop): {exc}"
            ) from exc

    def _load(self, *, read_only: bool):
        if not self._path.exists():
            raise FileNotFoundError(
                f"Excel file does not exist: {self._path}. "
                "Run with --once first; the worker will create it on the first run."
            )
        return self._load_workbook(self._path, read_only=read_only, data_only=False)

    # ----- Backend protocol ------------------------------------------------

    def setup(self) -> None:
        """Create the .xlsx with empty Input + Output sheets if it doesn't exist.

        If it exists, ensure both sheets exist and that the header rows are correct.
        """
        if not self._path.exists():
            LOG.info("Creating new Excel file at %s", self._path)
            self._path.parent.mkdir(parents=True, exist_ok=True)
            wb = self._Workbook()
            # Workbook starts with a default "Sheet" — rename it to Input
            ws = wb.active
            ws.title = self._input_sheet_name
            ws.append(INPUT_HEADERS)
            out = wb.create_sheet(self._output_sheet_name)
            out.append(OUTPUT_HEADERS)
            self._save(wb)
            return

        wb = self._load(read_only=False)
        changed = False
        if self._input_sheet_name not in wb.sheetnames:
            LOG.info("Adding missing %r sheet", self._input_sheet_name)
            wb.create_sheet(self._input_sheet_name)
            wb[self._input_sheet_name].append(INPUT_HEADERS)
            changed = True
        else:
            ws = wb[self._input_sheet_name]
            row1 = (
                [c.value for c in ws[1][: len(INPUT_HEADERS)]]
                if ws.max_row >= 1
                else []
            )
            if row1[: len(INPUT_HEADERS)] != INPUT_HEADERS:
                LOG.info("Fixing %r header row", self._input_sheet_name)
                for col_idx, header in enumerate(INPUT_HEADERS, start=1):
                    ws.cell(row=1, column=col_idx, value=header)
                changed = True

        if self._output_sheet_name not in wb.sheetnames:
            LOG.info("Adding missing %r sheet", self._output_sheet_name)
            wb.create_sheet(self._output_sheet_name)
            wb[self._output_sheet_name].append(OUTPUT_HEADERS)
            changed = True
        else:
            ws = wb[self._output_sheet_name]
            row1 = (
                [c.value for c in ws[1][: len(OUTPUT_HEADERS)]]
                if ws.max_row >= 1
                else []
            )
            if row1[: len(OUTPUT_HEADERS)] != OUTPUT_HEADERS:
                LOG.info("Fixing %r header row", self._output_sheet_name)
                for col_idx, header in enumerate(OUTPUT_HEADERS, start=1):
                    ws.cell(row=1, column=col_idx, value=header)
                changed = True

        if changed:
            self._save(wb)
        else:
            wb.close()

    def find_next_pending(self) -> tuple[int, str] | None:
        try:
            wb = self._load(read_only=True)
        except PermissionError as exc:
            # Read-only loads usually succeed even when Excel has the file open,
            # but treat unexpected locks as "skip this tick".
            raise ExcelLockedError(f"Cannot read Excel file (locked): {exc}") from exc
        try:
            ws = wb[self._input_sheet_name]
            for row_idx, row in enumerate(
                ws.iter_rows(min_row=2, values_only=True), start=2
            ):
                url = (
                    str(row[0]) if len(row) > 0 and row[0] is not None else ""
                ).strip()
                status = (
                    (str(row[1]) if len(row) > 1 and row[1] is not None else "")
                    .strip()
                    .lower()
                )
                if url and status in ("", "pending"):
                    return row_idx, url
            return None
        finally:
            wb.close()

    def mark_input_row(self, row: int, *, status: str, error: str = "") -> None:
        wb = self._load(read_only=False)
        try:
            ws = wb[self._input_sheet_name]
            existing_notes = ws.cell(row=row, column=4).value or ""
            ws.cell(row=row, column=2, value=status)
            ws.cell(row=row, column=3, value=utcnow_iso())
            ws.cell(row=row, column=4, value=existing_notes)
            ws.cell(row=row, column=5, value=error[:1500])
            self._save(wb)
        finally:
            wb.close()

    def append_output_row(self, **kwargs: Any) -> None:
        wb = self._load(read_only=False)
        try:
            ws = wb[self._output_sheet_name]
            row = _build_output_row(self, **kwargs)
            ws.append(row)
            self._save(wb)
        finally:
            wb.close()


# ---------------------------------------------------------------------------
# Scraping driver (in-process, reuses the singleton browser)
# ---------------------------------------------------------------------------


async def scrape_one(username: str, sections: str) -> dict[str, Any]:
    """Scrape a single LinkedIn profile.

    The browser is a process-wide singleton (see linkedin_mcp_server.drivers.browser),
    so subsequent calls in the same worker reuse the same authenticated session.
    """
    _prime_mcp_config()
    set_headless(True)
    browser = await get_or_create_browser()
    await ensure_authenticated()
    extractor = LinkedInExtractor(browser.page)
    requested, _unknown = parse_person_sections(sections)
    return await extractor.scrape_person(username, requested)


# ---------------------------------------------------------------------------
# Per-tick orchestration
# ---------------------------------------------------------------------------


async def process_one_pending(
    *,
    backend: Backend,
    sections: str,
    raw_output_dir: Path | None,
    scraped_by: str,
    scraper_account: str,
) -> bool:
    """Pick the next pending row and process it. Returns True if a row was attempted."""
    try:
        nxt = backend.find_next_pending()
    except ExcelLockedError as exc:
        LOG.warning(
            "Input file is locked (probably open in Excel desktop): %s. "
            "Close it or use Excel Online; will retry next tick.",
            exc,
        )
        return False
    if nxt is None:
        LOG.info("No pending rows. Will check again on the next tick.")
        return False

    row, url = nxt
    username = extract_username(url)
    if username is None:
        LOG.warning(
            "Row %d: URL %r is not a LinkedIn /in/ profile; marking Error.", row, url
        )
        try:
            backend.mark_input_row(
                row,
                status="Error",
                error="URL does not look like https://www.linkedin.com/in/<username>/",
            )
        except ExcelLockedError as exc:
            LOG.warning(
                "Row %d: cannot write Error status because file is locked: %s. "
                "Will retry next tick.",
                row,
                exc,
            )
        return True

    LOG.info("Row %d: scraping username=%r (sections=%s)", row, username, sections)
    started = time.monotonic()
    try:
        result = await scrape_one(username, sections)
    except AuthenticationError as exc:
        LOG.error(
            "Row %d: authentication failed for %s. Stop the worker, run "
            "`uv run -m linkedin_mcp_server --login`, then start the worker again. (%s)",
            row,
            username,
            exc,
        )
        _safe_mark(
            backend,
            row,
            status="Error",
            error=(
                "Authentication failed. Re-run `uv run -m linkedin_mcp_server --login` "
                "on this desktop and start the worker again."
            ),
        )
        return True
    except LinkedInScraperException as exc:
        LOG.exception("Row %d: scrape failed for %s: %s", row, username, exc)
        _safe_mark(backend, row, status="Error", error=f"{type(exc).__name__}: {exc}")
        return True
    except Exception as exc:
        LOG.exception("Row %d: unexpected error for %s: %s", row, username, exc)
        _safe_mark(backend, row, status="Error", error=f"{type(exc).__name__}: {exc}")
        return True

    elapsed = time.monotonic() - started
    LOG.info(
        "Row %d: scrape complete for %s in %.1fs (sections=%s)",
        row,
        username,
        elapsed,
        sorted((result.get("sections") or {}).keys()),
    )

    scraped_at = utcnow_iso()

    if raw_output_dir is not None:
        try:
            envelope = build_envelope(
                username=username,
                tool_result=result,
                scraped_by=scraped_by,
                scraper_account=scraper_account,
            )
            saved = save_envelope(envelope, raw_output_dir)
            LOG.info("Row %d: raw envelope saved to %s", row, saved)
        except Exception as exc:
            LOG.warning(
                "Row %d: raw envelope save failed for %s (continuing to Output): %s",
                row,
                username,
                exc,
            )

    try:
        backend.append_output_row(
            scraped_at=scraped_at,
            username=username,
            url=url,
            result=result,
            scraped_by=scraped_by,
            scraper_account=scraper_account,
        )
    except ExcelLockedError as exc:
        LOG.warning(
            "Row %d: Output sheet write blocked because the file is open in Excel "
            "desktop (%s). The raw JSON envelope is already on disk; the row will "
            "be retried next tick.",
            row,
            exc,
        )
        return True
    except Exception as exc:
        LOG.exception("Row %d: writing Output sheet failed for %s", row, username)
        _safe_mark(
            backend,
            row,
            status="Error",
            error=f"Output sheet write failed: {type(exc).__name__}: {exc}",
        )
        return True

    if not _safe_mark(backend, row, status="Done", error=""):
        # If we couldn't mark Done because the file is locked, leave the row Pending.
        # Worst case: we get a duplicate Output row next tick. The raw envelope on
        # disk is already keyed by (date, username), so it overwrites cleanly.
        return True
    LOG.info("Row %d: marked Done", row)
    return True


def _safe_mark(backend: Backend, row: int, *, status: str, error: str = "") -> bool:
    """Mark a row; on ExcelLockedError, log and return False instead of raising."""
    try:
        backend.mark_input_row(row, status=status, error=error)
        return True
    except ExcelLockedError as exc:
        LOG.warning(
            "Row %d: cannot write %s status because the Excel file is locked (%s). "
            "The row will be retried next tick.",
            row,
            status,
            exc,
        )
        return False


# ---------------------------------------------------------------------------
# Main loop
# ---------------------------------------------------------------------------


def build_backend(args: argparse.Namespace) -> Backend:
    if args.excel_file:
        return ExcelBackend(
            file_path=Path(args.excel_file),
            input_sheet=args.input_sheet,
            output_sheet=args.output_sheet,
        )
    if args.spreadsheet_id:
        if not args.credentials:
            raise SystemExit("--spreadsheet-id requires --credentials")
        creds = Path(args.credentials).expanduser().resolve()
        if not creds.exists():
            raise SystemExit(f"Credentials file not found: {creds}")
        return GoogleSheetsBackend(
            spreadsheet_id=args.spreadsheet_id,
            credentials_path=creds,
            input_sheet=args.input_sheet,
            output_sheet=args.output_sheet,
        )
    raise SystemExit(
        "Specify either --excel-file <path> (Excel + OneDrive) or "
        "--spreadsheet-id <id> --credentials <path> (Google Sheets)."
    )


async def run_loop(args: argparse.Namespace) -> int:
    raw_output_dir = (
        Path(args.raw_output_dir).expanduser().resolve()
        if args.raw_output_dir
        else None
    )
    if raw_output_dir is not None:
        raw_output_dir.mkdir(parents=True, exist_ok=True)

    scraped_by = args.scraped_by or getpass.getuser()
    scraper_account = args.scraper_account or os.environ.get(
        "LINKEDIN_SCRAPER_ACCOUNT", "unknown"
    )

    backend = build_backend(args)
    backend.setup()

    LOG.info(
        "Worker ready (interval=%ds ±%ds, scraped_by=%s, scraper_account=%s, sections=%s)",
        args.interval_seconds,
        args.jitter_seconds,
        scraped_by,
        scraper_account,
        args.sections,
    )

    if args.once:
        await process_one_pending(
            backend=backend,
            sections=args.sections,
            raw_output_dir=raw_output_dir,
            scraped_by=scraped_by,
            scraper_account=scraper_account,
        )
        await close_browser()
        return 0

    try:
        while True:
            attempted = await process_one_pending(
                backend=backend,
                sections=args.sections,
                raw_output_dir=raw_output_dir,
                scraped_by=scraped_by,
                scraper_account=scraper_account,
            )

            base = (
                args.interval_seconds
                if attempted
                else max(60, args.interval_seconds // 5)
            )
            jitter = (
                random.randint(-args.jitter_seconds, args.jitter_seconds)
                if attempted
                else 0
            )
            sleep_for = max(30, base + jitter)
            LOG.info("Sleeping for %d seconds before the next tick.", sleep_for)
            await asyncio.sleep(sleep_for)
    except KeyboardInterrupt:
        LOG.info("Stopped by user (Ctrl+C). Closing browser.")
        return 0
    finally:
        try:
            await close_browser()
        except Exception:
            LOG.debug("close_browser raised on shutdown", exc_info=True)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=__doc__,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )

    backend_grp = parser.add_argument_group("storage backend (pick exactly one)")
    backend_grp.add_argument(
        "--excel-file",
        default=None,
        help=(
            "Path to an Excel .xlsx file inside a OneDrive-synced folder. The worker "
            "will create the file (with Input + Output sheets) if it doesn't exist."
        ),
    )
    backend_grp.add_argument(
        "--spreadsheet-id",
        default=None,
        help=(
            "Google Sheet ID (the long string in the URL between /d/ and /edit). "
            "Requires --credentials."
        ),
    )
    backend_grp.add_argument(
        "--credentials",
        default=None,
        type=Path,
        help="Path to the Google service-account JSON (used with --spreadsheet-id).",
    )

    parser.add_argument(
        "--input-sheet",
        default=DEFAULT_INPUT_SHEET,
        help=f"Worksheet/tab name for the input queue (default: {DEFAULT_INPUT_SHEET}).",
    )
    parser.add_argument(
        "--output-sheet",
        default=DEFAULT_OUTPUT_SHEET,
        help=f"Worksheet/tab name for appended results (default: {DEFAULT_OUTPUT_SHEET}).",
    )
    parser.add_argument(
        "--raw-output-dir",
        default=None,
        help=(
            "Optional directory to also save raw JSON envelopes into "
            "(use the team_scrapes <name>/raw folder so rollup.py picks them up)."
        ),
    )
    parser.add_argument(
        "--sections",
        default=DEFAULT_SECTIONS,
        help=(
            "Comma-separated extra sections to scrape per profile. main_profile is always "
            f"included. Default: {DEFAULT_SECTIONS}."
        ),
    )
    parser.add_argument(
        "--interval-seconds",
        type=int,
        default=DEFAULT_INTERVAL_SECONDS,
        help=f"Seconds between successful scrapes (default: {DEFAULT_INTERVAL_SECONDS}).",
    )
    parser.add_argument(
        "--jitter-seconds",
        type=int,
        default=DEFAULT_JITTER_SECONDS,
        help=(
            "Random ± jitter added to each interval so cadence doesn't look robotic "
            f"(default: {DEFAULT_JITTER_SECONDS})."
        ),
    )
    parser.add_argument(
        "--scraped-by",
        default=None,
        help="Operator identifier written to the raw envelope (defaults to OS username).",
    )
    parser.add_argument(
        "--scraper-account",
        default=None,
        help=(
            "LinkedIn account username (the slug in your own /in/<x>/) doing the scraping. "
            "Used for provenance only; defaults to $LINKEDIN_SCRAPER_ACCOUNT or 'unknown'."
        ),
    )
    parser.add_argument(
        "--once",
        action="store_true",
        help="Process at most one pending row and exit (handy for the first dry-run).",
    )
    parser.add_argument("--verbose", "-v", action="store_true", help="DEBUG logging.")
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    if args.excel_file and args.spreadsheet_id:
        parser.error("Specify either --excel-file or --spreadsheet-id, not both.")
    if not args.excel_file and not args.spreadsheet_id:
        parser.error(
            "Specify either --excel-file <path> (Excel + OneDrive) or "
            "--spreadsheet-id <id> --credentials <path> (Google Sheets)."
        )

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s %(message)s",
    )
    try:
        return asyncio.run(run_loop(args))
    except KeyboardInterrupt:
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
