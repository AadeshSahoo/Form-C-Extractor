#!/usr/bin/env python3
"""
For each row in the MarketPods CF spreadsheet: resolve CIK, find every Form C–family
filing whose SEC filingDate equals the row anchor date (FILING_DATE, else first_filing_date),
download the full filing index into a fixed folder layout:

  <output> / <Company>_<CIK10> / Form C / <accession> / <files...>

Terminal progress per row and per filing. Reuses EDGAR helpers from formc_dataset_pull.
"""

from __future__ import annotations

import argparse
import csv
import json
import sys
import time
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set

_SCRIPT_DIR = Path(__file__).resolve().parent
if str(_SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPT_DIR))

import formc_dataset_pull as fe  # noqa: E402
from reconcile_formc_folders import (  # noqa: E402
    FilingRow,
    filing_date_to_date,
    parse_any_date,
    parse_cik,
    read_spreadsheet_rows,
    rows_to_filings,
    safe_folder_name,
)

DEFAULT_SPREADSHEET = _SCRIPT_DIR / "2025-10-29 VTFTC MarketPods - CF - Sample.xlsx"
DEFAULT_OUTPUT = Path(r"C:\Finalized Form C Full Dataset")


def normalize_skip_extensions(raw: Optional[str]) -> Optional[Set[str]]:
    """Parse e.g. '.xml,.txt,.htm' into {'.xml', '.txt', '.htm'}."""
    if not raw or not str(raw).strip():
        return None
    out: Set[str] = set()
    for part in str(raw).split(","):
        p = part.strip().lower()
        if not p:
            continue
        if not p.startswith("."):
            p = "." + p
        out.add(p)
    return out or None


def normalize_only_extensions(raw: Optional[str]) -> Optional[Set[str]]:
    """Parse e.g. '.htm,.pdf' into {'.htm', '.pdf'}."""
    return normalize_skip_extensions(raw)


def select_anchor_date(row: Dict[str, Any], anchor_field: str) -> Optional[date]:
    if anchor_field == "first_filing_date":
        return parse_any_date(row.get("first_filing_date"))
    if anchor_field == "filing_date":
        return parse_any_date(row.get("FILING_DATE"))
    # auto: existing behavior, prefer FILING_DATE then first_filing_date
    return parse_any_date(row.get("FILING_DATE")) or parse_any_date(row.get("first_filing_date"))


def all_form_c_on_exact_date(timeline: Sequence[FilingRow], anchor: date) -> List[FilingRow]:
    """Every Form C–family filing on the same calendar day as anchor."""
    on_day: List[FilingRow] = []
    for f in timeline:
        fd = filing_date_to_date(f.filing_date)
        if fd == anchor and f.form in fe.FORM_C_TYPES:
            on_day.append(f)
    on_day.sort(
        key=lambda f: (
            fe.FORM_PRIORITY.get(f.form, 99),
            f.accession,
        )
    )
    return on_day


def has_existing_downloads(acc_dir: Path) -> bool:
    """True when accession folder already has downloaded payload files."""
    if not acc_dir.is_dir():
        return False
    for p in acc_dir.iterdir():
        if p.is_file() and p.name != ".formc_exact_date_pull.json":
            return True
    return False


def download_filing_package(
    filing: FilingRow,
    dest: Path,
    force: bool,
    skip_extensions: Optional[Set[str]] = None,
    only_extensions: Optional[Set[str]] = None,
) -> Dict[str, Any]:
    """Download all index entries into dest. Returns summary dict."""
    idx_url = fe.build_index_url(filing.cik_padded, filing.accession)
    if force and dest.exists():
        import shutil

        shutil.rmtree(dest, ignore_errors=True)
    dest.mkdir(parents=True, exist_ok=True)

    _, entries = fe.parse_filing_index(idx_url)
    saved = 0
    errors: List[str] = []
    skipped: List[str] = []
    exists_skipped: List[str] = []
    for entry in entries:
        url = entry.get("url")
        if not url:
            continue
        fn = entry.get("name") or Path(url).name
        fn = fe.sanitize_filename(fn)
        suf = Path(fn).suffix.lower()
        if only_extensions and suf not in only_extensions:
            skipped.append(fn)
            continue
        if skip_extensions and suf in skip_extensions:
            skipped.append(fn)
            continue
        out_path = dest / fn
        if out_path.exists() and out_path.is_file() and not force:
            exists_skipped.append(fn)
            continue
        try:
            fe.download_file(url, out_path)
            if out_path.is_file():
                saved += 1
        except Exception as e:
            errors.append(f"{fn}: {e}")

    return {
        "index_url": idx_url,
        "listed": len(entries),
        "saved_files": saved,
        "skipped_files": skipped,
        "exists_skipped_files": exists_skipped,
        "errors": errors,
    }


def main() -> None:
    p = argparse.ArgumentParser(
        description="Download all Form C–family filings on exact spreadsheet filing_date into Finalized dataset layout."
    )
    p.add_argument(
        "--spreadsheet",
        type=Path,
        default=DEFAULT_SPREADSHEET,
        help="Excel workbook (NAMEOFISSUER, CIK, filing_date / FILING_DATE).",
    )
    p.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help="Root folder (default: C:\\Finalized Form C Full Dataset).",
    )
    p.add_argument("--limit", type=int, default=None, help="Max spreadsheet rows to process.")
    p.add_argument(
        "--force",
        action="store_true",
        help="Re-download: remove existing accession folders before saving.",
    )
    p.add_argument(
        "--dry-run",
        action="store_true",
        help="Print what would be downloaded without writing files.",
    )
    p.add_argument(
        "--skip-extensions",
        default=None,
        metavar="LIST",
        help=(
            "Comma-separated extensions to skip (e.g. .xml,.txt,.html,.htm). "
            "Speeds up pulls by omitting small/large text artifacts; PDFs/exhibits still download."
        ),
    )
    p.add_argument(
        "--anchor-field",
        choices=["auto", "first_filing_date", "filing_date"],
        default="auto",
        help=(
            "Date field to anchor exact-date matching. "
            "'auto' prefers FILING_DATE then first_filing_date; "
            "'first_filing_date' enforces spreadsheet first_filing_date only."
        ),
    )
    p.add_argument(
        "--only-extensions",
        default=None,
        metavar="LIST",
        help=(
            "Comma-separated extensions to exclusively download (e.g. .htm). "
            "Useful for backfilling missing types without re-pulling full packages."
        ),
    )
    args = p.parse_args()

    skip_exts = normalize_skip_extensions(args.skip_extensions)
    only_exts = normalize_only_extensions(args.only_extensions)

    rows, _ = read_spreadsheet_rows(args.spreadsheet)
    if args.limit is not None:
        rows = rows[: args.limit]

    args.output.mkdir(parents=True, exist_ok=True)
    manifest_path = args.output / "exact_date_pull_manifest.csv"
    manifest_rows: List[Dict[str, Any]] = []

    total_rows = len(rows)
    print(f"Spreadsheet rows: {total_rows}", flush=True)
    print(f"Output root: {args.output}", flush=True)
    if args.dry_run:
        print("DRY RUN — no files will be written.", flush=True)
    if skip_exts:
        print(f"Skipping downloads for extensions: {sorted(skip_exts)}", flush=True)
    if only_exts:
        print(f"Downloading only extensions: {sorted(only_exts)}", flush=True)

    for i, row in enumerate(rows, start=1):
        company = str(row.get("NAMEOFISSUER", "")).strip()
        anchor = select_anchor_date(row, args.anchor_field)
        cik_raw = parse_cik(row.get("CIK"))

        prefix = f"[{i}/{total_rows}]"

        if not company:
            print(f"{prefix} SKIP: empty company name", flush=True)
            manifest_rows.append(
                {
                    "row": i,
                    "company": "",
                    "cik": "",
                    "anchor_date": "",
                    "accession": "",
                    "form": "",
                    "path": "",
                    "status": "skip",
                    "detail": "empty company",
                }
            )
            continue

        if anchor is None:
            print(f"{prefix} SKIP {company!r}: no anchor date for --anchor-field={args.anchor_field}", flush=True)
            manifest_rows.append(
                {
                    "row": i,
                    "company": company,
                    "cik": cik_raw or "",
                    "anchor_date": "",
                    "accession": "",
                    "form": "",
                    "path": "",
                    "status": "skip",
                    "detail": "no anchor date",
                }
            )
            continue

        cik = cik_raw
        if not cik:
            print(f"{prefix} {company!r} — resolving CIK via EDGAR…", flush=True)
            cik = fe.lookup_cik_browse_edgar(company)
        if not cik:
            print(f"{prefix} FAIL {company!r}: could not resolve CIK", flush=True)
            manifest_rows.append(
                {
                    "row": i,
                    "company": company,
                    "cik": "",
                    "anchor_date": str(anchor),
                    "accession": "",
                    "form": "",
                    "path": "",
                    "status": "fail",
                    "detail": "no CIK",
                }
            )
            continue

        company_dir = args.output / safe_folder_name(company, cik)
        form_c_root = company_dir / "Form C"

        print(
            f"{prefix} {company!r} | CIK={fe.pad_cik(cik)} | anchor={anchor}",
            flush=True,
        )

        try:
            raw_dicts, sec_name = fe.load_all_filing_rows_for_cik(cik)
        except Exception as e:
            print(f"{prefix} ERROR submissions API: {e}", flush=True)
            manifest_rows.append(
                {
                    "row": i,
                    "company": company,
                    "cik": cik,
                    "anchor_date": str(anchor),
                    "accession": "",
                    "form": "",
                    "path": "",
                    "status": "error",
                    "detail": str(e),
                }
            )
            continue

        timeline = rows_to_filings(raw_dicts)
        matches = all_form_c_on_exact_date(timeline, anchor)
        if not matches:
            print(
                f"{prefix} FAIL: no Form C–family filing on exact date {anchor} in EDGAR history",
                flush=True,
            )
            manifest_rows.append(
                {
                    "row": i,
                    "company": company,
                    "cik": cik,
                    "anchor_date": str(anchor),
                    "accession": "",
                    "form": "",
                    "path": "",
                    "status": "fail",
                    "detail": "no filings on exact date",
                }
            )
            continue

        print(f"{prefix}   Found {len(matches)} filing(s) on {anchor}: " + ", ".join(f"{m.form} {m.accession}" for m in matches), flush=True)

        for j, filing in enumerate(matches, start=1):
            acc_dir = form_c_root / filing.accession
            sub = f"  [{j}/{len(matches)}] {filing.form} {filing.accession}"
            if args.dry_run:
                print(f"{prefix}{sub} -> {acc_dir} (dry-run)", flush=True)
                manifest_rows.append(
                    {
                        "row": i,
                        "company": company,
                        "cik": cik,
                        "anchor_date": str(anchor),
                        "accession": filing.accession,
                        "form": filing.form,
                        "path": str(acc_dir),
                        "status": "dry_run",
                        "detail": sec_name or "",
                    }
                )
                continue

            if only_exts is None and not args.force and has_existing_downloads(acc_dir):
                print(f"{prefix}{sub} EXISTS — already downloaded, skipping", flush=True)
                manifest_rows.append(
                    {
                        "row": i,
                        "company": company,
                        "cik": cik,
                        "anchor_date": str(anchor),
                        "accession": filing.accession,
                        "form": filing.form,
                        "path": str(acc_dir),
                        "status": "exists",
                        "detail": "already present on disk",
                    }
                )
                continue

            t0 = time.perf_counter()
            try:
                summary = download_filing_package(
                    filing,
                    acc_dir,
                    force=args.force,
                    skip_extensions=skip_exts,
                    only_extensions=only_exts,
                )
            except Exception as e:
                print(f"{prefix}{sub} ERROR: {e}", flush=True)
                manifest_rows.append(
                    {
                        "row": i,
                        "company": company,
                        "cik": cik,
                        "anchor_date": str(anchor),
                        "accession": filing.accession,
                        "form": filing.form,
                        "path": str(acc_dir),
                        "status": "error",
                        "detail": str(e),
                    }
                )
                continue

            elapsed = time.perf_counter() - t0
            meta = {
                "company": company,
                "cik": cik,
                "cik_padded": filing.cik_padded,
                "anchor_date": str(anchor),
                "filing_date": filing.filing_date,
                "form": filing.form,
                "accession": filing.accession,
                "sec_entity_name": sec_name,
                "pulled_at": datetime.now(timezone.utc).isoformat().replace("+00:00", "Z"),
                **summary,
            }
            (acc_dir / ".formc_exact_date_pull.json").write_text(
                json.dumps(meta, indent=2),
                encoding="utf-8",
            )

            err_note = ""
            if summary.get("errors"):
                err_note = f" ({len(summary['errors'])} download errors)"
            sk = summary.get("skipped_files") or []
            sk_note = f", skipped {len(sk)} (by extension)" if sk else ""
            ex = summary.get("exists_skipped_files") or []
            ex_note = f", already had {len(ex)}" if ex else ""
            print(
                f"{prefix}{sub} OK — {summary.get('saved_files', 0)} files in {elapsed:.1f}s{sk_note}{ex_note}{err_note}",
                flush=True,
            )
            manifest_rows.append(
                {
                    "row": i,
                    "company": company,
                    "cik": cik,
                    "anchor_date": str(anchor),
                    "accession": filing.accession,
                    "form": filing.form,
                    "path": str(acc_dir),
                    "status": "success" if not summary.get("errors") else "success_with_errors",
                    "detail": "; ".join(summary.get("errors", [])[:3]) or "",
                }
            )

    fields = [
        "row",
        "company",
        "cik",
        "anchor_date",
        "accession",
        "form",
        "path",
        "status",
        "detail",
    ]
    with manifest_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        for r in manifest_rows:
            w.writerow({k: r.get(k, "") for k in fields})

    ok = sum(1 for r in manifest_rows if r.get("status", "").startswith("success"))
    print(f"\nDone. Rows with at least one successful filing pull: {ok}", flush=True)
    print(f"Manifest: {manifest_path}", flush=True)


if __name__ == "__main__":
    main()
