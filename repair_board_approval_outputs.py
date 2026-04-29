#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import shutil
from collections import Counter
from datetime import datetime
from pathlib import Path

from merge_board_approval_outputs import load_csv, sort_row_key, write_csv as write_merged_csv, write_excel
from mops_board_approval_102_107_query_scraper import LegacyQueryPageScraper
from mops_board_approval_scraper import CSV_FIELDNAMES, MopsBoardApprovalScraper, ReportListing


def read_source_rows(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    return [{field: (row.get(field, "") or "").strip() for field in CSV_FIELDNAMES} for row in rows]


def write_source_rows(rows: list[dict[str, str]], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=CSV_FIELDNAMES)
        writer.writeheader()
        for row in rows:
            writer.writerow({field: row.get(field, "") for field in CSV_FIELDNAMES})


def backup_sources(paths: list[Path], backup_root: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_dir = backup_root / f"repair_{stamp}"
    backup_dir.mkdir(parents=True, exist_ok=True)
    for path in paths:
        shutil.copy2(path, backup_dir / path.name)
    return backup_dir


def build_listing_index(listings: list[ReportListing]) -> dict[tuple[str, str, str], ReportListing]:
    return {
        (item.period, item.report_type, item.regime): item
        for item in listings
    }


def make_listing_from_row(row: dict[str, str]) -> ReportListing:
    roc_year = int(row["roc_year"])
    quarter = int(row["quarter"])
    gregorian_year = int(row["gregorian_year"])
    return ReportListing(
        company_id=row["company_id"],
        roc_year=roc_year,
        gregorian_year=gregorian_year,
        quarter=quarter,
        period=row["period"],
        report_type=row["report_type"],
        regime=row["regime"],
        query_url=row["query_url"],
        listing_download_url=row["document_url"] or row["query_url"],
    )


def find_listing_for_row(
    row: dict[str, str],
    scraper,
    listing_cache: dict[str, dict[tuple[str, str, str], ReportListing]],
) -> ReportListing:
    company_id = row["company_id"]
    if company_id not in listing_cache:
        listing_cache[company_id] = build_listing_index(scraper.fetch_report_listings(company_id))

    listing = listing_cache[company_id].get((row["period"], row["report_type"], row["regime"]))
    if listing is not None:
        return listing
    return make_listing_from_row(row)


def apply_result_to_row(row: dict[str, str], result) -> None:
    for field in CSV_FIELDNAMES:
        row[field] = getattr(result, field, row.get(field, "")) or ""


def repair_dataset(
    *,
    rows: list[dict[str, str]],
    scraper,
    date_extractor,
) -> Counter:
    stats: Counter[str] = Counter()
    listing_cache: dict[str, dict[tuple[str, str, str], ReportListing]] = {}

    for row in rows:
        if not row["board_approval_date"] and row["approval_text"]:
            repaired_date = date_extractor(row["approval_text"])
            if repaired_date:
                row["board_approval_date"] = repaired_date
                if row["error"]:
                    row["error"] = ""
                stats["local_date_repairs"] += 1

    for row in rows:
        if row["error"] == "" and (row["board_approval_date"] or row["approval_text"]):
            continue

        if not row["company_id"] or not row["period"] or not row["query_url"]:
            continue

        listing = find_listing_for_row(row, scraper, listing_cache)
        try:
            result = scraper.scrape_report(listing)
            apply_result_to_row(row, result)
            stats["refetched_rows"] += 1
            if row["board_approval_date"]:
                stats["refetch_date_repairs"] += 1
            elif not row["error"]:
                stats["refetch_blank_without_error"] += 1
        except Exception as exc:  # noqa: BLE001
            row["error"] = str(exc)
            stats["refetch_failed"] += 1

    stats["remaining_blank_dates"] = sum(1 for row in rows if not row["board_approval_date"])
    stats["remaining_errors"] = sum(1 for row in rows if row["error"])
    return stats


def merge_outputs(
    *,
    main_csv: Path,
    legacy_csv: Path,
    merged_csv: Path,
    merged_xlsx: Path,
) -> tuple[int, int, int]:
    main_rows = load_csv(main_csv, "108_114_main")
    legacy_rows = load_csv(legacy_csv, "102_107_legacy_query")
    merged_rows = sorted(legacy_rows + main_rows, key=sort_row_key)
    write_merged_csv(merged_rows, merged_csv)
    write_excel(merged_rows, merged_xlsx)
    blank_dates = sum(1 for row in merged_rows if row["qa_blank_date"] == "Y")
    errors = sum(1 for row in merged_rows if row["qa_has_error"] == "Y")
    return len(merged_rows), blank_dates, errors


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Repair blank dates and errors in board approval outputs, then regenerate merged CSV/XLSX.",
    )
    parser.add_argument(
        "--main-csv",
        type=Path,
        default=Path("outputs") / "mops_board_approval.csv",
        help="Path to the 108-114 CSV.",
    )
    parser.add_argument(
        "--legacy-csv",
        type=Path,
        default=Path("outputs") / "mops_board_approval_102_107_query.csv",
        help="Path to the 102-107 CSV.",
    )
    parser.add_argument(
        "--merged-csv",
        type=Path,
        default=Path("outputs") / "mops_board_approval_102_114_merged.csv",
        help="Path to the merged CSV output.",
    )
    parser.add_argument(
        "--merged-xlsx",
        type=Path,
        default=Path("outputs") / "mops_board_approval_102_114_merged.xlsx",
        help="Path to the merged Excel output.",
    )
    parser.add_argument(
        "--backup-root",
        type=Path,
        default=Path("outputs") / "backups",
        help="Directory used to store source CSV backups.",
    )
    return parser


def main() -> int:
    parser = build_argument_parser()
    args = parser.parse_args()

    backup_dir = backup_sources([args.main_csv, args.legacy_csv], args.backup_root)

    main_rows = read_source_rows(args.main_csv)
    legacy_rows = read_source_rows(args.legacy_csv)

    main_scraper = MopsBoardApprovalScraper(delay_seconds=0.2, timeout_seconds=30, max_retries=4)
    legacy_scraper = LegacyQueryPageScraper(delay_seconds=0.2, timeout_seconds=30, max_retries=4)

    main_stats = repair_dataset(
        rows=main_rows,
        scraper=main_scraper,
        date_extractor=MopsBoardApprovalScraper._extract_board_date,
    )
    legacy_stats = repair_dataset(
        rows=legacy_rows,
        scraper=legacy_scraper,
        date_extractor=LegacyQueryPageScraper._extract_board_date,
    )

    write_source_rows(main_rows, args.main_csv)
    write_source_rows(legacy_rows, args.legacy_csv)

    merged_rows, blank_dates, errors = merge_outputs(
        main_csv=args.main_csv,
        legacy_csv=args.legacy_csv,
        merged_csv=args.merged_csv,
        merged_xlsx=args.merged_xlsx,
    )

    print(f"backup_dir={backup_dir}")
    print(f"main_stats={dict(main_stats)}")
    print(f"legacy_stats={dict(legacy_stats)}")
    print(f"merged_rows={merged_rows}")
    print(f"blank_dates={blank_dates}")
    print(f"errors={errors}")
    print(f"merged_csv={args.merged_csv}")
    print(f"merged_xlsx={args.merged_xlsx}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
