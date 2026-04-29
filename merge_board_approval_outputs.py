#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
from collections import Counter, defaultdict
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


BASE_FIELDS = [
    "company_id",
    "roc_year",
    "gregorian_year",
    "quarter",
    "period",
    "report_type",
    "regime",
    "parser_mode",
    "board_approval_date",
    "approval_text",
    "query_url",
    "note_list_url",
    "document_url",
    "error",
]
MERGED_FIELDS = BASE_FIELDS + ["source_dataset", "qa_blank_date", "qa_has_error"]


def sort_company_key(value: str) -> tuple[int, int | str]:
    if value.isdigit():
        return 0, int(value)
    return 1, value


def sort_row_key(row: dict[str, str]) -> tuple:
    company_id = (row.get("company_id") or "").strip()
    roc_year = int(row["roc_year"]) if (row.get("roc_year") or "").isdigit() else -1
    quarter = int(row["quarter"]) if (row.get("quarter") or "").isdigit() else -1
    report_type = row.get("report_type", "")
    regime = row.get("regime", "")
    return sort_company_key(company_id), -roc_year, -quarter, report_type, regime


def load_csv(path: Path, source_dataset: str) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))

    enriched: list[dict[str, str]] = []
    for row in rows:
        clean = {field: (row.get(field, "") or "").strip() for field in BASE_FIELDS}
        clean["source_dataset"] = source_dataset
        clean["qa_blank_date"] = "Y" if not clean["board_approval_date"] else ""
        clean["qa_has_error"] = "Y" if clean["error"] else ""
        enriched.append(clean)
    return enriched


def write_csv(rows: Iterable[dict[str, str]], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=MERGED_FIELDS)
        writer.writeheader()
        for row in rows:
            writer.writerow({field: row.get(field, "") for field in MERGED_FIELDS})


def auto_fit_columns(worksheet, rows: list[list[object]]) -> None:
    if not rows:
        return
    widths = [0] * len(rows[0])
    for row in rows:
        for index, value in enumerate(row, start=1):
            text = "" if value is None else str(value)
            widths[index - 1] = min(max(widths[index - 1], len(text)), 80)
    for index, width in enumerate(widths, start=1):
        worksheet.column_dimensions[get_column_letter(index)].width = max(width + 2, 10)


def append_sheet(workbook: Workbook, title: str, headers: list[str], rows: list[list[object]]) -> None:
    worksheet = workbook.create_sheet(title=title)
    worksheet.append(headers)
    for cell in worksheet[1]:
        cell.font = Font(bold=True)
    for row in rows:
        worksheet.append(row)
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    auto_fit_columns(worksheet, [headers] + rows)


def build_summary_rows(rows: list[dict[str, str]]) -> list[list[object]]:
    summary_rows: list[list[object]] = []
    dataset_groups: dict[str, list[dict[str, str]]] = defaultdict(list)
    for row in rows:
        dataset_groups[row["source_dataset"]].append(row)

    for source_dataset in sorted(dataset_groups):
        group = dataset_groups[source_dataset]
        companies = {row["company_id"] for row in group if row["company_id"]}
        blanks = sum(1 for row in group if row["qa_blank_date"] == "Y")
        errors = sum(1 for row in group if row["qa_has_error"] == "Y")
        years = sorted({int(row["roc_year"]) for row in group if row["roc_year"].isdigit()})
        summary_rows.append(
            [
                source_dataset,
                len(group),
                len(companies),
                years[0] if years else "",
                years[-1] if years else "",
                blanks,
                errors,
            ]
        )

    all_companies = {row["company_id"] for row in rows if row["company_id"]}
    all_years = sorted({int(row["roc_year"]) for row in rows if row["roc_year"].isdigit()})
    summary_rows.append(
        [
            "merged_total",
            len(rows),
            len(all_companies),
            all_years[0] if all_years else "",
            all_years[-1] if all_years else "",
            sum(1 for row in rows if row["qa_blank_date"] == "Y"),
            sum(1 for row in rows if row["qa_has_error"] == "Y"),
        ]
    )

    duplicate_counter = Counter(
        (
            row["company_id"],
            row["period"],
            row["report_type"],
            row["regime"],
        )
        for row in rows
    )
    duplicate_count = sum(count - 1 for count in duplicate_counter.values() if count > 1)
    summary_rows.append(["duplicate_rows_on_company_period_type_regime", duplicate_count, "", "", "", "", ""])
    return summary_rows


def build_issue_company_rows(rows: list[dict[str, str]]) -> list[list[object]]:
    issue_counter: dict[str, dict[str, int]] = defaultdict(lambda: {"blank_dates": 0, "errors": 0, "rows": 0})
    for row in rows:
        company_id = row["company_id"]
        issue_counter[company_id]["rows"] += 1
        if row["qa_blank_date"] == "Y":
            issue_counter[company_id]["blank_dates"] += 1
        if row["qa_has_error"] == "Y":
            issue_counter[company_id]["errors"] += 1

    issue_rows = [
        [company_id, counts["rows"], counts["blank_dates"], counts["errors"]]
        for company_id, counts in issue_counter.items()
        if counts["blank_dates"] or counts["errors"]
    ]
    issue_rows.sort(key=lambda row: (-int(row[2]) - int(row[3]), sort_company_key(str(row[0]))))
    return issue_rows


def write_excel(rows: list[dict[str, str]], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)

    merged_rows = [[row.get(field, "") for field in MERGED_FIELDS] for row in rows]
    blank_rows = [[row.get(field, "") for field in MERGED_FIELDS] for row in rows if row["qa_blank_date"] == "Y"]
    error_rows = [[row.get(field, "") for field in MERGED_FIELDS] for row in rows if row["qa_has_error"] == "Y"]

    append_sheet(workbook, "merged_all", MERGED_FIELDS, merged_rows)
    append_sheet(
        workbook,
        "summary",
        ["dataset", "rows", "companies", "roc_year_min", "roc_year_max", "blank_dates", "errors"],
        build_summary_rows(rows),
    )
    append_sheet(workbook, "blank_dates", MERGED_FIELDS, blank_rows)
    append_sheet(workbook, "errors", MERGED_FIELDS, error_rows)
    append_sheet(
        workbook,
        "issue_by_company",
        ["company_id", "rows", "blank_dates", "errors"],
        build_issue_company_rows(rows),
    )
    workbook.save(path)


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Merge 102-107 and 108-114 board approval CSV outputs and export QA workbook.",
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
        help="Path to the 102-107 legacy query-page CSV.",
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
    return parser


def main() -> int:
    parser = build_argument_parser()
    args = parser.parse_args()

    main_rows = load_csv(args.main_csv, "108_114_main")
    legacy_rows = load_csv(args.legacy_csv, "102_107_legacy_query")
    merged_rows = sorted(legacy_rows + main_rows, key=sort_row_key)

    write_csv(merged_rows, args.merged_csv)
    write_excel(merged_rows, args.merged_xlsx)

    blank_dates = sum(1 for row in merged_rows if row["qa_blank_date"] == "Y")
    errors = sum(1 for row in merged_rows if row["qa_has_error"] == "Y")
    print(f"merged_rows={len(merged_rows)}")
    print(f"blank_dates={blank_dates}")
    print(f"errors={errors}")
    print(f"merged_csv={args.merged_csv}")
    print(f"merged_xlsx={args.merged_xlsx}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
