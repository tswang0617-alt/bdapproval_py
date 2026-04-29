#!/usr/bin/env python3
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import load_workbook

from mops_board_approval_scraper import (
    MopsBoardApprovalScraper,
    ReportListing,
    ScrapeResult,
    append_results_csv,
    normalize_company_id,
)


TARGET_LABELS = (
    "\u901a\u904e\u8ca1\u5831\u4e4b\u65e5\u671f\u53ca\u7a0b\u5e8f",
    "\u901a\u904e\u8ca1\u52d9\u5831\u544a\u4e4b\u65e5\u671f\u53ca\u7a0b\u5e8f",
)
STOP_LABELS = (
    "\u65b0\u767c\u5e03\u53ca\u4fee\u8a02\u6e96\u5247\u53ca\u89e3\u91cb\u4e4b\u9069\u7528",
    "\u91cd\u8981\u6703\u8a08\u653f\u7b56\u4e4b\u5f59\u7e3d\u8aaa\u660e",
    "\u91cd\u5927\u6703\u8a08\u653f\u7b56\u4e4b\u5f59\u7e3d\u8aaa\u660e",
)
KEYWORDS = (
    "\u8463\u4e8b\u6703",
    "\u901a\u904e",
    "\u767c\u5e03",
    "\u63d0\u5831",
)
DEFAULT_OUTPUT = Path("outputs") / "mops_board_approval_102_107_query.csv"


class LegacyQueryPageScraper(MopsBoardApprovalScraper):
    def __init__(
        self,
        *,
        delay_seconds: float = 0.4,
        timeout_seconds: int = 30,
        max_retries: int = 6,
        roc_year_from: int = 102,
        roc_year_to: int = 107,
    ) -> None:
        super().__init__(
            delay_seconds=delay_seconds,
            timeout_seconds=timeout_seconds,
            max_retries=max_retries,
        )
        self.roc_year_from = roc_year_from
        self.roc_year_to = roc_year_to

    @staticmethod
    def _decode_legacy_query_page(content: bytes) -> str:
        return content.decode("cp950", errors="replace")

    def _get_legacy_query_text(self, url: str) -> str:
        return self._decode_legacy_query_page(self._get_bytes(url))

    @staticmethod
    def _strip_heading_prefix(text: str) -> str:
        return re.sub(
            r"^[\s\u3000\(\)（）一二三四五六七八九十0-9\.\-、]+",
            "",
            text.strip(),
        )

    @classmethod
    def _is_target_label(cls, text: str) -> bool:
        normalized = text.strip()
        stripped = cls._strip_heading_prefix(normalized)
        return any(label == normalized or label == stripped for label in TARGET_LABELS)

    @classmethod
    def _is_stop_label(cls, text: str) -> bool:
        normalized = text.strip()
        stripped = cls._strip_heading_prefix(normalized)
        return any(label == normalized or label == stripped for label in STOP_LABELS)

    def _extract_cell_text(self, cell) -> str:
        pre = cell.find("pre")
        if pre is not None:
            return self._normalize_spaces(pre.get_text(" ", strip=True))
        return self._normalize_spaces(cell.get_text(" ", strip=True))

    def _pick_candidate_text(self, cells) -> str:
        candidates: list[str] = []
        for cell in cells:
            text = self._extract_cell_text(cell)
            if not text:
                continue
            if self._is_target_label(text):
                continue
            candidates.append(text)

        for text in candidates:
            if self._extract_board_date(text):
                return text
            if any(keyword in text for keyword in KEYWORDS):
                return text

        return candidates[-1] if candidates else ""

    @classmethod
    def _extract_board_date(cls, text: str) -> str:
        date = super()._extract_board_date(text)
        if date:
            return date

        compact = cls._normalize_search_text(text)
        chinese_digits = (
            "\u3007\u25cb\u96f6\uff10\u3127\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03"
            "\u516b\u4e5d\u5341\u5eff\u5344\u5345\u767e\u5343\u5169\u4e24"
        )
        chinese_pattern = (
            f"([{chinese_digits}]{{2,4}})"
            "\u5e74"
            f"([{chinese_digits}]+)"
            "\u6708"
            f"([{chinese_digits}]+)"
            "(?:\u65e5)?"
        )
        match = re.search(chinese_pattern, compact)
        if not match:
            return ""

        year = cls._roc_to_gregorian(cls._parse_chinese_number(match.group(1), is_year=True))
        month = cls._parse_chinese_number(match.group(2))
        day = cls._parse_chinese_number(match.group(3))
        if not (1 <= month <= 12 and 1 <= day <= 31):
            return ""
        return f"{year:04d}-{month:02d}-{day:02d}"

    def _extract_approval_text_from_query_page(self, html_text: str) -> str:
        soup = BeautifulSoup(html_text, "html.parser")

        for table in soup.find_all("table"):
            rows = table.find_all("tr")
            for index, row in enumerate(rows):
                cells = row.find_all(["td", "th"], recursive=False) or row.find_all(["td", "th"])
                if not cells:
                    continue

                row_texts = [self._normalize_spaces(cell.get_text(" ", strip=True)) for cell in cells]
                if not any(self._is_target_label(text) for text in row_texts):
                    continue

                direct_text = self._pick_candidate_text(cells)
                if direct_text:
                    return direct_text

                if index + 1 >= len(rows):
                    continue

                next_cells = (
                    rows[index + 1].find_all(["td", "th"], recursive=False)
                    or rows[index + 1].find_all(["td", "th"])
                )
                next_text = self._pick_candidate_text(next_cells)
                if next_text:
                    return next_text

        page_text = soup.get_text("\n", strip=True)
        compact = self._normalize_spaces(page_text)
        pattern = (
            r"(?:"
            + "|".join(re.escape(label) for label in TARGET_LABELS)
            + r")\s*(.+?)(?="
            + "|".join(re.escape(label) for label in STOP_LABELS)
            + r"|$)"
        )
        match = re.search(pattern, compact, re.S)
        if match:
            candidate = self._normalize_spaces(match.group(1))
            if candidate:
                return candidate

        return ""

    def _extract_approval_text_from_xbrl_download(self, listing: ReportListing) -> str:
        xml_text = self._decode_text(self._get_bytes(listing.listing_download_url))
        patterns = (
            (
                r"<tifrs-notes:DateAndProceduresOfAuthorisationForIssueOfFinancialStatements"
                r"[^>]*>(.*?)</tifrs-notes:DateAndProceduresOfAuthorisationForIssueOfFinancialStatements>"
            ),
            (
                r"<ix:nonNumeric[^>]*name=\""
                r"tifrs-notes:DateAndProceduresOfAuthorisationForIssueOfFinancialStatements"
                r"\"[^>]*>(.*?)</ix:nonNumeric>"
            ),
        )
        for pattern in patterns:
            match = re.search(pattern, xml_text, re.S)
            if match:
                text = self._clean_html_fragment(match.group(1).replace("<![CDATA[", "").replace("]]>", ""))
                if text:
                    return text
        return ""

    def parse_legacy_query_report(self, listing: ReportListing) -> ScrapeResult:
        html_text = self._get_legacy_query_text(listing.query_url)
        approval_text = self._extract_approval_text_from_query_page(html_text)
        parser_mode = "legacy_query_html"
        document_url = listing.query_url
        if not approval_text or not self._extract_board_date(approval_text):
            approval_text = self._extract_approval_text_from_xbrl_download(listing)
            parser_mode = "legacy_query_download_xbrl"
            document_url = listing.listing_download_url
        if not approval_text:
            raise ValueError("legacy query page missing board approval section")

        return ScrapeResult(
            company_id=listing.company_id,
            roc_year=listing.roc_year,
            gregorian_year=listing.gregorian_year,
            quarter=listing.quarter,
            period=listing.period,
            report_type=listing.report_type,
            regime=listing.regime,
            parser_mode=parser_mode,
            board_approval_date=self._extract_board_date(approval_text),
            approval_text=approval_text,
            query_url=listing.query_url,
            note_list_url="",
            document_url=document_url,
            error="",
        )

    def scrape_report(self, listing: ReportListing) -> ScrapeResult:
        return self.parse_legacy_query_report(listing)

    def scrape_company(
        self,
        company_id: str,
        *,
        period_filter: set[str] | None = None,
        limit_per_company: int | None = None,
    ) -> list[ScrapeResult]:
        listings = self.fetch_report_listings(company_id)
        listings = [
            item
            for item in listings
            if self.roc_year_from <= item.roc_year <= self.roc_year_to
            and "t164sb01" in item.query_url.lower()
            and "IFRSs\u524d" not in item.regime
        ]
        if period_filter:
            listings = [item for item in listings if item.period in period_filter]
        if limit_per_company is not None:
            listings = listings[:limit_per_company]

        results: list[ScrapeResult] = []
        for index, listing in enumerate(listings):
            try:
                results.append(self._scrape_report_with_retry(listing))
            except Exception as exc:  # noqa: BLE001
                results.append(
                    ScrapeResult(
                        company_id=listing.company_id,
                        roc_year=listing.roc_year,
                        gregorian_year=listing.gregorian_year,
                        quarter=listing.quarter,
                        period=listing.period,
                        report_type=listing.report_type,
                        regime=listing.regime,
                        parser_mode="error",
                        board_approval_date="",
                        approval_text="",
                        query_url=listing.query_url,
                        note_list_url="",
                        document_url="",
                        error=str(exc),
                    )
                )

            if index != len(listings) - 1:
                self._sleep()

        return results


def discover_company_file() -> Path | None:
    candidates = sorted(Path.cwd().glob("*.xlsx"))
    return candidates[0] if len(candidates) == 1 else None


def read_company_ids_from_excel(path: Path, sheet_name: str | None = None) -> list[str]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook[sheet_name] if sheet_name else workbook[workbook.sheetnames[0]]
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(value).strip() if value is not None else "" for value in rows[0]]

    def score_header(index: int, header: str) -> tuple[int, int]:
        header_lower = header.lower()
        score = 0
        if any(keyword in header for keyword in ("\u8b49\u5238\u4ee3\u78bc", "\u516c\u53f8\u4ee3\u78bc", "\u516c\u53f8\u4ee3\u865f", "\u4ee3\u78bc", "\u4ee3\u865f")):
            score += 100
        if any(keyword in header_lower for keyword in ("ticker", "symbol", "company code", "security code", "code", "id")):
            score += 80
        if any(keyword in header for keyword in ("\u540d\u7a31", "\u516c\u53f8\u540d\u7a31")):
            score -= 60
        if "name" in header_lower:
            score -= 60
        return score, -index

    scored_headers = [score_header(index, header) for index, header in enumerate(headers)]
    column_index = max(range(len(headers)), key=lambda index: scored_headers[index])

    def looks_like_company_id(value: object) -> bool:
        if value is None:
            return False
        text = normalize_company_id(value)
        return text.isdigit() and 3 <= len(text) <= 6

    if rows[1:]:
        numeric_density: list[tuple[int, int]] = []
        for index in range(len(headers)):
            sample_values = [row[index] for row in rows[1:51] if index < len(row)]
            count = sum(1 for value in sample_values if looks_like_company_id(value))
            numeric_density.append((count, -index))
        best_numeric_index = max(range(len(headers)), key=lambda index: numeric_density[index])
        if numeric_density[best_numeric_index][0] > 0 and scored_headers[best_numeric_index][0] >= scored_headers[column_index][0]:
            column_index = best_numeric_index

    company_ids: list[str] = []
    seen: set[str] = set()
    for row in rows[1:]:
        if column_index >= len(row):
            continue
        company_id = normalize_company_id(row[column_index])
        if not company_id or company_id in seen:
            continue
        seen.add(company_id)
        company_ids.append(company_id)

    return company_ids


def collect_company_ids(args: argparse.Namespace) -> list[str]:
    company_ids = [normalize_company_id(company_id) for company_id in args.company_id]
    company_ids = [company_id for company_id in company_ids if company_id]

    company_file: Path | None = None
    if args.company_file:
        company_file = args.company_file
    elif not company_ids:
        company_file = discover_company_file()

    if company_file:
        company_ids.extend(read_company_ids_from_excel(company_file, args.sheet_name))

    deduped: list[str] = []
    seen: set[str] = set()
    for company_id in company_ids:
        if company_id in seen:
            continue
        seen.add(company_id)
        deduped.append(company_id)
    return deduped


def checkpoint_path_for(output_path: Path, explicit_path: Path | None) -> Path:
    if explicit_path is not None:
        return explicit_path
    return output_path.with_suffix(output_path.suffix + ".completed.txt")


def load_completed_company_ids(checkpoint_path: Path) -> set[str]:
    if not checkpoint_path.exists():
        return set()
    completed: set[str] = set()
    with checkpoint_path.open("r", encoding="utf-8") as handle:
        for line in handle:
            company_id = normalize_company_id(line.strip())
            if company_id:
                completed.add(company_id)
    return completed


def append_completed_company_id(checkpoint_path: Path, company_id: str) -> None:
    checkpoint_path.parent.mkdir(parents=True, exist_ok=True)
    with checkpoint_path.open("a", encoding="utf-8") as handle:
        handle.write(company_id + "\n")


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Scrape MOPS board-approval text from legacy query pages for ROC years 102-107.",
    )
    parser.add_argument(
        "--company-id",
        action="append",
        default=[],
        help="Company id. Repeat to pass multiple values.",
    )
    parser.add_argument(
        "--company-file",
        type=Path,
        default=None,
        help="Excel file containing company ids. If omitted, uses the only .xlsx in the current directory.",
    )
    parser.add_argument(
        "--sheet-name",
        default=None,
        help="Optional Excel sheet name.",
    )
    parser.add_argument(
        "--period",
        action="append",
        default=[],
        help="Only scrape selected periods, for example --period 107Q4 --period 102Q4.",
    )
    parser.add_argument(
        "--limit-per-company",
        type=int,
        default=None,
        help="Limit the number of listings processed for each company.",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=0.4,
        help="Delay in seconds between listings for the same company.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help="Output CSV path.",
    )
    parser.add_argument(
        "--checkpoint",
        type=Path,
        default=None,
        help="Checkpoint file for completed company ids.",
    )
    parser.add_argument(
        "--roc-year-from",
        type=int,
        default=102,
        help="Minimum ROC year to include. Default: 102.",
    )
    parser.add_argument(
        "--roc-year-to",
        type=int,
        default=107,
        help="Maximum ROC year to include. Default: 107.",
    )
    parser.add_argument(
        "--no-resume",
        action="store_true",
        help="Ignore the checkpoint file and restart from the first company.",
    )
    return parser


def main() -> int:
    parser = build_argument_parser()
    args = parser.parse_args()

    company_ids = collect_company_ids(args)
    if not company_ids:
        parser.error("Provide --company-id or place a single .xlsx company list in the current directory.")

    output_path = args.output
    checkpoint_path = checkpoint_path_for(output_path, args.checkpoint)
    period_filter = {period.strip().upper() for period in args.period if period.strip()}

    scraper = LegacyQueryPageScraper(
        delay_seconds=args.delay,
        roc_year_from=args.roc_year_from,
        roc_year_to=args.roc_year_to,
    )

    completed_company_ids = set() if args.no_resume else load_completed_company_ids(checkpoint_path)
    pending_company_ids = [company_id for company_id in company_ids if company_id not in completed_company_ids]

    if completed_company_ids and not args.no_resume:
        print(
            f"Resuming from checkpoint: {len(completed_company_ids)} companies already done, "
            f"{len(pending_company_ids)} remaining.",
            file=sys.stderr,
        )

    written_rows = 0
    for index, company_id in enumerate(pending_company_ids, start=1):
        print(f"[{index}/{len(pending_company_ids)}] Processing company {company_id} ...", file=sys.stderr)
        try:
            company_results = scraper.scrape_company(
                company_id,
                period_filter=period_filter or None,
                limit_per_company=args.limit_per_company,
            )
        except Exception as exc:  # noqa: BLE001
            print(f"Company {company_id} failed: {exc}", file=sys.stderr)
            append_completed_company_id(checkpoint_path, company_id)
            continue

        if company_results:
            append_results_csv(company_results, output_path)
            written_rows += len(company_results)
            print(
                f"Company {company_id} finished, added {len(company_results)} rows, total new rows {written_rows}.",
                file=sys.stderr,
            )
        else:
            print(
                f"Company {company_id} finished, no eligible 102-107 IFRSs-after listings.",
                file=sys.stderr,
            )

        append_completed_company_id(checkpoint_path, company_id)

    print(f"Done. Added {written_rows} rows to {output_path}", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
