#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import html
import io
import re
import sys
import time
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable, Optional
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urljoin
from urllib.request import HTTPCookieProcessor, Request, build_opener

from bs4 import BeautifulSoup
from openpyxl import load_workbook
from PyPDF2 import PdfReader


BASE_MOPS = "https://mopsov.twse.com.tw"
BASE_DOC = "https://doc.twse.com.tw"
LISTING_URL = f"{BASE_MOPS}/mops/web/ajax_t203sb01"
DOC_DOWNLOAD_FORM_URL = f"{BASE_DOC}/server-java/t57sb01"
REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"
    )
}


@dataclass
class ReportListing:
    company_id: str
    roc_year: int
    gregorian_year: int
    quarter: int
    period: str
    report_type: str
    regime: str
    query_url: str
    listing_download_url: str


@dataclass
class LegacyNoteFile:
    kind: str
    co_id: str
    filename: str
    description: str
    upload_time: str
    file_ext: str


@dataclass
class ScrapeResult:
    company_id: str
    roc_year: int
    gregorian_year: int
    quarter: int
    period: str
    report_type: str
    regime: str
    parser_mode: str
    board_approval_date: str
    approval_text: str
    query_url: str
    note_list_url: str
    document_url: str
    error: str


CSV_FIELDNAMES = [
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


class MopsBoardApprovalScraper:
    def __init__(
        self,
        delay_seconds: float = 0.4,
        timeout_seconds: int = 30,
        max_retries: int = 6,
    ) -> None:
        self.delay_seconds = delay_seconds
        self.timeout_seconds = timeout_seconds
        self.max_retries = max_retries
        self.opener = self._build_opener()

    @staticmethod
    def _build_opener():
        return build_opener(HTTPCookieProcessor())

    def _reset_opener(self) -> None:
        self.opener = self._build_opener()

    def _sleep(self) -> None:
        if self.delay_seconds > 0:
            time.sleep(self.delay_seconds)

    def _request_bytes(
        self,
        url: str,
        *,
        data: bytes | None = None,
        referer: str | None = None,
    ) -> bytes:
        headers = dict(REQUEST_HEADERS)
        if referer:
            headers["Referer"] = referer

        last_error: Exception | None = None
        for attempt in range(1, self.max_retries + 1):
            request = Request(url, data=data, headers=headers)
            try:
                with self.opener.open(request, timeout=self.timeout_seconds) as response:
                    return response.read()
            except (HTTPError, URLError, TimeoutError, OSError) as exc:
                last_error = exc
                self._reset_opener()
                if attempt == self.max_retries:
                    raise
                time.sleep(min(20.0, float(attempt) * 2.5))

        if last_error is not None:
            raise last_error
        raise RuntimeError("request failed without a captured error")

    def _get_bytes(self, url: str, *, referer: str | None = None) -> bytes:
        return self._request_bytes(url, referer=referer)

    def _get_text(self, url: str, *, referer: str | None = None) -> str:
        return self._decode_text(self._get_bytes(url, referer=referer))

    def _post_bytes(
        self,
        url: str,
        data: dict[str, str],
        *,
        referer: str | None = None,
    ) -> bytes:
        return self._request_bytes(
            url,
            data=urlencode(data).encode(),
            referer=referer,
        )

    def _post_text(
        self,
        url: str,
        data: dict[str, str],
        *,
        referer: str | None = None,
    ) -> str:
        return self._decode_text(self._post_bytes(url, data=data, referer=referer))

    @staticmethod
    def _decode_text(content: bytes) -> str:
        head = content[:4096]
        meta_match = re.search(br"charset=['\"]?([A-Za-z0-9_\-]+)", head, re.I)
        xml_match = re.search(br"encoding=['\"]([A-Za-z0-9_\-]+)['\"]", head, re.I)

        declared = []
        if meta_match:
            declared.append(meta_match.group(1).decode("ascii", errors="ignore").lower())
        if xml_match:
            declared.append(xml_match.group(1).decode("ascii", errors="ignore").lower())

        for encoding in declared:
            if encoding in {"big5", "cp950", "big-5"}:
                return content.decode("cp950", errors="replace")
            if encoding in {"utf-8", "utf8"}:
                return content.decode("utf-8", errors="replace")

        for encoding in ("utf-8", "cp950", "big5"):
            try:
                return content.decode(encoding)
            except UnicodeDecodeError:
                continue

        return content.decode("cp950", errors="replace")

    @staticmethod
    def _normalize_spaces(text: str) -> str:
        return re.sub(r"\s+", " ", text.replace("\u3000", " ").replace("\xa0", " ")).strip()

    @staticmethod
    def _normalize_search_text(text: str) -> str:
        return re.sub(r"\s+", "", text.replace("\u3000", "").replace("\xa0", ""))

    @staticmethod
    def _clean_html_fragment(fragment: str) -> str:
        soup = BeautifulSoup(fragment, "html.parser")
        text = soup.get_text(" ", strip=True)
        return re.sub(r"\s+", " ", html.unescape(text)).strip()

    @staticmethod
    def _extract_window_open_target(onclick: str) -> str:
        match = re.search(r"window\.open\(['\"]([^'\"]+)['\"]", onclick)
        if not match:
            raise ValueError(f"無法解析 window.open 連結: {onclick}")
        return match.group(1)

    @staticmethod
    def _parse_period(period_text: str) -> tuple[int, int]:
        match = re.search(r"(\d{2,3})\s*Q\s*([1-4])", period_text, re.I)
        if not match:
            raise ValueError(f"無法解析年度季別: {period_text}")
        return int(match.group(1)), int(match.group(2))

    @staticmethod
    def _roc_to_gregorian(year: int) -> int:
        return year + 1911 if year < 1911 else year

    @classmethod
    def _extract_board_date(cls, text: str) -> str:
        compact = cls._normalize_search_text(text)
        for pattern in (
            r"(\d{2,4})年(\d{1,2})月(\d{1,2})日",
            r"(\d{2,4})/(\d{1,2})/(\d{1,2})",
            r"(\d{2,4})-(\d{1,2})-(\d{1,2})",
        ):
            match = re.search(pattern, compact)
            if not match:
                continue
            year = cls._roc_to_gregorian(int(match.group(1)))
            month = int(match.group(2))
            day = int(match.group(3))
            return f"{year:04d}-{month:02d}-{day:02d}"
        return ""

    @staticmethod
    def _pick_first(items: Iterable[str]) -> str:
        for item in items:
            if item:
                return item
        return ""

    @classmethod
    def _extract_board_date(cls, text: str) -> str:
        compact = cls._normalize_search_text(text)
        for pattern in (
            r"(\d{2,4})年(\d{1,2})月(\d{1,2})日",
            r"(\d{2,4})/(\d{1,2})/(\d{1,2})",
            r"(\d{2,4})-(\d{1,2})-(\d{1,2})",
        ):
            match = re.search(pattern, compact)
            if not match:
                continue
            year = cls._roc_to_gregorian(int(match.group(1)))
            month = int(match.group(2))
            day = int(match.group(3))
            return f"{year:04d}-{month:02d}-{day:02d}"

        chinese_match = re.search(
            r"民國([〇○零一二三四五六七八九十百千兩两]+)年([〇○零一二三四五六七八九十兩两]+)月([〇○零一二三四五六七八九十兩两]+)日",
            compact,
        )
        if chinese_match:
            year = cls._roc_to_gregorian(cls._parse_chinese_number(chinese_match.group(1), is_year=True))
            month = cls._parse_chinese_number(chinese_match.group(2))
            day = cls._parse_chinese_number(chinese_match.group(3))
            return f"{year:04d}-{month:02d}-{day:02d}"

        return ""

    @staticmethod
    def _parse_chinese_number(text: str, *, is_year: bool = False) -> int:
        digits = {
            "零": 0,
            "〇": 0,
            "○": 0,
            "一": 1,
            "二": 2,
            "兩": 2,
            "两": 2,
            "三": 3,
            "四": 4,
            "五": 5,
            "六": 6,
            "七": 7,
            "八": 8,
            "九": 9,
        }
        units = {"十": 10, "百": 100, "千": 1000}

        if not text:
            return 0

        if is_year and all(char in digits for char in text):
            return int("".join(str(digits[char]) for char in text))

        total = 0
        current = 0
        for char in text:
            if char in digits:
                current = digits[char]
                continue
            if char in units:
                unit = units[char]
                if current == 0:
                    current = 1
                total += current * unit
                current = 0
        total += current
        return total

    @staticmethod
    def _infer_report_scope(listing: ReportListing) -> str:
        query_upper = listing.query_url.upper()
        download_upper = listing.listing_download_url.upper()
        combined = f"{query_upper} {download_upper}"
        if "REPORT_ID=C" in combined or "R_TYPE1=B" in combined:
            return "consolidated"
        if "REPORT_ID=A" in combined or "R_TYPE1=A" in combined:
            return "individual"
        if "合併" in listing.report_type:
            return "consolidated"
        if "個體" in listing.report_type or "個別" in listing.report_type:
            return "individual"
        return "unknown"

    @staticmethod
    def _should_retry_exception(exc: Exception) -> bool:
        text = str(exc)
        retry_markers = [
            "HTTP Error 307",
            "10054",
            "Connection reset",
            "temporarily unavailable",
            "timed out",
            "Temporary Redirect",
        ]
        return any(marker in text for marker in retry_markers)

    def _scrape_report_with_retry(self, listing: ReportListing) -> ScrapeResult:
        last_error: Exception | None = None
        for attempt in range(1, self.max_retries + 1):
            try:
                return self.scrape_report(listing)
            except Exception as exc:  # noqa: BLE001
                last_error = exc
                if not self._should_retry_exception(exc) or attempt == self.max_retries:
                    raise
                self._reset_opener()
                time.sleep(min(30.0, attempt * 5.0))

        if last_error is not None:
            raise last_error
        raise RuntimeError("report retry failed without a captured error")

    @classmethod
    def _extract_board_date(cls, text: str) -> str:
        compact = cls._normalize_search_text(text)
        candidates: list[tuple[int, int, str]] = []

        def add_candidate(start: int, end: int, year: int, month: int, day: int) -> None:
            if not (1 <= month <= 12 and 1 <= day <= 31):
                return
            candidates.append((start, end, f"{year:04d}-{month:02d}-{day:02d}"))

        for match in re.finditer(
            r"(?:\u6c11\u570b)?(\d{2,4})\u5e74(\d{1,2})\u6708(\d{1,2})(?:\u65e5)?",
            compact,
        ):
            year = cls._roc_to_gregorian(int(match.group(1)))
            add_candidate(match.start(), match.end(), year, int(match.group(2)), int(match.group(3)))

        for match in re.finditer(r"(\d{2,4})/(\d{1,2})/(\d{1,2})", compact):
            year = cls._roc_to_gregorian(int(match.group(1)))
            add_candidate(match.start(), match.end(), year, int(match.group(2)), int(match.group(3)))

        for match in re.finditer(r"(\d{2,4})-(\d{1,2})-(\d{1,2})", compact):
            year = cls._roc_to_gregorian(int(match.group(1)))
            add_candidate(match.start(), match.end(), year, int(match.group(2)), int(match.group(3)))

        for match in re.finditer(
            r"(?:\u6c11\u570b|\u897f\u5143)?(\d{2,4})[^\d]{1,4}(\d{1,2})[^\d]{1,4}(\d{1,2})(?:[^\d]{0,2})",
            compact,
        ):
            year = cls._roc_to_gregorian(int(match.group(1)))
            add_candidate(match.start(), match.end(), year, int(match.group(2)), int(match.group(3)))

        chinese_digits = (
            "\u3007\u25cb\u96f6\uff10\u3127\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03"
            "\u516b\u4e5d\u5341\u5eff\u5344\u5345\u767e\u5343\u5169\u4e24"
        )

        def add_chinese_candidates(prefix_pattern: str) -> None:
            chinese_pattern = (
                prefix_pattern
                + f"([{chinese_digits}]+)"
                + "\u5e74"
                + f"([{chinese_digits}]+)"
                + "\u6708"
                + f"([{chinese_digits}]+)"
                + "(?:\u65e5)?"
            )
            for match in re.finditer(chinese_pattern, compact):
                year = cls._roc_to_gregorian(
                    cls._parse_chinese_number(match.group(1), is_year=True)
                )
                month = cls._parse_chinese_number(match.group(2))
                day = cls._parse_chinese_number(match.group(3))
                add_candidate(match.start(), match.end(), year, month, day)

        add_chinese_candidates("\u6c11\u570b")
        add_chinese_candidates("\u897f\u5143")
        add_chinese_candidates("")

        compact_year_month_pattern = (
            "\u6c11\u570b"
            f"([{chinese_digits}]+)"
            "\u6708"
            f"([{chinese_digits}]+)"
            "(?:\u65e5)?"
        )
        for match in re.finditer(compact_year_month_pattern, compact):
            year_month_text = match.group(1)
            day_text = match.group(2)
            split = cls._split_compact_roc_year_month(year_month_text)
            if split is not None:
                year_text, month_text = split
                year = cls._roc_to_gregorian(cls._parse_chinese_number(year_text, is_year=True))
                month = cls._parse_chinese_number(month_text)
                day = cls._parse_chinese_number(day_text)
                add_candidate(match.start(), match.end(), year, month, day)

        compact_year_month_no_prefix_pattern = (
            f"([{chinese_digits}]+)"
            "\u6708"
            f"([{chinese_digits}]+)"
            "(?:\u65e5)?"
        )
        for match in re.finditer(compact_year_month_no_prefix_pattern, compact):
            year_month_text = match.group(1)
            day_text = match.group(2)
            split = cls._split_compact_roc_year_month(year_month_text)
            if split is not None:
                year_text, month_text = split
                year = cls._roc_to_gregorian(cls._parse_chinese_number(year_text, is_year=True))
                month = cls._parse_chinese_number(month_text)
                day = cls._parse_chinese_number(day_text)
                add_candidate(match.start(), match.end(), year, month, day)

        if not candidates:
            return ""

        def score_candidate(candidate: tuple[int, int, str]) -> tuple[int, int]:
            start, end, _ = candidate
            window = compact[max(0, start - 24): min(len(compact), end + 24)]
            score = 0
            if "\u8463\u4e8b\u6703" in window:
                score += 100
            for keyword in (
                "\u901a\u904e",
                "\u767c\u5e03",
                "\u63d0\u5831",
                "\u6838\u51c6",
                "\u627f\u8a8d",
                "\u6c7a\u8b70",
            ):
                if keyword in window:
                    score += 20
            if "\u81f3" in window and "\u8463\u4e8b\u6703" not in window:
                score -= 30
            return score, start

        best_candidate = max(candidates, key=score_candidate)
        return best_candidate[2]

    @staticmethod
    def _parse_chinese_number(text: str, *, is_year: bool = False) -> int:
        digits = {
            "\u96f6": 0,
            "\u3007": 0,
            "\u25cb": 0,
            "\uff10": 0,
            "\u3127": 1,
            "\u4e00": 1,
            "\u4e8c": 2,
            "\u5169": 2,
            "\u4e24": 2,
            "\u4e09": 3,
            "\u56db": 4,
            "\u4e94": 5,
            "\u516d": 6,
            "\u4e03": 7,
            "\u516b": 8,
            "\u4e5d": 9,
        }
        units = {"\u5341": 10, "\u767e": 100, "\u5343": 1000}

        if not text:
            return 0

        if not is_year:
            normalized = text.replace("\u5344", "\u5eff")
            if normalized.startswith("\u5eff"):
                return 20 + MopsBoardApprovalScraper._parse_chinese_number(normalized[1:])
            if normalized.startswith("\u5345"):
                return 30 + MopsBoardApprovalScraper._parse_chinese_number(normalized[1:])
            text = normalized

        if is_year and all(char in digits for char in text):
            return int("".join(str(digits[char]) for char in text))

        total = 0
        current = 0
        for char in text:
            if char in digits:
                current = digits[char]
                continue
            if char in units:
                unit = units[char]
                if current == 0:
                    current = 1
                total += current * unit
                current = 0
        total += current
        return total

    @classmethod
    def _split_compact_roc_year_month(cls, text: str) -> tuple[str, str] | None:
        for split_index in range(2, len(text)):
            year_text = text[:split_index]
            month_text = text[split_index:]
            year = cls._parse_chinese_number(year_text, is_year=True)
            month = cls._parse_chinese_number(month_text)
            if 1 <= year <= 300 and 1 <= month <= 12:
                return year_text, month_text
        return None

    def fetch_report_listings(self, company_id: str) -> list[ReportListing]:
        payload = {
            "step": "1",
            "firstin": "1",
            "off": "1",
            "keyword4": "",
            "code1": "",
            "TYPEK2": "",
            "checkbtn": "",
            "queryName": "co_id",
            "inpuType": "co_id",
            "TYPEK": "all",
            "co_id": company_id,
        }
        html_text = self._post_text(LISTING_URL, payload, referer=f"{BASE_MOPS}/mops/web/t203sb01")
        soup = BeautifulSoup(html_text, "html.parser")
        table = soup.find("table", class_="hasBorder")
        if table is None:
            raise ValueError(f"公司 {company_id} 查無年度季別清單")

        listings: list[ReportListing] = []
        current_regime = ""

        for row in table.find_all("tr"):
            header = row.find("td", class_="tblHead")
            if header and header.get("colspan") == "4":
                current_regime = self._normalize_spaces(header.get_text())
                continue

            cells = row.find_all("td")
            if len(cells) < 4:
                continue

            buttons = row.find_all("input")
            if len(buttons) < 2:
                continue
            query_button, download_button = buttons[:2]

            period_text = self._normalize_spaces(cells[0].get_text())
            report_type = self._normalize_spaces(cells[1].get_text())
            roc_year, quarter = self._parse_period(period_text)
            query_url = urljoin(BASE_MOPS, self._extract_window_open_target(query_button.get("onclick", "")))
            download_url = urljoin(
                BASE_MOPS,
                self._extract_window_open_target(download_button.get("onclick", "")),
            )

            listings.append(
                ReportListing(
                    company_id=company_id,
                    roc_year=roc_year,
                    gregorian_year=self._roc_to_gregorian(roc_year),
                    quarter=quarter,
                    period=f"{roc_year}Q{quarter}",
                    report_type=report_type,
                    regime=current_regime,
                    query_url=query_url,
                    listing_download_url=download_url,
                )
            )

        return listings

    def parse_inline_xbrl_report(self, listing: ReportListing) -> ScrapeResult:
        html_text = self._get_text(listing.query_url)
        concept_match = re.search(
            (
                r"<ix:nonNumeric[^>]*name=\""
                r"tifrs-notes:DateAndProceduresOfAuthorisationForIssueOfFinancialStatements"
                r"\"[^>]*>(.*?)</ix:nonNumeric>"
            ),
            html_text,
            re.S,
        )

        approval_text = ""
        if concept_match:
            approval_text = self._clean_html_fragment(concept_match.group(1))
        else:
            body_text = self._normalize_spaces(BeautifulSoup(html_text, "html.parser").get_text(" ", strip=True))
            match = re.search(
                r"(通過財務(?:報告|報)之日期及程序.*?)(?:三、|參、|新發布及修訂準則)",
                body_text,
            )
            if match:
                approval_text = self._normalize_spaces(match.group(1))

        if not approval_text:
            raise ValueError("新版 HTML 未找到『通過財務報告之日期及程序』欄位")

        return ScrapeResult(
            company_id=listing.company_id,
            roc_year=listing.roc_year,
            gregorian_year=listing.gregorian_year,
            quarter=listing.quarter,
            period=listing.period,
            report_type=listing.report_type,
            regime=listing.regime,
            parser_mode="inline_xbrl_html",
            board_approval_date=self._extract_board_date(approval_text),
            approval_text=approval_text,
            query_url=listing.query_url,
            note_list_url="",
            document_url=listing.query_url,
            error="",
        )

    def parse_legacy_report(self, listing: ReportListing) -> ScrapeResult:
        preview_html = self._get_text(listing.query_url)
        note_list_url = self._extract_note_list_url(preview_html)
        if not note_list_url:
            raise ValueError("舊版主表頁未找到『財務報表附註』連結")

        note_list_html = self._get_text(note_list_url, referer=listing.query_url)
        note_file = self._choose_legacy_note_file(
            self._parse_legacy_note_files(note_list_html),
            self._infer_report_scope(listing),
            listing.report_type,
        )
        if note_file is None:
            raise ValueError("舊版附註清單未找到可下載檔案")

        landing_html = self._post_text(
            DOC_DOWNLOAD_FORM_URL,
            {
                "step": "9",
                "kind": note_file.kind,
                "co_id": note_file.co_id,
                "filename": note_file.filename,
            },
            referer=note_list_url,
        )
        document_url = self._extract_download_document_url(landing_html)
        if not document_url:
            raise ValueError("舊版附註下載頁未找到實際文件連結")

        if note_file.file_ext == ".pdf":
            document_bytes = self._get_bytes(document_url, referer=note_list_url)
            approval_text = self._extract_approval_text_from_pdf(document_bytes)
            parser_mode = "legacy_pdf"
        else:
            document_html = self._get_text(document_url, referer=note_list_url)
            approval_text = self._extract_approval_text_from_html(document_html)
            parser_mode = "legacy_html"

        if not approval_text:
            raise ValueError("舊版附註文件未找到『通過財務報告之日期及程序』段落")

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
            note_list_url=note_list_url,
            document_url=document_url,
            error="",
        )

    def _extract_inline_xbrl_approval_text(self, html_text: str) -> str:
        soup = BeautifulSoup(html_text, "html.parser")
        section = soup.find(id="DateAndProceduresOfAuthorisationForIssueOfFinancialStatements")
        if section is not None:
            concept = section.find(
                lambda tag: (
                    getattr(tag, "name", "").lower() == "ix:nonnumeric"
                    and tag.get("name", "")
                    == "tifrs-notes:DateAndProceduresOfAuthorisationForIssueOfFinancialStatements"
                )
            )
            if concept is not None:
                return self._normalize_spaces(concept.get_text(" ", strip=True))

            note_node = section.find("pre", class_="note")
            if note_node is None:
                cells = section.find_all("td")
                if cells:
                    note_node = cells[-1]
            if note_node is not None:
                text = self._normalize_spaces(note_node.get_text(" ", strip=True))
                if text:
                    return text

        concept_match = re.search(
            (
                r"<ix:nonNumeric[^>]*name=\""
                r"tifrs-notes:DateAndProceduresOfAuthorisationForIssueOfFinancialStatements"
                r"\"[^>]*>(.*?)</ix:nonNumeric>"
            ),
            html_text,
            re.S,
        )
        if concept_match:
            return self._clean_html_fragment(concept_match.group(1))

        page_text = self._normalize_spaces(soup.get_text(" ", strip=True))
        match = re.search(
            (
                r"(?:通過財報之日期及程序|通過財務報告之日期及程序)"
                r".{0,2000}?"
                r"(民國.*?(?:董事會|通過|發布).{0,80})"
            ),
            page_text,
        )
        if match:
            return self._normalize_spaces(match.group(1))

        return ""

    @staticmethod
    def _inline_xbrl_section_exists(html_text: str) -> bool:
        return "DateAndProceduresOfAuthorisationForIssueOfFinancialStatements" in html_text

    def parse_inline_xbrl_report(self, listing: ReportListing) -> ScrapeResult:
        html_text = self._get_text(listing.query_url)
        approval_text = self._extract_inline_xbrl_approval_text(html_text)

        if not approval_text:
            if not self._inline_xbrl_section_exists(html_text):
                raise ValueError("新版 HTML 未找到『通過財報之日期及程序』欄位")

            return ScrapeResult(
                company_id=listing.company_id,
                roc_year=listing.roc_year,
                gregorian_year=listing.gregorian_year,
                quarter=listing.quarter,
                period=listing.period,
                report_type=listing.report_type,
                regime=listing.regime,
                parser_mode="inline_xbrl_html_empty_section",
                board_approval_date="",
                approval_text="",
                query_url=listing.query_url,
                note_list_url="",
                document_url=listing.query_url,
                error="",
            )

        return ScrapeResult(
            company_id=listing.company_id,
            roc_year=listing.roc_year,
            gregorian_year=listing.gregorian_year,
            quarter=listing.quarter,
            period=listing.period,
            report_type=listing.report_type,
            regime=listing.regime,
            parser_mode="inline_xbrl_html",
            board_approval_date=self._extract_board_date(approval_text),
            approval_text=approval_text,
            query_url=listing.query_url,
            note_list_url="",
            document_url=listing.query_url,
            error="",
        )

    @staticmethod
    def _extract_note_list_url(preview_html: str) -> str:
        match = re.search(r"https?://doc\.twse\.com\.tw/server-java/t57sb01\?[^'\"\s<]+", preview_html)
        if not match:
            return ""
        return html.unescape(match.group(0)).replace("http://", "https://")

    def _parse_legacy_note_files(self, note_list_html: str) -> list[LegacyNoteFile]:
        soup = BeautifulSoup(note_list_html, "html.parser")
        results: list[LegacyNoteFile] = []

        for row in soup.find_all("tr"):
            anchor = row.find("a", href=re.compile(r"javascript:readfile2\("))
            if anchor is None:
                continue
            onclick = anchor.get("href", "")
            match = re.search(
                r'readfile2\("(?P<kind>[^"]+)","(?P<co_id>[^"]+)","(?P<filename>[^"]+)"\)',
                onclick,
            )
            if not match:
                continue

            cells = [self._normalize_spaces(cell.get_text(" ", strip=True)) for cell in row.find_all("td")]
            description = cells[5] if len(cells) > 5 else ""
            upload_time = cells[8] if len(cells) > 8 else ""
            filename = match.group("filename")

            results.append(
                LegacyNoteFile(
                    kind=match.group("kind"),
                    co_id=match.group("co_id"),
                    filename=filename,
                    description=description,
                    upload_time=upload_time,
                    file_ext=Path(filename).suffix.lower(),
                )
            )

        return results

    @staticmethod
    def _choose_legacy_note_file(
        files: list[LegacyNoteFile],
        report_scope: str,
        report_type: str,
    ) -> Optional[LegacyNoteFile]:
        if not files:
            return None

        def score(item: LegacyNoteFile) -> int:
            value = 0
            desc = item.description
            if item.file_ext == ".pdf":
                value += 50
            if "英文" in desc:
                value -= 40
            if report_scope == "consolidated":
                if "合併" in desc:
                    value += 20
                if "個體" in desc or "個別" in desc:
                    value -= 20
            elif report_scope == "individual":
                if "個體" in desc or "個別" in desc:
                    value += 20
                if "合併" in desc:
                    value -= 20
            else:
                if "合併" in report_type and "合併" in desc:
                    value += 10
                if ("個體" in report_type or "個別" in report_type) and (
                    "個體" in desc or "個別" in desc
                ):
                    value += 10
            if "財報" in desc or "財務報告" in desc:
                value += 5
            return value

        return max(files, key=score)

    @staticmethod
    def _extract_download_document_url(landing_html: str) -> str:
        match = re.search(r"href='([^']+\.(?:pdf|html|htm|txt))'", landing_html, re.I)
        if not match:
            return ""
        return urljoin(BASE_DOC, html.unescape(match.group(1)))

    def _extract_approval_text_from_pdf(self, pdf_bytes: bytes) -> str:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        title_patterns = (
            r"(通過財務報告之日期及程序.*?)(?:三、|參、|新發布及修訂準則)",
            r"(通過財報之日期及程序.*?)(?:三、|參、|新發布及修訂準則)",
        )

        for page in reader.pages[:40]:
            text = page.extract_text() or ""
            display = self._normalize_spaces(text)
            compact = self._normalize_search_text(text)

            for pattern in title_patterns:
                match = re.search(pattern, display)
                if match and self._extract_board_date(match.group(1)):
                    return self._normalize_spaces(match.group(1))

            compact_match = re.search(
                r"(通過財務(?:報告|報)之日期及程序.*?)(?:三、|參、|新發布及修訂準則)",
                compact,
            )
            if compact_match and self._extract_board_date(compact_match.group(1)):
                return compact_match.group(1)

            sentence_match = re.search(
                (
                    r"[^。]{0,60}\d{2,4}年\d{1,2}月\d{1,2}日"
                    r"[^。]{0,80}(?:董事會|核准|通過|發布)[^。]{0,40}。?"
                ),
                compact,
            )
            if sentence_match:
                return sentence_match.group(0)

        return ""

    def _extract_approval_text_from_html(self, html_text: str) -> str:
        page_text = self._normalize_spaces(BeautifulSoup(html_text, "html.parser").get_text(" ", strip=True))
        match = re.search(
            r"(通過財務(?:報告|報)之日期及程序.*?)(?:三、|參、|新發布及修訂準則)",
            page_text,
        )
        return self._normalize_spaces(match.group(1)) if match else ""

    def scrape_report(self, listing: ReportListing) -> ScrapeResult:
        if "file_name=" in listing.query_url.lower():
            return self.parse_inline_xbrl_report(listing)
        return self.parse_legacy_report(listing)

    def scrape_company(
        self,
        company_id: str,
        *,
        period_filter: set[str] | None = None,
        roc_year_from: int | None = None,
        roc_year_to: int | None = None,
        limit_per_company: int | None = None,
    ) -> list[ScrapeResult]:
        listings = self.fetch_report_listings(company_id)
        if period_filter:
            listings = [item for item in listings if item.period in period_filter]
        if roc_year_from is not None:
            listings = [item for item in listings if item.roc_year >= roc_year_from]
        if roc_year_to is not None:
            listings = [item for item in listings if item.roc_year <= roc_year_to]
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


def normalize_company_id(raw: object) -> str:
    if raw is None:
        return ""
    if isinstance(raw, int):
        return str(raw)
    if isinstance(raw, float):
        return str(int(raw))

    text = str(raw).strip()
    if not text:
        return ""
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]

    match = re.search(r"[0-9A-Za-z]+", text)
    return match.group(0) if match else ""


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
    preferred_columns = [
        index
        for index, header in enumerate(headers)
        if any(keyword in header for keyword in ("證券代碼", "公司代號", "股票代號", "代號"))
    ]
    column_index = preferred_columns[0] if preferred_columns else 0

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


def write_results_csv(results: list[ScrapeResult], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=CSV_FIELDNAMES)
        writer.writeheader()
        for result in results:
            writer.writerow(asdict(result))


def append_results_csv(results: list[ScrapeResult], output_path: Path) -> None:
    if not results:
        return

    output_path.parent.mkdir(parents=True, exist_ok=True)
    file_exists = output_path.exists()
    with output_path.open("a", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=CSV_FIELDNAMES)
        if not file_exists:
            writer.writeheader()
        for result in results:
            writer.writerow(asdict(result))


def load_completed_company_ids(output_path: Path) -> set[str]:
    if not output_path.exists():
        return set()

    completed: set[str] = set()
    with output_path.open("r", newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            company_id = normalize_company_id(row.get("company_id", ""))
            if company_id:
                completed.add(company_id)
    return completed


def build_argument_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="抓取 MOPS 財務報告中的『通過財務報告之日期及程序』與董事會通過日期。"
    )
    parser.add_argument(
        "--company-id",
        action="append",
        default=[],
        help="單一公司代號，可重複帶多次，例如 --company-id 2330 --company-id 2317",
    )
    parser.add_argument(
        "--company-file",
        type=Path,
        default=None,
        help="Excel 公司清單路徑，預設會在目前目錄自動尋找唯一的 .xlsx 檔",
    )
    parser.add_argument(
        "--sheet-name",
        default=None,
        help="Excel 工作表名稱，未指定時使用第一個工作表",
    )
    parser.add_argument(
        "--period",
        action="append",
        default=[],
        help="只抓指定年度季別，例如 --period 114Q4 --period 107Q4",
    )
    parser.add_argument(
        "--limit-per-company",
        type=int,
        default=None,
        help="每家公司最多抓幾筆報表，測試時可先限制筆數",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=0.4,
        help="每筆報表之間的等待秒數，預設 0.4",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("outputs") / "mops_board_approval.csv",
        help="輸出 CSV 路徑",
    )
    parser.add_argument(
        "--roc-year-from",
        type=int,
        default=None,
        help="Only include reports from this ROC year or later, for example 108",
    )
    parser.add_argument(
        "--roc-year-to",
        type=int,
        default=None,
        help="Only include reports up to this ROC year, for example 114",
    )
    parser.add_argument(
        "--no-resume",
        action="store_true",
        help="Ignore existing output progress and restart from the first company.",
    )
    return parser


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


def main() -> int:
    parser = build_argument_parser()
    args = parser.parse_args()

    company_ids = collect_company_ids(args)
    if not company_ids:
        parser.error("請至少提供 --company-id，或在目前目錄放一份唯一的 .xlsx 公司清單。")

    period_filter = {period.strip().upper() for period in args.period if period.strip()}
    roc_year_from = args.roc_year_from
    roc_year_to = args.roc_year_to
    scraper = MopsBoardApprovalScraper(delay_seconds=args.delay)

    completed_company_ids = set() if args.no_resume else load_completed_company_ids(args.output)
    pending_company_ids = [company_id for company_id in company_ids if company_id not in completed_company_ids]

    if completed_company_ids and not args.no_resume:
        print(
            f"Resuming from existing output: {len(completed_company_ids)} companies already done, {len(pending_company_ids)} remaining.",
            file=sys.stderr,
        )

    written_rows = 0
    for index, company_id in enumerate(pending_company_ids, start=1):
        print(f"[{index}/{len(pending_company_ids)}] Processing company {company_id} ...", file=sys.stderr)
        try:
            company_results = scraper.scrape_company(
                company_id,
                period_filter=period_filter or None,
                roc_year_from=roc_year_from,
                roc_year_to=roc_year_to,
                limit_per_company=args.limit_per_company,
            )
            append_results_csv(company_results, args.output)
            written_rows += len(company_results)
            print(
                f"Company {company_id} finished, added {len(company_results)} rows, total new rows {written_rows}.",
                file=sys.stderr,
            )
        except Exception as exc:  # noqa: BLE001
            print(f"Company {company_id} failed: {exc}", file=sys.stderr)

    print(f"Done. Added {written_rows} rows to {args.output}", file=sys.stderr)
    return 0

    all_results: list[ScrapeResult] = []
    for index, company_id in enumerate(company_ids, start=1):
        print(f"[{index}/{len(company_ids)}] 抓取公司 {company_id} ...", file=sys.stderr)
        all_results.extend(
            scraper.scrape_company(
                company_id,
                period_filter=period_filter or None,
                limit_per_company=args.limit_per_company,
            )
        )

    write_results_csv(all_results, args.output)
    print(f"完成，共輸出 {len(all_results)} 筆到 {args.output}", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
