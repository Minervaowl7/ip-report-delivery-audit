"""Deterministic structural consistency checker for IP analysis reports (.md and .docx)."""

from __future__ import annotations

import argparse
import calendar
from collections import defaultdict
from dataclasses import dataclass
import json
from pathlib import Path
import re
import sys
from typing import Callable
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
C = f"{{{C_NS}}}"

HEADING_RE = re.compile(r"^\s{0,3}#{1,6}\s+(.+?)(?:\s+#+)?\s*$")
SEPARATOR_CELL_RE = re.compile(r"^:?-{1,}:?$")
BOLD_WRAP_RE = re.compile(r"^(\*\*|__)(.+)\1$")
INT_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)$")
PERCENT_RE = re.compile(r"^\s*([+-]?\d+(?:\.\d+)?)\s*[%％]\s*$")
YEAR_RE = re.compile(r"^\s*(\d{4})\s*年?\s*$")
MD_LINE_LOC_RE = re.compile(r"^L(\d+)$")
CN_SECTION_HEADING_RE = re.compile(r"^(?:[一二三四五六七八九十]+、|第[一二三四五六七八九十\d]+[章节部分])")
CHART_CAPTION_RE = re.compile(
    r"^\s*(?:\*\*|__)?\s*(?:图\s*\d+(?:[.\-]\d+)*|Figure\s*\d+(?:[.\-]\d+)*)\b",
    re.IGNORECASE,
)
CHART_PART_RE = re.compile(r"^word/charts/chart(\d+)\.xml$", re.IGNORECASE)

DATE_WINDOW_RE = re.compile(
    r"(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})\s*[日号]?\s*"
    r"(?:至|~|～|—|–|-|到)\s*"
    r"(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})\s*[日号]?"
)
CUTOFF_DATE_RE = re.compile(
    r"(?:截至|截止(?:于|至|日(?:\*{0,2})\s*[：:]?)?)\s*(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})\s*[日号]?"
)
START_DATE_RE = re.compile(
    r"自\s*(\d{4})\s*[年\-/.]\s*(\d{1,2})\s*[月\-/.]\s*(\d{1,2})\s*[日号]?\s*起"
)

METHODOLOGY_HEADING_RE = re.compile(r"(?:口径|检索|统计方法|统计说明|编写说明|凡例|方法论|数据来源)")
SCOPE_LINE_CUE_RE = re.compile(r"(?:口径说明|统计口径|资料截止日|统计区间|数据检索)")
FOOTNOTE_LINE_RE = re.compile(r"^\s*[（(\*]*\s*注\s*[：:]")

ROUNDING_FOOTNOTE_RE = re.compile(r"(?:因四舍五入.{0,25}尾差|四舍五入.{0,25}100(?:\.0+)?[%％])")
ILLEGAL_YMD_RE = re.compile(
    r"(?<!\d)((?:19|20)\d{2})\s*([年/\-\.])\s*(\d{1,2})\s*(?:月|\2)\s*(\d{1,2})(?:\s*[日号])?(?!\d)"
)
ILLEGAL_CN_MD_RE = re.compile(r"(?<!\d)(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]")
ILLEGAL_SLASH_MD_RE = re.compile(r"(?<![\d/.\-])(?:0?2/(?:30|31)|(?:0?[469]|11)/31)(?![\d/])")
INTERNAL_ETL_RE = re.compile(
    r"(?:原[“\"「][^”\"」\n]{1,30}[”\"」][^。\n]{0,25}经核实|已拆分列示|"
    r"(?:台账|记录|登记|明细|不实|重复|注销|未迁出|清洗|核实)[^。\n]{0,25}予以剔除|"
    r"台账清洗|原始记录[^。\n]{0,20}剔除)"
)
YEAR_COL_HEADER_RE = re.compile(r"(?:年度|年份|申请年|公开年|受理年|备案年|迁出年|类别)")

TOTAL_ROW_LABELS = frozenset({"合计", "总计"})
BLANK_CELLS = frozenset({"", "-", "—", "–"})
NON_SUMMABLE_HEADER_KEYWORDS = ("占比", "比例", "率", "同比", "环比", "均值", "中位", "周期")
PCT_HEADER_KEYWORDS = ("占比", "比例")
SEVERITY_ORDER = {"high": 0, "medium": 1, "low": 2, "info": 3}

GENERIC_COL0_HEADERS = frozenset(
    {
        "年度",
        "年份",
        "序号",
        "项目",
        "指标",
        "阶段",
        "维度",
        "类别",
        "类型",
        "分类",
        "事项",
        "名称",
        "对象",
        "内容",
        "条目",
        "模块",
        "方向",
        "技术分支",
        "分支",
    }
)

RAW_DB_HEADERS = frozenset({"标签"})
RAW_NULL_ROW_LABELS = frozenset({"（空）", "(空)", "None", "NaN"})
DELETED_WRAPPER_TAGS = frozenset({f"{W}del", f"{W}moveFrom"})


@dataclass(frozen=True)
class DateWindow:
    line_index: int
    heading: str
    kind: str
    start: tuple[int, int, int] | None
    end: tuple[int, int, int] | None
    raw: str

    def to_dict(self) -> dict[str, object]:
        return {
            "line_index": self.line_index,
            "heading": self.heading,
            "kind": self.kind,
            "start": list(self.start) if self.start else None,
            "end": list(self.end) if self.end else None,
            "raw": self.raw,
        }


@dataclass(frozen=True)
class ParsedTable:
    location: str
    heading: str
    headers: tuple[str, ...]
    rows: tuple[tuple[str, ...], ...]
    total_row_index: int | None
    is_distribution: bool
    line_start: int = 0
    line_end: int = 0
    is_chart_table: bool = False


@dataclass(frozen=True)
class ExtractedDocument:
    source: str
    lines: tuple[str, ...]
    tables: tuple[ParsedTable, ...]
    line_headings: tuple[str, ...] = ()
    date_windows: tuple[DateWindow, ...] = ()
    docx_chart_series: tuple[int, ...] = ()
    docx_media_image_count: int = 0
    docx_layout_table_count: int = 0
    prose_chars: int = 0
    table_cell_chars: int = 0


@dataclass(frozen=True, order=True)
class AuditFinding:
    rule: str
    severity: str
    location: str
    detail: str

    def format(self) -> str:
        return f"FINDING [{self.severity}] {self.location} ({self.rule}): {self.detail}"

    def to_dict(self) -> dict[str, str]:
        return {
            "rule": self.rule,
            "severity": self.severity,
            "location": self.location,
            "detail": self.detail,
        }


RuleFn = Callable[[ExtractedDocument], list[AuditFinding]]


def clip_text(text: str, limit: int = 60) -> str:
    compact = re.sub(r"\s+", " ", text).strip()
    if len(compact) <= limit:
        return compact
    return compact[: max(1, limit - 3)] + "..."


def _is_valid_ymd(y: int, m: int, d: int) -> bool:
    if not (1900 <= y <= 2100 and 1 <= m <= 12):
        return False
    return 1 <= d <= calendar.monthrange(y, m)[1]


def extract_date_windows(lines: tuple[str, ...], line_headings: tuple[str, ...]) -> tuple[DateWindow, ...]:
    windows: list[DateWindow] = []
    seen: set[tuple[int, str, tuple[int, int, int] | None, tuple[int, int, int] | None]] = set()
    for idx, line in enumerate(lines, 1):
        heading = line_headings[idx - 1] if idx - 1 < len(line_headings) else ""
        matched_spans: list[tuple[int, int]] = []
        for match in DATE_WINDOW_RE.finditer(line):
            y1, m1, d1, y2, m2, d2 = (int(group) for group in match.groups())
            if _is_valid_ymd(y1, m1, d1) and _is_valid_ymd(y2, m2, d2) and (y1, m1, d1) <= (y2, m2, d2):
                matched_spans.append(match.span())
                key = (idx, "range", (y1, m1, d1), (y2, m2, d2))
                if key not in seen:
                    seen.add(key)
                    windows.append(DateWindow(idx, heading, "range", (y1, m1, d1), (y2, m2, d2), clip_text(match.group(0), 50)))

        def overlaps_range(span: tuple[int, int]) -> bool:
            return any(not (span[1] <= s or span[0] >= e) for s, e in matched_spans)

        for match in CUTOFF_DATE_RE.finditer(line):
            if overlaps_range(match.span()):
                continue
            y, m, d = (int(group) for group in match.groups())
            if _is_valid_ymd(y, m, d):
                key = (idx, "cutoff", None, (y, m, d))
                if key not in seen:
                    seen.add(key)
                    windows.append(DateWindow(idx, heading, "cutoff", None, (y, m, d), clip_text(match.group(0), 50)))

        for match in START_DATE_RE.finditer(line):
            if overlaps_range(match.span()):
                continue
            y, m, d = (int(group) for group in match.groups())
            if _is_valid_ymd(y, m, d):
                key = (idx, "start", (y, m, d), None)
                if key not in seen:
                    seen.add(key)
                    windows.append(DateWindow(idx, heading, "start", (y, m, d), None, clip_text(match.group(0), 50)))

    return tuple(windows)


def build_parsed_table(
    location: str,
    heading: str,
    headers: tuple[str, ...],
    rows: tuple[tuple[str, ...], ...],
    *,
    line_start: int = 0,
    line_end: int = 0,
    is_chart_table: bool = False,
) -> ParsedTable:
    total_row_index: int | None = None
    for idx, row in enumerate(rows):
        if row and re.sub(r"\s+", "", row[0]) in TOTAL_ROW_LABELS:
            total_row_index = idx
    is_distribution = total_row_index is not None or any(
        any(kw in header for kw in PCT_HEADER_KEYWORDS) for header in headers
    )
    return ParsedTable(
        location=location,
        heading=heading,
        headers=headers,
        rows=rows,
        total_row_index=total_row_index,
        is_distribution=is_distribution,
        line_start=line_start,
        line_end=line_end,
        is_chart_table=is_chart_table,
    )


def clean_md_cell(raw: str) -> str:
    text = raw.replace(r"\|", "|").strip()
    match = BOLD_WRAP_RE.match(text)
    return match.group(2).strip() if match else text


def split_md_pipe_row(line: str) -> tuple[str, ...] | None:
    stripped = line.strip()
    if "|" not in stripped:
        return None
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|") and not stripped.endswith(r"\|"):
        stripped = stripped[:-1]
    cells = tuple(clean_md_cell(part) for part in re.split(r"(?<!\\)\|", stripped))
    return cells if len(cells) >= 2 else None


def is_md_separator_row(line: str) -> bool:
    cells = split_md_pipe_row(line)
    if cells is None:
        return False
    return all(bool(SEPARATOR_CELL_RE.match(cell)) for cell in cells)


def _find_preceding_caption(raw_lines: tuple[str, ...], table_idx: int) -> str:
    for back in range(table_idx - 1, max(-1, table_idx - 4), -1):
        cand = raw_lines[back].strip()
        if cand:
            return cand
    return ""


def extract_markdown(source: str, text: str) -> ExtractedDocument:
    raw_lines = tuple(text.splitlines())
    line_headings: list[str] = [""] * len(raw_lines)
    tables: list[ParsedTable] = []
    table_line_indices: set[int] = set()
    heading = ""
    i = 0
    total_lines = len(raw_lines)

    while i < total_lines:
        line = raw_lines[i]
        heading_match = HEADING_RE.match(line)
        if heading_match:
            heading = heading_match.group(1).strip()
            line_headings[i] = heading
            i += 1
            continue

        line_headings[i] = heading
        if i + 1 < total_lines and is_md_separator_row(raw_lines[i + 1]):
            headers = split_md_pipe_row(line)
            if headers is not None:
                location = f"L{i + 1}"
                is_chart = bool(CHART_CAPTION_RE.match(_find_preceding_caption(raw_lines, i)))
                rows: list[tuple[str, ...]] = []
                line_headings[i + 1] = heading
                table_line_indices.add(i)
                table_line_indices.add(i + 1)
                j = i + 2
                while j < total_lines:
                    candidate = raw_lines[j]
                    if not candidate.strip() or HEADING_RE.match(candidate):
                        break
                    parsed_row = split_md_pipe_row(candidate)
                    if parsed_row is None:
                        break
                    line_headings[j] = heading
                    table_line_indices.add(j)
                    rows.append(parsed_row)
                    j += 1
                tables.append(
                    build_parsed_table(
                        location,
                        heading,
                        headers,
                        tuple(rows),
                        line_start=i + 1,
                        line_end=j,
                        is_chart_table=is_chart,
                    )
                )
                i = j
                continue

        i += 1

    prose_chars = sum(
        len("".join(line.split()))
        for idx, line in enumerate(raw_lines)
        if idx not in table_line_indices
    )
    table_cell_chars = sum(
        len("".join(cell.split()))
        for tbl in tables
        for row in (tbl.headers, *tbl.rows)
        for cell in row
    )
    headings_tuple = tuple(line_headings)
    windows = extract_date_windows(raw_lines, headings_tuple)
    return ExtractedDocument(
        source=source,
        lines=raw_lines,
        tables=tuple(tables),
        line_headings=headings_tuple,
        date_windows=windows,
        prose_chars=prose_chars,
        table_cell_chars=table_cell_chars,
    )


def extract_paragraph_text(paragraph: ET.Element) -> str:
    parts: list[str] = []

    def walk(node: ET.Element) -> None:
        if node.tag in DELETED_WRAPPER_TAGS:
            return
        if node.tag == f"{W}t":
            if node.text:
                parts.append(node.text)
            return
        if node.tag == f"{W}tab":
            parts.append(" ")
            return
        if node.tag == f"{W}br":
            parts.append("\n")
            return
        for child in node:
            walk(child)

    walk(paragraph)
    return "".join(parts).strip()


def is_docx_heading(paragraph: ET.Element, text: str) -> bool:
    if not text:
        return False
    p_pr = paragraph.find(f"{W}pPr")
    if p_pr is not None:
        style_el = p_pr.find(f"{W}pStyle")
        if style_el is not None:
            val = (style_el.get(f"{W}val") or style_el.get("val") or "").strip().lower()
            if val.startswith(("heading", "title", "subtitle")) or "标题" in val or val in {"1", "2", "3", "4", "5", "6"}:
                return True
        outline_el = p_pr.find(f"{W}outlineLvl")
        if outline_el is not None:
            raw_lvl = (outline_el.get(f"{W}val") or outline_el.get("val") or "").strip()
            if raw_lvl.isdigit() and int(raw_lvl) < 9:
                return True
    return len(text) <= 40 and bool(CN_SECTION_HEADING_RE.match(text))


def iter_docx_body_blocks(container: ET.Element) -> list[ET.Element]:
    blocks: list[ET.Element] = []
    for child in container:
        if child.tag in (f"{W}p", f"{W}tbl"):
            blocks.append(child)
        elif child.tag == f"{W}sdt":
            sdt_content = child.find(f"{W}sdtContent")
            if sdt_content is not None:
                blocks.extend(iter_docx_body_blocks(sdt_content))
    return blocks


def extract_docx_cell_text(cell: ET.Element) -> str:
    para_texts = [
        text
        for para in cell.findall(f"{W}p")
        if (text := extract_paragraph_text(para))
    ]
    return " ".join(para_texts).strip()


COVER_KV_KEYS = frozenset({
    "委托单位",
    "委托方",
    "委托人",
    "编制单位",
    "受托方",
    "受托单位",
    "报告日期",
    "提交日期",
    "项目名称",
    "项目编号",
    "报告编号",
    "技术领域",
    "资料截止日",
    "截止日期",
    "检索截止日",
    "分析对象",
    "服务类型",
    "目标法域",
    "完成日期",
    "咨询机构",
    "查新机构",
})
MEDIA_IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".emf", ".wmf", ".svg")


def _is_docx_cover_metadata_table(raw_rows: list[tuple[str, ...]], current_heading: str, para_offset: int) -> bool:
    if not raw_rows or len(raw_rows) > 12:
        return False
    if max(len(r) for r in raw_rows) != 2:
        return False
    if current_heading and para_offset > 20:
        return False
    if any(r and re.sub(r"\s+", "", r[0]) in TOTAL_ROW_LABELS for r in raw_rows):
        return False
    col0_keys = [re.sub(r"[\s：:]+", "", r[0]) for r in raw_rows if r and r[0].strip()]
    hits = sum(1 for k in col0_keys if any(ck in k for ck in COVER_KV_KEYS))
    return hits >= 2


def extract_docx(path: Path) -> ExtractedDocument:
    chart_series: list[int] = []
    with ZipFile(path) as package:
        names = package.namelist()
        if "word/document.xml" not in names:
            raise ValueError("Missing word/document.xml in DOCX package.")
        root = ET.fromstring(package.read("word/document.xml"))
        media_image_count = sum(
            1
            for n in names
            if n.lower().startswith("word/media/") and n.lower().endswith(MEDIA_IMAGE_EXTS)
        )
        chart_parts = sorted(
            (n for n in names if CHART_PART_RE.match(n)),
            key=lambda n: int(CHART_PART_RE.match(n).group(1)),
        )
        for chart_part in chart_parts:
            try:
                croot = ET.fromstring(package.read(chart_part))
                chart_series.append(len(croot.findall(f".//{C}ser")))
            except ET.ParseError:
                chart_series.append(0)

    body = root.find(f"{W}body")
    if body is None:
        raise ValueError("Missing w:body in word/document.xml.")

    lines: list[str] = []
    line_headings: list[str] = []
    tables: list[ParsedTable] = []
    heading = ""
    table_index = 0
    layout_tables = 0
    prose_chars = 0
    table_cell_chars = 0

    for block in iter_docx_body_blocks(body):
        if block.tag == f"{W}p":
            text = extract_paragraph_text(block)
            if is_docx_heading(block, text):
                heading = text
            lines.append(text)
            line_headings.append(heading)
            prose_chars += len("".join(text.split()))
        elif block.tag == f"{W}tbl":
            raw_rows = [
                tuple(extract_docx_cell_text(tc) for tc in tr.findall(f"{W}tc"))
                for tr in block.findall(f"{W}tr")
            ]
            for row in raw_rows:
                for cell in row:
                    table_cell_chars += len("".join(cell.split()))
            if not raw_rows:
                continue
            max_cols = max((len(r) for r in raw_rows), default=0)
            if max_cols <= 1 or _is_docx_cover_metadata_table(raw_rows, heading, len(lines)):
                layout_tables += 1
                continue
            table_index += 1
            anchor_line = len(lines)
            tables.append(
                build_parsed_table(
                    f"table#{table_index}",
                    heading,
                    raw_rows[0],
                    tuple(raw_rows[1:]),
                    line_start=anchor_line,
                    line_end=anchor_line,
                )
            )

    lines_tuple = tuple(lines)
    headings_tuple = tuple(line_headings)
    windows = extract_date_windows(lines_tuple, headings_tuple)
    return ExtractedDocument(
        source=str(path),
        lines=lines_tuple,
        tables=tuple(tables),
        line_headings=headings_tuple,
        date_windows=windows,
        docx_chart_series=tuple(chart_series),
        docx_media_image_count=media_image_count,
        docx_layout_table_count=layout_tables,
        prose_chars=prose_chars,
        table_cell_chars=table_cell_chars,
    )


def extract_document(path: Path) -> ExtractedDocument:
    if not path.is_file():
        raise ValueError(f"File not found: {path}")
    suffix = path.suffix.lower()
    if suffix == ".md":
        return extract_markdown(str(path), path.read_text(encoding="utf-8-sig"))
    if suffix == ".docx":
        return extract_docx(path)
    raise ValueError(f"Unsupported file type: {suffix or '(no extension)'} (expected .md or .docx).")


def parse_int(cell: str) -> int | None:
    stripped = cell.strip()
    if not INT_RE.match(stripped):
        return None
    return int(stripped.replace(",", ""))


def parse_percent(cell: str) -> tuple[float, int] | None:
    match = PERCENT_RE.match(cell)
    if not match:
        return None
    num_str = match.group(1)
    decimals = len(num_str.split(".")[1]) if "." in num_str else 0
    return float(num_str), decimals


def check_count_sums(doc: ExtractedDocument) -> list[AuditFinding]:
    findings: list[AuditFinding] = []
    for table in doc.tables:
        if table.total_row_index is None:
            continue
        total_row = table.rows[table.total_row_index]
        data_rows = [row for idx, row in enumerate(table.rows) if idx != table.total_row_index]
        if not data_rows:
            continue

        for col_idx in range(1, len(table.headers)):
            header = table.headers[col_idx]
            if any(kw in header for kw in NON_SUMMABLE_HEADER_KEYWORDS):
                continue
            if col_idx >= len(total_row):
                continue
            total_val = parse_int(total_row[col_idx])
            if total_val is None:
                continue

            values: list[int] = []
            all_int = True
            for row in data_rows:
                if col_idx >= len(row):
                    continue
                cell = row[col_idx].strip()
                if cell in BLANK_CELLS:
                    continue
                parsed = parse_int(cell)
                if parsed is None:
                    all_int = False
                    break
                values.append(parsed)

            if all_int and values:
                actual = sum(values)
                if actual != total_val:
                    findings.append(
                        AuditFinding(
                            rule="count-sum-mismatch",
                            severity="high",
                            location=table.location,
                            detail=(
                                f"列“{header}”分项之和为 {actual:,}，"
                                f"与“{total_row[0]}”行 {total_val:,} 不一致（差值 {actual - total_val:+,}）"
                            ),
                        )
                    )
    return findings


def check_percentage_sums(doc: ExtractedDocument) -> list[AuditFinding]:
    findings: list[AuditFinding] = []
    for table in doc.tables:
        if table.total_row_index is None:
            continue
        total_row = table.rows[table.total_row_index]
        data_rows = [row for idx, row in enumerate(table.rows) if idx != table.total_row_index]
        if not data_rows:
            continue

        for col_idx in range(1, len(table.headers)):
            header = table.headers[col_idx]
            if not any(kw in header for kw in PCT_HEADER_KEYWORDS):
                continue
            if col_idx >= len(total_row):
                continue
            parsed_total = parse_percent(total_row[col_idx])
            if parsed_total is None or abs(parsed_total[0] - 100.0) > 0.01:
                continue

            pcts: list[float] = []
            decs: list[int] = []
            all_pct = True
            for row in data_rows:
                if col_idx >= len(row):
                    continue
                cell = row[col_idx].strip()
                if cell in BLANK_CELLS:
                    continue
                parsed = parse_percent(cell)
                if parsed is None:
                    all_pct = False
                    break
                pcts.append(parsed[0])
                decs.append(parsed[1])

            if all_pct and pcts:
                d = max(1, max(decs))
                tol = 0.5 * (10**-d) * len(pcts) + 1e-6
                actual_sum = sum(pcts)
                if abs(actual_sum - 100.0) > tol:
                    findings.append(
                        AuditFinding(
                            rule="pct-sum-exceeds-rounding-tol",
                            severity="high",
                            location=table.location,
                            detail=(
                                f"列“{header}”分项占比之和为 {actual_sum:.{d}f}%，"
                                f"偏离 100.0% 达 {abs(actual_sum - 100.0):.{d}f} 个百分点，"
                                f"超出 {len(pcts)} 行 {d} 位小数舍入容差 ±{tol:.{d + 1}f}%"
                            ),
                        )
                    )
    return findings


def check_duplicate_distribution_tables(doc: ExtractedDocument) -> list[AuditFinding]:
    grouped: dict[str, list[tuple[ParsedTable, set[str]]]] = {}
    for table in doc.tables:
        if not table.is_distribution or not table.headers:
            continue
        col0 = table.headers[0].strip()
        if not col0 or col0 in GENERIC_COL0_HEADERS:
            continue
        labels = {
            row[0].strip()
            for idx, row in enumerate(table.rows)
            if idx != table.total_row_index and row and row[0].strip()
        }
        if labels:
            grouped.setdefault(col0, []).append((table, labels))

    findings: list[AuditFinding] = []
    for col0, entries in grouped.items():
        if len(entries) < 2:
            continue
        for j in range(1, len(entries)):
            tb, labels_b = entries[j]
            for i in range(j):
                ta, labels_a = entries[i]
                denom = max(1, min(len(labels_a), len(labels_b)))
                overlap = len(labels_a & labels_b) / denom
                if overlap < 0.5:
                    findings.append(
                        AuditFinding(
                            rule="duplicate-table-scope-conflict",
                            severity="medium",
                            location=tb.location,
                            detail=(
                                f"首列表头“{col0}”与 {ta.location} 处分布表重名，"
                                f"但行标签重合度仅 {overlap:.0%}（{len(labels_a & labels_b)}/{denom}），"
                                "疑似混用不同统计口径"
                            ),
                        )
                    )
                    break
    return findings


def _candidate_windows_for_table(doc: ExtractedDocument, table: ParsedTable) -> list[DateWindow]:
    if not doc.date_windows:
        return []
    local = [
        w
        for w in doc.date_windows
        if (table.line_start > 0 and table.line_start - 15 <= w.line_index <= table.line_end + 5)
        or (table.heading and w.heading == table.heading)
    ]
    global_scope = [
        w
        for w in doc.date_windows
        if w not in local
        and (
            w.line_index <= 25
            or METHODOLOGY_HEADING_RE.search(w.heading)
            or any(kw in w.heading for kw in ("摘要", "概况", "背景", "总览"))
        )
    ]
    remainder = [w for w in doc.date_windows if w not in local and w not in global_scope]
    return [*local, *global_scope, *remainder]


def _resolve_yoy_base_col(table: ParsedTable, yoy_col: int) -> int | None:
    yoy_hdr = table.headers[yoy_col]
    stem = re.sub(r"[（(][^）)]*[）)]", "", yoy_hdr)
    stem = re.sub(r"(?:同比|增长率|增速|增幅|变化率|变化|增减)", "", stem).strip()
    candidates: list[int] = []
    for ci in range(1, yoy_col):
        h = table.headers[ci]
        if any(kw in h for kw in NON_SUMMABLE_HEADER_KEYWORDS):
            continue
        int_hits = sum(
            1
            for idx, r in enumerate(table.rows)
            if idx != table.total_row_index and ci < len(r) and parse_int(r[ci]) is not None
        )
        if int_hits >= 2:
            candidates.append(ci)
    if not candidates:
        return None
    if stem:
        for ci in reversed(candidates):
            h_clean = re.sub(r"[（(][^）)]*[）)]", "", table.headers[ci]).strip()
            if stem == h_clean or stem in h_clean or h_clean in stem:
                return ci
    return candidates[-1]


def check_partial_year_yoy(doc: ExtractedDocument) -> list[AuditFinding]:
    if not doc.date_windows:
        return []

    findings: list[AuditFinding] = []
    for table in doc.tables:
        if len(table.headers) < 3:
            continue
        col0 = table.headers[0]
        if "年度" not in col0 and "年份" not in col0:
            continue
        yoy_cols = [idx for idx in range(2, len(table.headers)) if "同比" in table.headers[idx]]
        if not yoy_cols:
            continue

        for yoy_col in yoy_cols:
            yoy_header = table.headers[yoy_col]
            base_col = _resolve_yoy_base_col(table, yoy_col)
            if base_col is None:
                continue

            year_rows: dict[int, tuple[int, float | None]] = {}
            for idx, row in enumerate(table.rows):
                if idx == table.total_row_index or len(row) <= max(yoy_col, base_col):
                    continue
                year_match = YEAR_RE.match(row[0])
                if not year_match:
                    continue
                count = parse_int(row[base_col])
                if count is None or count <= 0:
                    continue
                yoy_parsed = parse_percent(row[yoy_col])
                year_rows[int(year_match.group(1))] = (count, yoy_parsed[0] if yoy_parsed else None)

            if not year_rows:
                continue

            checked_end_years: set[int] = set()
            checked_start_years: set[int] = set()
            for window in _candidate_windows_for_table(doc, table):
                if window.end is not None:
                    y2, m2, d2 = window.end
                    if y2 not in checked_end_years and y2 in year_rows and (y2 - 1) in year_rows:
                        checked_end_years.add(y2)
                        if (m2, d2) != (12, 31):
                            c_y2, reported = year_rows[y2]
                            c_prev, _ = year_rows[y2 - 1]
                            if reported is not None:
                                naive = (c_y2 - c_prev) / c_prev * 100.0
                                if abs(reported - naive) <= 0.1:
                                    findings.append(
                                        AuditFinding(
                                            rule="partial-year-yoy-vs-full-year",
                                            severity="high",
                                            location=table.location,
                                            detail=(
                                                f"{y2} 年截至 {m2} 月 {d2} 日（非完整自然年），“{yoy_header}”为 {reported:+.1f}%，"
                                                f"与基数列“{table.headers[base_col]}”不完整数据（{c_y2:,}）直接对比 {y2 - 1} 年全年（{c_prev:,}）算得的 {naive:+.1f}% 吻合"
                                            ),
                                        )
                                    )

                if window.start is not None:
                    y1, m1, d1 = window.start
                    if y1 not in checked_start_years and y1 in year_rows and (y1 + 1) in year_rows:
                        checked_start_years.add(y1)
                        if (m1, d1) != (1, 1):
                            c_y1, _ = year_rows[y1]
                            c_next, reported = year_rows[y1 + 1]
                            if reported is not None:
                                naive = (c_next - c_y1) / c_y1 * 100.0
                                if abs(reported - naive) <= 0.1:
                                    findings.append(
                                        AuditFinding(
                                            rule="partial-year-yoy-vs-full-year",
                                            severity="high",
                                            location=table.location,
                                            detail=(
                                                f"{y1} 年自 {m1} 月 {d1} 日起算（非完整自然年），{y1 + 1} 年“{yoy_header}”为 {reported:+.1f}%，"
                                                f"与基数列“{table.headers[base_col]}”直接对比 {y1} 年不完整基数（{c_y1:,}）算得的 {naive:+.1f}% 吻合"
                                            ),
                                        )
                                    )
    return findings


def _has_defined_formal_application_term(doc: ExtractedDocument) -> bool:
    for idx, line in enumerate(doc.lines, 1):
        heading = doc.line_headings[idx - 1] if idx - 1 < len(doc.line_headings) else ""
        if "正式申请" in line:
            if idx <= 25 or METHODOLOGY_HEADING_RE.search(heading) or SCOPE_LINE_CUE_RE.search(line) or "“正式申请”" in line:
                return True
    return False


def check_defined_term_variants(doc: ExtractedDocument) -> list[AuditFinding]:
    if not _has_defined_formal_application_term(doc):
        return []

    is_docx = doc.source.lower().endswith(".docx")
    md_table_lines: set[int] = set()
    if not is_docx:
        for table in doc.tables:
            if table.line_start > 0 and table.line_end >= table.line_start:
                md_table_lines.update(range(table.line_start, table.line_end + 1))

    findings: list[AuditFinding] = []
    for idx, line in enumerate(doc.lines, 1):
        if not is_docx and idx in md_table_lines and split_md_pipe_row(line) is not None:
            continue
        if "正式审查" in line:
            loc = f"p#{idx}" if is_docx else f"L{idx}"
            findings.append(
                AuditFinding(
                    rule="defined-term-variant-leak",
                    severity="medium",
                    location=loc,
                    detail="口径已界定“正式申请”，此处混用非规范变体“正式审查”",
                )
            )

    for table in doc.tables:
        md_match = None if is_docx else MD_LINE_LOC_RE.match(table.location)
        for header in table.headers:
            if "正式审查" in header:
                findings.append(
                    AuditFinding(
                        rule="defined-term-variant-leak",
                        severity="medium",
                        location=table.location,
                        detail=f"口径已界定“正式申请”，表头“{header}”混用非规范变体“正式审查”",
                    )
                )
        for r_idx, row in enumerate(table.rows):
            for cell in row:
                if "正式审查" in cell:
                    loc = f"L{int(md_match.group(1)) + 2 + r_idx}" if md_match else table.location
                    findings.append(
                        AuditFinding(
                            rule="defined-term-variant-leak",
                            severity="medium",
                            location=loc,
                            detail=f"口径已界定“正式申请”，表格单元格“{cell}”混用非规范变体“正式审查”",
                        )
                    )

    return findings


def check_raw_db_labels(doc: ExtractedDocument) -> list[AuditFinding]:
    findings: list[AuditFinding] = []
    for table in doc.tables:
        for header in table.headers:
            clean_header = header.strip()
            if clean_header in RAW_DB_HEADERS:
                findings.append(
                    AuditFinding(
                        rule="raw-db-header-leak",
                        severity="low",
                        location=table.location,
                        detail=f"表头沿用原始数据库字段名“{clean_header}”，建议改为业务分类名称",
                    )
                )
        for row in table.rows:
            if row and row[0].strip() in RAW_NULL_ROW_LABELS:
                label = row[0].strip()
                findings.append(
                    AuditFinding(
                        rule="raw-null-row-label",
                        severity="low",
                        location=table.location,
                        detail=f"表格首列残留未清洗空值占位符“{label}”",
                    )
                )
    return findings


def check_redundant_rounding_footnotes(doc: ExtractedDocument) -> list[AuditFinding]:
    is_docx = doc.source.lower().endswith(".docx")
    table_ends = [t.line_end for t in doc.tables if t.line_end > 0]
    findings: list[AuditFinding] = []
    for idx, line in enumerate(doc.lines, 1):
        if not ROUNDING_FOOTNOTE_RE.search(line):
            continue
        heading = doc.line_headings[idx - 1] if idx - 1 < len(doc.line_headings) else ""
        if METHODOLOGY_HEADING_RE.search(heading):
            continue
        near_table = any(0 <= idx - end <= 3 for end in table_ends)
        if not (FOOTNOTE_LINE_RE.match(line) or near_table):
            continue
        loc = f"p#{idx}" if is_docx else f"L{idx}"
        findings.append(
            AuditFinding(
                rule="redundant-rounding-footnote",
                severity="low",
                location=loc,
                detail=f"逐表冗余舍入尾差注记：{clip_text(line, 50)}",
            )
        )
    return findings


def _find_illegal_dates_in_text(text: str) -> list[str]:
    hits: list[str] = []
    matched_spans: list[tuple[int, int]] = []
    for match in ILLEGAL_YMD_RE.finditer(text):
        y, sep, m, d = int(match.group(1)), match.group(2), int(match.group(3)), int(match.group(4))
        if sep == "." and (m > 12 or d > 31):
            continue
        if 1 <= m <= 12:
            max_day = calendar.monthrange(y, m)[1]
            if d < 1 or d > max_day:
                hits.append(match.group(0))
                matched_spans.append(match.span())

    def covered(span: tuple[int, int]) -> bool:
        return any(s <= span[0] and span[1] <= e for s, e in matched_spans)

    for match in ILLEGAL_CN_MD_RE.finditer(text):
        if covered(match.span()):
            continue
        m, d = int(match.group(1)), int(match.group(2))
        if 1 <= m <= 12:
            max_day = 29 if m == 2 else (30 if m in {4, 6, 9, 11} else 31)
            if d < 1 or d > max_day:
                hits.append(match.group(0))

    for match in ILLEGAL_SLASH_MD_RE.finditer(text):
        if covered(match.span()):
            continue
        hits.append(match.group(0))

    return hits


def check_illegal_calendar_dates(doc: ExtractedDocument) -> list[AuditFinding]:
    is_docx = doc.source.lower().endswith(".docx")
    findings: list[AuditFinding] = []
    for idx, line in enumerate(doc.lines, 1):
        for literal in _find_illegal_dates_in_text(line):
            loc = f"p#{idx}" if is_docx else f"L{idx}"
            findings.append(
                AuditFinding(
                    rule="illegal-calendar-date",
                    severity="high",
                    location=loc,
                    detail=f"非法日历日期“{literal}”（{clip_text(line, 40)}）",
                )
            )
    if is_docx:
        for table in doc.tables:
            for row in (table.headers, *table.rows):
                for cell in row:
                    for literal in _find_illegal_dates_in_text(cell):
                        findings.append(
                            AuditFinding(
                                rule="illegal-calendar-date",
                                severity="high",
                                location=table.location,
                                detail=f"表格单元格含非法日历日期“{literal}”",
                            )
                        )
    return findings


def check_internal_etl_leakage(doc: ExtractedDocument) -> list[AuditFinding]:
    is_docx = doc.source.lower().endswith(".docx")
    findings: list[AuditFinding] = []
    for idx, line in enumerate(doc.lines, 1):
        match = INTERNAL_ETL_RE.search(line)
        if not match:
            continue
        loc = f"p#{idx}" if is_docx else f"L{idx}"
        findings.append(
            AuditFinding(
                rule="internal-etl-leakage",
                severity="medium",
                location=loc,
                detail=f"疑似内部修订/清洗日志外泄（“{clip_text(match.group(0), 28)}”）",
            )
        )
    return findings


def check_table_year_gaps(doc: ExtractedDocument) -> list[AuditFinding]:
    findings: list[AuditFinding] = []
    for table in doc.tables:
        if not table.headers or not YEAR_COL_HEADER_RE.search(table.headers[0]):
            continue
        data_rows = [row for idx, row in enumerate(table.rows) if idx != table.total_row_index and row]
        if len(data_rows) < 3:
            continue
        years: list[int] = []
        for row in data_rows:
            match = YEAR_RE.match(row[0])
            if match:
                y = int(match.group(1))
                if 1900 <= y <= 2100:
                    years.append(y)
        if len(years) < 3 or len(years) < 0.8 * len(data_rows):
            continue
        if len(set(years)) != len(years):
            continue
        if not (all(a < b for a, b in zip(years, years[1:])) or all(a > b for a, b in zip(years, years[1:]))):
            continue
        min_y, max_y = min(years), max(years)
        if (max_y - min_y + 1) < 5:
            continue
        year_set = set(years)
        missing = [y for y in range(min_y, max_y + 1) if y not in year_set]
        if missing:
            missing_str = ", ".join(str(y) for y in missing[:6])
            if len(missing) > 6:
                missing_str += f" (+{len(missing) - 6})"
            findings.append(
                AuditFinding(
                    rule="table-year-gap",
                    severity="info",
                    location=table.location,
                    detail=f"年份列跨度 {min_y}—{max_y}（{len(years)} 行），缺中间年份：{missing_str}",
                )
            )
    return findings


def _norm_header_fp(headers: tuple[str, ...]) -> tuple[str, ...]:
    return tuple(re.sub(r"[\s*`_（）()：:]+", "", h).lower() for h in headers)


def _norm_cell_cmp(cell: str) -> str:
    s = re.sub(r"\s+", "", cell).replace("％", "%").replace("，", ",").replace("—", "-").replace("–", "-")
    return re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", s)


def _header_jaccard(a: tuple[str, ...], b: tuple[str, ...]) -> float:
    sa, sb = set(a), set(b)
    if not sa and not sb:
        return 1.0
    if not sa or not sb:
        return 0.0
    return len(sa & sb) / len(sa | sb)


def _align_tables_by_header(
    md_tables: list[ParsedTable], docx_tables: list[ParsedTable]
) -> list[tuple[ParsedTable, ParsedTable]]:
    used_docx: set[int] = set()
    aligned: list[tuple[ParsedTable, ParsedTable]] = []
    md_fps = [_norm_header_fp(t.headers) for t in md_tables]
    dx_fps = [_norm_header_fp(t.headers) for t in docx_tables]

    unmatched_md: list[int] = []
    for mi, mfp in enumerate(md_fps):
        found = next((di for di, dfp in enumerate(dx_fps) if di not in used_docx and dfp == mfp), None)
        if found is not None:
            used_docx.add(found)
            aligned.append((md_tables[mi], docx_tables[found]))
        else:
            unmatched_md.append(mi)

    still_unmatched_md: list[int] = []
    for mi in unmatched_md:
        best_di, best_score = None, 0.0
        for di, dfp in enumerate(dx_fps):
            if di in used_docx:
                continue
            sc = _header_jaccard(md_fps[mi], dfp)
            if sc >= 0.65 and sc > best_score:
                best_di, best_score = di, sc
        if best_di is not None:
            used_docx.add(best_di)
            aligned.append((md_tables[mi], docx_tables[best_di]))
        else:
            still_unmatched_md.append(mi)

    if len(md_tables) == len(docx_tables) and still_unmatched_md:
        unmatched_docx = [di for di in range(len(docx_tables)) if di not in used_docx]
        if len(still_unmatched_md) == len(unmatched_docx):
            for mi, di in zip(still_unmatched_md, unmatched_docx):
                aligned.append((md_tables[mi], docx_tables[di]))

    return aligned


def check_md_docx_parity(md_doc: ExtractedDocument, docx_doc: ExtractedDocument) -> list[AuditFinding]:
    findings: list[AuditFinding] = []
    md_chart_tables = [t for t in md_doc.tables if t.is_chart_table]
    md_data_tables = [t for t in md_doc.tables if not t.is_chart_table]
    docx_data_tables = list(docx_doc.tables)
    docx_charts = docx_doc.docx_chart_series

    if len(md_data_tables) != len(docx_data_tables):
        findings.append(
            AuditFinding(
                rule="md-docx-table-count-mismatch",
                severity="high",
                location="pair",
                detail=(
                    f"MD 数据表 {len(md_data_tables)} 张（另图表源表 {len(md_chart_tables)} 张），"
                    f"DOCX 数据表 {len(docx_data_tables)} 张（已排除排版/封面表 {docx_doc.docx_layout_table_count} 个）"
                ),
            )
        )

    if len(md_chart_tables) != len(docx_charts):
        if (
            len(docx_charts) == 0
            and len(md_chart_tables) > 0
            and docx_doc.docx_media_image_count >= len(md_chart_tables)
        ):
            findings.append(
                AuditFinding(
                    rule="md-docx-media-chart-notice",
                    severity="info",
                    location="pair",
                    detail=(
                        f"MD 图表源表 {len(md_chart_tables)} 张，DOCX 无原生 chart*.xml，"
                        f"但含 {docx_doc.docx_media_image_count} 张 word/media/ 嵌图"
                    ),
                )
            )
        else:
            findings.append(
                AuditFinding(
                    rule="md-docx-chart-count-mismatch",
                    severity="high",
                    location="pair",
                    detail=f"MD 图表源表 {len(md_chart_tables)} 张，DOCX 图表 {len(docx_charts)} 个",
                )
            )
    else:
        for idx, ser_count in enumerate(docx_charts, 1):
            if ser_count == 0:
                findings.append(
                    AuditFinding(
                        rule="md-docx-empty-chart",
                        severity="high",
                        location=f"chart{idx}.xml",
                        detail=f"DOCX 图表 chart{idx}.xml 缺失 <c:ser> 数据系列",
                    )
                )

    aligned_pairs = _align_tables_by_header(md_data_tables, docx_data_tables)
    for mt, dt in aligned_pairs:
        if len(mt.headers) != len(dt.headers) or len(mt.rows) != len(dt.rows):
            findings.append(
                AuditFinding(
                    rule="md-docx-table-shape-mismatch",
                    severity="medium",
                    location=f"{mt.location} vs {dt.location}",
                    detail=(
                        f"表结构不一致：MD 为 {len(mt.rows)}x{len(mt.headers)}，"
                        f"DOCX 为 {len(dt.rows)}x{len(dt.headers)}"
                    ),
                )
            )
            continue

        cell_diffs = 0
        for r_idx, (mrow, drow) in enumerate(zip(mt.rows, dt.rows), 1):
            for c_idx, (mc, dc) in enumerate(zip(mrow, drow)):
                nm, nd = _norm_cell_cmp(mc), _norm_cell_cmp(dc)
                if nm == nd:
                    continue
                m_nums = re.findall(r"[+-]?\d+(?:\.\d+)?%?", nm)
                d_nums = re.findall(r"[+-]?\d+(?:\.\d+)?%?", nd)
                if m_nums != d_nums:
                    cell_diffs += 1
                    col_lbl = mt.headers[c_idx] if c_idx < len(mt.headers) else f"C{c_idx + 1}"
                    row_lbl = clip_text(mrow[0], 16) if mrow else f"R{r_idx}"
                    findings.append(
                        AuditFinding(
                            rule="md-docx-cell-value-mismatch",
                            severity="high",
                            location=f"{mt.location} vs {dt.location}",
                            detail=(
                                f"第{r_idx}行({row_lbl})列“{col_lbl}”数值漂移："
                                f"MD={clip_text(mc, 24)} vs DOCX={clip_text(dc, 24)}"
                            ),
                        )
                    )
                    if cell_diffs >= 10:
                        break
            if cell_diffs >= 10:
                break

    md_total = md_doc.prose_chars + md_doc.table_cell_chars
    docx_total = docx_doc.prose_chars + docx_doc.table_cell_chars
    if md_total >= 200 and docx_total < int(0.5 * md_total):
        findings.append(
            AuditFinding(
                rule="md-docx-content-truncation",
                severity="high",
                location="pair",
                detail=f"DOCX 正文+表格字符数（{docx_total:,}）不足 MD（{md_total:,}）的 50%",
            )
        )

    return findings


SUMMARY_SECTION_RE = re.compile(r"(?:摘要|核心结论|总体结论|执行摘要|主要发现|总结|综述|结论与建议|概要|前言|导语)")
SUMMARY_NUM_RE = re.compile(
    r"(?<![A-Za-z0-9.\-])(\d{1,3}(?:,\d{3})+|\d+(?:\.\d+)?)\s*(%|％|件|项|家|条|个|天|年|万)"
)
TRACKED_CROSS_METRICS = frozenset(
    {"受理量", "申请量", "正式申请量", "授权量", "有效专利", "企业数", "案件量", "数量", "撤回量", "主动撤回"}
)


def build_table_totals_and_summary_index(doc: ExtractedDocument) -> dict[str, object]:
    """Deterministic Stage 0 offload: per-table numeric totals, cross-table metric conflicts, and summary-number coverage."""
    table_lines: list[str] = []
    metric_totals: dict[str, list[tuple[str, int]]] = defaultdict(list)
    all_table_nums: set[str] = set()

    for t_idx, tbl in enumerate(doc.tables, 1):
        if tbl.is_chart_table:
            continue
        data_rows = [r for idx, r in enumerate(tbl.rows) if idx != tbl.total_row_index]
        tot_row = tbl.rows[tbl.total_row_index] if tbl.total_row_index is not None else None
        col_summaries: list[str] = []

        for row in tbl.rows:
            for cell in row:
                for m in re.finditer(r"(\d{1,3}(?:,\d{3})+|\d+(?:\.\d+)?)(%?)", cell.replace("％", "%")):
                    all_table_nums.add(m.group(1).replace(",", "") + m.group(2))

        for ci in range(1, len(tbl.headers)):
            hdr = tbl.headers[ci]
            if any(kw in hdr for kw in NON_SUMMABLE_HEADER_KEYWORDS):
                continue
            vals = []
            for r in data_rows:
                if ci < len(r):
                    v = parse_int(r[ci])
                    if v is not None:
                        vals.append(v)
            tot_v = parse_int(tot_row[ci]) if (tot_row is not None and ci < len(tot_row)) else None
            if tot_v is not None:
                all_table_nums.add(str(tot_v))
                col_summaries.append(f"{clip_text(hdr, 14)}={tot_v:,}")
                norm_m = re.sub(r"[（(][^）)]*[）)]", "", hdr).strip()
                if norm_m in TRACKED_CROSS_METRICS:
                    metric_totals[norm_m].append((tbl.location, tot_v))
            elif vals and len(vals) >= 2:
                s = sum(vals)
                all_table_nums.add(str(s))
                col_summaries.append(f"{clip_text(hdr, 14)}Σ={s:,}")

        hdr0 = clip_text(tbl.headers[0], 12) if tbl.headers else "?"
        cols_str = ", ".join(col_summaries[:4]) if col_summaries else f"cols={len(tbl.headers)}"
        table_lines.append(f"T{t_idx}[{tbl.location}|{hdr0}|r={len(data_rows)}]: {cols_str}")

    cross_conflicts: list[str] = []
    for metric, entries in metric_totals.items():
        distinct = sorted({v for _, v in entries})
        if len(distinct) > 1 and len(entries) <= 6:
            desc = ", ".join(f"{loc}={v:,}" for loc, v in entries[:5])
            cross_conflicts.append(f"跨表“{metric}”合计值不同：{desc}")

    is_docx = doc.source.lower().endswith(".docx")
    loc_prefix = "p#" if is_docx else "L"
    summary_nums: list[tuple[str, str]] = []
    seen_snum: set[str] = set()
    for idx, line in enumerate(doc.lines, 1):
        s = line.strip()
        if not s or (not is_docx and s.startswith("|")):
            continue
        hdg = doc.line_headings[idx - 1] if idx - 1 < len(doc.line_headings) else ""
        if idx > 35 and not SUMMARY_SECTION_RE.search(hdg):
            continue
        for m in SUMMARY_NUM_RE.finditer(s):
            raw_n = m.group(1).replace(",", "")
            unit = "%" if m.group(2) in {"%", "％"} else m.group(2)
            if unit == "年" and re.fullmatch(r"(?:19|20)\d{2}", raw_n):
                continue
            if len(raw_n) == 1 and unit != "%":
                continue
            key = raw_n + ("%" if unit == "%" else "")
            if key not in seen_snum:
                seen_snum.add(key)
                summary_nums.append((f"{loc_prefix}{idx}:{raw_n}{unit}", key))

    matched = [lbl for lbl, k in summary_nums if k in all_table_nums]
    unmatched = [lbl for lbl, k in summary_nums if k not in all_table_nums]

    return {
        "table_lines": table_lines,
        "cross_conflicts": cross_conflicts,
        "summary_total": len(summary_nums),
        "summary_matched": len(matched),
        "summary_unmatched": unmatched[:12],
    }


RULES: tuple[RuleFn, ...] = (
    check_count_sums,
    check_percentage_sums,
    check_duplicate_distribution_tables,
    check_partial_year_yoy,
    check_defined_term_variants,
    check_raw_db_labels,
    check_redundant_rounding_footnotes,
    check_illegal_calendar_dates,
    check_internal_etl_leakage,
    check_table_year_gaps,
)


def audit_document(doc: ExtractedDocument) -> list[AuditFinding]:
    findings: set[AuditFinding] = set()
    for rule in RULES:
        findings.update(rule(doc))
    return sorted(findings, key=lambda f: (SEVERITY_ORDER.get(f.severity, 9), f.rule, f.location, f.detail))


def group_findings(
    findings: list[AuditFinding],
    *,
    max_examples: int = 5,
    max_example_chars: int = 60,
) -> list[dict[str, object]]:
    buckets: dict[tuple[str, str], list[AuditFinding]] = defaultdict(list)
    for finding in findings:
        buckets[(finding.rule, finding.severity)].append(finding)

    grouped: list[dict[str, object]] = []
    ordered_keys = sorted(buckets.keys(), key=lambda k: (SEVERITY_ORDER.get(k[1], 9), k[0]))
    for rule, severity in ordered_keys:
        items = buckets[(rule, severity)]
        examples = [
            f"{it.location}: {clip_text(it.detail, max_example_chars)}"
            for it in items[:max_examples]
        ]
        grouped.append(
            {
                "rule": rule,
                "severity": severity,
                "count": len(items),
                "examples": examples,
                "omitted": max(0, len(items) - max_examples),
            }
        )
    return grouped


def format_brief(
    doc: ExtractedDocument,
    findings: list[AuditFinding],
    *,
    pair_doc: ExtractedDocument | None = None,
    max_examples: int = 5,
) -> str:
    md_chart_tables = sum(1 for t in doc.tables if t.is_chart_table)
    md_data_tables = len(doc.tables) - md_chart_tables
    lines = [
        f"CONSISTENCY: {Path(doc.source).name} "
        f"(tables={md_data_tables}, chart_tables={md_chart_tables}, windows={len(doc.date_windows)})"
    ]
    if pair_doc is not None:
        lines.append(
            f"PAIR: {Path(pair_doc.source).name} "
            f"(docx_tables={len(pair_doc.tables)}, docx_charts={len(pair_doc.docx_chart_series)}, "
            f"layout_excluded={pair_doc.docx_layout_table_count})"
        )
    if doc.date_windows:
        dedup: dict[tuple[str, tuple[int, int, int] | None, tuple[int, int, int] | None], list[DateWindow]] = defaultdict(list)
        for w in doc.date_windows:
            dedup[(w.kind, w.start, w.end)].append(w)
        win_parts: list[str] = []
        for items in list(dedup.values())[:5]:
            first = items[0]
            suffix = f" (x{len(items)})" if len(items) > 1 else ""
            win_parts.append(f"L{first.line_index}:{first.raw}{suffix}")
        if len(dedup) > 5:
            win_parts.append(f"(+{len(dedup) - 5} distinct)")
        lines.append(f"WINDOWS: {'; '.join(win_parts)}")
    if not findings:
        lines.append("PASS: 0 structural consistency findings.")
        return "\n".join(lines)
    for grp in group_findings(findings, max_examples=max_examples):
        ex_str = "; ".join(grp["examples"])
        extra = f" (+{grp['omitted']} more)" if grp["omitted"] else ""
        lines.append(f"- [{grp['severity']}] {grp['rule']} (x{grp['count']}): {ex_str}{extra}")
    return "\n".join(lines)


def has_blocking_findings(findings: list[AuditFinding]) -> bool:
    return any(f.severity in {"high", "medium", "low"} for f in findings)


def discover_targets(inputs: list[str]) -> tuple[list[tuple[Path, str | None]], bool]:
    is_multi = len(inputs) > 1 or any(Path(raw).is_dir() for raw in inputs)
    targets: list[tuple[Path, str | None]] = []
    for raw in inputs:
        path = Path(raw)
        if path.is_dir():
            discovered = sorted(
                (
                    child
                    for child in path.rglob("*")
                    if child.is_file()
                    and child.suffix.lower() in {".md", ".docx"}
                    and not child.name.startswith("~$")
                ),
                key=lambda item: str(item),
            )
            if not discovered:
                targets.append((path, "No .md or .docx files found in directory."))
            else:
                for child in discovered:
                    targets.append((child, None))
        else:
            targets.append((path, None))
    return targets, is_multi


def scan_target_detailed(
    path: Path,
    *,
    pair_path: Path | None = None,
) -> tuple[ExtractedDocument | None, ExtractedDocument | None, list[AuditFinding], str | None]:
    try:
        doc = extract_document(path)
    except ValueError as error:
        return None, None, [], str(error)
    except (OSError, UnicodeDecodeError, BadZipFile, ET.ParseError, RuntimeError) as error:
        return None, None, [], f"Could not read document ({type(error).__name__})."

    findings = audit_document(doc)
    pair_doc: ExtractedDocument | None = None
    if pair_path is not None:
        try:
            pair_doc = extract_document(pair_path)
        except ValueError as error:
            return doc, None, findings, str(error)
        except (OSError, UnicodeDecodeError, BadZipFile, ET.ParseError, RuntimeError) as error:
            return doc, None, findings, f"Could not read paired document ({type(error).__name__})."
        if path.suffix.lower() == ".md" and pair_path.suffix.lower() == ".docx":
            findings = sorted(
                {*findings, *check_md_docx_parity(doc, pair_doc)},
                key=lambda f: (SEVERITY_ORDER.get(f.severity, 9), f.rule, f.location, f.detail),
            )
        elif path.suffix.lower() == ".docx" and pair_path.suffix.lower() == ".md":
            findings = sorted(
                {*findings, *check_md_docx_parity(pair_doc, doc)},
                key=lambda f: (SEVERITY_ORDER.get(f.severity, 9), f.rule, f.location, f.detail),
            )
    return doc, pair_doc, findings, None


def scan_target(path: Path) -> tuple[list[AuditFinding], str | None]:
    _, _, findings, err = scan_target_detailed(path)
    return findings, err


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("targets", nargs="+", help="Report file(s) (.md or .docx) or directories")
    parser.add_argument("--pair", type=str, default=None, help="Paired .docx (or .md) file for MD-vs-DOCX parity check")
    parser.add_argument("--json", action="store_true", dest="json_output", help="emit structured JSON output")
    parser.add_argument("--brief", action="store_true", help="emit grouped compact brief")
    args = parser.parse_args()

    targets, is_multi = discover_targets(args.targets)
    pair_path = Path(args.pair) if args.pair else None

    if not is_multi and not args.json_output:
        path, preset_error = targets[0]
        if preset_error is not None:
            parser.exit(2, f"{preset_error}\n")
        doc, pair_doc, findings, error_msg = scan_target_detailed(path, pair_path=pair_path)
        if error_msg is not None or doc is None:
            parser.exit(2, f"{error_msg}\n")
        if args.brief:
            print(format_brief(doc, findings, pair_doc=pair_doc))
            if has_blocking_findings(findings):
                parser.exit(1)
            return
        for finding in findings:
            print(finding.format())
        if has_blocking_findings(findings):
            parser.exit(1)
        if not findings:
            print("PASS: no structural consistency issues found.")
        return

    file_records: list[dict[str, object]] = []
    has_error = False
    has_findings = False

    for path, preset_error in targets:
        if preset_error is not None:
            has_error = True
            file_records.append(
                {
                    "path": str(path),
                    "status": "ERROR",
                    "findings": [],
                    "grouped": [],
                    "date_windows": [],
                    "error": preset_error,
                }
            )
            if not args.json_output:
                print(f"{path}: ERROR ({preset_error})", file=sys.stderr)
            continue

        doc, pair_doc, findings, error_msg = scan_target_detailed(path, pair_path=pair_path)
        if error_msg is not None or doc is None:
            has_error = True
            file_records.append(
                {
                    "path": str(path),
                    "status": "ERROR",
                    "findings": [],
                    "grouped": [],
                    "date_windows": [],
                    "error": error_msg,
                }
            )
            if not args.json_output:
                print(f"{path}: ERROR ({error_msg})", file=sys.stderr)
        elif has_blocking_findings(findings):
            has_findings = True
            file_records.append(
                {
                    "path": str(path),
                    "status": "REVIEW",
                    "findings": [finding.to_dict() for finding in findings],
                    "grouped": group_findings(findings),
                    "date_windows": [w.to_dict() for w in doc.date_windows],
                    "error": None,
                }
            )
            if not args.json_output:
                if args.brief:
                    print(format_brief(doc, findings, pair_doc=pair_doc))
                else:
                    for finding in findings:
                        print(f"{path}: {finding.format()}")
        else:
            file_records.append(
                {
                    "path": str(path),
                    "status": "PASS",
                    "findings": [finding.to_dict() for finding in findings],
                    "grouped": group_findings(findings),
                    "date_windows": [w.to_dict() for w in doc.date_windows],
                    "error": None,
                }
            )
            if not args.json_output:
                if args.brief:
                    print(format_brief(doc, findings, pair_doc=pair_doc))
                else:
                    print(f"{path}: PASS")

    overall_status = "ERROR" if has_error else ("REVIEW" if has_findings else "PASS")
    if args.json_output:
        print(json.dumps({"status": overall_status, "files": file_records}, ensure_ascii=False, indent=2))

    if has_error:
        parser.exit(2)
    if has_findings:
        parser.exit(1)


if __name__ == "__main__":
    main()
