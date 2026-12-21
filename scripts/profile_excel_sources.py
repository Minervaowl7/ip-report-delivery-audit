"""Schema and dirty-value hygiene profiler for tabular source files (.xlsx / .xls / .csv / .tsv)."""

from __future__ import annotations

import argparse
import calendar
from collections import Counter
import csv
from dataclasses import asdict, dataclass, field
import datetime as dt
import io
import itertools
import json
from pathlib import Path
import re
import sys
import warnings
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

DIRTY_EXACT = frozenset({"无", "-", "--", "/", "(空)", "（空）", "未知", "待定", "待补"})
DIRTY_LOWER_ASCII = frozenset({"n/a", "na", "null", "none", "nan"})
PRIORITY_COL_RE = re.compile(
    r"(?:编号|申请号|公开号|公告号|专利号|日期|受理日|申请日|公开日|授权日|届满日|"
    r"状态|主体|企业|申请人|专利权人|代理|备注|类型|领域|名称|"
    r"id|patent|app.?no|pub.?no|date|status|entity|applicant|assignee|agency|note|remark)",
    re.IGNORECASE,
)
DATE_COL_RE = re.compile(
    r"(?:日期|受理日|申请日|公开日|公告日|授权日|届满日|到期日|截止日|优先权日|备案日|迁出日|登记日|时间|\bdate\b)",
    re.IGNORECASE,
)
NON_DATE_NOTE_COL_RE = re.compile(r"(?:备注|说明|描述|notes?|comment|remark)", re.IGNORECASE)
DATE_YMD_RE = re.compile(
    r"^\s*((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*[日号]?(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?\s*$"
)
DATE_COMPACT_RE = re.compile(r"^\s*((?:19|20)\d{2})(\d{2})(\d{2})\s*$")
DATE_YM_RE = re.compile(r"^\s*((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*月?\s*$")


@dataclass
class ColumnProfile:
    index: int
    name: str
    non_empty: int
    dirty_count: int
    dirty_values: dict[str, int]
    nunique: int
    samples: str
    is_date_col: bool = False
    bad_dates_count: int = 0
    bad_date_examples: list[str] = field(default_factory=list)

    def to_line(self) -> str:
        dirty = (
            f"{self.dirty_count}({','.join(f'{k}:{v}' for k, v in list(self.dirty_values.items())[:4])})"
            if self.dirty_count
            else "0"
        )
        line = f"{self.name} | non_empty={self.non_empty} | dirty={dirty} | nunique={self.nunique} | samples={self.samples}"
        if self.bad_dates_count:
            line += f" | bad_dates={self.bad_dates_count}({','.join(self.bad_date_examples[:3])})"
        return line


@dataclass
class SheetProfile:
    name: str
    header_row: int
    data_rows: int
    total_cols: int
    merged_cells: int
    duplicate_rows: int
    columns: list[ColumnProfile]
    omitted_cols: int = 0


@dataclass
class WorkbookProfile:
    path: str
    sheets: list[SheetProfile] = field(default_factory=list)
    note: str | None = None
    error: str | None = None

    def to_dict(self) -> dict[str, object]:
        return asdict(self)


class _ColAccum:
    __slots__ = ("name", "is_date", "non_empty", "dirty", "clean", "bad_dates", "bad_examples")

    def __init__(self, name: str) -> None:
        self.name = name
        self.is_date = bool(DATE_COL_RE.search(name)) and not bool(NON_DATE_NOTE_COL_RE.search(name))
        self.non_empty = 0
        self.dirty: Counter[str] = Counter()
        self.clean: Counter[str] = Counter()
        self.bad_dates = 0
        self.bad_examples: list[str] = []


def _clip(text: str, limit: int = 40) -> str:
    compact = re.sub(r"\s+", " ", text).strip()
    return compact if len(compact) <= limit else compact[: max(1, limit - 3)] + "..."


def _is_valid_date(raw: object, text: str) -> bool:
    if isinstance(raw, (dt.datetime, dt.date)):
        return True
    for pat in (DATE_YMD_RE, DATE_COMPACT_RE):
        if m := pat.match(text):
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            return 1 <= mo <= 12 and 1 <= d <= calendar.monthrange(y, mo)[1]
    if ym := DATE_YM_RE.match(text):
        return 1 <= int(ym.group(2)) <= 12
    return False


def _stringify(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, dt.datetime):
        return val.strftime("%Y-%m-%d") if (val.hour, val.minute, val.second) == (0, 0, 0) else val.isoformat(sep=" ")
    if isinstance(val, dt.date):
        return val.isoformat()
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _read_merged_cell_counts(path: Path) -> dict[str, int]:
    counts: dict[str, int] = {}
    try:
        with ZipFile(path) as zf:
            names = set(zf.namelist())
            if not {"xl/workbook.xml", "xl/_rels/workbook.xml.rels"} <= names:
                return counts
            rels = {
                rel.attrib["Id"]: (t.lstrip("/") if t.lstrip("/").startswith("xl/") else f"xl/{t.lstrip('/')}")
                for rel in ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                if rel.attrib.get("Id") and (t := rel.attrib.get("Target", ""))
            }
            for elem in ET.fromstring(zf.read("xl/workbook.xml")).iter():
                if elem.tag.rsplit("}", 1)[-1] != "sheet":
                    continue
                sname = elem.attrib.get("name")
                rid = next((v for k, v in elem.attrib.items() if k.rsplit("}", 1)[-1] == "id"), None)
                target = rels.get(rid or "")
                if sname and target in names:
                    counts[sname] = sum(
                        1 for node in ET.fromstring(zf.read(target)).iter() if node.tag.rsplit("}", 1)[-1] == "mergeCell"
                    )
    except (OSError, BadZipFile, ET.ParseError):
        return counts
    return counts


def _detect_header_row(preview: list[tuple[object, ...]]) -> int:
    best_idx, best_strs, first_nonempty = 0, -1, None
    for idx, row in enumerate(preview):
        if first_nonempty is None and any(c is not None and str(c).strip() for c in row):
            first_nonempty = idx
        str_cnt = sum(1 for c in row if isinstance(c, str) and c.strip())
        if str_cnt >= 2 and str_cnt > best_strs:
            best_idx, best_strs = idx, str_cnt
    return best_idx if best_strs >= 2 else (first_nonempty or 0)


def _profile_sheet(sheet_name: str, rows_iter: object, merged_count: int, *, max_cols: int = 30) -> SheetProfile:
    iterator = iter(rows_iter)
    preview = [tuple(row) for _, row in zip(range(15), iterator)]
    if not preview:
        return SheetProfile(sheet_name, 0, 0, 0, merged_count, 0, [])

    hdr_idx = _detect_header_row(preview)
    raw_hdr = preview[hdr_idx]
    width = max(len(raw_hdr), max((len(r) for r in preview[hdr_idx + 1 :]), default=0))
    seen_names: Counter[str] = Counter()
    cols: list[_ColAccum] = []
    for ci in range(width):
        raw_h = _stringify(raw_hdr[ci]) if ci < len(raw_hdr) else ""
        base = _clip(raw_h, 28) if raw_h else f"col_{ci + 1}"
        seen_names[base] += 1
        cols.append(_ColAccum(base if seen_names[base] == 1 else f"{base}#{seen_names[base]}"))

    seen_rows: set[tuple[str, ...]] = set()
    dup_rows = data_rows = 0

    for row_num, raw_row in enumerate(itertools.chain(preview[hdr_idx + 1 :], iterator), start=hdr_idx + 2):
        row = tuple(raw_row)
        while len(cols) < len(row):
            cols.append(_ColAccum(f"col_{len(cols) + 1}"))
        vals = tuple(_stringify(row[i]) if i < len(row) else "" for i in range(len(cols)))
        if not any(vals):
            continue
        data_rows += 1
        if vals in seen_rows:
            dup_rows += 1
        else:
            seen_rows.add(vals)
        for ci, text in enumerate(vals):
            if not text:
                continue
            acc = cols[ci]
            acc.non_empty += 1
            if text in DIRTY_EXACT or text.lower() in DIRTY_LOWER_ASCII:
                acc.dirty[text] += 1
            else:
                acc.clean[text] += 1
                if acc.is_date and text not in {"—", "–"} and not _is_valid_date(row[ci] if ci < len(row) else None, text):
                    acc.bad_dates += 1
                    if len(acc.bad_examples) < 3:
                        acc.bad_examples.append(f"r{row_num}={_clip(text, 18)}")

    all_profiles = [
        ColumnProfile(
            index=ci,
            name=acc.name,
            non_empty=acc.non_empty,
            dirty_count=sum(acc.dirty.values()),
            dirty_values=dict(acc.dirty.most_common(6)),
            nunique=(nu := len(acc.clean) + len(acc.dirty)),
            samples=_clip(
                ", ".join(f"{k}({v})" for k, v in acc.clean.most_common(4))
                if nu <= 8
                else ", ".join(k for k, _ in acc.clean.most_common(3)),
                40,
            )
            or "-",
            is_date_col=acc.is_date,
            bad_dates_count=acc.bad_dates,
            bad_date_examples=acc.bad_examples,
        )
        for ci, acc in enumerate(cols)
    ]

    selected = sorted(
        sorted(
            all_profiles,
            key=lambda c: (0 if (c.dirty_count or c.bad_dates_count) else (1 if PRIORITY_COL_RE.search(c.name) else 2), c.index),
        )[:max_cols],
        key=lambda c: c.index,
    )
    return SheetProfile(
        sheet_name,
        hdr_idx + 1,
        data_rows,
        len(all_profiles),
        merged_count,
        dup_rows,
        selected,
        max(0, len(all_profiles) - len(selected)),
    )


def profile_workbook(path: Path, *, max_cols: int = 30) -> WorkbookProfile:
    if not path.is_file():
        return WorkbookProfile(str(path), error=f"File not found: {path.name}")
    suffix = path.suffix.lower()
    if suffix == ".xls":
        try:
            import pandas as pd

            xls_sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=str, keep_default_na=False)
            return WorkbookProfile(
                str(path),
                sheets=[_profile_sheet(str(sn), df.itertuples(index=False, name=None), 0, max_cols=max_cols) for sn, df in xls_sheets.items()],
            )
        except Exception as exc:
            return WorkbookProfile(str(path), note=f"Legacy .xls skipped (xlrd/reader unavailable: {type(exc).__name__})")
    if suffix in {".csv", ".tsv"}:
        try:
            raw_bytes = path.read_bytes()
        except OSError as exc:
            return WorkbookProfile(str(path), error=f"Could not read CSV ({type(exc).__name__}: {exc})")
        decoded_text: str | None = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                decoded_text = raw_bytes.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if decoded_text is None:
            decoded_text = raw_bytes.decode("utf-8", errors="replace")
        delim = "\t" if suffix == ".tsv" else ","
        if suffix == ".csv":
            sample_head = "\n".join(line for line in decoded_text.splitlines()[:10] if line.strip())
            if sample_head:
                try:
                    dialect = csv.Sniffer().sniff(sample_head, delimiters=",;\t|")
                    delim = dialect.delimiter
                except csv.Error:
                    delim = ","
        try:
            reader = csv.reader(io.StringIO(decoded_text, newline=""), delimiter=delim)
            sheet = _profile_sheet(path.stem, reader, 0, max_cols=max_cols)
            return WorkbookProfile(str(path), sheets=[sheet])
        except Exception as exc:
            return WorkbookProfile(str(path), error=f"Could not read CSV ({type(exc).__name__}: {exc})")
    if suffix not in {".xlsx", ".xlsm"}:
        return WorkbookProfile(str(path), error=f"Unsupported tabular extension: {suffix}")

    merged_counts = _read_merged_cell_counts(path)
    try:
        import openpyxl

        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                sheets = [
                    _profile_sheet(name, wb[name].iter_rows(values_only=True), merged_counts.get(name, 0), max_cols=max_cols)
                    for name in wb.sheetnames
                ]
            finally:
                wb.close()
        return WorkbookProfile(str(path), sheets=sheets)
    except Exception as exc:
        return WorkbookProfile(str(path), error=f"Could not read workbook ({type(exc).__name__}: {exc})")


def format_profile_brief(profile: WorkbookProfile) -> str:
    fname = Path(profile.path).name
    if profile.error:
        return f"EXCEL ERROR: {fname} ({profile.error})"
    if profile.note:
        return f"EXCEL NOTE: {fname} ({profile.note})"
    lines = [f"EXCEL: {fname} (sheets={len(profile.sheets)})"]
    for sh in profile.sheets:
        warn = f" [WARN merged_cells={sh.merged_cells}]" if sh.merged_cells else ""
        omitted = f" omitted_cols={sh.omitted_cols}" if sh.omitted_cols else ""
        lines.append(f"  Sheet '{sh.name}': rows={sh.data_rows} cols={sh.total_cols} hdr=r{sh.header_row} dup_rows={sh.duplicate_rows}{warn}{omitted}")
        lines.extend(f"    {col.to_line()}" for col in sh.columns)
    return "\n".join(lines)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbooks", nargs="+", help="Tabular source path(s) (.xlsx/.xls/.csv/.tsv)")
    parser.add_argument("--max-cols", type=int, default=30, help="Max columns displayed per sheet")
    parser.add_argument("--json", action="store_true", dest="json_output", help="Emit JSON output")
    args = parser.parse_args()

    profiles = [profile_workbook(Path(p), max_cols=args.max_cols) for p in args.workbooks]
    if args.json_output:
        print(json.dumps({"workbooks": [p.to_dict() for p in profiles]}, ensure_ascii=False, indent=2))
    else:
        for prof in profiles:
            print(format_profile_brief(prof))
    if any(p.error is not None for p in profiles):
        sys.exit(2)


if __name__ == "__main__":
    main()
