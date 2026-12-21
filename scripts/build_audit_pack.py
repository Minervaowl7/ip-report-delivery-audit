"""Unified deterministic preflight builder with hard character budget enforcement."""

from __future__ import annotations

import argparse
from collections import defaultdict
from dataclasses import dataclass
import importlib.util
import json
import os
from pathlib import Path
import sys
from types import ModuleType

THIS_DIR = Path(__file__).resolve().parent
if str(THIS_DIR) not in sys.path:
    sys.path.insert(0, str(THIS_DIR))

import check_report_consistency as cons_mod
import profile_excel_sources as excel_mod


def _default_sibling_docx_checker() -> Path:
    parents = Path(__file__).resolve().parents
    if len(parents) <= 2:
        return Path("__missing_sibling_docx_checker__")
    return parents[2] / "ip-text-editor" / "scripts" / "check_docx_metadata.py"


SIBLING_DOCX_CHECKER = _default_sibling_docx_checker()

DOCX_HIGH_CATEGORIES = frozenset(
    {"office-account-id", "local-path", "unrendered-markdown", "tool-identity", "hidden-text"}
)

_docx_mod_cache: dict[Path, ModuleType] = {}


@dataclass(frozen=True)
class BriefBlock:
    priority: int
    bucket: str
    section: str
    text: str


def _resolve_docx_checker_path() -> Path | None:
    if SIBLING_DOCX_CHECKER.is_file():
        return SIBLING_DOCX_CHECKER
    env_dir = os.environ.get("IP_TEXT_EDITOR_DIR", "").strip()
    if env_dir:
        base = Path(env_dir)
        for cand in (
            base / "scripts" / "check_docx_metadata.py",
            base / "check_docx_metadata.py",
            base,
        ):
            if cand.is_file() and cand.name == "check_docx_metadata.py":
                return cand
    return None


def _load_docx_checker() -> ModuleType | None:
    target = _resolve_docx_checker_path()
    if target is None:
        return None
    resolved = target.resolve()
    if resolved in _docx_mod_cache:
        return _docx_mod_cache[resolved]
    spec = importlib.util.spec_from_file_location("check_docx_metadata", resolved)
    if spec is None or spec.loader is None:
        return None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    _docx_mod_cache[resolved] = module
    return module


def _fmt_basename_arg(path: Path) -> str:
    return f'"{path.name}"' if " " in path.name else path.name


def _sanitize_error_paths(msg: str | None, *paths: Path | None) -> str | None:
    if not msg:
        return msg
    sanitized = msg
    for p in paths:
        if p is None:
            continue
        for candidate in {str(p), str(p.resolve())}:
            if candidate and candidate in sanitized:
                sanitized = sanitized.replace(candidate, p.name)
    home_str = str(Path.home())
    if home_str and home_str in sanitized:
        sanitized = sanitized.replace(home_str, "<HOME>")
    return sanitized


def classify_tier(total_chars: int, table_count: int, excel_count: int) -> str:
    if total_chars <= 6000 and table_count <= 3 and excel_count == 0:
        return "Tier S"
    if total_chars > 45000 or excel_count > 5:
        return "Tier L"
    return "Tier M"


def _docx_finding_lines(report: object, docx_mod: ModuleType) -> tuple[list[BriefBlock], list[BriefBlock]]:
    high_blocks: list[BriefBlock] = []
    med_blocks: list[BriefBlock] = []
    if report.error is not None:
        safe_err = _sanitize_error_paths(report.error, Path(report.path))
        high_blocks.append(BriefBlock(1, "high", "docx", f"- [error] docx-scan: {safe_err}"))
        return high_blocks, med_blocks
    grouped: dict[str, list[object]] = defaultdict(list)
    for item in report.brief_items:
        grouped[item.category].append(item)
    for category in sorted(grouped):
        items = sorted(grouped[category], key=lambda it: (it.part, docx_mod.natural_location_key(it.location)))
        samples = "; ".join(f"{it.location}: {it.evidence}" for it in items[:5])
        extra = f" (+{len(items) - 5} more)" if len(items) > 5 else ""
        is_high = category in DOCX_HIGH_CATEGORIES or category.startswith("contains#")
        line = f"- [{'high' if is_high else 'medium'}] docx/{category} (x{len(items)}): {samples}{extra}"
        if is_high:
            high_blocks.append(BriefBlock(1, "high", "docx", line))
        else:
            med_blocks.append(BriefBlock(2, "medium", "docx", line))
    return high_blocks, med_blocks


def _render_budgeted_brief(
    blocks: list[BriefBlock],
    brief_limit: int,
) -> tuple[str, dict[str, int]]:
    ordered = sorted(enumerate(blocks), key=lambda pair: (pair[1].priority, pair[0]))
    selected_indices: set[int] = set()
    omitted: list[BriefBlock] = []

    def assemble(indices: set[int]) -> str:
        section_order = ["header", "receipts", "docx", "consistency", "totals", "excel"]
        section_titles = {
            "docx": "## DOCX Hygiene Findings",
            "consistency": "## Report Consistency Findings",
            "totals": "## Table Totals & Summary Pre-Check",
            "excel": "## Tabular Source Profiles",
        }
        by_sec: dict[str, list[str]] = defaultdict(list)
        for idx in sorted(indices):
            blk = blocks[idx]
            by_sec[blk.section].append(blk.text)
        parts: list[str] = []
        for sec in section_order:
            items = by_sec.get(sec)
            if not items:
                continue
            if sec in section_titles:
                parts.append(section_titles[sec])
            parts.extend(items)
        return "\n".join(parts)

    full_text = assemble(set(range(len(blocks))))
    if len(full_text) <= brief_limit:
        return full_text, {
            "brief_limit": brief_limit,
            "brief_chars": len(full_text),
            "truncated_items": 0,
            "truncated_high": 0,
            "truncated_medium": 0,
            "truncated_low_info": 0,
            "truncated_excel_alerts": 0,
            "truncated_excel_cols": 0,
        }

    footer_reserve = 110
    for orig_idx, blk in ordered:
        trial_indices = selected_indices | {orig_idx}
        if len(assemble(trial_indices)) + footer_reserve <= brief_limit:
            selected_indices.add(orig_idx)
        else:
            omitted.append(blk)

    counts = {
        "high": sum(1 for b in omitted if b.bucket == "high"),
        "medium": sum(1 for b in omitted if b.bucket == "medium"),
        "low_info": sum(1 for b in omitted if b.bucket == "low_info"),
        "excel_alerts": sum(1 for b in omitted if b.bucket == "excel_alert"),
        "excel_cols": sum(1 for b in omitted if b.bucket == "excel_col"),
    }
    body = assemble(selected_indices)
    footer = (
        f"[TRUNCATED: omitted={len(omitted)} "
        f"(high={counts['high']}, medium={counts['medium']}, low_info={counts['low_info']}, "
        f"excel_alerts={counts['excel_alerts']}, excel_cols={counts['excel_cols']})]"
    )
    final_brief = f"{body}\n{footer}" if body else footer
    if len(final_brief) > brief_limit:
        final_brief = final_brief[: max(0, brief_limit - 3)] + "..."
    return final_brief, {
        "brief_limit": brief_limit,
        "brief_chars": len(final_brief),
        "truncated_items": len(omitted),
        "truncated_high": counts["high"],
        "truncated_medium": counts["medium"],
        "truncated_low_info": counts["low_info"],
        "truncated_excel_alerts": counts["excel_alerts"],
        "truncated_excel_cols": counts["excel_cols"],
    }


def build_audit_pack(
    report_path: Path,
    *,
    pair_path: Path | None = None,
    excel_paths: list[Path] | None = None,
    brief_limit: int = 6000,
    clean_draft: bool = False,
) -> tuple[dict[str, object], str]:
    excels = excel_paths or []
    doc, pair_doc, cons_findings, cons_err = cons_mod.scan_target_detailed(report_path, pair_path=pair_path)

    docx_target: Path | None = None
    if report_path.suffix.lower() == ".docx":
        docx_target = report_path
    elif pair_path is not None and pair_path.suffix.lower() == ".docx":
        docx_target = pair_path

    docx_mod = _load_docx_checker() if docx_target is not None else None
    docx_report = (
        docx_mod.scan_target_detailed(docx_target, [], clean_draft=clean_draft)
        if docx_target is not None and docx_mod is not None
        else None
    )
    excel_profiles = [excel_mod.profile_workbook(xp) for xp in excels]

    if doc is not None:
        prose_chars = doc.prose_chars
        table_cell_chars = doc.table_cell_chars
        md_chart_tables = sum(1 for t in doc.tables if t.is_chart_table)
        data_table_count = len(doc.tables) - md_chart_tables
        chart_count = len(doc.docx_chart_series) if report_path.suffix.lower() == ".docx" else md_chart_tables
        if pair_doc is not None and pair_path is not None and pair_path.suffix.lower() == ".docx":
            chart_count = max(chart_count, len(pair_doc.docx_chart_series))
    elif docx_report is not None:
        prose_chars = docx_report.counts.prose_chars
        table_cell_chars = docx_report.counts.table_cell_chars
        data_table_count = docx_report.counts.w_data_tbl
        chart_count = docx_report.counts.w_charts
    else:
        prose_chars = table_cell_chars = data_table_count = chart_count = 0

    total_chars = prose_chars + table_cell_chars
    tier = classify_tier(total_chars, data_table_count, len(excels))
    safe_cons_err = _sanitize_error_paths(cons_err, report_path, pair_path)
    gate = {
        "report": report_path.name,
        "pair": pair_path.name if pair_path else None,
        "tier": tier,
        "prose_chars": prose_chars,
        "table_cell_chars": table_cell_chars,
        "total_chars": total_chars,
        "table_count": data_table_count,
        "chart_count": chart_count,
        "excel_count": len(excels),
    }

    cmd_parts = ["build_audit_pack.py", _fmt_basename_arg(report_path)]
    if pair_path is not None:
        cmd_parts.extend(["--pair", _fmt_basename_arg(pair_path)])
    if excels:
        cmd_parts.append("--excel")
        cmd_parts.extend(_fmt_basename_arg(xp) for xp in excels)
    if clean_draft:
        cmd_parts.append("--clean-draft")
    cmd_receipt = "CMD_RECEIPT: " + " ".join(cmd_parts)

    blocks: list[BriefBlock] = [
        BriefBlock(0, "header", "header", f"# Audit Preflight Brief: {report_path.name}"),
        BriefBlock(
            0,
            "header",
            "header",
            f"GATE: {tier} | total_chars={total_chars:,} (prose={prose_chars:,}, tables={table_cell_chars:,}) | "
            f"tables={data_table_count} charts={chart_count} excels={len(excels)}",
        ),
        BriefBlock(0, "header", "header", cmd_receipt),
    ]

    if docx_report is not None:
        prefix = "DOCX PASS" if (not docx_report.findings and docx_report.error is None) else "DOCX RECEIPT"
        blocks.append(BriefBlock(0, "receipt", "receipts", docx_report.counts.receipt_line(prefix)))
    elif docx_target is not None:
        blocks.append(
            BriefBlock(
                1,
                "medium",
                "docx",
                "- [warn] DOCX_HYGIENE_SKIPPED: sibling check_docx_metadata.py not found (set IP_TEXT_EDITOR_DIR to enable)",
            )
        )

    if safe_cons_err is not None:
        blocks.append(BriefBlock(1, "high", "consistency", f"- [error] consistency-scan: {safe_cons_err}"))
    elif doc is not None:
        if pair_doc is not None and pair_path is not None:
            r_suf, p_suf = report_path.suffix.lower(), pair_path.suffix.lower()
            md_doc = doc if r_suf == ".md" else (pair_doc if p_suf == ".md" else None)
            dx_doc = pair_doc if p_suf == ".docx" else (doc if r_suf == ".docx" else None)
            if md_doc is not None and dx_doc is not None:
                md_charts_n = sum(1 for t in md_doc.tables if t.is_chart_table)
                md_tables_n = len(md_doc.tables) - md_charts_n
                dx_tables_n = len(dx_doc.tables)
                dx_charts_n = len(dx_doc.docx_chart_series)
                layout_excl_n = dx_doc.docx_layout_table_count
                pair_blocking = [
                    f
                    for f in cons_findings
                    if f.rule.startswith("md-docx-") and f.severity in {"high", "medium", "low"}
                ]
                cell_diffs_n = sum(1 for f in cons_findings if f.rule == "md-docx-cell-value-mismatch")
                if not pair_blocking:
                    pair_line = (
                        f"PAIR PASS: md_tables={md_tables_n} md_charts={md_charts_n} "
                        f"vs docx_tables={dx_tables_n} docx_charts={dx_charts_n} "
                        f"(layout_excl={layout_excl_n}, cell_diffs=0)"
                    )
                else:
                    pair_line = (
                        f"PAIR REVIEW: md_tables={md_tables_n} md_charts={md_charts_n} "
                        f"vs docx_tables={dx_tables_n} docx_charts={dx_charts_n} "
                        f"(layout_excl={layout_excl_n}, cell_diffs={cell_diffs_n}, issues={len(pair_blocking)})"
                    )
                blocks.append(BriefBlock(0, "receipt", "receipts", pair_line))
        if doc.date_windows:
            dedup: dict[tuple[str, tuple[int, int, int] | None, tuple[int, int, int] | None], list[cons_mod.DateWindow]] = defaultdict(list)
            for w in doc.date_windows:
                dedup[(w.kind, w.start, w.end)].append(w)
            win_str = "; ".join(
                f"L{items[0].line_index}:{items[0].raw}" + (f"(x{len(items)})" if len(items) > 1 else "")
                for items in list(dedup.values())[:4]
            )
            blocks.append(BriefBlock(0, "receipt", "receipts", f"WINDOWS: {win_str}"))
        if not cons_findings:
            blocks.append(BriefBlock(0, "receipt", "receipts", "CONSISTENCY PASS: 0 findings."))

    if docx_report is not None and docx_mod is not None:
        d_high, d_med = _docx_finding_lines(docx_report, docx_mod)
        blocks.extend(d_high)
        blocks.extend(d_med)

    grouped_cons = cons_mod.group_findings(cons_findings, max_examples=5, max_example_chars=60)
    for grp in grouped_cons:
        sev = str(grp["severity"])
        ex_str = "; ".join(grp["examples"])
        extra = f" (+{grp['omitted']} more)" if grp["omitted"] else ""
        line = f"- [{sev}] {grp['rule']} (x{grp['count']}): {ex_str}{extra}"
        if sev == "high":
            blocks.append(BriefBlock(1, "high", "consistency", line))
        elif sev == "medium":
            blocks.append(BriefBlock(2, "medium", "consistency", line))
        else:
            blocks.append(BriefBlock(3, "low_info", "consistency", line))

    totals_index = cons_mod.build_table_totals_and_summary_index(doc) if doc is not None else None
    if totals_index is not None:
        for cc in totals_index["cross_conflicts"]:
            blocks.append(BriefBlock(2, "medium", "totals", f"- [hint] {cc}"))
        if totals_index["summary_total"] > 0:
            unmatched_list = totals_index["summary_unmatched"]
            unm = ", ".join(unmatched_list[:8]) or "none"
            has_unmatched = bool(unmatched_list)
            blocks.append(
                BriefBlock(
                    2 if has_unmatched else 3,
                    "medium" if has_unmatched else "low_info",
                    "totals",
                    f"SUMMARY_NUMS: in_tables={totals_index['summary_matched']}/{totals_index['summary_total']} | not_in_table_cells=[{unm}]",
                )
            )
        for tl in totals_index["table_lines"][:18]:
            blocks.append(BriefBlock(3, "low_info", "totals", tl))

    for prof in excel_profiles:
        fname = Path(prof.path).name
        if prof.error:
            safe_prof_err = _sanitize_error_paths(prof.error, Path(prof.path))
            blocks.append(BriefBlock(2, "excel_alert", "excel", f"- EXCEL ERROR: {fname} ({safe_prof_err})"))
            continue
        if prof.note:
            blocks.append(BriefBlock(2, "excel_alert", "excel", f"- EXCEL NOTE: {fname} ({prof.note})"))
            continue
        for sheet in prof.sheets:
            warn = f" [WARN merged_cells={sheet.merged_cells}]" if sheet.merged_cells else ""
            omitted_str = f" omitted_cols={sheet.omitted_cols}" if sheet.omitted_cols else ""
            hdr_line = (
                f"EXCEL {fname}::{sheet.name} | rows={sheet.data_rows} cols={sheet.total_cols} "
                f"hdr=r{sheet.header_row} dup_rows={sheet.duplicate_rows}{warn}{omitted_str}"
            )
            has_sheet_alert = (
                sheet.merged_cells > 0
                or sheet.duplicate_rows > 0
                or any(c.dirty_count > 0 or c.bad_dates_count > 0 for c in sheet.columns)
            )
            blocks.append(
                BriefBlock(
                    2 if has_sheet_alert else 3,
                    "excel_alert" if has_sheet_alert else "excel_col",
                    "excel",
                    hdr_line,
                )
            )
            for col in sheet.columns:
                is_alert = col.dirty_count > 0 or col.bad_dates_count > 0
                is_key = bool(excel_mod.PRIORITY_COL_RE.search(col.name))
                prio = 2 if is_alert else (4 if is_key else 5)
                bucket = "excel_alert" if is_alert else "excel_col"
                blocks.append(BriefBlock(prio, bucket, "excel", f"  {col.to_line()}"))

    brief_text, brief_stats = _render_budgeted_brief(blocks, brief_limit)

    sanitized_excel_profiles: list[dict[str, object]] = []
    for p in excel_profiles:
        p_dict = p.to_dict()
        p_dict["path"] = Path(p.path).name
        if p.error:
            p_dict["error"] = _sanitize_error_paths(p.error, Path(p.path))
        sanitized_excel_profiles.append(p_dict)

    safe_docx_err = _sanitize_error_paths(docx_report.error, docx_target) if docx_report is not None else None
    pack: dict[str, object] = {
        "gate": gate,
        "cmd_receipt": cmd_receipt,
        "docx_hygiene": (
            {
                "path": docx_target.name if docx_target is not None else Path(docx_report.path).name,
                "status": "ERROR" if docx_report.error else ("REVIEW" if docx_report.findings else "PASS"),
                "counts": docx_report.counts.to_dict(),
                "findings": [f.to_dict() for f in docx_report.findings],
                "brief_items": [b.to_dict() for b in docx_report.brief_items],
                "error": safe_docx_err,
            }
            if docx_report is not None
            else ({"path": docx_target.name, "status": "SKIPPED", "error": None} if docx_target is not None else None)
        ),
        "table_totals_index": totals_index,
        "consistency": {
            "path": report_path.name,
            "pair": pair_path.name if pair_path else None,
            "status": "ERROR" if cons_err else ("REVIEW" if cons_mod.has_blocking_findings(cons_findings) else "PASS"),
            "date_windows": [w.to_dict() for w in doc.date_windows] if doc is not None else [],
            "findings": [f.to_dict() for f in cons_findings],
            "grouped": grouped_cons,
            "error": safe_cons_err,
        },
        "excel_profiles": sanitized_excel_profiles,
        "brief_stats": brief_stats,
    }
    return pack, brief_text


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", help="Primary report path (.md or .docx)")
    parser.add_argument("--pair", type=str, default=None, help="Paired .docx (or .md) deliverable")
    parser.add_argument(
        "--excel",
        "--data",
        dest="excel",
        action="extend",
        nargs="*",
        default=[],
        help="Source tabular data path(s) (.xlsx/.xls/.csv/.tsv)",
    )
    parser.add_argument("--brief-limit", type=int, default=6000, help="Hard character cap for brief output")
    parser.add_argument("--clean-draft", action="store_true", help="Enable strict clean-draft DOCX checks")
    parser.add_argument("--out-json", type=str, default=None, help="Optional path to write audit_pack.json")
    parser.add_argument("--out-brief", type=str, default=None, help="Optional path to write audit_brief.md")
    args = parser.parse_args()

    pack, brief = build_audit_pack(
        Path(args.report),
        pair_path=Path(args.pair) if args.pair else None,
        excel_paths=[Path(x) for x in args.excel],
        brief_limit=args.brief_limit,
        clean_draft=args.clean_draft,
    )
    if args.out_json:
        Path(args.out_json).write_text(json.dumps(pack, ensure_ascii=False, indent=2), encoding="utf-8")
    if args.out_brief:
        Path(args.out_brief).write_text(brief, encoding="utf-8")
    print(brief)
    has_err = pack["consistency"]["status"] == "ERROR" or (
        pack["docx_hygiene"] is not None and pack["docx_hygiene"]["status"] == "ERROR"
    )
    if has_err:
        sys.exit(2)


if __name__ == "__main__":
    main()
