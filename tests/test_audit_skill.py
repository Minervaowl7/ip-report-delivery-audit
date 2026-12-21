from __future__ import annotations

import base64
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.sax.saxutils import escape
from zipfile import ZipFile

import openpyxl

SKILL_DIR = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = SKILL_DIR / "scripts"
SCRIPT_PATH = SCRIPTS_DIR / "check_report_consistency.py"
EXCEL_SCRIPT_PATH = SCRIPTS_DIR / "profile_excel_sources.py"
PACK_SCRIPT_PATH = SCRIPTS_DIR / "build_audit_pack.py"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import build_audit_pack as bap  # noqa: E402
import check_report_consistency as crc  # noqa: E402
import profile_excel_sources as pes  # noqa: E402

CONTENT_TYPES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""

ROOT_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CORE_NS_CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
CORE_NS_DC = "http://purl.org/dc/elements/1.1/"
CUSTOM_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


def _docx_paragraph_xml(text: str, heading_level: int | None = None) -> str:
    p_pr = ""
    if heading_level is not None:
        p_pr = f'<w:pPr><w:pStyle w:val="Heading{heading_level}"/></w:pPr>'
    return f"<w:p>{p_pr}<w:r><w:t>{escape(text)}</w:t></w:r></w:p>"


def _docx_table_xml(headers: list[str], rows: list[list[str]]) -> str:
    all_rows = [headers, *rows]
    tr_xml: list[str] = []
    for row in all_rows:
        cells = "".join(
            f"<w:tc><w:p><w:r><w:t>{escape(cell)}</w:t></w:r></w:p></w:tc>"
            for cell in row
        )
        tr_xml.append(f"<w:tr>{cells}</w:tr>")
    return f"<w:tbl>{''.join(tr_xml)}</w:tbl>"


def write_docx(
    path: Path,
    blocks: list[tuple[str, object]],
    *,
    charts: list[int] | None = None,
    media_images: list[str] | None = None,
    hidden_text: str | None = None,
    creator: str | None = None,
    custom_props: list[tuple[str, str]] | None = None,
) -> Path:
    body_parts: list[str] = []
    for kind, payload in blocks:
        if kind == "h1":
            body_parts.append(_docx_paragraph_xml(str(payload), heading_level=1))
        elif kind == "h2":
            body_parts.append(_docx_paragraph_xml(str(payload), heading_level=2))
        elif kind == "p":
            body_parts.append(_docx_paragraph_xml(str(payload)))
        elif kind == "table":
            headers, rows = payload
            body_parts.append(_docx_table_xml(headers, rows))
        elif kind == "cover_box":
            body_parts.append(_docx_table_xml([str(payload)], []))
        else:
            raise ValueError(f"Unknown block kind: {kind}")

    if hidden_text is not None:
        body_parts.append(f"<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>{escape(hidden_text)}</w:t></w:r></w:p>")

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}"><w:body>{"".join(body_parts)}</w:body></w:document>'
    )
    with ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", ROOT_RELS_XML)
        zf.writestr("word/document.xml", doc_xml)
        for idx, ser_count in enumerate(charts or [], 1):
            sers = "".join("<c:ser/>" for _ in range(ser_count))
            chart_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<c:chartSpace xmlns:c="{C_NS}"><c:chart><c:plotArea><c:barChart>{sers}</c:barChart></c:plotArea></c:chart></c:chartSpace>'
            )
            zf.writestr(f"word/charts/chart{idx}.xml", chart_xml)
        for img_name in media_images or []:
            zf.writestr(f"word/media/{img_name}", b"\x89PNG\r\n\x1a\n")
        if creator is not None:
            core_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<cp:coreProperties xmlns:cp="{CORE_NS_CP}" xmlns:dc="{CORE_NS_DC}">'
                f"<dc:creator>{escape(creator)}</dc:creator>"
                "</cp:coreProperties>"
            )
            zf.writestr("docProps/core.xml", core_xml)
        if custom_props:
            prop_xml = "".join(
                f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{pid}" name="{escape(k)}">'
                f"<vt:lpwstr>{escape(v)}</vt:lpwstr></property>"
                for pid, (k, v) in enumerate(custom_props, 2)
            )
            custom_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Properties xmlns="{CUSTOM_NS}" xmlns:vt="{VT_NS}">{prop_xml}</Properties>'
            )
            zf.writestr("docProps/custom.xml", custom_xml)
    return path


def render_markdown(blocks: list[tuple[str, object]]) -> str:
    lines: list[str] = []
    for kind, payload in blocks:
        if kind == "h1":
            lines.append(f"# {payload}")
            lines.append("")
        elif kind == "h2":
            lines.append(f"## {payload}")
            lines.append("")
        elif kind == "p":
            lines.append(str(payload))
            lines.append("")
        elif kind == "table":
            headers, rows = payload
            lines.append("| " + " | ".join(headers) + " |")
            lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
            for row in rows:
                lines.append("| " + " | ".join(row) + " |")
            lines.append("")
        else:
            raise ValueError(f"Unknown block kind: {kind}")
    return "\n".join(lines)


def run_cli(
    script: Path,
    *args: str,
    env: dict[str, str] | None = None,
) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(script), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
        check=False,
    )


def _github_anchor(heading: str) -> str:
    slug = re.sub(r"[^\w\u4e00-\u9fff\-\s]", "", heading.strip().lower())
    return re.sub(r"\s+", "-", slug)


class SkillStructureTest(unittest.TestCase):
    def test_skill_frontmatter_scripts_and_single_source_of_truth(self) -> None:
        skill_md = SKILL_DIR / "SKILL.md"
        self.assertTrue(skill_md.is_file(), "SKILL.md must exist")
        for script in (SCRIPT_PATH, EXCEL_SCRIPT_PATH, PACK_SCRIPT_PATH):
            self.assertTrue(script.is_file(), f"Missing script: {script.name}")
        self.assertFalse(
            (SCRIPTS_DIR / "check_docx_metadata.py").exists(),
            "check_docx_metadata.py must stay in sibling ip-text-editor skill, not copied here",
        )

        content = skill_md.read_text(encoding="utf-8")
        fm_match = re.match(r"^---\r?\n(.*?)\r?\n---", content, re.DOTALL)
        self.assertIsNotNone(fm_match, "SKILL.md must start with YAML frontmatter")
        frontmatter = fm_match.group(1)
        self.assertRegex(frontmatter, r"(?m)^name:\s*ip-report-delivery-audit\s*$")
        self.assertRegex(frontmatter, r"(?m)^description:\s*\S+")

    def test_skill_md_token_and_char_budget(self) -> None:
        content = (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8")
        self.assertLessEqual(
            len(content),
            4800,
            f"SKILL.md exceeded 4,800 char cap: {len(content)} chars",
        )
        try:
            import tiktoken
        except ImportError:
            return
        enc = tiktoken.get_encoding("cl100k_base")
        tokens = len(enc.encode(content))
        self.assertLessEqual(
            tokens,
            1800,
            f"SKILL.md exceeded 1,800 cl100k_base token cap: {tokens} tokens",
        )

    def test_zero_vendor_or_platform_coupling_in_docs(self) -> None:
        forbidden = re.compile(
            r"\b(?:invoke_subagent|send_message|edit_file|read_file|run_command|"
            r"hydrogen|neon|flash|pro|inherit)\b"
            r"|gemini-4-|\bgemini\b|Model\s*:\s*[\"']?(?:flash|pro|inherit)",
            re.IGNORECASE,
        )
        doc_files = [
            SKILL_DIR / "SKILL.md",
            SKILL_DIR / "references" / "review-protocol.md",
            SKILL_DIR / "references" / "genre-checklists.md",
        ]
        for path in doc_files:
            self.assertTrue(path.is_file(), f"Missing doc: {path}")
            text = path.read_text(encoding="utf-8")
            hits = forbidden.findall(text)
            self.assertEqual(hits, [], f"Vendor/platform coupling in {path.name}: {hits}")

    def test_all_markdown_links_and_anchors_resolve(self) -> None:
        doc_files = [
            SKILL_DIR / "SKILL.md",
            *sorted((SKILL_DIR / "references").rglob("*.md")),
        ]
        skill_links = re.findall(r"\[[^\]]+\]\(([^)]+)\)", (SKILL_DIR / "SKILL.md").read_text(encoding="utf-8"))
        self.assertIn("references/review-protocol.md", skill_links)
        self.assertIn("references/genre-checklists.md", skill_links)

        for doc_path in doc_files:
            text = doc_path.read_text(encoding="utf-8")
            for target in re.findall(r"\[[^\]]+\]\(([^)]+)\)", text):
                if target.startswith(("http://", "https://", "mailto:")):
                    continue
                rel_part, _, anchor = target.partition("#")
                resolved = doc_path if not rel_part else (doc_path.parent / rel_part).resolve()
                self.assertTrue(resolved.is_file(), f"Broken link in {doc_path.name}: {target}")
                if anchor:
                    headings = [
                        _github_anchor(m.group(1))
                        for m in re.finditer(r"(?m)^#{1,6}\s+(.+)$", resolved.read_text(encoding="utf-8"))
                    ]
                    self.assertIn(anchor.lower(), headings, f"Broken anchor in {doc_path.name}: {target}")

    def test_no_hardcoded_user_home_paths(self) -> None:
        forbidden = re.compile(r"(?:[A-Za-z]:[\\/]+Users[\\/]|/Users/|/home/)")
        scan_files = [
            SKILL_DIR / "SKILL.md",
            *sorted((SKILL_DIR / "references").rglob("*.md")),
            *sorted(SCRIPTS_DIR.rglob("*.py")),
        ]
        for path in scan_files:
            text = path.read_text(encoding="utf-8")
            self.assertIsNone(forbidden.search(text), f"Hardcoded user home path found in {path.name}")


class AuditRulesBehaviorTest(unittest.TestCase):
    def _audit_both_formats(
        self, blocks: list[tuple[str, object]]
    ) -> tuple[list[crc.AuditFinding], list[crc.AuditFinding]]:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            md_path = root / "report.md"
            docx_path = root / "report.docx"
            md_path.write_text(render_markdown(blocks), encoding="utf-8")
            write_docx(docx_path, blocks)
            md_findings = crc.audit_document(crc.extract_document(md_path))
            docx_findings = crc.audit_document(crc.extract_document(docx_path))
            return md_findings, docx_findings

    def test_rule1_count_sums_positive_and_negative(self) -> None:
        bad_blocks: list[tuple[str, object]] = [
            ("h1", "报告"),
            (
                "table",
                (
                    ["分类", "数量", "授权量", "授权率"],
                    [
                        ["发明", "1,000", "500", "50.0%"],
                        ["实用新型", "200", "100", "50.0%"],
                        ["合计", "1,250", "600", "50.0%"],
                    ],
                ),
            ),
            (
                "table",
                (
                    ["区域", "案件量"],
                    [
                        ["A区", "30"],
                        ["B区", "40"],
                        ["总计", "80"],
                    ],
                ),
            ),
        ]
        md_f, docx_f = self._audit_both_formats(bad_blocks)
        for findings in (md_f, docx_f):
            self.assertEqual([f.rule for f in findings], ["count-sum-mismatch", "count-sum-mismatch"])
            self.assertTrue(all(f.severity == "high" for f in findings))

        good_blocks: list[tuple[str, object]] = [
            ("h1", "报告"),
            (
                "table",
                (
                    ["类型", "受理量", "占比", "同比", "授权率", "授权周期均值（天）", "授权周期中位数（天）"],
                    [
                        ["发明", "1,200", "60.0%", "+10.0%", "55.0%", "78.5", "70.0"],
                        ["实用新型", "800", "40.0%", "-", "60.0%", "21.0", "19.0"],
                        ["合计", "2,000", "100.0%", "-", "57.0%", "-", "-"],
                    ],
                ),
            ),
        ]
        md_clean, docx_clean = self._audit_both_formats(good_blocks)
        self.assertEqual(md_clean, [])
        self.assertEqual(docx_clean, [])

    def test_rule2_percentage_sums_rounding_tolerance(self) -> None:
        bad_blocks: list[tuple[str, object]] = [
            ("h1", "占比错误"),
            (
                "table",
                (
                    ["类型", "数量", "占比"],
                    [
                        ["甲", "40", "40.0%"],
                        ["乙", "40", "40.0%"],
                        ["丙", "20", "21.2%"],
                        ["合计", "100", "100.0%"],
                    ],
                ),
            ),
            (
                "table",
                (
                    ["分档", "数量", "比例"],
                    [
                        ["高", "50", "50.00%"],
                        ["低", "50", "50.05%"],
                        ["合计", "100", "100.00%"],
                    ],
                ),
            ),
        ]
        md_f, docx_f = self._audit_both_formats(bad_blocks)
        for findings in (md_f, docx_f):
            self.assertEqual(
                [f.rule for f in findings],
                ["pct-sum-exceeds-rounding-tol", "pct-sum-exceeds-rounding-tol"],
            )
            self.assertTrue(all(f.severity == "high" for f in findings))

        valid_rounding_blocks: list[tuple[str, object]] = [
            ("h1", "正常舍入尾差"),
            (
                "table",
                (
                    ["产业领域", "数量", "占比"],
                    [
                        ["高端装备制造", "8,215", "43.2%"],
                        ["新一代信息技术", "7,647", "40.2%"],
                        ["生物医药", "3,174", "16.7%"],
                        ["合计", "19,036", "100.0%"],
                    ],
                ),
            ),
            (
                "table",
                (
                    ["方向", "数量", "占比"],
                    [
                        ["一", "10", "33.3%"],
                        ["二", "10", "33.3%"],
                        ["三", "10", "33.3%"],
                        ["合计", "30", "100.0%"],
                    ],
                ),
            ),
        ]
        md_clean, docx_clean = self._audit_both_formats(valid_rounding_blocks)
        self.assertEqual(md_clean, [])
        self.assertEqual(docx_clean, [])

    def test_rule3_duplicate_distribution_tables(self) -> None:
        conflict_blocks: list[tuple[str, object]] = [
            ("h1", "重名分布表冲突"),
            ("h2", "五、创新主体"),
            (
                "table",
                (
                    ["主体类型", "数量", "占比"],
                    [
                        ["民营企业", "60", "60.0%"],
                        ["外资企业", "30", "30.0%"],
                        ["国有企业", "10", "10.0%"],
                        ["合计", "100", "100.0%"],
                    ],
                ),
            ),
            ("h2", "七、备案企业"),
            (
                "table",
                (
                    ["主体类型", "企业数", "占比"],
                    [
                        ["内资民营企业", "70", "70.0%"],
                        ["外商投资企业", "20", "20.0%"],
                        ["港澳台投资企业", "10", "10.0%"],
                        ["合计", "100", "100.0%"],
                    ],
                ),
            ),
        ]
        md_f, docx_f = self._audit_both_formats(conflict_blocks)
        self.assertEqual([f.rule for f in md_f], ["duplicate-table-scope-conflict"])
        self.assertEqual(md_f[0].severity, "medium")
        self.assertEqual([f.rule for f in docx_f], ["duplicate-table-scope-conflict"])
        self.assertEqual(docx_f[0].location, "table#2")

        non_conflict_blocks: list[tuple[str, object]] = [
            ("h1", "合法同列头表"),
            (
                "table",
                (
                    ["产业领域", "数量", "占比"],
                    [
                        ["高端装备制造", "50", "50.0%"],
                        ["新一代信息技术", "50", "50.0%"],
                        ["合计", "100", "100.0%"],
                    ],
                ),
            ),
            (
                "table",
                (
                    ["产业领域", "企业数", "占比"],
                    [
                        ["高端装备制造", "30", "60.0%"],
                        ["新一代信息技术", "20", "40.0%"],
                        ["合计", "50", "100.0%"],
                    ],
                ),
            ),
            (
                "table",
                (
                    ["类别", "数量", "占比"],
                    [["上市企业", "10", "50.0%"], ["高校", "10", "50.0%"], ["合计", "20", "100.0%"]],
                ),
            ),
            (
                "table",
                (
                    ["类别", "数量", "占比"],
                    [["发明", "15", "75.0%"], ["外观", "5", "25.0%"], ["合计", "20", "100.0%"]],
                ),
            ),
            (
                "table",
                (
                    ["重点企业", "申请量"],
                    [["甲公司", "12"], ["乙公司", "8"]],
                ),
            ),
            (
                "table",
                (
                    ["重点企业", "授权量"],
                    [["丙公司", "9"], ["丁公司", "6"]],
                ),
            ),
        ]
        md_clean, docx_clean = self._audit_both_formats(non_conflict_blocks)
        self.assertEqual(md_clean, [])
        self.assertEqual(docx_clean, [])

    def test_rule4_partial_year_yoy_end_and_start_bounds(self) -> None:
        partial_end_bad: list[tuple[str, object]] = [
            ("h1", "年度趋势"),
            ("p", "统计区间为 2021 年 11 月 25 日至 2026 年 11 月 25 日，按受理日统计。"),
            (
                "table",
                (
                    ["年度", "受理量", "占比", "受理量同比"],
                    [
                        ["2021", "186", "1.0%", "-"],
                        ["2022", "1,683", "8.8%", "-"],
                        ["2025", "4,616", "24.2%", "+22.6%"],
                        ["2026", "5,900", "31.0%", "+27.8%"],
                    ],
                ),
            ),
        ]
        md_f, docx_f = self._audit_both_formats(partial_end_bad)
        for findings in (md_f, docx_f):
            blocking = [f for f in findings if f.severity != "info"]
            self.assertEqual([f.rule for f in blocking], ["partial-year-yoy-vs-full-year"])
            self.assertEqual(blocking[0].severity, "high")
            self.assertIn("table-year-gap", [f.rule for f in findings if f.severity == "info"])

        partial_start_bad: list[tuple[str, object]] = [
            ("h1", "首年不完整同比"),
            ("p", "统计区间为2021年11月25日至2025年12月31日。"),
            (
                "table",
                (
                    ["年份", "受理量", "同比"],
                    [
                        ["2021", "186", "-"],
                        ["2022", "1,683", "+804.8%"],
                    ],
                ),
            ),
        ]
        md_s, docx_s = self._audit_both_formats(partial_start_bad)
        for findings in (md_s, docx_s):
            self.assertEqual([f.rule for f in findings], ["partial-year-yoy-vs-full-year"])

        comparable_yoy_no_footnote: list[tuple[str, object]] = [
            ("h1", "同期可比同比"),
            ("p", "统计区间为 2021 年 11 月 25 日至 2026 年 11 月 25 日。"),
            (
                "table",
                (
                    ["年度", "受理量", "占比", "受理量同比"],
                    [
                        ["2021", "186", "1.0%", "-"],
                        ["2022", "1,683", "8.8%", "-"],
                        ["2025", "4,616", "24.2%", "+22.6%"],
                        ["2026", "5,900", "31.0%", "+44.7%"],
                    ],
                ),
            ),
        ]
        md_ok, docx_ok = self._audit_both_formats(comparable_yoy_no_footnote)
        self.assertFalse(crc.has_blocking_findings(md_ok))
        self.assertFalse(crc.has_blocking_findings(docx_ok))
        self.assertEqual([f.rule for f in md_ok], ["table-year-gap"])
        self.assertEqual([f.rule for f in docx_ok], ["table-year-gap"])

        full_calendar_window: list[tuple[str, object]] = [
            ("h1", "完整自然年"),
            ("p", "统计区间为2021年1月1日至2026年12月31日。"),
            (
                "table",
                (
                    ["年度", "受理量", "同比"],
                    [
                        ["2025", "4,616", "-"],
                        ["2026", "5,900", "+27.8%"],
                    ],
                ),
            ),
        ]
        md_full, docx_full = self._audit_both_formats(full_calendar_window)
        self.assertEqual(md_full, [])
        self.assertEqual(docx_full, [])

    def test_rule5_defined_term_variants(self) -> None:
        leak_blocks: list[tuple[str, object]] = [
            ("h1", "术语核验"),
            ("p", "口径说明：“正式申请”指已取得申请号的案件。"),
            (
                "table",
                (
                    ["案件状态", "数量"],
                    [
                        ["授权案件", "90"],
                        ["尚未进入正式审查", "10"],
                    ],
                ),
            ),
            ("p", "部分案件因主动撤回未能进入正式审查。"),
        ]
        md_f, docx_f = self._audit_both_formats(leak_blocks)
        for findings in (md_f, docx_f):
            self.assertEqual(len(findings), 2)
            self.assertTrue(all(f.rule == "defined-term-variant-leak" for f in findings))
            self.assertTrue(all(f.severity == "medium" for f in findings))

        clean_defined: list[tuple[str, object]] = [
            ("h1", "术语一致"),
            ("p", "口径说明：“正式申请”指已取得申请号的案件。"),
            ("table", (["案件状态", "数量"], [["尚未进入正式申请", "10"]])),
            ("p", "上述案件均尚未进入正式申请。"),
        ]
        self.assertEqual(self._audit_both_formats(clean_defined), ([], []))

        no_intro_definition: list[tuple[str, object]] = [
            ("h1", "未界定术语"),
            ("p", "本报告汇总常规审查进度。"),
            ("p", "部分案件尚未进入正式审查。"),
        ]
        self.assertEqual(self._audit_both_formats(no_intro_definition), ([], []))

    def test_rule6_raw_db_labels(self) -> None:
        raw_blocks: list[tuple[str, object]] = [
            ("h1", "原始字段残留"),
            (
                "table",
                (
                    ["标签", "数量"],
                    [
                        ["上市企业", "10"],
                        ["（空）", "2"],
                        ["(空)", "1"],
                        ["None", "1"],
                        ["NaN", "1"],
                    ],
                ),
            ),
        ]
        md_f, docx_f = self._audit_both_formats(raw_blocks)
        for findings in (md_f, docx_f):
            rules = [f.rule for f in findings]
            self.assertEqual(rules.count("raw-db-header-leak"), 1)
            self.assertEqual(rules.count("raw-null-row-label"), 4)
            self.assertTrue(all(f.severity == "low" for f in findings))

        clean_blocks: list[tuple[str, object]] = [
            ("h1", "已清洗表头"),
            ("table", (["重点类别", "数量"], [["上市企业", "10"], ["未填报", "2"]])),
        ]
        self.assertEqual(self._audit_both_formats(clean_blocks), ([], []))

    def test_multi_window_past_1500_rounding_illegal_date_and_etl_narrowing(self) -> None:
        filler = "背景介绍正文内容用于拉长文档字符数超过一千五百字。" * 80
        md_text = (
            "# 深度规则回归测试\n\n"
            f"{filler}\n\n"
            "## 1.3 数据检索与统计口径\n\n"
            "本报告数据统计截至 2026-06-15。“正式申请”指已取得申请号的案件。"
            "因四舍五入，分项占比之和与 100.0% 略有尾差。\n\n"
            "因此 2019 年及以后的专利年度申请数据存在一定失真，研究中予以剔除。\n\n"
            "## 二、年度趋势与台账情况\n\n"
            "| 年度 | 数量 | 同比 |\n| --- | ---: | ---: |\n"
            "| 2025 | 100 | - |\n| 2026 | 120 | +20.0% |\n\n"
            "（注：因四舍五入，分项占比之和与 100.0% 略有尾差。）\n\n"
            "部分案件尚未进入正式审查。台账将 18 条误写为 2026/6/31 及 2月30日 的日期核正；"
            "闰年 2024-02-29 合法。认定 2024 年 12 月登记不实，予以剔除。\n"
        )
        doc = crc.extract_markdown("regression.md", md_text)
        findings = crc.audit_document(doc)
        rules = [f.rule for f in findings]

        self.assertIn("partial-year-yoy-vs-full-year", rules)
        self.assertIn("defined-term-variant-leak", rules)
        self.assertEqual(rules.count("redundant-rounding-footnote"), 1)

        illegal_dates = [f.detail for f in findings if f.rule == "illegal-calendar-date"]
        self.assertEqual(len(illegal_dates), 2)
        self.assertTrue(any("2026/6/31" in d for d in illegal_dates))
        self.assertTrue(any("2月30日" in d for d in illegal_dates))
        self.assertFalse(any("2024-02-29" in d for d in illegal_dates))

        etl_hits = [f for f in findings if f.rule == "internal-etl-leakage"]
        self.assertEqual(len(etl_hits), 1)
        self.assertIn("登记不实，予以剔除", etl_hits[0].detail)

    def test_md_docx_chart_parity_and_cover_box_exclusion(self) -> None:
        md_text = (
            "# 专利导航报告\n\n"
            "正文概况说明。\n\n"
            "| 类别 | 数量 |\n| --- | ---: |\n| 发明 | 10 |\n| 合计 | 10 |\n\n"
            "**图1 年度申请趋势**\n\n"
            "| 年度 | 数量 |\n| --- | ---: |\n| 2024 | 4 |\n| 2025 | 6 |\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            md_path = root / "nav.md"
            md_path.write_text(md_text, encoding="utf-8")

            good_docx = write_docx(
                root / "good.docx",
                [
                    ("cover_box", "封面标题框（1列表格应自动排除）"),
                    ("h1", "专利导航报告"),
                    ("p", "正文概况说明。"),
                    ("table", (["类别", "数量"], [["发明", "10"], ["合计", "10"]])),
                ],
                charts=[1],
            )
            _, pair_good, f_good, err = crc.scan_target_detailed(md_path, pair_path=good_docx)
            self.assertIsNone(err)
            self.assertEqual(pair_good.docx_layout_table_count, 1)
            self.assertEqual(f_good, [])

            empty_chart_docx = write_docx(
                root / "empty_chart.docx",
                [
                    ("h1", "专利导航报告"),
                    ("p", "正文概况说明。"),
                    ("table", (["类别", "数量"], [["发明", "10"], ["合计", "10"]])),
                ],
                charts=[0],
            )
            _, _, f_empty, _ = crc.scan_target_detailed(md_path, pair_path=empty_chart_docx)
            self.assertIn("md-docx-empty-chart", [f.rule for f in f_empty])

            mismatch_docx = write_docx(
                root / "mismatch.docx",
                [("h1", "专利导航报告")],
                charts=[],
            )
            _, _, f_mis, _ = crc.scan_target_detailed(md_path, pair_path=mismatch_docx)
            mis_rules = {f.rule for f in f_mis}
            self.assertIn("md-docx-table-count-mismatch", mis_rules)
            self.assertIn("md-docx-chart-count-mismatch", mis_rules)

    def test_docx_cover_metadata_exclusion_header_alignment_cell_drift_and_media_charts(self) -> None:
        md_text = (
            "# 专利预审监测报告\n\n"
            "正文导语说明。\n\n"
            "## 一、年度情况\n\n"
            "| 年度 | 受理量 | 授权量 |\n| --- | ---: | ---: |\n"
            "| 2024 | 1,200件 | 600 |\n| 2025 | 1,500件 | — |\n\n"
            "## 二、主体分布\n\n"
            "| 主体类型 | 数量 |\n| --- | ---: |\n"
            "| 民营企业 | 60 |\n| 国有企业 | 40 |\n| 合计 | 100 |\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            md_path = root / "report.md"
            md_path.write_text(md_text, encoding="utf-8")

            clean_docx = write_docx(
                root / "clean_cover.docx",
                [
                    ("p", "封面标题"),
                    (
                        "table",
                        (
                            ["委托单位", "某知识产权保护中心"],
                            [
                                ["编制单位", "某知识产权研究院"],
                                ["报告日期", "2026年12月"],
                                ["资料截止日", "2026年11月25日"],
                            ],
                        ),
                    ),
                    ("h1", "专利预审监测报告"),
                    ("p", "正文导语说明。"),
                    ("h2", "一、年度情况"),
                    ("table", (["年度", "受理量", "授权量"], [["2024", "1200件", "600"], ["2025", "1500件", "-"]])),
                    ("h2", "二、主体分布"),
                    ("table", (["主体类型", "数量"], [["民营企业", "60"], ["国有企业", "40"], ["合计", "100"]])),
                ],
            )
            _, pair_clean, f_clean, err = crc.scan_target_detailed(md_path, pair_path=clean_docx)
            self.assertIsNone(err)
            self.assertEqual(pair_clean.docx_layout_table_count, 1)
            self.assertEqual(len(pair_clean.tables), 2)
            self.assertEqual(f_clean, [])

            _, brief_clean = bap.build_audit_pack(md_path, pair_path=clean_docx)
            self.assertIn(
                "PAIR PASS: md_tables=2 md_charts=0 vs docx_tables=2 docx_charts=0 (layout_excl=1, cell_diffs=0)",
                brief_clean,
            )

            drifted_docx = write_docx(
                root / "drifted.docx",
                [
                    ("h1", "专利预审监测报告"),
                    ("h2", "二、主体分布"),
                    ("table", (["主体类型", "数量"], [["民营企业", "65"], ["国有企业", "35"], ["合计", "100"]])),
                ],
            )
            _, _, f_drift, _ = crc.scan_target_detailed(md_path, pair_path=drifted_docx)
            drift_rules = [f.rule for f in f_drift]
            self.assertIn("md-docx-table-count-mismatch", drift_rules)
            cell_drifts = [f for f in f_drift if f.rule == "md-docx-cell-value-mismatch"]
            self.assertEqual(len(cell_drifts), 2)
            self.assertTrue(all(f.severity == "high" for f in cell_drifts))
            self.assertTrue(any("60" in f.detail and "65" in f.detail for f in cell_drifts))

            _, brief_drift = bap.build_audit_pack(md_path, pair_path=drifted_docx)
            self.assertIn("PAIR REVIEW:", brief_drift)
            self.assertIn("cell_diffs=2", brief_drift)

            media_md = root / "media_chart.md"
            media_md.write_text(
                "# 嵌图报告\n\n"
                "| 类别 | 数量 |\n| --- | ---: |\n| 发明 | 10 |\n| 合计 | 10 |\n\n"
                "**图1 年度申请趋势**\n\n"
                "| 年度 | 数量 |\n| --- | ---: |\n| 2024 | 4 |\n| 2025 | 6 |\n",
                encoding="utf-8",
            )
            media_docx = write_docx(
                root / "media_chart.docx",
                [
                    ("h1", "嵌图报告"),
                    ("table", (["类别", "数量"], [["发明", "10"], ["合计", "10"]])),
                ],
                charts=[],
                media_images=["image1.png"],
            )
            _, _, f_media, _ = crc.scan_target_detailed(media_md, pair_path=media_docx)
            self.assertEqual([f.rule for f in f_media], ["md-docx-media-chart-notice"])
            self.assertEqual(f_media[0].severity, "info")
            self.assertFalse(crc.has_blocking_findings(f_media))

            _, brief_media = bap.build_audit_pack(media_md, pair_path=media_docx)
            self.assertIn(
                "PAIR PASS: md_tables=1 md_charts=1 vs docx_tables=1 docx_charts=0 (layout_excl=0, cell_diffs=0)",
                brief_media,
            )
            self.assertIn("md-docx-media-chart-notice", brief_media)

    def test_multi_column_dynamic_yoy_base_matching(self) -> None:
        single_second_col_blocks: list[tuple[str, object]] = [
            ("h1", "多列动态同比匹配"),
            ("p", "统计区间为 2024 年 1 月 1 日至 2026 年 6 月 30 日。"),
            (
                "table",
                (
                    ["年度", "受理量", "授权量", "授权量同比"],
                    [
                        ["2024", "1,000", "300", "-"],
                        ["2025", "1,000", "400", "+33.3%"],
                        ["2026", "1,000", "500", "+25.0%"],
                    ],
                ),
            ),
        ]
        md_f, docx_f = self._audit_both_formats(single_second_col_blocks)
        for findings in (md_f, docx_f):
            self.assertEqual([f.rule for f in findings], ["partial-year-yoy-vs-full-year"])
            self.assertIn("基数列“授权量”", findings[0].detail)

        dual_yoy_blocks: list[tuple[str, object]] = [
            ("h1", "双同比列"),
            ("p", "统计截至 2026 年 6 月 30 日。"),
            (
                "table",
                (
                    ["年度", "受理量", "受理量同比", "授权量", "授权量同比"],
                    [
                        ["2025", "1,000", "-", "400", "-"],
                        ["2026", "600", "-40.0%", "200", "-50.0%"],
                    ],
                ),
            ),
        ]
        md_dual, docx_dual = self._audit_both_formats(dual_yoy_blocks)
        for findings in (md_dual, docx_dual):
            self.assertEqual(len(findings), 2)
            self.assertTrue(any("基数列“受理量”" in f.detail for f in findings))
            self.assertTrue(any("基数列“授权量”" in f.detail for f in findings))

        comparable_blocks: list[tuple[str, object]] = [
            ("h1", "同期可比不误报"),
            ("p", "统计截至 2026 年 6 月 30 日。"),
            (
                "table",
                (
                    ["年度", "受理量", "授权量", "授权量同比"],
                    [
                        ["2025", "1,000", "400", "-"],
                        ["2026", "1,250", "500", "+42.8%"],
                    ],
                ),
            ),
        ]
        self.assertEqual(self._audit_both_formats(comparable_blocks), ([], []))


class ExcelProfilerBehaviorTest(unittest.TestCase):
    def test_merged_cells_dirty_placeholders_dupes_dates_col_cap_and_corrupt_files(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            xlsx_path = root / "ledger.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "台账"
            ws.append(["内部预审案件汇总表（合并标题行）"])
            ws.merge_cells("A1:E1")
            ws.append([])
            headers = ["案件编号", "受理日", "申请号", "备注"] + [f"普通列{i}" for i in range(1, 35)]
            ws.append(headers)
            row1 = ["A001", "2025-05-01", "无", "非日期备注文本"] + ["x"] * 34
            row2 = ["A002", "2026/6/31", "202510000001", "另一条备注"] + ["y"] * 34
            row3 = list(row1)
            ws.append(row1)
            ws.append(row2)
            ws.append(row3)
            wb.save(xlsx_path)

            prof = pes.profile_workbook(xlsx_path, max_cols=30)
            self.assertIsNone(prof.error)
            self.assertEqual(len(prof.sheets), 1)
            sh = prof.sheets[0]
            self.assertEqual(sh.header_row, 3)
            self.assertEqual(sh.data_rows, 3)
            self.assertEqual(sh.total_cols, 38)
            self.assertEqual(sh.omitted_cols, 8)
            self.assertEqual(sh.merged_cells, 1)
            self.assertEqual(sh.duplicate_rows, 1)

            by_name = {c.name: c for c in sh.columns}
            self.assertEqual(by_name["申请号"].dirty_count, 2)
            self.assertEqual(by_name["申请号"].dirty_values.get("无"), 2)
            self.assertEqual(by_name["受理日"].bad_dates_count, 1)
            self.assertEqual(by_name["备注"].bad_dates_count, 0)

            brief = pes.format_profile_brief(prof)
            self.assertIn("[WARN merged_cells=1]", brief)
            self.assertIn("dup_rows=1", brief)
            self.assertIn("omitted_cols=8", brief)

            bad_xls = root / "legacy.xls"
            bad_xls.write_bytes(b"not-an-xls-binary")
            xls_prof = pes.profile_workbook(bad_xls)
            self.assertIsNone(xls_prof.error)
            self.assertTrue(bool(xls_prof.note))

            corrupt_xlsx = root / "broken.xlsx"
            corrupt_xlsx.write_bytes(b"corrupt-zip-bytes")
            corrupt_prof = pes.profile_workbook(corrupt_xlsx)
            self.assertIsNotNone(corrupt_prof.error)

    def test_csv_utf8_sig_gb18030_and_tsv_profiling(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            utf8_csv = root / "cases_utf8.csv"
            utf8_csv.write_bytes(
                (
                    "案件编号,受理日,申请号,备注\r\n"
                    'A001,2025-05-01,无,"第一行\n备注"\r\n'
                    "A002,2026/6/31,N/A,普通备注\r\n"
                    'A001,2025-05-01,无,"第一行\n备注"\r\n'
                ).encode("utf-8-sig")
            )
            prof_u8 = pes.profile_workbook(utf8_csv)
            self.assertIsNone(prof_u8.error)
            self.assertEqual(len(prof_u8.sheets), 1)
            sh_u8 = prof_u8.sheets[0]
            self.assertEqual(sh_u8.header_row, 1)
            self.assertEqual(sh_u8.data_rows, 3)
            self.assertEqual(sh_u8.duplicate_rows, 1)
            cols_u8 = {c.name: c for c in sh_u8.columns}
            self.assertEqual(cols_u8["申请号"].dirty_count, 3)
            self.assertEqual(cols_u8["申请号"].dirty_values.get("无"), 2)
            self.assertEqual(cols_u8["申请号"].dirty_values.get("N/A"), 1)
            self.assertEqual(cols_u8["受理日"].bad_dates_count, 1)

            gb_csv = root / "cases_gb18030.csv"
            gb_csv.write_bytes(
                (
                    "企业名称;备案日期;主体类型\r\n"
                    "华东智造有限公司;2025-02-30;-\r\n"
                    "华东智造有限公司;2025-02-30;-\r\n"
                    "星海生物科技公司;2025-03-15;民营企业\r\n"
                ).encode("gb18030")
            )
            prof_gb = pes.profile_workbook(gb_csv)
            self.assertIsNone(prof_gb.error)
            sh_gb = prof_gb.sheets[0]
            self.assertEqual(sh_gb.data_rows, 3)
            self.assertEqual(sh_gb.duplicate_rows, 1)
            cols_gb = {c.name: c for c in sh_gb.columns}
            self.assertEqual(cols_gb["主体类型"].dirty_count, 2)
            self.assertEqual(cols_gb["备案日期"].bad_dates_count, 2)

            tsv_path = root / "cases.tsv"
            tsv_path.write_text(
                "案件编号\t授权日\t代理机构\n"
                "P01\t2026-04-31\t未知\n"
                "P01\t2026-04-31\t未知\n"
                "P02\t2025-11-20\t明德代理所\n",
                encoding="utf-8",
            )
            prof_tsv = pes.profile_workbook(tsv_path)
            self.assertIsNone(prof_tsv.error)
            sh_tsv = prof_tsv.sheets[0]
            self.assertEqual(sh_tsv.data_rows, 3)
            self.assertEqual(sh_tsv.duplicate_rows, 1)
            cols_tsv = {c.name: c for c in sh_tsv.columns}
            self.assertEqual(cols_tsv["代理机构"].dirty_count, 2)
            self.assertEqual(cols_tsv["授权日"].bad_dates_count, 2)

            cli_res = run_cli(EXCEL_SCRIPT_PATH, str(utf8_csv), str(gb_csv), str(tsv_path))
            self.assertEqual(cli_res.returncode, 0, cli_res.stderr)
            self.assertIn("cases_utf8.csv", cli_res.stdout)
            self.assertIn("cases_gb18030.csv", cli_res.stdout)
            self.assertIn("cases.tsv", cli_res.stdout)


class AuditPackBehaviorTest(unittest.TestCase):
    def test_size_and_data_gate_tiers(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            small_md = root / "small.md"
            small_md.write_text("# 简报\n\n正文内容。\n", encoding="utf-8")

            pack_s, brief_s = bap.build_audit_pack(small_md)
            self.assertEqual(pack_s["gate"]["tier"], "Tier S")
            self.assertIn("GATE: Tier S", brief_s)

            xl_path = root / "src.xlsx"
            wb = openpyxl.Workbook()
            wb.active.append(["编号", "名称"])
            wb.active.append(["1", "甲"])
            wb.save(xl_path)

            pack_m_xl, _ = bap.build_audit_pack(small_md, excel_paths=[xl_path])
            self.assertEqual(pack_m_xl["gate"]["tier"], "Tier M")

            table_heavy_docx = write_docx(
                root / "four_tables.docx",
                [
                    ("h1", "多表简报"),
                    ("table", (["A", "B"], [["1", "2"]])),
                    ("table", (["A", "B"], [["1", "2"]])),
                    ("table", (["A", "B"], [["1", "2"]])),
                    ("table", (["A", "B"], [["1", "2"]])),
                ],
            )
            pack_m_tbl, _ = bap.build_audit_pack(table_heavy_docx)
            self.assertEqual(pack_m_tbl["gate"]["tier"], "Tier M")
            self.assertEqual(pack_m_tbl["gate"]["table_count"], 4)

            huge_md = root / "huge.md"
            huge_md.write_text("# 超长报告\n\n" + ("专利分析正文" * 8000) + "\n", encoding="utf-8")
            pack_l_chars, _ = bap.build_audit_pack(huge_md)
            self.assertEqual(pack_l_chars["gate"]["tier"], "Tier L")

            pack_l_xl, _ = bap.build_audit_pack(small_md, excel_paths=[xl_path] * 6)
            self.assertEqual(pack_l_xl["gate"]["tier"], "Tier L")

    def test_hard_brief_cap_preserves_high_medium_and_excel_alerts(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            noisy_md = root / "noisy.md"
            noisy_md.write_text(
                "# 噪声测试报告\n\n"
                "统计区间为 2021 年 11 月 25 日至 2026 年 11 月 25 日。“正式申请”指已获申请号。\n\n"
                "| 年度 | 受理量 | 同比 |\n| --- | ---: | ---: |\n"
                "| 2025 | 100 | - |\n| 2026 | 120 | +20.0% |\n| 合计 | 999 | - |\n\n"
                "（注：因四舍五入，分项占比之和与 100.0% 略有尾差。）\n\n"
                "部分未进入正式审查，记录 2026/6/31，台账清洗后登记不实，予以剔除。\n",
                encoding="utf-8",
            )
            wide_excels: list[Path] = []
            for idx in range(2):
                xp = root / f"wide_{idx}.xlsx"
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = f"Sheet{idx}"
                cols = ["案件编号", "申请号", "受理日"] + [f"扩展指标列_{i:02d}" for i in range(1, 35)]
                ws.append(cols)
                ws.append(["ID1", "无", "2026/6/31"] + [f"样本值_{i:02d}_长字符串" for i in range(1, 35)])
                ws.append(["ID2", "2025100001", "2025-01-01"] + [f"其他值_{i:02d}_长字符串" for i in range(1, 35)])
                wb.save(xp)
                wide_excels.append(xp)

            for cap in (4000, 6000):
                pack, brief = bap.build_audit_pack(noisy_md, excel_paths=wide_excels, brief_limit=cap)
                stats = pack["brief_stats"]
                self.assertLessEqual(len(brief), cap, f"Brief exceeded {cap} cap: {len(brief)}")
                self.assertEqual(stats["truncated_high"], 0)
                self.assertEqual(stats["truncated_medium"], 0)
                self.assertEqual(stats["truncated_excel_alerts"], 0)
                self.assertGreater(stats["truncated_items"], 0)
                self.assertIn("[TRUNCATED:", brief)

    def test_end_to_end_pii_non_leakage_in_brief_and_pack_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            secret_hwid = "HWID_SECRET_999888777"
            secret_uid = "UID_SECRET_444555666"
            kso_b64 = base64.b64encode(
                json.dumps({"hdid": secret_hwid, "userId": secret_uid}).encode("utf-8")
            ).decode("ascii")
            pii_docx = write_docx(
                root / "pii.docx",
                [
                    ("h1", "脱敏验收测试"),
                    ("p", r"本地工作路径 C:\Users\SecretAnalyst\Desktop\draft.docx"),
                ],
                creator="¿",
                custom_props=[("KSOTemplateDocerSaveRecord", kso_b64)],
            )
            pack, brief = bap.build_audit_pack(pii_docx, clean_draft=True)
            combined = brief + "\n" + json.dumps(pack, ensure_ascii=False)

            for secret in (kso_b64, secret_hwid, secret_uid, "SecretAnalyst", "¿"):
                self.assertNotIn(secret, combined, f"Sensitive value leaked: {secret}")
            if bap._resolve_docx_checker_path() is not None:
                self.assertIn("KSOTemplateDocerSaveRecord(decoded_keys=[hdid,userId],", brief)
                self.assertIn("docx/office-account-id", brief)
                self.assertIn("docx/local-path", brief)
            else:
                self.assertIn("DOCX_HYGIENE_SKIPPED", brief)

    def test_totals_summary_precheck_budget_and_basename_only_cmd_receipt(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            md_path = root / "precheck_report.md"
            docx_path = root / "precheck_report.docx"
            md_content = (
                "# 预审年度报告\n\n"
                "## 执行摘要\n\n"
                "本年度累计受理 1,200 件，发明占比 40.0%，重点监测未入表数字 9,876 件。\n\n"
                "## 一、按类型分布\n\n"
                "| 专利类型 | 受理量 | 占比 |\n| --- | ---: | ---: |\n"
                "| 发明 | 480 | 40.0% |\n| 实用新型 | 720 | 60.0% |\n| 合计 | 1,200 | 100.0% |\n\n"
                "## 二、按区域分布\n\n"
                "| 区域 | 受理量 | 占比 |\n| --- | ---: | ---: |\n"
                "| 高新区 | 650 | 56.5% |\n| 经开区 | 500 | 43.5% |\n| 合计 | 1,150 | 100.0% |\n"
            )
            md_path.write_text(md_content, encoding="utf-8")
            write_docx(
                docx_path,
                [
                    ("h1", "预审年度报告"),
                    ("h2", "执行摘要"),
                    ("p", "本年度累计受理 1,200 件，发明占比 40.0%，重点监测未入表数字 9,876 件。"),
                    ("h2", "一、按类型分布"),
                    ("table", (["专利类型", "受理量", "占比"], [["发明", "480", "40.0%"], ["实用新型", "720", "60.0%"], ["合计", "1,200", "100.0%"]])),
                    ("h2", "二、按区域分布"),
                    ("table", (["区域", "受理量", "占比"], [["高新区", "650", "56.5%"], ["经开区", "500", "43.5%"], ["合计", "1,150", "100.0%"]])),
                ],
                hidden_text="内部草稿隐藏文字",
            )

            wide_csvs: list[Path] = []
            for idx in range(2):
                cp = root / f"wide_{idx}.csv"
                cols = ["案件编号", "申请号", "受理日"] + [f"扩展列_{i:02d}" for i in range(1, 32)]
                r1 = ["ID1", "无", "2026/6/31"] + [f"样本值_{i:02d}_超长占位文本" for i in range(1, 32)]
                r2 = ["ID2", "2025100001", "2025-01-01"] + [f"其他值_{i:02d}_超长占位文本" for i in range(1, 32)]
                cp.write_text(
                    "\n".join([",".join(cols), ",".join(r1), ",".join(r2)]),
                    encoding="utf-8-sig",
                )
                wide_csvs.append(cp)

            home_re = re.compile(r"(?:[A-Za-z]:[\\/]+Users[\\/]|/Users/|/home/)")
            username = os.environ.get("USERNAME") or os.environ.get("USER") or ""

            for cap in (4000, 6000):
                pack, brief = bap.build_audit_pack(
                    md_path,
                    pair_path=docx_path,
                    excel_paths=wide_csvs,
                    brief_limit=cap,
                    clean_draft=True,
                )
                self.assertLessEqual(len(brief), cap, f"Brief exceeded {cap} cap: {len(brief)}")
                self.assertEqual(pack["brief_stats"]["truncated_high"], 0)
                self.assertEqual(pack["brief_stats"]["truncated_medium"], 0)
                self.assertIn(
                    "CMD_RECEIPT: build_audit_pack.py precheck_report.md --pair precheck_report.docx --excel wide_0.csv wide_1.csv --clean-draft",
                    brief,
                )
                self.assertIn(
                    "PAIR PASS: md_tables=2 md_charts=0 vs docx_tables=2 docx_charts=0 (layout_excl=0, cell_diffs=0)",
                    brief,
                )
                self.assertIn("## Table Totals & Summary Pre-Check", brief)
                self.assertIn("跨表“受理量”合计值不同", brief)
                self.assertIn("SUMMARY_NUMS:", brief)
                self.assertIn("9876件", brief)
                if bap._resolve_docx_checker_path() is not None:
                    self.assertIn("- [high] docx/hidden-text", brief)
                else:
                    self.assertIn("DOCX_HYGIENE_SKIPPED", brief)

                combined = brief + "\n" + json.dumps(pack, ensure_ascii=False)
                self.assertIsNone(home_re.search(combined), "Local user-home path leaked into brief/pack")
                if len(username) >= 2:
                    self.assertNotIn(username, combined, "Local username leaked into brief/pack")


class CliContractTest(unittest.TestCase):
    def test_cli_exit_codes_and_json_output(self) -> None:
        clean_blocks: list[tuple[str, object]] = [
            ("h1", "洁净报告"),
            ("p", "统计区间为2021年11月25日至2026年11月25日，“正式申请”指已取得申请号的案件。"),
            (
                "table",
                (
                    ["产业领域", "数量", "占比"],
                    [
                        ["高端装备制造", "8,215", "43.2%"],
                        ["新一代信息技术", "7,647", "40.2%"],
                        ["生物医药", "3,174", "16.7%"],
                        ["合计", "19,036", "100.0%"],
                    ],
                ),
            ),
        ]
        defect_blocks: list[tuple[str, object]] = [
            ("h1", "问题报告"),
            ("table", (["标签", "数量"], [["甲", "10"], ["合计", "99"]])),
        ]

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            clean_md = root / "clean.md"
            clean_docx = root / "clean.docx"
            defect_docx = root / "sub" / "defect.docx"
            defect_docx.parent.mkdir()
            lock_docx = root / "~$locked.docx"
            ignored_txt = root / "notes.txt"

            clean_md.write_text(render_markdown(clean_blocks), encoding="utf-8")
            write_docx(clean_docx, clean_blocks)
            write_docx(defect_docx, defect_blocks)
            lock_docx.write_bytes(b"not a zip lock file")
            ignored_txt.write_text("ignored", encoding="utf-8")

            res_clean_md = run_cli(SCRIPT_PATH, str(clean_md))
            self.assertEqual(res_clean_md.returncode, 0, res_clean_md.stderr)
            self.assertIn("PASS: no structural consistency issues found.", res_clean_md.stdout)

            res_clean_docx = run_cli(SCRIPT_PATH, str(clean_docx))
            self.assertEqual(res_clean_docx.returncode, 0, res_clean_docx.stderr)
            self.assertIn("PASS: no structural consistency issues found.", res_clean_docx.stdout)

            res_defect = run_cli(SCRIPT_PATH, str(defect_docx))
            self.assertEqual(res_defect.returncode, 1)
            self.assertRegex(
                res_defect.stdout,
                r"FINDING \[high\] table#1 \(count-sum-mismatch\):",
            )
            self.assertRegex(
                res_defect.stdout,
                r"FINDING \[low\] table#1 \(raw-db-header-leak\):",
            )

            res_brief = run_cli(SCRIPT_PATH, str(defect_docx), "--brief")
            self.assertEqual(res_brief.returncode, 1)
            self.assertIn("[high] count-sum-mismatch (x1):", res_brief.stdout)

            res_dir_json = run_cli(SCRIPT_PATH, str(root), "--json")
            self.assertEqual(res_dir_json.returncode, 1, res_dir_json.stderr)
            payload = json.loads(res_dir_json.stdout)
            self.assertEqual(payload["status"], "REVIEW")
            scanned_names = [Path(entry["path"]).name for entry in payload["files"]]
            self.assertEqual(scanned_names, ["clean.docx", "clean.md", "defect.docx"])
            defect_entry = next(e for e in payload["files"] if e["path"].endswith("defect.docx"))
            self.assertEqual(defect_entry["status"], "REVIEW")
            self.assertEqual(
                {f["rule"] for f in defect_entry["findings"]},
                {"count-sum-mismatch", "raw-db-header-leak"},
            )

            res_pack = run_cli(PACK_SCRIPT_PATH, str(clean_md), "--pair", str(clean_docx), "--clean-draft")
            self.assertEqual(res_pack.returncode, 0, res_pack.stderr)
            self.assertIn("GATE: Tier S", res_pack.stdout)
            self.assertIn("CONSISTENCY PASS: 0 findings.", res_pack.stdout)

    def test_cli_exit_code_2_on_invalid_inputs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            missing = root / "missing.md"
            unsupported = root / "bad.txt"
            unsupported.write_text("hello", encoding="utf-8")
            bad_zip = root / "corrupt.docx"
            bad_zip.write_bytes(b"not a zip")
            no_doc_xml = root / "empty_pkg.docx"
            with ZipFile(no_doc_xml, "w") as zf:
                zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
            empty_dir = root / "empty_dir"
            empty_dir.mkdir()

            for target in (missing, unsupported, bad_zip, no_doc_xml, empty_dir):
                res = run_cli(SCRIPT_PATH, str(target))
                self.assertEqual(res.returncode, 2, f"Expected rc=2 for {target.name}, got {res.returncode}")

            res_json = run_cli(SCRIPT_PATH, str(missing), "--json")
            self.assertEqual(res_json.returncode, 2)
            payload = json.loads(res_json.stdout)
            self.assertEqual(payload["status"], "ERROR")
            self.assertEqual(payload["files"][0]["status"], "ERROR")
            self.assertTrue(payload["files"][0]["error"])

            res_pack_err = run_cli(PACK_SCRIPT_PATH, str(missing))
            self.assertEqual(res_pack_err.returncode, 2)

    def test_standalone_build_audit_pack_without_sibling_and_env_override(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            isolated_scripts = root / "isolated_skill" / "scripts"
            isolated_scripts.mkdir(parents=True)
            for script in (PACK_SCRIPT_PATH, SCRIPT_PATH, EXCEL_SCRIPT_PATH):
                shutil.copy2(script, isolated_scripts / script.name)

            md_path = root / "sample.md"
            docx_path = root / "sample.docx"
            csv_path = root / "ledger.csv"
            md_path.write_text(
                "# 独立运行测试\n\n"
                "| 类别 | 数量 |\n| --- | ---: |\n| 发明 | 10 |\n| 合计 | 10 |\n",
                encoding="utf-8",
            )
            write_docx(
                docx_path,
                [
                    ("h1", "独立运行测试"),
                    ("table", (["类别", "数量"], [["发明", "10"], ["合计", "10"]])),
                ],
            )
            csv_path.write_text("案件编号,申请号\nA1,无\n", encoding="utf-8-sig")

            out_json_skip = root / "skip.json"
            clean_env = {k: v for k, v in os.environ.items() if k.upper() != "IP_TEXT_EDITOR_DIR"}
            res_skip = run_cli(
                isolated_scripts / "build_audit_pack.py",
                str(md_path),
                "--pair",
                str(docx_path),
                "--data",
                str(csv_path),
                "--clean-draft",
                "--out-json",
                str(out_json_skip),
                env=clean_env,
            )
            self.assertEqual(res_skip.returncode, 0, res_skip.stderr)
            self.assertIn(
                "- [warn] DOCX_HYGIENE_SKIPPED: sibling check_docx_metadata.py not found (set IP_TEXT_EDITOR_DIR to enable)",
                res_skip.stdout,
            )
            self.assertIn("PAIR PASS: md_tables=1 md_charts=0 vs docx_tables=1 docx_charts=0 (layout_excl=0, cell_diffs=0)", res_skip.stdout)
            self.assertIn("## Tabular Source Profiles", res_skip.stdout)
            self.assertIn("dirty=1(无:1)", res_skip.stdout)
            self.assertIn("CMD_RECEIPT: build_audit_pack.py sample.md --pair sample.docx --excel ledger.csv --clean-draft", res_skip.stdout)
            skip_payload = json.loads(out_json_skip.read_text(encoding="utf-8"))
            self.assertEqual(skip_payload["docx_hygiene"]["status"], "SKIPPED")

            sibling_editor_dir = SKILL_DIR.parent / "ip-text-editor"
            if (sibling_editor_dir / "scripts" / "check_docx_metadata.py").is_file():
                override_editor_dir = sibling_editor_dir
            else:
                override_editor_dir = root / "stub_editor"
                stub_scripts = override_editor_dir / "scripts"
                stub_scripts.mkdir(parents=True)
                (stub_scripts / "check_docx_metadata.py").write_text(
                    "from dataclasses import dataclass\n"
                    "class StubCounts:\n"
                    "    prose_chars = 0\n"
                    "    table_cell_chars = 0\n"
                    "    w_data_tbl = 1\n"
                    "    w_charts = 0\n"
                    "    def receipt_line(self, prefix='DOCX PASS'):\n"
                    "        return f'{prefix}: revisions=0 comments=0 highlights=0 hidden_text=0 local_paths=0 unrendered_md=0 w_tbl=1 w_charts=0'\n"
                    "    def to_dict(self):\n"
                    "        return {'revisions': 0, 'comments': 0, 'highlights': 0, 'hidden_text': 0, 'local_paths': 0, 'unrendered_md': 0, 'w_tbl': 1, 'w_charts': 0}\n"
                    "@dataclass(frozen=True)\n"
                    "class StubRes:\n"
                    "    path: str = 'sample.docx'\n"
                    "    status: str = 'PASS'\n"
                    "    error: str | None = None\n"
                    "    counts: object = None\n"
                    "    brief_items: tuple = ()\n"
                    "    findings: tuple = ()\n"
                    "def scan_target_detailed(path, contains, clean_draft=False):\n"
                    "    return StubRes(path=str(path), counts=StubCounts())\n",
                    encoding="utf-8",
                )
            out_json_env = root / "env_override.json"
            override_env = dict(clean_env)
            override_env["IP_TEXT_EDITOR_DIR"] = str(override_editor_dir)
            res_env = run_cli(
                isolated_scripts / "build_audit_pack.py",
                str(md_path),
                "--pair",
                str(docx_path),
                "--excel",
                str(csv_path),
                "--clean-draft",
                "--out-json",
                str(out_json_env),
                env=override_env,
            )
            self.assertEqual(res_env.returncode, 0, res_env.stderr)
            self.assertNotIn("DOCX_HYGIENE_SKIPPED", res_env.stdout)
            self.assertIn("DOCX PASS:", res_env.stdout)
            env_payload = json.loads(out_json_env.read_text(encoding="utf-8"))
            self.assertEqual(env_payload["docx_hygiene"]["status"], "PASS")


if __name__ == "__main__":
    unittest.main()
