# ip-report-delivery-audit（知识产权报告交付前只读终审技能）

`ip-report-delivery-audit` 是一个面向中文知识产权分析报告的 Agent Skill，用于对统计监测、预审分析、专利导航、企业专利资产尽调及 FTO 排查报告执行**严格只读**的交付前终审。重点覆盖跨表算术勾稽、Markdown 与 Word 双稿一致、Excel/CSV/TSV 源数据台账复算、两阶段跨上下文独立盲审与 Top-5 摘要原子独立抽核，绝不修改原稿，也不做文风润色。

## 核心能力

- **绝对只读与零路径泄露**：终审前后核验全部输入文件 SHA-256 一致，仅写出 `复核意见.md`；命令回执与脱敏报告仅使用文件名（basename），自动拦截个人账号指纹、硬件 ID 与本机路径明文。
- **Stage 0 确定性预检与卸载**：[scripts/build_audit_pack.py](scripts/build_audit_pack.py) 单条命令汇总结构门控（Tier S/M/L）、表内合计与跨表指标冲突预检、摘要未入表数字索引、MD/DOCX 表头指纹对齐与逐格数值漂移检查（自动排除封面布局表）、动态多列非满年同比检查以及 Excel/CSV/TSV 源台账画像。
- **四体裁证伪微清单**：[references/genre-checklists.md](references/genre-checklists.md) 按预审与区域统计、FTO 自由实施排查、专利导航、企业专利资产尽调四类体裁按需单段加载，精准拦截 18 个月公开滞后误判、共同申请人重复计数、PTA/PTE 漏核、2021-06-01 前外观设计 10/15 年保护期混淆与质押次数/件数混用等高发实质缺陷。
- **两阶段独立盲审 + Top-5 原子独立抽核**：[references/review-protocol.md](references/review-protocol.md) 规定 Tier M/L 先由 Stage 1 发现者输出紧凑候选，再交独立隔离上下文的 Stage 2 盲审员逐条回读验真并脱离候选表独立抽核摘要前 5 条核心定量/全称断言，打破单点漏检盲区。
- **单包独立运行与可选联动**：坚持单一真相源，DOCX 元数据卫生检查脚本保留在兄弟技能 [ip-text-editor](https://github.com/Minervaowl7/ip-text-editor) 中。独立部署时自动打印显式 `DOCX_HYGIENE_SKIPPED` 降级提示并正常完成其余检查；配置同级 `ip-text-editor` 目录或设置 `IP_TEXT_EDITOR_DIR` 环境变量即可启用完整 DOCX 净稿与非域隐藏文字（`w:vanish`）检查。

## 安装与使用

```bash
git clone https://github.com/Minervaowl7/ip-report-delivery-audit.git
```

将本目录放入兼容 Agent Skills 规范的全局或项目级 `skills/ip-report-delivery-audit/` 目录即可由宿主自动发现。如需同时启用 DOCX 元数据与隐藏文字检查，将 [ip-text-editor](https://github.com/Minervaowl7/ip-text-editor) 放在同一父目录下，或设置环境变量 `IP_TEXT_EDITOR_DIR`。

## 目录结构

- [SKILL.md](SKILL.md)：技能主入口，定义只读边界、Stage 0 门控路由、体裁微清单与脱敏规范。
- [agents/openai.yaml](agents/openai.yaml)：宿主界面展示名称与默认提示词配置。
- [references/review-protocol.md](references/review-protocol.md)：Stage 1 发现者与 Stage 2 独立盲审直出协议、Top-5 原子抽核与 `复核意见.md` 模板。
- [references/genre-checklists.md](references/genre-checklists.md)：预审/统计、FTO、专利导航、专利资产尽调四类证伪微清单。
- [scripts/build_audit_pack.py](scripts/build_audit_pack.py)：Stage 0 统一预检与硬字符预算压缩简报入口。
- [scripts/check_report_consistency.py](scripts/check_report_consistency.py)：Markdown/DOCX 算术勾稽、双稿逐格比对、非满年同比、术语漂移与表合计索引脚本。
- [scripts/profile_excel_sources.py](scripts/profile_excel_sources.py)：Excel（`.xlsx`/`.xlsm`；旧版 `.xls` 优先借可选 `pandas`/读取器解析，不可用时显式跳过）与 CSV/TSV（多编码流式读取）源台账画像与脏值排查脚本。
- [tests/test_audit_skill.py](tests/test_audit_skill.py)：技能结构、体积预算、零平台耦合、脱敏防泄露、独立降级运行及全部规则行为的自动化回归测试。

## 命令行校验与测试

对主报告（可选配对 `.docx` 与一个或多个 `.xlsx`/`.xls`/`.csv`/`.tsv` 源台账）运行 Stage 0 预检简报（支持 `--brief-limit`、`--out-brief`、`--out-json`）：

```bash
python -X utf8 scripts/build_audit_pack.py <主报告.md或.docx> --pair <配对.docx> --excel <台账1.xlsx或.csv> --clean-draft
```

单独运行结构一致性检查（支持 `--brief`/`--json`）或源台账画像（默认输出简报，支持 `--max-cols`/`--json`）：

```bash
python -X utf8 scripts/check_report_consistency.py <报告.md或.docx> --pair <配对.docx> --brief
python -X utf8 scripts/profile_excel_sources.py <台账.xlsx或.csv>
```

运行全部单元测试（依赖 Python 3.10+ 与 `openpyxl`）：

```bash
python -X utf8 -m unittest discover -s tests -v
```

## 许可证

本项目采用 [MIT + NO CLAUDE License (MITNC-1.0)](LICENSE) 协议发布（源码可用，在标准 MIT 权限基础上明确排除 Anthropic / Claude 相关主体与系统使用）。
