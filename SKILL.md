---
name: ip-report-delivery-audit
description: 对知识产权统计、预审、导航、尽调或FTO报告执行独立只读交付前终审、跨表算术勾稽、源数据Excel/CSV/TSV复算及DOCX净稿验收；用于交付终审或 `ip-text-editor` 改稿后第二阶段验收，严格只读不改原稿，不做文风润色。
---

# 知识产权报告交付前只读终审

## 零、硬性边界

1. **绝对只读**：严禁修改报告（`.md`/`.docx`）、上游脚本或源数据（`.xlsx`/`.xls`/`.csv`/`.tsv`），仅输出 `复核意见.md`；终审前后核验输入文件 SHA-256 一致。复合请求先由 `ip-text-editor` 改稿落盘，再在独立上下文终审。
2. **三项禁读与阴性回执免重算**：**严禁读取 `scripts/*.py` 源码**；**严禁读取外部技能**；**常规不落盘也不通读 `audit_pack.json`**（仅简报截断待核项时加 `--out-json` 按需查片段）。Stage 0 阴性回执（`DOCX PASS:`、`PAIR PASS: ... cell_diffs=0`、`CONSISTENCY PASS:`）与 `## Table Totals & Summary Pre-Check` 已证项，严禁再写 XML 差异脚本或整篇表格解析器重算。
3. **先简后全与口径锁定**：先跑 Stage 0 简报，锁死用户**已确认口径清单**与命中的 1 份体裁微清单，再按需读正文。已确认口径不报缺陷（不豁免口径内算术矛盾、非满年误算满年同比或台账反例）。
4. **反防御与行内消歧红线**：仅报纯免责空话、逐表冗余 `±0.1%` 舍入注或清洗/改稿日志外溢；实质数据边界属必要披露，不误报。改法优先**行内消歧**（改表头、补分母/截止日、退回改数），不做文风润色。
5. **脱敏与路径卫生红线**：遇 `office-account-id` 或 `local-path`，仅引 Stage 0 脱敏摘要与哈希前缀，**严禁解码或打印硬件指纹、账号 ID 或本机用户名明文**；`复核意见.md` 全篇**一律仅用文件名（basename）或相对路径**（复用 `CMD_RECEIPT`），**严禁写入本机用户目录绝对路径**。

## 一、Stage 0 简报与规模门控

执行 1 条只读命令（默认 `--brief-limit 6000`，终审带 `--clean-draft`；`--excel` 兼容 `.xlsx/.xls/.csv/.tsv`）：

```text
python -X utf8 <本技能目录>/scripts/build_audit_pack.py <主报告.md或.docx> [--pair <配对.docx>] [--excel <源表.xlsx或.csv> ...] --clean-draft
```

按 `GATE` 行路由，详见 [复核协议](references/review-protocol.md)：

- **Tier S**（`total_chars <= 6,000`、`tables <= 3` 且 `excels == 0`）：Stage 0 + 单会话独立核验（附自核复算块）。
- **Tier M**（常规/长报告或含任意 Excel/CSV/TSV）：`Discoverer -> Blind Verifier` 两阶段盲审：
  - **Stage 1（Discoverer）**：主力高推理模型，跳过 Stage 0 已证项与已列表合计，仅对跨表逻辑、摘要断言与源数据跑 **1 条精简 `python -I` 脚本**；交接**仅传紧凑 4 键 JSON（`<= 800` tokens）+ Stage 0 简报（或 `--out-brief` 指针）**，禁贴正文或重复 Stage 0 发现。
  - **Stage 2（Blind Verifier）**：独立隔离新上下文/子代理（支持选档优先**均衡快速推理档**，不支持沿用**默认模型**，禁派生则会话内二次复核并标 `未跨上下文独立盲审`）。**候选 `<= 8` 条时单路直出**：用 **1 条批处理 `python -I` 脚本**合并完成裸候选验真、**独立 Top-5 摘要原子抽核（漏报记 `V1..Vm`）**与审后 SHA-256，直写 `复核意见.md` 并返回简短回执；**Stage 2 成功后主代理不得通读 `复核意见.md` 或重跑 SHA-256**。候选 `> 8` 拆多路后由主代理汇总。
- **Tier L**（`total_chars > 45,000` 或 `excels > 5`）：按章/按表分片抽取后进入 Tier M 流水线。

## 二、体裁微清单与复算门控

1. **只读 1 段体裁微清单**：从 [体裁证伪微清单](references/genre-checklists.md) 仅读命中的 1 份 8 行清单（预审运行监测 / FTO / 专利导航 / 资产盘点尽调）。
2. **利用 Stage 0 卸载表合计**：基于 Stage 0 表合计、跨表指标冲突提示与摘要未命中数字，跳过表内逐列求和，仅将摘要核心断言、跨表闭合与源数据（`dtype=str, keep_default_na=False`）复算合并进 **1 条精简 `python -I` 脚本**一次跑完。
