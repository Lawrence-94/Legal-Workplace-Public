# `tools/` 本地脚本详细参数与 JSON Schema 参考手册

本文件为 [docx-tools](../SKILL.md) 的详细技术参数附录，供构造复杂 JSON 指令或调用进阶参数时按需查阅。

---

## 1. `legal.mjs` 统一入口命令参考

```powershell
# 智能扫描 inbox/（识别文件与文件夹，生成可复制 intake 命令）
node tools/legal.mjs inbox [--json]

# 一键立卷：支持单文件或文件夹 --from，产出 contract_index.md + triage_brief.md + context_pack.md
node tools/legal.mjs intake "<对方>" "<事项>" --from "<inbox/原件或目录>" --stance sell|buy|employ --jurisdiction "<法域>" [--type "<类型>"] [--pack]

# 大文件切片 / 静态门禁 / 上下文包 / 组合总览 / 体检
node tools/legal.mjs slice "<原件.docx>" [--range "#10-#30"] [--grep "<正则>"] [--table <n>] [--context 1] [--out "<slice.md>"]
node tools/legal.mjs pack --stance employ --jurisdiction US,DE [--topic "<csv>"] [--skill "<技能名>"] [--out "<context_pack.md>"] [--max-bytes 14000]
node tools/legal.mjs lint "<Clean.docx|md>" [--stance sell|buy|employ|auto] [--jurisdiction "<法域>"] [--redline "<Redline.docx>"] [--report "<报告.md>"] [--json]
node tools/legal.mjs dashboard
node tools/legal.mjs search "<关键词>"
node tools/legal.mjs doctor
```

---

## 2. `docx-redline.mjs` 索引切片、试跑校验与 `edits.json` 规范

作者默认固定为 `Public_Example_Reviewer`（缩写 `LB`），修订与批注时间默认以**北京时间（`UTC+8`）**为准，并**默认开启真实感错峰时间戳**：脚本以 `edits.json` 顶层 `date`（建议写带 `+08:00` 的北京时间，或省略由脚本自动取当前北京时间）作为审阅完结锚点，按文档处理顺序为每条修订与批注自动倒推并生成**单调递增、非等距（相邻间隔约 45 秒～4 分 30 秒自然波动）**的北京时间 `w:date`，确保多条批注时间绝不全部一致且末条不晚于锚点时间；单条 `edit` 亦可通过 `date` / `commentDate` 字段手动覆盖。底层默认按 WPS 原生兼容的北京挂钟格式 `YYYY-MM-DDTHH:MM:SSZ` 写入 `w:date`（如需显式偏移可设 `"dateMode": "beijing-offset"`）。原位修订与翻译严格沿用原文档字体、字号与行距；完全新建 Word（`md2docx.mjs` / `redline.mjs`）统一采用外文 `Times New Roman` + 中文 `宋体`（`SimSun`）+ `1.5` 倍行距。脚本自动在修订稿开启 `<w:trackRevisions/>`，在内存直出清洁稿关闭并校验修订/批注零残留。所有 `id` 与 `styleFrom` 均兼容短 ID（`#3`、`header1#0`、`3`）及完整 ID（`word/document.xml#3`）。

### 索引与切片（大合同省 Token 利器）
```powershell
# 生成 TOC 骨架与 [双语双栏表: 修改任一栏须双栏同改] 标记；加 --toc-only 仅输出章节骨架
node tools/docx-redline.mjs prep "<01_source/原件.docx>" "<02_work/contract_index.md>" [--toc-only]

# 仅读取特定短 ID 范围、正则命中上下文或第 n 张表（省略 --out 时输出至 stdout）
node tools/docx-redline.mjs slice "<01_source/原件.docx>" --range "#10-#25,#40-#45"
node tools/docx-redline.mjs slice "<01_source/原件.docx>" --grep "Non-Compete|§\s*2870" --context 2 --out "02_work/ip_slice.md"
node tools/docx-redline.mjs slice "<01_source/原件.docx>" --table 1

# 修改前试跑全量校验（不写入 .docx，一次性汇报所有错 ID 或未匹配 find 及最相近片段）
node tools/docx-redline.mjs apply "<01_source/原件.docx>" "<02_work/edits.json>" "<03_output/Redline.docx>" --dry-run
```

### `edits.json` 完整示例
```json
{
  "author": "Public_Example_Reviewer",
  "date": "2026-11-26T10:00:00+08:00",
  "globalReplacements": [
    {
      "find": "SmartBot Robotics Co., Ltd.",
      "replace": "ExampleCo Technology (USA) Co., Ltd.",
      "includeHeadersFooters": true,
      "excludeIds": ["#1"],
      "comment": "统一修正我方签约主体名称。"
    }
  ],
  "edits": [
    {
      "id": "#12",
      "mode": "replace_text",
      "find": "use best efforts",
      "replace": "use commercially reasonable efforts",
      "comment": "🟠 中风险：降低勤勉义务标准。"
    },
    {
      "id": "#15",
      "mode": "replace_text",
      "replacements": [
        { "find": "DDP Dubai", "replace": "FOB Shenzhen" },
        { "find": "OA 60 days", "replace": "30% deposit + 70% prior to shipment", "optional": true }
      ],
      "comment": "🔴 高风险：调整贸易术语与付款条件。"
    },
    {
      "id": "#18",
      "mode": "comment_only",
      "anchorText": "perpetual, royalty-free",
      "comment": "🟢 提示：精确将批注气泡锚定在该短语上。"
    },
    {
      "id": "#25",
      "mode": "insert_after",
      "comment": "新增定义条款",
      "paragraphs": [
        {
          "styleFrom": "#25",
          "keepNumbering": false,
          "boldPrefix": "1.8 “Active Sales”",
          "text": "1.8 “Active Sales” means actively approaching customers outside the Territory."
        }
      ]
    },
    {
      "id": "#86",
      "mode": "delete_paragraph",
      "comment": "原生整段修订删除（接受修订后彻底移除段落，不留空行或幽灵编号）"
    },
    {
      "id": "#50",
      "mode": "delete_row",
      "comment": "原位标记删除整行表格（<w:trPr><w:del/>）"
    },
    {
      "id": "#97",
      "mode": "insert_row_after",
      "cells": ["6", "Exclusivity window", "No competing pool robot posts for 14 days", "Event week"],
      "comment": "克隆参考行的列宽、边框与字号并标为新增行"
    }
  ]
}
```

### 各操作模式要点
- `replace_text`：**局部改词首选模式**。支持单组 `{ find, replace, all?, occurrence?, optional?, exactWhitespace? }` 或 `replacements` 数组；内置直弯引号及连续空白/软连字符弹性匹配（设 `exactWhitespace: true` 可强制严格空白匹配）。写入前会全量预校验所有 `edits`，一次抛出全部错 ID 或未匹配片段与相近候选。
- **双语合同批注去重规范**：修订双语合同（如 `FR/EN`、`DE/EN`、`CN/EN`）时，双栏正文仍须成对同步修改，但**省略英文栏/英文部分的同步批注**（英文栏同步修订项省略或留空 `comment` 字段，`docx-redline.mjs` 将仅保留 Track Changes 而不生成重复批注气泡；常规 `comment_only` 仅挂非英文栏）。仅当问题属于**英文栏独有**（如英文栏单独漏译/错译、非英文栏无对应修改）时，允许在该英文段落单挂针对性批注。
- `globalReplacements`（顶层数组）：批量全局替换主体名称、定义术语或产品型号；自动跳过已在 `edits` 中显式处理的段落及 `excludeIds`，支持 `includeHeadersFooters: true`。
- `replace_diff`：整段实质改写较多时使用（`newText` 为 `""` 时自动整段修订删除）。
- `segments`：`[{ "keep": "...", "del": "...", "ins": "...", "bold": true }]`。内置防漏字截断护栏。

---

## 3. `playbook-query.mjs` 与 `contract-lint.mjs` 参数参考

```powershell
# 按立场、法域、主题生成紧凑 Context Pack（默认上限 14000 B）
node tools/playbook-query.mjs --stance employ --jurisdiction US,DE --topic "PIIA,non-compete" --skill overseas-employment-and-contractors --out "02_work/context_pack.md" [--max-bytes 14000] [--root <dir>]

# 静态合规门禁与交付检验
node tools/contract-lint.mjs "<03_output/Clean.docx>" --stance sell|buy|employ|auto --jurisdiction "US,DE" --redline "<03_output/Redline.docx>" --report "<03_output/报告.md>" [--json]
```
- `--stance employ` 自动校验：CA `§ 16600` 雇后竞业、PEO 共雇残留（`PEO`/`co-employment`/`leased employee`/`Worksite Employer`）、承包合同 `authority to bind` / 全职排班 / 带薪年假假性承包信号、美国州发明豁免（`2870`/`49.44.140`/`765 ILCS 1060`）与 DTSA、德国 `Ausschlussfrist` `< 3` 个月及法定最低假拆分。
- OOXML 核验：ExampleCo 首尾签约实体一致性与非标准主体（`ExampleCo Inc.` / `ExampleCo LLC`）检出；双语双栏表格单栏修改不对称警示（`[双语同改校验]`）；报告分节 `🔴`/`🟠` 三档建议完整性校验；**报告引语与段落短 ID 连续性核验（Citation Grounding）**：校验报告引用的 `` `#N` ``/`header1#0` 是否存在、原文引语是否在源合同单段中连续存在（含单词边界校验防误匹配），以及段落锚点与引语位置是否漂移。

---

## 4. `matter.mjs` 立卷、组合看板与一键结案

```powershell
# 支持单件或文件夹 --from，生成 02_work/contract_index.md、02_work/triage_brief.md 与 02_work/reference_map.md（跨文件引用与 [Awaiting Source] 缺失底稿雷达）
node tools/matter.mjs init "GulfTech" "独家经销协议审核" --from "inbox/agreement_folder" --prep --stance sell --type "经销协议审核" --jurisdiction "UAE/KSA" --due "2026-12-05"

# 对已有案件单独重跑预处理与风险雷达
node tools/matter.mjs prep "2026-004" --stance sell --jurisdiction "UAE/KSA"

# 组合雷达、工作台与检索
node tools/matter.mjs inbox [--json]
node tools/matter.mjs dashboard
node tools/matter.mjs search "<关键词>"

# 单独更新关键条款表（支持中英文 JSON 键名、evidence 锚点合并、not_found/insufficient_source/n/a 自动映射为 未约定/缺底稿待核/不适用，并拦截全空行）
node tools/matter.mjs key-terms "2026-004" --json "02_work/key_terms.json"

# 一键结案：先跑 --lint-contract 门禁，再生成报告 Word（支持 [!IMPORTANT]/[!WARNING] 样式框与 cantSplit 表格）+ 更新双台账 + 核验只读锁
node tools/matter.mjs closeout "2026-004" --status "已交付（待谈判）" --outputs "03_output/报告_v1.docx; 03_output/Redline_v1.docx; 03_output/Clean_v1.docx" --report-md "03_output/报告_v1.md" --report-docx "03_output/报告_v1.docx" --lint-contract "03_output/Clean_v1.docx" --stance sell --redline "03_output/Redline_v1.docx" --key-terms-json "02_work/key_terms.json"
```

---

## 5. `docx-translate.mjs` 去重紧凑提取与单令双稿

```powershell
# 提取紧凑短 ID seg.json，同时按 --dedup 剥离纯数字/占位符并去重写入 seg.dedup-map.json + 术语摘要 seg.glossary.md
node tools/docx-translate.mjs extract "<01_source/原件.docx>" "<02_work/seg.json>" --compact --dedup

# 自动展开 .dedup-map.json 并执行高危法律误译/漏译/标记错位前置 QA 阻断，同源生成纯中文版与中外对照版
node tools/docx-translate.mjs apply "<01_source/原件.docx>" "<02_work/tr.json>" "<03_output/中文版.docx>" --bilingual "<03_output/对照版.docx>" --qa "<02_work/seg.json>"
```

---

## 6. `redline.mjs` 无原件兜底生成 JSON 规范（`spec.json`）

仅确认**无 `.docx` 原件**（纯文本邮件或扫描件）时使用；生成修订稿后可调用 `node tools/docx-redline.mjs accept "<修订稿.docx>" "<清洁稿.docx>"` 派生清洁稿：

```json
{
  "author": "Public_Example_Reviewer",
  "blocks": [
    { "text": "1. APPOINTMENT", "style": "Heading2" },
    {
      "segments": [
        { "keep": "Distributor shall " },
        { "del": "use best efforts" },
        { "ins": "use commercially reasonable efforts" }
      ],
      "comment": "🟠 中风险：降低义务标准"
    }
  ]
}
```

---

## 7. `gemini-bridge.mjs` 双额度池桥接命令与输出协议

详细策略与 3 套 Gem 配置见 [dual-pool-workflow.md](./dual-pool-workflow.md)。

```powershell
# 1. 生成/刷新 3 套 ExampleCo 专属 Gem 上传包（输出至 ./gemini-gems/，已入 .gitignore）
node tools/legal.mjs bridge gems-sync

# 2. 自动脱敏打包（默认开启 --redact 并从案件目录提取对方简称；--no-redact 可跳过）
node tools/legal.mjs bridge pack translate --matter 2026-005 --batch-size 180 [--amounts] [--clip]
node tools/legal.mjs bridge pack review --matter 2026-005 --stance sell --jurisdiction UAE [--extra-terms "Full Name|PARTY"] [--standalone] [--range "#1-#120"]
node tools/legal.mjs bridge pack research --matter 2026-006 --jurisdiction "EU,DE" --topic "CRA,AI Act" --notes "核实最新门槛"

# 3. 本地零 Token 回流解析 + 还原真实信息 + 残留占位符审计 + QA/dry-run/lint（--apply 直接产出成品 Word）
node tools/legal.mjs bridge ingest --matter 2026-005 [--in "02_work/gemini_in"|--clipboard] [--apply]
```

- **Gemini App 推荐围栏标签**：翻译使用 ```` ```json:tr ````；审阅使用 ```` ```markdown:report ```` + ```` ```json:edits ```` + 可选 ```` ```json:key_terms ````；调研/备忘录使用 ```` ```markdown:memo ````。
- **防提示注入安全围栏**：`bridge pack` 在所有模式（`translate`/`review`/`research`/`memo`）下均自动用 `<untrusted_contract_document>` 包裹外部对方文本并转义同名闭合标签，同时注入 `UNTRUSTED_CONTENT_NOTICE` 声明，防范恶意合同正文触发 Prompt Injection。
- **失败微创闭环**：回流校验若存在少量 QA 报错、未匹配 `find` 或未还原占位符，脚本自动生成极简 `02_work/repair_needed.md`，Antigravity 仅读取该文件修补报错项即可。
