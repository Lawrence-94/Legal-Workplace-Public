---
name: docx-tools
description: >-
  Reference manual for local Node.js CLI utilities in tools/, including legal,
  matter, docx-redline, playbook-query, contract-lint, docx2md, md2docx,
  docx-translate, compare, pdf2text, ocr, setup-ocr, redact, and check-workspace.
  本地统一入口、立卷结案、切片索引、原位双稿、红线门禁、智能上下文、翻译、PDF/OCR与脱敏工具手册。
---

# 本地文档与案件工具手册（Docx, Legal Hub & Matter Tools）

## 适用范围
调用 `tools/` 下 Node ESM 脚本进行统一立卷、切片精读、原位双稿、上下文打包、红线门禁、比对、翻译、OCR 或脱敏。路径含空格/中文须加双引号；详细参数见 [CLI 参数与 JSON 参考](./references/cli-reference.md)。

## 核心命令速查

1. **统一 Legal Hub 入口（`legal.mjs`）**
   - 待办雷达与工作区体检：`node tools/legal.mjs inbox`｜`node tools/legal.mjs dashboard`｜`node tools/legal.mjs search "<关键词>"`｜`node tools/legal.mjs doctor`
   - 一键立卷+锁原件+索引+风险预检+上下文包（`--from` 支持文件或文件夹）：
     ```powershell
     node tools/legal.mjs intake "<对方简称>" "<事项>" --from "<inbox/原件或目录>" --stance sell|buy|employ --jurisdiction "<法域>" --pack
     ```
   - 快捷路由：`slice` / `pack` / `redline` / `lint` / `compare` / `translate` / `bridge` / `closeout`

2. **案件管理、雷达与结案（`matter.mjs`）**
   - 目录/单件立卷与 `triage_brief.md` 预检：`node tools/matter.mjs init "<对方>" "<事项>" --from "<原件或目录>" --prep [--stance sell|buy|employ|auto] [--jurisdiction "<法域>"]`
   - 补跑预检：`node tools/matter.mjs prep "<编号|目录>" [--stance ...] [--jurisdiction ...]`｜关键条款：`key-terms "<编号>" --json "<kt.json>"`
   - 组合管理：`inbox [--json]`｜`dashboard`｜`search "<关键词>"`｜`lock-sources`
   - 一键结案（支持原子门禁 `--lint-contract` + 报告 Word + 双台账保 BOM + 锁只读）：
     ```powershell
     node tools/matter.mjs closeout "<编号>" --status "<状态>" --outputs "<文件; ...>" --report-md "<.md>" --report-docx "<.docx>" [--lint-contract "<Clean.docx>"] [--stance sell|buy|employ] [--redline "<Redline.docx>"] [--key-terms-json "<kt.json>"]
     ```

3. **切片索引、试跑校验与原位双稿（`docx-redline.mjs`）**
   - 全能索引（含目录骨架 TOC 与 `[双语双栏表]` 标记；长文档加 `--toc-only` 仅看骨架）：
     `node tools/docx-redline.mjs prep "<01_source/原件.docx>" "<02_work/contract_index.md>" [--toc-only]`
   - 局部切片（大合同免全读）：
     `node tools/docx-redline.mjs slice "<原件.docx>" [--range "#10-#25,#40-#45"] [--grep "<正则>"] [--table <n>] [--context 1] [--out "<slice.md>"]`
   - 试跑与原位双稿（先 `--dry-run` 收集报错；默认作者 `Public_Example_Reviewer`，修订/批注按北京时间 `UTC+8` 自动非等距递增错峰，禁全同；排版随原稿）：
     `node tools/docx-redline.mjs apply "<原件.docx>" "<edits.json>" "<Redline.docx>" --dry-run`
     `node tools/docx-redline.mjs apply "<原件.docx>" "<edits.json>" "<Redline.docx>" --clean "<Clean.docx>"`
   - `edits.json` 优先短 ID（`#N`、`header1#0`）、空白弹性匹配 **`replace_text`** 与 **`globalReplacements`**（详见 [JSON 参考](./references/cli-reference.md)）；另有 `accept` 与 `extract-markup`。

4. **上下文打包与静态红线门禁（`playbook-query.mjs` & `contract-lint.mjs`）**
   - 按立场/法域提取紧凑 Context Pack：`node tools/playbook-query.mjs --stance sell|buy|employ --jurisdiction EU,DE,US-CA [--topic "<csv>"] [--skill "<技能>"] --out "<02_work/context_pack.md>"`
   - 静态门禁（含主体一致性、`[双语同改校验]`、CA 竞业/PEO/承包与报告三档建议校验）：
     `node tools/contract-lint.mjs "<合同.docx|md>" [--stance sell|buy|employ|auto] [--jurisdiction ...] [--redline "<Redline.docx>"] [--report "<报告.md>"] [--json]`

5. **去重保真翻译（`docx-translate.mjs`）**
   - 提取短 ID + 术语摘要 + `--dedup` 去重（分离 `passthrough` 并将同文段映射至 `.dedup-map.json`）：
     `node tools/docx-translate.mjs extract "<in.docx>" "<02_work/seg.json>" --compact --dedup`
   - 自动还原去重映射、执行高危误译 QA 阻断并同源输出双稿：
     `node tools/docx-translate.mjs apply "<in.docx>" "<02_work/tr.json>" "<03_output/中文版.docx>" --bilingual "<03_output/对照版.docx>" --qa "<02_work/seg.json>"`

6. **转换、OCR、脱敏与自检**
   - `docx2md.mjs`｜`md2docx.mjs`（新建 Word 强制外文 `Times New Roman`+中文 `宋体`+`1.5` 倍行距；支持 `[!IMPORTANT]` 等样式框与 `cantSplit` 表格；禁重建原 `.docx` 清洁稿）｜`redline.mjs`（无原件兜底，同用上述字体行距与错峰批注）
   - `compare.mjs "<旧>" "<新>" "<diff.md>" --docx "<diff.docx>"`｜`pdf2text.mjs`｜`ocr.mjs`｜`redact.mjs`
   - 自检与测试：`npm.cmd --prefix tools run check`｜`npm.cmd --prefix tools test`

7. **Antigravity + Gemini App 双额度池桥接（`gemini-bridge.mjs`，详见 [双池操作手册](./references/dual-pool-workflow.md)）**
   - 一键同步 3 套 ExampleCo Gem 知识上传包（≤5 文件/Gem，排除脱敏词表）：`node tools/legal.mjs bridge gems-sync`
   - 默认自动脱敏打包（动态脱敏对方简称，可选 `--amounts`/`--extra-terms`/`--standalone`/`--clip`）：
     `node tools/legal.mjs bridge pack translate|review|research|memo --matter "<编号>" [--stance ...] [--jurisdiction ...]`
   - 本地零 Token 回流解析 + 自动还原 + 占位符残留审计 + QA/`--dry-run`/`lint`（报错仅生成极简 `02_work/repair_needed.md`）：
     `node tools/legal.mjs bridge ingest --matter "<编号>" [--in "<目录|文件>"|--clipboard] [--apply]`
