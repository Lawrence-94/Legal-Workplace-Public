---
name: legal-translation
description: >-
  Use when translating foreign-language contracts, policies, regulations, or
  legal letters (EN/DE/FR/IT/ES/PT/AR) faithfully into Simplified Chinese while
  preserving original Word formatting and outputting both Chinese-only and
  bilingual versions.
  适用于将外文合同、政策或法律文件严格忠实原文翻译为中文并保持Word原版式输出中文版与对照版。
---

# 涉外法律文件保真翻译（Legal Translation）

## 适用范围
将 EN/DE/FR/IT/ES/PT/AR 等外文合同、法规、函件或政策忠实译为简体中文，100% 保持原 Word 排版输出**纯中文版**与**中外对照版**。

## 输入清单
- 待译原件（`.docx` / `.pdf` / `.png`，存 `01_source/`）及双方专有简称（如有）。

## 强制翻译原则
1. **严格忠实原文**：逐句逐词忠实翻译，**严禁删减、增补、概括、意译润色或改变法律效力**。原文语法错误/歧义按原貌直译并加`【译注：……】`。
2. **术语统一**：严格遵循自动提取的本案命中术语摘要（`.glossary.md`，源自 [法律术语表](../../../knowledge/glossary.md)）。定义术语全文唯一；首次出现作“中文译名（Original Term）”。
3. **要素与疑难标注**：当事方全称、机构法规首次附原文；数字/金额/日期/条款编号原样保留。无法确定标`【待确认：原文 "…"】`，禁猜测。
4. **RTL 语言**：阿语等 RTL 文档由工具自动清除 `w:bidi`/`w:rtl` 确保中文从左向右排版。

## 分步流程
1. **立卷与格式预处理**：
   - 运行 `node tools/legal.mjs intake "<对方>" "文件翻译" --from "<原件>"`（或 `matter.mjs init ...`）建卷；`.docx` 直进第 2 步。
   - 文字 PDF 优先建议用 Word 另存为 `.docx`；否则用 `pdf2text.mjs`（支持 `--pages` 分批）整理成 `.docx` 后翻译并注明无法逐页还原版式。扫描件用 `ocr.mjs --lang <语言>`（支持 `--pages`、`--dpi 250`）后核对低置信度页。
2. **紧凑去重提取 + 术语预匹配（省 Token 核心）**：
   ```powershell
   node tools/docx-translate.mjs extract "<01_source/原件.docx>" "<02_work/seg.json>" --compact --dedup
   ```
   - `seg.json` 以极简短 ID（`#0`、`header1#0`）输出正文/页眉/页脚/脚注/尾注并保留 `⟦1⟧…⟦/1⟧` 标记，同时自动生成术语摘要 `02_work/seg.glossary.md`。
   - 启用 `--dedup` 后，纯数字/日期/符号/`[●]` 等无需翻译段落会自动分流为 `passthrough`，重复文本仅保留首次出现的规范短 ID 写入 `seg.json`，并把映射保存至 `02_work/seg.dedup-map.json`，大幅压减重复翻译 Token。
3. **大批量忠实直译（支持双额度池分流）**：
   - **> 40 段长文推荐分流 Gemini App（省 85%–95% AGY Token）**：运行 `node tools/legal.mjs bridge pack translate --matter "<编号>" [--amounts] [--clip]` 自动脱敏分片交 `ExampleCo 法律保真翻译官` Gem 翻译，保存回复后运行 `node tools/legal.mjs bridge ingest --matter "<编号>" --apply` 自动还原、QA 并双稿直出；仅当存在极少数 QA 报错时由 Antigravity 读取 `02_work/repair_needed.md` 微创修补。
   - **≤ 40 段短文本地直译**：结合 `02_work/seg.glossary.md` 读取 `seg.json` 按规范短 ID 写入 `02_work/tr.json`（`{"#0": "译文", ...}`），**原封不动保留**所有 `⟦n⟧…⟦/n⟧` 标记与数字/金额/日期。
4. **前置 QA 阻断 + 自动去重展开 + 单令双稿**：
   ```powershell
   node tools/docx-translate.mjs apply "<01_source/原件.docx>" "<02_work/tr.json>" "<03_output/YYYYMMDD_文件名_中文版_v1.docx>" --bilingual "<03_output/YYYYMMDD_文件名_中外对照版_v1.docx>" --qa "<02_work/seg.json>"
   ```
   - 当同目录存在 `.dedup-map.json` 时，`apply`/`qa` 会自动将规范译文复制到重复 ID 并回填 `passthrough` 原文。
   - QA 会阻断漏译、标记错位、数字缺失，并警示高危法律误译（如 `without prejudice` 未译“在不损害/不影响”、`time is of the essence` 未译“时间至关重要/核心要素”），须修复至 0 错误通过。
5. **译者说明与一键结案**：
   - 按 [译者说明模板](../../../templates/translation-note-template.md) 写 `03_output/YYYYMMDD_译者说明_v1.md`（附免责声明），仅将新确认专有术语追加至 [法律术语表](../../../knowledge/glossary.md)。
   - 运行 `node tools/matter.mjs closeout "<编号>" --status "已交付" --outputs "..."` 更新 [空白台账模板](../../../matters/_TEMPLATE/_register.template.csv)（真实台账仅在私有工作区生成）。

## 输出结构
- `03_output/YYYYMMDD_文件名_中文版_v1.docx` + `中外对照版_v1.docx` + `译者说明_v1.md`

## 自检清单
- [ ] `docx-translate.mjs --qa` 100% 通过且双版 Word 一次产出
- [ ] 命中术语及全文定义术语译法严格统一，无高危误译、增删改写或数字错漏
- [ ] 台账（及新术语）已更新，译者说明文末附免责声明
