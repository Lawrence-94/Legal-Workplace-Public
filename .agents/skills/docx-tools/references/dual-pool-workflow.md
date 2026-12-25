# Antigravity + Gemini App 双额度池省 Token 协同操作手册

Antigravity（本地 Agent 执行池）与 Gemini App（`gemini.google.com` 网页/桌面/移动端及 Gems）属于**两个完全独立的额度池**。本手册规范如何通过本地零 Token 桥接工具 `tools/gemini-bridge.mjs`（统一入口 `node tools/legal.mjs bridge`）将高吞吐阅读、翻译、初审与调研分流至 Gemini App，将 Antigravity 额度精准保留给原生 OOXML 手术、报错微创修复与合规结案。

---

## 一、双额度池路由决策矩阵

| 任务场景 | 推荐主执行池 | 命令模式 | Antigravity 角色 | 预计省 AGY Token |
|---|---|---|---|---|
| 外文合同/法规保真翻译（> 40 段） | **Gemini App**（翻译官 Gem） | `bridge pack translate` | 仅在 `--qa` 报错时修 `repair_needed.md` | **85% – 95%** |
| 长合同通篇初审 + 报告 + `edits.json`（> 8 页 / > 150 段） | **Gemini App**（审阅官 Gem） | `bridge pack review` | 仅修 `--dry-run` / `lint` 报错 + 高敏把关 | **70% – 85%** |
| 境外法规/新规深度调研（EU CRA / AI Act / 州法等） | **Gemini App**（Deep Research / 合规官 Gem） | `bridge pack research` | 还原占位符 + 抽检底线 + `md2docx` | **75% – 85%** |
| 长篇 Policy（隐私/条款/质保）或备忘录从零起草 | **Gemini App**（合规官 Gem / Canvas） | `bridge pack memo` | 还原占位符 + `md2docx` 排版 + 结案 | **75% – 85%** |
| 极短邮件/单条款咨询/紧急小改（< 2 页） | **Antigravity** | 无需桥接 | 直接处理，避免人工上传切换摩擦 | 保持高效 |
| 原位 OOXML 修订双稿、静态门禁、双台账结案 | **Antigravity / 本地 CLI** | `intake`/`redline`/`lint`/`closeout` | 独占本地文件与 XML 确定性执行力 | 几乎 0 Token |

---

## 二、一次配置：在 Gemini App 建立 3 套 ExampleCo 专属 Gems

执行本地命令（自动从 `knowledge/` 合并打包，严格排除 `redaction-terms.example.txt` 与任何案件数据）：

```powershell
node tools/legal.mjs bridge gems-sync
```

运行后在工作区根目录下生成 `gemini-gems/`（已入 `.gitignore`），打开 [gemini.google.com](https://gemini.google.com) -> **Gems** -> **新建 Gem**，按 `gemini-gems/README_GEMS_SETUP.md` 分别创建 3 个 Gem（每个上传文件 ≤ 6 份，远低于 10 文件上限）：

1. **ExampleCo 法务审阅官**：粘贴 `01_exampleco_contract_reviewer/SYSTEM_INSTRUCTIONS.md`，上传该目录下 6 份 `.md` 知识文件（公司概况+法规追踪、经销+反垄断 Playbook、采购 Playbook、用工承包 Playbook、`edits.json` 协议、**ExampleCo 公司《主经销框架协议》标准模板**）。
2. **ExampleCo 法律保真翻译官**：粘贴 `02_exampleco_legal_translator/SYSTEM_INSTRUCTIONS.md`，上传 `01_exampleco_legal_glossary.md`。
3. **ExampleCo 合规与政策起草官**：粘贴 `03_exampleco_compliance_drafter/SYSTEM_INSTRUCTIONS.md`，上传该目录下 6 份 `.md` 知识文件（公司概况+法规追踪、4 份政策/营销/Amazon/产品合规 Playbook、**KOL/UGC 标准合同模板**）。

> [!TIP]
> 每次更新本地 `knowledge/` 下的 Playbook 或术语表后，只需重跑 `node tools/legal.mjs bridge gems-sync`，并在对应 Gem 中替换更新后的 `.md` 文件即可，保持单源真相。

---

## 三、端到端标准工作流（零 Token 打包 -> Gem 运算 -> 零 Token 回流）

### 场景 A：大文档保真翻译（省 85%–95% AGY Token）

```powershell
# 1. 本地立卷（若尚未立卷）
node tools/legal.mjs intake "PartnerCo" "经销协议翻译" --from "inbox/contract.docx"

# 2. 自动去重提取 + 默认脱敏 + 分片打包（每批 180 段，自动将对方名称替换为 [PARTY_1]）
node tools/legal.mjs bridge pack translate --matter 2026-005 --amounts --clip

# 3. 人工在 Gemini App（ExampleCo 法律保真翻译官 Gem）依次上传 02_work/gemini_out/translate_batch_01.md ...
#    将回复保存至 02_work/gemini_in/reply_01.md、reply_02.md（单批也可直接复制后加 --clipboard）

# 4. 本地零 Token 合并 JSON + 自动还原真实信息 + 占位符残留审计 + QA 校验 + 直出双稿 Word
node tools/legal.mjs bridge ingest --matter 2026-005 --apply
```

### 场景 B：长合同通篇审阅 + 双稿产出（省 70%–85% AGY Token）

```powershell
# 1. 一键立卷生成索引、分诊卡与知识包
node tools/legal.mjs intake "GulfTech" "独家经销协议审核" --from "inbox/agreement.docx" --stance sell --jurisdiction "UAE/KSA" --pack

# 2. 自动脱敏打包（默认 Gem 精简模式；若用未建 Gem 的普通对话可加 --standalone）
node tools/legal.mjs bridge pack review --matter 2026-005 --stance sell --jurisdiction "UAE/KSA" --extra-terms "GulfTech Trading LLC|PARTY" --clip

# 3. 上传 02_work/gemini_out/review_packet.md 至 ExampleCo 法务审阅官 Gem 并粘贴触发提示词
#    将完整回复保存为 02_work/gemini_in/review_reply.md（或直接复制后使用 --clipboard）

# 4. 本地零 Token 提取 report + edits.json + 还原真实信息 + --dry-run + 输出双稿 + contract-lint 门禁
node tools/legal.mjs bridge ingest --matter 2026-005 --apply

# 5. 一键结案（转精美报告 Word + 更双台账 + 锁只读）
node tools/legal.mjs closeout 2026-005 --status "已交付（待谈判）" --outputs "..." --report-md "..." --report-docx "..." --lint-contract "..."
```

### 场景 C：境外法规深度调研 / 长篇 Policy 起草

```powershell
node tools/legal.mjs bridge pack research --matter 2026-006 --jurisdiction "EU,DE" --topic "CRA,AI Act" --notes "核实2026年底泳池机器人联网合规新门槛" --clip
# 交由 Gemini App Deep Research 或合规官 Gem 生成后保存至 02_work/gemini_in/
node tools/legal.mjs bridge ingest --matter 2026-006 --apply
```

---

## 四、Antigravity 微创修复与自身省流铁律

1. **严禁把 Gemini App 的长回复粘贴进 Antigravity 聊天框**：一律保存至 `02_work/gemini_in/` 或用 `--clipboard` 交由 `bridge ingest` 零 Token 解析。
2. **报错时只读 `02_work/repair_needed.md`**：当 `ingest` 检出少量翻译 QA 报错、`--dry-run` 段落未匹配或 `contract-lint` 报错时，脚本会自动生成通常 `< 2 KB` 的 `02_work/repair_needed.md`（仅含报错短 ID 与局部切片）。**Antigravity 仅读取该文件微创修复 `02_work/tr.json` 或 `02_work/edits.json`**，严禁重读完整合同索引或全量译文！
3. **脱敏红线**：`02_work/bridge_map.json` 已被 `.gitignore` 拦截，切勿外发或上传至任何云端；涉及高度机密商业报价时务必加 `--amounts` 与 `--extra-terms`。
4. **Antigravity 主池内部省流习惯**：
   - 长对话切换议题时主动使用 `/compact` 压缩历史上下文；
   - 纯本地检索/多文件只读排查优先用命令行（`legal.mjs search`、`slice --grep`）或轻量 `flash` 子智能体；
   - 确认交付通过后直接 `legal.mjs closeout`，避免反复让模型通读已生成的清洁稿或报告。
