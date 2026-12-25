#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { prepDocxForReview } from './docx-redline.mjs';
import { convertMdToDocx } from './md2docx.mjs';
import { extractPdfToMarkdown } from './pdf2text.mjs';
import { lintContractAndDeliverables } from './contract-lint.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const DEFAULT_ROOT = path.resolve(__dirname, '..');

export function parseCsv(content) {
  const text = String(content ?? '').replace(/^\uFEFF/, '');
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field);
      field = '';
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i++;
      row.push(field);
      field = '';
      if (row.length > 1 || row[0] !== '') rows.push(row);
      row = [];
    } else if (ch === '\n') {
      row.push(field);
      field = '';
      if (row.length > 1 || row[0] !== '') rows.push(row);
      row = [];
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    if (row.length > 1 || row[0] !== '') rows.push(row);
  }
  return rows;
}

export function serializeCsvWithBom(rows) {
  const lines = rows.map((row) =>
    row
      .map((cell) => {
        const s = String(cell ?? '');
        if (/[",\r\n]/.test(s)) {
          return `"${s.replace(/"/g, '""')}"`;
        }
        return s;
      })
      .join(',')
  );
  return '\uFEFF' + lines.join('\r\n') + '\r\n';
}

const IGNORED_FILE_NAMES = new Set(['.gitkeep', '.DS_Store', 'Thumbs.db']);
const IMAGE_EXTENSIONS = new Set(['.jpg', '.jpeg', '.png', '.tif', '.tiff', '.bmp', '.webp']);

function isIgnoredFileName(name) {
  if (!name) return true;
  if (IGNORED_FILE_NAMES.has(name)) return true;
  if (name.startsWith('~$')) return true;
  return false;
}

function collectFilesRecursive(dirPath, basePrefix = '') {
  const collected = [];
  const entries = fs.readdirSync(dirPath, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name));
  for (const entry of entries) {
    if (isIgnoredFileName(entry.name)) continue;
    const full = path.join(dirPath, entry.name);
    const rel = basePrefix ? `${basePrefix}/${entry.name}` : entry.name;
    if (entry.isDirectory()) {
      collected.push(...collectFilesRecursive(full, rel));
    } else if (entry.isFile()) {
      collected.push({ fullPath: full, relPath: rel, name: entry.name });
    }
  }
  return collected;
}

function expandSourceEntries(fromFiles) {
  const list = Array.isArray(fromFiles) ? fromFiles : [fromFiles];
  const expanded = [];
  const usedNames = new Set();

  function reserveDestName(fileName, relHint = '') {
    let candidate = fileName;
    if (usedNames.has(candidate.toLowerCase()) && relHint) {
      candidate = relHint.replace(/[\\/]+/g, '_');
    }
    if (usedNames.has(candidate.toLowerCase())) {
      const ext = path.extname(candidate);
      const stem = path.basename(candidate, ext);
      let idx = 2;
      while (usedNames.has(`${stem}_${idx}${ext}`.toLowerCase())) idx++;
      candidate = `${stem}_${idx}${ext}`;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  for (const entry of list) {
    if (!entry) continue;
    if (!fs.existsSync(entry)) {
      throw new Error(`找不到待归档原件: "${entry}"`);
    }
    const st = fs.statSync(entry);
    if (st.isFile()) {
      if (isIgnoredFileName(path.basename(entry))) continue;
      expanded.push({
        srcPath: entry,
        destName: reserveDestName(path.basename(entry)),
      });
    } else if (st.isDirectory()) {
      const dirFiles = collectFilesRecursive(entry);
      if (dirFiles.length === 0) {
        throw new Error(`待归档目录 "${entry}" 中没有可归档的常规原件`);
      }
      for (const df of dirFiles) {
        expanded.push({
          srcPath: df.fullPath,
          destName: reserveDestName(df.name, df.relPath),
        });
      }
    } else {
      throw new Error(`不支持的待归档原件类型: "${entry}"`);
    }
  }
  return expanded;
}

export function resolveCaseDir(rootDir, caseIdOrDir) {
  const target = String(caseIdOrDir ?? '').trim();
  if (!target) throw new Error('必须提供案件编号或案件目录路径');

  const directResolved = path.resolve(target);
  if (fs.existsSync(directResolved) && fs.statSync(directResolved).isDirectory()) {
    return directResolved;
  }

  const mattersDir = path.join(rootDir, 'matters');
  const underMatters = path.join(mattersDir, target);
  if (fs.existsSync(underMatters) && fs.statSync(underMatters).isDirectory()) {
    return underMatters;
  }

  if (/^\d{4}-\d{3}$/.test(target) && fs.existsSync(mattersDir)) {
    const prefix = `${target}_`;
    for (const d of fs.readdirSync(mattersDir, { withFileTypes: true })) {
      if (d.isDirectory() && (d.name.startsWith(prefix) || d.name === target)) {
        return path.join(mattersDir, d.name);
      }
    }
  }

  throw new Error(`找不到案件目录或案件编号 "${caseIdOrDir}"`);
}

function sanitizeFolderPart(str) {
  return String(str ?? '')
    .trim()
    .replace(/[<>:"/\\|?*\x00-\x1F]+/g, '-')
    .replace(/\s+/g, '');
}

function copyDirRecursive(src, dest) {
  fs.mkdirSync(dest, { recursive: true });
  for (const entry of fs.readdirSync(src, { withFileTypes: true })) {
    if (entry.name.endsWith('.template.csv')) continue;
    const sPath = path.join(src, entry.name);
    const dPath = path.join(dest, entry.name);
    if (entry.isDirectory()) {
      copyDirRecursive(sPath, dPath);
    } else {
      fs.copyFileSync(sPath, dPath);
    }
  }
}

function unlockDirRecursive(dirPath) {
  if (!fs.existsSync(dirPath)) return;
  for (const entry of fs.readdirSync(dirPath, { withFileTypes: true })) {
    const full = path.join(dirPath, entry.name);
    if (entry.isDirectory()) {
      unlockDirRecursive(full);
    } else {
      try {
        fs.chmodSync(full, 0o666);
      } catch {
        // ignore chmod errors during rollback cleanup
      }
    }
  }
}

export function ensureLocalRegisters(mattersDir) {
  const pairs = [
    ['_register.csv', '_register.template.csv'],
    ['_key-terms.csv', '_key-terms.template.csv'],
  ];
  for (const [csvName, tplName] of pairs) {
    const target = path.join(mattersDir, csvName);
    const tpl = path.join(mattersDir, '_TEMPLATE', tplName);
    if (!fs.existsSync(target) && fs.existsSync(tpl)) {
      fs.copyFileSync(tpl, target);
    }
  }
}

const BEIJING_OFFSET_MS = 8 * 60 * 60 * 1000;

function formatBeijingYmd(date = new Date()) {
  const bj = new Date(date.getTime() + BEIJING_OFFSET_MS);
  const pad2 = (n) => String(n).padStart(2, '0');
  return `${bj.getUTCFullYear()}-${pad2(bj.getUTCMonth() + 1)}-${pad2(bj.getUTCDate())}`;
}

function getBeijingYear(date = new Date()) {
  return new Date(date.getTime() + BEIJING_OFFSET_MS).getUTCFullYear();
}

export function allocateNextCaseId(mattersDir, registerRows, year = getBeijingYear()) {
  const prefix = `${year}-`;
  let maxSeq = 0;

  if (fs.existsSync(mattersDir)) {
    for (const d of fs.readdirSync(mattersDir, { withFileTypes: true })) {
      if (!d.isDirectory()) continue;
      const m = d.name.match(/^(\d{4})-(\d{3})(?:[^0-9]|$)/);
      if (m && Number(m[1]) === Number(year)) {
        maxSeq = Math.max(maxSeq, Number(m[2]));
      }
    }
  }

  for (let i = 1; i < registerRows.length; i++) {
    const idCell = String(registerRows[i][0] || '').trim();
    if (idCell.startsWith(prefix)) {
      const m = idCell.match(/^(\d{4})-(\d{3})(?:[^0-9]|$)/);
      if (m) maxSeq = Math.max(maxSeq, Number(m[2]));
    }
  }

  return `${year}-${String(maxSeq + 1).padStart(3, '0')}`;
}

export function initMatter({
  rootDir = DEFAULT_ROOT,
  counterparty,
  subject,
  type = '涉外法律事务',
  jurisdiction = '待确认',
  due = '',
  owner = '涉外法务部',
  notes = '',
  fromFiles = [],
  moveFromInbox = false,
  year = getBeijingYear(),
  dateStr = formatBeijingYmd(),
}) {
  if (!counterparty || !subject) {
    throw new Error('必须提供 <对方简称> 与 <事项>');
  }
  const mattersDir = path.join(rootDir, 'matters');
  const templateDir = path.join(mattersDir, '_TEMPLATE');
  ensureLocalRegisters(mattersDir);
  const registerPath = path.join(mattersDir, '_register.csv');

  if (!fs.existsSync(registerPath)) {
    throw new Error(`找不到案件台账: ${registerPath}`);
  }

  // Pre-flight check & expand directories BEFORE creating any directories on disk
  const expandedSources = expandSourceEntries(fromFiles);

  const rows = parseCsv(fs.readFileSync(registerPath, 'utf8'));
  const caseId = allocateNextCaseId(mattersDir, rows, year);
  const folderName = `${caseId}_${sanitizeFolderPart(counterparty)}_${sanitizeFolderPart(subject)}`;
  const caseDir = path.join(mattersDir, folderName);

  if (fs.existsSync(caseDir)) {
    throw new Error(`案件目录已存在: ${caseDir}`);
  }

  const archivedFiles = [];
  let dirCreated = false;

  try {
    if (fs.existsSync(templateDir)) {
      copyDirRecursive(templateDir, caseDir);
    } else {
      for (const sub of ['01_source', '02_work', '03_output']) {
        fs.mkdirSync(path.join(caseDir, sub), { recursive: true });
      }
    }
    dirCreated = true;

    for (const srcItem of expandedSources) {
      const dest = path.join(caseDir, '01_source', srcItem.destName);
      fs.copyFileSync(srcItem.srcPath, dest);
      // Set read-only permission (0o444) so 01_source originals cannot be accidentally overwritten
      fs.chmodSync(dest, 0o444);
      archivedFiles.push(srcItem.destName);
    }

    // Header: 案件编号,立案日期,事项类型,对方/项目,法域,状态,截止日期,负责人,输出文件,备注
    rows.push([
      caseId,
      dateStr,
      type,
      counterparty,
      jurisdiction,
      '进行中',
      due,
      owner,
      '',
      notes || (archivedFiles.length > 0 ? `已归档只读原件: ${archivedFiles.join('; ')}` : ''),
    ]);
    fs.writeFileSync(registerPath, serializeCsvWithBom(rows), 'utf8');

    // Only unlink inbox originals after both archive and CSV update succeeded
    if (moveFromInbox) {
      for (const srcItem of expandedSources) {
        if (fs.existsSync(srcItem.srcPath)) {
          fs.unlinkSync(srcItem.srcPath);
        }
      }
    }
  } catch (err) {
    if (dirCreated && fs.existsSync(caseDir)) {
      unlockDirRecursive(caseDir);
      fs.rmSync(caseDir, { recursive: true, force: true });
    }
    throw err;
  }

  return { caseId, folderName, caseDir, archivedFiles };
}

export function updateMatter({
  rootDir = DEFAULT_ROOT,
  caseId,
  status,
  due,
  jurisdiction,
  outputs,
  notes,
}) {
  const mattersDir = path.join(rootDir, 'matters');
  ensureLocalRegisters(mattersDir);
  const registerPath = path.join(mattersDir, '_register.csv');
  if (!fs.existsSync(registerPath)) {
    throw new Error(`找不到案件台账: ${registerPath}`);
  }

  const rows = parseCsv(fs.readFileSync(registerPath, 'utf8'));
  const rowIdx = rows.findIndex((r, idx) => idx > 0 && String(r[0] || '').trim() === String(caseId).trim());
  if (rowIdx === -1) {
    throw new Error(`在 _register.csv 中找不到案件编号 "${caseId}"`);
  }

  const row = rows[rowIdx];
  while (row.length < 10) row.push('');
  if (jurisdiction !== undefined) row[4] = jurisdiction;
  if (status !== undefined) row[5] = status;
  if (due !== undefined) row[6] = due;
  if (outputs !== undefined) row[8] = outputs;
  if (notes !== undefined) row[9] = notes;

  fs.writeFileSync(registerPath, serializeCsvWithBom(rows), 'utf8');
  return row;
}

function inferStanceFromHints(...hints) {
  const combined = hints.filter(Boolean).join(' ');
  if (/(?:劳动|雇佣|聘用|员工|用工|独立承包|兼职|(?<![a-z0-9])(?:peo|hro|arbeitsvertrag|employment|contractor|consultant)(?![a-z0-9]))/i.test(combined)) {
    return 'employ';
  }
  if (/(?:经销|代理|分销|独立站|产品合规|distrib|(?<![a-z0-9])(?:dist|reseller|dealer|agent|amazon|policy|privacy)(?![a-z0-9]))/i.test(combined)) {
    return 'sell';
  }
  if (/(?:采购|海外仓|寄售|保密|外包|网红|达人|(?<![a-z0-9])(?:3pl|consign\w*|warehouse|fulfillment|saas|vendor|service|nda|kol)(?![a-z0-9]))/i.test(combined)) {
    return 'buy';
  }
  return 'auto';
}

function readCaseMetadata(caseDir, options = {}) {
  const folderName = path.basename(caseDir);
  const m = folderName.match(/^(\d{4}-\d{3})_([^_]+)_(.+)$/);
  const caseId = options.caseId || m?.[1] || folderName;
  let counterparty = options.counterparty || m?.[2] || '';
  let subject = options.subject || m?.[3] || '';
  let type = options.type || '';
  let jurisdiction = options.jurisdiction || '';

  const mattersDir = path.dirname(caseDir);
  const regPath = path.join(mattersDir, '_register.csv');
  if (fs.existsSync(regPath) && /^\d{4}-\d{3}$/.test(caseId)) {
    const rows = parseCsv(fs.readFileSync(regPath, 'utf8'));
    const row = rows.find((r, idx) => idx > 0 && String(r[0] || '').trim() === caseId);
    if (row) {
      if (!type && row[2]) type = row[2];
      if (!counterparty && row[3]) counterparty = row[3];
      if (!jurisdiction && row[4]) jurisdiction = row[4];
    }
  }
  if (jurisdiction === '待确认') jurisdiction = '';
  const rootDir = options.rootDir || (path.basename(mattersDir) === 'matters' ? path.resolve(mattersDir, '..') : DEFAULT_ROOT);
  return { caseId, counterparty, subject, type, jurisdiction, rootDir };
}

function formatTriageBrief({
  caseDir,
  meta,
  stanceInput,
  detectedStances,
  sourceEntries,
  detectedEntities,
  bilingualFlags,
  totalPlaceholders,
  referenceAnalysis,
  allHighs,
  allWarnings,
  allErrors,
  allInfo,
}) {
  const relCase = path.relative(meta.rootDir, caseDir).replace(/\\/g, '/') || path.basename(caseDir);
  const primaryDocx = sourceEntries.find((e) => e.kind === 'docx');
  const primaryScanOrImg = sourceEntries.find((e) => e.isLikelyScan || e.kind === 'image');
  const effectiveStance =
    stanceInput && stanceInput !== 'auto'
      ? stanceInput
      : detectedStances.find((s) => s && s !== 'auto') || inferStanceFromHints(meta.type, meta.subject);
  const stanceDisplay =
    detectedStances.length > 0
      ? `${stanceInput || 'auto'} (识别: ${Array.from(new Set(detectedStances)).join(', ')})`
      : stanceInput || 'auto';

  const lines = [
    `# 零 Token 预检分诊卡（Pre-Flight Triage Brief）`,
    '',
    '## 一、案件基本信息',
    `- **案件编号**：\`${meta.caseId}\``,
    `- **对方/项目**：${meta.counterparty || '-'}`,
    `- **事项/类型**：${[meta.subject, meta.type].filter(Boolean).join(' / ') || '-'}`,
    `- **目标法域**：${meta.jurisdiction || '待确认'}`,
    `- **审核立场**：\`${stanceDisplay}\``,
    `- **案件目录**：\`${relCase}\``,
    '',
    '## 二、原件清单与篇幅统计',
    '| 原件 | 类型 | 预处理产物 (`02_work/`) | 篇幅/结构统计 | 占位符 |',
    '|---|---|---|---|---|',
  ];

  for (const s of sourceEntries) {
    const outRel = s.outPath ? path.relative(caseDir, s.outPath).replace(/\\/g, '/') : '*(待 OCR/人工识别)*';
    lines.push(`| \`${s.source}\` | ${s.kind} | \`${outRel}\` | ${s.summary} | ${s.placeholders} |`);
  }

  lines.push('', '## 三、主体识别、双语结构与占位符概览');
  lines.push(
    `- **检出 ExampleCo 主体**：${detectedEntities.length > 0 ? detectedEntities.map((e) => `\`${e}\``).join('、') : '未检出已配置 ExampleCo 签约主体（请核查首尾署名与签约主体是否一致）'}`
  );
  lines.push(
    `- **双语双栏表标记**：${bilingualFlags.length > 0 ? bilingualFlags.join('；') + '（修改任一栏须双栏同改，并核验主效力语言条款）' : '未检出双语双栏表'}`
  );
  lines.push(`- **未填占位符总计**：${totalPlaceholders} 处`);
  if (referenceAnalysis) {
    const linkedCnt = referenceAnalysis.linked.length + referenceAnalysis.internal.length;
    const awaitingCnt = referenceAnalysis.awaiting.length;
    const awaitingSample = referenceAnalysis.awaiting
      .slice(0, 5)
      .map((r) => `\`${r.label}\``)
      .join('、');
    lines.push(
      `- **跨文件引用雷达（\`02_work/reference_map.md\`）**：已链接/本件内含 ${linkedCnt} 项，待补底稿 \`[Awaiting Source]\` ${awaitingCnt} 项${awaitingCnt > 0 ? `（${awaitingSample}${awaitingCnt > 5 ? ' 等' : ''}）` : ''}`
    );
  }

  lines.push('', '## 四、预检风险雷达（含 `#N` 短 ID）');
  if (allErrors.length === 0 && allHighs.length === 0 && allWarnings.length === 0) {
    lines.push('- ✅ 预检未发现高危红线或显著风险告警，可继续精读核心条款并完成商务审查。');
  } else {
    for (const err of allErrors) lines.push(`- ❌ \`[ERROR]\` ${err}`);
    for (const h of allHighs) lines.push(`- 🔴 \`[HIGH]\` ${h}`);
    for (const w of allWarnings) lines.push(`- 🟠 \`[WARN]\` ${w}`);
  }
  if (allInfo.length > 0) {
    lines.push('', '### 校验摘要 (`[INFO]`)');
    for (const inf of allInfo) lines.push(`- ℹ️ ${inf}`);
  }

  lines.push('', '## 五、建议下一步 CLI 命令');
  const jurFlag = meta.jurisdiction ? ` --jurisdiction "${meta.jurisdiction}"` : '';
  const stanceFlag = effectiveStance && effectiveStance !== 'auto' ? effectiveStance : 'sell';
  lines.push('```powershell');
  if (primaryDocx) {
    const srcRel = `${relCase}/01_source/${primaryDocx.source}`;
    lines.push(`# 1. 按需切片精读（节省上下文）`);
    lines.push(`node tools/docx-redline.mjs prep "${srcRel}" --toc-only`);
    lines.push(`node tools/legal.mjs slice "${srcRel}" --range "#0-#35"`);
  }
  if (primaryScanOrImg) {
    const imgRel = `${relCase}/01_source/${primaryScanOrImg.source}`;
    const ocrOut = `${relCase}/02_work/${path.basename(primaryScanOrImg.source, path.extname(primaryScanOrImg.source))}_ocr.md`;
    lines.push(`# 扫描件/图片离线 OCR`);
    lines.push(`node tools/ocr.mjs "${imgRel}" "${ocrOut}" --lang eng+chi_sim`);
  }
  lines.push(`# 2. 提取按需合规知识包`);
  lines.push(`node tools/legal.mjs pack --stance ${stanceFlag}${jurFlag} --out "${relCase}/02_work/context_pack.md"`);
  if (primaryDocx) {
    const srcRel = `${relCase}/01_source/${primaryDocx.source}`;
    lines.push(`# 3. 原位双稿修订与交付前静态门禁`);
    lines.push(`node tools/legal.mjs redline "${srcRel}" "${relCase}/02_work/edits.json" "${relCase}/03_output/${meta.caseId}_Redline_v1.docx" --clean "${relCase}/03_output/${meta.caseId}_Clean_v1.docx"`);
    lines.push(`node tools/legal.mjs lint "${relCase}/03_output/${meta.caseId}_Clean_v1.docx" --stance ${stanceFlag}${jurFlag} --redline "${relCase}/03_output/${meta.caseId}_Redline_v1.docx" --report "${relCase}/03_output/${meta.caseId}_审核报告_v1.md"`);
  }
  lines.push(`# 4. 原子结案归档`);
  lines.push(`node tools/legal.mjs closeout ${meta.caseId} --status "已交付" --outputs "03_output/${meta.caseId}_审核报告_v1.docx" --report-md "${relCase}/03_output/${meta.caseId}_审核报告_v1.md"`);
  lines.push('```');

  return lines.join('\n') + '\n';
}

const REFERENCE_NOISE_CN = new Set([
  '民法典',
  '公司法',
  '劳动法',
  '劳动合同法',
  '著作权法',
  '专利法',
  '商标法',
  '反垄断法',
  '反不正当竞争法',
  '网络安全法',
  '数据安全法',
  '个人信息保护法',
  '消费者权益保护法',
  '电子商务法',
  '仲裁法',
  '民事诉讼法',
  '联合国国际货物销售合同公约',
]);

function normalizeRefKey(label) {
  return String(label || '')
    .toLowerCase()
    .replace(/[《》"'`()（）\[\]【】]/g, '')
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function normalizeMatchTokens(str) {
  return String(str || '')
    .toLowerCase()
    .replace(/[^a-z0-9\u4e00-\u9fff]+/g, ' ')
    .trim()
    .split(/\s+/)
    .filter((t) => t.length >= 2 && !['the', 'and', 'for', 'with', 'docx', 'pdf', 'txt', 'md'].includes(t));
}

function escapeRegExpForRef(str) {
  return String(str).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function isDefinedInternally(ref, docText) {
  if (!docText) return false;
  const lines = docText.split(/\r?\n/);
  if (ref.kind === 'exhibit') {
    const pat = new RegExp(
      `^(?:(?:#+\\s*|\\*\\*|\\[#\\d+[^\\]]*\\]\\s*)*)(?:${escapeRegExpForRef(ref.label)})(?:\\s*[:：\\-—–]|\\s*\\*\\*|$)`,
      'i'
    );
    return lines.some((l) => pat.test(l.trim()));
  }
  return false;
}

function matchSiblingSourceFile(ref, sourceDocs, currentSource) {
  const refNorm = normalizeRefKey(ref.label);
  const refTokens = normalizeMatchTokens(ref.label);
  if (refTokens.length === 0) return null;

  let best = null;
  let bestScore = 0;

  for (const doc of sourceDocs) {
    if (!doc || !doc.source || doc.source === currentSource) continue;
    const stem = path.basename(doc.source, path.extname(doc.source));
    const headChunk = String(doc.text || '').slice(0, 600);
    const haystackNorm = normalizeRefKey(`${stem} ${headChunk}`);

    if (refNorm.length >= 4 && haystackNorm.includes(refNorm)) {
      return doc.source;
    }

    const stemTokens = new Set(normalizeMatchTokens(stem));
    const headTokens = new Set(normalizeMatchTokens(headChunk));
    let matchedStem = 0;
    let matchedAny = 0;
    for (const tok of refTokens) {
      if (stemTokens.has(tok)) matchedStem++;
      if (stemTokens.has(tok) || headTokens.has(tok)) matchedAny++;
    }
    const ratio = matchedAny / refTokens.length;
    const score = matchedStem * 2 + matchedAny;
    if (ratio >= 0.7 && matchedAny >= 2 && score > bestScore) {
      bestScore = score;
      best = doc.source;
    }
  }
  return best;
}

export function analyzeCrossDocumentReferences(sourceDocs = []) {
  const refMap = new Map();

  function recordRef(label, kind, sourceFile) {
    const clean = String(label || '')
      .replace(/\s+/g, ' ')
      .trim();
    if (!clean || clean.length < 2) return;
    if (kind === 'agreement_cn' && REFERENCE_NOISE_CN.has(clean)) return;
    const key = `${kind}:${normalizeRefKey(clean)}`;
    let entry = refMap.get(key);
    if (!entry) {
      entry = {
        key,
        label: clean,
        kind,
        mentions: 0,
        citedBy: new Set(),
      };
      refMap.set(key, entry);
    }
    entry.mentions++;
    entry.citedBy.add(sourceFile);
  }

  const enExhibitRe =
    /\b((?:Schedule|Annex|Exhibit|Appendix|Attachment)\s+(?:No\.?\s*)?(?:[A-Z](?![a-z])|\d+(?:\.\d+)?|[IVX]{1,4}))\b/gi;
  const cnExhibitRe = /(附件\s*(?:[一二三四五六七八九十百]+|\d+|[A-Z](?![a-z])))/g;
  const enAgreementRe =
    /\b((?:Master\s+Service(?:s)?\s+Agreement|Master\s+Distribution\s+(?:Framework\s+)?Agreement|Online\s+Channel\s+(?:Authorization\s+)?Agreement|Online\s+Reseller\s+Agreement|Tripartite\s+(?:Cooperation\s+)?Agreement|Distribution\s+Agreement|Dealership\s+Agreement|Non-Disclosure\s+Agreement|Statement\s+of\s+Work\s*(?:No\.?\s*\d+|#\d+)?|Amendment\s+(?:Agreement\s+)?(?:No\.?\s*\d+|#\d+)|Order\s+Form\s*(?:No\.?\s*\d+|#\d+)?))\b/gi;
  const cnBookTitleRe = /《([^《》\r\n]{2,40})》/g;
  const cnOrigAgreementRe = /(原(?:主协议|框架协议|经销协议|三方协议|保密协议|采购协议|服务协议|合同))/g;

  for (const doc of sourceDocs) {
    const text = String(doc.text || '');
    if (!text.trim()) continue;
    const stemNorm = normalizeRefKey(path.basename(doc.source, path.extname(doc.source)));
    const titleLinesNorm = normalizeRefKey(
      text
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter((l) => l && !/^[-=_*]{3,}$/.test(l))
        .slice(0, 2)
        .filter((l) => l.length <= 100 && !/[。.]\s+\S/.test(l))
        .join(' ')
    );

    for (const m of text.matchAll(enExhibitRe)) {
      const candidate = m[1].replace(/\s+/g, ' ').trim();
      if (/\[|_|X{2,}/i.test(candidate)) continue;
      recordRef(candidate, 'exhibit', doc.source);
    }
    for (const m of text.matchAll(cnExhibitRe)) {
      recordRef(m[1].replace(/\s+/g, ''), 'exhibit', doc.source);
    }
    for (const m of text.matchAll(enAgreementRe)) {
      const candidate = m[1].replace(/\s+/g, ' ').trim();
      const candNorm = normalizeRefKey(candidate);
      const isSelfTitle = stemNorm.includes(candNorm) || titleLinesNorm.includes(candNorm);
      const hasExternalCue = new RegExp(
        `(?:pursuant\\s+to|under|referenced\\s+in|supplement(?:ing|s)?|amend(?:ing|s)?|modif(?:ying|ies)|replac(?:ing|es)|supersed(?:ing|es)|terminat(?:ing|es)|original|prior|underlying|existing|separate|attached)\\s+(?:the\\s+)?${escapeRegExpForRef(candidate)}`,
        'i'
      ).test(text);
      if (isSelfTitle && !hasExternalCue) continue;
      recordRef(candidate, 'agreement', doc.source);
    }
    for (const m of text.matchAll(cnBookTitleRe)) {
      const title = m[1].trim();
      if (!/(?:协议|合同|备忘录|确认函|补充|附件|授权书|清单|条例|办法|规则|承诺函)/.test(title)) continue;
      const titleNorm = normalizeRefKey(title);
      if (stemNorm && stemNorm.includes(titleNorm)) continue;
      recordRef(title, 'agreement_cn', doc.source);
    }
    for (const m of text.matchAll(cnOrigAgreementRe)) {
      recordRef(m[1], 'agreement_cn', doc.source);
    }
  }

  const linked = [];
  const internal = [];
  const awaiting = [];

  for (const entry of refMap.values()) {
    const citedByList = Array.from(entry.citedBy);
    let resolvedTarget = null;
    let status = 'awaiting';

    for (const src of citedByList) {
      const docObj = sourceDocs.find((d) => d.source === src);
      const sibling = matchSiblingSourceFile(entry, sourceDocs, src);
      if (sibling) {
        resolvedTarget = sibling;
        status = 'linked';
        break;
      }
      if (docObj && isDefinedInternally(entry, docObj.text)) {
        resolvedTarget = `${src}（本文件内含）`;
        status = 'internal';
      }
    }

    const row = {
      label: entry.label,
      kind: entry.kind,
      mentions: entry.mentions,
      citedBy: citedByList,
      status,
      target: resolvedTarget,
    };
    if (status === 'linked') linked.push(row);
    else if (status === 'internal') internal.push(row);
    else awaiting.push(row);
  }

  const byMentions = (a, b) => b.mentions - a.mentions || a.label.localeCompare(b.label);
  linked.sort(byMentions);
  internal.sort(byMentions);
  awaiting.sort(byMentions);

  return {
    sourceCount: sourceDocs.length,
    linked,
    internal,
    awaiting,
  };
}

export function formatReferenceMapMarkdown({ meta, analysis }) {
  const lines = [
    '# 跨文件引用与缺失底稿雷达（Reference Web & Awaiting Source Map）',
    '',
    `- **案件编号**：\`${meta?.caseId || '-'}\``,
    `- **扫描原件数**：${analysis.sourceCount} 份`,
    `- **跨文件已链接 [Linked]**：${analysis.linked.length} 项`,
    `- **本文件内含 [Internal]**：${analysis.internal.length} 项`,
    `- **待补底稿 [Awaiting Source]**：${analysis.awaiting.length} 项`,
    '',
  ];

  lines.push('## 一、待补底稿清单（`[Awaiting Source]` — 优先排查）');
  if (analysis.awaiting.length === 0) {
    lines.push('- ✅ 未发现缺失的外部协议或附件引用。');
  } else {
    lines.push('| 引用对象 | 类型 | 提及次数 | 来源文件 | 审阅动作建议 |');
    lines.push('|---|---|---:|---|---|');
    for (const r of analysis.awaiting) {
      const kindLabel = r.kind === 'exhibit' ? '附件/附表' : '关联协议';
      lines.push(
        `| \`${r.label}\` | ${kindLabel} | ${r.mentions} | ${r.citedBy.map((s) => `\`${s}\``).join(', ')} | 确认业务是否已提供底稿，避免盲审条款冲突 |`
      );
    }
  }

  lines.push('', '## 二、已入卷跨文件链接（`[Linked]`）');
  if (analysis.linked.length === 0) {
    lines.push('- *(当前案件未检出跨文件双向链接)*');
  } else {
    lines.push('| 引用对象 | 提及次数 | 引用方 (`CITES`) | 落盘目标 (`TARGET`) |');
    lines.push('|---|---:|---|---|');
    for (const r of analysis.linked) {
      lines.push(
        `| \`${r.label}\` | ${r.mentions} | ${r.citedBy.map((s) => `\`${s}\``).join(', ')} | \`${r.target}\` |`
      );
    }
  }

  lines.push('', '## 三、本文件内含附件/附表（`[Internal]`）');
  if (analysis.internal.length === 0) {
    lines.push('- *(未检出独立内含附表标题)*');
  } else {
    for (const r of analysis.internal) {
      lines.push(`- \`${r.label}\`（×${r.mentions}）→ ${r.target}`);
    }
  }

  return lines.join('\n') + '\n';
}

export async function prepMatterSources(caseDir, archivedFiles = null, options = {}) {
  const srcDir = path.join(caseDir, '01_source');
  const workDir = path.join(caseDir, '02_work');
  fs.mkdirSync(workDir, { recursive: true });

  const files = archivedFiles
    ? archivedFiles
    : fs.existsSync(srcDir)
      ? fs
          .readdirSync(srcDir, { withFileTypes: true })
          .filter((f) => f.isFile() && !isIgnoredFileName(f.name))
          .map((f) => f.name)
      : [];

  const meta = readCaseMetadata(caseDir, options);
  const stanceInput = options.stance || inferStanceFromHints(meta.type, meta.subject, files.join(' '));

  const docxFiles = files.filter((f) => f.toLowerCase().endsWith('.docx'));
  const pdfFiles = files.filter((f) => f.toLowerCase().endsWith('.pdf'));
  const results = [];
  const sourceEntries = [];
  const sourceTextsForRef = [];
  const detectedEntitiesSet = new Set();
  const detectedStances = [];
  const bilingualFlags = [];
  const allErrors = [];
  const allHighs = [];
  const allWarnings = [];
  const allInfo = [];
  let totalPlaceholders = 0;

  async function runSourceLint(targetPath, sourceLabel) {
    const lintRes = await lintContractAndDeliverables({
      contractPath: targetPath,
      stance: stanceInput,
      jurisdiction: meta.jurisdiction,
    });
    const prefix = files.length > 1 ? `[${sourceLabel}] ` : '';
    for (const e of lintRes.errors || []) allErrors.push(`${prefix}${e}`);
    for (const h of lintRes.highs || []) allHighs.push(`${prefix}${h}`);
    for (const w of lintRes.warnings || []) allWarnings.push(`${prefix}${w}`);
    for (const inf of lintRes.info || []) allInfo.push(`${prefix}${inf}`);
    for (const ent of lintRes.detectedEntities || []) detectedEntitiesSet.add(ent);
    if (lintRes.detectedStance) detectedStances.push(lintRes.detectedStance);
    if (lintRes.isBilingualDocx) {
      bilingualFlags.push(`${sourceLabel}: 检出双语双栏对照表`);
    }
    totalPlaceholders += Number(lintRes.totalPlaceholders || 0);
    return lintRes;
  }

  for (const f of files) {
    const srcPath = path.join(srcDir, f);
    if (!fs.existsSync(srcPath)) continue;
    const ext = path.extname(f).toLowerCase();
    const stem = path.basename(f, path.extname(f));

    if (ext === '.docx') {
      const outName = docxFiles.length === 1 ? 'contract_index.md' : `${stem}_index.md`;
      const outPath = path.join(workDir, outName);
      const res = await prepDocxForReview(srcPath, outPath);
      const lintRes = await runSourceLint(srcPath, f);
      const biTables = Array.isArray(res.bilingualTables) ? res.bilingualTables : [];
      if (biTables.length > 0) {
        const desc = biTables
          .map((t) => (typeof t === 'object' && t !== null ? `Table #${t.tableIndex} (${t.startId}-${t.endId})` : `Table #${t}`))
          .join(', ');
        bilingualFlags.push(`${f}: 双语双栏表 ${biTables.length} 张 [${desc}]`);
      } else if (lintRes.isBilingualDocx) {
        bilingualFlags.push(`${f}: 检出双语双栏对照表`);
      }
      const biTag = biTables.length > 0 || lintRes.isBilingualDocx ? ', 含双语双栏表' : '';
      const summary = `${res.docParagraphCount} 正文段/${res.tableCount} 表格${biTag}, 修订+${res.markupSummary.insertions}/-${res.markupSummary.deletions}, 批注${res.markupSummary.comments}条`;
      const item = {
        source: f,
        kind: 'docx',
        outPath,
        summary,
        bilingualTables: biTables,
        lint: lintRes,
      };
      results.push(item);
      sourceTextsForRef.push({
        source: f,
        text: fs.existsSync(outPath) ? fs.readFileSync(outPath, 'utf8') : '',
      });
      sourceEntries.push({
        source: f,
        kind: 'docx',
        outPath,
        summary,
        placeholders: Number(lintRes.totalPlaceholders || 0),
        isLikelyScan: false,
      });
    } else if (ext === '.pdf') {
      const outName = pdfFiles.length === 1 ? 'extracted.md' : `${stem}_extracted.md`;
      const outPath = path.join(workDir, outName);
      const res = await extractPdfToMarkdown(srcPath, outPath);
      const lintRes = await runSourceLint(outPath, f);
      const summary = `${res.numPages} 页, 平均 ${res.avgChars.toFixed(1)} 字/页${res.isLikelyScan ? ' (疑似扫描件，建议 ocr.mjs)' : ''}`;
      const item = {
        source: f,
        kind: 'pdf',
        outPath,
        summary,
        lint: lintRes,
      };
      results.push(item);
      sourceTextsForRef.push({
        source: f,
        text: fs.existsSync(outPath) ? fs.readFileSync(outPath, 'utf8') : '',
      });
      sourceEntries.push({
        source: f,
        kind: 'pdf',
        outPath,
        summary,
        placeholders: Number(lintRes.totalPlaceholders || 0),
        isLikelyScan: Boolean(res.isLikelyScan),
      });
    } else if (ext === '.md' || ext === '.txt') {
      const lintRes = await runSourceLint(srcPath, f);
      const rawText = fs.readFileSync(srcPath, 'utf8');
      sourceTextsForRef.push({ source: f, text: rawText });
      const lineCount = rawText.split(/\r?\n/).filter((l) => l.trim()).length;
      sourceEntries.push({
        source: f,
        kind: ext.slice(1),
        outPath: null,
        summary: `${lineCount} 非空行`,
        placeholders: Number(lintRes.totalPlaceholders || 0),
        isLikelyScan: false,
      });
    } else if (IMAGE_EXTENSIONS.has(ext)) {
      sourceEntries.push({
        source: f,
        kind: 'image',
        outPath: null,
        summary: '图片/扫描件（建议 ocr.mjs 离线识别）',
        placeholders: 0,
        isLikelyScan: true,
      });
    } else {
      sourceEntries.push({
        source: f,
        kind: ext ? ext.slice(1) : 'file',
        outPath: null,
        summary: '辅助附件',
        placeholders: 0,
        isLikelyScan: false,
      });
    }
  }

  const referenceAnalysis = analyzeCrossDocumentReferences(sourceTextsForRef);
  const referenceMapPath = path.join(workDir, 'reference_map.md');
  fs.writeFileSync(referenceMapPath, formatReferenceMapMarkdown({ meta, analysis: referenceAnalysis }), 'utf8');

  const triageBriefPath = path.join(workDir, 'triage_brief.md');
  const briefMd = formatTriageBrief({
    caseDir,
    meta,
    stanceInput,
    detectedStances,
    sourceEntries,
    detectedEntities: Array.from(detectedEntitiesSet),
    bilingualFlags,
    totalPlaceholders,
    referenceAnalysis,
    allHighs,
    allWarnings,
    allErrors,
    allInfo,
  });
  fs.writeFileSync(triageBriefPath, briefMd, 'utf8');
  Object.defineProperty(results, 'triageBriefPath', { value: triageBriefPath, enumerable: false });
  Object.defineProperty(results, 'referenceMapPath', { value: referenceMapPath, enumerable: false });
  Object.defineProperty(results, 'referenceAnalysis', { value: referenceAnalysis, enumerable: false });
  Object.defineProperty(results, 'detectedStances', { value: detectedStances, enumerable: false });
  return results;
}

const KEY_TERM_ALIASES = {
  agreementName: ['agreementName', '协议名称', 'name'],
  counterparty: ['counterparty', '对方', 'party'],
  region: ['region', '区域', 'territory'],
  exclusivity: ['exclusivity', '独家性'],
  term: ['term', '期限'],
  moq: ['moq', '最低采购量'],
  pricingPayment: ['pricingPayment', '价格/付款', 'payment'],
  incoterms: ['incoterms', 'Incoterms'],
  governingLaw: ['governingLaw', '准据法', 'law'],
  disputeResolution: ['disputeResolution', '争议解决', 'dispute'],
  termination: ['termination', '终止条件'],
  indemnityRisk: ['indemnityRisk', '终止补偿风险', 'risk'],
  notes: ['notes', '备注'],
};

export const KEY_TERM_MISSING_TOKENS = Object.freeze({
  NOT_FOUND: '未约定',
  INSUFFICIENT_SOURCE: '缺底稿待核',
  NOT_APPLICABLE: '不适用',
});

const KEY_TERM_SENTINEL_MAP = new Map([
  ['not_found', KEY_TERM_MISSING_TOKENS.NOT_FOUND],
  ['not found', KEY_TERM_MISSING_TOKENS.NOT_FOUND],
  ['none', KEY_TERM_MISSING_TOKENS.NOT_FOUND],
  ['insufficient_source', KEY_TERM_MISSING_TOKENS.INSUFFICIENT_SOURCE],
  ['insufficient_document_text', KEY_TERM_MISSING_TOKENS.INSUFFICIENT_SOURCE],
  ['missing_source', KEY_TERM_MISSING_TOKENS.INSUFFICIENT_SOURCE],
  ['n/a', KEY_TERM_MISSING_TOKENS.NOT_APPLICABLE],
  ['not_applicable', KEY_TERM_MISSING_TOKENS.NOT_APPLICABLE],
  ['not applicable', KEY_TERM_MISSING_TOKENS.NOT_APPLICABLE],
]);

function normalizeKeyTermValue(val) {
  if (val === undefined || val === null) return undefined;
  const s = String(val).trim();
  const mapped = KEY_TERM_SENTINEL_MAP.get(s.toLowerCase());
  return mapped || s;
}

export function normalizeKeyTermsPayload(rawObj = {}) {
  const out = {};
  for (const [field, keys] of Object.entries(KEY_TERM_ALIASES)) {
    for (const k of keys) {
      if (rawObj[k] !== undefined) {
        out[field] = normalizeKeyTermValue(rawObj[k]);
        break;
      }
    }
  }
  const rawEvidence = rawObj.evidence ?? rawObj['证据锚点'] ?? rawObj.evidenceRefs;
  if (rawEvidence !== undefined && rawEvidence !== null) {
    let evStr = '';
    if (typeof rawEvidence === 'string') {
      evStr = rawEvidence.trim();
    } else if (typeof rawEvidence === 'object' && !Array.isArray(rawEvidence)) {
      evStr = Object.entries(rawEvidence)
        .filter(([, v]) => v !== undefined && v !== null && String(v).trim() !== '')
        .map(([k, v]) => `${k}=${String(v).trim()}`)
        .join('; ');
    }
    if (evStr) {
      const tag = `[证据锚点: ${evStr}]`;
      const baseNotes = out.notes ? String(out.notes).trim() : '';
      if (!baseNotes.includes(tag)) {
        out.notes = baseNotes ? `${baseNotes} ${tag}` : tag;
      }
    }
  }
  return out;
}

export function validateKeyTermsRow(row) {
  const errors = [];
  const warnings = [];
  const contentCells = row.slice(1, 14).map((c) => String(c ?? '').trim());
  if (contentCells.every((c) => c === '')) {
    errors.push(
      `关键条款记录 [${row[0]}] 禁止写入空行：至少须填报协议名称或核心条款；缺失字段请显式区分标注「未约定」「缺底稿待核」或「不适用」`
    );
    return { errors, warnings };
  }
  const coreCols = [
    [1, '协议名称'],
    [2, '对方'],
    [3, '区域'],
    [9, '准据法'],
  ];
  const missingCore = coreCols.filter(([idx]) => !String(row[idx] ?? '').trim()).map(([, label]) => label);
  if (missingCore.length > 0) {
    warnings.push(
      `关键条款 [${row[0]}] 缺少核心基础列（${missingCore.join('、')}）；若确实无约定或无底稿，建议显式填写「未约定」/「缺底稿待核」/「不适用」`
    );
  }
  return { errors, warnings };
}

export function upsertKeyTerms({
  rootDir = DEFAULT_ROOT,
  caseId,
  agreementName,
  counterparty,
  region,
  exclusivity,
  term,
  moq,
  pricingPayment,
  incoterms,
  governingLaw,
  disputeResolution,
  termination,
  indemnityRisk,
  notes,
  strict = false,
}) {
  const cleanId = String(caseId || '').trim();
  if (!/^\d{4}-\d{3}$/.test(cleanId)) {
    throw new Error(`无效案件编号格式 "${caseId}"（应为 YYYY-NNN）`);
  }
  const mattersDir = path.join(rootDir, 'matters');
  ensureLocalRegisters(mattersDir);
  const registerPath = path.join(mattersDir, '_register.csv');
  const keyTermsPath = path.join(mattersDir, '_key-terms.csv');
  if (!fs.existsSync(registerPath) || !fs.existsSync(keyTermsPath)) {
    throw new Error(`找不到案件台账或关键条款表: ${mattersDir}`);
  }

  const regRows = parseCsv(fs.readFileSync(registerPath, 'utf8'));
  const hasCase = regRows.some((r, idx) => idx > 0 && String(r[0] || '').trim() === cleanId);
  if (!hasCase) {
    throw new Error(`在 _register.csv 中找不到案件编号 "${cleanId}"，无法写入 _key-terms.csv（外键校验拦截）`);
  }

  const ktRows = parseCsv(fs.readFileSync(keyTermsPath, 'utf8'));
  const existingIdx = ktRows.findIndex((r, idx) => idx > 0 && String(r[0] || '').trim() === cleanId);
  const incoming = [
    cleanId,
    normalizeKeyTermValue(agreementName),
    normalizeKeyTermValue(counterparty),
    normalizeKeyTermValue(region),
    normalizeKeyTermValue(exclusivity),
    normalizeKeyTermValue(term),
    normalizeKeyTermValue(moq),
    normalizeKeyTermValue(pricingPayment),
    normalizeKeyTermValue(incoterms),
    normalizeKeyTermValue(governingLaw),
    normalizeKeyTermValue(disputeResolution),
    normalizeKeyTermValue(termination),
    normalizeKeyTermValue(indemnityRisk),
    normalizeKeyTermValue(notes),
  ];

  let targetRow;
  if (existingIdx !== -1) {
    targetRow = ktRows[existingIdx].slice();
    while (targetRow.length < 14) targetRow.push('');
    for (let c = 1; c < 14; c++) {
      if (incoming[c] !== undefined) targetRow[c] = String(incoming[c]);
    }
  } else {
    targetRow = incoming.map((v, idx) => (idx === 0 ? cleanId : v !== undefined ? String(v) : ''));
  }

  const validation = validateKeyTermsRow(targetRow);
  if (validation.errors.length > 0) {
    throw new Error(validation.errors.join('；'));
  }
  if (strict && validation.warnings.length > 0) {
    throw new Error(validation.warnings.join('；'));
  }

  if (existingIdx !== -1) {
    ktRows[existingIdx] = targetRow;
  } else {
    ktRows.push(targetRow);
  }

  fs.writeFileSync(keyTermsPath, serializeCsvWithBom(ktRows), 'utf8');
  Object.defineProperty(targetRow, 'validationWarnings', { value: validation.warnings, enumerable: false });
  return targetRow;
}

export function lockMatterDirSources(rootDir, caseId) {
  const mattersDir = path.join(rootDir, 'matters');
  const locked = [];
  if (!fs.existsSync(mattersDir)) return locked;
  const prefix = `${String(caseId).trim()}_`;
  for (const d of fs.readdirSync(mattersDir, { withFileTypes: true })) {
    if (!d.isDirectory() || (!d.name.startsWith(prefix) && d.name !== String(caseId).trim())) continue;
    const srcDir = path.join(mattersDir, d.name, '01_source');
    if (!fs.existsSync(srcDir)) continue;
    for (const f of fs.readdirSync(srcDir, { withFileTypes: true })) {
      if (!f.isFile() || f.name === '.gitkeep' || f.name.startsWith('~$')) continue;
      const full = path.join(srcDir, f.name);
      fs.chmodSync(full, 0o444);
      locked.push(path.relative(rootDir, full));
    }
  }
  return locked;
}

export function lockAllMatterSources({ rootDir = DEFAULT_ROOT } = {}) {
  const mattersDir = path.join(rootDir, 'matters');
  const locked = [];
  if (!fs.existsSync(mattersDir)) return locked;

  for (const d of fs.readdirSync(mattersDir, { withFileTypes: true })) {
    if (!d.isDirectory() || d.name === '_TEMPLATE') continue;
    const srcDir = path.join(mattersDir, d.name, '01_source');
    if (!fs.existsSync(srcDir)) continue;
    for (const f of fs.readdirSync(srcDir, { withFileTypes: true })) {
      if (!f.isFile() || f.name === '.gitkeep' || f.name.startsWith('~$')) continue;
      const full = path.join(srcDir, f.name);
      fs.chmodSync(full, 0o444);
      locked.push(path.relative(rootDir, full));
    }
  }
  return locked;
}

function inferJurisdictionFromName(text) {
  const s = String(text ?? '');
  const hits = [];
  const add = (code) => {
    if (!hits.includes(code)) hits.push(code);
  };
  if (/(?:德英|德国|deutsch|arbeitsvertrag|gmbh|ludwigsburg|(?<![a-z0-9])de(?![a-z0-9]))/i.test(s)) add('DE');
  if (/(?:加州|california|(?<![a-z0-9])(?:ccpa|cpra|16600|2870|us-ca)(?![a-z0-9]))/i.test(s)) add('US-CA');
  else if (/(?:德州|texas|richmond|(?<![a-z0-9])us-tx(?![a-z0-9]))/i.test(s)) add('US-TX');
  else if (/(?:美国|北美|(?<![a-z0-9])(?:peo|ucc-1|w-?9|us|usa|delaware|new\s*york)(?![a-z0-9]))/i.test(s)) add('US');
  if (/(?:英国|(?<![a-z0-9])(?:uk|ukca|psti|england|london|ir35)(?![a-z0-9]))/i.test(s)) add('UK');
  if (/(?:欧盟|欧洲|法国|意大利|西班牙|葡萄牙|(?<![a-z0-9])(?:eu|fr|it|es|pt|vber|gdpr|gpsr)(?![a-z0-9]))/i.test(s)) add('EU');
  if (/(?:阿联酋|迪拜|(?<![a-z0-9])(?:uae|dubai|diac)(?![a-z0-9]))/i.test(s)) add('UAE');
  if (/(?:沙特|(?<![a-z0-9])(?:ksa|saudi|riyadh|saber)(?![a-z0-9]))/i.test(s)) add('KSA');
  if (/(?:澳洲|澳大利亚|新西兰|(?<![a-z0-9])(?:au|nz|rcm)(?![a-z0-9]))/i.test(s)) add('AU');
  if (/(?:香港|(?<![a-z0-9])(?:hk|hkiac)(?![a-z0-9]))/i.test(s)) add('HK');
  if (/(?:新加坡|(?<![a-z0-9])(?:sg|siac)(?![a-z0-9]))/i.test(s)) add('SG');
  return hits.length > 0 ? hits.join(',') : '待确认';
}

function inferInboxClassification(name, childNames = [], kind = 'file') {
  const combined = `${name} ${childNames.join(' ')}`;
  const jurisdiction = inferJurisdictionFromName(combined);

  let stance = 'auto';
  let type = '涉外法律事务';
  let skill = 'legal-memo-and-matters';
  let counterpartyHint = '待确认对方';

  if (/(?:劳动|雇佣|聘用|员工|用工|独立承包|兼职|(?<![a-z0-9])(?:peo|hro|arbeitsvertrag|employment|offer|contractor|consultant)(?![a-z0-9]))/i.test(combined)) {
    stance = 'employ';
    skill = 'overseas-employment-and-contractors';
    if (/(?:独立承包|(?<![a-z0-9])(?:contractor|consultant)(?![a-z0-9]))/i.test(combined)) {
      type = '海外独立承包商协议审核';
    } else if (/(?<![a-z0-9])(?:peo|hro)(?![a-z0-9])/i.test(combined)) {
      type = '海外用工与HRO合同审核';
    } else {
      type = '海外劳动合同审核';
    }
    if (jurisdiction.includes('DE')) counterpartyHint = 'ExampleCoDE_HR';
    else if (jurisdiction.includes('US')) counterpartyHint = 'US_HR';
    else counterpartyHint = 'OverseasHR';
  } else if (/(?:经销|代理|分销|distrib|(?<![a-z0-9])(?:dist|reseller|dealer|agent)(?![a-z0-9]))/i.test(combined)) {
    stance = 'sell';
    type = '经销协议审核';
    skill = 'distribution-agreement';
    counterpartyHint = 'Distributor';
  } else if (/(?:海外仓|寄售|软件|采购|外包|保密|物流|展会|(?<![a-z0-9])(?:3pl|consign\w*|warehouse|fulfillment|saas|vendor|service|nda|agency|event)(?![a-z0-9]))/i.test(combined)) {
    stance = 'buy';
    skill = 'commercial-service-contracts';
    if (/(?:保密|(?<![a-z0-9])nda(?![a-z0-9]))/i.test(combined)) type = 'NDA审核';
    else if (/(?:海外仓|寄售|(?<![a-z0-9])(?:3pl|consign\w*|warehouse|fulfillment)(?![a-z0-9]))/i.test(combined)) type = '海外仓与寄售协议审核';
    else if (/(?<![a-z0-9])saas(?![a-z0-9])/i.test(combined)) type = 'SaaS采购协议审核';
    else type = '商业服务采购审核';
    counterpartyHint = 'Vendor';
  } else if (/(?:红人|网红|达人|营销|促销|抽奖|社媒|(?<![a-z0-9])(?:kol|influencer|ugc|sweepstake\w*|giveaway|campaign)(?![a-z0-9]))/i.test(combined)) {
    stance = 'buy';
    type = '营销与KOL合规审核';
    skill = 'ecommerce-marketing-compliance';
    counterpartyHint = 'MarketingPartner';
  } else if (/(?:亚马逊|(?<![a-z0-9])(?:amazon|vine|brand\s*registry|listing|asin)(?![a-z0-9]))/i.test(combined)) {
    stance = 'sell';
    type = 'Amazon平台合规审核';
    skill = 'amazon-marketplace-compliance';
    counterpartyHint = 'AmazonChannel';
  } else if (/(?:隐私|退换货|质保|配送|政策|(?<![a-z0-9])(?:privacy|cookie|terms\s*of\s*sale|refund|warranty|shipping|policy)(?![a-z0-9]))/i.test(combined)) {
    stance = 'sell';
    type = '独立站Policy合规';
    skill = 'website-policies';
    counterpartyHint = 'ExampleCoDTC';
  } else if (/(?:认证|产品合规|内测|(?<![a-z0-9])(?:ce|ukca|fcc|ul|red|gpsr|battery|weee|machinery|cra|ai\s*act|rohs|reach|beta)(?![a-z0-9]))/i.test(combined)) {
    stance = 'sell';
    type = '产品合规评估';
    skill = 'product-regulatory-compliance';
    counterpartyHint = 'ExampleCoProduct';
  } else if (/(?:制裁|出口管制|反垄断|平行进口|(?<![a-z0-9])(?:sanction\w*|ofac|export|ear|eccn|antitrust|vber|rpm|fcpa|ukba)(?![a-z0-9]))/i.test(combined)) {
    stance = 'sell';
    type = '贸易与反垄断风险评估';
    skill = 'trade-competition-risk';
    counterpartyHint = 'TradeRisk';
  } else if (/(?:翻译|译本|translat)/i.test(combined)) {
    stance = 'auto';
    type = '保真法律翻译';
    skill = 'legal-translation';
    counterpartyHint = 'Translation';
  } else if (kind === 'image') {
    stance = 'auto';
    type = '图片/扫描件OCR待识别';
    skill = 'docx-tools';
    counterpartyHint = 'ScanOCR';
  }

  const stem = path.basename(name, path.extname(name)).replace(/^\d{8}[_-]?/, '') || name;
  const subjectHint = stem.slice(0, 32).replace(/"/g, '');
  return {
    type,
    stance,
    jurisdiction,
    skill,
    suggestedCounterparty: counterpartyHint,
    suggestedSubject: subjectHint,
  };
}

export function scanInbox({ rootDir = DEFAULT_ROOT } = {}) {
  const inboxDir = path.join(rootDir, 'inbox');
  const items = [];
  const byKind = { docx: 0, pdf: 0, image: 0, folder: 0, other: 0 };

  if (!fs.existsSync(inboxDir)) {
    return { inboxDir, items, totalCount: 0, byKind };
  }

  const entries = fs
    .readdirSync(inboxDir, { withFileTypes: true })
    .filter((e) => !isIgnoredFileName(e.name))
    .sort((a, b) => a.name.localeCompare(b.name));

  for (const entry of entries) {
    const fullPath = path.join(inboxDir, entry.name);
    const relPath = `inbox/${entry.name}`;
    let kind = 'other';
    let childFiles = [];
    let fileSummary = '';

    if (entry.isDirectory()) {
      kind = 'folder';
      childFiles = collectFilesRecursive(fullPath);
      const counts = { docx: 0, pdf: 0, image: 0, other: 0 };
      for (const cf of childFiles) {
        const cext = path.extname(cf.name).toLowerCase();
        if (cext === '.docx' || cext === '.doc') counts.docx++;
        else if (cext === '.pdf') counts.pdf++;
        else if (IMAGE_EXTENSIONS.has(cext)) counts.image++;
        else counts.other++;
      }
      byKind.folder++;
      const parts = [];
      if (counts.docx) parts.push(`${counts.docx} docx`);
      if (counts.pdf) parts.push(`${counts.pdf} pdf`);
      if (counts.image) parts.push(`${counts.image} 图片`);
      if (counts.other) parts.push(`${counts.other} 其他`);
      fileSummary = `多文件目录 (${childFiles.length} 个文件${parts.length ? ': ' + parts.join(', ') : ''})`;
    } else if (entry.isFile()) {
      const ext = path.extname(entry.name).toLowerCase();
      if (ext === '.docx' || ext === '.doc') {
        kind = 'docx';
        byKind.docx++;
        fileSummary = 'Word 文档';
      } else if (ext === '.pdf') {
        kind = 'pdf';
        byKind.pdf++;
        fileSummary = 'PDF 文档';
      } else if (IMAGE_EXTENSIONS.has(ext)) {
        kind = 'image';
        byKind.image++;
        fileSummary = '图片/扫描件';
      } else {
        kind = 'other';
        byKind.other++;
        fileSummary = ext ? `${ext.slice(1).toUpperCase()} 文件` : '常规文件';
      }
    } else {
      continue;
    }

    const meta = inferInboxClassification(
      entry.name,
      childFiles.map((c) => c.relPath),
      kind
    );
    const jurFlag = meta.jurisdiction && meta.jurisdiction !== '待确认' ? ` --jurisdiction "${meta.jurisdiction}"` : '';
    const stanceFlag = meta.stance ? ` --stance ${meta.stance}` : '';
    const packFlag = kind === 'image' ? '' : ' --pack';
    const intakeCmd = `node tools/legal.mjs intake "${meta.suggestedCounterparty}" "${meta.suggestedSubject}" --from "${relPath}"${stanceFlag} --type "${meta.type}"${jurFlag}${packFlag}`;
    const ocrCmd =
      kind === 'image'
        ? `node tools/ocr.mjs "${relPath}" "inbox/${path.basename(entry.name, path.extname(entry.name))}_ocr.md" --lang eng+chi_sim`
        : null;

    items.push({
      name: entry.name,
      relPath,
      kind,
      fileCount: entry.isDirectory() ? childFiles.length : 1,
      childFiles: childFiles.map((c) => c.relPath),
      fileSummary,
      ...meta,
      ocrCommand: ocrCmd,
      suggestedCommand: intakeCmd,
    });
  }

  return { inboxDir, items, totalCount: items.length, byKind };
}

function isClosedStatus(status) {
  const s = String(status ?? '').trim();
  return /^(?:已完成|已交付|已结案|已关闭|已归档|closed|done|completed)/i.test(s) || /(?:已完成|已交付|已结案)/.test(s);
}

export function getPortfolioDashboard({ rootDir = DEFAULT_ROOT } = {}) {
  const mattersDir = path.join(rootDir, 'matters');
  const regPath = path.join(mattersDir, '_register.csv');
  const rows = fs.existsSync(regPath) ? parseCsv(fs.readFileSync(regPath, 'utf8')).slice(1).filter((r) => String(r[0] || '').trim()) : [];

  const byStatus = {};
  const byType = {};
  const byJurisdiction = {};
  const overdue = [];
  const upcoming = [];

  const now = new Date();
  const todayStr = formatBeijingYmd(now);
  const plus14 = formatBeijingYmd(new Date(now.getTime() + 14 * 86400 * 1000));

  for (const r of rows) {
    const caseId = String(r[0] || '').trim();
    const date = String(r[1] || '').trim();
    const type = String(r[2] || '').trim() || '未分类';
    const counterparty = String(r[3] || '').trim() || '-';
    const jurisdiction = String(r[4] || '').trim() || '待确认';
    const status = String(r[5] || '').trim() || '未知';
    const due = String(r[6] || '').trim();
    const outputs = String(r[8] || '').trim();

    byStatus[status] = (byStatus[status] || 0) + 1;
    byType[type] = (byType[type] || 0) + 1;
    byJurisdiction[jurisdiction] = (byJurisdiction[jurisdiction] || 0) + 1;

    if (!isClosedStatus(status) && /^\d{4}-\d{2}-\d{2}$/.test(due)) {
      if (due < todayStr) {
        overdue.push({ caseId, counterparty, type, status, due });
      } else if (due <= plus14) {
        upcoming.push({ caseId, counterparty, type, status, due });
      }
    }
  }

  overdue.sort((a, b) => a.due.localeCompare(b.due));
  upcoming.sort((a, b) => a.due.localeCompare(b.due));

  const recentMatters = [...rows]
    .sort((a, b) => String(b[1] || '').localeCompare(String(a[1] || '')) || String(b[0] || '').localeCompare(String(a[0] || '')))
    .slice(0, 8)
    .map((r) => ({
      caseId: String(r[0] || '').trim(),
      date: String(r[1] || '').trim(),
      type: String(r[2] || '').trim(),
      counterparty: String(r[3] || '').trim(),
      jurisdiction: String(r[4] || '').trim(),
      status: String(r[5] || '').trim(),
      due: String(r[6] || '').trim(),
      outputs: String(r[8] || '').trim(),
    }));

  const inbox = scanInbox({ rootDir });

  return {
    rootDir,
    today: todayStr,
    totalMatters: rows.length,
    byStatus,
    byType,
    byJurisdiction,
    overdue,
    upcoming,
    pendingInboxCount: inbox.totalCount,
    inboxByKind: inbox.byKind,
    recentMatters,
  };
}

export function searchMatters({ rootDir = DEFAULT_ROOT, keyword } = {}) {
  const kw = String(keyword ?? '').trim();
  if (!kw) {
    throw new Error('必须提供搜索关键词 <keyword>');
  }
  const kwLower = kw.toLowerCase();
  const mattersDir = path.join(rootDir, 'matters');
  const regPath = path.join(mattersDir, '_register.csv');
  const ktPath = path.join(mattersDir, '_key-terms.csv');

  const registerMatches = [];
  if (fs.existsSync(regPath)) {
    const rows = parseCsv(fs.readFileSync(regPath, 'utf8'));
    const headers = rows[0] || [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!String(r[0] || '').trim()) continue;
      const hits = [];
      for (let c = 0; c < r.length; c++) {
        const val = String(r[c] || '');
        if (val.toLowerCase().includes(kwLower)) {
          hits.push({ field: headers[c] || `col${c}`, value: val });
        }
      }
      if (hits.length > 0) {
        registerMatches.push({
          caseId: String(r[0] || '').trim(),
          date: String(r[1] || '').trim(),
          type: String(r[2] || '').trim(),
          counterparty: String(r[3] || '').trim(),
          jurisdiction: String(r[4] || '').trim(),
          status: String(r[5] || '').trim(),
          hits,
        });
      }
    }
  }

  const keyTermMatches = [];
  if (fs.existsSync(ktPath)) {
    const rows = parseCsv(fs.readFileSync(ktPath, 'utf8'));
    const headers = rows[0] || [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!String(r[0] || '').trim()) continue;
      const hits = [];
      for (let c = 0; c < r.length; c++) {
        const val = String(r[c] || '');
        if (val.toLowerCase().includes(kwLower)) {
          hits.push({ field: headers[c] || `col${c}`, value: val });
        }
      }
      if (hits.length > 0) {
        keyTermMatches.push({
          caseId: String(r[0] || '').trim(),
          agreementName: String(r[1] || '').trim(),
          counterparty: String(r[2] || '').trim(),
          region: String(r[3] || '').trim(),
          hits,
        });
      }
    }
  }

  const outputFileMatches = [];
  if (fs.existsSync(mattersDir)) {
    for (const d of fs.readdirSync(mattersDir, { withFileTypes: true })) {
      if (!d.isDirectory() || d.name === '_TEMPLATE') continue;
      const outDir = path.join(mattersDir, d.name, '03_output');
      if (!fs.existsSync(outDir)) continue;
      const idMatch = d.name.match(/^(\d{4}-\d{3})(?:_|$)/);
      const caseId = idMatch ? idMatch[1] : d.name;
      for (const f of collectFilesRecursive(outDir)) {
        if (f.relPath.toLowerCase().includes(kwLower)) {
          outputFileMatches.push({
            caseId,
            folder: d.name,
            file: f.relPath,
            relPath: `matters/${d.name}/03_output/${f.relPath}`,
          });
        }
      }
    }
  }

  return {
    keyword: kw,
    registerMatches,
    keyTermMatches,
    outputFileMatches,
    totalMatches: registerMatches.length + keyTermMatches.length + outputFileMatches.length,
  };
}

function formatInboxReport(res) {
  const lines = [
    `📥 收件箱雷达 (${res.inboxDir}) — 待办 ${res.totalCount} 项`,
  ];
  if (res.totalCount === 0) {
    lines.push('  *(inbox/ 当前为空)*');
    return lines.join('\n');
  }
  lines.push(
    `  分类统计: docx=${res.byKind.docx} | pdf=${res.byKind.pdf} | 图片=${res.byKind.image} | 目录=${res.byKind.folder} | 其他=${res.byKind.other}`,
    ''
  );
  res.items.forEach((it, idx) => {
    lines.push(`${idx + 1}. [${it.kind}] ${it.name} (${it.fileSummary})`);
    lines.push(
      `   推测: 类型="${it.type}" | 立场=${it.stance} | 法域=${it.jurisdiction} | 建议技能=${it.skill}`
    );
    if (it.ocrCommand) {
      lines.push(`   OCR命令: ${it.ocrCommand}`);
    }
    lines.push(`   立卷命令: ${it.suggestedCommand}`);
  });
  return lines.join('\n');
}

function formatDashboardReport(dash) {
  const fmtMap = (obj) =>
    Object.entries(obj)
      .sort((a, b) => b[1] - a[1])
      .map(([k, v]) => `${k}: ${v}`)
      .join(' | ') || '暂无';

  const lines = [
    `📊 ExampleCo 涉外法务案件组合看板 (${dash.today})`,
    `- 案件总数: ${dash.totalMatters} | 待处理 inbox/: ${dash.pendingInboxCount} 项`,
    `- 按状态: ${fmtMap(dash.byStatus)}`,
    `- 按类型: ${fmtMap(dash.byType)}`,
    `- 按法域: ${fmtMap(dash.byJurisdiction)}`,
    `- 逾期未结 (${dash.overdue.length}): ${dash.overdue.length ? dash.overdue.map((x) => `${x.caseId}(${x.counterparty}, 截止${x.due})`).join('; ') : '无'}`,
    `- 14日内临期 (${dash.upcoming.length}): ${dash.upcoming.length ? dash.upcoming.map((x) => `${x.caseId}(${x.counterparty}, 截止${x.due})`).join('; ') : '无'}`,
    '',
    '最近案件:',
  ];
  if (dash.recentMatters.length === 0) {
    lines.push('  *(台账暂无案件记录)*');
  } else {
    for (const m of dash.recentMatters) {
      lines.push(
        `  - ${m.caseId} | ${m.date} | ${m.counterparty} | ${m.type} | ${m.jurisdiction || '-'} | ${m.status}${m.due ? ` (截止:${m.due})` : ''}`
      );
    }
  }
  return lines.join('\n');
}

function formatSearchReport(res) {
  const lines = [`🔍 检索 "${res.keyword}" — 共命中 ${res.totalMatches} 条记录`];
  lines.push('', `1) 案件台账 (_register.csv): ${res.registerMatches.length} 条`);
  for (const m of res.registerMatches) {
    lines.push(
      `   - [${m.caseId}] ${m.counterparty} (${m.type} | ${m.jurisdiction} | ${m.status}) — 命中字段: ${m.hits.map((h) => `${h.field}=${h.value}`).join('; ')}`
    );
  }
  lines.push('', `2) 关键条款表 (_key-terms.csv): ${res.keyTermMatches.length} 条`);
  for (const m of res.keyTermMatches) {
    lines.push(
      `   - [${m.caseId}] ${m.agreementName || m.counterparty} — 命中字段: ${m.hits.map((h) => `${h.field}=${h.value}`).join('; ')}`
    );
  }
  lines.push('', `3) 交付输出文件 (03_output/): ${res.outputFileMatches.length} 个`);
  for (const m of res.outputFileMatches) {
    lines.push(`   - [${m.caseId}] ${m.relPath}`);
  }
  return lines.join('\n');
}

function printHelp() {
  console.log(`用法:
  node tools/matter.mjs init <对方简称> <事项> [--from <文件或目录>] [--move] [--prep] [--stance <sell|buy|employ|auto>] [--type <类型>] [--jurisdiction <法域>] [--due <YYYY-MM-DD>] [--notes <备注>] [--root <目录>]
  node tools/matter.mjs prep <案件编号|目录> [--stance <sell|buy|employ|auto>] [--jurisdiction <法域>] [--root <目录>]
  node tools/matter.mjs inbox [--root <目录>] [--json]
  node tools/matter.mjs dashboard [--root <目录>] [--json]
  node tools/matter.mjs search <关键词> [--root <目录>] [--json]
  node tools/matter.mjs update <案件编号> [--status <状态>] [--outputs <交付文件分号分隔>] [--jurisdiction <法域>] [--due <日期>] [--notes <备注>]
  node tools/matter.mjs key-terms <案件编号> [--json <kt.json>] [--name <协议名>] [--party <对方>] [--region <区域>] [--exclusivity <独家性>] [--term <期限>] [--moq <MOQ>] [--payment <付款>] [--incoterms <贸易术语>] [--law <准据法>] [--dispute <争议解决>] [--termination <终止>] [--risk <补偿风险>] [--notes <备注>]
  node tools/matter.mjs closeout <案件编号> [--status <状态>] [--outputs <分号分隔>] [--jurisdiction <法域>] [--due <日期>] [--notes <备注>] [--report-md <报告.md>] [--report-docx <报告.docx>] [--title <标题>] [--landscape] [--key-terms-json <kt.json>] [--lint-contract <清洁稿.docx|md>] [--stance <sell|buy|employ|auto>] [--redline <修订稿.docx>] [--strict]
  node tools/matter.mjs lock-sources [--root <工作区根目录>]
  node tools/matter.mjs list

说明:
  --prep:      立卷后自动离线提取 01_source 原件（.docx 生成单读索引、.pdf 提取文本），并产出 02_work/triage_brief.md 预检分诊卡。
  inbox:       只读扫描 inbox/ 文件与多文件子目录，自动推测类型/立场/法域并输出可复制的 legal.mjs intake 命令。
  key-terms:   免读整张 CSV 直接幂等新增或更新 _key-terms.csv（保持 UTF-8 BOM 与外键完整性）。
  closeout:    支持 --lint-contract 原子预检，完成报告 Markdown->Word 转换、双台账同步更新、交付清单核查及 01_source 只读锁复核。`);
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const raw = process.argv.slice(2);
  if (raw.length === 0 || raw.includes('--help') || raw.includes('-h')) {
    printHelp();
    process.exit(raw.length === 0 ? 1 : 0);
  }

  const cmd = raw[0];
  try {
    if (cmd === 'init') {
      const pos = [];
      const fromFiles = [];
      let moveFromInbox = false;
      let prep = false;
      let stance;
      let type = '涉外法律事务';
      let jurisdiction = '待确认';
      let due = '';
      let notes = '';
      let rootDir = DEFAULT_ROOT;

      for (let i = 1; i < raw.length; i++) {
        const a = raw[i];
        if (a === '--from' && raw[i + 1]) fromFiles.push(raw[++i]);
        else if (a === '--move') moveFromInbox = true;
        else if (a === '--prep') prep = true;
        else if (a === '--stance' && raw[i + 1]) stance = raw[++i].toLowerCase();
        else if (a === '--type' && raw[i + 1]) type = raw[++i];
        else if (a === '--jurisdiction' && raw[i + 1]) jurisdiction = raw[++i];
        else if (a === '--due' && raw[i + 1]) due = raw[++i];
        else if (a === '--notes' && raw[i + 1]) notes = raw[++i];
        else if (a === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
        else pos.push(a);
      }

      if (pos.length < 2) {
        printHelp();
        process.exit(1);
      }
      const res = initMatter({
        rootDir,
        counterparty: pos[0],
        subject: pos[1],
        type,
        jurisdiction,
        due,
        notes,
        fromFiles,
        moveFromInbox,
      });
      console.log(`已立卷 [${res.caseId}] -> matters/${res.folderName}`);
      if (res.archivedFiles.length > 0) {
        console.log(`已归档只读原件至 01_source/: ${res.archivedFiles.join(', ')}`);
      }
      if (prep && res.archivedFiles.length > 0) {
        const prepped = await prepMatterSources(res.caseDir, res.archivedFiles, {
          stance,
          jurisdiction,
          caseId: res.caseId,
          counterparty: pos[0],
          subject: pos[1],
          type,
          rootDir,
        });
        for (const p of prepped) {
          if (p.outPath) {
            console.log(`已预处理 (${p.kind}): ${path.relative(rootDir, p.outPath)} [${p.summary}]`);
          }
        }
        if (prepped.triageBriefPath) {
          console.log(`已生成预检分诊卡: ${path.relative(rootDir, prepped.triageBriefPath)}`);
        }
      }
    } else if (cmd === 'prep') {
      const pos = [];
      let stance;
      let jurisdiction;
      let rootDir = DEFAULT_ROOT;
      for (let i = 1; i < raw.length; i++) {
        const a = raw[i];
        if (a === '--stance' && raw[i + 1]) stance = raw[++i].toLowerCase();
        else if (a === '--jurisdiction' && raw[i + 1]) jurisdiction = raw[++i];
        else if (a === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
        else pos.push(a);
      }
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      const caseDir = resolveCaseDir(rootDir, pos[0]);
      const prepped = await prepMatterSources(caseDir, null, { stance, jurisdiction, rootDir });
      for (const p of prepped) {
        if (p.outPath) {
          console.log(`已预处理 (${p.kind}): ${path.relative(rootDir, p.outPath)} [${p.summary}]`);
        }
      }
      if (prepped.triageBriefPath) {
        console.log(`已生成预检分诊卡: ${path.relative(rootDir, prepped.triageBriefPath)}`);
      }
    } else if (cmd === 'inbox') {
      let rootDir = DEFAULT_ROOT;
      const asJson = raw.includes('--json');
      for (let i = 1; i < raw.length; i++) {
        if (raw[i] === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
      }
      const res = scanInbox({ rootDir });
      if (asJson) {
        console.log(JSON.stringify(res, null, 2));
      } else {
        console.log(formatInboxReport(res));
      }
    } else if (cmd === 'dashboard') {
      let rootDir = DEFAULT_ROOT;
      const asJson = raw.includes('--json');
      for (let i = 1; i < raw.length; i++) {
        if (raw[i] === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
      }
      const dash = getPortfolioDashboard({ rootDir });
      if (asJson) {
        console.log(JSON.stringify(dash, null, 2));
      } else {
        console.log(formatDashboardReport(dash));
      }
    } else if (cmd === 'search') {
      const pos = [];
      let rootDir = DEFAULT_ROOT;
      const asJson = raw.includes('--json');
      for (let i = 1; i < raw.length; i++) {
        if (raw[i] === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
        else if (raw[i] !== '--json') pos.push(raw[i]);
      }
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      const res = searchMatters({ rootDir, keyword: pos.join(' ') });
      if (asJson) {
        console.log(JSON.stringify(res, null, 2));
      } else {
        console.log(formatSearchReport(res));
      }
    } else if (cmd === 'update') {
      const pos = [];
      let status;
      let outputs;
      let jurisdiction;
      let due;
      let notes;
      let rootDir = DEFAULT_ROOT;

      for (let i = 1; i < raw.length; i++) {
        const a = raw[i];
        if (a === '--status' && raw[i + 1] !== undefined) status = raw[++i];
        else if (a === '--outputs' && raw[i + 1] !== undefined) outputs = raw[++i];
        else if (a === '--jurisdiction' && raw[i + 1] !== undefined) jurisdiction = raw[++i];
        else if (a === '--due' && raw[i + 1] !== undefined) due = raw[++i];
        else if (a === '--notes' && raw[i + 1] !== undefined) notes = raw[++i];
        else if (a === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
        else pos.push(a);
      }
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      const updated = updateMatter({
        rootDir,
        caseId: pos[0],
        status,
        outputs,
        jurisdiction,
        due,
        notes,
      });
      console.log(`已更新案件 [${updated[0]}] 台账状态: ${updated[5]}`);
    } else if (cmd === 'key-terms') {
      const pos = [];
      let jsonPath = null;
      let rootDir = DEFAULT_ROOT;
      const cliFields = {};
      const flagMap = {
        '--name': 'agreementName',
        '--party': 'counterparty',
        '--region': 'region',
        '--exclusivity': 'exclusivity',
        '--term': 'term',
        '--moq': 'moq',
        '--payment': 'pricingPayment',
        '--incoterms': 'incoterms',
        '--law': 'governingLaw',
        '--dispute': 'disputeResolution',
        '--termination': 'termination',
        '--risk': 'indemnityRisk',
        '--notes': 'notes',
      };

      for (let i = 1; i < raw.length; i++) {
        const a = raw[i];
        if (a === '--json' && raw[i + 1]) jsonPath = raw[++i];
        else if (a === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
        else if (flagMap[a] && raw[i + 1] !== undefined) cliFields[flagMap[a]] = raw[++i];
        else pos.push(a);
      }
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      let jsonFields = {};
      if (jsonPath) {
        if (!fs.existsSync(jsonPath)) throw new Error(`找不到关键条款 JSON 文件: "${jsonPath}"`);
        jsonFields = normalizeKeyTermsPayload(JSON.parse(fs.readFileSync(jsonPath, 'utf8')));
      }
      const row = upsertKeyTerms({ rootDir, caseId: pos[0], ...jsonFields, ...cliFields });
      for (const w of row.validationWarnings || []) console.warn(`[WARN] ${w}`);
      console.log(`已同步更新关键条款表 [${row[0]}]: ${row[1] || row[3] || 'OK'}`);
    } else if (cmd === 'closeout') {
      const pos = [];
      let status;
      let outputs;
      let jurisdiction;
      let due;
      let notes;
      let reportMd = null;
      let reportDocx = null;
      let title = '';
      let landscape = false;
      let keyTermsJson = null;
      let lintContract = null;
      let stance;
      let redlinePath = null;
      let strict = false;
      let rootDir = DEFAULT_ROOT;

      for (let i = 1; i < raw.length; i++) {
        const a = raw[i];
        if (a === '--status' && raw[i + 1] !== undefined) status = raw[++i];
        else if (a === '--outputs' && raw[i + 1] !== undefined) outputs = raw[++i];
        else if (a === '--jurisdiction' && raw[i + 1] !== undefined) jurisdiction = raw[++i];
        else if (a === '--due' && raw[i + 1] !== undefined) due = raw[++i];
        else if (a === '--notes' && raw[i + 1] !== undefined) notes = raw[++i];
        else if (a === '--report-md' && raw[i + 1]) reportMd = raw[++i];
        else if (a === '--report-docx' && raw[i + 1]) reportDocx = raw[++i];
        else if (a === '--title' && raw[i + 1] !== undefined) title = raw[++i];
        else if (a === '--landscape') landscape = true;
        else if (a === '--key-terms-json' && raw[i + 1]) keyTermsJson = raw[++i];
        else if (a === '--lint-contract' && raw[i + 1]) lintContract = raw[++i];
        else if (a === '--stance' && raw[i + 1]) stance = raw[++i].toLowerCase();
        else if (a === '--redline' && raw[i + 1]) redlinePath = raw[++i];
        else if (a === '--strict') strict = true;
        else if (a === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
        else pos.push(a);
      }
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      const caseId = pos[0];
      let caseDir = null;
      try {
        caseDir = resolveCaseDir(rootDir, caseId);
      } catch {
        caseDir = null;
      }

      // Atomic pre-flight checks BEFORE generating deliverables or mutating registers
      let ktFields = null;
      if (keyTermsJson) {
        if (!fs.existsSync(keyTermsJson)) throw new Error(`找不到关键条款 JSON 文件: "${keyTermsJson}"`);
        ktFields = normalizeKeyTermsPayload(JSON.parse(fs.readFileSync(keyTermsJson, 'utf8')));
      }

      if (lintContract) {
        if (!fs.existsSync(lintContract)) {
          throw new Error(`找不到待门禁校验合同文件: "${lintContract}"`);
        }
        let regJur = jurisdiction || '';
        if (!regJur && caseDir) {
          regJur = readCaseMetadata(caseDir, { rootDir, caseId }).jurisdiction;
        }
        const lintRes = await lintContractAndDeliverables({
          contractPath: lintContract,
          stance: stance || 'auto',
          jurisdiction: regJur,
          redlinePath,
          reportPath: reportMd,
        });
        for (const inf of lintRes.info || []) console.log(`[INFO] ${inf}`);
        for (const w of lintRes.warnings || []) console.log(`[WARN] ${w}`);
        for (const h of lintRes.highs || []) console.log(`[HIGH] ${h}`);
        for (const e of lintRes.errors || []) console.error(`[ERROR] ${e}`);
        if ((lintRes.errors?.length || 0) > 0 || (strict && (lintRes.highs?.length || 0) > 0)) {
          throw new Error(
            `合同/交付物静态门禁未通过 (${lintRes.errors.length} 项错误, ${lintRes.highs.length} 项高危)，已原子阻断结案归档`
          );
        }
      }

      if (reportMd) {
        const targetDocx = reportDocx || reportMd.replace(/\.md$/i, '.docx');
        await convertMdToDocx(reportMd, targetDocx, { title, landscape });
        console.log(`已生成报告 Word: ${targetDocx}`);
      }
      const updated = updateMatter({
        rootDir,
        caseId,
        status,
        outputs,
        jurisdiction,
        due,
        notes,
      });
      if (ktFields) {
        upsertKeyTerms({ rootDir, caseId, ...ktFields });
      }
      const locked = lockMatterDirSources(rootDir, caseId);

      if (outputs && caseDir) {
        const listed = String(outputs)
          .split(';')
          .map((s) => s.trim())
          .filter(Boolean);
        for (const item of listed) {
          const direct = path.resolve(caseDir, item);
          const underOutput = path.join(caseDir, '03_output', item);
          if (!fs.existsSync(direct) && !fs.existsSync(underOutput)) {
            console.warn(`⚠️ 警告: --outputs 列出的交付文件在案件目录中不存在: ${item}`);
          }
        }
      }

      console.log(
        `结案归档完成 [${updated[0]}] | 状态: ${updated[5]}${keyTermsJson ? ' | 关键条款表已同步' : ''} | 原件只读锁核验 ${locked.length} 个`
      );
    } else if (cmd === 'lock-sources') {
      let rootDir = DEFAULT_ROOT;
      for (let i = 1; i < raw.length; i++) {
        if (raw[i] === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
      }
      const locked = lockAllMatterSources({ rootDir });
      console.log(`已对 ${locked.length} 个 01_source 原件设置系统只读锁。`);
    } else if (cmd === 'list') {
      let rootDir = DEFAULT_ROOT;
      for (let i = 1; i < raw.length; i++) {
        if (raw[i] === '--root' && raw[i + 1]) rootDir = path.resolve(raw[++i]);
      }
      const mattersDir = path.join(rootDir, 'matters');
      ensureLocalRegisters(mattersDir);
      const registerPath = path.join(mattersDir, '_register.csv');
      const rows = parseCsv(fs.readFileSync(registerPath, 'utf8'));
      for (const r of rows.slice(1)) {
        console.log(`${r[0]} | ${r[1]} | ${r[3]} | ${r[5]} | ${r[8] || '-'}`);
      }
    } else {
      console.error(`错误: 未知子命令 "${cmd}"`);
      printHelp();
      process.exit(1);
    }
  } catch (err) {
    console.error(`错误: 案件台账操作失败 — ${err.message}`);
    process.exit(1);
  }
}
