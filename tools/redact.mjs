#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { applyDocxTranslations, extractDocxSegments } from './docx-translate.mjs';

const __dirname = path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1'));
const DEFAULT_TERMS_PATH = path.resolve(__dirname, '..', 'knowledge', 'redaction-terms.example.txt');
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export function loadCustomTerms(termsPath) {
  if (!termsPath || !fs.existsSync(termsPath)) return [];
  const lines = fs.readFileSync(termsPath, 'utf8').split(/\r?\n/);
  const items = [];
  for (const raw of lines) {
    const line = raw.trim();
    if (!line || line.startsWith('#')) continue;
    const pipeIdx = line.lastIndexOf('|');
    if (pipeIdx > 0) {
      const term = line.slice(0, pipeIdx).trim();
      const cat = line.slice(pipeIdx + 1).trim().toUpperCase().replace(/[^A-Z0-9_]/g, '') || 'TERM';
      if (term) items.push({ term, category: cat });
    } else {
      items.push({ term: line, category: 'TERM' });
    }
  }
  // Match longest terms first
  items.sort((a, b) => b.term.length - a.term.length);
  return items;
}

export function parseExtraTerms(rawInput) {
  if (!rawInput) return [];
  const entries = Array.isArray(rawInput)
    ? rawInput
    : String(rawInput).split(/[;\r\n]+/);
  const items = [];
  for (const raw of entries) {
    if (!raw) continue;
    if (typeof raw === 'object' && raw.term) {
      const term = String(raw.term).trim();
      const category = String(raw.category || 'TERM').trim().toUpperCase().replace(/[^A-Z0-9_]/g, '') || 'TERM';
      if (term) items.push({ term, category });
      continue;
    }
    const line = String(raw).trim();
    if (!line || line.startsWith('#')) continue;
    const pipeIdx = line.lastIndexOf('|');
    if (pipeIdx > 0) {
      const term = line.slice(0, pipeIdx).trim();
      const category = line.slice(pipeIdx + 1).trim().toUpperCase().replace(/[^A-Z0-9_]/g, '') || 'TERM';
      if (term) items.push({ term, category });
    } else {
      items.push({ term: line, category: 'TERM' });
    }
  }
  return items;
}

function mergeCustomTerms(baseTerms = [], extraTerms = []) {
  const seen = new Set();
  const merged = [];
  for (const item of [...extraTerms, ...baseTerms]) {
    if (!item || !item.term) continue;
    const key = `${item.term}`;
    if (seen.has(key)) continue;
    seen.add(key);
    merged.push({
      term: String(item.term),
      category: String(item.category || 'TERM').toUpperCase().replace(/[^A-Z0-9_]/g, '') || 'TERM',
    });
  }
  merged.sort((a, b) => b.term.length - a.term.length);
  return merged;
}

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

class Redactor {
  constructor(customTerms, includeAmounts) {
    this.customTerms = customTerms;
    this.includeAmounts = includeAmounts;
    this.counters = {};
    this.origToPlaceholder = new Map();
    this.placeholderToOrig = {};
  }

  getPlaceholder(original, category) {
    if (this.origToPlaceholder.has(original)) {
      return this.origToPlaceholder.get(original);
    }
    this.counters[category] = (this.counters[category] || 0) + 1;
    const ph = `[${category}_${this.counters[category]}]`;
    this.origToPlaceholder.set(original, ph);
    this.placeholderToOrig[ph] = original;
    return ph;
  }

  applyRegexOnSpans(spans, regex, category, validator = null) {
    const next = [];
    for (const span of spans) {
      if (span.locked) {
        next.push(span);
        continue;
      }
      const text = span.text;
      regex.lastIndex = 0;
      let lastIdx = 0;
      let match;
      while ((match = regex.exec(text)) !== null) {
        const val = match[0];
        if (!val || (validator && !validator(val))) {
          if (match.index === regex.lastIndex) regex.lastIndex++;
          continue;
        }
        if (match.index > lastIdx) {
          next.push({ text: text.slice(lastIdx, match.index), locked: false });
        }
        next.push({ text: this.getPlaceholder(val, category), locked: true });
        lastIdx = match.index + val.length;
      }
      if (lastIdx < text.length) {
        next.push({ text: text.slice(lastIdx), locked: false });
      }
    }
    return next;
  }

  redactPlain(text) {
    let spans = [{ text: String(text ?? ''), locked: false }];

    // 1. Custom terms from redaction-terms.example.txt
    for (const { term, category } of this.customTerms) {
      const re = new RegExp(escapeRegExp(term), 'g');
      spans = this.applyRegexOnSpans(spans, re, category);
    }

    // 2. Emails
    spans = this.applyRegexOnSpans(
      spans,
      /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/g,
      'EMAIL'
    );

    // 3. IBAN, US EIN, Chinese USCC (统一社会信用代码), and labeled bank/routing accounts
    spans = this.applyRegexOnSpans(
      spans,
      /\b[A-Z]{2}\d{2}(?:\s?[A-Z0-9]){11,30}\b/g,
      'IBAN'
    );
    spans = this.applyRegexOnSpans(
      spans,
      /\b(?:EIN|FEIN|Tax\s*ID(?:\s*No\.?)?)\s*[:#]?\s*\d{2}-\d{7}\b/gi,
      'EIN'
    );
    spans = this.applyRegexOnSpans(
      spans,
      /\b[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}\b/g,
      'USCC'
    );
    spans = this.applyRegexOnSpans(
      spans,
      /\b(?:Account\s*(?:No\.?|Number)|Acct\.?|Routing\s*(?:No\.?|Number)|ABA|SWIFT(?:\s*Code)?|BIC)\s*[:#]\s*[A-Z0-9-]{6,34}\b/gi,
      'ACCOUNT'
    );

    // 4. International & North American phone numbers (require >= 8 digits total to avoid dates)
    spans = this.applyRegexOnSpans(
      spans,
      /\+\d{1,3}[\s.-]?(?:\(?\d{1,4}\)?[\s.-]?){2,4}\d{2,5}|\(\d{3}\)[\s.-]?\d{3}[\s.-]\d{4}\b/g,
      'PHONE',
      (v) => (v.match(/\d/g) || []).length >= 8
    );

    // 5. Monetary amounts (only with --amounts)
    if (this.includeAmounts) {
      spans = this.applyRegexOnSpans(
        spans,
        /(?:USD|EUR|GBP|AUD|AED|SAR|CNY|RMB|US\$|€|£|\$)\s?\d{1,3}(?:,\d{3})*(?:\.\d+)?\b|\b\d{1,3}(?:,\d{3})*(?:\.\d+)?\s?(?:USD|EUR|GBP|AUD|AED|SAR|CNY|RMB)\b/g,
        'AMOUNT'
      );
    }

    return spans.map((s) => s.text).join('');
  }

  redactMarkedText(markedText) {
    // Preserve ⟦n⟧ / ⟦/n⟧ markers and [#N] / [header1#N] anchor tags
    const parts = String(markedText ?? '').split(/(⟦\/?\d+⟧|\[(?:(?:header|footer)\d*|footnotes|endnotes|comments)?#\d+\])/g);
    return parts
      .map((part) =>
        /^⟦\/?\d+⟧$/.test(part) || /^\[(?:(?:header|footer)\d*|footnotes|endnotes|comments)?#\d+\]$/.test(part)
          ? part
          : this.redactPlain(part)
      )
      .join('');
  }

  redactJsonValues(value, { preserveMarkers = true } = {}) {
    if (typeof value === 'string') {
      return preserveMarkers ? this.redactMarkedText(value) : this.redactPlain(value);
    }
    if (Array.isArray(value)) {
      return value.map((item) => this.redactJsonValues(item, { preserveMarkers }));
    }
    if (value && typeof value === 'object') {
      const out = {};
      for (const [k, v] of Object.entries(value)) {
        out[k] = this.redactJsonValues(v, { preserveMarkers });
      }
      return out;
    }
    return value;
  }

  getPlaceholderMap() {
    return { ...this.placeholderToOrig };
  }
}

export function createRedactor({
  includeAmounts = false,
  termsPath = DEFAULT_TERMS_PATH,
  extraTerms = [],
  existingPlaceholders = null,
} = {}) {
  const fileTerms = termsPath ? loadCustomTerms(termsPath) : [];
  const parsedExtra = parseExtraTerms(extraTerms);
  const customTerms = mergeCustomTerms(fileTerms, parsedExtra);
  const redactor = new Redactor(customTerms, Boolean(includeAmounts));
  if (existingPlaceholders && typeof existingPlaceholders === 'object') {
    for (const [ph, orig] of Object.entries(existingPlaceholders)) {
      redactor.placeholderToOrig[ph] = orig;
      redactor.origToPlaceholder.set(orig, ph);
      const m = ph.match(/^\[([A-Z0-9_]+)_(\d+)\]$/);
      if (m) {
        const cat = m[1];
        const num = Number(m[2]);
        redactor.counters[cat] = Math.max(redactor.counters[cat] || 0, num);
      }
    }
  }
  return redactor;
}

export function restoreMarkedText(text, placeholderToOrig) {
  const keys = Object.keys(placeholderToOrig || {}).sort((a, b) => b.length - a.length);
  if (keys.length === 0) return String(text ?? '');
  const re = new RegExp(keys.map(escapeRegExp).join('|'), 'g');
  const parts = String(text ?? '').split(/(⟦\/?\d+⟧)/g);
  return parts
    .map((part) => (/^⟦\/?\d+⟧$/.test(part) ? part : part.replace(re, (m) => placeholderToOrig[m] ?? m)))
    .join('');
}

export function restoreJsonValues(value, placeholderToOrig) {
  if (typeof value === 'string') {
    return restoreMarkedText(value, placeholderToOrig);
  }
  if (Array.isArray(value)) {
    return value.map((item) => restoreJsonValues(item, placeholderToOrig));
  }
  if (value && typeof value === 'object') {
    const out = {};
    for (const [k, v] of Object.entries(value)) {
      out[k] = restoreJsonValues(v, placeholderToOrig);
    }
    return out;
  }
  return value;
}

export function findResidualPlaceholders(text, placeholderToOrig = {}) {
  const str = String(text ?? '');
  const hits = [];
  const knownKeys = Object.keys(placeholderToOrig || {});

  // 1. Exact known placeholders still lingering after restore (should normally be 0)
  for (const ph of knownKeys) {
    if (str.includes(ph)) {
      hits.push({ token: ph, kind: 'exact_residual' });
    }
    // 2. Mutated variants: stripped brackets (PARTY_1) or fullwidth brackets 【PARTY_1】
    const inner = ph.replace(/^\[|\]$/g, '');
    if (inner) {
      const bareRe = new RegExp(`(?<![A-Za-z0-9_])${escapeRegExp(inner)}(?![A-Za-z0-9_])`, 'g');
      if (bareRe.test(str)) {
        hits.push({ token: inner, kind: 'bracket_mutated', expected: ph });
      }
    }
  }

  // 3. Generic unmapped or Chinese-translated placeholder patterns
  const genericPatterns = [
    /\[(?:PARTY|SELF|PRODUCT|TERM|EMAIL|IBAN|EIN|USCC|ACCOUNT|PHONE|AMOUNT)_\d+\]/g,
    /【(?:PARTY|SELF|PRODUCT|TERM|EMAIL|IBAN|EIN|USCC|ACCOUNT|PHONE|AMOUNT)_\d+】/g,
    /[\[\【](?:当事方|对方|甲方|乙方|主体|公司|产品|邮箱|电话|账号|金额|术语)_\d+[\]\】]/g,
  ];
  const seen = new Set(hits.map((h) => `${h.kind}:${h.token}`));
  for (const re of genericPatterns) {
    re.lastIndex = 0;
    let m;
    while ((m = re.exec(str)) !== null) {
      const key = `suspicious:${m[0]}`;
      if (!seen.has(key)) {
        seen.add(key);
        hits.push({ token: m[0], kind: 'suspicious_placeholder' });
      }
    }
  }

  return hits;
}

function getLocalName(node) {
  return node.localName || (node.nodeName ? node.nodeName.replace(/^[^:]+:/, '') : '');
}

function hasAncestorLocal(node, localName) {
  let cur = node ? node.parentNode : null;
  while (cur) {
    if (cur.nodeType === 1 && getLocalName(cur) === localName) return true;
    cur = cur.parentNode;
  }
  return false;
}

/**
 * Scrubs/restores XML nodes not covered by standard paragraph run-group extraction:
 * - <w:delText> (deleted Track Changes text)
 * - <w:t> inside <w:txbxContent> (textboxes/shapes)
 * - w:author attributes on <w:comment>, <w:ins>, <w:del> (if containing emails/custom terms)
 * - <dc:creator> / <cp:lastModifiedBy> in docProps/core.xml
 */
async function transformExtraDocxNodesOnZip(zip, transformFn) {
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const xmlNames = Object.keys(zip.files).filter(
    (n) => !zip.files[n].dir && (/^word\/.*\.xml$/i.test(n) || n === 'docProps/core.xml')
  );

  for (const part of xmlNames) {
    const origXml = await zip.file(part).async('string');
    const doc = parser.parseFromString(origXml, 'text/xml');
    if (!doc || !doc.documentElement) continue;
    let partChanged = false;

    if (part === 'docProps/core.xml') {
      for (const el of Array.from(doc.getElementsByTagName('*'))) {
        const ln = getLocalName(el);
        if ((ln === 'creator' || ln === 'lastModifiedBy') && el.textContent) {
          const updated = transformFn(el.textContent);
          if (updated !== el.textContent) {
            el.textContent = updated;
            partChanged = true;
          }
        }
      }
    } else {
      for (const el of Array.from(doc.getElementsByTagName('*'))) {
        const ln = getLocalName(el);
        if (ln === 'delText' || (ln === 't' && hasAncestorLocal(el, 'txbxContent'))) {
          const oldVal = el.textContent || '';
          if (oldVal) {
            const newVal = transformFn(oldVal);
            if (newVal !== oldVal) {
              el.textContent = newVal;
              partChanged = true;
            }
          }
        }
        if (ln === 'comment' || ln === 'ins' || ln === 'del') {
          const authorAttr = el.getAttribute('w:author') || el.getAttributeNS(W_NS, 'author');
          if (authorAttr) {
            const newAuthor = transformFn(authorAttr);
            if (newAuthor !== authorAttr) {
              el.setAttribute('w:author', newAuthor);
              partChanged = true;
            }
          }
        }
      }
    }

    if (partChanged) {
      let outXml = serializer.serializeToString(doc);
      const decl = origXml.match(/^<\?xml[^?]*\?>/);
      if (decl && !outXml.startsWith('<?xml')) {
        outXml = `${decl[0]}\r\n${outXml}`;
      }
      zip.file(part, outXml);
    }
  }
}

export async function redactFile(inPath, outPath, mapPath, options = {}) {
  const { includeAmounts = false, termsPath = DEFAULT_TERMS_PATH } = options;
  const customTerms = loadCustomTerms(termsPath);
  const redactor = new Redactor(customTerms, includeAmounts);
  const ext = path.extname(inPath).toLowerCase();

  if (ext === '.docx') {
    const zip = await JSZip.loadAsync(fs.readFileSync(inPath));
    const segs = await extractDocxSegments(zip, { includeComments: true });
    const trMap = {};
    for (const seg of segs) {
      trMap[seg.id] = redactor.redactMarkedText(seg.text);
    }
    await applyDocxTranslations(zip, trMap, null, {
      mode: 'zh',
      updateFonts: false,
      includeComments: true,
      returnZip: true,
    });
    await transformExtraDocxNodesOnZip(zip, (txt) => redactor.redactPlain(txt));
    for (const key of Object.keys(zip.files)) {
      if (zip.files[key].dir) delete zip.files[key];
    }
    const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true });
    fs.writeFileSync(outPath, outBuf);
  } else {
    const raw = fs.readFileSync(inPath, 'utf8');
    const redacted = redactor.redactPlain(raw);
    fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true });
    fs.writeFileSync(outPath, redacted, 'utf8');
  }

  fs.mkdirSync(path.dirname(path.resolve(mapPath)), { recursive: true });
  fs.writeFileSync(
    mapPath,
    JSON.stringify(
      {
        createdAt: new Date().toISOString(),
        sourceFile: path.basename(inPath),
        placeholders: redactor.placeholderToOrig,
      },
      null,
      2
    ),
    'utf8'
  );
  return Object.keys(redactor.placeholderToOrig).length;
}

export async function restoreFile(inPath, mapPath, outPath) {
  const mapData = JSON.parse(fs.readFileSync(mapPath, 'utf8'));
  const placeholderToOrig = mapData.placeholders || {};
  const ext = path.extname(inPath).toLowerCase();

  if (ext === '.docx') {
    const zip = await JSZip.loadAsync(fs.readFileSync(inPath));
    const segs = await extractDocxSegments(zip, { includeComments: true });
    const trMap = {};
    for (const seg of segs) {
      trMap[seg.id] = restoreMarkedText(seg.text, placeholderToOrig);
    }
    await applyDocxTranslations(zip, trMap, null, {
      mode: 'zh',
      updateFonts: false,
      includeComments: true,
      returnZip: true,
    });
    await transformExtraDocxNodesOnZip(zip, (txt) => restoreMarkedText(txt, placeholderToOrig));
    for (const key of Object.keys(zip.files)) {
      if (zip.files[key].dir) delete zip.files[key];
    }
    const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true });
    fs.writeFileSync(outPath, outBuf);
  } else {
    const raw = fs.readFileSync(inPath, 'utf8');
    const restored = restoreMarkedText(raw, placeholderToOrig);
    fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true });
    fs.writeFileSync(outPath, restored, 'utf8');
  }
}

function printHelp() {
  console.log(`用法:
  node tools/redact.mjs redact <输入.docx|md|txt> <脱敏输出> <map.json> [--amounts] [--terms <词表>]
  node tools/redact.mjs restore <已处理.docx|md|txt> <map.json> <还原输出>

说明:
  读取 knowledge/redaction-terms.example.txt 词表并自动识别邮箱、电话、IBAN/银行账号（加 --amounts 含金额），
  在本地替换为 [PARTY_1]、[EMAIL_1] 等占位符，映射关系写入 map.json（切勿外发）。
  支持 .md/.txt 及保留版式的 .docx（覆盖正文、页眉页脚、脚注尾注、批注 comments.xml、修订删除文本及文本框）往返还原。`);
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
    printHelp();
    process.exit(args.length === 0 ? 1 : 0);
  }

  const cmd = args[0];
  let includeAmounts = false;
  let termsPath = DEFAULT_TERMS_PATH;
  const pos = [];

  for (let i = 1; i < args.length; i++) {
    if (args[i] === '--amounts') {
      includeAmounts = true;
    } else if (args[i] === '--terms' && i + 1 < args.length) {
      termsPath = args[++i];
    } else {
      pos.push(args[i]);
    }
  }

  try {
    if (cmd === 'redact') {
      if (pos.length < 3) {
        printHelp();
        process.exit(1);
      }
      const [inPath, outPath, mapPath] = pos;
      if (!fs.existsSync(inPath)) {
        console.error(`错误: 找不到输入文件 "${inPath}"`);
        process.exit(1);
      }
      const count = await redactFile(inPath, outPath, mapPath, { includeAmounts, termsPath });
      console.log(`脱敏完成: 已替换 ${count} 个敏感实体 -> ${outPath} (映射表: ${mapPath})`);
    } else if (cmd === 'restore') {
      if (pos.length < 3) {
        printHelp();
        process.exit(1);
      }
      const [inPath, mapPath, outPath] = pos;
      if (!fs.existsSync(inPath) || !fs.existsSync(mapPath)) {
        console.error('错误: 找不到输入文件或 map.json');
        process.exit(1);
      }
      await restoreFile(inPath, mapPath, outPath);
      console.log(`已还原真实内容: ${outPath}`);
    } else {
      console.error(`错误: 未知子命令 "${cmd}"`);
      printHelp();
      process.exit(1);
    }
  } catch (err) {
    console.error(`错误: 脱敏处理失败 — ${err.message}`);
    process.exit(1);
  }
}
