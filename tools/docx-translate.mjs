#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { formatShortParagraphId, normalizeParagraphId } from './docx-redline.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const DEFAULT_GLOSSARY_PATH = path.resolve(__dirname, '..', 'knowledge', 'glossary.md');

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

async function loadZipFromInput(docxInput) {
  if (docxInput && typeof docxInput.file === 'function') {
    return docxInput;
  }
  const buf = Buffer.isBuffer(docxInput) || docxInput instanceof Uint8Array ? docxInput : fs.readFileSync(docxInput);
  return JSZip.loadAsync(buf);
}

function buildNormalizedTranslationsMap(translationsMap) {
  const normalized = Object.create(null);
  for (const [k, v] of Object.entries(translationsMap || {})) {
    const nk = normalizeParagraphId(k) || k;
    if (!(nk in normalized) || k === nk) {
      normalized[nk] = v;
    }
  }
  return normalized;
}

function sanitizeXmlText(str) {
  return String(str ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
}

function getOrderedWordParts(zip, { includeComments = false } = {}) {
  const names = Object.keys(zip.files).filter((n) => !zip.files[n].dir);
  const parts = [];
  if (names.includes('word/document.xml')) parts.push('word/document.xml');
  const headers = names.filter((n) => /^word\/header\d*\.xml$/i.test(n)).sort();
  const footers = names.filter((n) => /^word\/footer\d*\.xml$/i.test(n)).sort();
  parts.push(...headers, ...footers);
  if (names.includes('word/footnotes.xml')) parts.push('word/footnotes.xml');
  if (names.includes('word/endnotes.xml')) parts.push('word/endnotes.xml');
  if (includeComments && names.includes('word/comments.xml')) parts.push('word/comments.xml');
  return parts;
}

function getChildElements(node, localName = null) {
  const res = [];
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1) {
      if (!localName || c.localName === localName || c.nodeName === `w:${localName}` || c.nodeName === localName) {
        res.push(c);
      }
    }
  }
  return res;
}

function findFirstChild(node, localName) {
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && (c.localName === localName || c.nodeName === `w:${localName}` || c.nodeName === localName)) {
      return c;
    }
  }
  return null;
}

function hasChildElement(node, localName) {
  return findFirstChild(node, localName) !== null;
}

function collectRunsInParagraph(pNode) {
  const items = [];
  function walk(node) {
    for (let c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const ln = c.localName || c.nodeName.replace(/^[^:]+:/, '');
      // Do not descend into nested paragraphs, textboxes, drawings, deletions, or fallback blocks
      if (
        ln === 'p' ||
        ln === 'txbxContent' ||
        ln === 'del' ||
        ln === 'Fallback' ||
        ln === 'drawing' ||
        ln === 'pict'
      ) {
        if (ln === 'drawing' || ln === 'pict') items.push(null);
        continue;
      }
      if (ln === 'fldSimple') {
        items.push(null);
        continue;
      }
      if (ln === 'r') {
        if (hasChildElement(c, 'instrText') || hasChildElement(c, 'delText')) {
          items.push(null);
          continue;
        }
        const tNodes = getChildElements(c, 't');
        if (tNodes.length > 0 && !hasChildElement(c, 'tab') && !hasChildElement(c, 'br')) {
          items.push(c);
        } else if (tNodes.length > 0) {
          // Run mixes text and tab/break; keep separate from neighbors
          items.push(null);
          items.push(c);
          items.push(null);
        } else {
          items.push(null);
        }
        continue;
      }
      walk(c);
    }
  }
  walk(pNode);
  return items;
}

function serializeRPr(rNode) {
  const rPr = findFirstChild(rNode, 'rPr');
  if (!rPr) return '';
  const serializer = new XMLSerializer();
  // Strip transient xmlns declarations added by xmldom subtree serialization for accurate equality
  return serializer
    .serializeToString(rPr)
    .replace(/\s+xmlns(?::[A-Za-z0-9_-]+)?="[^"]*"/g, '');
}

function getRunText(rNode) {
  const tNodes = getChildElements(rNode, 't');
  return tNodes.map((t) => t.textContent || '').join('');
}

function groupRuns(items) {
  const groups = [];
  let breakSeen = false;
  for (const r of items) {
    if (r === null) {
      breakSeen = true;
      continue;
    }
    const sig = serializeRPr(r);
    const text = getRunText(r);
    const last = groups[groups.length - 1];
    if (!breakSeen && last && last.sig === sig) {
      last.runs.push(r);
      last.text += text;
    } else {
      groups.push({ sig, runs: [r], text });
    }
    breakSeen = false;
  }
  return groups;
}

function formatGroupsText(groups) {
  if (groups.length === 0) return '';
  if (groups.length === 1) return groups[0].text;
  return groups.map((g, idx) => `⟦${idx + 1}⟧${g.text}⟦/${idx + 1}⟧`).join('');
}

function parseTranslatedGroups(trText, expectedCount) {
  if (expectedCount <= 1) {
    return [String(trText ?? '')];
  }
  const map = new Map();
  const re = /⟦(\d+)⟧([\s\S]*?)⟦\/\1⟧/g;
  let m;
  while ((m = re.exec(trText)) !== null) {
    map.set(Number(m[1]), m[2]);
  }
  const result = [];
  for (let i = 1; i <= expectedCount; i++) {
    if (map.has(i)) {
      result.push(map.get(i));
    } else {
      // Fallback: if markers lost completely, put whole text in group 1 and empty in rest
      result.push(i === 1 && map.size === 0 ? String(trText ?? '') : '');
    }
  }
  return result;
}

function ensureSimSunAndCleanRtlOnRun(doc, rNode) {
  let rPr = findFirstChild(rNode, 'rPr');
  if (!rPr) {
    rPr = doc.createElementNS(W_NS, 'w:rPr');
    rNode.insertBefore(rPr, rNode.firstChild);
  }
  // Remove w:rtl
  for (const rtl of getChildElements(rPr, 'rtl')) {
    rPr.removeChild(rtl);
  }
  let rFonts = findFirstChild(rPr, 'rFonts');
  if (!rFonts) {
    rFonts = doc.createElementNS(W_NS, 'w:rFonts');
    const rStyle = findFirstChild(rPr, 'rStyle');
    if (rStyle && rStyle.nextSibling) {
      rPr.insertBefore(rFonts, rStyle.nextSibling);
    } else if (rStyle) {
      rPr.appendChild(rFonts);
    } else {
      rPr.insertBefore(rFonts, rPr.firstChild);
    }
  }
  rFonts.setAttribute('w:eastAsia', 'SimSun');
}

function cleanBidiOnParagraph(pNode) {
  const pPr = findFirstChild(pNode, 'pPr');
  if (!pPr) return;
  for (const bidi of getChildElements(pPr, 'bidi')) {
    pPr.removeChild(bidi);
  }
}

function stripNumPrAndBookmarks(pNode) {
  const pPr = findFirstChild(pNode, 'pPr');
  if (pPr) {
    for (const numPr of getChildElements(pPr, 'numPr')) {
      pPr.removeChild(numPr);
    }
  }
  const removeBookmarks = (node) => {
    const children = [];
    for (let c = node.firstChild; c; c = c.nextSibling) children.push(c);
    for (const c of children) {
      if (c.nodeType === 1) {
        const ln = c.localName || c.nodeName.replace(/^[^:]+:/, '');
        if (ln === 'bookmarkStart' || ln === 'bookmarkEnd') {
          node.removeChild(c);
        } else if (ln !== 'p') {
          removeBookmarks(c);
        }
      }
    }
  };
  removeBookmarks(pNode);
}

function writeTextToGroupRuns(doc, runs, text, updateFonts = true) {
  const clean = sanitizeXmlText(text);
  for (let i = 0; i < runs.length; i++) {
    const r = runs[i];
    if (updateFonts) ensureSimSunAndCleanRtlOnRun(doc, r);
    const tNodes = getChildElements(r, 't');
    for (let j = 0; j < tNodes.length; j++) {
      const t = tNodes[j];
      while (t.firstChild) t.removeChild(t.firstChild);
      if (i === 0 && j === 0) {
        t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
        t.appendChild(doc.createTextNode(clean));
      } else {
        t.appendChild(doc.createTextNode(''));
      }
    }
  }
}

function getParagraphElements(doc) {
  const byNs = doc.getElementsByTagNameNS(W_NS, 'p');
  if (byNs && byNs.length > 0) return Array.from(byNs);
  return Array.from(doc.getElementsByTagName('w:p'));
}

export async function extractDocxSegments(docxInput, options = {}) {
  const { includeComments = false } = options;
  const zip = await loadZipFromInput(docxInput);
  const parts = getOrderedWordParts(zip, { includeComments });
  const parser = new DOMParser();
  const segments = [];

  for (const part of parts) {
    const xmlStr = await zip.file(part).async('string');
    const doc = parser.parseFromString(xmlStr, 'text/xml');
    const pNodes = getParagraphElements(doc);

    for (let idx = 0; idx < pNodes.length; idx++) {
      const runs = collectRunsInParagraph(pNodes[idx]);
      if (runs.length === 0) continue;
      const groups = groupRuns(runs);
      const formatted = formatGroupsText(groups);
      const plain = groups.map((g) => g.text).join('');
      if (!plain.trim()) continue;

      segments.push({
        id: `${part}#${idx}`,
        part,
        index: idx,
        groupCount: groups.length,
        text: formatted,
      });
    }
  }
  return segments;
}

export async function applyDocxTranslations(docxInput, translationsMap, outputPath, options = {}) {
  const { mode = 'zh', updateFonts = true, includeComments = false, returnZip = false } = options;
  const zip = await loadZipFromInput(docxInput);
  const normalizedMap = buildNormalizedTranslationsMap(translationsMap);
  const parts = getOrderedWordParts(zip, { includeComments });
  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  for (const part of parts) {
    const xmlStr = await zip.file(part).async('string');
    const doc = parser.parseFromString(xmlStr, 'text/xml');
    // Snapshot original paragraph nodes before bilingual cloning mutates DOM
    const origPNodes = getParagraphElements(doc);
    let modified = false;

    for (let idx = 0; idx < origPNodes.length; idx++) {
      const id = `${part}#${idx}`;
      if (!Object.prototype.hasOwnProperty.call(normalizedMap, id)) continue;

      const origP = origPNodes[idx];
      const trText = normalizedMap[id];

      if (mode === 'bilingual') {
        const cloneP = origP.cloneNode(true);
        stripNumPrAndBookmarks(cloneP);
        if (updateFonts) cleanBidiOnParagraph(cloneP);
        const cloneRuns = collectRunsInParagraph(cloneP);
        if (cloneRuns.length > 0) {
          const cloneGroups = groupRuns(cloneRuns);
          const groupTexts = parseTranslatedGroups(trText, cloneGroups.length);
          for (let gIdx = 0; gIdx < cloneGroups.length; gIdx++) {
            writeTextToGroupRuns(doc, cloneGroups[gIdx].runs, groupTexts[gIdx], updateFonts);
          }
          origP.parentNode.insertBefore(cloneP, origP.nextSibling);
          modified = true;
        }
      } else {
        if (updateFonts) cleanBidiOnParagraph(origP);
        const runs = collectRunsInParagraph(origP);
        if (runs.length > 0) {
          const groups = groupRuns(runs);
          const groupTexts = parseTranslatedGroups(trText, groups.length);
          for (let gIdx = 0; gIdx < groups.length; gIdx++) {
            writeTextToGroupRuns(doc, groups[gIdx].runs, groupTexts[gIdx], updateFonts);
          }
          modified = true;
        }
      }
    }

    if (modified) {
      let outXml = serializer.serializeToString(doc);
      // Preserve XML declaration if present in original and stripped by serializer
      const origDecl = xmlStr.match(/^<\?xml[^?]*\?>/);
      if (origDecl && !outXml.startsWith('<?xml')) {
        outXml = `${origDecl[0]}\r\n${outXml}`;
      }
      zip.file(part, outXml);
    }
  }

  for (const key of Object.keys(zip.files)) {
    if (zip.files[key].dir) delete zip.files[key];
  }

  if (outputPath) {
    const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    fs.mkdirSync(path.dirname(path.resolve(outputPath)), { recursive: true });
    fs.writeFileSync(outputPath, outBuf);
  }
  return returnZip ? zip : undefined;
}

export function stripMarkers(s) {
  return String(s ?? '').replace(/⟦\/?\d+⟧/g, '');
}

function extractMarkers(s) {
  const tags = [];
  const re = /⟦(\/?\d+)⟧/g;
  let m;
  while ((m = re.exec(String(s ?? ''))) !== null) {
    tags.push(m[1]);
  }
  return tags;
}

function extractNumbers(s) {
  const clean = stripMarkers(s);
  return clean.match(/\d+(?:[.,]\d+)*/g) || [];
}

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export function matchGlossaryTerms(sourcePlainText, glossaryMdPath = DEFAULT_GLOSSARY_PATH) {
  if (!glossaryMdPath || !fs.existsSync(glossaryMdPath)) return [];
  const content = fs.readFileSync(glossaryMdPath, 'utf8');
  const lines = content.split(/\r?\n/);
  const matched = [];
  const seen = new Set();
  const srcText = String(sourcePlainText ?? '');
  const srcLower = srcText.toLowerCase();

  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed.startsWith('|')) continue;
    const cells = trimmed
      .split('|')
      .slice(1, -1)
      .map((c) => c.trim());
    if (cells.length < 2) continue;
    if (cells.every((c) => /^-+$/.test(c))) continue;

    let rawTerm;
    let chineseTerm;
    let note;
    if (cells.length >= 4 && !/^(英文术语|语言)$/.test(cells[0])) {
      rawTerm = cells[1];
      chineseTerm = cells[2];
      note = cells[3] || '';
    } else if (cells.length === 3 && cells[0] !== '英文术语') {
      rawTerm = cells[0];
      chineseTerm = cells[1];
      note = cells[2] || '';
    } else {
      continue;
    }

    if (!rawTerm || !chineseTerm) continue;
    const candidates = new Set();
    for (const part of rawTerm.split('/')) {
      const p = part.trim();
      if (!p) continue;
      candidates.add(p);
      const parenMatch = p.match(/^(.+?)\s*\(([^)]+)\)$/);
      if (parenMatch) {
        candidates.add(parenMatch[1].trim());
        if (parenMatch[2].trim().length >= 2) candidates.add(parenMatch[2].trim());
      }
    }

    let isHit = false;
    for (const cand of candidates) {
      if (cand.length < 2) continue;
      if (/^[\x20-\x7E]+$/.test(cand)) {
        const re = new RegExp(`\\b${escapeRegExp(cand)}\\b`, 'i');
        if (re.test(srcText)) {
          isHit = true;
          break;
        }
      } else if (srcLower.includes(cand.toLowerCase())) {
        isHit = true;
        break;
      }
    }

    if (isHit && !seen.has(rawTerm)) {
      seen.add(rawTerm);
      matched.push({ sourceTerm: rawTerm, chineseTerm, note });
    }
  }
  return matched;
}

export function formatMatchedGlossaryMarkdown(entries) {
  const lines = [
    `# 本案命中标准术语摘要（共 ${entries.length} 条）`,
    '',
    '> 自动从 `knowledge/glossary.md` 预筛命中；翻译时必须全文严格统一译法，避免重复通读全量术语表。',
    '',
    '| 原文术语 | 标准中文译名 | 备注 |',
    '|---|---|---|',
  ];
  const esc = (s) => String(s ?? '').replace(/\|/g, '\\|');
  for (const e of entries) {
    lines.push(`| ${esc(e.sourceTerm)} | ${esc(e.chineseTerm)} | ${esc(e.note)} |`);
  }
  return lines.join('\n') + '\n';
}

const TRANSLATABLE_LETTER_RE = /[A-Za-z\u00C0-\u024F\u0600-\u06FF]/;

export function deduplicateSegments(segments, { compact = true } = {}) {
  const fullSegments = {};
  const uniqueSegmentsMap = {};
  const uniqueSegmentItems = [];
  const canonicalOf = {};
  const passthrough = {};
  const seenByText = new Map();

  for (const s of segments || []) {
    const keyId = compact ? formatShortParagraphId(s.part, s.index) : s.id;
    fullSegments[keyId] = s.text;
    const stripped = stripMarkers(s.text);
    if (!TRANSLATABLE_LETTER_RE.test(stripped)) {
      passthrough[keyId] = s.text;
      continue;
    }
    if (seenByText.has(s.text)) {
      canonicalOf[keyId] = seenByText.get(s.text);
    } else {
      seenByText.set(s.text, keyId);
      uniqueSegmentsMap[keyId] = s.text;
      uniqueSegmentItems.push({ ...s, id: keyId });
    }
  }

  const total = (segments || []).length;
  const uniqueTranslatable = Object.keys(uniqueSegmentsMap).length;
  const deduplicated = Object.keys(canonicalOf).length;
  const passthroughCount = Object.keys(passthrough).length;
  const savedPct =
    total > 0 ? Number((((deduplicated + passthroughCount) / total) * 100).toFixed(1)) : 0;

  return {
    uniqueSegmentsMap,
    uniqueSegmentItems,
    dedupMap: {
      fullSegments,
      canonicalOf,
      passthrough,
      stats: {
        total,
        uniqueTranslatable,
        deduplicated,
        passthrough: passthroughCount,
        savedPct,
      },
    },
  };
}

function loadDedupMapObject(dedupMapOrPath) {
  if (!dedupMapOrPath) return null;
  if (typeof dedupMapOrPath === 'string') {
    let resolvedPath = dedupMapOrPath;
    if (!fs.existsSync(resolvedPath) && !/\.dedup-map\.json$/i.test(resolvedPath)) {
      const sidecar = resolvedPath.replace(/\.json$/i, '') + '.dedup-map.json';
      if (fs.existsSync(sidecar)) resolvedPath = sidecar;
    }
    if (!fs.existsSync(resolvedPath)) return null;
    return JSON.parse(fs.readFileSync(resolvedPath, 'utf8'));
  }
  return typeof dedupMapOrPath === 'object' ? dedupMapOrPath : null;
}

export function expandTranslationsWithDedupMap(translationsMap, dedupMapOrPath) {
  const expanded = { ...(translationsMap || {}) };
  const dedupMap = loadDedupMapObject(dedupMapOrPath);
  if (!dedupMap) return expanded;

  const normalizedTr = buildNormalizedTranslationsMap(expanded);
  const canonicalOf = dedupMap.canonicalOf || {};
  const passthrough = dedupMap.passthrough || {};

  for (const [dupId, canonId] of Object.entries(canonicalOf)) {
    const dupNorm = normalizeParagraphId(dupId) || dupId;
    const hasExplicitDup =
      (Object.prototype.hasOwnProperty.call(expanded, dupId) &&
        typeof expanded[dupId] === 'string' &&
        expanded[dupId].trim() !== '') ||
      (Object.prototype.hasOwnProperty.call(normalizedTr, dupNorm) &&
        typeof normalizedTr[dupNorm] === 'string' &&
        normalizedTr[dupNorm].trim() !== '');
    if (hasExplicitDup) continue;

    const canonNorm = normalizeParagraphId(canonId) || canonId;
    const canonVal = Object.prototype.hasOwnProperty.call(expanded, canonId)
      ? expanded[canonId]
      : normalizedTr[canonNorm];
    if (typeof canonVal === 'string') {
      expanded[dupId] = canonVal;
      normalizedTr[dupNorm] = canonVal;
    }
  }

  for (const [passId, passText] of Object.entries(passthrough)) {
    const passNorm = normalizeParagraphId(passId) || passId;
    if (
      !Object.prototype.hasOwnProperty.call(expanded, passId) &&
      !Object.prototype.hasOwnProperty.call(normalizedTr, passNorm)
    ) {
      expanded[passId] = passText;
      normalizedTr[passNorm] = passText;
    }
  }

  return expanded;
}

export function runTranslationQa(segmentsOrMap, translationsMap, options = {}) {
  const errors = [];
  const warnings = [];
  const dedupMap = loadDedupMapObject(options?.dedupMap);
  const effectiveTrMap = dedupMap
    ? expandTranslationsWithDedupMap(translationsMap, dedupMap)
    : translationsMap || {};
  const targetSegmentsOrMap =
    dedupMap && dedupMap.fullSegments && options?.expandSegments !== false
      ? dedupMap.fullSegments
      : segmentsOrMap;

  const segments = Array.isArray(targetSegmentsOrMap)
    ? targetSegmentsOrMap
    : Object.entries(targetSegmentsOrMap || {}).map(([id, text]) => ({
        id,
        text: typeof text === 'string' ? text : String(text?.text ?? ''),
      }));
  const normalizedTr = buildNormalizedTranslationsMap(effectiveTrMap);

  for (const seg of segments) {
    const id = seg.id;
    const normId = normalizeParagraphId(id) || id;
    const tr = Object.prototype.hasOwnProperty.call(effectiveTrMap, id)
      ? effectiveTrMap[id]
      : normalizedTr[normId];
    if (typeof tr !== 'string' || tr.trim() === '') {
      errors.push(`[漏译] ${id}: 译文缺失或为空`);
      continue;
    }

    // Check marker count & sequence
    const srcTags = extractMarkers(seg.text);
    const trTags = extractMarkers(tr);
    if (srcTags.join(',') !== trTags.join(',')) {
      errors.push(`[格式标记不一致] ${id}: 原文标记 [${srcTags.join(',')}]，译文标记 [${trTags.join(',')}]`);
    }

    // Check all Arabic numeral sequences from source exist in translation
    const srcNums = extractNumbers(seg.text);
    const trClean = stripMarkers(tr);
    for (const num of srcNums) {
      if (!trClean.includes(num)) {
        errors.push(`[数字/金额/日期缺失] ${id}: 原文数字 "${num}" 未在译文中原样保留`);
      }
    }

    // Check identical copy-paste of long English text
    const srcClean = stripMarkers(seg.text).trim();
    const latinWords = srcClean.match(/[A-Za-z]{2,}/g) || [];
    if (latinWords.length >= 4 && trClean.trim() === srcClean) {
      errors.push(`[疑似未翻译] ${id}: 译文与外文原文完全相同`);
    }

    // Check Latin ratio > 50% warning
    const nonSpace = trClean.replace(/\s+/g, '');
    if (nonSpace.length >= 8) {
      const latinChars = (nonSpace.match(/[A-Za-z]/g) || []).length;
      const ratio = latinChars / nonSpace.length;
      if (ratio > 0.5) {
        warnings.push(`[英文占比过高 ${(ratio * 100).toFixed(0)}%] ${id}: "${trClean.slice(0, 60)}"`);
      }
    }

    // High-risk legal glossary consistency spot-checks
    if (/\bbest\s+efforts\b/i.test(srcClean) && !/\breasonable\s+efforts\b/i.test(srcClean) && /合理努力/.test(trClean) && !/最大努力/.test(trClean)) {
      warnings.push(`[高危术语疑似弱化] ${id}: 原文含 "best efforts"（应译"尽最大努力"），译文误作"合理努力"`);
    }
    if (/\b(?:shall\s+not|must\s+not)\b/i.test(srcClean) && !/(不得|禁止|不应当?|不可|严禁)/.test(trClean)) {
      warnings.push(`[禁止性义务疑似漏译] ${id}: 原文含 "shall not / must not"，译文未见"不得/禁止"表述`);
    }
    if (/\bwithout\s+prejudice\b/i.test(srcClean) && !/(在不损害|在不影响|不损害|不影响|不损及|无损于)/.test(trClean)) {
      warnings.push(`[高危术语疑似误译] ${id}: 原文含 "without prejudice"，译文未见"在不损害/不影响"等保留权利表述`);
    }
    if (
      /\btime\s+(?:is|shall\s+be|being)\s+of\s+the\s+essence\b/i.test(srcClean) &&
      !/\btime\s+(?:is|shall\s+be|being)\s+not\s+of\s+the\s+essence\b/i.test(srcClean) &&
      !/(时间至关重要|核心要素|关键要素|实质要素|严格遵守期限|时间为[^，。；]{0,8}关键)/.test(trClean)
    ) {
      warnings.push(`[高危术语疑似漏译] ${id}: 原文含 "time is of the essence"，译文未见"时间至关重要/核心要素/关键要素"表述`);
    }
    if (
      /\bnotwithstanding\s+anything\s+(?:herein\s+)?to\s+the\s+contrary\b/i.test(srcClean) &&
      !/(尽管[^，。]{0,12}相反|无论[^，。]{0,12}相反|即使[^，。]{0,12}相反|不受[^，。]{0,12}相反)/.test(trClean)
    ) {
      warnings.push(`[高危术语疑似漏译] ${id}: 原文含 "notwithstanding anything to the contrary"，译文未见"尽管另有相反规定"优先覆盖表述`);
    }
    if (/\bjointly\s+and\s+severally\b/i.test(srcClean) && !/连带/.test(trClean)) {
      warnings.push(`[高危术语疑似漏译] ${id}: 原文含 "jointly and severally"，译文未见"连带"责任表述`);
    }
    if (/\bindemnify\b[^.\n]{0,30}\bhold\s+harmless\b/i.test(srcClean) && !/(赔偿|补偿|弥偿)/.test(trClean)) {
      warnings.push(`[高危术语疑似漏译] ${id}: 原文含 "indemnify ... hold harmless"，译文未见"赔偿/补偿"表述`);
    }
  }

  return { errors, warnings };
}

function resolveSidecarDedupMapPath(segJsonPath) {
  if (!segJsonPath) return null;
  const candidate = segJsonPath.replace(/\.json$/i, '') + '.dedup-map.json';
  return fs.existsSync(candidate) ? candidate : null;
}

function printHelp() {
  console.log(`用法:
  node tools/docx-translate.mjs extract <输入.docx> <seg.json> [--compact] [--dedup] [--glossary [术语摘要.md]]
  node tools/docx-translate.mjs apply <输入.docx> <tr.json> <输出.docx> [--mode zh|bilingual] [--bilingual <对照版.docx>] [--qa <seg.json>] [--dedup-map <seg.dedup-map.json>]
  node tools/docx-translate.mjs qa <seg.json> <tr.json>

说明:
  直接读写 Word XML（正文/页眉/页脚/脚注/尾注），保留原文件版式。
  extract 合并相邻同格式 run 并输出行内标记 ⟦1⟧…⟦/1⟧；--compact 输出短 ID 紧凑映射并自动筛选命中术语摘要；--dedup 剔除纯数字/符号透传段并去重重复段，生成 .dedup-map.json。
  apply   将译文写回对应位置（兼容短 ID 与自动展开 .dedup-map.json），支持 --qa 阻断校验与 --bilingual 一次产出中文+对照双稿。
  qa      校验漏译、格式标记、数字/金额/日期保留、高危法律误译及大段外文残留告警（自动识别同目录 .dedup-map.json）。`);
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
    printHelp();
    process.exit(args.length === 0 ? 1 : 0);
  }

  const cmd = args[0];
  try {
    if (cmd === 'extract') {
      let compact = false;
      let dedup = false;
      let glossaryRequested = false;
      let glossaryOut = null;
      const pos = [];
      for (let i = 1; i < args.length; i++) {
        if (args[i] === '--compact') {
          compact = true;
        } else if (args[i] === '--dedup') {
          dedup = true;
        } else if (args[i] === '--glossary') {
          glossaryRequested = true;
          if (args[i + 1] && !args[i + 1].startsWith('--')) {
            glossaryOut = args[++i];
          }
        } else {
          pos.push(args[i]);
        }
      }
      if (pos.length < 2) {
        printHelp();
        process.exit(1);
      }
      const [inDocx, outJson] = pos;
      if (!fs.existsSync(inDocx)) {
        console.error(`错误: 找不到输入 Word 文件 "${inDocx}"`);
        process.exit(1);
      }
      const segs = await extractDocxSegments(inDocx);
      fs.mkdirSync(path.dirname(path.resolve(outJson)), { recursive: true });
      let dedupMsg = '';
      if (dedup) {
        const { uniqueSegmentsMap, uniqueSegmentItems, dedupMap } = deduplicateSegments(segs, { compact });
        const payload = compact ? uniqueSegmentsMap : uniqueSegmentItems;
        fs.writeFileSync(outJson, JSON.stringify(payload, null, 2), 'utf8');
        const dedupMapPath = outJson.replace(/\.json$/i, '') + '.dedup-map.json';
        fs.writeFileSync(dedupMapPath, JSON.stringify(dedupMap, null, 2), 'utf8');
        const st = dedupMap.stats;
        dedupMsg = `（去重透传后待译 ${st.uniqueTranslatable}/${st.total} 段，省 ${st.savedPct}%：去重 ${st.deduplicated} / 透传 ${st.passthrough}；映射 -> ${dedupMapPath}）`;
      } else if (compact) {
        const compactMap = {};
        for (const s of segs) {
          compactMap[formatShortParagraphId(s.part, s.index)] = s.text;
        }
        fs.writeFileSync(outJson, JSON.stringify(compactMap, null, 2), 'utf8');
      } else {
        fs.writeFileSync(outJson, JSON.stringify(segs, null, 2), 'utf8');
      }
      let extraMsg = '';
      if (compact || glossaryRequested) {
        const plainAll = segs.map((s) => stripMarkers(s.text)).join('\n');
        const matched = matchGlossaryTerms(plainAll);
        if (matched.length > 0 || glossaryRequested) {
          const targetGlossary = glossaryOut || outJson.replace(/\.json$/i, '') + '.glossary.md';
          fs.mkdirSync(path.dirname(path.resolve(targetGlossary)), { recursive: true });
          fs.writeFileSync(targetGlossary, formatMatchedGlossaryMarkdown(matched), 'utf8');
          extraMsg = `；命中术语 ${matched.length} 条 -> ${targetGlossary}`;
        }
      }
      console.log(
        `已提取 ${segs.length} 个非空段落${compact ? '（紧凑短 ID 模式）' : ''}到: ${outJson}${dedupMsg}${extraMsg}`
      );
    } else if (cmd === 'apply') {
      let mode = 'zh';
      let bilingualOut = null;
      let qaSegPath = null;
      let dedupMapArg = null;
      const pos = [];
      for (let i = 1; i < args.length; i++) {
        if (args[i] === '--mode' && args[i + 1]) {
          mode = args[++i];
        } else if (args[i] === '--bilingual' && args[i + 1]) {
          bilingualOut = args[++i];
        } else if (args[i] === '--qa' && args[i + 1]) {
          qaSegPath = args[++i];
        } else if (args[i] === '--dedup-map' && args[i + 1]) {
          dedupMapArg = args[++i];
        } else {
          pos.push(args[i]);
        }
      }
      if (pos.length < 3) {
        printHelp();
        process.exit(1);
      }
      const [inDocx, trJson, outDocx] = pos;
      if (!['zh', 'bilingual'].includes(mode)) {
        console.error(`错误: 不支持的 --mode "${mode}"，请使用 zh 或 bilingual`);
        process.exit(1);
      }
      if (!fs.existsSync(inDocx) || !fs.existsSync(trJson)) {
        console.error('错误: 找不到输入 docx 或翻译 JSON 文件');
        process.exit(1);
      }
      const trMap = JSON.parse(fs.readFileSync(trJson, 'utf8'));
      const resolvedDedupPath = dedupMapArg || resolveSidecarDedupMapPath(qaSegPath);
      const dedupMapObj = resolvedDedupPath ? loadDedupMapObject(resolvedDedupPath) : null;
      const effectiveTrMap = dedupMapObj ? expandTranslationsWithDedupMap(trMap, dedupMapObj) : trMap;

      if (qaSegPath) {
        if (!fs.existsSync(qaSegPath)) {
          console.error(`错误: 找不到 --qa 指定的分段文件 "${qaSegPath}"`);
          process.exit(1);
        }
        const segsOrMap = JSON.parse(fs.readFileSync(qaSegPath, 'utf8'));
        const { errors, warnings } = runTranslationQa(segsOrMap, effectiveTrMap, { dedupMap: dedupMapObj });
        if (warnings.length > 0) {
          console.log(`QA 警告 (${warnings.length} 条):`);
          for (const w of warnings) console.log(`  - ${w}`);
        }
        if (errors.length > 0) {
          console.error(`QA 质检失败 (${errors.length} 条错误)，已阻断输出 Word:`);
          for (const e of errors) console.error(`  - ${e}`);
          process.exit(1);
        }
        console.log(`QA 通过: 已校验译文（告警 ${warnings.length} 条${dedupMapObj ? `，已展开去重映射 ${Object.keys(effectiveTrMap).length} 段` : ''}）。`);
      }

      const inBuf = fs.readFileSync(inDocx);
      if (bilingualOut) {
        await applyDocxTranslations(inBuf, effectiveTrMap, outDocx, { mode: 'zh' });
        await applyDocxTranslations(inBuf, effectiveTrMap, bilingualOut, { mode: 'bilingual' });
        console.log(`已同步生成纯中文版 (${outDocx}) 与中外对照版 (${bilingualOut})`);
      } else {
        await applyDocxTranslations(inBuf, effectiveTrMap, outDocx, { mode });
        console.log(`已生成翻译版 Word (${mode}): ${outDocx}`);
      }
    } else if (cmd === 'qa') {
      if (args.length < 3) {
        printHelp();
        process.exit(1);
      }
      const [, segJson, trJson] = args;
      if (!fs.existsSync(segJson) || !fs.existsSync(trJson)) {
        console.error('错误: 找不到 seg.json 或 tr.json');
        process.exit(1);
      }
      const segs = JSON.parse(fs.readFileSync(segJson, 'utf8'));
      const trMap = JSON.parse(fs.readFileSync(trJson, 'utf8'));
      const dedupMapObj = loadDedupMapObject(resolveSidecarDedupMapPath(segJson));
      const { errors, warnings } = runTranslationQa(segs, trMap, { dedupMap: dedupMapObj });
      if (warnings.length > 0) {
        console.log(`警告 (${warnings.length} 条):`);
        for (const w of warnings) console.log(`  - ${w}`);
      }
      if (errors.length > 0) {
        console.error(`质检失败 (${errors.length} 条错误):`);
        for (const e of errors) console.error(`  - ${e}`);
        process.exit(1);
      }
      const checkedCount = dedupMapObj?.fullSegments
        ? Object.keys(dedupMapObj.fullSegments).length
        : Array.isArray(segs)
          ? segs.length
          : Object.keys(segs).length;
      console.log(`QA 通过: 已检查 ${checkedCount} 段（告警 ${warnings.length} 条${dedupMapObj ? '，含去重/透传自动展开' : ''}）。`);
    } else {
      console.error(`错误: 未知子命令 "${cmd}"`);
      printHelp();
      process.exit(1);
    }
  } catch (err) {
    console.error(`错误: ${err.message}`);
    process.exit(1);
  }
}
