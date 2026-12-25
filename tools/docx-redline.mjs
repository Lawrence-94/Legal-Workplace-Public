#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { diffArrays } from 'diff';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const COMMENTS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const COMMENTS_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';

// ECMA-376 CT_Settings elements that MUST appear AFTER <w:trackRevisions/> if present
const SETTINGS_AFTER_TRACK_REVISIONS = new Set([
  'doNotTrackMoves',
  'doNotTrackFormatting',
  'documentProtection',
  'autoFormatOverride',
  'styleLockTheme',
  'styleLockQFSet',
  'defaultTabStop',
  'autoHyphenation',
  'consecutiveHyphenLimit',
  'hyphenationZone',
  'doNotHyphenateCaps',
  'showEnvelope',
  'summaryLength',
  'clickAndTypeStyle',
  'defaultTableStyle',
  'evenAndOddHeaders',
  'bookFoldRevPrinting',
  'bookFoldPrinting',
  'bookFoldPrintingSheets',
  'drawingGridHorizontalSpacing',
  'drawingGridVerticalSpacing',
  'displayHorizontalDrawingGridEvery',
  'displayVerticalDrawingGridEvery',
  'doNotUseMarginsForDrawingGridOrigin',
  'drawingGridHorizontalOrigin',
  'drawingGridVerticalOrigin',
  'doNotShadeFormData',
  'noPunctuationKerning',
  'characterSpacingControl',
  'printTwoOnOne',
  'strictFirstAndLastChars',
  'noLineBreaksAfter',
  'noLineBreaksBefore',
  'savePreviewPicture',
  'doNotValidateAgainstSchema',
  'saveInvalidXml',
  'ignoreMixedContent',
  'alwaysShowPlaceholderText',
  'doNotDemarcateInvalidXml',
  'saveXmlDataOnly',
  'useXSLTWhenSaving',
  'saveThroughXSLT',
  'showXMLTags',
  'alwaysMergeEmptyNamespace',
  'updateFields',
  'hdrShapeDefaults',
  'footnotePr',
  'endnotePr',
  'compat',
  'docVars',
  'rsids',
  'mathPr',
  'attachedSchema',
  'themeFontLang',
  'clrSchemeMapping',
  'doNotIncludeSubdocsInStats',
  'doNotAutoCompressPictures',
  'forceUpgrade',
  'captions',
  'readModeInkLockDown',
  'smartTagType',
  'shapeDefaults',
  'doNotEmbedSmartTags',
  'decimalSymbol',
  'listSeparator',
]);

const PROP_CHANGE_TAGS = new Set([
  'pPrChange',
  'rPrChange',
  'tblPrChange',
  'tblGridChange',
  'trPrChange',
  'tcPrChange',
  'sectPrChange',
  'numberingChange',
  'tblPrExChange',
]);

const BEIJING_OFFSET_MS = 8 * 60 * 60 * 1000;

export function parseBeijingDate(input = null) {
  let d;
  if (input instanceof Date) {
    d = input;
  } else if (typeof input === 'string' && input.trim()) {
    const trimmed = input.trim();
    const naiveMatch = trimmed.match(/^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2})(?::(\d{2}))?)?$/);
    if (naiveMatch) {
      const hm = naiveMatch[2] || '00:00';
      const sec = naiveMatch[3] || '00';
      d = new Date(`${naiveMatch[1]}T${hm}:${sec}+08:00`);
    } else {
      d = new Date(trimmed);
    }
  } else {
    d = new Date();
  }
  return Number.isNaN(d.getTime()) ? new Date() : d;
}

export function formatBeijingTimestamp(input = null, dateMode = 'beijing-wall-z') {
  const safe = parseBeijingDate(input);
  const bj = new Date(safe.getTime() + BEIJING_OFFSET_MS);
  const pad2 = (n) => String(n).padStart(2, '0');
  const base =
    `${bj.getUTCFullYear()}-${pad2(bj.getUTCMonth() + 1)}-${pad2(bj.getUTCDate())}` +
    `T${pad2(bj.getUTCHours())}:${pad2(bj.getUTCMinutes())}:${pad2(bj.getUTCSeconds())}`;
  return dateMode === 'beijing-offset' ? `${base}+08:00` : `${base}Z`;
}

function fnv1aHash32(str) {
  let h = 0x811c9dc5;
  const s = String(str ?? '');
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h >>> 0;
}

export function buildStaggeredTimeline(items, anchorInput = null, dateMode = 'beijing-wall-z') {
  const list = Array.isArray(items) ? items : [];
  if (list.length === 0) return [];
  const anchorDate = parseBeijingDate(anchorInput);
  const anchorMs = anchorDate.getTime();

  if (list.length === 1) {
    const item = list[0] || {};
    const revDate = item.explicitDate ? parseBeijingDate(item.explicitDate) : anchorDate;
    const commentDate = item.explicitCommentDate
      ? parseBeijingDate(item.explicitCommentDate)
      : item.explicitDate
        ? revDate
        : anchorDate;
    return [
      {
        revIso: formatBeijingTimestamp(revDate, dateMode),
        commentIso: formatBeijingTimestamp(commentDate, dateMode),
        revDate,
        commentDate,
      },
    ];
  }

  const gapsSec = new Array(list.length).fill(0);
  let prevGap = -1;
  for (let i = 1; i < list.length; i++) {
    const item = list[i] || {};
    const seed = `${anchorMs}|${i}|${item.hasComment ? 1 : 0}|${item.commentLength || 0}|${item.seedText || ''}`;
    const h1 = fnv1aHash32(seed);
    const h2 = fnv1aHash32(`${seed}#jitter`);
    let gap;
    if (item.hasComment) {
      const base = 52 + Math.min(135, Math.round((item.commentLength || 40) * 0.45));
      const jitter = (h1 % 109) - 20; // -20s .. +88s
      gap = Math.max(45, Math.min(270, base + jitter));
    } else {
      gap = 19 + (h1 % 68); // 19s .. 86s
    }
    if (prevGap !== -1 && Math.abs(gap - prevGap) < 5) {
      const shift = 7 + (h2 % 17);
      gap = item.hasComment
        ? Math.min(270, Math.max(45, gap + (gap + shift <= 270 ? shift : -shift)))
        : Math.min(90, Math.max(18, gap + (gap + shift <= 90 ? shift : -shift)));
    }
    gapsSec[i] = gap;
    prevGap = gap;
  }

  const eventMs = new Array(list.length).fill(anchorMs);
  eventMs[list.length - 1] = anchorMs;
  for (let i = list.length - 2; i >= 0; i--) {
    eventMs[i] = eventMs[i + 1] - gapsSec[i + 1] * 1000;
  }

  return list.map((item = {}, i) => {
    const commentMs = item.explicitCommentDate
      ? parseBeijingDate(item.explicitCommentDate).getTime()
      : item.explicitDate
        ? parseBeijingDate(item.explicitDate).getTime()
        : eventMs[i];

    let revMs;
    if (item.explicitDate) {
      revMs = parseBeijingDate(item.explicitDate).getTime();
    } else if (item.hasComment) {
      const hLead = fnv1aHash32(`lead|${anchorMs}|${i}|${item.seedText || ''}`);
      const leadSec = 9 + (hLead % 21); // 9s .. 29s before paired comment
      const minAllowed = i > 0 ? eventMs[i - 1] + 5000 : commentMs - leadSec * 1000;
      revMs = Math.max(minAllowed, commentMs - leadSec * 1000);
    } else {
      revMs = eventMs[i];
    }

    const revDate = new Date(revMs);
    const commentDate = new Date(commentMs);
    return {
      revIso: formatBeijingTimestamp(revDate, dateMode),
      commentIso: formatBeijingTimestamp(commentDate, dateMode),
      revDate,
      commentDate,
    };
  });
}

function sanitizeXmlText(str) {
  return String(str ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
}

function normalizeForMatch(str) {
  return String(str ?? '')
    .replace(/[\u2018\u2019\u201B\u2032]/g, "'")
    .replace(/[\u201C\u201D\u201F\u2033]/g, '"')
    .replace(/\u00A0/g, ' ');
}

function getLocalName(node) {
  return node.localName || (node.nodeName ? node.nodeName.replace(/^[^:]+:/, '') : '');
}

function getAttr(el, localName) {
  if (!el || el.nodeType !== 1) return '';
  return el.getAttribute(`w:${localName}`) || el.getAttributeNS(W_NS, localName) || el.getAttribute(localName) || '';
}

function getChildElements(node, localName = null) {
  const res = [];
  if (!node) return res;
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1) {
      if (!localName || getLocalName(c) === localName) res.push(c);
    }
  }
  return res;
}

function findFirstChild(node, localName) {
  if (!node) return null;
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && getLocalName(c) === localName) return c;
  }
  return null;
}

function hasChildElement(node, localName) {
  return findFirstChild(node, localName) !== null;
}

function findAncestor(node, localName) {
  let cur = node ? node.parentNode : null;
  while (cur) {
    if (cur.nodeType === 1 && getLocalName(cur) === localName) return cur;
    cur = cur.parentNode;
  }
  return null;
}

function isInsideTableCell(pNode) {
  return findAncestor(pNode, 'tc') !== null;
}

function getTableRowInfo(pNode) {
  const tr = findAncestor(pNode, 'tr');
  if (!tr) return null;
  const tbl = findAncestor(tr, 'tbl');
  if (!tbl) return null;
  const rows = getChildElements(tbl, 'tr');
  const rowIndex = rows.indexOf(tr);
  const tc = findAncestor(pNode, 'tc');
  const tcs = getChildElements(tr, 'tc');
  const cellIndex = tc ? tcs.indexOf(tc) : -1;
  const colCount = tcs.length;
  return { tr, tbl, rowIndex, cellIndex, colCount };
}

function extractRunTextAndCheckSpecial(rNode) {
  if (hasChildElement(rNode, 'instrText') || hasChildElement(rNode, 'delText') || hasChildElement(rNode, 'fldChar')) {
    return null;
  }
  if (hasChildElement(rNode, 'drawing') || hasChildElement(rNode, 'pict') || hasChildElement(rNode, 'commentReference')) {
    return null;
  }
  let text = '';
  let hasEditablePiece = false;
  for (let c = rNode.firstChild; c; c = c.nextSibling) {
    if (c.nodeType !== 1) continue;
    const ln = getLocalName(c);
    if (ln === 'rPr') continue;
    if (ln === 't') {
      text += c.textContent || '';
      hasEditablePiece = true;
    } else if (ln === 'tab') {
      text += '\t';
      hasEditablePiece = true;
    } else if (ln === 'br') {
      const brType = getAttr(c, 'type');
      if (brType === 'page' || brType === 'column') {
        return null; // Never strip page/column break runs
      }
      text += '\n';
      hasEditablePiece = true;
    }
  }
  return hasEditablePiece ? text : null;
}

function collectTextRunsInParagraph(pNode) {
  const runs = [];
  function walk(node, topChildUnderP) {
    for (let c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const ln = getLocalName(c);
      if (
        ln === 'p' ||
        ln === 'pPr' ||
        ln === 'txbxContent' ||
        ln === 'del' ||
        ln === 'moveFrom' ||
        ln === 'Fallback' ||
        ln === 'drawing' ||
        ln === 'pict' ||
        ln === 'fldSimple' ||
        ln === 'commentRangeStart' ||
        ln === 'commentRangeEnd'
      ) {
        continue;
      }
      const anchor = topChildUnderP || c;
      if (ln === 'r') {
        const text = extractRunTextAndCheckSpecial(c);
        if (text !== null) {
          runs.push({
            rNode: c,
            topNode: anchor,
            rPr: findFirstChild(c, 'rPr'),
            text,
          });
        }
        continue;
      }
      walk(c, anchor);
    }
  }
  walk(pNode, null);
  return runs;
}

function buildCharRuns(pNode) {
  const rawRuns = collectTextRunsInParagraph(pNode);
  let cursor = 0;
  const charRuns = [];
  let longestRun = null;

  for (const r of rawRuns) {
    const start = cursor;
    const end = cursor + r.text.length;
    const entry = { ...r, start, end };
    charRuns.push(entry);
    // Prefer non-bold body run if tied or longest run as default paragraph run style
    if (!longestRun || r.text.length > longestRun.text.length) {
      longestRun = entry;
    }
    cursor = end;
  }

  return {
    plainText: rawRuns.map((r) => r.text).join(''),
    charRuns,
    defaultRPr: longestRun ? longestRun.rPr : (charRuns[0]?.rPr || null),
  };
}

function getRPrAtOffset(charRuns, defaultRPr, offset) {
  for (const cr of charRuns) {
    if (offset >= cr.start && offset < cr.end) return cr.rPr;
  }
  // If inserting right at a boundary (e.g. end of run), prefer the preceding run's rPr if offset > 0
  for (let i = charRuns.length - 1; i >= 0; i--) {
    if (offset === charRuns[i].end) return charRuns[i].rPr;
  }
  return defaultRPr;
}

const rPrSerializer = new XMLSerializer();
function serializeRPrKey(rPr) {
  if (!rPr) return '';
  return rPrSerializer.serializeToString(rPr);
}

function sliceByCharRuns(charRuns, defaultRPr, startOffset, length) {
  if (length <= 0) return [];
  const endOffset = startOffset + length;
  const rawSlices = [];
  let pos = startOffset;

  for (const cr of charRuns) {
    if (cr.end <= pos) continue;
    if (cr.start >= endOffset) break;
    if (pos < cr.start) {
      const gapEnd = Math.min(cr.start, endOffset);
      rawSlices.push({ len: gapEnd - pos, rPr: defaultRPr });
      pos = gapEnd;
    }
    const segEnd = Math.min(cr.end, endOffset);
    if (segEnd > pos) {
      rawSlices.push({ len: segEnd - pos, rPr: cr.rPr });
      pos = segEnd;
    }
  }
  if (pos < endOffset) {
    rawSlices.push({ len: endOffset - pos, rPr: getRPrAtOffset(charRuns, defaultRPr, pos) });
  }

  // Coalesce adjacent slices with identical <w:rPr> so Word RSID fragmentation does not shatter runs
  const merged = [];
  for (const s of rawSlices) {
    const key = serializeRPrKey(s.rPr);
    if (merged.length > 0 && merged[merged.length - 1].key === key) {
      merged[merged.length - 1].len += s.len;
    } else {
      merged.push({ len: s.len, rPr: s.rPr, key });
    }
  }
  return merged;
}

function cloneRPrWithOverrides(doc, baseRPr, overrides = {}) {
  let rPr = baseRPr ? baseRPr.cloneNode(true) : null;
  const hasOverride =
    overrides.bold !== undefined || overrides.italics !== undefined || overrides.underline !== undefined;
  if (!rPr && !hasOverride) return null;
  if (!rPr) rPr = doc.createElementNS(W_NS, 'w:rPr');

  if (overrides.bold !== undefined) {
    for (const el of [...getChildElements(rPr, 'b'), ...getChildElements(rPr, 'bCs')]) rPr.removeChild(el);
    if (overrides.bold) {
      rPr.appendChild(doc.createElementNS(W_NS, 'w:b'));
    }
  }
  if (overrides.italics !== undefined) {
    for (const el of [...getChildElements(rPr, 'i'), ...getChildElements(rPr, 'iCs')]) rPr.removeChild(el);
    if (overrides.italics) {
      rPr.appendChild(doc.createElementNS(W_NS, 'w:i'));
    }
  }
  if (overrides.underline !== undefined) {
    for (const el of getChildElements(rPr, 'u')) rPr.removeChild(el);
    if (overrides.underline) {
      const u = doc.createElementNS(W_NS, 'w:u');
      u.setAttribute('w:val', typeof overrides.underline === 'string' ? overrides.underline : 'single');
      rPr.appendChild(u);
    }
  }
  return rPr;
}

function createRun(doc, text, rPr, isDeleted = false) {
  const r = doc.createElementNS(W_NS, 'w:r');
  if (rPr) r.appendChild(rPr.cloneNode(true));
  const clean = sanitizeXmlText(text);
  const parts = clean.split(/(\t|\n)/);
  let emitted = false;

  for (const part of parts) {
    if (part === '') continue;
    if (part === '\t') {
      r.appendChild(doc.createElementNS(W_NS, 'w:tab'));
      emitted = true;
    } else if (part === '\n') {
      r.appendChild(doc.createElementNS(W_NS, 'w:br'));
      emitted = true;
    } else {
      const t = doc.createElementNS(W_NS, isDeleted ? 'w:delText' : 'w:t');
      t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
      t.appendChild(doc.createTextNode(part));
      r.appendChild(t);
      emitted = true;
    }
  }

  if (!emitted) {
    const t = doc.createElementNS(W_NS, isDeleted ? 'w:delText' : 'w:t');
    t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    t.appendChild(doc.createTextNode(''));
    r.appendChild(t);
  }
  return r;
}

function createTrackWrapper(doc, tagName, id, author, isoDate, childRuns = []) {
  const el = doc.createElementNS(W_NS, `w:${tagName}`);
  el.setAttribute('w:id', String(id));
  el.setAttribute('w:author', author);
  el.setAttribute('w:date', isoDate);
  const list = Array.isArray(childRuns) ? childRuns : [childRuns];
  for (const r of list) {
    if (r) el.appendChild(r);
  }
  return el;
}

// Smart tokenizer for English words/numbers + CJK characters + whitespace
function tokenizeSmart(str) {
  if (!str) return [];
  return (
    str.match(/[A-Za-z0-9]+(?:[.,'’/-][A-Za-z0-9]+)*|[\u4E00-\u9FFF\u3400-\u4DBF]|[^\S\r\n]+|[\s\S]/g) || []
  );
}

/**
 * Produces clean, human-like diff chunks [{ value, added?, removed? }]
 * - Words/numbers stay intact in English; CJK diffs cleanly at character/phrase granularity
 * - Consecutive edits separated only by single whitespace are coalesced into one smooth phrase edit
 */
export function computeSmartDiff(oldText, newText) {
  const oldTokens = tokenizeSmart(oldText);
  const newTokens = tokenizeSmart(newText);
  // Compare with normalized quotes/NBSP so straight-vs-curly quote differences never create noisy fake redlines
  const raw = diffArrays(oldTokens, newTokens, {
    comparator: (left, right) => normalizeForMatch(left) === normalizeForMatch(right),
  });

  const chunks = [];
  let oldTokCursor = 0;
  for (const part of raw) {
    let val;
    if (part.added) {
      val = part.value.join('');
    } else if (part.removed) {
      val = oldTokens.slice(oldTokCursor, oldTokCursor + part.count).join('');
      oldTokCursor += part.count;
    } else {
      // Preserve exact original typography (quotes/spaces) from oldText on unchanged tokens
      val = oldTokens.slice(oldTokCursor, oldTokCursor + part.count).join('');
      oldTokCursor += part.count;
    }
    if (!val) continue;
    const kind = part.added ? 'ins' : part.removed ? 'del' : 'keep';
    if (chunks.length > 0 && chunks[chunks.length - 1].kind === kind) {
      chunks[chunks.length - 1].value += val;
    } else {
      chunks.push({ kind, value: val });
    }
  }

  // Normalize order within edit groups to always be [del?, ins?] and merge adjacent edit groups bridged only by spaces
  function groupChunks(list) {
    const groups = [];
    let i = 0;
    while (i < list.length) {
      if (list[i].kind === 'keep') {
        groups.push({ type: 'keep', text: list[i].value });
        i++;
      } else {
        let delText = '';
        let insText = '';
        while (i < list.length && list[i].kind !== 'keep') {
          if (list[i].kind === 'del') delText += list[i].value;
          else insText += list[i].value;
          i++;
        }
        groups.push({ type: 'edit', del: delText, ins: insText });
      }
    }
    return groups;
  }

  let groups = groupChunks(chunks);
  let coalesced = true;
  while (coalesced) {
    coalesced = false;
    const nextGroups = [];
    for (let i = 0; i < groups.length; i++) {
      const cur = groups[i];
      if (
        cur.type === 'keep' &&
        /^[ \t]+$/.test(cur.text) &&
        nextGroups.length > 0 &&
        nextGroups[nextGroups.length - 1].type === 'edit' &&
        i + 1 < groups.length &&
        groups[i + 1].type === 'edit'
      ) {
        const prev = nextGroups[nextGroups.length - 1];
        const next = groups[i + 1];
        if (prev.del && prev.ins && next.del && next.ins) {
          prev.del += cur.text + next.del;
          prev.ins += cur.text + next.ins;
          i++;
          coalesced = true;
          continue;
        }
        if (prev.del && next.ins && !next.del && next.ins.endsWith(cur.text)) {
          prev.ins = (prev.ins ? prev.ins + cur.text : '') + next.ins.slice(0, next.ins.length - cur.text.length);
          nextGroups.push({ type: 'keep', text: cur.text });
          i++;
          coalesced = true;
          continue;
        }
        if (prev.ins && next.del && !next.ins && next.del.endsWith(cur.text)) {
          prev.del = (prev.del ? prev.del + cur.text : '') + next.del.slice(0, next.del.length - cur.text.length);
          nextGroups.push({ type: 'keep', text: cur.text });
          i++;
          coalesced = true;
          continue;
        }
        if (prev.del && !prev.ins && next.del && !next.ins && next.del.endsWith(cur.text)) {
          prev.del += cur.text + next.del.slice(0, next.del.length - cur.text.length);
          nextGroups.push({ type: 'keep', text: cur.text });
          i++;
          coalesced = true;
          continue;
        }
        if (!prev.del && prev.ins && !next.del && next.ins && next.ins.endsWith(cur.text)) {
          prev.ins += cur.text + next.ins.slice(0, next.ins.length - cur.text.length);
          nextGroups.push({ type: 'keep', text: cur.text });
          i++;
          coalesced = true;
          continue;
        }
      }
      nextGroups.push({ ...cur });
    }
    groups = nextGroups;
  }
  const mergedGroups = groups;

  const out = [];
  for (const g of mergedGroups) {
    if (g.type === 'keep') {
      out.push({ value: g.text });
    } else {
      if (g.del) out.push({ value: g.del, removed: true });
      if (g.ins) out.push({ value: g.ins, added: true });
    }
  }
  return out;
}

function findMaxWId(doc) {
  let maxId = 0;
  if (!doc || !doc.documentElement) return maxId;
  const all = doc.getElementsByTagName('*');
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    const idVal = el.getAttribute('w:id') || el.getAttributeNS(W_NS, 'id');
    if (idVal && /^\d+$/.test(idVal)) {
      const n = Number(idVal);
      if (n > maxId) maxId = n;
    }
  }
  return maxId;
}

export function parseParagraphId(idStr) {
  const s = String(idStr ?? '').trim();
  if (!s) return null;
  const m = s.match(/^(?:([^#]*)#)?(\d+)$/);
  if (!m) return null;
  let rawPart = (m[1] || '').trim();
  const index = Number(m[2]);
  if (!rawPart) {
    return { part: 'word/document.xml', index };
  }
  if (!rawPart.includes('/') && !rawPart.endsWith('.xml')) {
    rawPart = `word/${rawPart}.xml`;
  } else if (!rawPart.includes('/') && rawPart.endsWith('.xml')) {
    rawPart = `word/${rawPart}`;
  }
  return { part: rawPart, index };
}

export function normalizeParagraphId(idStr) {
  const parsed = parseParagraphId(idStr);
  return parsed ? `${parsed.part}#${parsed.index}` : null;
}

export function formatShortParagraphId(part, index) {
  if (!part || part === 'word/document.xml') return `#${index}`;
  const m = part.match(/^word\/([^/]+)\.xml$/i);
  return m ? `${m[1]}#${index}` : `${part}#${index}`;
}

function buildFlexibleNormalizedIndexMap(str) {
  const s = String(str ?? '');
  let flexStr = '';
  const origStarts = [];
  const origEnds = [];
  let inWsRun = false;
  const isWs = (ch) => /[ \t\r\n\u00A0\u2000-\u200A\u202F\u205F\u3000]/.test(ch);

  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '\u00AD') continue;
    if (isWs(ch)) {
      if (inWsRun) {
        origEnds[origEnds.length - 1] = i + 1;
      } else {
        flexStr += ' ';
        origStarts.push(i);
        origEnds.push(i + 1);
        inWsRun = true;
      }
    } else {
      inWsRun = false;
      flexStr += normalizeForMatch(ch);
      origStarts.push(i);
      origEnds.push(i + 1);
    }
  }
  return { flexStr, origStarts, origEnds };
}

function levenshteinDistance(a, b) {
  const m = a.length;
  const n = b.length;
  if (m === 0) return n;
  if (n === 0) return m;
  let prev = new Array(n + 1);
  let curr = new Array(n + 1);
  for (let j = 0; j <= n; j++) prev[j] = j;
  for (let i = 1; i <= m; i++) {
    curr[0] = i;
    const ca = a.charCodeAt(i - 1);
    for (let j = 1; j <= n; j++) {
      const cost = ca === b.charCodeAt(j - 1) ? 0 : 1;
      curr[j] = Math.min(prev[j] + 1, curr[j - 1] + 1, prev[j - 1] + cost);
    }
    [prev, curr] = [curr, prev];
  }
  return prev[n];
}

export function findClosestCandidateSubstring(plainText, query, maxLen = 280) {
  const text = String(plainText ?? '');
  const q = String(query ?? '').trim();
  if (!text) return '';
  if (!q) return text.slice(0, maxLen);
  if (text.length <= Math.min(maxLen, q.length + 12)) {
    return text.slice(0, maxLen);
  }

  const normText = normalizeForMatch(text).toLowerCase();
  const normQ = normalizeForMatch(q).toLowerCase();
  const qGrams = new Map();
  const gramLen = normQ.length >= 2 ? 2 : 1;
  for (let i = 0; i <= normQ.length - gramLen; i++) {
    const g = normQ.slice(i, i + gramLen);
    qGrams.set(g, (qGrams.get(g) || 0) + 1);
  }

  const winLen = Math.min(text.length, Math.max(q.length, 8));
  const step = text.length > 600 ? Math.max(1, Math.floor(winLen / 16)) : 1;
  const candidates = [];

  for (let start = 0; start <= Math.max(0, text.length - winLen); start += step) {
    const subNorm = normText.slice(start, start + winLen);
    const seen = new Map();
    let overlap = 0;
    for (let i = 0; i <= subNorm.length - gramLen; i++) {
      const g = subNorm.slice(i, i + gramLen);
      const maxAllow = qGrams.get(g) || 0;
      if (maxAllow > 0) {
        const prev = seen.get(g) || 0;
        if (prev < maxAllow) {
          seen.set(g, prev + 1);
          overlap++;
        }
      }
    }
    candidates.push({ start, end: start + winLen, overlap });
  }

  candidates.sort((a, b) => b.overlap - a.overlap);
  const top = candidates.slice(0, 5);
  let best = top[0] || { start: 0, end: Math.min(text.length, maxLen) };

  if (winLen <= 220 && normQ.length <= 220) {
    let bestDist = Infinity;
    for (const c of top) {
      const lo = Math.max(0, c.start - step);
      const hi = Math.min(Math.max(0, text.length - winLen), c.start + step);
      for (let s = lo; s <= hi; s++) {
        const dist = levenshteinDistance(normText.slice(s, s + winLen), normQ);
        if (dist < bestDist) {
          bestDist = dist;
          best = { start: s, end: s + winLen };
        }
      }
    }
  }

  let sIdx = best.start;
  let eIdx = Math.min(text.length, best.end);
  while (sIdx > 0 && /[A-Za-z0-9]/.test(text[sIdx]) && /[A-Za-z0-9]/.test(text[sIdx - 1]) && best.start - sIdx < 12) {
    sIdx--;
  }
  while (eIdx < text.length && /[A-Za-z0-9]/.test(text[eIdx - 1]) && /[A-Za-z0-9]/.test(text[eIdx]) && eIdx - best.end < 12) {
    eIdx++;
  }
  const sliced = text.slice(sIdx, eIdx).trim();
  return sliced.length <= maxLen ? sliced : sliced.slice(0, maxLen - 3) + '...';
}

export function applyTextReplacements(plainText, replacements, paraLabel = '') {
  let current = String(plainText ?? '');
  let matchCount = 0;
  const rules = Array.isArray(replacements) ? replacements : [replacements];

  for (const rule of rules) {
    if (!rule || typeof rule !== 'object') {
      throw new Error(`段落 "${paraLabel}" 的 replace_text 指令格式无效`);
    }
    const find = String(rule.find ?? '');
    const replace = String(rule.replace ?? '');
    if (!find) {
      throw new Error(`段落 "${paraLabel}" 的 replace_text 缺少非空 find 字符串`);
    }
    const normFind = normalizeForMatch(find);
    const normCurrent = normalizeForMatch(current);

    if (rule.all === true) {
      let pos = 0;
      let out = '';
      let hits = 0;
      while (pos <= normCurrent.length) {
        const idx = normCurrent.indexOf(normFind, pos);
        if (idx === -1) break;
        out += current.slice(pos, idx) + replace;
        pos = idx + normFind.length;
        hits++;
      }
      if (hits > 0) {
        current = out + current.slice(pos);
        matchCount += hits;
        continue;
      }
      // Fallback: whitespace-flexible match unless exactWhitespace === true
      if (rule.exactWhitespace !== true) {
        const flexFind = buildFlexibleNormalizedIndexMap(find).flexStr;
        if (flexFind.length > 0) {
          const flexMap = buildFlexibleNormalizedIndexMap(current);
          let fPos = 0;
          let origPos = 0;
          let flexOut = '';
          let flexHits = 0;
          while (fPos <= flexMap.flexStr.length) {
            const fIdx = flexMap.flexStr.indexOf(flexFind, fPos);
            if (fIdx === -1) break;
            const origStart = flexMap.origStarts[fIdx];
            const origEnd = flexMap.origEnds[fIdx + flexFind.length - 1];
            flexOut += current.slice(origPos, origStart) + replace;
            origPos = origEnd;
            fPos = fIdx + flexFind.length;
            flexHits++;
          }
          if (flexHits > 0) {
            current = flexOut + current.slice(origPos);
            matchCount += flexHits;
            continue;
          }
        }
      }
      if (rule.optional) continue;
      const snippet = current.length <= 280 ? current : current.slice(0, 277) + '...';
      const candidate = findClosestCandidateSubstring(current, find);
      throw new Error(
        `段落 "${paraLabel}" 未找到待替换文本 ${JSON.stringify(find)}。\n当前段落原文: ${JSON.stringify(snippet)}\n最接近候选片段: ${JSON.stringify(candidate)}`
      );
    } else {
      const targetOccurrence = Number.isInteger(rule.occurrence) && rule.occurrence > 0 ? rule.occurrence : 1;
      let pos = 0;
      let foundIdx = -1;
      for (let occ = 0; occ < targetOccurrence; occ++) {
        foundIdx = normCurrent.indexOf(normFind, pos);
        if (foundIdx === -1) break;
        pos = foundIdx + normFind.length;
      }
      if (foundIdx !== -1) {
        current = current.slice(0, foundIdx) + replace + current.slice(foundIdx + normFind.length);
        matchCount++;
        continue;
      }
      // Fallback: whitespace-flexible match unless exactWhitespace === true
      if (rule.exactWhitespace !== true) {
        const flexFind = buildFlexibleNormalizedIndexMap(find).flexStr;
        if (flexFind.length > 0) {
          const flexMap = buildFlexibleNormalizedIndexMap(current);
          let fPos = 0;
          let fFoundIdx = -1;
          for (let occ = 0; occ < targetOccurrence; occ++) {
            fFoundIdx = flexMap.flexStr.indexOf(flexFind, fPos);
            if (fFoundIdx === -1) break;
            fPos = fFoundIdx + flexFind.length;
          }
          if (fFoundIdx !== -1) {
            const origStart = flexMap.origStarts[fFoundIdx];
            const origEnd = flexMap.origEnds[fFoundIdx + flexFind.length - 1];
            current = current.slice(0, origStart) + replace + current.slice(origEnd);
            matchCount++;
            continue;
          }
        }
      }
      if (rule.optional) continue;
      const snippet = current.length <= 280 ? current : current.slice(0, 277) + '...';
      const candidate = findClosestCandidateSubstring(current, find);
      throw new Error(
        `段落 "${paraLabel}" 未找到第 ${targetOccurrence} 处待替换文本 ${JSON.stringify(find)}。\n当前段落原文: ${JSON.stringify(snippet)}\n最接近候选片段: ${JSON.stringify(candidate)}`
      );
    }
  }

  return { newText: current, matchCount };
}

function preserveXmlDecl(origXml, serializedXml) {
  const decl = origXml ? origXml.match(/^<\?xml[^?]*\?>/) : null;
  if (decl && !serializedXml.startsWith('<?xml')) {
    return `${decl[0]}\r\n${serializedXml}`;
  }
  return serializedXml;
}

function makeInitials(author) {
  const parts = String(author || 'LB').trim().split(/[\s_]+/).filter(Boolean);
  if (parts.length >= 2) return (parts[0][0] + parts[1][0]).toUpperCase();
  return String(author || 'LB').slice(0, 2).toUpperCase();
}

async function ensureTrackRevisionsSetting(zip, parser, serializer, enable = true) {
  const settingsPath = 'word/settings.xml';
  if (!zip.file(settingsPath)) return;
  const origXml = await zip.file(settingsPath).async('string');
  const doc = parser.parseFromString(origXml, 'text/xml');
  const root = doc.documentElement;
  if (!root) return;

  const existing = getChildElements(root, 'trackRevisions');
  if (enable) {
    if (existing.length === 0) {
      const trEl = doc.createElementNS(W_NS, 'w:trackRevisions');
      let refNode = null;
      for (let c = root.firstChild; c; c = c.nextSibling) {
        if (c.nodeType === 1 && SETTINGS_AFTER_TRACK_REVISIONS.has(getLocalName(c))) {
          refNode = c;
          break;
        }
      }
      if (refNode) {
        root.insertBefore(trEl, refNode);
      } else {
        root.appendChild(trEl);
      }
      zip.file(settingsPath, preserveXmlDecl(origXml, serializer.serializeToString(doc)));
    }
  } else if (existing.length > 0) {
    for (const el of existing) root.removeChild(el);
    zip.file(settingsPath, preserveXmlDecl(origXml, serializer.serializeToString(doc)));
  }
}

async function ensureCommentsInfrastructure(zip, parser, serializer) {
  const ctPath = '[Content_Types].xml';
  if (zip.file(ctPath)) {
    const ctXml = await zip.file(ctPath).async('string');
    const ctDoc = parser.parseFromString(ctXml, 'text/xml');
    const overrides = Array.from(ctDoc.getElementsByTagNameNS(CT_NS, 'Override'));
    const hasCommentsCt = overrides.some((o) => o.getAttribute('PartName') === '/word/comments.xml');
    if (!hasCommentsCt) {
      const ov = ctDoc.createElementNS(CT_NS, 'Override');
      ov.setAttribute('PartName', '/word/comments.xml');
      ov.setAttribute('ContentType', COMMENTS_CT);
      ctDoc.documentElement.appendChild(ov);
      zip.file(ctPath, preserveXmlDecl(ctXml, serializer.serializeToString(ctDoc)));
    }
  }

  const relsPath = 'word/_rels/document.xml.rels';
  if (zip.file(relsPath)) {
    const relsXml = await zip.file(relsPath).async('string');
    const relsDoc = parser.parseFromString(relsXml, 'text/xml');
    const rels = Array.from(relsDoc.getElementsByTagNameNS(REL_NS, 'Relationship'));
    const hasCommentsRel = rels.some(
      (r) => r.getAttribute('Type') === COMMENTS_REL_TYPE || r.getAttribute('Target') === 'comments.xml'
    );
    if (!hasCommentsRel) {
      let maxRid = 0;
      for (const r of rels) {
        const m = (r.getAttribute('Id') || '').match(/^rId(\d+)$/);
        if (m) maxRid = Math.max(maxRid, Number(m[1]));
      }
      const newRel = relsDoc.createElementNS(REL_NS, 'Relationship');
      newRel.setAttribute('Id', `rId${maxRid + 1}`);
      newRel.setAttribute('Type', COMMENTS_REL_TYPE);
      newRel.setAttribute('Target', 'comments.xml');
      relsDoc.documentElement.appendChild(newRel);
      zip.file(relsPath, preserveXmlDecl(relsXml, serializer.serializeToString(relsDoc)));
    }
  }
}

async function removeCommentsInfrastructure(zip, parser, serializer) {
  const commentParts = [
    'word/comments.xml',
    'word/commentsExtended.xml',
    'word/commentsIds.xml',
    'word/commentsExtensible.xml',
    'word/people.xml',
  ];
  for (const cp of commentParts) {
    if (zip.file(cp)) zip.remove(cp);
  }

  const ctPath = '[Content_Types].xml';
  if (zip.file(ctPath)) {
    const ctXml = await zip.file(ctPath).async('string');
    const ctDoc = parser.parseFromString(ctXml, 'text/xml');
    let changed = false;
    for (const ov of Array.from(ctDoc.getElementsByTagNameNS(CT_NS, 'Override'))) {
      const pn = ov.getAttribute('PartName') || '';
      if (/^\/word\/(comments|people)/i.test(pn)) {
        ov.parentNode.removeChild(ov);
        changed = true;
      }
    }
    if (changed) {
      zip.file(ctPath, preserveXmlDecl(ctXml, serializer.serializeToString(ctDoc)));
    }
  }

  const relsPath = 'word/_rels/document.xml.rels';
  if (zip.file(relsPath)) {
    const relsXml = await zip.file(relsPath).async('string');
    const relsDoc = parser.parseFromString(relsXml, 'text/xml');
    let changed = false;
    for (const r of Array.from(relsDoc.getElementsByTagNameNS(REL_NS, 'Relationship'))) {
      const target = r.getAttribute('Target') || '';
      const type = r.getAttribute('Type') || '';
      if (/comments|people/i.test(target) || /comments|people/i.test(type)) {
        r.parentNode.removeChild(r);
        changed = true;
      }
    }
    if (changed) {
      zip.file(relsPath, preserveXmlDecl(relsXml, serializer.serializeToString(relsDoc)));
    }
  }
}

function appendCommentElement(commentsDoc, cid, author, initials, isoDate, commentText) {
  const cEl = commentsDoc.createElementNS(W_NS, 'w:comment');
  cEl.setAttribute('w:id', String(cid));
  cEl.setAttribute('w:author', author);
  cEl.setAttribute('w:date', isoDate);
  cEl.setAttribute('w:initials', initials);

  for (const line of sanitizeXmlText(commentText).split(/\r?\n/)) {
    const p = commentsDoc.createElementNS(W_NS, 'w:p');
    const r = commentsDoc.createElementNS(W_NS, 'w:r');
    const rPr = commentsDoc.createElementNS(W_NS, 'w:rPr');
    const rFonts = commentsDoc.createElementNS(W_NS, 'w:rFonts');
    rFonts.setAttribute('w:ascii', 'Times New Roman');
    rFonts.setAttribute('w:hAnsi', 'Times New Roman');
    rFonts.setAttribute('w:eastAsia', 'SimSun');
    rFonts.setAttribute('w:cs', 'Times New Roman');
    const sz = commentsDoc.createElementNS(W_NS, 'w:sz');
    sz.setAttribute('w:val', '19');
    const szCs = commentsDoc.createElementNS(W_NS, 'w:szCs');
    szCs.setAttribute('w:val', '19');
    rPr.appendChild(rFonts);
    rPr.appendChild(sz);
    rPr.appendChild(szCs);
    const t = commentsDoc.createElementNS(W_NS, 'w:t');
    t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    t.appendChild(commentsDoc.createTextNode(line));
    r.appendChild(rPr);
    r.appendChild(t);
    p.appendChild(r);
    cEl.appendChild(p);
  }
  commentsDoc.documentElement.appendChild(cEl);
}

function attachCommentAnchors(doc, pNode, cid, insertBeforeNode = null, endBeforeNode = null) {
  const startEl = doc.createElementNS(W_NS, 'w:commentRangeStart');
  startEl.setAttribute('w:id', String(cid));

  const pPr = findFirstChild(pNode, 'pPr');
  if (insertBeforeNode && insertBeforeNode.parentNode === pNode) {
    pNode.insertBefore(startEl, insertBeforeNode);
  } else if (pPr && pPr.nextSibling) {
    pNode.insertBefore(startEl, pPr.nextSibling);
  } else {
    pNode.appendChild(startEl);
  }

  const endEl = doc.createElementNS(W_NS, 'w:commentRangeEnd');
  endEl.setAttribute('w:id', String(cid));
  const refRun = doc.createElementNS(W_NS, 'w:r');
  const refEl = doc.createElementNS(W_NS, 'w:commentReference');
  refEl.setAttribute('w:id', String(cid));
  refRun.appendChild(refEl);

  if (endBeforeNode && endBeforeNode.parentNode === pNode) {
    pNode.insertBefore(endEl, endBeforeNode);
    pNode.insertBefore(refRun, endBeforeNode);
  } else {
    pNode.appendChild(endEl);
    pNode.appendChild(refRun);
  }
}

function markParagraphMarkRevision(doc, pNode, tagName, id, author, isoDate) {
  let pPr = findFirstChild(pNode, 'pPr');
  if (!pPr) {
    pPr = doc.createElementNS(W_NS, 'w:pPr');
    if (pNode.firstChild) pNode.insertBefore(pPr, pNode.firstChild);
    else pNode.appendChild(pPr);
  }
  let pPrRPr = findFirstChild(pPr, 'rPr');
  if (!pPrRPr) {
    pPrRPr = doc.createElementNS(W_NS, 'w:rPr');
    // CT_PPr schema order: rPr must precede sectPr and pPrChange
    const afterRef = findFirstChild(pPr, 'sectPr') || findFirstChild(pPr, 'pPrChange');
    if (afterRef) pPr.insertBefore(pPrRPr, afterRef);
    else pPr.appendChild(pPrRPr);
  }
  for (const old of [...getChildElements(pPrRPr, 'ins'), ...getChildElements(pPrRPr, 'del')]) {
    pPrRPr.removeChild(old);
  }
  const mark = doc.createElementNS(W_NS, `w:${tagName}`);
  mark.setAttribute('w:id', String(id));
  mark.setAttribute('w:author', author);
  mark.setAttribute('w:date', isoDate);
  if (pPrRPr.firstChild) {
    pPrRPr.insertBefore(mark, pPrRPr.firstChild);
  } else {
    pPrRPr.appendChild(mark);
  }
}

function markParagraphContentDeleted(doc, pNode, nextIdFn, author, isoDate) {
  const { plainText, charRuns, defaultRPr } = buildCharRuns(pNode);
  const topNodesToRemove = [];
  for (const cr of charRuns) {
    if (!topNodesToRemove.includes(cr.topNode)) topNodesToRemove.push(cr.topNode);
  }
  const insertionPoint = topNodesToRemove.length > 0 ? topNodesToRemove[0] : null;

  if (plainText.length > 0) {
    const slices = sliceByCharRuns(charRuns, defaultRPr, 0, plainText.length);
    let pos = 0;
    const delRuns = [];
    for (const s of slices) {
      const partText = plainText.slice(pos, pos + s.len);
      pos += s.len;
      delRuns.push(createRun(doc, partText, s.rPr, true));
    }
    const delNode = createTrackWrapper(doc, 'del', nextIdFn(), author, isoDate, delRuns);
    if (insertionPoint) pNode.insertBefore(delNode, insertionPoint);
    else pNode.appendChild(delNode);
    for (const oldNode of topNodesToRemove) {
      if (oldNode.parentNode === pNode) pNode.removeChild(oldNode);
    }
    return delNode;
  }
  return null;
}

function buildInsertedParagraphRuns(doc, pSpec, defaultRPr) {
  const runs = [];
  if (Array.isArray(pSpec.segments) && pSpec.segments.length > 0) {
    for (const seg of pSpec.segments) {
      const txt = seg.ins ?? seg.text ?? seg.keep ?? '';
      if (!txt) continue;
      const rPr = cloneRPrWithOverrides(doc, defaultRPr, {
        bold: seg.bold !== undefined ? seg.bold : pSpec.bold,
        italics: seg.italics !== undefined ? seg.italics : pSpec.italics,
        underline: seg.underline !== undefined ? seg.underline : pSpec.underline,
      });
      runs.push(createRun(doc, txt, rPr, false));
    }
    return runs;
  }

  const fullText = String(pSpec.text ?? '');
  if (pSpec.boldPrefix && fullText.startsWith(pSpec.boldPrefix)) {
    const prefix = pSpec.boldPrefix;
    const rest = fullText.slice(prefix.length);
    const boldRPr = cloneRPrWithOverrides(doc, defaultRPr, { bold: true, italics: pSpec.italics });
    const restRPr = cloneRPrWithOverrides(doc, defaultRPr, {
      bold: pSpec.bold !== undefined ? pSpec.bold : false,
      italics: pSpec.italics,
    });
    runs.push(createRun(doc, prefix, boldRPr, false));
    if (rest) runs.push(createRun(doc, rest, restRPr, false));
    return runs;
  }

  const rPr = cloneRPrWithOverrides(doc, defaultRPr, {
    bold: pSpec.bold,
    italics: pSpec.italics,
    underline: pSpec.underline,
  });
  runs.push(createRun(doc, fullText, rPr, false));
  return runs;
}

async function inspectParagraphsFromZip(
  zip,
  { includeHeadersFooters = false, includeNotes = false, includeEmptyTableCells = false } = {}
) {
  const docFile = zip.file('word/document.xml');
  if (!docFile) throw new Error('无效的 Word 文件：缺少 word/document.xml');

  const parts = ['word/document.xml'];
  if (includeHeadersFooters) {
    const hf = Object.keys(zip.files)
      .filter((n) => /^word\/(header|footer)\d*\.xml$/i.test(n))
      .sort();
    parts.push(...hf);
  }
  if (includeNotes) {
    for (const notePart of ['word/footnotes.xml', 'word/endnotes.xml']) {
      if (zip.file(notePart)) parts.push(notePart);
    }
  }

  const parser = new DOMParser();
  const results = [];

  for (const part of parts) {
    const f = zip.file(part);
    if (!f) continue;
    const xmlStr = await f.async('string');
    const doc = parser.parseFromString(xmlStr, 'text/xml');
    const pNodes = Array.from(doc.getElementsByTagNameNS(W_NS, 'p'));
    const tblNodes = Array.from(doc.getElementsByTagNameNS(W_NS, 'tbl'));

    const pMeta = pNodes.map((pNode, i) => {
      const { plainText } = buildCharRuns(pNode);
      const rowInfo = getTableRowInfo(pNode);
      return { pNode, index: i, plainText, rowInfo };
    });

    let nonEmptyRows = null;
    if (includeEmptyTableCells) {
      nonEmptyRows = new Set();
      for (const m of pMeta) {
        if (m.rowInfo && m.plainText.trim()) {
          nonEmptyRows.add(m.rowInfo.tr);
        }
      }
    }

    for (const m of pMeta) {
      const { pNode, index: i, plainText, rowInfo } = m;
      const isNonEmpty = Boolean(plainText.trim());
      let isEmptyCellFirstP = false;
      if (!isNonEmpty) {
        if (!includeEmptyTableCells || !rowInfo || !nonEmptyRows.has(rowInfo.tr)) continue;
        const tc = findAncestor(pNode, 'tc');
        if (!tc || getChildElements(tc, 'p')[0] !== pNode) continue;
        isEmptyCellFirstP = true;
      }

      const pPr = findFirstChild(pNode, 'pPr');
      const pStyle = pPr ? findFirstChild(pPr, 'pStyle') : null;
      const numPr = pPr ? findFirstChild(pPr, 'numPr') : null;

      const entry = {
        id: `${part}#${i}`,
        part,
        inTable: Boolean(rowInfo),
        text: plainText,
      };
      if (isEmptyCellFirstP) entry.emptyCell = true;
      if (rowInfo) {
        entry.tableIndex = tblNodes.indexOf(rowInfo.tbl);
        entry.rowIndex = rowInfo.rowIndex;
        entry.cellIndex = rowInfo.cellIndex;
        entry.colCount = rowInfo.colCount;
      }
      if (pStyle) entry.style = getAttr(pStyle, 'val');
      if (numPr) entry.numbered = true;
      results.push(entry);
    }
  }
  return results;
}

export async function inspectDocxParagraphs(
  docxPath,
  { includeHeadersFooters = false, includeNotes = false, includeEmptyTableCells = false } = {}
) {
  const buf = fs.readFileSync(docxPath);
  const zip = await JSZip.loadAsync(buf);
  return inspectParagraphsFromZip(zip, { includeHeadersFooters, includeNotes, includeEmptyTableCells });
}

function formatCompactStyleTag(style, numbered) {
  const tags = [];
  if (style) {
    const hm = String(style).match(/(?:Heading|H)\s*([1-6])/i);
    if (hm) tags.push(`H${hm[1]}`);
    else if (/^title$/i.test(style)) tags.push('Title');
  }
  if (numbered) tags.push('L');
  return tags.length > 0 ? ` ${tags.join(',')}` : '';
}

function escapeMdTableCell(s) {
  return String(s ?? '').replace(/\|/g, '\\|').replace(/\r?\n+/g, '<br>').trim();
}

function detectHeadingInfo(item) {
  if (!item || item.inTable || item.emptyCell) return null;
  const text = String(item.text ?? '').replace(/\s+/g, ' ').trim();
  if (!text) return null;
  const style = String(item.style ?? '');
  if (/^Title$/i.test(style)) return { level: 0, tag: 'Title', title: text };
  const hm = style.match(/^(?:Heading|H)\s*([1-4])$/i);
  if (hm) return { level: Number(hm[1]), tag: `H${hm[1]}`, title: text };

  if (text.length > 100) return null;

  // Standalone ARTICLE / Section / Schedule / Annex headings
  const artMatch = text.match(
    /^(ARTICLE|SECTION|CLAUSE|PART|CHAPTER|SCHEDULE|EXHIBIT|ANNEX|APPENDIX)\s+(?:\d+(?:\.\d+)*|[IVXLCDM]+|[A-Z])(?:\s*[:.\-—–]?\s*(.*))?$/i
  );
  if (artMatch) {
    const rest = (artMatch[2] || '').trim();
    if (!rest) return { level: 1, tag: '章节', title: text };
    if (
      rest.length <= 75 &&
      !/^(?:of|in|to|for|by|is|are|was|were|shall|will|may|must|should|can|does|do|has|have|provides?|applies?|states?|governs?)\b/i.test(rest) &&
      (!/[a-z]/.test(rest) || (!/[,;]$/.test(rest) && !(rest.endsWith('.') && rest.split(/\s+/).length > 6)))
    ) {
      return { level: 1, tag: '章节', title: text };
    }
  }

  // Numbered uppercase / concise Title Case headings like "1. DEFINITIONS", "2.1 Term and Termination"
  const numMatch = text.match(/^(?:\d+(?:\.\d+){0,2}|[IVXLCDM]+)[.)]\s+(.+)$/);
  if (numMatch) {
    const body = numMatch[1].trim();
    if (body.length >= 2 && body.length <= 70 && !/[,;]$/.test(body)) {
      const hasLower = /[a-z]/.test(body);
      const hasUpper = /[A-Z]{2,}/.test(body);
      if (!hasLower && hasUpper) {
        return { level: 2, tag: '章节', title: text };
      }
      const words = body.split(/\s+/).filter(Boolean);
      const isProse =
        body.endsWith('.') ||
        /\b(?:shall|must|will|may|hereby|agrees?|acknowledges?|represents?|warrants?|means|includes?)\b/i.test(body);
      const capWords = words.filter((w) => /^[A-Z]/.test(w)).length;
      if (!isProse && words.length <= 8 && capWords >= Math.ceil(words.length * 0.6)) {
        return { level: 2, tag: '章节', title: text };
      }
    }
  }

  // Standalone ALL-CAPS line like "DEFINITIONS", "EXCLUSIVE DISTRIBUTION AGREEMENT"
  if (
    text.length >= 3 &&
    text.length <= 75 &&
    /[A-Z]{2,}/.test(text) &&
    (text.match(/[A-Z]/g) || []).length >= 4 &&
    !/[a-z]/.test(text) &&
    !/[,;.]$/.test(text) &&
    !/^\d/.test(text) &&
    !/^(?:USD|EUR|GBP|CNY|RMB|AUD|AED|SAR|HKD|SGD|PAGE)\b/i.test(text) &&
    text.split(/\s+/).length <= 10 &&
    !/^\[.*\]$/.test(text)
  ) {
    return { level: 1, tag: '章节', title: text };
  }

  if (/^第[一二三四五六七八九十百千\d]+[条章节]\b/.test(text) && text.length <= 50 && !/[。；，]$/.test(text)) {
    return { level: 2, tag: '章节', title: text };
  }

  return null;
}

function analyzeTableGroup(tableItems) {
  const rowsMap = new Map();
  const rowBothNonEmpty = new Map();
  let maxCols = 0;
  let charCount = 0;

  for (const cellItem of tableItems) {
    maxCols = Math.max(maxCols, cellItem.colCount || 1);
    let rowCells = rowsMap.get(cellItem.rowIndex);
    if (!rowCells) {
      rowCells = Array.from({ length: maxCols }, () => []);
      rowsMap.set(cellItem.rowIndex, rowCells);
    }
    while (rowCells.length < maxCols) rowCells.push([]);

    let colFlags = rowBothNonEmpty.get(cellItem.rowIndex);
    if (!colFlags) {
      colFlags = [false, false];
      rowBothNonEmpty.set(cellItem.rowIndex, colFlags);
    }
    if (!cellItem.emptyCell && cellItem.text.trim()) {
      charCount += cellItem.text.length;
      if (cellItem.cellIndex === 0) colFlags[0] = true;
      else if (cellItem.cellIndex === 1) colFlags[1] = true;
    }

    const parsed = parseParagraphId(cellItem.id);
    const shortId = formatShortParagraphId(cellItem.part, parsed.index);
    const cellStr = cellItem.emptyCell
      ? `[${shortId} ∅]`
      : `[${shortId}] ${escapeMdTableCell(cellItem.text)}`;
    if (cellItem.cellIndex >= 0 && cellItem.cellIndex < rowCells.length) {
      rowCells[cellItem.cellIndex].push(cellStr);
    }
  }

  const sortedRows = Array.from(rowsMap.entries()).sort((a, b) => a[0] - b[0]);
  let bothNonEmptyCount = 0;
  for (const [rIdx] of sortedRows) {
    const flags = rowBothNonEmpty.get(rIdx);
    if (flags && flags[0] && flags[1]) bothNonEmptyCount++;
  }
  const isBilingual =
    maxCols === 2 && sortedRows.length >= 3 && bothNonEmptyCount * 2 >= sortedRows.length;

  const firstParsed = parseParagraphId(tableItems[0].id);
  const lastParsed = parseParagraphId(tableItems[tableItems.length - 1].id);
  const startId = formatShortParagraphId(tableItems[0].part, firstParsed.index);
  const endId = formatShortParagraphId(tableItems[tableItems.length - 1].part, lastParsed.index);
  const headerPreview = sortedRows[0]
    ? sortedRows[0][1]
        .map((arr) => arr.join(' ').replace(/^\[[^\]]+\]\s*/, '').trim())
        .filter(Boolean)
        .join(' | ')
        .slice(0, 60)
    : '';

  return {
    tableIndex: tableItems[0].tableIndex,
    sortedRows,
    maxCols,
    rowCount: sortedRows.length,
    isBilingual,
    bothNonEmptyCount,
    charCount,
    startId,
    endId,
    headerPreview,
  };
}

function renderAnalyzedTableLines(tbl) {
  const out = [];
  if (tbl.sortedRows.length === 0) return out;
  const marker = tbl.isBilingual
    ? `<!-- Table #${tbl.tableIndex} [双语双栏表: 修改任一栏须双栏同改] -->`
    : `<!-- Table #${tbl.tableIndex} -->`;
  out.push(marker);
  tbl.sortedRows.forEach(([, rowCells], rPos) => {
    while (rowCells.length < tbl.maxCols) rowCells.push([]);
    const rowLine = `| ${rowCells.map((arr) => arr.join('<br>') || '').join(' | ')} |`;
    out.push(rowLine);
    if (rPos === 0) {
      out.push(`| ${Array.from({ length: tbl.maxCols }, () => '---').join(' | ')} |`);
    }
  });
  out.push('');
  return out;
}

export async function prepDocxForReview(docxPath, outMdPath = null, options = {}) {
  const { includeNotes = true, tocOnly = false } = options;
  const buf = fs.readFileSync(docxPath);
  const zip = await JSZip.loadAsync(buf);
  const items = await inspectParagraphsFromZip(zip, {
    includeHeadersFooters: true,
    includeNotes,
    includeEmptyTableCells: true,
  });
  const markupReport = await extractMarkupFromZip(zip, path.basename(docxPath));

  const docItems = items.filter((it) => it.part === 'word/document.xml');
  const extraItems = items.filter((it) => it.part !== 'word/document.xml');
  const tableSet = new Set(docItems.filter((it) => it.inTable).map((it) => it.tableIndex));

  // Pre-scan blocks (paragraphs and tables) to build TOC and detect bilingual tables
  const blocks = [];
  const bilingualTables = [];
  let scanIdx = 0;
  while (scanIdx < docItems.length) {
    const it = docItems[scanIdx];
    if (!it.inTable) {
      const heading = detectHeadingInfo(it);
      const parsed = parseParagraphId(it.id);
      const shortId = formatShortParagraphId(it.part, parsed.index);
      blocks.push({
        kind: 'para',
        item: it,
        shortId,
        heading,
        charCount: it.text.length,
      });
      scanIdx++;
    } else {
      const tIdx = it.tableIndex;
      const tItems = [];
      while (scanIdx < docItems.length && docItems[scanIdx].inTable && docItems[scanIdx].tableIndex === tIdx) {
        tItems.push(docItems[scanIdx]);
        scanIdx++;
      }
      const analyzed = analyzeTableGroup(tItems);
      if (analyzed.isBilingual) {
        bilingualTables.push({
          tableIndex: analyzed.tableIndex,
          rowCount: analyzed.rowCount,
          colCount: analyzed.maxCols,
          startId: analyzed.startId,
          endId: analyzed.endId,
        });
      }
      blocks.push({ kind: 'table', table: analyzed });
    }
  }

  // Build TOC entries from headings and tables
  const tocEntries = [];
  const headingPositions = [];
  for (let b = 0; b < blocks.length; b++) {
    if (blocks[b].kind === 'para' && blocks[b].heading) {
      headingPositions.push(b);
    }
  }

  const blockFirstId = (blk) => (blk.kind === 'para' ? blk.shortId : blk.table.startId);
  const blockLastId = (blk) => (blk.kind === 'para' ? blk.shortId : blk.table.endId);
  const blockChars = (blk) => (blk.kind === 'para' ? blk.charCount : blk.table.charCount);

  function pushTableSubEntries(fromBlockIdx, toBlockIdx) {
    for (let b = fromBlockIdx; b < toBlockIdx; b++) {
      if (blocks[b].kind === 'table') {
        const tbl = blocks[b].table;
        const biLabel = tbl.isBilingual ? ' [双语双栏表]' : '';
        tocEntries.push({
          kind: 'table',
          tag: `表格 (${tbl.rowCount}×${tbl.maxCols})${biLabel}`,
          title: `Table #${tbl.tableIndex}${tbl.headerPreview ? `: ${tbl.headerPreview}` : ''}`,
          span: `${tbl.startId}-${tbl.endId}`,
          charCount: tbl.charCount,
          sliceHint: `--table ${tbl.tableIndex}`,
          tableIndex: tbl.tableIndex,
          isBilingual: tbl.isBilingual,
        });
      }
    }
  }

  if (blocks.length > 0) {
    if (headingPositions.length === 0) {
      const span = `${blockFirstId(blocks[0])}-${blockLastId(blocks[blocks.length - 1])}`;
      const chars = blocks.reduce((acc, blk) => acc + blockChars(blk), 0);
      tocEntries.push({
        kind: 'section',
        tag: '正文',
        title: '（无显式章节标题）',
        span,
        charCount: chars,
        sliceHint: `--range "${span}"`,
      });
      pushTableSubEntries(0, blocks.length);
    } else {
      if (headingPositions[0] > 0) {
        const endB = headingPositions[0] - 1;
        const span = `${blockFirstId(blocks[0])}-${blockLastId(blocks[endB])}`;
        let chars = 0;
        for (let b = 0; b <= endB; b++) chars += blockChars(blocks[b]);
        tocEntries.push({
          kind: 'section',
          tag: '前言',
          title: '（首部 / 前言段落）',
          span,
          charCount: chars,
          sliceHint: `--range "${span}"`,
        });
        pushTableSubEntries(0, headingPositions[0]);
      }
      for (let h = 0; h < headingPositions.length; h++) {
        const startB = headingPositions[h];
        const nextB = h + 1 < headingPositions.length ? headingPositions[h + 1] : blocks.length;
        const endB = nextB - 1;
        const hInfo = blocks[startB].heading;
        const span = `${blockFirstId(blocks[startB])}-${blockLastId(blocks[endB])}`;
        let chars = 0;
        for (let b = startB; b <= endB; b++) chars += blockChars(blocks[b]);
        tocEntries.push({
          kind: 'section',
          tag: hInfo.tag,
          title: hInfo.title.slice(0, 72),
          span,
          charCount: chars,
          sliceHint: `--range "${span}"`,
        });
        pushTableSubEntries(startB + 1, nextB);
      }
    }
  }

  const lines = [
    `# 合同单读索引：\`${path.basename(docxPath)}\``,
    '',
    `- **统计**：正文 ${docItems.length} 段（含 ${tableSet.size} 张表格${bilingualTables.length > 0 ? `，其中双语双栏表 ${bilingualTables.length} 张` : ''}）| 页眉页脚/注释 ${extraItems.length} 段 | 既有修订 +${markupReport.summary.insertions}/-${markupReport.summary.deletions}，批注 ${markupReport.summary.comments} 条`,
    '- **编辑提示**：编写 `edits.json` 优先使用短 ID（`#12`、`header1#0`）、`replace_text`（局部查找替换）与 `globalReplacements`（全局替换）。',
    '',
    '## 章节骨架与局部切片导航（TOC）',
    '',
  ];

  if (tocEntries.length === 0) {
    lines.push('*(文档正文为空)*', '');
  } else {
    lines.push('| 类型 | 章节 / 表格 | 短 ID 范围 | 字符数 | 切片命令 |', '|---|---|---|---|---|');
    for (const te of tocEntries) {
      lines.push(
        `| ${escapeMdTableCell(te.tag)} | ${escapeMdTableCell(te.title)} | \`${te.span}\` | ${te.charCount} | \`${te.sliceHint}\` |`
      );
    }
    lines.push('');
  }

  if (
    markupReport.summary.insertions > 0 ||
    markupReport.summary.deletions > 0 ||
    markupReport.summary.comments > 0
  ) {
    const markupMd = formatExtractedMarkupMarkdown(markupReport)
      .replace(/^# Word 修订痕迹与批注提取报告：[^\n]*\r?\n\r?\n/, '## 既有修订痕迹与批注（已内嵌）\n\n');
    lines.push(markupMd.trimEnd(), '');
  }

  if (extraItems.length > 0) {
    lines.push('## 页眉 / 页脚 / 注释', '');
    for (const it of extraItems) {
      const parsed = parseParagraphId(it.id);
      const shortId = formatShortParagraphId(it.part, parsed.index);
      const txt = it.emptyCell ? '∅' : it.text.replace(/\r?\n+/g, ' ').trim();
      lines.push(`- \`[${shortId}]\` ${txt}`);
    }
    lines.push('');
  }

  if (!tocOnly) {
    lines.push('## 正文与表格', '');
    for (const blk of blocks) {
      if (blk.kind === 'para') {
        const it = blk.item;
        const tag = formatCompactStyleTag(it.style, it.numbered);
        const txt = it.text.replace(/\r?\n/g, ' \\n ').trim();
        lines.push(`[${blk.shortId}${tag}] ${txt}`);
      } else {
        lines.push(...renderAnalyzedTableLines(blk.table));
      }
    }
  } else {
    lines.push(
      '> 当前为 `--toc-only` 骨架模式（已省略正文与表格明细）；请使用 `node tools/docx-redline.mjs slice "<原件.docx>" --range "#start-#end"` 按需局部切片阅读。',
      ''
    );
  }

  const markdown = lines.join('\n').trimEnd() + '\n';
  if (outMdPath) {
    fs.mkdirSync(path.dirname(path.resolve(outMdPath)), { recursive: true });
    fs.writeFileSync(outMdPath, markdown, 'utf8');
  }
  return {
    paragraphCount: items.length,
    docParagraphCount: docItems.length,
    extraParagraphCount: extraItems.length,
    tableCount: tableSet.size,
    bilingualTables,
    toc: tocEntries,
    markupSummary: markupReport.summary,
    markdown,
  };
}

function parseSliceRangeSpec(rangeStr) {
  const ranges = [];
  if (!rangeStr) return ranges;
  const parts = Array.isArray(rangeStr) ? rangeStr : String(rangeStr).split(/[,;]+/);
  for (const raw of parts) {
    const token = String(raw ?? '').trim();
    if (!token) continue;
    const m = token.match(/^([^#-]*#)?(\d+)\s*(?:-\s*([^#-]*#)?(\d+))?$/);
    if (!m) {
      throw new Error(`无效切片范围 "${token}"（示例: "#10-#25,#40-#45" 或 "header1#0-#2"）`);
    }
    const leftParsed = parseParagraphId(`${m[1] || '#'}${m[2]}`);
    if (!leftParsed) throw new Error(`无效起始 ID "${token}"`);
    let rightParsed = leftParsed;
    if (m[4] !== undefined) {
      const rightPrefix = m[3] !== undefined ? m[3] : m[1] || '#';
      rightParsed = parseParagraphId(`${rightPrefix}${m[4]}`);
      if (!rightParsed) throw new Error(`无效结束 ID "${token}"`);
    }
    if (leftParsed.part !== rightParsed.part) {
      throw new Error(`切片范围 "${token}" 不能跨部件 (${leftParsed.part} -> ${rightParsed.part})`);
    }
    const start = Math.min(leftParsed.index, rightParsed.index);
    const end = Math.max(leftParsed.index, rightParsed.index);
    ranges.push({ part: leftParsed.part, start, end });
  }
  return ranges;
}

function compileSliceGrepRegex(grepInput) {
  if (!grepInput) return null;
  if (grepInput instanceof RegExp) {
    return new RegExp(grepInput.source, grepInput.flags.replace(/g/g, ''));
  }
  const s = String(grepInput);
  const slashMatch = s.match(/^\/([\s\S]+)\/([imsuy]*)$/);
  try {
    if (slashMatch) {
      return new RegExp(slashMatch[1], (slashMatch[2] || '').replace(/g/g, ''));
    }
    return new RegExp(s, 'i');
  } catch (err) {
    throw new Error(`--grep 正则表达式语法无效 "${s}": ${err.message}`);
  }
}

export async function sliceDocxForReview(docxPath, options = {}) {
  const {
    range = null,
    grep = null,
    table = null,
    context = 1,
    outMdPath = null,
    includeHeadersFooters = true,
    includeNotes = true,
  } = options;

  const hasTable = table !== null && table !== undefined && table !== '';
  const hasRange = Boolean(range && String(range).trim());
  const hasGrep = Boolean(grep && (grep instanceof RegExp || String(grep).trim()));
  if (!hasTable && !hasRange && !hasGrep) {
    throw new Error('slice 至少需要提供 --range、--grep 或 --table 参数之一');
  }

  const parsedRanges = hasRange ? parseSliceRangeSpec(range) : [];
  const grepRegex = hasGrep ? compileSliceGrepRegex(grep) : null;
  const targetTable = hasTable ? Number(String(table).replace(/^#/, '').trim()) : null;
  if (hasTable && (!Number.isInteger(targetTable) || targetTable < 0)) {
    throw new Error(`无效 --table 编号 "${table}"`);
  }
  const ctxRadius = Math.max(0, Number.isFinite(Number(context)) ? Math.floor(Number(context)) : 1);

  const buf = fs.readFileSync(docxPath);
  const zip = await JSZip.loadAsync(buf);
  const items = await inspectParagraphsFromZip(zip, {
    includeHeadersFooters,
    includeNotes,
    includeEmptyTableCells: true,
  });

  const enriched = items.map((it, globalIdx) => {
    const parsed = parseParagraphId(it.id);
    return {
      ...it,
      globalIdx,
      partIndex: parsed.index,
      shortId: formatShortParagraphId(it.part, parsed.index),
    };
  });

  const selectedIndices = new Set();

  if (parsedRanges.length > 0) {
    for (const it of enriched) {
      if (parsedRanges.some((r) => it.part === r.part && it.partIndex >= r.start && it.partIndex <= r.end)) {
        selectedIndices.add(it.globalIdx);
      }
    }
  }

  if (hasTable) {
    for (const it of enriched) {
      if (it.part === 'word/document.xml' && it.inTable && it.tableIndex === targetTable) {
        selectedIndices.add(it.globalIdx);
      }
    }
  }

  if (grepRegex) {
    const byPart = new Map();
    for (const it of enriched) {
      if (!byPart.has(it.part)) byPart.set(it.part, []);
      byPart.get(it.part).push(it);
    }
    for (const partList of byPart.values()) {
      for (let i = 0; i < partList.length; i++) {
        const it = partList[i];
        if (!it.emptyCell && grepRegex.test(it.text)) {
          const lo = Math.max(0, i - ctxRadius);
          const hi = Math.min(partList.length - 1, i + ctxRadius);
          for (let j = lo; j <= hi; j++) {
            selectedIndices.add(partList[j].globalIdx);
          }
        }
      }
    }
  }

  const matchedItems = enriched.filter((it) => selectedIndices.has(it.globalIdx));
  const condDesc = [
    hasRange ? `range=${range}` : '',
    hasGrep ? `grep=${grep instanceof RegExp ? grep.toString() : grep} (context=±${ctxRadius})` : '',
    hasTable ? `table=#${targetTable}` : '',
  ]
    .filter(Boolean)
    .join(' | ');

  const lines = [
    `# 合同局部切片：\`${path.basename(docxPath)}\``,
    '',
    `- **切片条件**：${condDesc} | **命中段落**：${matchedItems.length} 段（全文共 ${enriched.length} 段）`,
    '',
  ];

  if (matchedItems.length === 0) {
    lines.push('*(未匹配到任何符合条件的段落)*');
  } else {
    let idx = 0;
    while (idx < matchedItems.length) {
      const it = matchedItems[idx];
      if (!it.inTable || it.part !== 'word/document.xml') {
        const tag = formatCompactStyleTag(it.style, it.numbered);
        const txt = it.emptyCell ? '∅' : it.text.replace(/\r?\n/g, ' \\n ').trim();
        lines.push(`[${it.shortId}${tag}] ${txt}`);
        idx++;
        continue;
      }

      const tIdx = it.tableIndex;
      const tSlice = [];
      while (
        idx < matchedItems.length &&
        matchedItems[idx].part === 'word/document.xml' &&
        matchedItems[idx].inTable &&
        matchedItems[idx].tableIndex === tIdx
      ) {
        tSlice.push(matchedItems[idx]);
        idx++;
      }

      // Compute full table bilingual status so marker stays accurate on --table slices
      const fullTableItems = enriched.filter(
        (x) => x.part === 'word/document.xml' && x.inTable && x.tableIndex === tIdx
      );
      const fullAnalyzed = analyzeTableGroup(fullTableItems);
      const sliceAnalyzed = analyzeTableGroup(tSlice);
      sliceAnalyzed.isBilingual = fullAnalyzed.isBilingual;
      sliceAnalyzed.maxCols = fullAnalyzed.maxCols;

      if (hasTable || tSlice.length >= 2) {
        lines.push(...renderAnalyzedTableLines(sliceAnalyzed));
      } else {
        const single = tSlice[0];
        const txt = single.emptyCell ? '∅' : single.text.replace(/\r?\n/g, ' \\n ').trim();
        lines.push(`[${single.shortId}] ${txt}`);
      }
    }
  }

  const markdown = lines.join('\n').trimEnd() + '\n';
  if (outMdPath) {
    fs.mkdirSync(path.dirname(path.resolve(outMdPath)), { recursive: true });
    fs.writeFileSync(outMdPath, markdown, 'utf8');
  }

  return {
    matchedCount: matchedItems.length,
    paragraphCount: enriched.length,
    matchedIds: matchedItems.map((it) => it.shortId),
    markdown,
  };
}

function assertAuthenticSourceDocx(inDocx, allowSynthetic = false) {
  if (allowSynthetic) return;
  const resolved = path.resolve(inDocx).replace(/\\/g, '/');
  const m = resolved.match(/^(.*\/matters\/[^/]+)\/02_work\//i);
  if (!m) return;
  const matterDir = m[1];
  const sourceDir = path.join(matterDir, '01_source');
  if (fs.existsSync(sourceDir)) {
    const hasRealDocx = fs
      .readdirSync(sourceDir)
      .some((f) => f.toLowerCase().endsWith('.docx') && !f.startsWith('~$'));
    if (!hasRealDocx) {
      throw new Error(
        `检测到当前案件 "${path.basename(matterDir)}/01_source/" 下没有真实原始 .docx 文件，严禁在 02_work/ 中用 redline.mjs / md2docx.mjs 伪造基准 .docx 再套壳原位修订！请先提示用户将原始 .docx 放入 inbox/ 或告知本地文件路径（聊天框直接拖入的附件会被系统转为纯文本丢失样式）。`
      );
    }
  }
}

function stripOpcDirectoryEntries(zip) {
  for (const key of Object.keys(zip.files)) {
    if (zip.files[key].dir) {
      delete zip.files[key];
    }
  }
}

function isParagraphOrRowDeleted(pNode) {
  const pPr = findFirstChild(pNode, 'pPr');
  const pPrRPr = pPr ? findFirstChild(pPr, 'rPr') : null;
  if (pPrRPr && hasChildElement(pPrRPr, 'del')) return true;
  const rowInfo = getTableRowInfo(pNode);
  if (rowInfo) {
    const trPr = findFirstChild(rowInfo.tr, 'trPr');
    if (trPr && hasChildElement(trPr, 'del')) return true;
  }
  return false;
}

function applyReplaceDiffToParagraph(doc, part, pNode, newText, commentText, ctx, { keepEmptyParagraph = false } = {}) {
  const { author, isoDate, commentIso, nextId, maybeAddComment } = ctx;
  if (newText === '' && keepEmptyParagraph !== true) {
    const delNode = markParagraphContentDeleted(doc, pNode, nextId, author, isoDate);
    markParagraphMarkRevision(doc, pNode, 'del', nextId(), author, isoDate);
    maybeAddComment(part, doc, pNode, commentText, delNode, delNode ? delNode.nextSibling : null, commentIso);
    return { kind: 'deleted_paragraph' };
  }

  const { plainText, charRuns, defaultRPr } = buildCharRuns(pNode);
  const chunks = computeSmartDiff(plainText, newText);
  if (!chunks.some((ch) => ch.added || ch.removed)) {
    if (commentText && String(commentText).trim()) {
      maybeAddComment(part, doc, pNode, commentText, null, null, commentIso);
    }
    return { kind: 'unchanged' };
  }

  const topNodesToRemove = [];
  for (const cr of charRuns) {
    if (!topNodesToRemove.includes(cr.topNode)) topNodesToRemove.push(cr.topNode);
  }
  const insertionPoint = topNodesToRemove.length > 0 ? topNodesToRemove[0] : null;
  const generatedNodes = [];

  let origCursor = 0;
  let lastRemovedRPr = null;

  for (const ch of chunks) {
    if (!ch.added && !ch.removed) {
      const slices = sliceByCharRuns(charRuns, defaultRPr, origCursor, ch.value.length);
      let pos = 0;
      for (const s of slices) {
        const partText = ch.value.slice(pos, pos + s.len);
        pos += s.len;
        generatedNodes.push(createRun(doc, partText, s.rPr, false));
      }
      origCursor += ch.value.length;
      lastRemovedRPr = null;
    } else if (ch.removed) {
      const slices = sliceByCharRuns(charRuns, defaultRPr, origCursor, ch.value.length);
      lastRemovedRPr = slices[0]?.rPr || getRPrAtOffset(charRuns, defaultRPr, origCursor);
      let pos = 0;
      const delRuns = [];
      for (const s of slices) {
        const partText = ch.value.slice(pos, pos + s.len);
        pos += s.len;
        delRuns.push(createRun(doc, partText, s.rPr, true));
      }
      generatedNodes.push(createTrackWrapper(doc, 'del', nextId(), author, isoDate, delRuns));
      origCursor += ch.value.length;
    } else if (ch.added) {
      const rPr = lastRemovedRPr || getRPrAtOffset(charRuns, defaultRPr, origCursor);
      const insRun = createRun(doc, ch.value, rPr, false);
      generatedNodes.push(createTrackWrapper(doc, 'ins', nextId(), author, isoDate, [insRun]));
      lastRemovedRPr = null;
    }
  }

  const firstInserted = generatedNodes[0] || null;
  const lastInserted = generatedNodes[generatedNodes.length - 1] || null;

  for (const node of generatedNodes) {
    if (insertionPoint) pNode.insertBefore(node, insertionPoint);
    else pNode.appendChild(node);
  }
  for (const oldNode of topNodesToRemove) {
    if (oldNode.parentNode === pNode) pNode.removeChild(oldNode);
  }

  if (commentText && String(commentText).trim()) {
    const endBefore = lastInserted ? lastInserted.nextSibling : null;
    maybeAddComment(part, doc, pNode, commentText, firstInserted, endBefore, commentIso);
  }
  return { kind: 'modified' };
}

function formatEditIdLabel(rawId) {
  const s = String(rawId ?? '').trim();
  if (!s) return '(missing-id)';
  if (s.includes('#')) return s.startsWith('word/document.xml#') ? `#${s.slice('word/document.xml#'.length)}` : s;
  if (/^\d+$/.test(s)) return `#${s}`;
  return s;
}

function getReplaceTextRules(edit) {
  if (Array.isArray(edit.replacements)) return edit.replacements;
  if (edit.find !== undefined) {
    return [
      {
        find: edit.find,
        replace: edit.replace ?? '',
        all: edit.all,
        optional: edit.optional,
        occurrence: edit.occurrence,
        exactWhitespace: edit.exactWhitespace,
      },
    ];
  }
  return null;
}

function validateSegmentsDryRun(plainText, segments, strictSegments, idLabel) {
  const normPlain = normalizeForMatch(plainText);
  let origCursor = 0;
  let newText = '';

  for (const seg of segments) {
    if (typeof seg.keep === 'string' && seg.keep.length > 0) {
      const normKeep = normalizeForMatch(seg.keep);
      const foundIdx = normPlain.indexOf(normKeep, origCursor);
      if (foundIdx === -1) {
        return {
          ok: false,
          detail: `段落 "${idLabel}" 的 segments.keep 无法在原文游标(${origCursor})后匹配: ${JSON.stringify(seg.keep)}`,
          failedQuery: seg.keep,
        };
      }
      if (foundIdx > origCursor && strictSegments) {
        const skipped = plainText.slice(origCursor, foundIdx);
        if (skipped.trim().length > 0) {
          return {
            ok: false,
            detail: `段落 "${idLabel}" 的 segments 遗漏了原文片段 ${JSON.stringify(skipped)}（位于 ${JSON.stringify(seg.keep)} 之前），禁止无痕静默丢字！`,
            failedQuery: seg.keep,
          };
        }
        newText += skipped;
      }
      origCursor = foundIdx;
      newText += plainText.slice(origCursor, origCursor + seg.keep.length);
      origCursor += seg.keep.length;
    }

    if (typeof seg.del === 'string' && seg.del.length > 0) {
      const normDel = normalizeForMatch(seg.del);
      const foundIdx = normPlain.indexOf(normDel, origCursor);
      if (foundIdx === -1) {
        return {
          ok: false,
          detail: `段落 "${idLabel}" 的 segments.del 无法在原文游标(${origCursor})后匹配: ${JSON.stringify(seg.del)}`,
          failedQuery: seg.del,
        };
      }
      if (foundIdx > origCursor && strictSegments) {
        const skipped = plainText.slice(origCursor, foundIdx);
        if (skipped.trim().length > 0) {
          return {
            ok: false,
            detail: `段落 "${idLabel}" 的 segments 遗漏了原文片段 ${JSON.stringify(skipped)}（位于 ${JSON.stringify(seg.del)} 之前），禁止无痕静默丢字！`,
            failedQuery: seg.del,
          };
        }
        newText += skipped;
      }
      origCursor = foundIdx + seg.del.length;
    }

    if (typeof seg.ins === 'string' && seg.ins.length > 0) {
      newText += seg.ins;
    }
  }

  if (origCursor < plainText.length && strictSegments) {
    const trailing = plainText.slice(origCursor);
    if (trailing.trim().length > 0) {
      return {
        ok: false,
        detail: `段落 "${idLabel}" 的 segments 未覆盖段末原文 ${JSON.stringify(trailing)}，禁止无痕截断！`,
        failedQuery: trailing,
      };
    }
    newText += trailing;
  }

  return { ok: true, newText };
}

export async function applyInPlaceRedlines(
  inDocx,
  editsSpec,
  outDocx,
  { cleanOutDocx = null, allowSynthetic = false, dryRun = false } = {}
) {
  assertAuthenticSourceDocx(inDocx, allowSynthetic || Boolean(editsSpec.allowSynthetic));
  const buf = fs.readFileSync(inDocx);
  const zip = await JSZip.loadAsync(buf);
  if (!zip.file('word/document.xml')) throw new Error('无效的 Word 文件：缺少 word/document.xml');

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const globalRules = Array.isArray(editsSpec.globalReplacements) ? editsSpec.globalReplacements : [];
  const partNames = new Set(['word/document.xml']);
  if (globalRules.some((g) => g && g.includeHeadersFooters)) {
    for (const name of Object.keys(zip.files)) {
      if (/^word\/(header|footer)\d*\.xml$/i.test(name)) partNames.add(name);
    }
  }

  const editsList = Array.isArray(editsSpec.edits) ? editsSpec.edits : [];
  const explicitParaKeys = new Set();
  const parsedEdits = editsList.map((edit) => {
    const idLabel = formatEditIdLabel(edit?.id);
    const parsed = parseParagraphId(edit?.id);
    if (parsed) {
      partNames.add(parsed.part);
      explicitParaKeys.add(`${parsed.part}#${parsed.index}`);
    }
    if (Array.isArray(edit?.paragraphs)) {
      for (const ps of edit.paragraphs) {
        if (ps && typeof ps === 'object' && ps.styleFrom) {
          const sp = parseParagraphId(ps.styleFrom);
          if (sp) partNames.add(sp.part);
        }
      }
    }
    return { edit, idLabel, parsed };
  });

  const partState = new Map();
  let maxExistingId = 0;

  for (const part of partNames) {
    const file = zip.file(part);
    if (!file) continue;
    const origXml = await file.async('string');
    const doc = parser.parseFromString(origXml, 'text/xml');
    const origPNodes = Array.from(doc.getElementsByTagNameNS(W_NS, 'p'));
    maxExistingId = Math.max(maxExistingId, findMaxWId(doc));
    partState.set(part, { origXml, doc, origPNodes });
  }

  // Pre-validate ALL edits across loaded XML parts before any DOM mutation or file write
  const validationErrors = [];
  const virtualPlainText = new Map();

  for (const { edit, idLabel, parsed } of parsedEdits) {
    if (!edit || typeof edit !== 'object') {
      validationErrors.push({ idLabel, detail: '修订指令必须是有效对象' });
      continue;
    }
    if (!parsed) {
      validationErrors.push({
        idLabel,
        detail: `无效段落 ID "${edit.id}"（格式应为 #N、header1#N 或 word/document.xml#N）`,
      });
      continue;
    }
    const state = partState.get(parsed.part);
    if (!state) {
      validationErrors.push({ idLabel, detail: `原 Word 文件中不存在部件 "${parsed.part}"` });
      continue;
    }
    const pNode = state.origPNodes[parsed.index];
    if (!pNode) {
      validationErrors.push({
        idLabel,
        detail: `段落索引超出范围 (部件 "${parsed.part}" 共 ${state.origPNodes.length} 个段落)`,
      });
      continue;
    }

    const plainText = virtualPlainText.has(pNode)
      ? virtualPlainText.get(pNode)
      : buildCharRuns(pNode).plainText;
    const snippet = plainText.length <= 280 ? plainText : plainText.slice(0, 277) + '...';
    const mode = edit.mode || 'replace_diff';

    if (mode === 'comment_only') {
      if (!edit.comment || !String(edit.comment).trim()) {
        validationErrors.push({ idLabel, detail: 'comment_only 缺少 comment 内容', snippet });
      }
      continue;
    }
    if (mode === 'delete_paragraph') {
      virtualPlainText.set(pNode, '');
      continue;
    }
    if (mode === 'insert_after' || mode === 'insert_before') {
      continue;
    }
    if (mode === 'delete_row' || mode === 'insert_row_after' || mode === 'insert_row_before') {
      if (!getTableRowInfo(pNode)) {
        validationErrors.push({ idLabel, detail: `${mode} 目标段落不在表格内`, snippet });
      }
      continue;
    }
    if (mode === 'replace_diff') {
      if (typeof edit.newText !== 'string') {
        validationErrors.push({ idLabel, detail: 'replace_diff 缺少 newText', snippet });
      } else {
        virtualPlainText.set(pNode, edit.newText);
      }
      continue;
    }
    if (mode === 'replace_text') {
      const rules = getReplaceTextRules(edit);
      if (!rules || rules.length === 0) {
        validationErrors.push({
          idLabel,
          detail: 'replace_text 缺少 find/replace 或 replacements 数组',
          snippet,
        });
        continue;
      }
      let workingText = plainText;
      let ruleFailed = false;
      for (const rule of rules) {
        try {
          const res = applyTextReplacements(workingText, [rule], idLabel);
          workingText = res.newText;
        } catch (err) {
          const query = rule && typeof rule === 'object' ? String(rule.find ?? '') : '';
          const candidate = query ? findClosestCandidateSubstring(workingText, query) : '';
          validationErrors.push({
            idLabel,
            detail: String(err.message || err).split('\n')[0],
            snippet,
            candidate,
          });
          ruleFailed = true;
          break;
        }
      }
      if (!ruleFailed) {
        virtualPlainText.set(pNode, workingText);
      }
      continue;
    }
    if (mode === 'segments') {
      if (!Array.isArray(edit.segments)) {
        validationErrors.push({ idLabel, detail: 'segments 模式缺少 segments 数组', snippet });
        continue;
      }
      const segCheck = validateSegmentsDryRun(plainText, edit.segments, edit.strictSegments !== false, idLabel);
      if (!segCheck.ok) {
        const candidate = segCheck.failedQuery
          ? findClosestCandidateSubstring(plainText, segCheck.failedQuery)
          : '';
        validationErrors.push({
          idLabel,
          detail: segCheck.detail,
          snippet,
          candidate,
        });
      } else {
        virtualPlainText.set(pNode, segCheck.newText);
      }
      continue;
    }

    validationErrors.push({ idLabel, detail: `不支持的修订模式 "${mode}"`, snippet });
  }

  if (validationErrors.length > 0) {
    const details = validationErrors.map((e, i) => {
      const lines = [`${i + 1}. [${e.idLabel}] ${e.detail}`];
      if (e.snippet !== undefined) lines.push(`   实际段落原文(<=280字): ${JSON.stringify(e.snippet)}`);
      if (e.candidate) lines.push(`   最接近候选片段: ${JSON.stringify(e.candidate)}`);
      return lines.join('\n');
    });
    throw new Error(
      `修订指令预检发现 ${validationErrors.length} 处错误（已中止，未修改或写入任何文件）：\n${details.join('\n')}`
    );
  }

  // Prepare or load comments.xml
  let commentsXmlOrig = null;
  let commentsDoc;
  if (zip.file('word/comments.xml')) {
    commentsXmlOrig = await zip.file('word/comments.xml').async('string');
    commentsDoc = parser.parseFromString(commentsXmlOrig, 'text/xml');
    maxExistingId = Math.max(maxExistingId, findMaxWId(commentsDoc));
  } else {
    commentsDoc = parser.parseFromString(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W_NS}"/>`,
      'text/xml'
    );
  }

  let nextIdVal = maxExistingId + 1;
  const nextId = () => nextIdVal++;

  const author = String(editsSpec.author || 'Public_Example_Reviewer');
  const initials = String(editsSpec.initials || makeInitials(author));
  const dateMode = editsSpec.dateMode === 'beijing-offset' ? 'beijing-offset' : 'beijing-wall-z';
  const anchorIsoDate = formatBeijingTimestamp(editsSpec.date || null, dateMode);

  // Pre-build natural staggered Beijing timestamps across all explicit edits and matched globalReplacements
  const explicitEditsList = editsSpec.edits || [];
  const grExcludes = globalRules.map((gr) => {
    const s = new Set();
    if (Array.isArray(gr?.excludeIds)) {
      for (const ex of gr.excludeIds) {
        const norm = normalizeParagraphId(ex);
        if (norm) s.add(norm);
      }
    }
    return s;
  });
  const grFlexFinds = globalRules.map((gr) =>
    gr && gr.find && gr.exactWhitespace !== true ? buildFlexibleNormalizedIndexMap(gr.find).flexStr : ''
  );

  const pendingGlobalMatches = [];
  if (globalRules.length > 0) {
    const grCommentPreviewEmitted = new Set();
    for (const [part, { doc, origPNodes }] of partState.entries()) {
      for (let idx = 0; idx < origPNodes.length; idx++) {
        const key = `${part}#${idx}`;
        if (explicitParaKeys.has(key)) continue;
        const pNode = origPNodes[idx];
        if (!pNode || isParagraphOrRowDeleted(pNode)) continue;
        const { plainText } = buildCharRuns(pNode);
        if (!plainText) continue;

        let workingText = plainText;
        let workingFlex = null;
        const comments = [];
        for (let rIdx = 0; rIdx < globalRules.length; rIdx++) {
          const gr = globalRules[rIdx];
          if (!gr || !gr.find) continue;
          if (part !== 'word/document.xml' && !gr.includeHeadersFooters) continue;
          if (grExcludes[rIdx].has(key)) continue;
          const hasExact = normalizeForMatch(workingText).includes(normalizeForMatch(gr.find));
          let hasFlex = false;
          if (!hasExact && gr.exactWhitespace !== true && grFlexFinds[rIdx]) {
            if (workingFlex === null) workingFlex = buildFlexibleNormalizedIndexMap(workingText).flexStr;
            hasFlex = workingFlex.includes(grFlexFinds[rIdx]);
          }
          if (!hasExact && !hasFlex) continue;

          const { newText } = applyTextReplacements(
            workingText,
            [
              {
                find: gr.find,
                replace: gr.replace ?? '',
                all: gr.all !== false,
                optional: true,
                exactWhitespace: gr.exactWhitespace,
              },
            ],
            key
          );
          if (newText !== workingText) {
            workingText = newText;
            workingFlex = null;
            if (gr.comment && String(gr.comment).trim()) {
              if (gr.commentAll || (part === 'word/document.xml' && !grCommentPreviewEmitted.has(rIdx))) {
                comments.push(String(gr.comment).trim());
                grCommentPreviewEmitted.add(rIdx);
              }
            }
          }
        }
        if (workingText !== plainText) {
          pendingGlobalMatches.push({
            part,
            doc,
            pNode,
            key,
            workingText,
            commentText: comments.join('\n'),
          });
        }
      }
    }
  }

  const timelineDescriptors = [
    ...explicitEditsList.map((edit, idx) => {
      const commentStr = edit?.comment ? String(edit.comment).trim() : '';
      return {
        hasComment: Boolean(commentStr),
        commentLength: commentStr.length,
        explicitDate: edit?.date || null,
        explicitCommentDate: edit?.commentDate || null,
        seedText: `${edit?.id || idx}|${edit?.mode || 'replace_diff'}|${commentStr.slice(0, 64)}`,
      };
    }),
    ...pendingGlobalMatches.map((m, idx) => ({
      hasComment: Boolean(m.commentText),
      commentLength: m.commentText.length,
      explicitDate: null,
      explicitCommentDate: null,
      seedText: `gr|${idx}|${m.key}|${m.commentText.slice(0, 64)}`,
    })),
  ];
  const timeline = buildStaggeredTimeline(timelineDescriptors, editsSpec.date || null, dateMode);

  let hasAnyComment = false;
  const stats = {
    modifiedParagraphs: 0,
    deletedParagraphs: 0,
    insertedParagraphs: 0,
    rowEdits: 0,
    commentOnlyCount: 0,
    globalReplacementParagraphs: 0,
    totalComments: 0,
    cleanResidualCount: 0,
  };

  function maybeAddComment(
    part,
    doc,
    pNode,
    commentText,
    firstNode = null,
    endBeforeNode = null,
    overrideIsoDate = null
  ) {
    if (!commentText || !String(commentText).trim()) return;
    if (part !== 'word/document.xml') return; // OOXML only allows comments in word/document.xml
    const cid = nextId();
    appendCommentElement(commentsDoc, cid, author, initials, overrideIsoDate || anchorIsoDate, commentText);
    attachCommentAnchors(doc, pNode, cid, firstNode, endBeforeNode);
    hasAnyComment = true;
    stats.totalComments++;
  }

  for (let editIdx = 0; editIdx < explicitEditsList.length; editIdx++) {
    const edit = explicitEditsList[editIdx];
    const slot = timeline[editIdx] || { revIso: anchorIsoDate, commentIso: anchorIsoDate };
    const isoDate = slot.revIso;
    const commentIso = slot.commentIso;
    const diffCtx = { author, isoDate, commentIso, nextId, maybeAddComment };
    const parsed = parseParagraphId(edit.id);
    const state = partState.get(parsed.part);
    const { doc, origPNodes } = state;
    const pNode = origPNodes[parsed.index];
    if (!pNode) {
      throw new Error(`段落索引超出范围: "${edit.id}" (部件共 ${origPNodes.length} 个段落)`);
    }

    const mode = edit.mode || 'replace_diff';

    if (mode === 'comment_only') {
      if (!edit.comment || !String(edit.comment).trim()) {
        throw new Error(`comment_only 缺少 comment 内容: "${edit.id}"`);
      }
      if (edit.anchorText && parsed.part === 'word/document.xml') {
        const { plainText, charRuns, defaultRPr } = buildCharRuns(pNode);
        const idx = normalizeForMatch(plainText).indexOf(normalizeForMatch(edit.anchorText));
        if (idx !== -1 && idx >= 0) {
          const topNodesToRemove = [];
          for (const cr of charRuns) {
            if (!topNodesToRemove.includes(cr.topNode)) topNodesToRemove.push(cr.topNode);
          }
          const insertionPoint = topNodesToRemove[0] || null;
          const anchorLen = edit.anchorText.length;
          const regions = [
            { start: 0, len: idx, isTarget: false },
            { start: idx, len: anchorLen, isTarget: true },
            { start: idx + anchorLen, len: plainText.length - (idx + anchorLen), isTarget: false },
          ];
          let targetFirst = null;
          let targetAfter = null;
          const created = [];
          for (const reg of regions) {
            if (reg.len <= 0) continue;
            const slices = sliceByCharRuns(charRuns, defaultRPr, reg.start, reg.len);
            let pos = reg.start;
            for (const s of slices) {
              const r = createRun(doc, plainText.slice(pos, pos + s.len), s.rPr, false);
              pos += s.len;
              created.push({ r, isTarget: reg.isTarget });
            }
          }
          for (const item of created) {
            if (insertionPoint) pNode.insertBefore(item.r, insertionPoint);
            else pNode.appendChild(item.r);
            if (item.isTarget && !targetFirst) targetFirst = item.r;
          }
          for (let m = 0; m < created.length; m++) {
            if (created[m].isTarget) {
              targetAfter = m + 1 < created.length ? created[m + 1].r : insertionPoint;
            }
          }
          for (const oldNode of topNodesToRemove) {
            if (oldNode.parentNode === pNode) pNode.removeChild(oldNode);
          }
          maybeAddComment(parsed.part, doc, pNode, edit.comment, targetFirst, targetAfter, commentIso);
          stats.commentOnlyCount++;
          continue;
        }
      }
      maybeAddComment(parsed.part, doc, pNode, edit.comment, null, null, commentIso);
      stats.commentOnlyCount++;
      continue;
    }

    if (mode === 'delete_paragraph') {
      const delNode = markParagraphContentDeleted(doc, pNode, nextId, author, isoDate);
      markParagraphMarkRevision(doc, pNode, 'del', nextId(), author, isoDate);
      maybeAddComment(parsed.part, doc, pNode, edit.comment, delNode, delNode ? delNode.nextSibling : null, commentIso);
      stats.deletedParagraphs++;
      continue;
    }

    if (mode === 'insert_after' || mode === 'insert_before') {
      const paras = Array.isArray(edit.paragraphs) ? edit.paragraphs : [];
      if (paras.length === 0) continue;

      const anchorNode =
        edit.afterTable && findAncestor(pNode, 'tbl') ? findAncestor(pNode, 'tbl') : pNode;
      let insertCursor = anchorNode;
      for (let k = 0; k < paras.length; k++) {
        const pSpec = typeof paras[k] === 'string' ? { text: paras[k] } : paras[k];
        let styleP = pNode;
        if (pSpec.styleFrom) {
          const sp = parseParagraphId(pSpec.styleFrom);
          const spState = sp ? partState.get(sp.part) : null;
          if (spState && spState.origPNodes[sp.index]) styleP = spState.origPNodes[sp.index];
        }
        const { defaultRPr } = buildCharRuns(styleP);
        const newP = doc.createElementNS(W_NS, 'w:p');
        const origPPr = findFirstChild(styleP, 'pPr');
        const newPPr = origPPr ? origPPr.cloneNode(true) : doc.createElementNS(W_NS, 'w:pPr');

        if (!pSpec.keepNumbering) {
          for (const np of getChildElements(newPPr, 'numPr')) newPPr.removeChild(np);
        }
        newP.appendChild(newPPr);
        markParagraphMarkRevision(doc, newP, 'ins', nextId(), author, isoDate);

        const childRuns = buildInsertedParagraphRuns(doc, pSpec, defaultRPr);
        const insWrap = createTrackWrapper(doc, 'ins', nextId(), author, isoDate, childRuns);
        newP.appendChild(insWrap);

        if (k === 0 && edit.comment) {
          maybeAddComment(parsed.part, doc, newP, edit.comment, insWrap, null, commentIso);
        }

        if (mode === 'insert_before') {
          anchorNode.parentNode.insertBefore(newP, anchorNode);
        } else {
          if (insertCursor.nextSibling) {
            insertCursor.parentNode.insertBefore(newP, insertCursor.nextSibling);
          } else {
            insertCursor.parentNode.appendChild(newP);
          }
          insertCursor = newP;
        }
        stats.insertedParagraphs++;
      }
      continue;
    }

    if (mode === 'delete_row') {
      const rowInfo = getTableRowInfo(pNode);
      if (!rowInfo) throw new Error(`delete_row 目标段落不在表格内: "${edit.id}"`);
      const { tr } = rowInfo;
      let trPr = findFirstChild(tr, 'trPr');
      if (!trPr) {
        trPr = doc.createElementNS(W_NS, 'w:trPr');
        tr.insertBefore(trPr, tr.firstChild);
      }
      for (const prev of [...getChildElements(trPr, 'ins'), ...getChildElements(trPr, 'del')]) {
        trPr.removeChild(prev);
      }
      const trDel = doc.createElementNS(W_NS, 'w:del');
      trDel.setAttribute('w:id', String(nextId()));
      trDel.setAttribute('w:author', author);
      trDel.setAttribute('w:date', isoDate);
      trPr.appendChild(trDel);

      const rowParas = Array.from(tr.getElementsByTagNameNS(W_NS, 'p'));
      for (const rp of rowParas) {
        markParagraphContentDeleted(doc, rp, nextId, author, isoDate);
        markParagraphMarkRevision(doc, rp, 'del', nextId(), author, isoDate);
      }
      if (rowParas[0] && edit.comment) {
        maybeAddComment(parsed.part, doc, rowParas[0], edit.comment, null, null, commentIso);
      }
      stats.rowEdits++;
      continue;
    }

    if (mode === 'insert_row_after' || mode === 'insert_row_before') {
      const rowInfo = getTableRowInfo(pNode);
      if (!rowInfo) throw new Error(`${mode} 目标段落不在表格内: "${edit.id}"`);
      const { tr } = rowInfo;
      const cellSpecs = Array.isArray(edit.cells) ? edit.cells : [];
      const newTr = tr.cloneNode(true);

      let trPr = findFirstChild(newTr, 'trPr');
      if (!trPr) {
        trPr = doc.createElementNS(W_NS, 'w:trPr');
        newTr.insertBefore(trPr, newTr.firstChild);
      }
      for (const prev of [...getChildElements(trPr, 'tblHeader'), ...getChildElements(trPr, 'ins'), ...getChildElements(trPr, 'del')]) {
        trPr.removeChild(prev);
      }
      const trIns = doc.createElementNS(W_NS, 'w:ins');
      trIns.setAttribute('w:id', String(nextId()));
      trIns.setAttribute('w:author', author);
      trIns.setAttribute('w:date', isoDate);
      trPr.appendChild(trIns);

      const tcs = getChildElements(newTr, 'tc');
      let firstCellP = null;
      let firstInsNode = null;

      for (let cIdx = 0; cIdx < tcs.length; cIdx++) {
        const tc = tcs[cIdx];
        const origCellPs = getChildElements(tc, 'p');
        const templateP = origCellPs[0] || doc.createElementNS(W_NS, 'w:p');
        const { defaultRPr } = buildCharRuns(templateP);
        const templatePPr = findFirstChild(templateP, 'pPr');

        for (const child of Array.from(tc.childNodes)) {
          if (child.nodeType === 1 && getLocalName(child) === 'tcPr') continue;
          tc.removeChild(child);
        }

        const rawSpec = cIdx < cellSpecs.length ? cellSpecs[cIdx] : '';
        const pSpecs =
          rawSpec && typeof rawSpec === 'object' && Array.isArray(rawSpec.paragraphs)
            ? rawSpec.paragraphs
            : [typeof rawSpec === 'string' ? { text: rawSpec } : rawSpec || { text: '' }];

        for (const ps of pSpecs) {
          const cellP = doc.createElementNS(W_NS, 'w:p');
          if (templatePPr) {
            const clonedPPr = templatePPr.cloneNode(true);
            for (const np of getChildElements(clonedPPr, 'numPr')) clonedPPr.removeChild(np);
            cellP.appendChild(clonedPPr);
          }
          markParagraphMarkRevision(doc, cellP, 'ins', nextId(), author, isoDate);
          const childRuns = buildInsertedParagraphRuns(
            doc,
            typeof ps === 'string' ? { text: ps } : ps,
            defaultRPr
          );
          const insWrap = createTrackWrapper(doc, 'ins', nextId(), author, isoDate, childRuns);
          cellP.appendChild(insWrap);
          tc.appendChild(cellP);
          if (!firstCellP) {
            firstCellP = cellP;
            firstInsNode = insWrap;
          }
        }
      }

      if (firstCellP && edit.comment) {
        maybeAddComment(parsed.part, doc, firstCellP, edit.comment, firstInsNode, null, commentIso);
      }

      if (mode === 'insert_row_before') {
        tr.parentNode.insertBefore(newTr, tr);
      } else if (tr.nextSibling) {
        tr.parentNode.insertBefore(newTr, tr.nextSibling);
      } else {
        tr.parentNode.appendChild(newTr);
      }
      stats.rowEdits++;
      continue;
    }

    if (mode === 'replace_text') {
      const rules = getReplaceTextRules(edit);
      if (!rules || rules.length === 0) {
        throw new Error(`replace_text 缺少 find/replace 或 replacements 数组: "${edit.id}"`);
      }
      const { plainText } = buildCharRuns(pNode);
      const { newText } = applyTextReplacements(plainText, rules, edit.id);
      const res = applyReplaceDiffToParagraph(doc, parsed.part, pNode, newText, edit.comment, diffCtx, {
        keepEmptyParagraph: edit.keepEmptyParagraph,
      });
      if (res.kind === 'deleted_paragraph') stats.deletedParagraphs++;
      else if (res.kind === 'modified') stats.modifiedParagraphs++;
      continue;
    }

    if (mode === 'replace_diff') {
      if (typeof edit.newText !== 'string') {
        throw new Error(`replace_diff 缺少 newText: "${edit.id}"`);
      }
      const res = applyReplaceDiffToParagraph(doc, parsed.part, pNode, edit.newText, edit.comment, diffCtx, {
        keepEmptyParagraph: edit.keepEmptyParagraph,
      });
      if (res.kind === 'deleted_paragraph') stats.deletedParagraphs++;
      else if (res.kind === 'modified') stats.modifiedParagraphs++;
      continue;
    }

    if (mode === 'segments') {
      const { plainText, charRuns, defaultRPr } = buildCharRuns(pNode);
      const topNodesToRemove = [];
      for (const cr of charRuns) {
        if (!topNodesToRemove.includes(cr.topNode)) topNodesToRemove.push(cr.topNode);
      }
      const insertionPoint = topNodesToRemove.length > 0 ? topNodesToRemove[0] : null;
      const generatedNodes = [];

      if (!Array.isArray(edit.segments)) {
        throw new Error(`segments 模式缺少 segments 数组: "${edit.id}"`);
      }
      const normPlain = normalizeForMatch(plainText);
      let origCursor = 0;

      for (const seg of edit.segments) {
        if (typeof seg.keep === 'string' && seg.keep.length > 0) {
          const normKeep = normalizeForMatch(seg.keep);
          const foundIdx = normPlain.indexOf(normKeep, origCursor);
          if (foundIdx === -1) {
            throw new Error(
              `段落 "${edit.id}" 的 segments.keep 无法在原文游标(${origCursor})后匹配: ${JSON.stringify(seg.keep)}\n原文为: ${JSON.stringify(plainText)}\n提示: 请确保 keep+del 与原文完整对齐，或改用 replace_diff/replace_text 模式。`
            );
          }
          if (foundIdx > origCursor && edit.strictSegments !== false) {
            const skipped = plainText.slice(origCursor, foundIdx);
            if (skipped.trim().length > 0) {
              throw new Error(
                `段落 "${edit.id}" 的 segments 遗漏了原文片段 ${JSON.stringify(skipped)}（位于 ${JSON.stringify(seg.keep)} 之前），禁止无痕静默丢字！请放入 keep 或 del，或改用 replace_diff/replace_text。`
              );
            }
            const wsSlices = sliceByCharRuns(charRuns, defaultRPr, origCursor, foundIdx - origCursor);
            let wPos = origCursor;
            for (const ws of wsSlices) {
              generatedNodes.push(createRun(doc, plainText.slice(wPos, wPos + ws.len), ws.rPr, false));
              wPos += ws.len;
            }
          }
          origCursor = foundIdx;
          const actualText = plainText.slice(origCursor, origCursor + seg.keep.length);
          const slices = sliceByCharRuns(charRuns, defaultRPr, origCursor, seg.keep.length);
          let pos = 0;
          for (const s of slices) {
            const partText = actualText.slice(pos, pos + s.len);
            pos += s.len;
            const rPr = cloneRPrWithOverrides(doc, s.rPr, {
              bold: seg.bold,
              italics: seg.italics,
              underline: seg.underline,
            });
            generatedNodes.push(createRun(doc, partText, rPr, false));
          }
          origCursor += seg.keep.length;
        }

        if (typeof seg.del === 'string' && seg.del.length > 0) {
          const normDel = normalizeForMatch(seg.del);
          const foundIdx = normPlain.indexOf(normDel, origCursor);
          if (foundIdx === -1) {
            throw new Error(
              `段落 "${edit.id}" 的 segments.del 无法在原文游标(${origCursor})后匹配: ${JSON.stringify(seg.del)}\n原文为: ${JSON.stringify(plainText)}\n提示: 请确保 keep+del 与原文完整对齐，或改用 replace_diff/replace_text 模式。`
            );
          }
          if (foundIdx > origCursor && edit.strictSegments !== false) {
            const skipped = plainText.slice(origCursor, foundIdx);
            if (skipped.trim().length > 0) {
              throw new Error(
                `段落 "${edit.id}" 的 segments 遗漏了原文片段 ${JSON.stringify(skipped)}（位于 ${JSON.stringify(seg.del)} 之前），禁止无痕静默丢字！`
              );
            }
            const wsSlices = sliceByCharRuns(charRuns, defaultRPr, origCursor, foundIdx - origCursor);
            let wPos = origCursor;
            for (const ws of wsSlices) {
              generatedNodes.push(createRun(doc, plainText.slice(wPos, wPos + ws.len), ws.rPr, false));
              wPos += ws.len;
            }
          }
          origCursor = foundIdx;
          const actualDel = plainText.slice(origCursor, origCursor + seg.del.length);
          const slices = sliceByCharRuns(charRuns, defaultRPr, origCursor, seg.del.length);
          let pos = 0;
          const delRuns = [];
          for (const s of slices) {
            const partText = actualDel.slice(pos, pos + s.len);
            pos += s.len;
            const rPr = cloneRPrWithOverrides(doc, s.rPr, {
              bold: seg.bold,
              italics: seg.italics,
              underline: seg.underline,
            });
            delRuns.push(createRun(doc, partText, rPr, true));
          }
          generatedNodes.push(createTrackWrapper(doc, 'del', nextId(), author, isoDate, delRuns));
          origCursor += seg.del.length;
        }

        if (typeof seg.ins === 'string' && seg.ins.length > 0) {
          const base = getRPrAtOffset(charRuns, defaultRPr, origCursor);
          const rPr = cloneRPrWithOverrides(doc, base, {
            bold: seg.bold,
            italics: seg.italics,
            underline: seg.underline,
          });
          generatedNodes.push(
            createTrackWrapper(doc, 'ins', nextId(), author, isoDate, [createRun(doc, seg.ins, rPr, false)])
          );
        }
      }

      if (origCursor < plainText.length && edit.strictSegments !== false) {
        const trailing = plainText.slice(origCursor);
        if (trailing.trim().length > 0) {
          throw new Error(
            `段落 "${edit.id}" 的 segments 未覆盖段末原文 ${JSON.stringify(trailing)}，禁止无痕截断！请补充末尾 keep/del，或改用 replace_diff/replace_text 模式。`
          );
        }
        const wsSlices = sliceByCharRuns(charRuns, defaultRPr, origCursor, plainText.length - origCursor);
        let wPos = origCursor;
        for (const ws of wsSlices) {
          generatedNodes.push(createRun(doc, plainText.slice(wPos, wPos + ws.len), ws.rPr, false));
          wPos += ws.len;
        }
      }

      const firstInserted = generatedNodes[0] || null;
      const lastInserted = generatedNodes[generatedNodes.length - 1] || null;

      for (const node of generatedNodes) {
        if (insertionPoint) pNode.insertBefore(node, insertionPoint);
        else pNode.appendChild(node);
      }
      for (const oldNode of topNodesToRemove) {
        if (oldNode.parentNode === pNode) pNode.removeChild(oldNode);
      }

      if (edit.comment && String(edit.comment).trim()) {
        const endBefore = lastInserted ? lastInserted.nextSibling : null;
        maybeAddComment(parsed.part, doc, pNode, edit.comment, firstInserted, endBefore, commentIso);
      }
      stats.modifiedParagraphs++;
      continue;
    }

    throw new Error(`不支持的修订模式 "${mode}" (段落 "${edit.id}")`);
  }

  // Apply pre-matched globalReplacements with staggered timestamps
  for (let gIdx = 0; gIdx < pendingGlobalMatches.length; gIdx++) {
    const m = pendingGlobalMatches[gIdx];
    const slot = timeline[explicitEditsList.length + gIdx] || { revIso: anchorIsoDate, commentIso: anchorIsoDate };
    const grCtx = { author, isoDate: slot.revIso, commentIso: slot.commentIso, nextId, maybeAddComment };
    applyReplaceDiffToParagraph(m.doc, m.part, m.pNode, m.workingText, m.commentText, grCtx);
    stats.globalReplacementParagraphs++;
  }

  for (const [part, { origXml, doc }] of partState.entries()) {
    zip.file(part, preserveXmlDecl(origXml, serializer.serializeToString(doc)));
  }

  if (hasAnyComment) {
    const cOut = serializer.serializeToString(commentsDoc);
    zip.file(
      'word/comments.xml',
      commentsXmlOrig
        ? preserveXmlDecl(commentsXmlOrig, cOut)
        : preserveXmlDecl('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', cOut)
    );
    await ensureCommentsInfrastructure(zip, parser, serializer);
  }

  // Enable <w:trackRevisions/> in word/settings.xml by default so opening in Word shows active Track Changes
  if (editsSpec.trackRevisions !== false) {
    await ensureTrackRevisionsSetting(zip, parser, serializer, true);
  }

  stripOpcDirectoryEntries(zip);
  if (!dryRun) {
    const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
    fs.mkdirSync(path.dirname(path.resolve(outDocx)), { recursive: true });
    fs.writeFileSync(outDocx, outBuf);
  }

  if (cleanOutDocx) {
    const { residualCount } = await acceptRevisionsOnZip(zip, parser, serializer);
    stats.cleanResidualCount = residualCount;
    if (residualCount > 0) {
      throw new Error(`清洁稿自检失败：仍残留 ${residualCount} 个修订或批注节点`);
    }
    if (!dryRun) {
      stripOpcDirectoryEntries(zip);
      const cleanBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
      fs.mkdirSync(path.dirname(path.resolve(cleanOutDocx)), { recursive: true });
      fs.writeFileSync(cleanOutDocx, cleanBuf);
    }
  }

  if (dryRun) stats.dryRun = true;
  return stats;
}

function acceptRevisionsInXmlDoc(doc) {
  // 1. Handle table row revisions (<w:trPr><w:del/> or <w:ins/>)
  for (const tr of Array.from(doc.getElementsByTagNameNS(W_NS, 'tr'))) {
    const trPr = findFirstChild(tr, 'trPr');
    if (!trPr) continue;
    if (hasChildElement(trPr, 'del')) {
      const tbl = tr.parentNode;
      if (tbl) tbl.removeChild(tr);
      continue;
    }
    for (const ins of getChildElements(trPr, 'ins')) {
      trPr.removeChild(ins);
    }
  }

  // 2. Remove comment range markers & commentReference runs
  for (const tag of ['commentRangeStart', 'commentRangeEnd']) {
    for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, tag))) {
      if (el.parentNode) el.parentNode.removeChild(el);
    }
  }
  for (const ref of Array.from(doc.getElementsByTagNameNS(W_NS, 'commentReference'))) {
    const r = ref.parentNode;
    if (r) r.removeChild(ref);
    if (r && getLocalName(r) === 'r') {
      const remaining = getChildElements(r).filter((c) => getLocalName(c) !== 'rPr');
      if (remaining.length === 0 && r.parentNode) {
        r.parentNode.removeChild(r);
      }
    }
  }

  // 3. Remove move range bookmarks
  for (const tag of ['moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd']) {
    for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, tag))) {
      if (el.parentNode) el.parentNode.removeChild(el);
    }
  }

  // 4. Remove run-level / block-level <w:del> and <w:moveFrom> (excluding <w:pPr><w:rPr><w:del/> handled in step 6)
  for (const tag of ['del', 'moveFrom']) {
    let changed = true;
    while (changed) {
      changed = false;
      for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, tag))) {
        const parentLn = el.parentNode ? getLocalName(el.parentNode) : '';
        const grandLn = el.parentNode?.parentNode ? getLocalName(el.parentNode.parentNode) : '';
        if ((parentLn === 'rPr' && grandLn === 'pPr') || parentLn === 'trPr') continue;
        if (el.parentNode) {
          el.parentNode.removeChild(el);
          changed = true;
        }
      }
    }
  }

  // 5. Unwrap run-level / block-level <w:ins> and <w:moveTo> (and remove <w:pPr><w:rPr><w:ins/>)
  for (const tag of ['ins', 'moveTo']) {
    let changed = true;
    while (changed) {
      changed = false;
      for (const el of Array.from(doc.getElementsByTagNameNS(W_NS, tag))) {
        const parent = el.parentNode;
        if (!parent) continue;
        const parentLn = getLocalName(parent);
        const grandLn = parent.parentNode ? getLocalName(parent.parentNode) : '';
        if ((parentLn === 'rPr' && grandLn === 'pPr') || parentLn === 'trPr') {
          parent.removeChild(el);
          changed = true;
          continue;
        }
        while (el.firstChild) {
          parent.insertBefore(el.firstChild, el);
        }
        parent.removeChild(el);
        changed = true;
      }
    }
  }

  // 6. Handle deleted paragraph marks (<w:pPr><w:rPr><w:del/>) exactly as Microsoft Word does
  for (const p of Array.from(doc.getElementsByTagNameNS(W_NS, 'p'))) {
    if (!p.parentNode) continue;
    const pPr = findFirstChild(p, 'pPr');
    const pPrRPr = pPr ? findFirstChild(pPr, 'rPr') : null;
    const pDelMarks = pPrRPr ? getChildElements(pPrRPr, 'del') : [];
    if (pDelMarks.length === 0) continue;

    for (const dm of pDelMarks) pPrRPr.removeChild(dm);

    const contentChildren = [];
    for (let c = p.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && getLocalName(c) === 'pPr') continue;
      contentChildren.push(c);
    }

    const parent = p.parentNode;
    const parentIsTc = getLocalName(parent) === 'tc';

    // Find next element sibling
    let nextEl = p.nextSibling;
    while (nextEl && nextEl.nodeType !== 1) nextEl = nextEl.nextSibling;

    if (contentChildren.length === 0) {
      // Whole paragraph was deleted; remove <w:p>, unless it is the sole <w:p> inside a <w:tc>
      if (parentIsTc && getChildElements(parent, 'p').length <= 1) {
        if (pPr) {
          for (const np of getChildElements(pPr, 'numPr')) pPr.removeChild(np);
        }
      } else {
        parent.removeChild(p);
      }
    } else if (nextEl && getLocalName(nextEl) === 'p') {
      // Paragraph mark deleted to merge remaining content into the next paragraph
      const nextPPr = findFirstChild(nextEl, 'pPr');
      const insertRef = nextPPr ? nextPPr.nextSibling : nextEl.firstChild;
      for (const node of contentChildren) {
        if (insertRef) nextEl.insertBefore(node, insertRef);
        else nextEl.appendChild(node);
      }
      parent.removeChild(p);
    }
  }

  // 7. Strip formatting revision history (*PrChange) so new formatting stands cleanly
  for (const el of Array.from(doc.getElementsByTagName('*'))) {
    if (PROP_CHANGE_TAGS.has(getLocalName(el)) && el.parentNode) {
      el.parentNode.removeChild(el);
    }
  }
}

/**
 * Accepts all Word Track Changes (<w:ins>, <w:del>, paragraph/row marks, *PrChange)
 * and strips all comments on an already-loaded JSZip instance.
 */
async function acceptRevisionsOnZip(zip, parser, serializer) {
  const xmlParts = Object.keys(zip.files).filter((n) =>
    /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(n)
  );
  let residualCount = 0;

  for (const part of xmlParts) {
    const f = zip.file(part);
    if (!f) continue;
    const origXml = await f.async('string');
    const doc = parser.parseFromString(origXml, 'text/xml');
    acceptRevisionsInXmlDoc(doc);
    for (const tag of ['ins', 'del', 'commentRangeStart', 'commentRangeEnd', 'commentReference']) {
      residualCount += doc.getElementsByTagNameNS(W_NS, tag).length;
    }
    zip.file(part, preserveXmlDecl(origXml, serializer.serializeToString(doc)));
  }

  await removeCommentsInfrastructure(zip, parser, serializer);
  await ensureTrackRevisionsSetting(zip, parser, serializer, false);
  return { residualCount };
}

/**
 * Accepts all Word Track Changes (<w:ins>, <w:del>, paragraph/row marks, *PrChange)
 * and strips all comments, producing a 100% original-formatted Clean .docx.
 */
export async function acceptAllRevisions(inDocx, outCleanDocx) {
  const buf = fs.readFileSync(inDocx);
  const zip = await JSZip.loadAsync(buf);
  if (!zip.file('word/document.xml')) throw new Error('无效的 Word 文件：缺少 word/document.xml');

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  await acceptRevisionsOnZip(zip, parser, serializer);

  stripOpcDirectoryEntries(zip);
  const outBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.mkdirSync(path.dirname(path.resolve(outCleanDocx)), { recursive: true });
  fs.writeFileSync(outCleanDocx, outBuf);
}

async function extractMarkupFromZip(zip, sourceFile) {
  if (!zip.file('word/document.xml')) throw new Error('无效的 Word 文件：缺少 word/document.xml');

  const parser = new DOMParser();
  const commentsById = new Map();

  if (zip.file('word/comments.xml')) {
    const cXml = await zip.file('word/comments.xml').async('string');
    const cDoc = parser.parseFromString(cXml, 'text/xml');
    for (const cEl of Array.from(cDoc.getElementsByTagNameNS(W_NS, 'comment'))) {
      const id = getAttr(cEl, 'id');
      const author = getAttr(cEl, 'author') || 'Unknown';
      const date = getAttr(cEl, 'date') || '';
      const pTexts = getChildElements(cEl, 'p').map((p) => p.textContent || '');
      commentsById.set(id, {
        id,
        author,
        date,
        text: pTexts.join('\n').trim(),
        anchoredText: '',
        paragraphId: '',
      });
    }
  }

  const docXml = await zip.file('word/document.xml').async('string');
  const doc = parser.parseFromString(docXml, 'text/xml');
  const pNodes = Array.from(doc.getElementsByTagNameNS(W_NS, 'p'));

  const revisedParagraphs = [];
  let insCount = 0;
  let delCount = 0;

  for (let idx = 0; idx < pNodes.length; idx++) {
    const p = pNodes[idx];
    const pid = `word/document.xml#${idx}`;
    const rowInfo = getTableRowInfo(p);
    const trPr = rowInfo ? findFirstChild(rowInfo.tr, 'trPr') : null;
    const rowDeleted = Boolean(trPr && hasChildElement(trPr, 'del'));
    const rowInserted = Boolean(trPr && hasChildElement(trPr, 'ins'));

    const pPr = findFirstChild(p, 'pPr');
    const pPrRPr = pPr ? findFirstChild(pPr, 'rPr') : null;
    const paraDeleted = Boolean(pPrRPr && hasChildElement(pPrRPr, 'del'));
    const paraInserted = Boolean(pPrRPr && hasChildElement(pPrRPr, 'ins'));

    const activeComments = new Set();
    const paraComments = [];
    const authors = new Set();
    let hasTrackChange = rowDeleted || rowInserted || paraDeleted || paraInserted;
    let markupText = '';

    function appendAnchored(str) {
      for (const cid of activeComments) {
        const cObj = commentsById.get(cid);
        if (cObj) cObj.anchoredText += str;
      }
    }

    function walkP(node, mode = 'normal') {
      for (let c = node.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1) continue;
        const ln = getLocalName(c);
        if (ln === 'pPr' || ln === 'Fallback') continue;
        if (ln === 'commentRangeStart') {
          const cid = getAttr(c, 'id');
          activeComments.add(cid);
          const cObj = commentsById.get(cid);
          if (cObj && !cObj.paragraphId) cObj.paragraphId = pid;
          if (cObj && !paraComments.some((x) => x.id === cid)) paraComments.push(cObj);
          continue;
        }
        if (ln === 'commentRangeEnd') {
          activeComments.delete(getAttr(c, 'id'));
          continue;
        }
        if (ln === 'commentReference') {
          const cid = getAttr(c, 'id');
          const cObj = commentsById.get(cid);
          if (cObj && !cObj.paragraphId) cObj.paragraphId = pid;
          if (cObj && !paraComments.some((x) => x.id === cid)) paraComments.push(cObj);
          continue;
        }
        if (ln === 'ins' || ln === 'moveTo') {
          hasTrackChange = true;
          insCount++;
          const au = getAttr(c, 'author');
          if (au) authors.add(au);
          let inner = '';
          const prevMarkup = markupText;
          markupText = '';
          walkP(c, 'ins');
          inner = markupText;
          markupText = prevMarkup + (inner ? `{+${inner}+}` : '');
          continue;
        }
        if (ln === 'del' || ln === 'moveFrom') {
          hasTrackChange = true;
          delCount++;
          const au = getAttr(c, 'author');
          if (au) authors.add(au);
          const prevMarkup = markupText;
          markupText = '';
          walkP(c, 'del');
          const inner = markupText;
          markupText = prevMarkup + (inner ? `[-${inner}-]` : '');
          continue;
        }
        if (ln === 'r') {
          for (let rc = c.firstChild; rc; rc = rc.nextSibling) {
            if (rc.nodeType !== 1) continue;
            const rln = getLocalName(rc);
            if (rln === 't' || rln === 'delText') {
              const t = rc.textContent || '';
              markupText += t;
              if (mode !== 'del') appendAnchored(t);
            } else if (rln === 'tab') {
              markupText += '\t';
              if (mode !== 'del') appendAnchored('\t');
            } else if (rln === 'br') {
              const bt = getAttr(rc, 'type');
              if (bt !== 'page' && bt !== 'column') {
                markupText += '\n';
                if (mode !== 'del') appendAnchored('\n');
              }
            } else if (rln === 'commentReference') {
              const cid = getAttr(rc, 'id');
              const cObj = commentsById.get(cid);
              if (cObj && !cObj.paragraphId) cObj.paragraphId = pid;
              if (cObj && !paraComments.some((x) => x.id === cid)) paraComments.push(cObj);
            }
          }
          continue;
        }
        walkP(c, mode);
      }
    }

    walkP(p, 'normal');

    if ((hasTrackChange || paraComments.length > 0) && (markupText.trim() || paraComments.length > 0 || rowDeleted || paraDeleted)) {
      const flags = [];
      if (rowDeleted) flags.push('整行删除');
      if (rowInserted) flags.push('新增表行');
      if (paraDeleted && !rowDeleted) flags.push('整段删除');
      if (paraInserted && !rowInserted) flags.push('新增段落');

      revisedParagraphs.push({
        id: pid,
        inTable: Boolean(rowInfo),
        flags,
        authors: Array.from(authors),
        markup: markupText.trim(),
        commentIds: paraComments.map((c) => c.id),
      });
    }
  }

  const comments = Array.from(commentsById.values()).map((c) => ({
    ...c,
    anchoredText: c.anchoredText.trim(),
  }));

  return {
    sourceFile,
    summary: {
      insertions: insCount,
      deletions: delCount,
      comments: comments.length,
      revisedParagraphCount: revisedParagraphs.length,
    },
    comments,
    revisedParagraphs,
  };
}

/**
 * Extracts all existing Track Changes (<w:ins>, <w:del>, row revisions) and Word Comments
 * (with exact anchored text) from a counterparty/markup .docx into structured JSON + Markdown.
 */
export async function extractMarkupFromDocx(inDocx) {
  const buf = fs.readFileSync(inDocx);
  const zip = await JSZip.loadAsync(buf);
  return extractMarkupFromZip(zip, path.basename(inDocx));
}

function formatExtractedMarkupMarkdown(report) {
  const lines = [
    `# Word 修订痕迹与批注提取报告：\`${report.sourceFile}\``,
    '',
    `- **插入修订数 (\`<w:ins>\`)**：${report.summary.insertions}`,
    `- **删除修订数 (\`<w:del>\`)**：${report.summary.deletions}`,
    `- **批注总数 (\`comments.xml\`)**：${report.summary.comments}`,
    `- **涉及变动/批注段落数**：${report.summary.revisedParagraphCount}`,
    '',
    '> 图例：`[-删除内容-]` 表示删除线内容，`{+新增内容+}` 表示插入内容。',
    '',
  ];

  lines.push('## 一、 批注清单（Comments）', '');
  if (report.comments.length === 0) {
    lines.push('*(文档无批注)*', '');
  } else {
    lines.push('| 批注ID | 段落位置 | 作者 & 时间 | 锚定原文片段 | 批注内容 |', '|---|---|---|---|---|');
    const esc = (s) => String(s ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>');
    for (const c of report.comments) {
      const who = c.date ? `${c.author} (${c.date.slice(0, 10)})` : c.author;
      lines.push(`| #${c.id} | \`${c.paragraphId || '-'}\` | ${esc(who)} | ${esc(c.anchoredText || '(整段/光标锚定)')} | ${esc(c.text)} |`);
    }
    lines.push('');
  }

  lines.push('## 二、 含修订或批注的段落明细', '');
  if (report.revisedParagraphs.length === 0) {
    lines.push('*(文档无未接受的修订痕迹)*', '');
  } else {
    for (const rp of report.revisedParagraphs) {
      const meta = [
        rp.inTable ? '表格内' : '正文',
        ...rp.flags,
        rp.authors.length ? `修订人: ${rp.authors.join(', ')}` : '',
        rp.commentIds.length ? `关联批注: ${rp.commentIds.map((id) => `#${id}`).join(', ')}` : '',
      ]
        .filter(Boolean)
        .join(' | ');
      lines.push(`### \`${rp.id}\` (${meta})`, '');
      lines.push(rp.markup || '*(空段落标记变动)*', '');
    }
  }
  return lines.join('\n');
}

function printHelp() {
  console.log(`用法:
  node tools/docx-redline.mjs prep <原件.docx> [输出索引.md] [--toc-only]
  node tools/docx-redline.mjs slice <原件.docx> [--range "#10-#25,#40-#45"] [--grep "<regex>"] [--table <n>] [--context <k>] [--out <slice.md>]
  node tools/docx-redline.mjs inspect <原件.docx> [输出] [--headers] [--compact] [--md] [--toc-only]
  node tools/docx-redline.mjs apply <原件.docx> <edits.json> [<输出修订稿.docx>] [--clean <输出清洁稿.docx>] [--dry-run]
  node tools/docx-redline.mjs accept <修订稿.docx> <输出清洁稿.docx>
  node tools/docx-redline.mjs extract-markup <对方修改稿.docx> <输出报告.md> [--json <输出.json>]

说明:
  1. 在原始 .docx 底层 OOXML 中原位注入真实 Word 修订痕迹 (<w:ins>/<w:del>)、批注 (comments.xml) 并开启 <w:trackRevisions/>，
     100% 保留未改段落、所有表格、合并单元格、样式、字体、Logo、页眉页脚与自动编号。
  2. prep 子命令单遍生成含 TOC 章节骨架、双语双栏表标注、表格单元格短 ID、空单元格标识与内嵌批注/修订的紧凑单读索引；--toc-only 仅输出骨架。
  3. slice 子命令按短 ID 范围、正则匹配（含上下文）或表号提取局部切片，大幅降低长合同阅读开销。
  4. apply 支持 --dry-run 预检所有修改指令（批量收集所有错漏与候选片段）而不写出文件；通过 --clean 参数或 accept 子命令在内存直出 100% 原版式清洁稿并校验零残留。
  5. edits.json 支持短 ID（如 "#19"、"header1#0"）、顶层 globalReplacements 数组及以下操作模式:
     - replace_text:      { id, mode: "replace_text", find, replace, all?, occurrence?, optional?, exactWhitespace?, comment? } 或 { id, mode: "replace_text", replacements: [...], comment? } (零重写局部替换，默认支持弹性空白/软连字符回退匹配)
     - replace_diff:      { id, mode: "replace_diff", newText, comment? } (智能词/字级比对；newText 为 "" 时整段修订删除)
     - segments:          { id, mode: "segments", segments: [{keep?, del?, ins?, bold?, italics?, underline?}], comment? } (带防漏字校验)
     - comment_only:      { id, mode: "comment_only", comment, anchorText? } (可选 anchorText 精准锚定段内词句)
     - insert_after:      { id, mode: "insert_after", paragraphs: [{text?, segments?, boldPrefix?, styleFrom?, keepNumbering?, bold?}], comment? }
     - insert_before:     { id, mode: "insert_before", paragraphs: [...], comment? }
     - delete_paragraph:  { id, mode: "delete_paragraph", comment? } (原生段落删除标记，接受修订后不留空行或幽灵编号)
     - insert_row_after:  { id, mode: "insert_row_after", cells: ["列1", "列2", ...], comment? } (克隆原表格行列宽边框并标为新增行)
     - insert_row_before: { id, mode: "insert_row_before", cells: [...], comment? }
     - delete_row:        { id, mode: "delete_row", comment? } (原位标记删除整行表格)`);
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const rawArgs = process.argv.slice(2);
  if (rawArgs.length === 0 || rawArgs.includes('--help') || rawArgs.includes('-h')) {
    printHelp();
    process.exit(rawArgs.length === 0 ? 1 : 0);
  }

  const cmd = rawArgs[0];
  try {
    if (cmd === 'prep') {
      const tocOnly = rawArgs.includes('--toc-only');
      const pos = rawArgs.slice(1).filter((a) => !a.startsWith('--'));
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      const [inDocx, outMd] = pos;
      if (!fs.existsSync(inDocx)) {
        console.error(`错误: 找不到输入 Word 文件 "${inDocx}"`);
        process.exit(1);
      }
      const res = await prepDocxForReview(inDocx, outMd || null, { tocOnly });
      if (outMd) {
        console.log(
          `已生成单读合同索引${tocOnly ? ' (仅TOC骨架)' : ''} (${res.docParagraphCount} 正文段/${res.tableCount} 表格${res.bilingualTables.length > 0 ? `/双语双栏表 ${res.bilingualTables.length}` : ''}, 页眉页脚注释 ${res.extraParagraphCount} 段, 修订+${res.markupSummary.insertions}/-${res.markupSummary.deletions}, 批注${res.markupSummary.comments}条): ${outMd}`
        );
      } else {
        process.stdout.write(res.markdown);
      }
    } else if (cmd === 'slice') {
      let range = null;
      let grep = null;
      let table = null;
      let context = 1;
      let outMd = null;
      const pos = [];
      for (let i = 1; i < rawArgs.length; i++) {
        const a = rawArgs[i];
        if (a === '--range' && i + 1 < rawArgs.length) range = rawArgs[++i];
        else if (a === '--grep' && i + 1 < rawArgs.length) grep = rawArgs[++i];
        else if (a === '--table' && i + 1 < rawArgs.length) table = rawArgs[++i];
        else if (a === '--context' && i + 1 < rawArgs.length) context = Number(rawArgs[++i]);
        else if (a === '--out' && i + 1 < rawArgs.length) outMd = rawArgs[++i];
        else pos.push(a);
      }
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      const inDocx = pos[0];
      if (!outMd && pos[1]) outMd = pos[1];
      if (!fs.existsSync(inDocx)) {
        console.error(`错误: 找不到输入 Word 文件 "${inDocx}"`);
        process.exit(1);
      }
      const res = await sliceDocxForReview(inDocx, {
        range,
        grep,
        table,
        context,
        outMdPath: outMd || null,
      });
      if (outMd) {
        console.log(`已提取局部切片 (${res.matchedCount}/${res.paragraphCount} 段): ${outMd}`);
      } else {
        process.stdout.write(res.markdown);
      }
    } else if (cmd === 'inspect') {
      const includeHeadersFooters = rawArgs.includes('--headers');
      const compact = rawArgs.includes('--compact');
      const asMd = rawArgs.includes('--md');
      const tocOnly = rawArgs.includes('--toc-only');
      const pos = rawArgs
        .slice(1)
        .filter((a) => a !== '--headers' && a !== '--compact' && a !== '--md' && a !== '--toc-only');
      if (pos.length < 1) {
        printHelp();
        process.exit(1);
      }
      const [inDocx, outTarget] = pos;
      if (!fs.existsSync(inDocx)) {
        console.error(`错误: 找不到输入 Word 文件 "${inDocx}"`);
        process.exit(1);
      }
      if (asMd) {
        const res = await prepDocxForReview(inDocx, outTarget || null, { tocOnly });
        if (outTarget) {
          console.log(
            `已生成单读合同索引 (${res.docParagraphCount} 正文段/${res.tableCount} 表格, 批注${res.markupSummary.comments}条): ${outTarget}`
          );
        } else {
          process.stdout.write(res.markdown);
        }
      } else {
        const list = await inspectDocxParagraphs(inDocx, { includeHeadersFooters });
        let jsonStr;
        if (compact) {
          const compactList = list.map((it) => {
            const parsed = parseParagraphId(it.id);
            const obj = { id: formatShortParagraphId(it.part, parsed.index) };
            if (it.inTable) {
              obj.inTable = true;
              obj.tbl = it.tableIndex;
              obj.row = it.rowIndex;
              obj.col = it.cellIndex;
            }
            if (it.style) obj.style = it.style;
            if (it.numbered) obj.num = true;
            obj.text = it.text;
            return obj;
          });
          jsonStr = JSON.stringify(compactList);
        } else {
          jsonStr = JSON.stringify(list, null, 2);
        }
        if (outTarget) {
          fs.mkdirSync(path.dirname(path.resolve(outTarget)), { recursive: true });
          fs.writeFileSync(outTarget, jsonStr, 'utf8');
          console.log(`已提取 ${list.length} 个段落索引（含表格内段落）到: ${outTarget}`);
        } else {
          process.stdout.write(jsonStr + '\n');
        }
      }
    } else if (cmd === 'apply') {
      let cleanOutDocx = null;
      let dryRun = false;
      const pos = [];
      for (let i = 1; i < rawArgs.length; i++) {
        if (rawArgs[i] === '--clean' && i + 1 < rawArgs.length) {
          cleanOutDocx = rawArgs[++i];
        } else if (rawArgs[i] === '--dry-run') {
          dryRun = true;
        } else {
          pos.push(rawArgs[i]);
        }
      }
      if (pos.length < (dryRun ? 2 : 3)) {
        printHelp();
        process.exit(1);
      }
      const [inDocx, editsJsonPath, outDocx = null] = pos;
      if (!fs.existsSync(inDocx)) {
        console.error(`错误: 找不到输入 Word 文件 "${inDocx}"`);
        process.exit(1);
      }
      if (!fs.existsSync(editsJsonPath)) {
        console.error(`错误: 找不到修订指令文件 "${editsJsonPath}"`);
        process.exit(1);
      }
      const editsSpec = JSON.parse(fs.readFileSync(editsJsonPath, 'utf8'));
      const stats = await applyInPlaceRedlines(inDocx, editsSpec, outDocx, { cleanOutDocx, dryRun });
      if (dryRun) {
        console.log(
          `[DRY-RUN 预演校验通过] 未写入任何 .docx 文件 | 修改段落 ${stats.modifiedParagraphs} | 全局替换 ${stats.globalReplacementParagraphs} | 新增段落 ${stats.insertedParagraphs} | 删除段落 ${stats.deletedParagraphs} | 表行变动 ${stats.rowEdits} | 纯批注 ${stats.commentOnlyCount} | 预计新增批注 ${stats.totalComments} 条${cleanOutDocx ? ` | 模拟清洁稿零残留 (${stats.cleanResidualCount})` : ''}`
        );
      } else {
        console.log(`已生成原位保留版式修订批注稿: ${outDocx}`);
        if (cleanOutDocx) {
          console.log(`已同步生成 100% 原版式清洁稿: ${cleanOutDocx}`);
        }
        console.log(
          `[校验通过] 修改段落 ${stats.modifiedParagraphs} | 全局替换 ${stats.globalReplacementParagraphs} | 新增段落 ${stats.insertedParagraphs} | 删除段落 ${stats.deletedParagraphs} | 表行变动 ${stats.rowEdits} | 纯批注 ${stats.commentOnlyCount} | 新增批注总计 ${stats.totalComments} 条${cleanOutDocx ? ` | 清洁稿修订/批注零残留 (${stats.cleanResidualCount})` : ''}`
        );
      }
    } else if (cmd === 'accept') {
      const pos = rawArgs.slice(1);
      if (pos.length < 2) {
        printHelp();
        process.exit(1);
      }
      const [inDocx, outCleanDocx] = pos;
      if (!fs.existsSync(inDocx)) {
        console.error(`错误: 找不到输入修订稿文件 "${inDocx}"`);
        process.exit(1);
      }
      await acceptAllRevisions(inDocx, outCleanDocx);
      console.log(`已接受全部修订并清除批注，生成原版式清洁稿: ${outCleanDocx}`);
    } else if (cmd === 'extract-markup') {
      let jsonOut = null;
      const pos = [];
      for (let i = 1; i < rawArgs.length; i++) {
        if (rawArgs[i] === '--json' && rawArgs[i + 1]) {
          jsonOut = rawArgs[++i];
        } else {
          pos.push(rawArgs[i]);
        }
      }
      if (pos.length < 2) {
        printHelp();
        process.exit(1);
      }
      const [inDocx, outMd] = pos;
      if (!fs.existsSync(inDocx)) {
        console.error(`错误: 找不到输入 Word 文件 "${inDocx}"`);
        process.exit(1);
      }
      const report = await extractMarkupFromDocx(inDocx);
      const mdStr = formatExtractedMarkupMarkdown(report);
      fs.mkdirSync(path.dirname(path.resolve(outMd)), { recursive: true });
      fs.writeFileSync(outMd, mdStr, 'utf8');
      if (jsonOut) {
        fs.mkdirSync(path.dirname(path.resolve(jsonOut)), { recursive: true });
        fs.writeFileSync(jsonOut, JSON.stringify(report, null, 2), 'utf8');
      }
      console.log(
        `已提取修订与批注 (${report.summary.insertions} 处新增, ${report.summary.deletions} 处删除, ${report.summary.comments} 条批注): ${outMd}`
      );
    } else {
      console.error(`错误: 未知子命令 "${cmd}"`);
      printHelp();
      process.exit(1);
    }
  } catch (err) {
    console.error(`错误: 原位修订处理失败 — ${err.message}`);
    process.exit(1);
  }
}
