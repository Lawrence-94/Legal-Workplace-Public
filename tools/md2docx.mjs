#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { marked } from 'marked';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  LevelFormat,
  LineRuleType,
  Packer,
  PageNumber,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  convertInchesToTwip,
} from 'docx';

function printHelp() {
  console.log(`用法: node tools/md2docx.mjs <输入.md> <输出.docx> [--title "文档标题"] [--landscape]

说明:
  将 Markdown 文件生成排版整洁的 Word (.docx) 文档（仅限报告/备忘录/对比表或无原件新拟文书；有原 .docx 合同严禁用本脚本生成清洁稿）。
  支持 H1-H4 标题、段落、加粗/斜体、行内代码、有序/无序列表及智能列宽表格；--landscape 生成横向 A4 宽表。`);
}

const FONT_CONFIG = {
  ascii: 'Times New Roman',
  hAnsi: 'Times New Roman',
  eastAsia: 'SimSun',
  cs: 'Times New Roman',
};

const LINE_SPACING_1_5 = {
  line: 360,
  lineRule: LineRuleType.AUTO,
};

function decodeHtmlEntities(str) {
  return String(str ?? '').replace(/&(amp|lt|gt|quot|apos|#39|nbsp|#(\d+)|#x([0-9a-fA-F]+));/g, (_, name, dec, hex) => {
    if (name === 'amp') return '&';
    if (name === 'lt') return '<';
    if (name === 'gt') return '>';
    if (name === 'quot') return '"';
    if (name === 'apos' || name === '#39') return "'";
    if (name === 'nbsp') return ' ';
    if (dec) return String.fromCodePoint(Number(dec));
    if (hex) return String.fromCodePoint(parseInt(hex, 16));
    return _;
  });
}

function sanitizeXmlText(str) {
  // Strip invalid XML 1.0 control chars except \t \n \r
  return decodeHtmlEntities(str).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
}

function inlineTokensToRuns(tokens, inherited = {}) {
  const runs = [];
  if (!Array.isArray(tokens)) return runs;

  for (const tok of tokens) {
    switch (tok.type) {
      case 'text':
      case 'escape': {
        if (tok.tokens && tok.tokens.length > 0) {
          runs.push(...inlineTokensToRuns(tok.tokens, inherited));
        } else {
          const text = sanitizeXmlText(tok.text);
          if (text) {
            runs.push(new TextRun({ text, font: FONT_CONFIG, ...inherited }));
          }
        }
        break;
      }
      case 'strong':
        runs.push(...inlineTokensToRuns(tok.tokens, { ...inherited, bold: true }));
        break;
      case 'em':
        runs.push(...inlineTokensToRuns(tok.tokens, { ...inherited, italics: true }));
        break;
      case 'del':
        runs.push(...inlineTokensToRuns(tok.tokens, { ...inherited, strike: true }));
        break;
      case 'codespan':
        runs.push(
          new TextRun({
            text: sanitizeXmlText(tok.text),
            font: FONT_CONFIG,
            ...inherited,
          })
        );
        break;
      case 'link': {
        const inner = tok.tokens?.length
          ? inlineTokensToRuns(tok.tokens, { ...inherited, underline: {}, color: '0563C1' })
          : [new TextRun({ text: sanitizeXmlText(tok.text || tok.href), font: FONT_CONFIG, ...inherited, underline: {}, color: '0563C1' })];
        runs.push(...inner);
        break;
      }
      case 'br':
        runs.push(new TextRun({ text: '', break: 1 }));
        break;
      case 'html': {
        const stripped = sanitizeXmlText(tok.text).replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '');
        if (stripped) runs.push(new TextRun({ text: stripped, font: FONT_CONFIG, ...inherited }));
        break;
      }
      default: {
        const text = sanitizeXmlText(tok.text ?? tok.raw ?? '');
        if (text) runs.push(new TextRun({ text, font: FONT_CONFIG, ...inherited }));
      }
    }
  }
  return runs;
}

const HEADING_MAP = {
  1: HeadingLevel.HEADING_1,
  2: HeadingLevel.HEADING_2,
  3: HeadingLevel.HEADING_3,
  4: HeadingLevel.HEADING_4,
  5: HeadingLevel.HEADING_4,
  6: HeadingLevel.HEADING_4,
};

const CALLOUT_STYLES = {
  IMPORTANT: { label: '重要提示', color: '1F3864', border: '1F3864', fill: 'F2F5F9' },
  WARNING: { label: '风险警示', color: 'C00000', border: 'C00000', fill: 'FDF2F2' },
  CAUTION: { label: '高危警示', color: '9C0006', border: '9C0006', fill: 'FDF2F2' },
  TIP: { label: '实务建议', color: '2E7D32', border: '2E7D32', fill: 'F3F9F4' },
  NOTE: { label: '说明', color: '2F5496', border: '2F5496', fill: 'F2F5F9' },
};
const DEFAULT_QUOTE_STYLE = { border: '8FAADC', fill: 'F6F8FA' };
const CALLOUT_TAG_RE = /^\s*\[!(IMPORTANT|WARNING|CAUTION|TIP|NOTE)\](?:[ \t]*\r?\n\s*|[ \t]+|$)/i;

function stripLeadingCalloutFromSubtokens(subtokens) {
  const out = subtokens.map((t) => ({ ...t }));
  while (out.length > 0) {
    const head = out[0];
    if (head.type === 'text' || head.type === 'escape') {
      const txt = String(head.text ?? '');
      const m = txt.match(CALLOUT_TAG_RE);
      if (m) {
        const rem = txt.slice(m[0].length);
        if (rem) {
          head.text = rem;
          if (Array.isArray(head.tokens)) head.tokens = stripLeadingCalloutFromSubtokens(head.tokens);
        } else {
          out.shift();
        }
        return out;
      }
    }
    break;
  }
  return out;
}

function stripCalloutPrefixFromInlineTokens(inlineTokens) {
  if (!Array.isArray(inlineTokens) || inlineTokens.length === 0) {
    return { tag: null, tokens: inlineTokens || [] };
  }
  const cloned = inlineTokens.map((t) => ({ ...t }));
  const first = cloned[0];
  if (first && (first.type === 'text' || first.type === 'escape')) {
    const rawText = String(first.text ?? '');
    const m = rawText.match(CALLOUT_TAG_RE);
    if (m) {
      const tag = m[1].toUpperCase();
      const rest = rawText.slice(m[0].length);
      if (rest) {
        first.text = rest;
        if (Array.isArray(first.tokens)) {
          first.tokens = stripLeadingCalloutFromSubtokens(first.tokens);
        }
      } else {
        cloned.shift();
        while (cloned.length > 0 && cloned[0].type === 'br') {
          cloned.shift();
        }
      }
      return { tag, tokens: cloned };
    }
  }
  return { tag: null, tokens: cloned };
}

function prepareBlockquote(tok) {
  const rawTokens = Array.isArray(tok.tokens) ? tok.tokens : [];
  const firstNonSpaceIdx = rawTokens.findIndex((t) => t.type !== 'space');
  let callout = null;
  const cleanedTokens = rawTokens.map((t) => ({ ...t }));

  if (firstNonSpaceIdx !== -1) {
    const firstTok = cleanedTokens[firstNonSpaceIdx];
    if (firstTok.type === 'paragraph' || firstTok.type === 'text') {
      const fromInline = stripCalloutPrefixFromInlineTokens(firstTok.tokens);
      if (fromInline.tag) {
        callout = CALLOUT_STYLES[fromInline.tag] || null;
        firstTok.tokens = fromInline.tokens;
        firstTok.text = String(firstTok.text ?? '').replace(CALLOUT_TAG_RE, '');
        if (firstTok.tokens.length === 0 && !firstTok.text.trim()) {
          cleanedTokens.splice(firstNonSpaceIdx, 1);
        }
      } else if (typeof firstTok.text === 'string') {
        const m = firstTok.text.match(CALLOUT_TAG_RE);
        if (m) {
          callout = CALLOUT_STYLES[m[1].toUpperCase()] || null;
          firstTok.text = firstTok.text.slice(m[0].length);
          if (!firstTok.text.trim() && (!firstTok.tokens || firstTok.tokens.length === 0)) {
            cleanedTokens.splice(firstNonSpaceIdx, 1);
          }
        }
      }
    }
  } else if (typeof tok.text === 'string') {
    const m = tok.text.match(CALLOUT_TAG_RE);
    if (m) {
      callout = CALLOUT_STYLES[m[1].toUpperCase()] || null;
    }
  }
  return { callout, tokens: cleanedTokens };
}

function makeQuoteParagraphProps(quoteCtx) {
  if (!quoteCtx) return {};
  return {
    indent: { left: quoteCtx.indentTwips },
    border: {
      left: {
        color: quoteCtx.borderColor,
        style: BorderStyle.SINGLE,
        size: quoteCtx.borderSize,
        space: 10,
      },
    },
    shading: { type: ShadingType.CLEAR, fill: quoteCtx.fill, color: 'auto' },
  };
}

function buildBadgeRuns(badge, hasBodyRuns) {
  const runs = [
    new TextRun({
      text: `【${badge.label}】`,
      font: FONT_CONFIG,
      bold: true,
      color: badge.color,
    }),
  ];
  if (hasBodyRuns) {
    runs.push(new TextRun({ text: ' ', font: FONT_CONFIG }));
  }
  return runs;
}

function convertListItems(items, ordered, level = 0, listInstanceId = 1, state, quoteCtx = null) {
  const out = [];
  for (const item of items) {
    const inlineRuns = [];
    const nestedBlocks = [];

    for (const child of item.tokens || []) {
      if (child.type === 'text') {
        if (child.tokens) {
          inlineRuns.push(...inlineTokensToRuns(child.tokens));
        } else {
          inlineRuns.push(new TextRun({ text: sanitizeXmlText(child.text), font: FONT_CONFIG }));
        }
      } else if (child.type === 'paragraph') {
        if (inlineRuns.length === 0) {
          inlineRuns.push(...inlineTokensToRuns(child.tokens));
        } else {
          nestedBlocks.push(...tokensToDocxElements([child], state, quoteCtx));
        }
      } else if (child.type === 'list') {
        nestedBlocks.push(
          ...convertListItems(child.items, child.ordered, Math.min(level + 1, 3), listInstanceId + 1, state, quoteCtx)
        );
      } else {
        nestedBlocks.push(...tokensToDocxElements([child], state, quoteCtx));
      }
    }

    const prefix = item.task ? (item.checked ? '[x] ' : '[ ] ') : '';
    if (prefix) {
      inlineRuns.unshift(new TextRun({ text: prefix, font: FONT_CONFIG }));
    }

    const extraProps = quoteCtx
      ? {
          border: makeQuoteParagraphProps(quoteCtx).border,
          shading: makeQuoteParagraphProps(quoteCtx).shading,
          indent: {
            left: convertInchesToTwip(0.28 + 0.35 + level * 0.3),
            hanging: convertInchesToTwip(ordered ? 0.22 : 0.18),
          },
        }
      : {};

    out.push(
      new Paragraph({
        children: inlineRuns.length ? inlineRuns : [new TextRun({ text: '', font: FONT_CONFIG })],
        numbering: ordered
          ? { reference: 'legal-ordered', level, instance: listInstanceId }
          : { reference: 'legal-bullet', level },
        spacing: { after: 80, ...LINE_SPACING_1_5 },
        ...extraProps,
      })
    );
    out.push(...nestedBlocks);
  }
  return out;
}

function tokensToDocxElements(tokens, state, quoteCtx = null) {
  const elements = [];
  const { isLandscape } = state;

  for (const tok of tokens) {
    switch (tok.type) {
      case 'space':
        break;
      case 'heading': {
        const level = HEADING_MAP[tok.depth] || HeadingLevel.HEADING_4;
        if (!state.docTitle && tok.depth === 1) {
          state.docTitle = sanitizeXmlText(tok.text);
        }
        elements.push(
          new Paragraph({
            heading: level,
            children: inlineTokensToRuns(tok.tokens),
            spacing: { before: tok.depth === 1 ? 240 : 180, after: 100, ...LINE_SPACING_1_5 },
            ...(quoteCtx ? makeQuoteParagraphProps(quoteCtx) : {}),
          })
        );
        break;
      }
      case 'paragraph': {
        let runs = inlineTokensToRuns(tok.tokens);
        if (runs.length === 0 && tok.text && (!tok.tokens || tok.tokens.length === 0)) {
          const cleanTxt = sanitizeXmlText(tok.text);
          if (cleanTxt) runs = [new TextRun({ text: cleanTxt, font: FONT_CONFIG })];
        }
        if (quoteCtx?.badgePending && quoteCtx.badge) {
          const badgeRuns = buildBadgeRuns(quoteCtx.badge, runs.length > 0);
          runs = [...badgeRuns, ...runs];
          quoteCtx.badgePending = false;
        }
        elements.push(
          new Paragraph({
            children: runs.length ? runs : [new TextRun({ text: '', font: FONT_CONFIG })],
            spacing: { after: 120, ...LINE_SPACING_1_5 },
            ...(quoteCtx ? makeQuoteParagraphProps(quoteCtx) : {}),
          })
        );
        break;
      }
      case 'blockquote': {
        const { callout, tokens: strippedTokens } = prepareBlockquote(tok);
        const childQuoteCtx = {
          borderColor: callout ? callout.border : DEFAULT_QUOTE_STYLE.border,
          borderSize: callout ? 18 : 12,
          fill: callout ? callout.fill : DEFAULT_QUOTE_STYLE.fill,
          indentTwips: convertInchesToTwip(0.28),
          badge: callout ? { label: callout.label, color: callout.color } : null,
          badgePending: Boolean(callout),
        };
        const inner = tokensToDocxElements(strippedTokens, state, childQuoteCtx);
        if (inner.length === 0) {
          const fallbackText = sanitizeXmlText(String(tok.text ?? '').replace(CALLOUT_TAG_RE, '')).trim();
          const runs = [];
          if (childQuoteCtx.badgePending && childQuoteCtx.badge) {
            runs.push(...buildBadgeRuns(childQuoteCtx.badge, Boolean(fallbackText)));
            childQuoteCtx.badgePending = false;
          }
          if (fallbackText) {
            runs.push(
              new TextRun({
                text: fallbackText,
                font: FONT_CONFIG,
                italics: !callout,
              })
            );
          }
          if (runs.length > 0) {
            elements.push(
              new Paragraph({
                children: runs,
                spacing: { after: 120, ...LINE_SPACING_1_5 },
                ...makeQuoteParagraphProps(childQuoteCtx),
              })
            );
          }
        } else {
          if (childQuoteCtx.badgePending && childQuoteCtx.badge) {
            elements.push(
              new Paragraph({
                children: buildBadgeRuns(childQuoteCtx.badge, false),
                spacing: { after: 80, ...LINE_SPACING_1_5 },
                ...makeQuoteParagraphProps(childQuoteCtx),
              })
            );
            childQuoteCtx.badgePending = false;
          }
          for (const el of inner) {
            elements.push(el);
          }
        }
        break;
      }
      case 'list': {
        if (quoteCtx?.badgePending && quoteCtx.badge) {
          elements.push(
            new Paragraph({
              children: buildBadgeRuns(quoteCtx.badge, false),
              spacing: { after: 80, ...LINE_SPACING_1_5 },
              ...makeQuoteParagraphProps(quoteCtx),
            })
          );
          quoteCtx.badgePending = false;
        }
        const inst = tok.ordered ? state.orderedInstanceCounter++ : 1;
        elements.push(...convertListItems(tok.items, tok.ordered, 0, inst, state, quoteCtx));
        break;
      }
      case 'table': {
        const rows = [];
        const borderSpec = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
        const cellBorders = { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec };

        const colCount = Math.max(
          tok.header?.length || 0,
          ...(tok.rows || []).map((r) => r.length)
        );
        const totalTwips = isLandscape ? 14678 : 9170;

        function visualLen(str) {
          let n = 0;
          for (const ch of String(str ?? '')) {
            n += ch.charCodeAt(0) > 0xff ? 2 : 1;
          }
          return n;
        }

        let columnWidths;
        if (colCount > 0) {
          const weights = new Array(colCount).fill(4);
          for (let c = 0; c < colCount; c++) {
            const hLen = visualLen(tok.header?.[c]?.text || '');
            const bLens = (tok.rows || []).map((r) => visualLen(r[c]?.text || '')).sort((a, b) => a - b);
            const p75 = bLens.length > 0 ? bLens[Math.min(bLens.length - 1, Math.floor(bLens.length * 0.75))] : 0;
            const rep = Math.max(hLen + 2, Math.min(p75, 120));
            weights[c] = Math.max(6, Math.round(Math.pow(rep, 0.72) * 3));
          }
          const sumW = weights.reduce((a, b) => a + b, 0) || 1;
          const minCol = Math.min(Math.floor(totalTwips / colCount), Math.max(680, Math.floor(totalTwips * 0.06)));
          columnWidths = weights.map((w) => Math.max(minCol, Math.round((w / sumW) * totalTwips)));
          const diffTwips = totalTwips - columnWidths.reduce((a, b) => a + b, 0);
          let widestIdx = 0;
          for (let c = 1; c < colCount; c++) {
            if (columnWidths[c] > columnWidths[widestIdx]) widestIdx = c;
          }
          columnWidths[widestIdx] = Math.max(minCol, columnWidths[widestIdx] + diffTwips);
        }

        if (tok.header && tok.header.length > 0) {
          rows.push(
            new TableRow({
              tableHeader: true,
              cantSplit: true,
              children: tok.header.map(
                (cell, cIdx) =>
                  new TableCell({
                    width: columnWidths ? { size: columnWidths[cIdx], type: WidthType.DXA } : undefined,
                    borders: cellBorders,
                    shading: { type: ShadingType.CLEAR, fill: 'EEF2F6', color: 'auto' },
                    margins: { top: 80, bottom: 80, left: 100, right: 100 },
                    children: [
                      new Paragraph({
                        children: inlineTokensToRuns(cell.tokens, { bold: true }),
                        spacing: { after: 40, ...LINE_SPACING_1_5 },
                      }),
                    ],
                  })
              ),
            })
          );
        }

        const bodyRows = tok.rows || [];
        for (let rIdx = 0; rIdx < bodyRows.length; rIdx++) {
          const row = bodyRows[rIdx];
          const isZebra = rIdx % 2 === 1;
          rows.push(
            new TableRow({
              cantSplit: true,
              children: row.map(
                (cell, cIdx) =>
                  new TableCell({
                    width: columnWidths ? { size: columnWidths[cIdx], type: WidthType.DXA } : undefined,
                    borders: cellBorders,
                    shading: isZebra ? { type: ShadingType.CLEAR, fill: 'F9FAFC', color: 'auto' } : undefined,
                    margins: { top: 80, bottom: 80, left: 100, right: 100 },
                    children: [
                      new Paragraph({
                        children: inlineTokensToRuns(cell.tokens),
                        spacing: { after: 40, ...LINE_SPACING_1_5 },
                      }),
                    ],
                  })
              ),
            })
          );
        }

        if (rows.length > 0) {
          elements.push(
            new Table({
              width: { size: totalTwips, type: WidthType.DXA },
              columnWidths,
              rows,
            })
          );
          elements.push(new Paragraph({ children: [], spacing: { after: 100 } }));
        }
        break;
      }
      case 'code': {
        const lines = sanitizeXmlText(tok.text).split(/\r?\n/);
        for (const line of lines) {
          elements.push(
            new Paragraph({
              children: [
                new TextRun({
                  text: line || ' ',
                  font: FONT_CONFIG,
                  size: 19,
                }),
              ],
              shading: { type: ShadingType.CLEAR, fill: 'F5F5F5', color: 'auto' },
              indent: { left: convertInchesToTwip(0.2) },
              spacing: { after: 40, ...LINE_SPACING_1_5 },
            })
          );
        }
        break;
      }
      case 'hr': {
        elements.push(
          new Paragraph({
            border: { bottom: { color: 'CCCCCC', style: BorderStyle.SINGLE, size: 6, space: 4 } },
            spacing: { before: 100, after: 120 },
          })
        );
        break;
      }
      default: {
        if (tok.raw?.trim()) {
          elements.push(
            new Paragraph({
              children: [new TextRun({ text: sanitizeXmlText(tok.raw.trim()), font: FONT_CONFIG })],
              spacing: { after: 120, ...LINE_SPACING_1_5 },
            })
          );
        }
      }
    }
  }
  return elements;
}

export async function convertMdToDocx(inputPath, outputPath, { title = '', landscape = false } = {}) {
  if (!fs.existsSync(inputPath)) {
    throw new Error(`找不到输入文件 "${inputPath}"`);
  }
  const mdText = fs.readFileSync(inputPath, 'utf8');
  const tokens = marked.lexer(mdText);
  const state = {
    docTitle: title || '',
    isLandscape: Boolean(landscape),
    orderedInstanceCounter: 1,
  };
  const children = tokensToDocxElements(tokens, state);
  const finalTitle = state.docTitle;
  const isLandscape = state.isLandscape;

  const numbering = {
    config: [
      {
        reference: 'legal-bullet',
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: '\u2022', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: convertInchesToTwip(0.35), hanging: convertInchesToTwip(0.18) } } } },
          { level: 1, format: LevelFormat.BULLET, text: '\u25E6', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: convertInchesToTwip(0.65), hanging: convertInchesToTwip(0.18) } } } },
          { level: 2, format: LevelFormat.BULLET, text: '\u25AA', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: convertInchesToTwip(0.95), hanging: convertInchesToTwip(0.18) } } } },
        ],
      },
      {
        reference: 'legal-ordered',
        levels: [
          { level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: convertInchesToTwip(0.35), hanging: convertInchesToTwip(0.22) } } } },
          { level: 1, format: LevelFormat.LOWER_LETTER, text: '(%2)', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: convertInchesToTwip(0.65), hanging: convertInchesToTwip(0.22) } } } },
          { level: 2, format: LevelFormat.LOWER_ROMAN, text: '%3.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: convertInchesToTwip(0.95), hanging: convertInchesToTwip(0.22) } } } },
        ],
      },
    ],
  };

  const doc = new Document({
    numbering,
    styles: {
      default: {
        document: {
          run: { font: FONT_CONFIG, size: 21 },
          paragraph: { spacing: { ...LINE_SPACING_1_5 } },
        },
        heading1: {
          run: { font: FONT_CONFIG, size: 32, bold: true, color: '1F3864' },
        },
        heading2: {
          run: { font: FONT_CONFIG, size: 26, bold: true, color: '1F3864' },
        },
        heading3: {
          run: { font: FONT_CONFIG, size: 23, bold: true, color: '2F5496' },
        },
        heading4: {
          run: { font: FONT_CONFIG, size: 21, bold: true, color: '2F5496' },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: 11906,
              height: 16838,
              orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: {
              top: convertInchesToTwip(isLandscape ? 0.75 : 0.9),
              bottom: convertInchesToTwip(isLandscape ? 0.75 : 0.9),
              left: convertInchesToTwip(isLandscape ? 0.75 : 0.95),
              right: convertInchesToTwip(isLandscape ? 0.75 : 0.95),
            },
          },
        },
        headers: finalTitle
          ? {
              default: new Header({
                children: [
                  new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: finalTitle, font: FONT_CONFIG, size: 17, color: '7F7F7F' })],
                  }),
                ],
              }),
            }
          : undefined,
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({ text: 'Page ', font: FONT_CONFIG, size: 17, color: '7F7F7F' }),
                  new TextRun({ children: [PageNumber.CURRENT], font: FONT_CONFIG, size: 17, color: '7F7F7F' }),
                  new TextRun({ text: ' / ', font: FONT_CONFIG, size: 17, color: '7F7F7F' }),
                  new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT_CONFIG, size: 17, color: '7F7F7F' }),
                ],
              }),
            ],
          }),
        },
        children,
      },
    ],
  });

  const buf = await Packer.toBuffer(doc);
  fs.mkdirSync(path.dirname(path.resolve(outputPath)), { recursive: true });
  fs.writeFileSync(outputPath, buf);
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.includes('--help') || args.includes('-h') || args.length < 2) {
    printHelp();
    process.exit(args.includes('--help') || args.includes('-h') ? 0 : 1);
  }

  let inputPath = null;
  let outputPath = null;
  let docTitle = '';
  let isLandscape = false;

  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--title' && i + 1 < args.length) {
      docTitle = args[++i];
    } else if (args[i] === '--landscape') {
      isLandscape = true;
    } else if (!inputPath) {
      inputPath = args[i];
    } else if (!outputPath) {
      outputPath = args[i];
    }
  }

  if (!inputPath || !outputPath) {
    printHelp();
    process.exit(1);
  }

  try {
    await convertMdToDocx(inputPath, outputPath, { title: docTitle, landscape: isLandscape });
    console.log(`已生成 Word 文档: ${outputPath}`);
  } catch (err) {
    console.error(`错误: 生成 Word 文档失败 — ${err.message}`);
    process.exit(1);
  }
}
