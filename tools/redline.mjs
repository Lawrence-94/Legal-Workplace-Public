#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import {
  AlignmentType,
  BorderStyle,
  CommentRangeEnd,
  CommentRangeStart,
  CommentReference,
  DeletedTextRun,
  Document,
  Footer,
  HeadingLevel,
  InsertedTextRun,
  LineRuleType,
  Packer,
  PageNumber,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  convertInchesToTwip,
} from 'docx';

import { buildStaggeredTimeline, formatBeijingTimestamp } from './docx-redline.mjs';

export { formatBeijingTimestamp };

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

function sanitizeXmlText(str) {
  return String(str ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '');
}

const STYLE_TO_HEADING = {
  heading1: HeadingLevel.HEADING_1,
  h1: HeadingLevel.HEADING_1,
  heading2: HeadingLevel.HEADING_2,
  h2: HeadingLevel.HEADING_2,
  heading3: HeadingLevel.HEADING_3,
  h3: HeadingLevel.HEADING_3,
  heading4: HeadingLevel.HEADING_4,
  h4: HeadingLevel.HEADING_4,
};

function makeInitials(author) {
  const parts = String(author || 'LB').trim().split(/[\s_]+/).filter(Boolean);
  if (parts.length >= 2) return (parts[0][0] + parts[1][0]).toUpperCase();
  return String(author || 'LB').slice(0, 2).toUpperCase();
}

function buildParagraphFromItem(item, ctx, spacingOverride = null) {
  const { author, initials, commentsList } = ctx;
  const pChildren = [];
  const hasComment = Boolean(item.comment && String(item.comment).trim());
  const hasRevisions =
    Array.isArray(item.segments) &&
    item.segments.some(
      (s) => (typeof s?.del === 'string' && s.del.length > 0) || (typeof s?.ins === 'string' && s.ins.length > 0)
    );
  const slot =
    hasComment || hasRevisions
      ? ctx.nextSlot()
      : { revIso: ctx.anchorIsoDate, commentIso: ctx.anchorIsoDate };
  const isoDate = slot.revIso;
  const commentDateObj = Object.assign(new Date(), { toISOString: () => slot.commentIso });
  const cid = hasComment ? ctx.commentId++ : null;

  if (hasComment) {
    pChildren.push(new CommentRangeStart(cid));
    const commentLines = sanitizeXmlText(item.comment).split(/\r?\n/);
    commentsList.push({
      id: cid,
      author,
      initials,
      date: commentDateObj,
      children: commentLines.map(
        (line) =>
          new Paragraph({
            children: [new TextRun({ text: line, font: FONT_CONFIG, size: 19 })],
          })
      ),
    });
  }

  if (Array.isArray(item.segments)) {
    for (const seg of item.segments) {
      const segBold = seg.bold !== undefined ? Boolean(seg.bold) : Boolean(item.bold);
      const segItalics = seg.italics !== undefined ? Boolean(seg.italics) : Boolean(item.italics);
      if (typeof seg.keep === 'string' && seg.keep.length > 0) {
        pChildren.push(
          new TextRun({
            text: sanitizeXmlText(seg.keep),
            font: FONT_CONFIG,
            bold: segBold,
            italics: segItalics,
          })
        );
      }
      if (typeof seg.del === 'string' && seg.del.length > 0) {
        pChildren.push(
          new DeletedTextRun({
            id: ctx.revId++,
            author,
            date: isoDate,
            text: sanitizeXmlText(seg.del),
            font: FONT_CONFIG,
            bold: segBold,
            italics: segItalics,
          })
        );
      }
      if (typeof seg.ins === 'string' && seg.ins.length > 0) {
        pChildren.push(
          new InsertedTextRun({
            id: ctx.revId++,
            author,
            date: isoDate,
            text: sanitizeXmlText(seg.ins),
            font: FONT_CONFIG,
            bold: segBold,
            italics: segItalics,
          })
        );
      }
    }
  } else if (typeof item.text === 'string') {
    pChildren.push(
      new TextRun({
        text: sanitizeXmlText(item.text),
        font: FONT_CONFIG,
        bold: Boolean(item.bold),
        italics: Boolean(item.italics),
      })
    );
  }

  if (hasComment) {
    pChildren.push(new CommentRangeEnd(cid));
    pChildren.push(new CommentReference(cid));
  }

  const styleKey = String(item.style || '').toLowerCase();
  const heading = STYLE_TO_HEADING[styleKey];
  return new Paragraph({
    heading,
    children: pChildren.length ? pChildren : [new TextRun({ text: '', font: FONT_CONFIG })],
    spacing: spacingOverride || { before: heading ? 180 : 0, after: 120, ...LINE_SPACING_1_5 },
  });
}

function buildTableFromSpec(tableSpec, ctx) {
  const borderSpec = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
  const cellBorders = { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec };
  const rows = [];

  for (let rIdx = 0; rIdx < (tableSpec.rows || []).length; rIdx++) {
    const rawRow = tableSpec.rows[rIdx];
    const rowCells = Array.isArray(rawRow) ? rawRow : rawRow.cells || [];
    const isRowHeader = Boolean(!Array.isArray(rawRow) && rawRow.header) || (rIdx === 0 && tableSpec.headerFirstRow !== false);

    const cells = rowCells.map((rawCell) => {
      const cellSpec = typeof rawCell === 'string' ? { text: rawCell } : (rawCell || { text: '' });
      const isHeaderCell = cellSpec.header !== undefined ? Boolean(cellSpec.header) : isRowHeader;
      const cellParagraphs = Array.isArray(cellSpec.paragraphs)
        ? cellSpec.paragraphs.map((p) => buildParagraphFromItem({ bold: isHeaderCell, ...p }, ctx, { after: 40, ...LINE_SPACING_1_5 }))
        : [buildParagraphFromItem({ bold: isHeaderCell, ...cellSpec }, ctx, { after: 40, ...LINE_SPACING_1_5 })];

      const fill = cellSpec.shading || (isHeaderCell ? 'EEF2F6' : undefined);
      return new TableCell({
        borders: cellBorders,
        columnSpan: cellSpec.colSpan > 1 ? cellSpec.colSpan : undefined,
        shading: fill ? { type: ShadingType.CLEAR, fill, color: 'auto' } : undefined,
        margins: { top: 80, bottom: 80, left: 100, right: 100 },
        children: cellParagraphs,
      });
    });

    rows.push(
      new TableRow({
        tableHeader: isRowHeader,
        children: cells,
      })
    );
  }

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows,
  });
}

function collectTimelineDescriptorsFromItems(items) {
  const out = [];
  const pushItem = (it, idxLabel) => {
    if (!it || typeof it !== 'object') return;
    const commentStr = it.comment ? String(it.comment).trim() : '';
    const hasRevisions =
      Array.isArray(it.segments) &&
      it.segments.some(
        (s) => (typeof s?.del === 'string' && s.del.length > 0) || (typeof s?.ins === 'string' && s.ins.length > 0)
      );
    if (commentStr || hasRevisions) {
      out.push({
        hasComment: Boolean(commentStr),
        commentLength: commentStr.length,
        explicitDate: it.date || null,
        explicitCommentDate: it.commentDate || null,
        seedText: `${idxLabel}|${commentStr.slice(0, 64)}`,
      });
    }
  };
  (items || []).forEach((item, bIdx) => {
    if (item && item.table) {
      (item.table.rows || []).forEach((rawRow, rIdx) => {
        const rowCells = Array.isArray(rawRow) ? rawRow : rawRow.cells || [];
        rowCells.forEach((rawCell, cIdx) => {
          const cellSpec = typeof rawCell === 'string' ? { text: rawCell } : rawCell || { text: '' };
          if (Array.isArray(cellSpec.paragraphs)) {
            cellSpec.paragraphs.forEach((p, pIdx) => pushItem(p, `t${bIdx}r${rIdx}c${cIdx}p${pIdx}`));
          } else {
            pushItem(cellSpec, `t${bIdx}r${rIdx}c${cIdx}`);
          }
        });
      });
    } else {
      pushItem(item, `b${bIdx}`);
    }
  });
  return out;
}

export async function generateRedlineDocx(spec, outputPath) {
  const author = String(spec.author || 'Public_Example_Reviewer');
  const initials = String(spec.initials || makeInitials(author));
  const dateMode = spec.dateMode === 'beijing-offset' ? 'beijing-offset' : 'beijing-wall-z';
  const anchorIsoDate = formatBeijingTimestamp(spec.date || null, dateMode);
  const items = spec.blocks || spec.paragraphs || [];
  const timeline = buildStaggeredTimeline(collectTimelineDescriptorsFromItems(items), spec.date || null, dateMode);
  let slotCursor = 0;

  const ctx = {
    author,
    initials,
    anchorIsoDate,
    nextSlot: () => timeline[slotCursor++] || { revIso: anchorIsoDate, commentIso: anchorIsoDate },
    revId: 1,
    commentId: 0,
    commentsList: [],
  };
  const docElements = [];

  for (const item of items) {
    if (item && item.table) {
      docElements.push(buildTableFromSpec(item.table, ctx));
      docElements.push(new Paragraph({ children: [], spacing: { after: 100, ...LINE_SPACING_1_5 } }));
    } else {
      docElements.push(buildParagraphFromItem(item, ctx));
    }
  }

  const doc = new Document({
    comments: ctx.commentsList.length > 0 ? { children: ctx.commentsList } : undefined,
    styles: {
      default: {
        document: {
          run: { font: FONT_CONFIG, size: 21 },
          paragraph: { spacing: { ...LINE_SPACING_1_5 } },
        },
        heading1: { run: { font: FONT_CONFIG, size: 30, bold: true, color: '1F3864' } },
        heading2: { run: { font: FONT_CONFIG, size: 25, bold: true, color: '1F3864' } },
        heading3: { run: { font: FONT_CONFIG, size: 22, bold: true, color: '2F5496' } },
        heading4: { run: { font: FONT_CONFIG, size: 21, bold: true, color: '2F5496' } },
      },
    },
    sections: [
      {
        properties: {
          page: {
            margin: {
              top: convertInchesToTwip(0.9),
              bottom: convertInchesToTwip(0.9),
              left: convertInchesToTwip(0.95),
              right: convertInchesToTwip(0.95),
            },
          },
        },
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
        children: docElements,
      },
    ],
  });

  const buf = await Packer.toBuffer(doc);
  fs.mkdirSync(path.dirname(path.resolve(outputPath)), { recursive: true });
  fs.writeFileSync(outputPath, buf);
}

function printHelp() {
  console.log(`用法: node tools/redline.mjs <spec.json> <输出.docx>

说明:
  根据 JSON 修订指令生成带真实 Word 修订痕迹 (<w:ins>/<w:del>) 与批注 (comments.xml) 的 .docx。
  无原始 .docx 时使用（若有原始 .docx，请优先使用 tools/docx-redline.mjs 原位修订）。
  spec.json 结构:
  {
    "author": "Legal Counsel",
    "date": "2026-11-23T10:00:00Z",
    "paragraphs": [
      { "text": "1. APPOINTMENT", "style": "Heading2" },
      {
        "segments": [
          { "keep": "Distributor shall " },
          { "del": "use best efforts" },
          { "ins": "use commercially reasonable efforts" }
        ],
        "comment": "🟠 中风险：best efforts 义务过重"
      },
      {
        "table": {
          "rows": [
            ["Col 1", { "segments": [{ "keep": "Price" }, { "del": "（USD）" }, { "ins": " (USD)" }] }],
            ["Item A", "100"]
          ]
        }
      }
    ]
  }`);
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.includes('--help') || args.includes('-h') || args.length < 2) {
    printHelp();
    process.exit(args.includes('--help') || args.includes('-h') ? 0 : 1);
  }
  const [specPath, outPath] = args;
  if (!fs.existsSync(specPath)) {
    console.error(`错误: 找不到修订指令文件 "${specPath}"`);
    process.exit(1);
  }
  try {
    const spec = JSON.parse(fs.readFileSync(specPath, 'utf8'));
    await generateRedlineDocx(spec, outPath);
    console.log(`已生成修订批注版 Word: ${outPath}`);
  } catch (err) {
    console.error(`错误: 生成修订稿失败 — ${err.message}`);
    process.exit(1);
  }
}
