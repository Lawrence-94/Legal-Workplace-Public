#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { diffArrays } from 'diff';
import {
  acceptAllRevisions,
  applyInPlaceRedlines,
  computeSmartDiff,
  formatBeijingTimestamp,
  inspectDocxParagraphs,
} from './docx-redline.mjs';
import { generateRedlineDocx } from './redline.mjs';

function printHelp() {
  console.log(`用法: node tools/compare.mjs <旧版.docx|md> <新版.docx|md> <输出差异.md> [--docx <输出修订稿.docx>] [--clean <输出清洁稿.docx>]

说明:
  逐段对齐两份合同/文档（支持 .docx 或 .md，含 Word 页眉、页脚、脚注与尾注），输出结构化差异 Markdown 表格。
  可选 --docx 参数同步生成带 Word 修订痕迹的差异对照文件（及可选 --clean 清洁稿）：
  当 <旧版> 为 .docx 时，优先在旧版 .docx 底层原位生成保留 100% 原版式（字体、页眉 Logo、表格整行增删、编号）的修订稿与清洁稿；
  若无原件 .docx 基底或发生跨部件新增结构重排，自动降级为标准版式并同样确保 --clean 清洁稿完整输出。`);
}

const args = process.argv.slice(2);
if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
  printHelp();
  process.exit(args.length === 0 ? 1 : 0);
}

let docxOut = null;
let cleanOut = null;
const posArgs = [];
for (let i = 0; i < args.length; i++) {
  if (args[i] === '--docx' && i + 1 < args.length) {
    docxOut = args[++i];
  } else if (args[i] === '--clean' && i + 1 < args.length) {
    cleanOut = args[++i];
  } else {
    posArgs.push(args[i]);
  }
}

if (posArgs.length < 3) {
  printHelp();
  process.exit(1);
}

const [oldPath, newPath, outMdPath] = posArgs;
for (const p of [oldPath, newPath]) {
  if (!fs.existsSync(p)) {
    console.error(`错误: 找不到文件 "${p}"`);
    process.exit(1);
  }
}

function makeRowKey(it) {
  if (!it.inTable || it.tableIndex === undefined || it.rowIndex === undefined || it.rowIndex < 0) return null;
  return `${it.part}#tbl${it.tableIndex}#row${it.rowIndex}`;
}

function formatPartLabel(part) {
  if (!part || part === 'word/document.xml' || part === 'text') return '正文';
  const hm = part.match(/^word\/header(\d*)\.xml$/i);
  if (hm) return `页眉${hm[1] ? ` #${hm[1]}` : ''}`;
  const fm = part.match(/^word\/footer(\d*)\.xml$/i);
  if (fm) return `页脚${fm[1] ? ` #${fm[1]}` : ''}`;
  if (part === 'word/footnotes.xml') return '脚注';
  if (part === 'word/endnotes.xml') return '尾注';
  return part;
}

function partSortRank(part) {
  if (/^word\/header\d*\.xml$/i.test(part)) return `1_${part}`;
  if (part === 'word/document.xml' || part === 'text') return `2_${part}`;
  if (/^word\/footer\d*\.xml$/i.test(part)) return `3_${part}`;
  if (part === 'word/footnotes.xml') return `4_${part}`;
  if (part === 'word/endnotes.xml') return `5_${part}`;
  return `9_${part}`;
}

async function loadParagraphItems(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.docx') {
    const items = await inspectDocxParagraphs(filePath, {
      includeHeadersFooters: true,
      includeNotes: true,
    });
    return items
      .map((it) => {
        const item = {
          id: it.id,
          part: it.part || 'word/document.xml',
          inTable: Boolean(it.inTable),
          tableIndex: it.tableIndex ?? -1,
          rowIndex: it.rowIndex ?? -1,
          cellIndex: it.cellIndex ?? -1,
          colCount: it.colCount ?? 0,
          rawText: it.text,
          normText: it.text.trim(),
        };
        item.rowKey = makeRowKey(item);
        return item;
      })
      .filter((it) => it.normText.length > 0);
  }
  const text = fs.readFileSync(filePath, 'utf8');
  return text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean)
    .map((t) => ({
      id: null,
      part: 'text',
      inTable: false,
      tableIndex: -1,
      rowIndex: -1,
      cellIndex: -1,
      colCount: 0,
      rowKey: null,
      rawText: t,
      normText: t,
    }));
}

function escapeCell(s) {
  return String(s ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' ');
}

function groupByRowKey(items) {
  const map = new Map();
  for (const it of items) {
    if (!it.rowKey) continue;
    const arr = map.get(it.rowKey) || [];
    arr.push(it);
    map.set(it.rowKey, arr);
  }
  return map;
}

try {
  const oldIsDocx = path.extname(oldPath).toLowerCase() === '.docx';
  const newIsDocx = path.extname(newPath).toLowerCase() === '.docx';
  const oldItemsAll = await loadParagraphItems(oldPath);
  const newItemsAll = await loadParagraphItems(newPath);

  const bothDocx = oldIsDocx && newIsDocx;
  const partGroups = [];

  if (bothDocx) {
    const partSet = new Set([
      ...oldItemsAll.map((it) => it.part),
      ...newItemsAll.map((it) => it.part),
    ]);
    const orderedParts = Array.from(partSet).sort((a, b) => partSortRank(a).localeCompare(partSortRank(b)));
    for (const part of orderedParts) {
      partGroups.push({
        part,
        oldItems: oldItemsAll.filter((it) => it.part === part),
        newItems: newItemsAll.filter((it) => it.part === part),
      });
    }
  } else {
    partGroups.push({
      part: oldIsDocx ? 'word/document.xml' : 'text',
      oldItems: oldItemsAll,
      newItems: newItemsAll,
    });
  }

  const changes = [];
  const redlineParagraphs = [];
  const inPlaceEdits = [];
  let canApplyInPlace = oldIsDocx && oldItemsAll.length > 0;
  let clauseRef = 1;
  let unchangedCount = 0;

  for (const { part, oldItems, newItems } of partGroups) {
    const partLabel = formatPartLabel(part);
    const oldRowMap = groupByRowKey(oldItems);
    const newRowMap = groupByRowKey(newItems);

    // If new docx introduces a brand-new XML part (e.g. header2.xml) absent from old docx,
    // record changes cleanly and mark in-place inapplicable so standard fallback + clean runs.
    if (bothDocx && oldItems.length === 0 && newItems.length > 0) {
      canApplyInPlace = false;
      for (const ni of newItems) {
        changes.push({
          idx: clauseRef++,
          location: partLabel,
          type: '新增',
          oldText: '—',
          newText: ni.normText,
        });
        redlineParagraphs.push({
          segments: [{ ins: `[${partLabel}] ${ni.normText}` }],
          comment: `对方在${partLabel}新增内容，请逐项审核风险。`,
        });
      }
      continue;
    }

    const oldParas = oldItems.map((it) => it.normText);
    const newParas = newItems.map((it) => it.normText);
    const chunks = diffArrays(oldParas, newParas);

    // First pass over chunks in this part: classify operations so we know exact whole-row deletions/insertions
    const ops = [];
    const deletedOldIds = new Set();
    const addedNewObjs = new Set();
    let oldIdx = 0;
    let newIdx = 0;

    for (let i = 0; i < chunks.length; i++) {
      const chunk = chunks[i];
      if (!chunk.added && !chunk.removed) {
        for (let k = 0; k < chunk.value.length; k++) {
          ops.push({ kind: 'keep', oldItem: oldItems[oldIdx++], newItem: newItems[newIdx++] });
        }
        continue;
      }

      if (chunk.removed && i + 1 < chunks.length && chunks[i + 1].added) {
        const remCount = chunk.value.length;
        const addCount = chunks[i + 1].value.length;
        const remSlice = oldItems.slice(oldIdx, oldIdx + remCount);
        const addSlice = newItems.slice(newIdx, newIdx + addCount);
        oldIdx += remCount;
        newIdx += addCount;

        // Avoid pairing a deleted table row against an added body paragraph (or vice versa)
        let rPos = 0;
        let aPos = 0;
        while (rPos < remSlice.length && aPos < addSlice.length) {
          const rIt = remSlice[rPos];
          const aIt = addSlice[aPos];
          if (bothDocx && rIt.inTable !== aIt.inTable) {
            break;
          }
          ops.push({ kind: 'modify', oldItem: rIt, newItem: aIt });
          rPos++;
          aPos++;
        }
        while (rPos < remSlice.length) {
          const rIt = remSlice[rPos++];
          deletedOldIds.add(rIt.id);
          ops.push({ kind: 'delete', oldItem: rIt });
        }
        while (aPos < addSlice.length) {
          const aIt = addSlice[aPos++];
          addedNewObjs.add(aIt);
          ops.push({ kind: 'add', newItem: aIt });
        }
        i++; // skip paired added chunk
      } else if (chunk.removed) {
        for (let k = 0; k < chunk.value.length; k++) {
          const rIt = oldItems[oldIdx++];
          deletedOldIds.add(rIt.id);
          ops.push({ kind: 'delete', oldItem: rIt });
        }
      } else if (chunk.added) {
        for (let k = 0; k < chunk.value.length; k++) {
          const aIt = newItems[newIdx++];
          addedNewObjs.add(aIt);
          ops.push({ kind: 'add', newItem: aIt });
        }
      }
    }

    const emittedDeletedRows = new Set();
    const emittedAddedRows = new Set();
    let lastAnchorItem = null;

    // Pre-index first/last rows of each table in oldItems for row insertion anchoring
    const oldTableRows = new Map(); // `${part}#tbl${tableIndex}` -> Map(rowIndex -> firstItem)
    for (const it of oldItems) {
      if (!it.inTable || it.tableIndex < 0) continue;
      const tKey = `${it.part}#tbl${it.tableIndex}`;
      if (!oldTableRows.has(tKey)) oldTableRows.set(tKey, new Map());
      const rMap = oldTableRows.get(tKey);
      if (!rMap.has(it.rowIndex)) rMap.set(it.rowIndex, it);
    }

    let opIdx = 0;
    while (opIdx < ops.length) {
      const op = ops[opIdx];

      if (op.kind === 'keep') {
        unchangedCount++;
        const prefix = part === 'word/document.xml' || part === 'text' ? '' : `[${partLabel}] `;
        redlineParagraphs.push({ text: `${prefix}${op.oldItem.normText}` });
        lastAnchorItem = op.oldItem;
        opIdx++;
        continue;
      }

      if (op.kind === 'modify') {
        const oldLine = op.oldItem.normText;
        const newLine = op.newItem.normText;
        const wordParts = computeSmartDiff(oldLine, newLine);
        const segments = wordParts.map((wp) => {
          if (wp.added) return { ins: wp.value };
          if (wp.removed) return { del: wp.value };
          return { keep: wp.value };
        });
        changes.push({
          idx: clauseRef++,
          location: partLabel,
          type: '修改',
          oldText: oldLine,
          newText: newLine,
        });
        redlineParagraphs.push({
          segments,
          comment: `文本已修改（${partLabel}），请结合我方 Playbook 核查是否触及底线。`,
        });
        if (op.oldItem?.id && (!bothDocx || op.oldItem.part === part)) {
          lastAnchorItem = op.oldItem;
          inPlaceEdits.push({
            id: op.oldItem.id,
            mode: 'replace_diff',
            newText: newLine,
            comment: '文本已修改，请结合我方 Playbook 核查是否触及底线。',
          });
        } else {
          canApplyInPlace = false;
        }
        opIdx++;
        continue;
      }

      if (op.kind === 'delete') {
        const oldItem = op.oldItem;
        const oldLine = oldItem.normText;
        changes.push({
          idx: clauseRef++,
          location: partLabel,
          type: '删除',
          oldText: oldLine,
          newText: '—',
        });
        redlineParagraphs.push({
          segments: [{ del: oldLine }],
          comment: '对方删除内容，请核实是否为关键保护条款。',
        });

        if (!oldItem?.id) {
          canApplyInPlace = false;
        } else if (oldItem.inTable && oldItem.rowKey) {
          const rowItems = oldRowMap.get(oldItem.rowKey) || [];
          const wholeRowDeleted = rowItems.length > 0 && rowItems.every((ri) => deletedOldIds.has(ri.id));
          if (wholeRowDeleted) {
            if (!emittedDeletedRows.has(oldItem.rowKey)) {
              emittedDeletedRows.add(oldItem.rowKey);
              inPlaceEdits.push({
                id: rowItems[0].id,
                mode: 'delete_row',
                comment: '对方删除整行表格，请核实是否为关键商业或保护条款。',
              });
            }
          } else {
            inPlaceEdits.push({
              id: oldItem.id,
              mode: 'delete_paragraph',
              comment: '对方删除表格内段落，请核实是否为关键保护条款。',
            });
          }
          lastAnchorItem = oldItem;
        } else {
          lastAnchorItem = oldItem;
          inPlaceEdits.push({
            id: oldItem.id,
            mode: 'delete_paragraph',
            comment: '对方删除整段，请核实是否为关键保护条款。',
          });
        }
        opIdx++;
        continue;
      }

      if (op.kind === 'add') {
        // Batch consecutive 'add' operations to preserve paragraph / table-row order cleanly
        const addBatch = [];
        while (opIdx < ops.length && ops[opIdx].kind === 'add') {
          addBatch.push(ops[opIdx].newItem);
          opIdx++;
        }

        const bodyTextBatch = [];
        const flushBodyBatch = () => {
          if (bodyTextBatch.length === 0) return;
          const texts = bodyTextBatch.splice(0, bodyTextBatch.length);
          if (!lastAnchorItem && oldItems[0]?.id && !oldItems[0].inTable) {
            inPlaceEdits.push({
              id: oldItems[0].id,
              mode: 'insert_before',
              paragraphs: texts.map((t) => ({ text: t, styleFrom: oldItems[0].id })),
              comment: '对方新增条款，请逐项审核风险。',
            });
          } else if (lastAnchorItem?.id) {
            inPlaceEdits.push({
              id: lastAnchorItem.id,
              mode: 'insert_after',
              afterTable: Boolean(lastAnchorItem.inTable),
              paragraphs: texts.map((t) => ({ text: t, styleFrom: lastAnchorItem.id })),
              comment: '对方新增条款，请逐项审核风险。',
            });
          } else {
            canApplyInPlace = false;
          }
        };

        for (const newItem of addBatch) {
          const newLine = newItem.normText;
          changes.push({
            idx: clauseRef++,
            location: partLabel,
            type: '新增',
            oldText: '—',
            newText: newLine,
          });
          redlineParagraphs.push({
            segments: [{ ins: newLine }],
            comment: '对方新增条款，请逐项审核风险。',
          });

          if (bothDocx && newItem.inTable && newItem.rowKey) {
            flushBodyBatch();
            const newRowItems = newRowMap.get(newItem.rowKey) || [];
            const wholeRowAdded = newRowItems.length > 0 && newRowItems.every((ni) => addedNewObjs.has(ni));
            if (wholeRowAdded) {
              if (!emittedAddedRows.has(newItem.rowKey)) {
                emittedAddedRows.add(newItem.rowKey);
                const tKey = `${newItem.part}#tbl${newItem.tableIndex}`;
                const tblRows = oldTableRows.get(tKey);
                let anchorRowItem = null;
                let rowMode = 'insert_row_after';

                if (lastAnchorItem?.inTable && `${lastAnchorItem.part}#tbl${lastAnchorItem.tableIndex}` === tKey) {
                  anchorRowItem = lastAnchorItem;
                  rowMode = 'insert_row_after';
                } else if (tblRows && tblRows.size > 0) {
                  const firstRowIdx = Math.min(...tblRows.keys());
                  anchorRowItem = tblRows.get(firstRowIdx);
                  rowMode = 'insert_row_before';
                }

                if (anchorRowItem && anchorRowItem.colCount === newItem.colCount && newItem.colCount > 0) {
                  const cells = Array.from({ length: newItem.colCount }, (_, cIdx) => {
                    const cellParas = newRowItems
                      .filter((ri) => ri.cellIndex === cIdx)
                      .map((ri) => ri.normText);
                    return cellParas.length <= 1 ? cellParas[0] || '' : { paragraphs: cellParas };
                  });
                  inPlaceEdits.push({
                    id: anchorRowItem.id,
                    mode: rowMode,
                    cells,
                    comment: '对方新增表格行，请逐项审核风险。',
                  });
                } else {
                  canApplyInPlace = false;
                }
              }
            } else if (lastAnchorItem?.id && lastAnchorItem.inTable) {
              inPlaceEdits.push({
                id: lastAnchorItem.id,
                mode: 'insert_after',
                paragraphs: [{ text: newLine, styleFrom: lastAnchorItem.id }],
                comment: '对方在单元格内新增内容，请逐项审核风险。',
              });
            } else {
              canApplyInPlace = false;
            }
          } else {
            bodyTextBatch.push(newLine);
          }
        }
        flushBodyBatch();
      }
    }
  }

  const hasNonBodyChanges = changes.some((c) => c.location && c.location !== '正文');
  const lines = [
    '# 文档版本比对报告',
    '',
    `- **旧版文件**：\`${path.basename(oldPath)}\``,
    `- **新版文件**：\`${path.basename(newPath)}\``,
    `- **比对汇总**：共检测出 **${changes.length}** 处差异（未变动段落 ${unchangedCount} 段；已覆盖正文、页眉、页脚与注文）`,
    '',
  ];

  if (hasNonBodyChanges) {
    lines.push('| 序号 | 位置 | 变化类型 | 原文 | 新文 |', '|---|---|---|---|---|');
    for (const c of changes) {
      lines.push(
        `| ${c.idx} | ${escapeCell(c.location)} | ${c.type} | ${escapeCell(c.oldText)} | ${escapeCell(c.newText)} |`
      );
    }
  } else {
    lines.push('| 序号 | 变化类型 | 原文 | 新文 |', '|---|---|---|---|');
    if (changes.length === 0) {
      lines.push('| 0 | 无变化 | 两侧文本完全一致 | 两侧文本完全一致 |');
    } else {
      for (const c of changes) {
        lines.push(`| ${c.idx} | ${c.type} | ${escapeCell(c.oldText)} | ${escapeCell(c.newText)} |`);
      }
    }
  }
  lines.push('');

  fs.mkdirSync(path.dirname(path.resolve(outMdPath)), { recursive: true });
  fs.writeFileSync(outMdPath, lines.join('\n'), 'utf8');
  console.log(`已生成比对报告 (${changes.length} 处差异): ${outMdPath}`);

  if (docxOut) {
    if (canApplyInPlace) {
      await applyInPlaceRedlines(
        oldPath,
        {
          author: 'Public_Example_Reviewer',
          date: formatBeijingTimestamp(new Date(), 'beijing-offset'),
          edits: inPlaceEdits,
        },
        docxOut,
        { cleanOutDocx: cleanOut }
      );
      console.log(`已基于旧版原位保留版式生成差异修订稿 Word: ${docxOut}`);
      if (cleanOut) {
        console.log(`已同步生成原版式清洁稿 Word: ${cleanOut}`);
      }
    } else {
      await generateRedlineDocx(
        {
          author: 'Public_Example_Reviewer',
          date: formatBeijingTimestamp(new Date(), 'beijing-offset'),
          paragraphs: redlineParagraphs,
        },
        docxOut
      );
      console.log(`已生成差异修订稿 Word（无原件 .docx 基底或含跨部件结构变更，采用标准版式）: ${docxOut}`);
      if (cleanOut) {
        await acceptAllRevisions(docxOut, cleanOut);
        console.log(`已同步生成对应清洁稿 Word（标准版式）: ${cleanOut}`);
      }
    }
  }
} catch (err) {
  console.error(`错误: 比对失败 — ${err.message}`);
  process.exit(1);
}
