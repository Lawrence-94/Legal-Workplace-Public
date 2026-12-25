#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import mammoth from 'mammoth';
import TurndownService from 'turndown';

function printHelp() {
  console.log(`用法: node tools/docx2md.mjs <输入.docx> [输出.md]

说明:
  将 Word (.docx) 转换为 Markdown，保留标题层级、列表与表格。
  若省略 [输出.md]，则输出到标准输出。
  提示: 若原文件含复杂 Word 自动编号，建议配合 docx-translate.mjs extract 核对编号。`);
}

const args = process.argv.slice(2);
if (args.includes('--help') || args.includes('-h') || args.length === 0) {
  printHelp();
  process.exit(args.length === 0 ? 1 : 0);
}

const inputPath = args[0];
const outputPath = args[1];

if (!fs.existsSync(inputPath)) {
  console.error(`错误: 找不到输入文件 "${inputPath}"`);
  process.exit(1);
}

function createTurndown() {
  const td = new TurndownService({
    headingStyle: 'atx',
    bulletListMarker: '-',
    codeBlockStyle: 'fenced',
    emDelimiter: '*',
    strongDelimiter: '**',
  });

  // Convert HTML tables to GFM Markdown tables
  td.addRule('tableCell', {
    filter: ['th', 'td'],
    replacement(content) {
      const cleaned = content
        .replace(/\r?\n+/g, ' ')
        .replace(/\|/g, '\\|')
        .trim();
      return ` ${cleaned} |`;
    },
  });

  td.addRule('tableRow', {
    filter: 'tr',
    replacement(content, node) {
      const cells = Array.from(node.childNodes).filter(
        (n) => n.nodeName === 'TH' || n.nodeName === 'TD'
      );
      if (cells.length === 0) return '';
      const row = `|${content}\n`;
      const isHeaderRow =
        node.parentNode?.nodeName === 'THEAD' ||
        (node.parentNode?.nodeName === 'TBODY' &&
          node === node.parentNode.firstChild &&
          !node.parentNode.parentNode?.querySelector?.('thead')) ||
        cells.every((c) => c.nodeName === 'TH');
      const prevSibling = node.previousSibling;
      const isFirstInTable =
        node.parentNode?.nodeName === 'THEAD'
          ? !prevSibling
          : !prevSibling && !node.parentNode?.previousSibling;
      if (isHeaderRow && isFirstInTable) {
        const sep = `|${cells.map(() => ' --- |').join('')}\n`;
        return row + sep;
      }
      return row;
    },
  });

  td.addRule('tableSection', {
    filter: ['thead', 'tbody', 'tfoot'],
    replacement(content) {
      return content;
    },
  });

  td.addRule('table', {
    filter: 'table',
    replacement(content) {
      const trimmed = content.trim();
      return trimmed ? `\n\n${trimmed}\n\n` : '';
    },
  });

  return td;
}

try {
  // Pre-scan OOXML for existing Track Changes or Comments so counterparty markups are never missed
  let markupNotice = '';
  try {
    const zip = await JSZip.loadAsync(fs.readFileSync(inputPath));
    const docXml = zip.file('word/document.xml') ? await zip.file('word/document.xml').async('string') : '';
    const insN = (docXml.match(/<w:ins\b/g) || []).length;
    const delN = (docXml.match(/<w:del\b/g) || []).length;
    const cXml = zip.file('word/comments.xml') ? await zip.file('word/comments.xml').async('string') : '';
    const comN = (cXml.match(/<w:comment\b/g) || []).length;
    if (insN > 0 || delN > 0 || comN > 0) {
      markupNotice = `> ⚠️ **注意**：原 Word 文档包含未接受的修订或批注（新增 ${insN} 处、删除 ${delN} 处、批注 ${comN} 条）。\`docx2md\` 仅展示接受后的表面文本，请务必运行 \`node tools/docx-redline.mjs extract-markup "<输入.docx>" "<输出报告.md>"\` 提取完整修订痕迹与批注！\n\n`;
      console.error(
        `⚠️ 提示: 检测到原文档含 ${insN} 处新增、${delN} 处删除、${comN} 条批注！请配合运行 docx-redline.mjs extract-markup 审阅修订细节。`
      );
    }
  } catch {
    // Ignore zip pre-scan errors and let mammoth report invalid docx
  }

  const { value: html, messages } = await mammoth.convertToHtml({ path: inputPath });
  const td = createTurndown();
  let md = td.turndown(html);
  md = markupNotice + md.replace(/\n{3,}/g, '\n\n').trim() + '\n';

  if (messages && messages.length > 0) {
    const warnings = messages.filter((m) => m.type === 'warning');
    if (warnings.length > 0) {
      console.error(`提示: 转换过程中有 ${warnings.length} 条格式告警（如特殊样式或批注未在 Markdown 中展示）。`);
    }
  }

  if (outputPath) {
    fs.mkdirSync(path.dirname(path.resolve(outputPath)), { recursive: true });
    fs.writeFileSync(outputPath, md, 'utf8');
    console.log(`已转换: ${outputPath}`);
  } else {
    process.stdout.write(md);
  }
} catch (err) {
  console.error(`错误: 解析 Word 文件失败 — ${err.message}`);
  process.exit(1);
}
