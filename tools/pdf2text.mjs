#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

pdfjsLib.GlobalWorkerOptions.workerSrc = pathToFileURL(
  path.join(__dirname, 'node_modules', 'pdfjs-dist', 'legacy', 'build', 'pdf.worker.mjs')
).href;

function printHelp() {
  console.log(`用法: node tools/pdf2text.mjs <输入.pdf> <输出.md> [--pages 1-3,5]

说明:
  使用 pdfjs-dist 离线逐页提取文字版 PDF 内容并按坐标换行输出 Markdown。
  可选 --pages 仅提取指定页码范围以节省长附件处理耗时与上下文。
  若平均每页字符数低于 50，会提示疑似扫描件并建议改用 tools/ocr.mjs。`);
}

export function parsePageRange(spec, maxPages) {
  if (!spec || String(spec).trim() === '') {
    return Array.from({ length: maxPages }, (_, idx) => idx + 1);
  }
  const pages = new Set();
  for (const part of String(spec).split(',')) {
    const token = part.trim();
    if (!token) continue;
    const rangeMatch = token.match(/^(\d+)\s*-\s*(\d+)$/);
    if (rangeMatch) {
      const start = Number(rangeMatch[1]);
      const end = Number(rangeMatch[2]);
      if (start < 1 || end < start) {
        throw new Error(`无效页码区间 "${token}"`);
      }
      for (let p = start; p <= Math.min(end, maxPages); p++) {
        pages.add(p);
      }
    } else if (/^\d+$/.test(token)) {
      const p = Number(token);
      if (p < 1) throw new Error(`无效页码 "${token}"`);
      if (p <= maxPages) pages.add(p);
    } else {
      throw new Error(`无法解析页码规格 "${token}"`);
    }
  }
  const sorted = Array.from(pages).sort((a, b) => a - b);
  if (sorted.length === 0) {
    throw new Error(`指定页码范围 "${spec}" 在总页数 ${maxPages} 页内无有效页面`);
  }
  return sorted;
}

function itemsToLines(items) {
  const rows = [];
  const Y_TOLERANCE = 3.0;

  for (const item of items) {
    if (!item || typeof item.str !== 'string') continue;
    const text = item.str;
    if (!text && !item.hasEOL) continue;
    const x = item.transform?.[4] ?? 0;
    const y = item.transform?.[5] ?? 0;

    let row = rows.find((r) => Math.abs(r.y - y) <= Y_TOLERANCE);
    if (!row) {
      row = { y, items: [] };
      rows.push(row);
    }
    row.items.push({ x, str: text, width: item.width ?? 0 });
  }

  // Top-to-bottom (descending Y in PDF coordinate space)
  rows.sort((a, b) => b.y - a.y);

  const lines = [];
  for (const row of rows) {
    row.items.sort((a, b) => a.x - b.x);
    let line = '';
    let prevEnd = null;
    for (const seg of row.items) {
      if (prevEnd !== null && seg.x - prevEnd > 2 && !line.endsWith(' ') && !seg.str.startsWith(' ')) {
        line += ' ';
      }
      line += seg.str;
      prevEnd = seg.x + seg.width;
    }
    const trimmed = line.replace(/\s+/g, ' ').trim();
    if (trimmed) lines.push(trimmed);
  }
  return lines;
}

export async function extractPdfToMarkdown(inPdf, outMd = null, { pages = null } = {}) {
  const data = new Uint8Array(fs.readFileSync(inPdf));
  const pdfRoot = path.join(__dirname, 'node_modules', 'pdfjs-dist');
  const loadingTask = pdfjsLib.getDocument({
    data,
    standardFontDataUrl: pathToFileURL(path.join(pdfRoot, 'standard_fonts')).href + '/',
    cMapUrl: pathToFileURL(path.join(pdfRoot, 'cmaps')).href + '/',
    cMapPacked: true,
    verbosity: 0,
  });
  const doc = await loadingTask.promise;
  const numPages = doc.numPages;
  const targetPages = parsePageRange(pages, numPages);

  const pageBlocks = [];
  let totalChars = 0;

  for (const p of targetPages) {
    const page = await doc.getPage(p);
    const content = await page.getTextContent();
    const lines = itemsToLines(content.items || []);
    const pageText = lines.join('\n');
    totalChars += pageText.replace(/\s+/g, '').length;
    pageBlocks.push(`## Page ${p}\n\n${pageText || '*(本页未检测到可提取文字)*'}`);
  }

  const avgChars = targetPages.length > 0 ? totalChars / targetPages.length : 0;
  const isLikelyScan = avgChars < 50;

  const pageNote = pages ? `${numPages} 页（本次提取: ${targetPages.join(',')}）` : `${numPages} 页`;
  const header = [
    `# PDF 文本提取: ${path.basename(inPdf)}`,
    '',
    `- **页数**：${pageNote}`,
    `- **平均每页字符数**：${avgChars.toFixed(1)}`,
  ];
  if (isLikelyScan) {
    header.push('- **⚠️ 警告**：平均每页不足 50 字符，疑似扫描件，请改用 `node tools/ocr.mjs` 进行离线 OCR 识别。');
    console.warn(`⚠️ 警告: "${inPdf}" 平均每页仅 ${avgChars.toFixed(1)} 字符（少于 50 字符），疑似扫描件，请改用 ocr.mjs！`);
  }
  header.push('', '---', '');

  const output = header.join('\n') + pageBlocks.join('\n\n') + '\n';
  if (outMd) {
    fs.mkdirSync(path.dirname(path.resolve(outMd)), { recursive: true });
    fs.writeFileSync(outMd, output, 'utf8');
  }
  return { numPages, extractedPages: targetPages.length, avgChars, isLikelyScan, output };
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
    printHelp();
    process.exit(args.includes('--help') || args.includes('-h') ? 0 : 1);
  }
  let pages = null;
  const pos = [];
  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--pages' && i + 1 < args.length) {
      pages = args[++i];
    } else {
      pos.push(args[i]);
    }
  }
  if (pos.length < 2) {
    printHelp();
    process.exit(1);
  }
  const [inPdf, outMd] = pos;
  if (!fs.existsSync(inPdf)) {
    console.error(`错误: 找不到输入 PDF 文件 "${inPdf}"`);
    process.exit(1);
  }
  try {
    const res = await extractPdfToMarkdown(inPdf, outMd, { pages });
    console.log(`已提取 PDF 文本 (${res.extractedPages}/${res.numPages} 页，平均 ${res.avgChars.toFixed(1)} 字/页): ${outMd}`);
  } catch (err) {
    console.error(`错误: 提取 PDF 文本失败 — ${err.message}`);
    process.exit(1);
  }
}
