#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createCanvas } from '@napi-rs/canvas';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import { createWorker } from 'tesseract.js';
import { parsePageRange } from './pdf2text.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const TESSDATA_DIR = path.join(__dirname, 'ocr', 'tessdata');

pdfjsLib.GlobalWorkerOptions.workerSrc = pathToFileURL(
  path.join(__dirname, 'node_modules', 'pdfjs-dist', 'legacy', 'build', 'pdf.worker.mjs')
).href;

function printHelp() {
  console.log(`用法: node tools/ocr.mjs <输入.pdf|png|jpg> <输出.md> [--lang eng+chi_sim] [--pages 1-3,5] [--dpi 250]

说明:
  完全离线运行的 OCR 识别工具。支持扫描版 PDF（默认 250 DPI 渲染，可用 --dpi 150-400 调整）及常见图片格式。
  默认识别语言为 eng+chi_sim；可选语言包须预先通过 npm.cmd run setup-ocr 下载至本地；可用 --pages 指定页码。`);
}

class NodeCanvasFactory {
  create(width, height) {
    const canvas = createCanvas(Math.max(1, Math.ceil(width)), Math.max(1, Math.ceil(height)));
    const context = canvas.getContext('2d');
    return { canvas, context };
  }
  reset(canvasAndContext, width, height) {
    canvasAndContext.canvas.width = Math.max(1, Math.ceil(width));
    canvasAndContext.canvas.height = Math.max(1, Math.ceil(height));
  }
  destroy(canvasAndContext) {
    canvasAndContext.canvas.width = 0;
    canvasAndContext.canvas.height = 0;
    canvasAndContext.canvas = null;
    canvasAndContext.context = null;
  }
}

export async function runOfflineOcr(inPath, outMd, { lang = 'eng+chi_sim', pages = null, dpi = 250 } = {}) {
  for (const l of lang.split('+').map((s) => s.trim()).filter(Boolean)) {
    const gzFile = path.join(TESSDATA_DIR, `${l}.traineddata.gz`);
    if (!fs.existsSync(gzFile)) {
      throw new Error(`缺少本地离线语言包 "${gzFile}"。请先联网执行: npm.cmd --prefix tools run setup-ocr`);
    }
  }
  const safeDpi = Math.max(150, Math.min(400, Number(dpi) || 250));
  let worker = null;
  try {
    worker = await createWorker(lang, 1, {
      langPath: TESSDATA_DIR,
      cacheMethod: 'none',
      gzip: true,
      logger: () => {},
    });

    const ext = path.extname(inPath).toLowerCase();
    const pageResults = [];

    if (ext === '.pdf') {
      const data = new Uint8Array(fs.readFileSync(inPath));
      const pdfRoot = path.join(__dirname, 'node_modules', 'pdfjs-dist');
      const canvasFactory = new NodeCanvasFactory();
      const loadingTask = pdfjsLib.getDocument({
        data,
        canvasFactory,
        standardFontDataUrl: pathToFileURL(path.join(pdfRoot, 'standard_fonts')).href + '/',
        cMapUrl: pathToFileURL(path.join(pdfRoot, 'cmaps')).href + '/',
        cMapPacked: true,
        verbosity: 0,
      });
      const doc = await loadingTask.promise;
      const targetPages = parsePageRange(pages, doc.numPages);
      const scale = safeDpi / 72;

      for (const p of targetPages) {
        const page = await doc.getPage(p);
        const viewport = page.getViewport({ scale });
        const { canvas, context } = canvasFactory.create(viewport.width, viewport.height);
        context.fillStyle = '#FFFFFF';
        context.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: context, viewport }).promise;
        const pngBuf = canvas.toBuffer('image/png');
        const { data: ocrData } = await worker.recognize(pngBuf);
        pageResults.push({ page: p, confidence: ocrData.confidence ?? 0, text: (ocrData.text || '').trim() });
      }
    } else {
      const imgBuf = fs.readFileSync(inPath);
      const { data: ocrData } = await worker.recognize(imgBuf);
      pageResults.push({ page: 1, confidence: ocrData.confidence ?? 0, text: (ocrData.text || '').trim() });
    }

    const lowPages = pageResults.filter((r) => r.confidence < 75);
    const avgConf = pageResults.reduce((acc, r) => acc + r.confidence, 0) / Math.max(1, pageResults.length);

    const outLines = [
      `# 离线 OCR 识别结果: ${path.basename(inPath)}`,
      '',
      `- **识别语言**：\`${lang}\`（${safeDpi} DPI）`,
      `- **识别页数**：${pageResults.length}`,
      `- **平均置信度**：${avgConf.toFixed(1)}%`,
    ];

    if (lowPages.length > 0) {
      const list = lowPages.map((r) => `第 ${r.page} 页 (${r.confidence.toFixed(1)}%)`).join('、');
      outLines.push(`- **⚠️ 低置信度提示**：${list} 置信度低于 75%，关键条款、金额与数字请务必对照原件人工核对！`);
      console.warn(`⚠️ 低置信度提示: ${list} 置信度低于 75%，请对照原件核对。`);
    }

    outLines.push('', '---', '');
    for (const r of pageResults) {
      outLines.push(`## Page ${r.page} (置信度: ${r.confidence.toFixed(1)}%)`);
      outLines.push('');
      outLines.push(r.text || '*(未识别出有效文字)*');
      outLines.push('');
    }

    if (outMd) {
      fs.mkdirSync(path.dirname(path.resolve(outMd)), { recursive: true });
      fs.writeFileSync(outMd, outLines.join('\n'), 'utf8');
    }
    return { pageCount: pageResults.length, avgConf, lowPages };
  } finally {
    if (worker) {
      await worker.terminate();
    }
  }
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
    printHelp();
    process.exit(args.includes('--help') || args.includes('-h') ? 0 : 1);
  }

  let lang = 'eng+chi_sim';
  let pages = null;
  let dpi = 250;
  const posArgs = [];
  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--lang' && i + 1 < args.length) {
      lang = args[++i];
    } else if (args[i] === '--pages' && i + 1 < args.length) {
      pages = args[++i];
    } else if (args[i] === '--dpi' && i + 1 < args.length) {
      dpi = Number(args[++i]);
    } else {
      posArgs.push(args[i]);
    }
  }

  if (posArgs.length < 2) {
    printHelp();
    process.exit(1);
  }

  const [inPath, outMd] = posArgs;
  if (!fs.existsSync(inPath)) {
    console.error(`错误: 找不到输入文件 "${inPath}"`);
    process.exit(1);
  }

  try {
    const res = await runOfflineOcr(inPath, outMd, { lang, pages, dpi });
    console.log(`OCR 识别完成 (${res.pageCount} 页，平均置信度 ${res.avgConf.toFixed(1)}%): ${outMd}`);
  } catch (err) {
    console.error(`错误: 离线 OCR 处理失败 — ${err.message}`);
    process.exit(1);
  }
}
