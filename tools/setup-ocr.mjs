#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const TESSDATA_DIR = path.join(__dirname, 'ocr', 'tessdata');

const LANGS = ['eng', 'chi_sim', 'deu', 'fra', 'spa', 'ara'];

function printHelp() {
  console.log(`用法: node tools/setup-ocr.mjs [--force]

说明:
  一次性联网下载 6 种语言离线 OCR 模型包 (${LANGS.join(', ')}) 到 tools/ocr/tessdata/。
  下载完成后，ocr.mjs 即可完全在断网环境下本地运行。
  加 --force 可强制重新下载已有文件。`);
}

const args = process.argv.slice(2);
if (args.includes('--help') || args.includes('-h')) {
  printHelp();
  process.exit(0);
}
const force = args.includes('--force');

fs.mkdirSync(TESSDATA_DIR, { recursive: true });

function isValidGzipFile(filePath) {
  if (!fs.existsSync(filePath)) return false;
  const stat = fs.statSync(filePath);
  if (stat.size < 50_000) return false;
  const fd = fs.openSync(filePath, 'r');
  try {
    const header = Buffer.alloc(2);
    fs.readSync(fd, header, 0, 2, 0);
    return header[0] === 0x1f && header[1] === 0x8b;
  } finally {
    fs.closeSync(fd);
  }
}

async function downloadOne(lang) {
  const outFile = path.join(TESSDATA_DIR, `${lang}.traineddata.gz`);
  if (!force && isValidGzipFile(outFile)) {
    const mb = (fs.statSync(outFile).size / (1024 * 1024)).toFixed(2);
    console.log(`已存在跳过: ${lang}.traineddata.gz (${mb} MB)`);
    return;
  }

  const url = `https://cdn.jsdelivr.net/npm/@tesseract.js-data/${lang}@1.0.0/4.0.0_best_int/${lang}.traineddata.gz`;
  console.log(`开始下载 ${lang}: ${url}`);

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 120_000);
  try {
    const resp = await fetch(url, { signal: controller.signal });
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} 下载 ${lang} 失败`);
    }
    const chunks = [];
    for await (const chunk of resp.body) {
      chunks.push(chunk);
    }
    const buf = Buffer.concat(chunks);
    if (buf.length < 50_000 || buf[0] !== 0x1f || buf[1] !== 0x8b) {
      throw new Error(`${lang} 下载内容不是有效的 gzip 模型文件`);
    }
    fs.writeFileSync(outFile, buf);
    const mb = (buf.length / (1024 * 1024)).toFixed(2);
    console.log(`完成: ${lang}.traineddata.gz (${mb} MB)`);
  } finally {
    clearTimeout(timer);
  }
}

try {
  await Promise.all(LANGS.map((l) => downloadOne(l)));
  console.log(`全部 6 个 OCR 语言包已就绪: ${TESSDATA_DIR}`);
} catch (err) {
  console.error(`错误: 下载 OCR 语言包失败 — ${err.message}`);
  process.exit(1);
}
