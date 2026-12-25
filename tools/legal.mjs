#!/usr/bin/env node
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import {
  getPortfolioDashboard,
  initMatter,
  prepMatterSources,
  scanInbox,
} from './matter.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const DEFAULT_ROOT = path.resolve(__dirname, '..');

const OCR_EXPECTED_LANGS = ['eng', 'chi_sim', 'deu', 'fra', 'spa', 'ara'];

const FORWARD_MAP = {
  inbox: { script: 'matter.mjs', fixedArgs: ['inbox'] },
  slice: { script: 'docx-redline.mjs', fixedArgs: ['slice'] },
  pack: { script: 'playbook-query.mjs', fixedArgs: [] },
  redline: { script: 'docx-redline.mjs', fixedArgs: ['apply'] },
  lint: { script: 'contract-lint.mjs', fixedArgs: [] },
  compare: { script: 'compare.mjs', fixedArgs: [] },
  translate: { script: 'docx-translate.mjs', fixedArgs: [] },
  bridge: { script: 'gemini-bridge.mjs', fixedArgs: [] },
  closeout: { script: 'matter.mjs', fixedArgs: ['closeout'] },
  dashboard: { script: 'matter.mjs', fixedArgs: ['dashboard'] },
  search: { script: 'matter.mjs', fixedArgs: ['search'] },
};

function printHelp() {
  console.log(`ExampleCo Legal OS 统一命令行入口 (tools/legal.mjs)

用法:
  node tools/legal.mjs <子命令> [参数...]

核心子命令:
  inbox      [--root <目录>] [--json]                                  扫描 inbox/ 并生成立卷建议命令
  intake     <对方简称> <事项> [--from <文件|目录>] [--move] [--pack]   一键立卷 + 预处理分诊卡 + 知识包
             [--stance sell|buy|employ|auto] [--jurisdiction <法域>] [--type <类型>] [--skill <技能>] [--topic <主题>]
  slice      <原件.docx> [--range "#10-#25"] [--grep "<正则>"] [--table <n>] [--context <k>] [--out <md>]
  pack       [--stance sell|buy|employ] [--jurisdiction <法域>] [--topic <csv>] [--skill <技能>] [--out <md>]
  redline    <原件.docx> <edits.json> <修订稿.docx> [--clean <清洁稿.docx>] [--dry-run]
  lint       <合同或清洁稿.docx|md> [--stance sell|buy|employ|auto] [--jurisdiction <法域>] [--redline <docx>] [--report <md>] [--json]
  compare    <旧版.docx|md> <新版.docx|md> <diff.md> [--docx <修订稿.docx>] [--clean <清洁稿.docx>]
  translate  <extract|apply|qa> ...                                    Word 保真翻译工作流
  bridge     <gems-sync|pack|ingest> ...                               Antigravity <-> Gemini App 双池省 Token 桥接
  closeout   <案件编号> [--status <状态>] [--outputs <分号分隔>] [--report-md <md>] [--lint-contract <docx|md>] ...
  dashboard  [--root <目录>] [--json]                                  在办案件组合看板与截止提醒
  search     <关键词> [--root <目录>] [--json]                         跨台账、关键条款与交付文件检索
  doctor     [--root <目录>]                                           工作区完整性、OCR 离线包与收件箱体检

示例:
  node tools/legal.mjs inbox
  node tools/legal.mjs intake "TestPartner" "经销协议审核" --from "inbox/contract.docx" --stance sell --jurisdiction EU --pack
  node tools/legal.mjs doctor`);
}

function isValidGzipModel(filePath) {
  if (!fs.existsSync(filePath)) return false;
  const st = fs.statSync(filePath);
  if (st.size < 50_000) return false;
  const fd = fs.openSync(filePath, 'r');
  try {
    const hdr = Buffer.alloc(2);
    fs.readSync(fd, hdr, 0, 2, 0);
    return hdr[0] === 0x1f && hdr[1] === 0x8b;
  } finally {
    fs.closeSync(fd);
  }
}

export function checkOfflineOcrStatus() {
  const tessdataDir = path.join(__dirname, 'ocr', 'tessdata');
  const ready = [];
  const missing = [];
  let totalBytes = 0;

  for (const lang of OCR_EXPECTED_LANGS) {
    const f = path.join(tessdataDir, `${lang}.traineddata.gz`);
    if (isValidGzipModel(f)) {
      const bytes = fs.statSync(f).size;
      totalBytes += bytes;
      ready.push({ lang, bytes });
    } else {
      missing.push(lang);
    }
  }

  const extra = [];
  if (fs.existsSync(tessdataDir)) {
    for (const name of fs.readdirSync(tessdataDir)) {
      if (!name.endsWith('.traineddata.gz')) continue;
      const lang = name.replace(/\.traineddata\.gz$/i, '');
      if (!OCR_EXPECTED_LANGS.includes(lang) && isValidGzipModel(path.join(tessdataDir, name))) {
        const bytes = fs.statSync(path.join(tessdataDir, name)).size;
        totalBytes += bytes;
        extra.push({ lang, bytes });
      }
    }
  }

  return {
    tessdataDir,
    ready,
    missing,
    extra,
    totalBytes,
    allReady: missing.length === 0,
  };
}

export async function runIntake({
  rootDir = DEFAULT_ROOT,
  counterparty,
  subject,
  type = '涉外法律事务',
  jurisdiction = '待确认',
  due = '',
  owner = '涉外法务部',
  notes = '',
  fromFiles = [],
  moveFromInbox = false,
  stance = '',
  skill = '',
  topic = '',
  pack = false,
  maxBytes = 14000,
} = {}) {
  const initRes = initMatter({
    rootDir,
    counterparty,
    subject,
    type,
    jurisdiction,
    due,
    owner,
    notes,
    fromFiles,
    moveFromInbox,
  });

  const prepped = await prepMatterSources(initRes.caseDir, initRes.archivedFiles, {
    stance: stance || undefined,
    jurisdiction,
    caseId: initRes.caseId,
    counterparty,
    subject,
    type,
    rootDir,
  });

  const shouldPack = Boolean(
    pack ||
      stance ||
      (jurisdiction && jurisdiction !== '待确认') ||
      skill ||
      topic
  );

  let contextPackPath = null;
  let packResult = null;
  if (shouldPack) {
    const { buildContextPack } = await import('./playbook-query.mjs');
    const knowledgeRoot = fs.existsSync(path.join(rootDir, 'knowledge', 'company-profile.example.md'))
      ? rootDir
      : DEFAULT_ROOT;
    const inferredStance =
      stance && stance !== 'auto'
        ? stance
        : prepped.detectedStances?.find((s) => s && s !== 'auto') || '';
    const cleanJur = jurisdiction && jurisdiction !== '待确认' ? jurisdiction : '';

    packResult = await buildContextPack({
      rootDir: knowledgeRoot,
      stance: inferredStance,
      jurisdiction: cleanJur,
      topics: topic || '',
      skill: skill || '',
      maxBytes: Number(maxBytes) || 14000,
    });
    contextPackPath = path.join(initRes.caseDir, '02_work', 'context_pack.md');
    fs.mkdirSync(path.dirname(contextPackPath), { recursive: true });
    fs.writeFileSync(contextPackPath, packResult.markdown, 'utf8');
  }

  return {
    ...initRes,
    prepped,
    triageBriefPath: prepped.triageBriefPath || path.join(initRes.caseDir, '02_work', 'triage_brief.md'),
    contextPackPath,
    packResult,
  };
}

export function runDoctor({ rootDir = DEFAULT_ROOT } = {}) {
  const checkScript = path.join(__dirname, 'check-workspace.mjs');
  const checkArgs = [checkScript, '--verbose'];
  if (path.resolve(rootDir) !== path.resolve(DEFAULT_ROOT)) {
    checkArgs.push('--root', rootDir);
  }
  const checkRes = spawnSync(process.execPath, checkArgs, { encoding: 'utf8' });

  const ocrStatus = checkOfflineOcrStatus();
  const inboxStatus = scanInbox({ rootDir });
  const dashStatus = getPortfolioDashboard({ rootDir });

  return {
    workspaceOk: checkRes.status === 0,
    checkStdout: (checkRes.stdout || '').trim(),
    checkStderr: (checkRes.stderr || '').trim(),
    ocrStatus,
    inboxStatus,
    dashStatus,
  };
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const raw = process.argv.slice(2);
  if (raw.length === 0 || raw.includes('--help') && raw.length === 1 || raw[0] === '-h' || raw[0] === '--help') {
    printHelp();
    process.exit(raw.length === 0 ? 1 : 0);
  }

  const cmd = raw[0];
  const rest = raw.slice(1);

  try {
    if (cmd === 'intake') {
      if (rest.includes('--help') || rest.includes('-h')) {
        console.log(`用法:
  node tools/legal.mjs intake <对方简称> <事项> [--from <文件或目录>] [--move] [--pack] [--stance <sell|buy|employ|auto>] [--jurisdiction <法域>] [--type <类型>] [--skill <技能>] [--topic <主题>] [--due <YYYY-MM-DD>] [--notes <备注>] [--max-bytes <N>] [--root <目录>]`);
        process.exit(0);
      }

      const pos = [];
      const fromFiles = [];
      let moveFromInbox = false;
      let pack = false;
      let stance = '';
      let type = '涉外法律事务';
      let jurisdiction = '待确认';
      let skill = '';
      let topic = '';
      let due = '';
      let owner = '涉外法务部';
      let notes = '';
      let maxBytes = 14000;
      let rootDir = DEFAULT_ROOT;

      for (let i = 0; i < rest.length; i++) {
        const a = rest[i];
        if (a === '--from' && rest[i + 1]) fromFiles.push(rest[++i]);
        else if (a === '--move') moveFromInbox = true;
        else if (a === '--pack') pack = true;
        else if (a === '--stance' && rest[i + 1]) stance = rest[++i].toLowerCase();
        else if (a === '--type' && rest[i + 1]) type = rest[++i];
        else if (a === '--jurisdiction' && rest[i + 1]) jurisdiction = rest[++i];
        else if (a === '--skill' && rest[i + 1]) skill = rest[++i];
        else if ((a === '--topic' || a === '--topics') && rest[i + 1]) topic = rest[++i];
        else if (a === '--due' && rest[i + 1]) due = rest[++i];
        else if (a === '--owner' && rest[i + 1]) owner = rest[++i];
        else if (a === '--notes' && rest[i + 1]) notes = rest[++i];
        else if (a === '--max-bytes' && rest[i + 1]) maxBytes = Number(rest[++i]) || 14000;
        else if (a === '--root' && rest[i + 1]) rootDir = path.resolve(rest[++i]);
        else pos.push(a);
      }

      if (pos.length < 2) {
        console.error('错误: intake 需要 <对方简称> 和 <事项>');
        process.exit(1);
      }

      const res = await runIntake({
        rootDir,
        counterparty: pos[0],
        subject: pos[1],
        type,
        jurisdiction,
        due,
        owner,
        notes,
        fromFiles,
        moveFromInbox,
        stance,
        skill,
        topic,
        pack,
        maxBytes,
      });

      console.log(`已一键立卷 [${res.caseId}] -> matters/${res.folderName}`);
      if (res.archivedFiles.length > 0) {
        console.log(`已归档只读原件至 01_source/: ${res.archivedFiles.join(', ')}`);
      }
      for (const p of res.prepped) {
        if (p.outPath) {
          console.log(`已预处理 (${p.kind}): ${path.relative(rootDir, p.outPath)} [${p.summary}]`);
        }
      }
      if (res.triageBriefPath) {
        console.log(`已生成预检分诊卡: ${path.relative(rootDir, res.triageBriefPath)}`);
      }
      if (res.contextPackPath && res.packResult) {
        const trackerCount = Array.isArray(res.packResult.matchedTrackerRows)
          ? res.packResult.matchedTrackerRows.length
          : Number(res.packResult.matchedTrackerRows ?? 0);
        console.log(
          `已生成按需知识包: ${path.relative(rootDir, res.contextPackPath)} (${res.packResult.byteLength} B, Playbook=${res.packResult.matchedPlaybooks?.length ?? 0}, 法规=${trackerCount})`
        );
      }
    } else if (cmd === 'doctor') {
      if (rest.includes('--help') || rest.includes('-h')) {
        console.log('用法: node tools/legal.mjs doctor [--root <工作区根目录>]');
        process.exit(0);
      }
      let rootDir = DEFAULT_ROOT;
      for (let i = 0; i < rest.length; i++) {
        if (rest[i] === '--root' && rest[i + 1]) rootDir = path.resolve(rest[++i]);
      }
      const doc = runDoctor({ rootDir });
      console.log('=== 1. 工作区结构与规范体检 (check-workspace.mjs --verbose) ===');
      if (doc.checkStdout) console.log(doc.checkStdout);
      if (doc.checkStderr) console.error(doc.checkStderr);

      console.log('\n=== 2. 离线 OCR 语言包就绪检查 ===');
      const mb = (doc.ocrStatus.totalBytes / (1024 * 1024)).toFixed(2);
      console.log(
        `就绪语言 (${doc.ocrStatus.ready.length}/${OCR_EXPECTED_LANGS.length}): ${doc.ocrStatus.ready.map((r) => r.lang).join(', ') || '无'} (总计 ${mb} MB)`
      );
      if (doc.ocrStatus.extra.length > 0) {
        console.log(`扩展语言包: ${doc.ocrStatus.extra.map((r) => r.lang).join(', ')}`);
      }
      if (!doc.ocrStatus.allReady) {
        console.warn(`⚠️ 缺失 OCR 语言包: ${doc.ocrStatus.missing.join(', ')} — 可运行 npm.cmd --prefix tools run setup-ocr`);
      }

      console.log('\n=== 3. 收件箱与案件组合健康摘要 ===');
      console.log(
        `待处理 inbox/: ${doc.inboxStatus.totalCount} 项 (docx=${doc.inboxStatus.byKind.docx}, pdf=${doc.inboxStatus.byKind.pdf}, 图片=${doc.inboxStatus.byKind.image}, 目录=${doc.inboxStatus.byKind.folder})`
      );
      console.log(
        `台账案件总计: ${doc.dashStatus.totalMatters} 件 | 逾期未结: ${doc.dashStatus.overdue.length} 件 | 14日内临期: ${doc.dashStatus.upcoming.length} 件`
      );
      console.log(`\n总体状态: ${doc.workspaceOk ? 'HEALTHY ✅' : 'ERROR ❌'}`);
      process.exit(doc.workspaceOk ? 0 : 1);
    } else if (FORWARD_MAP[cmd]) {
      const target = FORWARD_MAP[cmd];
      const scriptPath = path.join(__dirname, target.script);
      const res = spawnSync(process.execPath, [scriptPath, ...target.fixedArgs, ...rest], {
        stdio: 'inherit',
      });
      if (res.error) throw res.error;
      process.exit(res.status ?? 1);
    } else {
      console.error(`错误: 未知子命令 "${cmd}"`);
      printHelp();
      process.exit(1);
    }
  } catch (err) {
    console.error(`错误: legal.mjs 执行失败 — ${err.message}`);
    process.exit(1);
  }
}
