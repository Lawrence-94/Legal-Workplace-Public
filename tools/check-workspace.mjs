#!/usr/bin/env node
import { spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseCsv } from './matter.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = (() => {
  const rIdx = process.argv.indexOf('--root');
  if (rIdx !== -1 && process.argv[rIdx + 1]) {
    return path.resolve(process.argv[rIdx + 1]);
  }
  return path.resolve(__dirname, '..');
})();

if (process.argv.includes('--help') || process.argv.includes('-h')) {
  console.log(`用法: node tools/check-workspace.mjs [--verbose] [--root <目录>]
检查 legal-workplace 工作区完整性：
  1. AGENTS.md 存在且小于 8KB (< 8192 字节)
  2. .agents/skills/ 下至少包含 11 个技能，且与 AGENTS.md 路由表 1:1 双向对齐，每个 SKILL.md < 6KB
  3. AGENTS.md、README.md、所有 SKILL.md、references/*.md 及 knowledge/playbooks/*.md 中的相对 Markdown 链接均真实存在，且每份 Playbook 含“行号”速查索引
  4. 必需目录、.gitignore 保密拦截（脱敏映射 + 真实台账脱钩）及模板台账齐全
  5. 台账 CSV（UTF-8 BOM、无重复编号、_key-terms 外键对齐、案件目录 1:1 对应）
  6. 全部案件 01_source/ 非占位原件均已加系统只读锁，且已交付案件具备非空底稿`);
  process.exit(0);
}

const verbose = process.argv.includes('--verbose');
const errors = [];
const warnings = [];

function checkExists(relPath, type = 'any') {
  const full = path.join(ROOT, relPath);
  if (!fs.existsSync(full)) {
    errors.push(`缺少必需路径: ${relPath}`);
    return false;
  }
  const st = fs.statSync(full);
  if (type === 'dir' && !st.isDirectory()) errors.push(`应为目录但不是目录: ${relPath}`);
  if (type === 'file' && !st.isFile()) errors.push(`应为文件但不是文件: ${relPath}`);
  return true;
}

function checkUtf8Bom(relPath) {
  const full = path.join(ROOT, relPath);
  if (!fs.existsSync(full)) return null;
  const buf = fs.readFileSync(full);
  if (buf.length < 3 || buf[0] !== 0xef || buf[1] !== 0xbb || buf[2] !== 0xbf) {
    errors.push(`${relPath} 缺少 UTF-8 BOM 头，Excel 打开中文可能乱码`);
  }
  return buf.toString('utf8');
}

function checkRelativeLinks(filePath) {
  const content = fs.readFileSync(filePath, 'utf8');
  const stripped = content.replace(/```[\s\S]*?```/g, '');
  const linkRegex = /\[[^\]]*\]\(([^)]+)\)/g;
  let match;
  while ((match = linkRegex.exec(stripped)) !== null) {
    let target = match[1].trim();
    if (!target || target.startsWith('#') || /^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(target)) continue;
    target = target.split('#')[0].split(/\s+/)[0];
    if (!target) continue;
    const resolved = path.resolve(path.dirname(filePath), target);
    if (!fs.existsSync(resolved)) {
      errors.push(`链接失效 (${path.relative(ROOT, filePath)}): ${match[1]} -> ${path.relative(ROOT, resolved)}`);
    }
  }
}

// 1. Check AGENTS.md & extract routed skill names
const agentsPath = path.join(ROOT, 'AGENTS.md');
const routedSkills = new Set();
let agentsBytes = 0;
if (checkExists('AGENTS.md', 'file')) {
  const size = fs.statSync(agentsPath).size;
  agentsBytes = size;
  if (size >= 8192) {
    errors.push(`AGENTS.md 体积过大: ${size} 字节 (必须 < 8192 字节 / 8KB)`);
  } else if (verbose) {
    console.log(`[容量] AGENTS.md: ${size} / 8192 字节 (${((size / 8192) * 100).toFixed(1)}%)`);
  }
  checkRelativeLinks(agentsPath);

  const agentsContent = fs.readFileSync(agentsPath, 'utf8');
  const routeRe = /\(\.\/\.agents\/skills\/([^/]+)\/SKILL\.md\)/g;
  let rm;
  while ((rm = routeRe.exec(agentsContent)) !== null) {
    routedSkills.add(rm[1]);
  }
}

const readmePath = path.join(ROOT, 'README.md');
if (fs.existsSync(readmePath)) {
  checkRelativeLinks(readmePath);
}

// 2. Check required directories, .gitignore confidentiality rules, and CSV templates
const requiredDirs = [
  '.agents/skills',
  'knowledge/playbooks',
  'templates/memo',
  'templates/contracts',
  'templates/policies',
  'matters/_TEMPLATE/01_source',
  'matters/_TEMPLATE/02_work',
  'matters/_TEMPLATE/03_output',
  'inbox',
  'tools/test',
];
for (const d of requiredDirs) checkExists(d, 'dir');

if (checkExists('.gitignore', 'file')) {
  const gi = fs.readFileSync(path.join(ROOT, '.gitignore'), 'utf8');
  if (!gi.includes('map*.json')) {
    errors.push('.gitignore 缺少对脱敏映射表 (**/02_work/*map*.json) 的防泄露拦截规则');
  }
  if (!gi.includes('matters/_register.csv') || !gi.includes('matters/_key-terms.csv')) {
    errors.push('.gitignore 缺少对真实案件台账 (matters/_register.csv 与 matters/_key-terms.csv) 的防泄露忽略规则');
  }
}

// Check if git still tracks confidential local registers
if (fs.existsSync(path.join(ROOT, '.git'))) {
  const gitRes = spawnSync('git', ['ls-files', 'matters/_register.csv', 'matters/_key-terms.csv'], {
    cwd: ROOT,
    encoding: 'utf8',
  });
  if (gitRes.status === 0 && gitRes.stdout.trim().length > 0) {
    errors.push(
      `敏感台账仍被 Git 跟踪 (${gitRes.stdout.trim().split(/\r?\n/).join(', ')})，请执行 git rm --cached --sparse 移出版本库`
    );
  }
}

// Check template CSVs (tracked in repo for fresh clones)
for (const tplRel of [
  'matters/_TEMPLATE/_register.template.csv',
  'matters/_TEMPLATE/_key-terms.template.csv',
]) {
  if (checkExists(tplRel, 'file')) {
    checkUtf8Bom(tplRel);
  }
}

// 3. Validate active CSV registers & cross-table / folder integrity
const activeRegRel = fs.existsSync(path.join(ROOT, 'matters/_register.csv'))
  ? 'matters/_register.csv'
  : 'matters/_TEMPLATE/_register.template.csv';
const activeKeyRel = fs.existsSync(path.join(ROOT, 'matters/_key-terms.csv'))
  ? 'matters/_key-terms.csv'
  : 'matters/_TEMPLATE/_key-terms.template.csv';

const registerMap = new Map();
const regContent = checkUtf8Bom(activeRegRel);
if (regContent !== null) {
  const rows = parseCsv(regContent);
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || '').trim();
    if (!id) continue;
    if (!/^\d{4}-\d{3}$/.test(id)) {
      errors.push(`${activeRegRel} 存在非标准案件编号格式 "${id}"（应为 YYYY-NNN）`);
    }
    if (registerMap.has(id)) {
      errors.push(`${activeRegRel} 存在重复案件编号: ${id}`);
    }
    registerMap.set(id, rows[i]);
  }
}

const keyContent = checkUtf8Bom(activeKeyRel);
if (keyContent !== null) {
  const rows = parseCsv(keyContent);
  const seenKeyIds = new Set();
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || '').trim();
    if (!id) continue;
    if (seenKeyIds.has(id)) {
      errors.push(`${activeKeyRel} 存在重复案件编号（两事项共号）: ${id}`);
    }
    seenKeyIds.add(id);
    if (registerMap.size > 0 && !registerMap.has(id)) {
      errors.push(`${activeKeyRel} 中的案件编号 "${id}" 在总台账 (${activeRegRel}) 中不存在`);
    }
  }
}

// 4. Check skills & references
const skillsRoot = path.join(ROOT, '.agents', 'skills');
if (fs.existsSync(skillsRoot)) {
  const skillDirs = fs
    .readdirSync(skillsRoot, { withFileTypes: true })
    .filter((d) => d.isDirectory())
    .map((d) => d.name)
    .sort();

  if (skillDirs.length < 11) {
    errors.push(`技能数量不足（至少应为 11 个），实际发现 ${skillDirs.length} 个: ${skillDirs.join(', ')}`);
  }

  for (const s of skillDirs) {
    if (!routedSkills.has(s)) {
      errors.push(`技能 "${s}" 未在 AGENTS.md 技能路由表中注册`);
    }
  }
  for (const rs of routedSkills) {
    if (!skillDirs.includes(rs)) {
      errors.push(`AGENTS.md 路由表引用了不存在的技能目录 "${rs}"`);
    }
  }

  let totalSkillBytes = 0;
  let checkedSkillCount = 0;
  for (const dirName of skillDirs) {
    const skillMd = path.join(skillsRoot, dirName, 'SKILL.md');
    if (!fs.existsSync(skillMd)) {
      errors.push(`技能目录 ${dirName} 缺少 SKILL.md`);
      continue;
    }
    const stat = fs.statSync(skillMd);
    totalSkillBytes += stat.size;
    checkedSkillCount++;
    if (stat.size >= 6144) {
      errors.push(`技能 ${dirName}/SKILL.md 体积过大: ${stat.size} 字节 (必须 < 6144 字节 / 6KB)`);
    } else if (verbose) {
      console.log(`[容量] ${dirName}/SKILL.md: ${stat.size} / 6144 字节 (${((stat.size / 6144) * 100).toFixed(1)}%)`);
    }
    const raw = fs.readFileSync(skillMd, 'utf8');
    const fmMatch = raw.match(/^---\r?\n([\s\S]*?)\r?\n---/);
    if (!fmMatch) {
      errors.push(`技能 ${dirName}/SKILL.md 缺少 YAML frontmatter`);
      continue;
    }
    const fm = fmMatch[1];
    const nameMatch = fm.match(/^name:\s*(.+)$/m);
    const descMatch = fm.match(/^description:\s*(.+)$/m);
    if (!nameMatch) {
      errors.push(`技能 ${dirName}/SKILL.md frontmatter 缺少 name 字段`);
    } else {
      const fmName = nameMatch[1].trim().replace(/^["']|["']$/g, '');
      if (fmName !== dirName) {
        errors.push(`技能 ${dirName}/SKILL.md 的 name (${fmName}) 与目录名不一致`);
      }
    }
    if (!descMatch) {
      errors.push(`技能 ${dirName}/SKILL.md frontmatter 缺少 description 字段`);
    }
    checkRelativeLinks(skillMd);

    const refsDir = path.join(skillsRoot, dirName, 'references');
    if (fs.existsSync(refsDir)) {
      for (const rf of fs.readdirSync(refsDir)) {
        if (rf.endsWith('.md')) {
          checkRelativeLinks(path.join(refsDir, rf));
        }
      }
    }
  }
  if (verbose && checkedSkillCount > 0) {
    const avgPct = ((totalSkillBytes / (checkedSkillCount * 6144)) * 100).toFixed(1);
    console.log(
      `[汇总] AGENTS.md (${agentsBytes} B) + ${checkedSkillCount} 个 SKILL.md (${totalSkillBytes} B，平均占用 ${avgPct}%) = ${agentsBytes + totalSkillBytes} B`
    );
  }
}

// 4b. Check knowledge/playbooks/*.md relative links & line-number quick indexes
const playbooksRoot = path.join(ROOT, 'knowledge', 'playbooks');
if (fs.existsSync(playbooksRoot)) {
  const pbFiles = fs
    .readdirSync(playbooksRoot, { withFileTypes: true })
    .filter((d) => d.isFile() && d.name.endsWith('.md'))
    .map((d) => d.name)
    .sort();
  for (const pbName of pbFiles) {
    const pbPath = path.join(playbooksRoot, pbName);
    checkRelativeLinks(pbPath);
    const pbContent = fs.readFileSync(pbPath, 'utf8');
    const pbLines = pbContent.split(/\r?\n/);
    const indexLines = pbLines.filter((l) => l.includes('行号') && /L\d+-\d+/.test(l));
    if (indexLines.length === 0) {
      if (!pbContent.includes('行号')) {
        errors.push(`Playbook 缺少顶部行号速查索引（须含“行号”与 Lstart-Lend）: knowledge/playbooks/${pbName}`);
      } else {
        errors.push(`Playbook 行号索引缺少 Lstart-Lend 范围: knowledge/playbooks/${pbName}`);
      }
    } else {
      for (const idxLine of indexLines) {
        for (const m of idxLine.matchAll(/L(\d+)-(\d+)/g)) {
          const start = Number(m[1]);
          const end = Number(m[2]);
          if (start < 1 || end < start || end > pbLines.length) {
            errors.push(
              `Playbook 行号索引越界 (knowledge/playbooks/${pbName}): L${start}-${end}（共 ${pbLines.length} 行）`
            );
          }
        }
      }
    }
  }
  if (verbose) {
    console.log(`[Playbook] 已校验 ${pbFiles.length} 份 Playbook 链接与行号索引`);
  }
}

// 5. Strict matter folder numbering, register alignment & 01_source read-only audit
const mattersDir = path.join(ROOT, 'matters');
if (fs.existsSync(mattersDir)) {
  const prefixes = new Map();
  const folderIds = new Set();

  for (const d of fs.readdirSync(mattersDir, { withFileTypes: true })) {
    if (!d.isDirectory() || d.name === '_TEMPLATE') continue;
    const m = d.name.match(/^(\d{4}-\d{3})(?:_|$)/);
    if (!m) {
      errors.push(`案件目录命名不符合 YYYY-NNN_简称_事项 规范: matters/${d.name}`);
      continue;
    }
    const id = m[1];
    folderIds.add(id);
    const prev = prefixes.get(id) || [];
    prev.push(d.name);
    prefixes.set(id, prev);

    if (activeRegRel === 'matters/_register.csv' && !registerMap.has(id)) {
      errors.push(`存在未登记入总台账的孤儿案件目录: matters/${d.name}`);
    }

    // Check 01_source read-only lock & deliverable source completeness
    const srcDir = path.join(mattersDir, d.name, '01_source');
    if (!fs.existsSync(srcDir)) {
      errors.push(`案件目录缺少 01_source 子目录: matters/${d.name}`);
      continue;
    }
    const realFiles = fs
      .readdirSync(srcDir, { withFileTypes: true })
      .filter((f) => f.isFile() && f.name !== '.gitkeep' && !f.name.startsWith('~$'));

    for (const rf of realFiles) {
      const fullRf = path.join(srcDir, rf.name);
      const st = fs.statSync(fullRf);
      if ((st.mode & 0o200) !== 0) {
        errors.push(`原件未设置系统只读锁: matters/${d.name}/01_source/${rf.name}（请运行 node tools/matter.mjs lock-sources）`);
      }
    }

    const regRow = registerMap.get(id);
    const statusStr = regRow ? String(regRow[5] || '') : '';
    if ((statusStr.includes('已交付') || statusStr.includes('已完成')) && realFiles.length === 0) {
      errors.push(`案件 [${id}] 状态为“${statusStr}”，但 matters/${d.name}/01_source/ 下仅有占位文件缺少真实底稿`);
    }
  }

  for (const [pfx, list] of prefixes.entries()) {
    if (list.length > 1) {
      errors.push(`案件目录存在重号冲突 (${pfx}): ${list.join(', ')}`);
    }
  }

  if (activeRegRel === 'matters/_register.csv') {
    for (const id of registerMap.keys()) {
      if (!folderIds.has(id)) {
        errors.push(`总台账登记了案件 [${id}]，但 matters/ 下找不到对应目录`);
      }
    }
  }
}

if (warnings.length > 0 && verbose) {
  for (const w of warnings) console.warn(`[提示] ${w}`);
}

if (errors.length > 0) {
  console.error('工作区检查未通过:');
  for (const e of errors) console.error(`  - ${e}`);
  process.exit(1);
}

console.log('OK');
