#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const DEFAULT_ROOT = path.resolve(__dirname, '..');

const SKILL_TO_PLAYBOOK = {
  'distribution-agreement': ['distribution-playbook.md', 'trade-competition-playbook.md'],
  'commercial-service-contracts': ['commercial-procurement-playbook.md'],
  'overseas-employment-and-contractors': ['employment-contractor-playbook.md'],
  'amazon-marketplace-compliance': ['amazon-playbook.md'],
  'ecommerce-marketing-compliance': ['marketing-ugc-playbook.md'],
  'website-policies': ['policies-playbook.md'],
  'product-regulatory-compliance': ['product-compliance-playbook.md'],
  'trade-competition-risk': ['trade-competition-playbook.md'],
};

const JURISDICTION_KEYWORDS = {
  US: ['us', 'u.s.', 'usa', '美国', '美区', '美加', 'ftc', 'fcc', 'ul ', 'cpsc', 'ucc', 'flsa', 'dtsa', '2870', '16600', 'piia', 'w-9', 'w-8ben', 'texas', 'delaware', 'california', 'at-will', 'rosca', '18 u.s.c.'],
  'US-CA': ['california', '加州', '16600', '2870', 'cpra', 'cppa', 'prop 65', 'abc test'],
  'US-TX': ['texas', '德州'],
  'US-NY': ['new york', '纽约', '203-f'],
  'US-WA': ['washington', '49.44.140'],
  'US-IL': ['illinois', '765 ilcs 1060'],
  DE: ['de', '德国', '德语', '德英', 'gmbh', 'bgb', 'hgb', 'nachwg', 'mindesturlaub', 'zusatzurlaub', 'ausschlussfrist', 'arbnerfg', 'elektrog', 'verpackg', 'lucid', 'abmahnung', '§ 312k', '欧陆'],
  EU: ['eu', '欧盟', 'eea', '欧陆', 'vber', 'gdpr', 'gpsr', 'red', 'cra', 'ai act', 'data act', 'battery', 'weee', 'epr', 'eaa', 'ecgt', '机械法规'],
  FR: ['fr', '法国', '法语', 'agec', 'triman', 'ademe', 'l. 442-1', 'l.441-10', '欧陆'],
  IT: ['it', '意大利', 'conai', '152/2006', '欧陆'],
  ES: ['es', '西班牙', 'rdl 1/2007', 'rd 1055/2022', '欧陆'],
  PT: ['pt', '葡萄牙', 'dl 84/2021', 'siliamb', '欧陆'],
  UK: ['uk', '英国', 'ukca', 'psti', 'dmcc', 'ukba', 'ir35', 'garden leave', 'ico', 'cra 2015'],
  CA: ['ca', '加拿大', 'ised', 'ccpsa', 'pipeda', 'casl', '魁北克', 'quebec', 'bill 96', 'law 25', '美加'],
  AU: ['au', '澳', '澳大利亚', 'acl', 'accc', 'rcm', 'fair work', 'sgc', 'cascading'],
  UAE: ['uae', '阿联酋', '迪拜', '中东', 'diac', 'tdra', 'ecas', '商业代理', 'federal law no. (3)'],
  KSA: ['ksa', '沙特', '中东', 'saber', 'saso', 'sdaia', 'scca', 'pdpl'],
  SG: ['新加坡', 'singapore', 'siac'],
  HK: ['香港', 'hong kong', 'hkiac', 'icc'],
};

const FOREIGN_ONLY_MARKERS = {
  AU: ['澳大利亚', '澳洲', 'fair work', 'sgc', 'cascading restraint', 'accc', 'rcm'],
  UK: ['英国', 'ukca', 'psti', 'ir35', 'garden leave', 'pilon', 'dmcc'],
  UAE: ['阿联酋', '迪拜', 'uae', 'diac', 'tdra', 'ecas'],
  KSA: ['沙特', 'ksa', 'saber', 'saso', 'sdaia', 'scca'],
  CA: ['加拿大', '魁北克', 'quebec', 'ised', 'ccpsa', 'bill 96'],
};

function printHelp() {
  console.log(`用法:
  node tools/playbook-query.mjs [--stance sell|buy|employ] [--jurisdiction EU,DE,US-CA,UAE] [--topic <csv>] [--skill <name>] [--out <path.md>] [--max-bytes 14000] [--root <dir>] [--json]

说明:
  零开销按需抽取 ExampleCo 法务上下文包（Context Pack）：
  1. 抽取 knowledge/company-profile.example.md 关联签约主体与谈判底线；
  2. 动态扫描 knowledge/playbooks/*.md 并按立场、技能、法域、主题打分匹配相关章节（标注原件行号）；
  3. 当 stance=sell 或匹配经销时自动内嵌 ExampleCo 主经销模板基线速查表；
  4. 按法域过滤 knowledge/regulatory-tracker.md 生效节点，严格控制在 --max-bytes 预算内。`);
}

function parseQueryJurisdictions(str) {
  const requestedCodes = new Set();
  const trackerCodes = new Set();
  const keywordTokens = new Set();

  if (!str) {
    return { requestedCodes, trackerCodes, keywordTokens: [] };
  }

  const rawTokens = String(str)
    .trim()
    .split(/[,;/|\s，、]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  const aliasMap = {
    德国: 'DE',
    GERMANY: 'DE',
    法国: 'FR',
    FRANCE: 'FR',
    意大利: 'IT',
    ITALY: 'IT',
    西班牙: 'ES',
    SPAIN: 'ES',
    葡萄牙: 'PT',
    PORTUGAL: 'PT',
    欧盟: 'EU',
    EEA: 'EU',
    欧洲: 'EU',
    英国: 'UK',
    GB: 'UK',
    AUSTRALIA: 'AU',
    澳洲: 'AU',
    澳大利亚: 'AU',
    美国: 'US',
    USA: 'US',
    加州: 'US-CA',
    CALIFORNIA: 'US-CA',
    德州: 'US-TX',
    TEXAS: 'US-TX',
    纽约: 'US-NY',
    加拿大: 'CA',
    CANADA: 'CA',
    阿联酋: 'UAE',
    迪拜: 'UAE',
    AE: 'UAE',
    DUBAI: 'UAE',
    沙特: 'KSA',
    SAUDI: 'KSA',
    SA: 'KSA',
    新加坡: 'SG',
    SINGAPORE: 'SG',
    香港: 'HK',
    HONGKONG: 'HK',
  };

  for (const raw of rawTokens) {
    const upper = raw.toUpperCase();
    const norm = aliasMap[raw] || aliasMap[upper] || upper;
    requestedCodes.add(norm);

    if (/^US-[A-Z]{2}$/.test(norm)) {
      trackerCodes.add('US');
    } else {
      trackerCodes.add(norm);
    }

    for (const kw of JURISDICTION_KEYWORDS[norm] || []) {
      keywordTokens.add(kw);
    }
    if (/^US-[A-Z]{2}$/.test(norm)) {
      for (const kw of JURISDICTION_KEYWORDS.US || []) {
        keywordTokens.add(kw);
      }
    }
  }

  if (requestedCodes.has('EU')) {
    for (const member of ['FR', 'DE', 'IT', 'ES', 'PT']) {
      trackerCodes.add(member);
      for (const kw of JURISDICTION_KEYWORDS[member] || []) {
        keywordTokens.add(kw);
      }
    }
  }
  for (const member of ['FR', 'DE', 'IT', 'ES', 'PT']) {
    if (requestedCodes.has(member)) {
      trackerCodes.add('EU');
      for (const kw of JURISDICTION_KEYWORDS.EU || []) {
        keywordTokens.add(kw);
      }
    }
  }

  return {
    requestedCodes,
    trackerCodes,
    keywordTokens: Array.from(keywordTokens),
  };
}

function parseTopics(str) {
  if (!str) return [];
  return String(str)
    .split(/[,;/，、\n]+/)
    .map((t) => t.trim().toLowerCase())
    .filter(Boolean);
}

function parseCompanyProfile(rootDir, stance, requestedCodes, topics) {
  const cpPath = path.join(rootDir, 'knowledge', 'company-profile.example.md');
  if (!fs.existsSync(cpPath)) return null;

  const lines = fs.readFileSync(cpPath, 'utf8').split(/\r?\n/);
  const entities = [];
  const redlines = [];
  const reminders = [];

  let section = '';
  for (const line of lines) {
    const h2 = line.match(/^##\s+(.+)$/);
    if (h2) {
      section = h2[1].trim();
      continue;
    }
    if (section.startsWith('1.') && line.startsWith('|') && !line.includes('---')) {
      const cells = line
        .split('|')
        .slice(1, -1)
        .map((c) => c.trim());
      if (cells.length >= 2 && cells[0] !== '项目') {
        entities.push(cells);
      }
    } else if (section.startsWith('4.') && line.startsWith('|') && !line.includes('---')) {
      const cells = line
        .split('|')
        .slice(1, -1)
        .map((c) => c.trim());
      if (cells.length >= 4 && cells[0] !== '维度') {
        redlines.push(cells);
      }
    } else if (section.startsWith('5.') && line.trim().startsWith('-')) {
      reminders.push(line.trim());
    }
  }

  const out = ['## 1. ExampleCo 主体与法务红线基线 (`knowledge/company-profile.example.md`)', ''];

  if (entities.length > 0) {
    out.push('**核心签约主体与规范**：');
    for (const [item, val, note] of entities) {
      if (item.includes('中国境内') && requestedCodes.size > 0 && !requestedCodes.has('CN')) continue;
      if (item.includes('邮箱') && val.includes('[待填')) continue;
      const cleanVal = val.replace(/\*\*/g, '');
      const cleanNote = note ? `（${note.replace(/\*\*/g, '')}）` : '';
      out.push(`- **${item}**：${cleanVal}${cleanNote}`);
    }
    out.push('');
  }

  if (redlines.length > 0) {
    if (stance === 'sell') {
      out.push('| 谈判维度 | 卖方/品牌方立场 | 绝对红线 |', '|---|---|---|');
      for (const [dim, sellCol, , absCol] of redlines) {
        out.push(`| ${dim} | ${sellCol} | ${absCol} |`);
      }
      out.push('');
    } else if (stance === 'buy') {
      out.push('| 谈判维度 | 买方/委托方立场 | 绝对红线 |', '|---|---|---|');
      for (const [dim, , buyCol, absCol] of redlines) {
        out.push(`| ${dim} | ${buyCol} | ${absCol} |`);
      }
      out.push('');
    } else if (stance === 'employ') {
      out.push(
        '- **用工立场红线**：美国直雇确立 `ExampleCo Technology (USA) Co., Ltd.`、德国确立 `ExampleCo Technology DE GmbH` 唯一雇主地位；拒用外部 HRO 模板替代我方母版以守机器人 IP 与州法定豁免；自然人承包去雇佣化并防常设机构（PE）穿透。',
        ''
      );
    } else {
      out.push('| 维度 | 卖方立场 | 买方立场 | 绝对红线 |', '|---|---|---|---|');
      for (const [dim, sellCol, buyCol, absCol] of redlines) {
        out.push(`| ${dim} | ${sellCol} | ${buyCol} | ${absCol} |`);
      }
      out.push('');
    }
  }

  const needsTaxReminder =
    requestedCodes.has('US') ||
    Array.from(requestedCodes).some((c) => c.startsWith('US-')) ||
    stance === 'buy' ||
    stance === 'employ' ||
    topics.some((t) => /tax|w-9|w9|w-8|resale|付款|税/.test(t));
  if (needsTaxReminder && reminders.length > 0) {
    for (const r of reminders) {
      out.push(r);
    }
    out.push('');
  }

  return out.join('\n');
}

function parsePlaybooks(rootDir) {
  const playbooksDir = path.join(rootDir, 'knowledge', 'playbooks');
  if (!fs.existsSync(playbooksDir)) return { sections: [], masterBaselineCard: '' };

  const files = fs
    .readdirSync(playbooksDir, { withFileTypes: true })
    .filter((d) => d.isFile() && d.name.endsWith('.md'))
    .map((d) => d.name)
    .sort();

  const sections = [];
  let masterBaselineCard = '';

  for (const file of files) {
    const full = path.join(playbooksDir, file);
    const lines = fs.readFileSync(full, 'utf8').split(/\r?\n/);

    // Split by ## headings
    const headings = [];
    for (let i = 0; i < lines.length; i++) {
      const m = lines[i].match(/^##\s+(.+)$/);
      if (m) {
        headings.push({ lineIdx: i, heading: m[1].trim() });
      }
    }

    for (let h = 0; h < headings.length; h++) {
      const startIdx = headings[h].lineIdx;
      const endIdx = h + 1 < headings.length ? headings[h + 1].lineIdx - 1 : lines.length - 1;
      const bodyLines = lines.slice(startIdx + 1, endIdx + 1);
      const bodyText = bodyLines.join('\n').trim();

      if (headings[h].heading.includes('ExampleCo 主模板基线速查卡')) {
        // Extract the compact baseline table
        const tableLines = bodyLines
          .filter((l) => l.trim().startsWith('|'))
          .map((l) => l.trim().replace(/^\|/, '|'));
        if (tableLines.length >= 2) {
          masterBaselineCard = [
            `### ExampleCo 主经销框架协议模板基线 (\`${file} L${startIdx + 1}-L${endIdx + 1}\`)`,
            ...tableLines,
            '',
          ].join('\n');
        }
        continue;
      }

      sections.push({
        file,
        heading: headings[h].heading,
        startLine: startIdx + 1,
        endLine: endIdx + 1,
        bodyLines,
        bodyText,
      });
    }
  }

  return { sections, masterBaselineCard };
}

function scoreSection(sec, { stance, skill, topicList, jurisdictionQuery }) {
  const { requestedCodes, keywordTokens } = jurisdictionQuery;
  const headingLower = sec.heading.toLowerCase();
  const textLower = sec.bodyText.toLowerCase();

  let affinity = 0;
  if (skill && SKILL_TO_PLAYBOOK[skill]) {
    if (SKILL_TO_PLAYBOOK[skill].includes(sec.file)) {
      affinity += SKILL_TO_PLAYBOOK[skill][0] === sec.file ? 45 : 25;
    }
  }

  if (stance === 'employ') {
    if (sec.file === 'employment-contractor-playbook.md' || /employ|contractor|用工|承包/.test(sec.file)) {
      affinity += 38;
    }
  } else if (stance === 'sell') {
    if (sec.file === 'distribution-playbook.md') affinity += 28;
    else if (sec.file === 'trade-competition-playbook.md') affinity += 14;
    else if (
      topicList.some((t) => /amazon|listing|vine|brand|跟卖/.test(t)) &&
      sec.file === 'amazon-playbook.md'
    ) {
      affinity += 25;
    } else if (
      topicList.some((t) => /policy|privacy|cookie|warranty|return|shipping|数据|隐私/.test(t)) &&
      sec.file === 'policies-playbook.md'
    ) {
      affinity += 25;
    } else if (
      topicList.some((t) => /ce|red|gpsr|battery|fcc|ul|rcm|saber|epr|认证|电池/.test(t)) &&
      sec.file === 'product-compliance-playbook.md'
    ) {
      affinity += 25;
    }
  } else if (stance === 'buy') {
    if (sec.file === 'commercial-procurement-playbook.md') affinity += 30;
    else if (
      sec.file === 'trade-competition-playbook.md' &&
      topicList.some((t) => /sanction|export|fcpa|ukba|abac|制裁|反腐/.test(t))
    ) {
      affinity += 18;
    }
  }

  let topicScore = 0;
  for (const top of topicList) {
    if (headingLower.includes(top)) topicScore += 25;
    else if (textLower.includes(top)) topicScore += 12;
  }

  // If stance or skill is explicitly focused, ignore unrelated playbooks unless topic explicitly hit them
  if ((stance || skill) && affinity === 0 && topicScore === 0) {
    return 0;
  }

  let jurScore = 0;
  if (requestedCodes.size > 0) {
    let headingHits = 0;
    let bodyHits = 0;
    for (const kw of keywordTokens) {
      if (headingLower.includes(kw)) headingHits++;
      else if (textLower.includes(kw)) bodyHits++;
    }
    jurScore += Math.min(28, headingHits * 14) + Math.min(24, bodyHits * 6);

    // Penalize sections dedicated exclusively to unrequested jurisdictions
    if (headingHits === 0 && topicScore === 0) {
      for (const [code, markers] of Object.entries(FOREIGN_ONLY_MARKERS)) {
        if (requestedCodes.has(code)) continue;
        if (code === 'CA' && requestedCodes.has('US-CA')) {
          if (markers.some((m) => headingLower.includes(m))) jurScore -= 42;
          continue;
        }
        if (code === 'UK' && requestedCodes.has('EU')) continue;
        if (markers.some((m) => headingLower.includes(m))) {
          jurScore -= 42;
        }
      }
    }
  }

  const total = affinity + topicScore + jurScore;
  if (!stance && !skill && topicList.length === 0 && requestedCodes.size === 0) {
    return 10;
  }
  if (!stance && !skill && jurScore <= 0 && topicScore <= 0) {
    return 0;
  }
  return total;
}

function formatSectionCompact(sec, { includeExamples = true, includeFallback = true } = {}) {
  const lines = [`### ${sec.heading} \`[${sec.file} L${sec.startLine}-L${sec.endLine}]\``];
  const bullets = [];
  let inExampleQuote = false;
  let currentBlockLabel = '';

  for (const raw of sec.bodyLines) {
    const trimmed = raw.trim();
    if (!trimmed || trimmed === '---') continue;

    if (/^[-*]\s*\*\*(?:示例|英文条款|示例英文|参考条款)/.test(trimmed)) {
      currentBlockLabel = 'example';
      inExampleQuote = true;
      if (includeExamples) bullets.push(trimmed);
      continue;
    }
    if (/^[-*]\s*\*\*(?:可接受折中|退而求其次)/.test(trimmed)) {
      currentBlockLabel = 'fallback';
      inExampleQuote = false;
      if (includeFallback) bullets.push(trimmed);
      continue;
    }
    if (/^[-*]\s*\*\*(?:风险说明|首选方案|底线)/.test(trimmed)) {
      currentBlockLabel = 'core';
      inExampleQuote = false;
      bullets.push(trimmed);
      continue;
    }

    if (trimmed.startsWith('>')) {
      if (includeExamples && currentBlockLabel === 'example') {
        bullets.push(trimmed);
      }
      continue;
    }

    if (currentBlockLabel === 'fallback' && !includeFallback) continue;
    if (currentBlockLabel === 'example' && !includeExamples) continue;
    bullets.push(raw);
  }

  if (bullets.length === 0) {
    lines.push(sec.bodyText);
  } else {
    lines.push(...bullets);
  }
  lines.push('');
  return lines.join('\n');
}

function parseRegulatoryTracker(rootDir, { requestedCodes, trackerCodes, topicList }) {
  const rtPath = path.join(rootDir, 'knowledge', 'regulatory-tracker.md');
  if (!fs.existsSync(rtPath)) return [];

  const lines = fs.readFileSync(rtPath, 'utf8').split(/\r?\n/);
  const matched = [];
  const hasUsSub = Array.from(requestedCodes).some((c) => c.startsWith('US-'));

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!line.startsWith('|') || line.includes('---|---')) continue;
    const cells = line
      .split('|')
      .slice(1, -1)
      .map((c) => c.trim());
    if (cells.length < 4 || cells[0] === '法域') continue;

    const code = cells[0].replace(/\*\*/g, '').trim().toUpperCase();
    const regulation = cells[1].replace(/\*\*/g, '').trim();
    const timing = cells[2].replace(/\*\*/g, '').trim();
    const impact = cells[3].replace(/\*\*/g, '').trim();
    const rowTextLower = `${code} ${regulation} ${timing} ${impact}`.toLowerCase();

    const codeHit = trackerCodes.size > 0 && trackerCodes.has(code);
    const topicHit = topicList.length > 0 && topicList.some((t) => rowTextLower.includes(t));
    const directRequested = requestedCodes.has(code) || (code === 'US' && hasUsSub);

    if (codeHit || topicHit) {
      matched.push({
        jurisdiction: code,
        regulation,
        timing,
        impact,
        lineNumber: i + 1,
        directRequested,
        exactMatch: trackerCodes.has(code) && code !== 'EU',
        topicHit,
      });
    }
  }

  return matched;
}

function formatTrackerSection(rows, { compactImpact = false } = {}) {
  if (!rows || rows.length === 0) return '';
  const lines = [
    '## 3. 命中法域合规法规节点 (`knowledge/regulatory-tracker.md`)',
    '',
    '| 法域 | 法规与编号 | 关键时间节点 | 核心业务影响 | 行号 |',
    '|---|---|---|---|---|',
  ];
  for (const r of rows) {
    const esc = (s) => String(s || '').replace(/\|/g, '\\|');
    let impact = esc(r.impact);
    if (compactImpact && impact.length > 96) {
      impact = impact.slice(0, 93).trimEnd() + '...';
    }
    lines.push(`| **${r.jurisdiction}** | ${esc(r.regulation)} | ${esc(r.timing)} | ${impact} | L${r.lineNumber} |`);
  }
  lines.push('');
  return lines.join('\n');
}

function assembleMarkdown({
  header,
  profileMd,
  baselineCard,
  sectionEntries,
  trackerRows,
  includeExamples,
  includeFallback,
  compactImpact,
}) {
  const parts = [header];
  if (profileMd) parts.push(profileMd.trimEnd(), '');
  if (sectionEntries.length > 0 || baselineCard) {
    parts.push('## 2. 命中 Playbook 核心指引（按相关度排序）', '');
    if (baselineCard) parts.push(baselineCard.trimEnd(), '');
    for (const entry of sectionEntries) {
      parts.push(
        formatSectionCompact(entry.section, {
          includeExamples,
          includeFallback,
        }).trimEnd(),
        ''
      );
    }
  }
  if (trackerRows.length > 0) {
    parts.push(formatTrackerSection(trackerRows, { compactImpact }).trimEnd(), '');
  }
  return parts.join('\n').trimEnd() + '\n';
}

export async function buildContextPack({
  rootDir = DEFAULT_ROOT,
  stance = '',
  jurisdiction = '',
  topics = '',
  skill = '',
  maxBytes = 14000,
} = {}) {
  const resolvedRoot = rootDir ? path.resolve(rootDir) : DEFAULT_ROOT;
  const normStance = String(stance || '').trim().toLowerCase();
  const normSkill = String(skill || '').trim().toLowerCase();
  const topicList = parseTopics(topics);
  const jurisdictionQuery = parseQueryJurisdictions(jurisdiction);
  const budget = Math.max(512, Number(maxBytes) || 14000);

  const headerLines = [
    '# ExampleCo 法务上下文精简包（Context Pack）',
    '',
    `> **检索条件**：立场=\`${normStance || '未指定'}\` | 技能=\`${normSkill || '自动'}\` | 法域=\`${jurisdiction || '全部'}\` | 主题=\`${topics || '全部'}\` | 预算上限=\`${budget} B\``,
    '',
  ];
  const header = headerLines.join('\n');

  const profileMd = parseCompanyProfile(
    resolvedRoot,
    normStance,
    jurisdictionQuery.requestedCodes,
    topicList
  );

  const { sections, masterBaselineCard } = parsePlaybooks(resolvedRoot);
  const scoredSections = sections
    .map((sec) => ({
      section: sec,
      score: scoreSection(sec, {
        stance: normStance,
        skill: normSkill,
        topicList,
        jurisdictionQuery,
      }),
    }))
    .filter((x) => x.score > 0)
    .sort((a, b) => b.score - a.score);

  const includeMasterCard =
    Boolean(masterBaselineCard) &&
    (normStance === 'sell' ||
      normSkill === 'distribution-agreement' ||
      topicList.some((t) => /distribut|经销|master|模板|rot|moq|rebate/.test(t)));

  let trackerRows = parseRegulatoryTracker(resolvedRoot, {
    requestedCodes: jurisdictionQuery.requestedCodes,
    trackerCodes: jurisdictionQuery.trackerCodes,
    topicList,
  });

  // Order tracker rows: topicHit > directly requested jurisdiction > exact country > EU-expanded
  trackerRows.sort((a, b) => {
    const scoreA = (a.topicHit ? 8 : 0) + (a.directRequested ? 4 : 0) + (a.exactMatch ? 2 : 0);
    const scoreB = (b.topicHit ? 8 : 0) + (b.directRequested ? 4 : 0) + (b.exactMatch ? 2 : 0);
    return scoreB - scoreA || a.lineNumber - b.lineNumber;
  });

  // Round-robin across matched jurisdictions when capping to 6 so multi-region queries (e.g. EU,UAE) cover every region
  if (trackerRows.length > 6) {
    const byJur = new Map();
    for (const row of trackerRows) {
      if (!byJur.has(row.jurisdiction)) byJur.set(row.jurisdiction, []);
      byJur.get(row.jurisdiction).push(row);
    }
    const picked = [];
    const keys = Array.from(byJur.keys());
    let round = 0;
    while (picked.length < 6) {
      let added = false;
      for (const k of keys) {
        const list = byJur.get(k);
        if (round < list.length) {
          picked.push(list[round]);
          added = true;
          if (picked.length >= 6) break;
        }
      }
      if (!added) break;
      round++;
    }
    trackerRows = picked;
  }

  // For employ stance without product/privacy topics, cap tracker rows to keep Context Pack laser-focused
  if (normStance === 'employ' && topicList.length === 0 && trackerRows.length > 4) {
    const exactOrPrivacy = trackerRows.filter(
      (r) => r.directRequested || r.exactMatch || /隐私|数据|PDPL|CPPA|GDPR/i.test(r.regulation)
    );
    trackerRows = exactOrPrivacy.slice(0, 4);
  }

  // Cap initial tracker rows to top 6 so packs stay compact and balanced
  if (trackerRows.length > 6) {
    trackerRows = trackerRows.slice(0, 6);
  }

  let selectedEntries = [...scoredSections];
  let selectedTracker = [...trackerRows];
  let selectedBaseline = includeMasterCard ? masterBaselineCard : '';
  let includeExamples = true;
  let includeFallback = true;
  let compactImpact = selectedTracker.length > 3;

  const rebuild = () =>
    assembleMarkdown({
      header,
      profileMd,
      baselineCard: selectedBaseline,
      sectionEntries: selectedEntries,
      trackerRows: selectedTracker,
      includeExamples,
      includeFallback,
      compactImpact,
    });

  let markdown = rebuild();
  const softTarget = Math.min(budget, 10000);

  // Condense boilerplate examples/fallbacks first to target crisp 2-10 KB packs
  if (Buffer.byteLength(markdown, 'utf8') > softTarget) {
    includeExamples = false;
    compactImpact = true;
    markdown = rebuild();
  }
  if (Buffer.byteLength(markdown, 'utf8') > softTarget) {
    includeFallback = false;
    markdown = rebuild();
  }

  // Strictly enforce budget while balancing Playbook sections & Tracker rows
  if (Buffer.byteLength(markdown, 'utf8') > budget) {
    while (Buffer.byteLength(markdown, 'utf8') > budget && selectedTracker.length > 3) {
      selectedTracker = selectedTracker.slice(0, selectedTracker.length - 1);
      markdown = rebuild();
    }
    while (Buffer.byteLength(markdown, 'utf8') > budget && selectedEntries.length > 4) {
      selectedEntries = selectedEntries.slice(0, selectedEntries.length - 1);
      markdown = rebuild();
    }
    while (Buffer.byteLength(markdown, 'utf8') > budget && selectedTracker.length > 0) {
      selectedTracker = selectedTracker.slice(0, selectedTracker.length - 1);
      markdown = rebuild();
    }
    while (Buffer.byteLength(markdown, 'utf8') > budget && selectedEntries.length > 1) {
      selectedEntries = selectedEntries.slice(0, selectedEntries.length - 1);
      markdown = rebuild();
    }
    if (Buffer.byteLength(markdown, 'utf8') > budget && selectedBaseline) {
      selectedBaseline = '';
      markdown = rebuild();
    }
    if (Buffer.byteLength(markdown, 'utf8') > budget) {
      const outLines = markdown.split(/\r?\n/);
      while (outLines.length > 1 && Buffer.byteLength(outLines.join('\n') + '\n', 'utf8') > budget) {
        outLines.pop();
      }
      markdown = outLines.join('\n').trimEnd() + '\n';
    }
  }

  const matchedPlaybooks = Array.from(new Set(selectedEntries.map((e) => e.section.file)));
  const byteLength = Buffer.byteLength(markdown, 'utf8');

  return {
    markdown,
    matchedPlaybooks,
    matchedTrackerRows: selectedTracker,
    byteLength,
  };
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.includes('--help') || args.includes('-h')) {
    printHelp();
    process.exit(0);
  }

  let stance = '';
  let jurisdiction = '';
  let topics = '';
  let skill = '';
  let outPath = null;
  let maxBytes = 14000;
  let rootDir = DEFAULT_ROOT;
  let jsonOut = false;

  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--stance' && args[i + 1] !== undefined) stance = args[++i];
    else if (a === '--jurisdiction' && args[i + 1] !== undefined) jurisdiction = args[++i];
    else if ((a === '--topic' || a === '--topics') && args[i + 1] !== undefined) topics = args[++i];
    else if (a === '--skill' && args[i + 1] !== undefined) skill = args[++i];
    else if (a === '--out' && args[i + 1] !== undefined) outPath = args[++i];
    else if (a === '--max-bytes' && args[i + 1] !== undefined) maxBytes = Number(args[++i]);
    else if (a === '--root' && args[i + 1] !== undefined) rootDir = path.resolve(args[++i]);
    else if (a === '--json') jsonOut = true;
  }

  try {
    const res = await buildContextPack({
      rootDir,
      stance,
      jurisdiction,
      topics,
      skill,
      maxBytes,
    });

    if (outPath) {
      fs.mkdirSync(path.dirname(path.resolve(outPath)), { recursive: true });
      fs.writeFileSync(outPath, res.markdown, 'utf8');
      console.log(
        `已生成精简法务上下文包 (${res.byteLength} B, 命中 ${res.matchedPlaybooks.length} 份 Playbook / ${res.matchedTrackerRows.length} 条法规): ${outPath}`
      );
    } else if (jsonOut) {
      process.stdout.write(JSON.stringify(res, null, 2) + '\n');
    } else {
      process.stdout.write(res.markdown);
    }
  } catch (err) {
    console.error(`错误: playbook-query 执行失败 — ${err.message}`);
    process.exit(1);
  }
}
