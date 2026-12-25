#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import { formatShortParagraphId, inspectDocxParagraphs, parseParagraphId } from './docx-redline.mjs';

const STANDARD_DISCLAIMER = '本意见基于所提供信息，供内部决策参考；重大事项建议征询当地执业律师。';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const VALID_STANCES = new Set(['sell', 'buy', 'employ', 'auto']);

const STANDARD_EXAMPLECO_ENTITIES = [
  {
    name: 'ExampleCo Technology (USA) Co., Ltd.',
    re: /\bExampleCo\s+Technology\s*\(\s*USA\s*\)\s*Co\.?,?\s*Ltd\.?/gi,
  },
  {
    name: 'ExampleCo Innovation Technology (Hong Kong) Limited',
    re: /\bExampleCo\s+Innovation\s+Technology\s*\(\s*Hong\s*Kong\s*\)\s*Limited\b/gi,
  },
  {
    name: 'ExampleCo Technology DE GmbH',
    re: /\bExampleCo\s+Technology\s+DE\s+GmbH\b/gi,
  },
];

const UNAPPROVED_EXAMPLECO_RE =
  /\bExampleCo(?:\s+(?:Technology|Robotics|Intelligent|Smart|Home|USA|U\.S\.|US|DE|Germany|EU|Europe|UK|HK|Hong\s+Kong|Asia|International|Global))*\s*,?\s*(?:Inc\.?|LLC|L\.L\.C\.|Corp\.?|Corporation|GmbH|Co\.?,?\s*Ltd\.?|Ltd\.?|Limited|Pte\.?\s*Ltd\.?|S\.A\.R\.L\.?|B\.V\.?|S\.L\.?|S\.r\.l\.?)(?![A-Za-z0-9_])/gi;

function printHelp() {
  console.log(`用法:
  node tools/contract-lint.mjs <合同或清洁稿.docx|md> [--stance sell|buy|employ|auto] [--jurisdiction EU,DE,UK,US,US-CA,AU,UAE,KSA] [--redline <修订稿.docx>] [--report <审核报告.md>] [--strict] [--json]

说明:
  零 Token 毫秒级静态法务与交付物门禁扫描器：
  1. 扫描未填占位符（[●]、[TBD]、[xxxx]、[Address] 等）及断链交叉引用（Section [●]、Clause [TBD]、Article __ 等）。
  2. ExampleCo 签约主体一致性校验：识别 USA / HK / DE 标准主体及未备案非标准主体（ExampleCo Inc. / ExampleCo LLC），防范首尾主体混写。
  3. 校验 Word 清洁稿零修订/零批注残留，修订稿开启 <w:trackRevisions/> 及 Public_Example_Reviewer 署名；自动识别双语双栏表格并核查单栏漏改及语言主效力条款。
  4. 按卖方 (--stance sell)、买方 (--stance buy)、海外用工/承包 (--stance employ) 或自动识别 (--stance auto) 静态扫描红线信号。
  5. 当传入 --report 时，校验标准免责声明、全局三档建议、>=2 个 🔴/🟠 分节的逐节完整性，以及报告引用之段落短 ID（#N）与原文引语连续性（Citation Grounding，防跨段拼接与错引）。
  6. 传入 --json 输出结构化 JSON 结果。`);
}

function splitSentences(text) {
  return String(text ?? '')
    .split(/(?<=[.;!?\n])\s+|\r?\n/)
    .map((s) => s.trim())
    .filter(Boolean);
}

function parseJurisdictions(str) {
  if (!str) return new Set();
  const tokens = String(str)
    .toUpperCase()
    .split(/[,;/|\s]+/)
    .map((t) => t.trim())
    .filter(Boolean);
  const set = new Set(tokens);
  for (const tok of [...set]) {
    if (/^US-[A-Z]{2}$/.test(tok)) {
      set.add('US');
    }
    if (tok === 'CALIFORNIA') {
      set.add('US');
      set.add('US-CA');
    }
    if (tok === 'TEXAS') {
      set.add('US');
      set.add('US-TX');
    }
    if (tok === 'GERMANY') set.add('DE');
    if (tok === 'FRANCE') set.add('FR');
    if (tok === 'ITALY') set.add('IT');
    if (tok === 'SPAIN') set.add('ES');
    if (tok === 'PORTUGAL') set.add('PT');
    if (tok === 'GB' || tok === 'UNITEDKINGDOM') set.add('UK');
    if (tok === 'AUSTRALIA') set.add('AU');
    if (tok === 'SINGAPORE') set.add('SG');
    if (tok === 'CHINA' || tok === 'PRC') set.add('CN');
    if (tok === 'AE' || tok === 'DUBAI') set.add('UAE');
    if (tok === 'SA' || tok === 'SAUDI') set.add('KSA');
  }
  for (const euCountry of ['FR', 'DE', 'IT', 'ES', 'PT', 'NL', 'BE', 'EEA']) {
    if (set.has(euCountry)) set.add('EU');
  }
  return set;
}

function getLocalName(node) {
  return node.localName || (node.nodeName ? node.nodeName.replace(/^[^:]+:/, '') : '');
}

function getChildElements(node, localName = null) {
  const res = [];
  if (!node) return res;
  for (let c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1) {
      if (!localName || getLocalName(c) === localName) res.push(c);
    }
  }
  return res;
}

async function loadDocumentUnits(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === '.docx') {
    const items = await inspectDocxParagraphs(filePath, {
      includeHeadersFooters: true,
      includeNotes: true,
    });
    return items.map((it) => {
      const parsed = parseParagraphId(it.id);
      return {
        id: formatShortParagraphId(it.part, parsed.index),
        part: it.part,
        index: parsed.index,
        inTable: Boolean(it.inTable),
        tableIndex: it.tableIndex,
        rowIndex: it.rowIndex,
        cellIndex: it.cellIndex,
        numbered: Boolean(it.numbered),
        style: it.style || '',
        text: it.text,
      };
    });
  }
  const raw = fs.readFileSync(filePath, 'utf8');
  return raw
    .split(/\r?\n/)
    .map((text, idx) => ({
      id: `L${idx + 1}`,
      part: 'text',
      index: idx,
      inTable: false,
      numbered: false,
      style: '',
      text: text.trim(),
    }))
    .filter((u) => u.text.length > 0);
}

async function inspectDocxMarkupHealth(docxPath) {
  const zip = await JSZip.loadAsync(fs.readFileSync(docxPath));
  const parser = new DOMParser();
  let insCount = 0;
  let delCount = 0;
  let commentAnchorCount = 0;
  const authors = new Set();

  const xmlParts = Object.keys(zip.files).filter((n) =>
    /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(n)
  );
  for (const part of xmlParts) {
    const xmlStr = await zip.file(part).async('string');
    const doc = parser.parseFromString(xmlStr, 'text/xml');
    for (const tag of ['ins', 'del']) {
      const els = Array.from(doc.getElementsByTagNameNS(W_NS, tag));
      if (tag === 'ins') insCount += els.length;
      else delCount += els.length;
      for (const el of els) {
        const au = el.getAttribute('w:author') || el.getAttributeNS(W_NS, 'author');
        if (au) authors.add(au);
      }
    }
    for (const tag of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
      commentAnchorCount += doc.getElementsByTagNameNS(W_NS, tag).length;
    }
  }

  let commentCount = 0;
  const commentDatesByAuthor = {};
  if (zip.file('word/comments.xml')) {
    const cXml = await zip.file('word/comments.xml').async('string');
    const cDoc = parser.parseFromString(cXml, 'text/xml');
    const cEls = Array.from(cDoc.getElementsByTagNameNS(W_NS, 'comment'));
    commentCount = cEls.length;
    for (const cEl of cEls) {
      const au = cEl.getAttribute('w:author') || cEl.getAttributeNS(W_NS, 'author') || '(unknown)';
      if (au !== '(unknown)') authors.add(au);
      const dt = cEl.getAttribute('w:date') || cEl.getAttributeNS(W_NS, 'date') || '';
      if (!commentDatesByAuthor[au]) commentDatesByAuthor[au] = [];
      commentDatesByAuthor[au].push(dt);
    }
  }

  let trackRevisions = false;
  if (zip.file('word/settings.xml')) {
    const sXml = await zip.file('word/settings.xml').async('string');
    trackRevisions = /<w:trackRevisions\b/i.test(sXml);
  }

  return {
    insCount,
    delCount,
    commentAnchorCount,
    commentCount,
    commentDatesByAuthor,
    hasCommentsXml: Boolean(zip.file('word/comments.xml')),
    trackRevisions,
    authors: Array.from(authors),
  };
}

function getCellPlainText(tc) {
  let out = '';
  function walk(node) {
    for (let c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const ln = getLocalName(c);
      if (ln === 'pPr' || ln === 'tcPr' || ln === 'rPr' || ln === 'instrText' || ln === 'fldChar') continue;
      if (ln === 't' || ln === 'delText') {
        out += c.textContent || '';
      } else if (ln === 'tab' || ln === 'br') {
        out += ' ';
      } else {
        walk(c);
      }
    }
  }
  walk(tc);
  return out.replace(/\s+/g, ' ').trim();
}

function hasCellTrackMarkup(tc) {
  for (const tag of ['ins', 'del', 'moveTo', 'moveFrom']) {
    if (tc.getElementsByTagNameNS(W_NS, tag).length > 0) return true;
  }
  return false;
}

function classifyColumnLanguage(text) {
  const s = String(text || '');
  const cjk = (s.match(/[\u4E00-\u9FFF\u3400-\u4DBF]/g) || []).length;
  const arabic = (s.match(/[\u0600-\u06FF]/g) || []).length;
  const latin = (s.match(/[A-Za-zÀ-ÿ]/g) || []).length;

  if (cjk >= 3 && cjk >= latin * 0.2) return 'zh';
  if (arabic >= 4 && arabic >= latin * 0.2) return 'ar';

  const deUmlauts = (s.match(/[äöüßÄÖÜ]/g) || []).length * 2;
  const deWords = (
    s.match(
      /\b(?:der|die|das|den|dem|des|und|oder|nicht|für|mit|von|bei|nach|auf|aus|über|unter|durch|zwischen|ist|sind|wird|werden|kann|muss|darf|hat|haben|ein|eine|einer|eines|einem|einen|als|auch|sowie|gemäß|sofern|soweit|Vertrag|Arbeitsvertrag|Arbeitnehmer|Arbeitgeber|Vergütung|Kündigung|Kündigungsfrist|Urlaub|Mindesturlaub|Zusatzurlaub|Geheimhaltung|GmbH|Fassung|maßgeblich|Ausschlussfrist|Probezeit|Tätigkeit|Arbeitszeit|Absatz|Deutsch)\b/gi
    ) || []
  ).length;
  const deScore = deUmlauts + deWords;

  const frAccents = (s.match(/[éèêëàâùûôîïçœæ]/gi) || []).length * 2;
  const frWords = (
    s.match(
      /\b(?:le|la|les|des|du|une|pour|avec|dans|sur|par|est|sont|sera|peut|doit|contrat|société|travail|salarié|employeur|rémunération|résiliation|confidentialité|français)\b/gi
    ) || []
  ).length;
  const frScore = frAccents + frWords;

  const esAccents = (s.match(/[ñáéíóúü¿¡]/gi) || []).length * 2;
  const esWords = (
    s.match(
      /\b(?:el|la|los|las|del|para|con|por|son|será|contrato|empresa|trabajador|empleador|español)\b/gi
    ) || []
  ).length;
  const esScore = esAccents + esWords;

  const enWords = (
    s.match(
      /\b(?:the|and|or|not|for|with|from|by|in|on|at|to|of|between|this|that|shall|will|may|must|has|have|is|are|be|agreement|contract|employment|employee|employer|company|party|parties|termination|notice|compensation|salary|vacation|leave|confidentiality|governing|law|prevail|prevails|version|language|section|clause|article|english)\b/gi
    ) || []
  ).length;

  const maxNonEn = Math.max(deScore, frScore, esScore);
  if (deScore >= 3 && deScore >= maxNonEn && deScore > enWords) return 'de';
  if (frScore >= 3 && frScore >= maxNonEn && frScore > enWords) return 'fr';
  if (esScore >= 3 && esScore >= maxNonEn && esScore > enWords) return 'es';
  if (enWords >= 2) return 'en';
  if (cjk >= 2) return 'zh';
  if (latin >= 10) return 'latin';
  return 'unknown';
}

async function inspectDocxBilingualTables(docxPath, { checkRedlineAsymmetry = false } = {}) {
  const zip = await JSZip.loadAsync(fs.readFileSync(docxPath));
  if (!zip.file('word/document.xml')) {
    return { bilingualTables: [], asymmetries: [], hasAnyTrackChanges: false };
  }
  const parser = new DOMParser();
  const xmlStr = await zip.file('word/document.xml').async('string');
  const doc = parser.parseFromString(xmlStr, 'text/xml');
  const tblNodes = Array.from(doc.getElementsByTagNameNS(W_NS, 'tbl'));

  const hasAnyTrackChanges =
    doc.getElementsByTagNameNS(W_NS, 'ins').length > 0 ||
    doc.getElementsByTagNameNS(W_NS, 'del').length > 0;

  const bilingualTables = [];
  const asymmetries = [];

  for (let tblIdx = 0; tblIdx < tblNodes.length; tblIdx++) {
    const tbl = tblNodes[tblIdx];
    const rows = getChildElements(tbl, 'tr');
    if (rows.length < 3) continue;

    const twoColRows = [];
    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const tcs = getChildElements(rows[rIdx], 'tc');
      if (tcs.length === 2) {
        const text0 = getCellPlainText(tcs[0]);
        const text1 = getCellPlainText(tcs[1]);
        twoColRows.push({ rIdx, tcs, text0, text1 });
      }
    }

    if (twoColRows.length < 3) continue;
    const bothNonEmpty = twoColRows.filter((r) => r.text0.length > 0 && r.text1.length > 0);
    if (bothNonEmpty.length < Math.max(3, Math.ceil(twoColRows.length * 0.5))) continue;

    const col0All = bothNonEmpty.map((r) => r.text0).join(' ');
    const col1All = bothNonEmpty.map((r) => r.text1).join(' ');
    const lang0 = classifyColumnLanguage(col0All);
    const lang1 = classifyColumnLanguage(col1All);

    const knownLangs = new Set(['zh', 'ar', 'de', 'fr', 'es', 'en']);
    const isDifferentLangs =
      (knownLangs.has(lang0) && knownLangs.has(lang1) && lang0 !== lang1) ||
      ((lang0 === 'zh' || lang0 === 'ar') && lang1 !== lang0 && col1All.length >= 10) ||
      ((lang1 === 'zh' || lang1 === 'ar') && lang0 !== lang1 && col0All.length >= 10);

    if (!isDifferentLangs) continue;

    bilingualTables.push({
      tableIndex: tblIdx,
      rowCount: rows.length,
      lang0,
      lang1,
    });

    if (checkRedlineAsymmetry) {
      for (const row of twoColRows) {
        const hasEdit0 = hasCellTrackMarkup(row.tcs[0]);
        const hasEdit1 = hasCellTrackMarkup(row.tcs[1]);
        if ((hasEdit0 && !hasEdit1) || (!hasEdit0 && hasEdit1)) {
          asymmetries.push({
            tableIndex: tblIdx,
            rowIndex: row.rIdx,
            editedSide: hasEdit0 ? '左栏(Col 1)' : '右栏(Col 2)',
          });
        }
      }
    }
  }

  return { bilingualTables, asymmetries, hasAnyTrackChanges };
}

function detectStance(fullText, contractPath = '') {
  const combined = `${path.basename(contractPath || '')}\n${fullText}`;
  const scores = { employ: 0, buy: 0, sell: 0 };

  const employStrong = [
    /\b(?:employment\s+agreement|offer\s+letter|independent\s+contractor|consulting\s+agreement|consultant\s+agreement|PIIA|invention\s+assignment|employee\s+handbook|Arbeitsvertrag|Dienstvertrag|Dienstleistungsvereinbarung|Freier?\s+Mitarbeiter)\b/gi,
    /劳动合同|雇佣协议|聘用合同|独立承包|顾问协议/g,
  ];
  const employMed = [
    /\b(?:Arbeitnehmer|Arbeitgeber|PEO|co-employ(?:er|ment)|leased\s+employee|Worksite\s+Employer|At-Will|FLSA|Bus\.\s*&\s*Prof\.\s*Code|§\s*16600|§\s*2870|49\.44\.140|765\s+ILCS\s+1060|18\s+U\.S\.C\.\s*§?\s*1833|NachwG|Mindesturlaub|Ausschlussfrist|Probezeit|Kündigungsfrist|sham\s+contracting|right\s+of\s+substitution|paid\s+annual\s+leave|employee\s+benefits|non-compete|non-competition)\b/gi,
  ];

  const buyStrong = [
    /\b(?:SaaS|subscription\s+agreement|master\s+services\s+agreement|statement\s+of\s+work|fulfillment\s+agreement|consignment\s+agreement|3PL\s+agreement|non-disclosure\s+agreement|mutual\s+confidentiality|MNDA|vendor\s+agreement|service\s+agreement)\b/gi,
    /海外仓|寄售协议|保密协议|采购合同|服务协议/g,
  ];
  const buyMed = [
    /\b(?:UCC-1|9-324|warehouseman'?s\s+lien|residuals?|unaided\s+memory|then-current\s+list\s+price|data\s+portability|work(?:s)?\s+made\s+for\s+hire|service\s+provider|deliverables|W-9|W-8BEN|consign|3pl|warehouse|fulfillment)\b/gi,
  ];

  const sellStrong = [
    /\b(?:distribution\s+agreement|master\s+distribution|distributorship|reseller\s+agreement|authorized\s+dealer)\b/gi,
    /经销协议|分销协议|代理协议/g,
  ];
  const sellMed = [
    /\b(?:distributor|passive\s+sales|active\s+sales|minimum\s+purchase|MOQ|commercial\s+agent|Incoterms|HGB\s*§?\s*89b|L\.\s*442-1|best\s+efforts|resale\s+price)\b/gi,
  ];

  const countHits = (patterns, weight) => {
    let total = 0;
    for (const re of patterns) {
      const m = combined.match(re);
      if (m) total += m.length * weight;
    }
    return total;
  };

  scores.employ += countHits(employStrong, 4) + countHits(employMed, 2);
  scores.buy += countHits(buyStrong, 4) + countHits(buyMed, 2);
  scores.sell += countHits(sellStrong, 4) + countHits(sellMed, 2);

  const ranked = Object.entries(scores).sort((a, b) => b[1] - a[1]);
  if (ranked[0][1] <= 0) return null;
  return ranked[0][0];
}

function analyzeExampleCoEntities(units, highs, warnings) {
  const occurrences = [];
  const detectedSet = new Set();

  for (let idx = 0; idx < units.length; idx++) {
    const u = units[idx];
    let masked = u.text;

    for (const std of STANDARD_EXAMPLECO_ENTITIES) {
      const re = new RegExp(std.re.source, std.re.flags);
      let m;
      while ((m = re.exec(u.text)) !== null) {
        detectedSet.add(std.name);
        occurrences.push({
          entity: std.name,
          approved: true,
          unitIdx: idx,
          unitId: u.id,
          text: u.text,
        });
      }
      masked = masked.replace(new RegExp(std.re.source, std.re.flags), (s) => ' '.repeat(s.length));
    }

    const unappRe = new RegExp(UNAPPROVED_EXAMPLECO_RE.source, UNAPPROVED_EXAMPLECO_RE.flags);
    let um;
    while ((um = unappRe.exec(masked)) !== null) {
      const rawName = um[0].replace(/\s+/g, ' ').trim();
      detectedSet.add(rawName);
      occurrences.push({
        entity: rawName,
        approved: false,
        unitIdx: idx,
        unitId: u.id,
        text: u.text,
      });
      highs.push(
        `[主体校验] ${u.id}: 检测到非标准/未备案 ExampleCo 主体名称 "${rawName}"，请替换为已确认主体（ExampleCo Technology (USA) Co., Ltd. / ExampleCo Innovation Technology (Hong Kong) Limited / ExampleCo Technology DE GmbH）`
      );
    }
  }

  if (occurrences.length >= 2) {
    const distinctEntities = Array.from(new Set(occurrences.map((o) => o.entity)));
    if (distinctEntities.length >= 2) {
      let sigStartIdx = -1;
      for (let i = 1; i < units.length; i++) {
        if (
          /\b(?:IN\s+WITNESS\s+WHEREOF|EXECUTED\s+(?:AS\s+OF|BY)|SIGNATURES?\s*:|For\s+and\s+on\s+behalf\s+of|SIGNED\s+(?:BY|FOR)|AUTHORIZED\s+SIGNATURE|Unterschrift(?:en)?|Ort,\s*Datum)\b|签署栏|签字|盖章|代表签署/i.test(
            units[i].text
          )
        ) {
          sigStartIdx = i;
          break;
        }
      }

      let preambleEndIdx = Math.min(units.length - 1, Math.max(0, Math.floor(units.length * 0.3)));
      for (let i = 1; i < units.length; i++) {
        if (/^(?:RECITALS|WHEREAS|ARTICLE\s+1\b|SECTION\s+1\b|DEFINITIONS\b|§\s*1\b|1\.\s+[A-Z])/i.test(units[i].text)) {
          preambleEndIdx = i - 1;
          break;
        }
      }

      const preambleSet = new Set(
        occurrences.filter((o) => o.unitIdx <= preambleEndIdx).map((o) => o.entity)
      );
      const sigSet = new Set(
        sigStartIdx !== -1
          ? occurrences.filter((o) => o.unitIdx >= sigStartIdx).map((o) => o.entity)
          : []
      );

      let emittedMismatch = false;
      if (preambleSet.size > 0 && sigSet.size > 0) {
        const preambleOnly = Array.from(preambleSet).filter((e) => !sigSet.has(e));
        const sigOnly = Array.from(sigSet).filter((e) => !preambleSet.has(e));
        if (preambleOnly.length > 0 && sigOnly.length > 0) {
          const sigText = units
            .slice(sigStartIdx)
            .map((u) => u.text)
            .join(' ');
          const hasExplicitAgency =
            /\b(?:as\s+(?:agent|authorized\s+signatory)\s+for|on\s+behalf\s+of\s+its\s+affiliate|affiliate\s+of)\b|受托|代表关联方/i.test(
              sigText
            );
          if (!hasExplicitAgency) {
            warnings.push(
              `[主体一致性] 合同首部签约主体 (${Array.from(preambleSet).join(', ')}) 与签章栏主体 (${Array.from(sigSet).join(', ')}) 不一致，严防首尾主体混写`
            );
            emittedMismatch = true;
          }
        }
      }

      if (!emittedMismatch) {
        const hasAffiliateWording = occurrences.some((o) => {
          if (/["“]?Affiliate["”]?\s+means/i.test(o.text)) return false;
          return /\b(?:affiliates?|subsidiar(?:y|ies)|parent\s+compan(?:y|ies)|group\s+compan(?:y|ies)|related\s+entit(?:y|ies)|sister\s+compan(?:y|ies))\b|关联方|关联公司|母公司|子公司/i.test(
            o.text
          );
        });
        if (!hasAffiliateWording) {
          warnings.push(
            `[主体一致性] 合同内混用多个 ExampleCo 主体（${distinctEntities.join(' vs ')}）且未见关联方授权说明，请核对签约主体一致性`
          );
        }
      }
    }
  }

  return Array.from(detectedSet);
}

function checkDanglingCrossReferences(units, warnings) {
  const seen = new Set();
  const addWarn = (key, msg) => {
    if (seen.has(key)) return;
    seen.add(key);
    warnings.push(msg);
  };

  const danglingRefRe =
    /\b(?:Sections?|Clauses?|Articles?|Paragraphs?|Schedules?|Annex(?:es)?|Exhibits?|Appendices|Appendix)\s+(?:\[[^\]]+\]|_{2,}|X{2,}|X+\.X+)(?![A-Za-z0-9_])/gi;
  const cnDanglingRe = /第\s*(?:\[[^\]]*\]|_{2,}|●+|X+)\s*[条款节项附件]/g;
  const wordBrokenRe =
    /Error!\s*Reference\s+source\s+not\s+found\.?|Fehler!\s*Verweisquelle\s+konnte\s+nicht\s+gefunden\s+werden\.?/gi;

  for (const u of units) {
    for (const m of u.text.matchAll(wordBrokenRe)) {
      addWarn(`${u.id}:broken:${m[0]}`, `[交叉引用] ${u.id}: 检测到 Word 断链域错误 "${m[0]}"`);
    }
    for (const m of u.text.matchAll(danglingRefRe)) {
      addWarn(`${u.id}:dangling:${m[0]}`, `[交叉引用] ${u.id}: 检测到未填交叉引用占位 "${m[0]}"`);
    }
    for (const m of u.text.matchAll(cnDanglingRe)) {
      addWarn(`${u.id}:cndangling:${m[0]}`, `[交叉引用] ${u.id}: 检测到未填中文交叉引用 "${m[0]}"`);
    }
  }

  // Self-reference consistency check when explicit text numbering is used (no <w:numPr> auto-numbering)
  const hasAutoNumbered = units.some((u) => u.numbered);
  if (hasAutoNumbered) return;

  const definedTopNums = new Set();
  const definedDottedNums = new Set();

  for (const u of units) {
    const t = u.text.trim();
    let m;
    if ((m = t.match(/^(?:\*\*)?(?:ARTICLE|SECTION)\s+(\d+)\b/i))) {
      definedTopNums.add(m[1]);
    } else if ((m = t.match(/^§\s*(\d+)\b/))) {
      definedTopNums.add(m[1]);
    } else if ((m = t.match(/^(?:\*\*)?(\d+)\.(?!\d)\s*\S/))) {
      definedTopNums.add(m[1]);
    }
    if ((m = t.match(/^(?:\*\*)?(\d+\.\d+(?:\.\d+)?)\b/))) {
      definedDottedNums.add(m[1]);
      definedTopNums.add(m[1].split('.')[0]);
    }
  }

  if (definedTopNums.size < 3) return;

  const selfRefRe = /\b(?:Section|Clause|Article)\s+(\d+(?:\.\d+)?)\b/gi;
  for (const u of units) {
    let m;
    while ((m = selfRefRe.exec(u.text)) !== null) {
      const refNum = m[1];
      const before = u.text.slice(Math.max(0, m.index - 45), m.index);
      const after = u.text.slice(m.index + m[0].length, m.index + m[0].length + 60);

      // Skip external statutory/regulatory citations
      if (
        /^\s*(?:\([a-z0-9]+\)\s*)*(?:of|under|in)\s+(?:the\s+)?(?:[A-Z]|French|German|California|US|U\.S\.|EU|UK|Spanish|Portuguese|Italian|Singapore|Hong\s+Kong|Regulation|Directive|Act|Code|Law|Labor|Bus\.|UCC|BGB|HGB|GDPR|PSTI|CRA)/i.test(
          after
        ) ||
        /\b(?:Regulation|Directive|Act|Law|Code|UCC|BGB|HGB|GDPR|ROSCA|FTC)\s*(?:\([^)]+\)\s*)?$/i.test(before)
      ) {
        continue;
      }

      const topNum = refNum.split('.')[0];
      if (!definedTopNums.has(topNum)) {
        addWarn(
          `${u.id}:selfref:${refNum}`,
          `[交叉引用] ${u.id}: 疑似断链自引用 "${m[0]}"（正文未检出第 ${topNum} 条/章）`
        );
      } else if (refNum.includes('.') && definedDottedNums.size >= 3 && !definedDottedNums.has(refNum)) {
        addWarn(
          `${u.id}:selfref:${refNum}`,
          `[交叉引用] ${u.id}: 疑似断链自引用 "${m[0]}"（正文未检出编号 ${refNum} 条款）`
        );
      }
    }
  }
}

export function normalizeForVerbatimMatch(str) {
  return String(str ?? '')
    .replace(/\u00AD/g, '')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

export function containsContinuousPassage(haystackNorm, needleNorm) {
  if (!haystackNorm || !needleNorm) return false;
  const startsWord = /^[a-z0-9]/.test(needleNorm);
  const endsWord = /[a-z0-9]$/.test(needleNorm);
  let fromIndex = 0;
  while (fromIndex <= haystackNorm.length - needleNorm.length) {
    const pos = haystackNorm.indexOf(needleNorm, fromIndex);
    if (pos === -1) return false;
    const end = pos + needleNorm.length;
    const leftOk = !startsWord || pos === 0 || !/[a-z0-9]/.test(haystackNorm[pos - 1]);
    const rightOk = !endsWord || end === haystackNorm.length || !/[a-z0-9]/.test(haystackNorm[end]);
    if (leftOk && rightOk) return true;
    fromIndex = pos + 1;
  }
  return false;
}

export function checkReportCitationGrounding(repText, units, reportBasename, warnings, info) {
  if (!repText || !Array.isArray(units) || units.length === 0) return { checkedIds: 0, checkedQuotes: 0, issues: 0 };

  const validIds = new Set();
  const unitMap = new Map();
  const normUnits = [];
  let maxBodyIdx = -1;

  for (let i = 0; i < units.length; i++) {
    const u = units[i];
    validIds.add(u.id);
    const norm = normalizeForVerbatimMatch(u.text);
    const entry = { ...u, norm, orderIdx: i };
    unitMap.set(u.id, entry);
    normUnits.push(entry);
    const bodyMatch = String(u.id).match(/^#(\d+)$/);
    if (bodyMatch) {
      const n = Number(bodyMatch[1]);
      if (n > maxBodyIdx) maxBodyIdx = n;
    }
  }

  const lines = repText.split(/\r?\n/);
  let inFence = false;
  const seenIssues = new Set();
  let checkedIds = 0;
  let checkedQuotes = 0;
  let issues = 0;

  const pushIssue = (key, msg) => {
    if (seenIssues.has(key)) return;
    seenIssues.add(key);
    issues++;
    warnings.push(msg);
  };

  const backtickIdRe = /`((?:(?:header|footer)\d+|footnote|endnote)?#\d+)`/gi;
  const explicitParaIdRe = /(?:段落|锚点|位置|源文|原文|para(?:graph)?\.?)\s*(#\d+)\b/gi;
  const partIdRe = /\b((?:header|footer)\d+#\d+)\b/gi;
  const explicitQuoteRe =
    /(?:原文(?:摘录|表述|条款)?|原始表述|Verbatim|Source\s+Quote|Quote)\s*[:：]\s*[“"]([^”"\r\n]{12,320})[”"]/gi;
  const longEnQuoteRe = /[“"]([A-Za-z][^”"\r\n]{34,260})[”"]/g;
  const suggestionLineRe = /(?:建议(?:改为|修改|替换|增补|修订|文本)|修改为|替换为|修订为|首选|退而求其次|底线|替代条款|新增条款)/;
  const draftBeforeRe = /(?:改为|修改为|替换为|修订为|增补|建议|例如|如|示例|模板|replace|draft|suggest|add)\s*[:：]?\s*$/i;

  for (let idx = 0; idx < lines.length; idx++) {
    const line = lines[idx];
    const lineNo = idx + 1;
    if (/^\s*```/.test(line)) {
      inFence = !inFence;
      continue;
    }
    if (inFence) continue;

    // 1. Collect and validate explicit paragraph IDs on this line
    const lineValidIds = [];
    const candidateIds = new Set();
    for (const re of [backtickIdRe, explicitParaIdRe, partIdRe]) {
      re.lastIndex = 0;
      let m;
      while ((m = re.exec(line)) !== null) {
        const refId = m[1].toLowerCase();
        candidateIds.add(refId);
      }
    }

    for (const refId of candidateIds) {
      checkedIds++;
      if (!validIds.has(refId)) {
        pushIssue(
          `id:${lineNo}:${refId}`,
          `[引语核验] 审核报告 "${reportBasename}" 第 ${lineNo} 行引用了源文档不存在的段落 ID "${refId}"（源文档共 ${units.length} 段${maxBodyIdx >= 0 ? `，最大正文 ID 为 #${maxBodyIdx}` : ''}）`
        );
      } else {
        lineValidIds.push(refId);
      }
    }

    // 2. Collect explicit verbatim source quotes on this line
    const quotesOnLine = [];
    explicitQuoteRe.lastIndex = 0;
    let qm;
    while ((qm = explicitQuoteRe.exec(line)) !== null) {
      quotesOnLine.push(qm[1]);
    }
    if (!suggestionLineRe.test(line)) {
      longEnQuoteRe.lastIndex = 0;
      while ((qm = longEnQuoteRe.exec(line)) !== null) {
        const before = line.slice(Math.max(0, qm.index - 24), qm.index);
        if (draftBeforeRe.test(before)) continue;
        const raw = qm[1];
        const wordCount = raw.trim().split(/\s+/).length;
        if (wordCount >= 6) {
          quotesOnLine.push(raw);
        }
      }
    }

    const dedupQuotes = Array.from(new Set(quotesOnLine));
    for (const rawQuote of dedupQuotes) {
      if (/\.\.\.|…|\[●|\[TBD|\[PARTY_|\[AMOUNT_|\[EMAIL_|___/.test(rawQuote)) continue;
      const normQuote = normalizeForVerbatimMatch(rawQuote);
      if (normQuote.length < 12) continue;
      checkedQuotes++;

      const matchingUnits = normUnits.filter((u) => containsContinuousPassage(u.norm, normQuote));
      const snippet = rawQuote.length > 64 ? `${rawQuote.slice(0, 61)}...` : rawQuote;

      if (matchingUnits.length === 0) {
        pushIssue(
          `quote:${lineNo}:${normQuote.slice(0, 40)}`,
          `[引语核验] 审核报告 "${reportBasename}" 第 ${lineNo} 行原文引语未在源合同任一段落中检出连续原文匹配（疑似改写、跨段拼接或错引）："${snippet}"`
        );
      } else if (lineValidIds.length > 0) {
        const anchoredOk = lineValidIds.some((id) => {
          const target = unitMap.get(id);
          if (!target) return false;
          return matchingUnits.some((mu) => Math.abs(mu.orderIdx - target.orderIdx) <= 1);
        });
        if (!anchoredOk) {
          const actualIds = matchingUnits
            .slice(0, 3)
            .map((u) => u.id)
            .join(', ');
          pushIssue(
            `drift:${lineNo}:${lineValidIds.join(',')}`,
            `[引语核验] 审核报告 "${reportBasename}" 第 ${lineNo} 行段落锚点 ${lineValidIds.join('/')} 与引语位置不符（实际位于 ${actualIds}）："${snippet}"`
          );
        }
      }
    }
  }

  if (checkedIds > 0 || checkedQuotes > 0) {
    info.push(
      `审核报告引用核验 (Citation Grounding): 校验段落 ID ${checkedIds} 处、原文引语 ${checkedQuotes} 处，检出偏差 ${issues} 处`
    );
  }
  return { checkedIds, checkedQuotes, issues };
}

function checkPerSectionReportGate(repText, reportBasename, errors, warnings) {
  const lines = repText.split(/\r?\n/);
  const h3Sections = [];
  let current = null;

  for (const line of lines) {
    const h3 = line.match(/^###\s+(.+)$/);
    if (h3) {
      if (current) h3Sections.push(current);
      current = { heading: h3[1].trim(), bodyLines: [] };
      continue;
    }
    if (/^#{1,2}\s+/.test(line) || /^---\s*$/.test(line)) {
      if (current) {
        h3Sections.push(current);
        current = null;
      }
      continue;
    }
    if (current) {
      current.bodyLines.push(line);
    }
  }
  if (current) h3Sections.push(current);

  const riskSections = h3Sections.filter((s) => /[🔴🟠]/.test(s.heading));
  if (riskSections.length < 2) return;

  for (const sec of riskSections) {
    const body = sec.bodyLines.join('\n');
    const hasFirst = /首选/.test(body);
    const hasBottom = /底线/.test(body);
    const hasBasisOrImpact = /(?:法域|依据|法律|法规|条文|影响|风险|后果|basis|impact)/i.test(body);

    if (!hasFirst || !hasBottom || !hasBasisOrImpact) {
      const isSummaryStyle = /(?:汇总|概览|总览|摘要|清单汇总|Summary)/i.test(sec.heading);
      const msg = `审核报告 "${reportBasename}" 分节 "${sec.heading}" 缺少完整要素（首选=${hasFirst}，底线=${hasBottom}，依据/影响=${hasBasisOrImpact}）`;
      if (isSummaryStyle) {
        warnings.push(`[报告分节提醒] ${msg}`);
      } else {
        errors.push(msg);
      }
    }
  }
}

export async function lintContractAndDeliverables({
  contractPath,
  stance = null,
  jurisdiction = '',
  redlinePath = null,
  reportPath = null,
}) {
  const errors = [];
  const highs = [];
  const warnings = [];
  const info = [];

  if (!fs.existsSync(contractPath)) {
    throw new Error(`找不到待检合同文件: "${contractPath}"`);
  }

  const units = await loadDocumentUnits(contractPath);
  const fullText = units.map((u) => u.text).join('\n');
  const jurisdictions = parseJurisdictions(jurisdiction);
  const inferredStance = detectStance(fullText, contractPath);
  const normalizedStance = stance ? String(stance).toLowerCase() : null;
  const effectiveStance = normalizedStance === 'auto' ? inferredStance : normalizedStance;
  const detectedStance = inferredStance || (effectiveStance && effectiveStance !== 'auto' ? effectiveStance : null);

  // 1. Placeholder scan
  const placeholderRe =
    /\[●[^\]]*\]|\[TBD\]|\[xxxx\]|\[year\/month\/date\]|\[Month\/Day\/Year\]|\[Address\]|\[DATE\]|\[amount\]|\[xx\]|\[\s*\]/gi;
  const placeholderHits = [];
  for (const u of units) {
    const matches = u.text.match(placeholderRe);
    if (matches && matches.length > 0) {
      placeholderHits.push({ id: u.id, tokens: matches });
    }
  }
  const totalPlaceholders = placeholderHits.reduce((acc, h) => acc + h.tokens.length, 0);
  if (totalPlaceholders > 0) {
    const sample = placeholderHits
      .slice(0, 6)
      .map((h) => `${h.id}(${h.tokens.join(',')})`)
      .join('; ');
    warnings.push(`未填占位符共 ${totalPlaceholders} 处（涉及 ${placeholderHits.length} 段）: ${sample}`);
  }

  // 1b. Dangling cross-references & broken self-references
  checkDanglingCrossReferences(units, warnings);

  // 1c. ExampleCo Entity Consistency Check
  const detectedEntities = analyzeExampleCoEntities(units, highs, warnings);

  // 2. Clean / Redline Word OOXML hygiene & Bilingual 2-Column Sync checks
  const isDocx = path.extname(contractPath).toLowerCase() === '.docx';
  const baseName = path.basename(contractPath);
  let isBilingualDocx = false;

  if (isDocx && /(?:clean|清洁|干净)/i.test(baseName) && !/(?:redline|修订)/i.test(baseName)) {
    const health = await inspectDocxMarkupHealth(contractPath);
    if (
      health.insCount > 0 ||
      health.delCount > 0 ||
      health.commentAnchorCount > 0 ||
      health.hasCommentsXml ||
      health.trackRevisions
    ) {
      errors.push(
        `清洁稿 "${baseName}" 残留修订或批注痕迹 (ins=${health.insCount}, del=${health.delCount}, comments=${health.commentCount}, trackRevisions=${health.trackRevisions})`
      );
    } else {
      info.push(`清洁稿 OOXML 洁净校验通过（零修订/零批注残留）`);
    }
  }

  if (isDocx) {
    const cBi = await inspectDocxBilingualTables(contractPath, {
      checkRedlineAsymmetry: !redlinePath,
    });
    if (cBi.bilingualTables.length > 0) {
      isBilingualDocx = true;
      if (!redlinePath && cBi.hasAnyTrackChanges) {
        for (const a of cBi.asymmetries) {
          warnings.push(
            `[双语同改校验] "${baseName}" Table #${a.tableIndex} 第 ${a.rowIndex + 1} 行 (row=${a.rowIndex}) 仅修改了${a.editedSide}，对照栏无 <w:ins>/<w:del> 修订，请核查是否遗漏双语同改`
          );
        }
      }
    }
  }

  if (redlinePath) {
    if (!fs.existsSync(redlinePath)) {
      errors.push(`找不到指定的修订稿文件: "${redlinePath}"`);
    } else if (path.extname(redlinePath).toLowerCase() === '.docx') {
      const rHealth = await inspectDocxMarkupHealth(redlinePath);
      if (!rHealth.trackRevisions) {
        errors.push(`修订稿 "${path.basename(redlinePath)}" 未在 settings.xml 开启 <w:trackRevisions/>`);
      }
      for (const au of rHealth.authors) {
        if (/@/.test(au)) {
          errors.push(`修订稿作者属性含疑似敏感邮箱 "${au}"，请统一为 Public_Example_Reviewer`);
        }
      }
      if (
        (rHealth.insCount > 0 || rHealth.delCount > 0 || rHealth.commentCount > 0) &&
        !rHealth.authors.includes('Public_Example_Reviewer')
      ) {
        warnings.push(
          `修订稿作者列表 [${rHealth.authors.join(', ')}] 未见标准署名 Public_Example_Reviewer`
        );
      }
      for (const [au, dates] of Object.entries(rHealth.commentDatesByAuthor || {})) {
        if (dates.length >= 2) {
          const distinct = new Set(dates.filter(Boolean));
          if (distinct.size <= 1) {
            errors.push(
              `修订稿 "${path.basename(redlinePath)}" 作者 "${au}" 的 ${dates.length} 条批注时间戳全部一致 (${Array.from(distinct)[0] || '空'})，违反批注时间落差真实感规范，请通过 docx-redline.mjs 重新生成错峰批注时间`
            );
          }
        }
      }
      info.push(
        `修订稿 OOXML 校验: trackRevisions=${rHealth.trackRevisions}, ins=${rHealth.insCount}, del=${rHealth.delCount}, comments=${rHealth.commentCount}`
      );

      const rBi = await inspectDocxBilingualTables(redlinePath, { checkRedlineAsymmetry: true });
      if (rBi.bilingualTables.length > 0) {
        isBilingualDocx = true;
        for (const a of rBi.asymmetries) {
          warnings.push(
            `[双语同改校验] 修订稿 "${path.basename(redlinePath)}" Table #${a.tableIndex} 第 ${a.rowIndex + 1} 行 (row=${a.rowIndex}) 仅修改了${a.editedSide}，对照栏零 <w:ins>/<w:del> 修订，请双语同改`
          );
        }
      }
    }
  }

  if (isBilingualDocx) {
    const hasPrevailingClause =
      /\bprevail(?:s)?\b|\bmaßgeblich|\bmassgeblich|\bvorrangig\b|为准|优先适用/i.test(fullText);
    if (!hasPrevailingClause) {
      warnings.push(
        '[双语主效力条款] 检测到双语双栏合同但未见语言优先效力约定（如 prevail / maßgeblich / 以……为准）'
      );
    }
  }

  // 3. Stance-specific redline static scans
  if (effectiveStance === 'sell') {
    for (const u of units) {
      for (const sent of splitSentences(u.text)) {
        if (/\b(?:Supplier|Seller|Company|ExampleCo)\b/i.test(sent) && /\bbest\s+efforts\b/i.test(sent)) {
          highs.push(`[卖方红线] ${u.id}: 疑似要求我方承担 "best efforts" 过度勤勉义务`);
        }
        if (
          /\btime\s+(?:is|being)\s+of\s+the\s+essence\b/i.test(sent) &&
          !/\bshall\s+not\b|\bnot\s+be\s+of\s+the\s+essence\b/i.test(sent)
        ) {
          highs.push(`[卖方红线] ${u.id}: 含未否定之 "time is of the essence" 交期违约陷阱`);
        }
        if (
          /\b(?:DDP|Delivered\s+Duty\s+Paid)\b/i.test(sent) &&
          !/\b(?:not|never|excluding|other\s+than)\s+DDP\b/i.test(sent)
        ) {
          warnings.push(
            `[卖方/贸易术语] ${u.id}: 检测到 DDP (Delivered Duty Paid) 交货条件，我方将背负目的国清关、关税/VAT 及进口商合规风险，建议改用 FOB / EXW`
          );
        }
      }
    }

    if (!/\b(?:aggregate\s+liability|shall\s+not\s+exceed|limitation\s+of\s+liability)\b/i.test(fullText)) {
      warnings.push(`[卖方风控] 未检出责任上限（Aggregate Liability Cap）条款`);
    }
    if (!/\b(?:consequential|indirect\s+damages|loss\s+of\s+(?:business\s+)?profits)\b/i.test(fullText)) {
      warnings.push(`[卖方风控] 未检出间接损失/利润损失排除条款`);
    }

    // CISG exclusion reminder when governing law is a CISG contracting state (SG/US/DE/FR/CN)
    const hasCisGoverningLaw =
      /(?:governed\s+by|construed\s+(?:and\s+interpreted\s+)?(?:in\s+accordance\s+with|according\s+to|under)|applicable\s+law|governing\s+law|choice\s+of\s+law|准据法|适用.{0,8}法律)[^.\n;]{0,120}\b(?:Singapore|United\s+States|U\.S\.|Texas|Delaware|New\s+York|California|Germany|Federal\s+Republic\s+of\s+Germany|France|French\s+Republic|China|PRC|People'?s\s+Republic\s+of\s+China|新加坡|美国|德州|纽约|特拉华|加州|德国|法国|中国)\b/i.test(
        fullText
      );
    if (
      hasCisGoverningLaw &&
      !/\bCISG\b|Contracts\s+for\s+the\s+International\s+Sale\s+of\s+Goods|联合国国际货物销售合同公约/i.test(fullText)
    ) {
      warnings.push(
        `[卖方/CISG] 准据法涉及 CISG 缔约国（SG/US/DE/FR/CN）但未见明确排除《联合国国际货物销售合同公约》(CISG)，建议补充排除约定`
      );
    }

    if (jurisdictions.has('EU') || jurisdictions.has('UK')) {
      for (const u of units) {
        if (
          /(?:prohibit(?:ed)?\s+from\s+selling\s+online|ban\s+on\s+online\s+sales|no\s+internet\s+sales|shall\s+not\s+sell\s+(?:through|via)\s+the\s+internet)/i.test(
            u.text
          )
        ) {
          highs.push(`[EU/UK VBER] ${u.id}: 疑似存在全面禁止线上/互联网销售条款（核心限制）`);
        }
        if (
          /\b(?:restrict|prohibit|forbid)\b[^.\n]{0,40}\bpassive\s+sales\b/i.test(u.text) &&
          !/\b(?:not\s+restrict|nothing\s+[^.\n]{0,40}restrict(?:s)?)\b[^.\n]{0,40}\bpassive\s+sales\b/i.test(u.text)
        ) {
          highs.push(`[EU/UK VBER] ${u.id}: 疑似禁止或限制被动销售（Passive Sales 核心限制）`);
        }
        if (
          /\b(?:minimum\s+resale\s+price|fixed\s+resale\s+price|shall\s+not\s+sell\s+below|resell\s+at\s+no\s+less\s+than)\b/i.test(
            u.text
          )
        ) {
          highs.push(`[EU/UK/AU RPM] ${u.id}: 疑似约定固定或最低转售限价（RPM）`);
        }
      }
      if (/\bexclusive\b/i.test(fullText) && !/\bpassive\s+sales\b/i.test(fullText)) {
        warnings.push(`[EU/UK VBER] 含独家/区域限定但未见明确放行“被动销售（Passive Sales）”条款`);
      }
    }

    // EU HGB § 89b / French L. 442-1 warning on exclusive / customer-list clauses
    const hasEuDeFrContext =
      jurisdictions.has('EU') ||
      jurisdictions.has('DE') ||
      jurisdictions.has('FR') ||
      /\b(?:Germany|German|France|French|European\s+Union|EEA)\b/i.test(fullText);
    const hasExclusiveOrCustomerList =
      /\bexclusive\b|\bcustomer\s+list\b|\bend[- ]?(?:user|customer)\s+(?:list|data|details|names?)\b|\bDownstream\s+Channel\b/i.test(
        fullText
      );
    if (hasEuDeFrContext && hasExclusiveOrCustomerList) {
      if (!/\b(?:HGB|89b|goodwill\s+indemnity)\b/i.test(fullText)) {
        warnings.push(
          `[EU/DE HGB § 89b] 涉欧盟/德国独家经销或客户清单报送条款，存在类推适用德国商法典 HGB § 89b 终止后商誉补偿风险，建议删去终端客户清单报送并强化独立买断隔离`
        );
      }
      if (
        (jurisdictions.has('FR') || jurisdictions.has('EU') || /\b(?:France|French)\b/i.test(fullText)) &&
        !/\b(?:L\.?\s*442-1|rupture\s+brutale)\b/i.test(fullText)
      ) {
        warnings.push(
          `[EU/FR L. 442-1] 涉欧盟/法国独家经销或终止条款，须防范法国商法典 Art. L. 442-1, II "突然中断既定商业关系 (Rupture brutale)" 强行法风险（按合作年限留足书面预告期）`
        );
      }
    }

    if (jurisdictions.has('UAE') || jurisdictions.has('KSA')) {
      let hasAgentAuth = false;
      let hasAgentBan = false;
      for (const u of units) {
        for (const sent of splitSentences(u.text)) {
          if (/\bcommercial\s+agent\b/i.test(sent) && /\bregister/i.test(sent)) {
            if (/\b(?:not|never|prohibit(?:ed)?|shall\s+not|covenant(?:s)?\s+not)\b/i.test(sent)) {
              hasAgentBan = true;
            } else {
              hasAgentAuth = true;
              highs.push(`[UAE/KSA 代理法] ${u.id}: 疑似授权注册商业代理（存在高额终止补偿及海关扣货风险）`);
            }
          }
        }
      }
      if (!hasAgentAuth && !hasAgentBan) {
        warnings.push(`[UAE/KSA 代理法] 未检出禁止在当地经济部/商务部注册商业代理的明确防线`);
      }
      if (
        /\b(?:Dubai\s+Courts|UAE\s+Courts|Saudi\s+Courts|courts\s+of\s+(?:Dubai|Abu\s+Dhabi|Riyadh|Jeddah|Saudi\s+Arabia))\b/i.test(
          fullText
        )
      ) {
        warnings.push(`[UAE/KSA 争议解决] 疑似由中东当地普通法院管辖，建议改用国际仲裁（SIAC/HKIAC/DIAC/ICC）`);
      }
    }
  } else if (effectiveStance === 'buy') {
    for (const u of units) {
      for (const sent of splitSentences(u.text)) {
        if (
          /\b(?:residuals?|unaided\s+memory)\b/i.test(sent) &&
          !/\b(?:no\s+residuals|delete.*residuals|shall\s+not\s+apply.*residuals)\b/i.test(sent)
        ) {
          highs.push(`[买方/NDA 红线] ${u.id}: 疑似包含 Residuals（残留记忆免责）保密漏洞`);
        }
        if (/\b(?:then-current\s+list\s+price|standard\s+list\s+price|prevailing\s+list\s+rate)\b/i.test(sent)) {
          warnings.push(`[买方/SaaS 风险] ${u.id}: 续约费率疑似挂钩“届时挂牌价（List Price）”跳涨风险`);
        }
        if (/\b(?:automatically\s+renew|auto-renew|evergreen)\b/i.test(sent)) {
          warnings.push(`[买方续期风险] ${u.id}: 含自动续展条款，请确认退订通知期及续展期任意终止权`);
        }
      }
    }
    if (/\b(?:consign|warehouse|3pl|fulfillment)\b/i.test(fullText)) {
      if (!/\b(?:UCC-1|9-324|financing\s+statement)\b/i.test(fullText)) {
        warnings.push(`[买方/寄售风险] 涉及寄售/海外仓但未见美国 UCC-1 / §9-324(b) 存货优先权登记表述`);
      }
      if (!/\blien\b/i.test(fullText)) {
        warnings.push(`[买方/仓储风险] 涉及海外仓但未见仓储留置权（Warehouseman's Lien）排除条款`);
      }
    }
    if (/\b(?:deliverables|content\s+pieces|custom\s+software|work\s+product)\b/i.test(fullText)) {
      if (
        !/\b(?:work(?:s)?\s+made\s+for\s+hire|assign(?:s|ed)?\b[^.\n]{0,50}\bintellectual\s+property|perpetual\b[^.\n]{0,40}\blicense)\b/i.test(
          fullText
        )
      ) {
        warnings.push(`[买方/IP 风险] 涉及定制交付成果但未见 Work Made for Hire 或清晰 IP 转让/永久授权条款`);
      }
    }

    // Uncapped carve-out reminder
    if (
      /\b(?:aggregate\s+liability|shall\s+not\s+exceed|limitation\s+of\s+liability|liability\s+cap|maximum\s+liability)\b/i.test(
        fullText
      )
    ) {
      const hasCarveout =
        /(?:shall\s+not\s+apply\s+to|notwithstanding\s+the\s+foregoing|excluded\s+from\s+(?:the\s+)?(?:cap|limitation)|uncapped|unlimited|nothing\s+in\s+this\s+agreement\s+shall\s+limit)[^.\n]{0,220}(?:indemnif|intellectual\s+property|confidential|gross\s+negligence|willful|fraud|death|injury|loss\s+of\s+goods)/i.test(
          fullText
        ) ||
        /(?:indemnif|intellectual\s+property|confidential|gross\s+negligence|willful)[^.\n]{0,120}(?:uncapped|unlimited|shall\s+not\s+be\s+(?:subject\s+to|limited))/i.test(
          fullText
        );
      if (!hasCarveout) {
        warnings.push(
          `[买方/责任上限] 约定供应商责任上限但未见无上限豁免例外（Uncapped Carve-outs：第三方 IP 侵权、保密违约、人身伤亡、丢货挪用及故意/重大过失）`
        );
      }
    }

    // SaaS data export / portability reminder
    if (
      /\b(?:SaaS|software[- ]as[- ]a[- ]service|cloud\s+services?|subscription\s+(?:services?|fees?)|hosted\s+platform)\b/i.test(
        fullText
      )
    ) {
      if (
        !/\b(?:data\s+export|export\s+(?:customer\s+)?data|data\s+portability|retrieve\s+(?:all\s+)?(?:customer\s+)?data|transition\s+assistance|extract\s+data)\b/i.test(
          fullText
        )
      ) {
        warnings.push(
          `[买方/SaaS 数据可携权] 涉 SaaS/云服务订阅但未见终止后 30–60 日免费数据导出与可携过渡条款（Data Export / Portability）`
        );
      }
    }

    // US W-9 / W-8BEN tax form reminder
    const hasUsBuyNexus =
      jurisdictions.has('US') ||
      /\b(?:ExampleCo\s+Technology\s*\(USA\)|United\s+States|U\.S\.|Delaware|Texas|California|New\s+York|IRS|USD|\$)\b/i.test(
        fullText
      );
    const hasPaymentTerms = /\b(?:fees?|payment|invoice|compensation|retainer|remuneration|service\s+charge)\b/i.test(
      fullText
    );
    if (hasUsBuyNexus && hasPaymentTerms && !/\bW-?9\b|\bW-?8\s*BEN(?:-E)?\b|\btax\s+forms?\b/i.test(fullText)) {
      warnings.push(
        `[买方/美区税务合规] 涉美区或美元对外付款但未见付款前收齐 IRS Form W-9（美籍）或 Form W-8BEN / W-8BEN-E（非美籍）前置条款`
      );
    }
  } else if (effectiveStance === 'employ') {
    const headerText = `${path.basename(contractPath)}\n${units
      .slice(0, 5)
      .map((u) => u.text)
      .join('\n')}`;
    const contractorSignal =
      /\b(?:independent\s+contractor|consulting\s+agreement|consultant\s+agreement|freelance|subcontractor|freier?\s+Mitarbeiter|Dienstleistungsvereinbarung)\b|独立承包|顾问协议/i;
    const directEmployHeader = /\b(?:employment\s+agreement|offer\s+letter|Arbeitsvertrag)\b/i;
    const isContractor =
      contractorSignal.test(`${path.basename(contractPath)}\n${fullText}`) &&
      (!directEmployHeader.test(headerText) || contractorSignal.test(headerText));

    const isCaEmploy =
      jurisdictions.has('US-CA') ||
      jurisdictions.has('CALIFORNIA') ||
      /\b(?:California|State\s+of\s+California|Los\s+Angeles|San\s+Francisco|San\s+Diego|Cal\.\s*(?:Lab|Bus)|Bus\.\s*&\s*Prof\.\s*Code|§\s*16600|§\s*2870)\b/i.test(
        fullText
      );

    const isUsEmploy =
      isCaEmploy ||
      jurisdictions.has('US') ||
      /\b(?:United\s+States|U\.S\.|Texas|Delaware|New\s+York|Washington|Illinois|Massachusetts|FLSA|AT-WILL|At-Will|W-2|1099|ExampleCo\s+Technology\s*\(USA\)|18\s+U\.S\.C\.|DTSA)\b/i.test(
        fullText
      );

    const isDeEmploy =
      jurisdictions.has('DE') ||
      /\b(?:Arbeitsvertrag|Arbeitnehmer|Arbeitgeber|GmbH|BGB|NachwG|Mindesturlaub|Zusatzurlaub|Ausschlussfrist|Kündigungsfrist|ExampleCo\s+Technology\s+DE\s+GmbH|Germany|Federal\s+Republic\s+of\s+Germany|Bundesrepublik\s+Deutschland)\b/i.test(
        fullText
      );

    for (const u of units) {
      for (const sent of splitSentences(u.text)) {
        // California post-employment non-compete
        if (
          isCaEmploy &&
          /\b(?:non-compete|non-competition|covenant\s+not\s+to\s+compete|shall\s+not\s+compete|refrain\s+from\s+competing|not\s+(?:directly\s+or\s+indirectly\s+)?(?:compete|engage\s+in\s+(?:any\s+)?competing))\b/i.test(
            sent
          )
        ) {
          const solelyDuringEmployment =
            /\b(?:during\s+(?:the\s+term\s+of\s+)?employment|while\s+employed)\b/i.test(sent) &&
            !/\b(?:after\s+termination|post-termination|post-employment|following\s+termination|months?|years?)\b/i.test(
              sent
            );
          if (!solelyDuringEmployment) {
            highs.push(
              `[用工红线 / CA Bus. & Prof. Code § 16600] ${u.id}: 加州法下存在离职后竞业限制条款（Non-Compete），依 § 16600 & § 16600.1 属绝对无效且违法，须彻底删除`
            );
          }
        }

        // PEO co-employment residue in direct-hire / HRO contracts
        if (
          /\b(?:PEO|Professional\s+Employer\s+Organization|co-employ(?:er|ment)|leased\s+employee|Worksite\s+Employer|staffing\s+co-employer)\b/i.test(
            sent
          ) &&
          !/\b(?:no\s+co-employment|not\s+(?:a|any)\s+co-employ(?:er|ment)|terminat(?:e|ing)\s+(?:the\s+)?PEO|prior\s+PEO|former\s+PEO)\b/i.test(
            sent
          )
        ) {
          highs.push(
            `[用工红线 / PEO 共雇残留] ${u.id}: 检测到 PEO / co-employment / leased employee / Worksite Employer 残留表述，直雇或 PEO 转 HRO 须确立我方当地实体唯一雇主地位`
          );
        }

        // Independent Contractor sham-contracting & PE triggers
        if (isContractor || /\b(?:Contractor|Consultant|Freier\s+Mitarbeiter)\b/i.test(sent)) {
          if (
            /\b(?:authority\s+to\s+bind|conclude\s+contracts?\s+on\s+behalf\s+of|bind\s+the\s+Company|enter\s+into\s+contracts?\s+on\s+behalf\s+of|sign\s+contracts?\s+on\s+behalf\s+of)\b/i.test(
              sent
            ) &&
            !/\b(?:no\s+(?:right,?\s+power,?\s+or\s+)?authority\s+to\s+bind|shall\s+not\s+have\s+(?:any\s+)?authority\s+to\s+bind|without\s+authority\s+to\s+bind|not\s+authorized\s+to\s+bind|no\s+power\s+to\s+conclude)\b/i.test(
              sent
            )
          ) {
            highs.push(
              `[承包红线 / PE 触发] ${u.id}: 独立承包商协议含代表公司签约/约束权限（authority to bind / conclude contracts），极易触发常设机构（Dependent Agent PE）税务穿透及雇佣重分类`
            );
          }

          if (
            isContractor &&
            /\b(?:full-time|paid\s+annual\s+leave|paid\s+vacation|annual\s+leave|employee\s+benefits|health\s+insurance\s+benefits|401\(k\))(?![A-Za-z0-9_])/i.test(
              sent
            ) &&
            !/\b(?:not\s+full-time|non-exclusive|no\s+paid\s+annual\s+leave|not\s+entitled\s+to\s+(?:paid\s+)?(?:annual\s+leave|vacation|employee\s+benefits)|no\s+employee\s+benefits|ineligible\s+for\s+employee\s+benefits)\b/i.test(
              sent
            )
          ) {
            highs.push(
              `[承包红线 / 假性承包] ${u.id}: 独立承包商协议含类雇佣控制与福利信号（full-time / paid annual leave / vacation / employee benefits），存在 Sham Contracting 重分类及强制养老金补缴风险`
            );
          }
        }

        // German Ausschlussfrist < 3 months
        if (
          isDeEmploy &&
          !isContractor &&
          /\b(?:Ausschlussfrist(?:en)?|Verfallfrist(?:en)?|preclusive\s+period|forfeiture\s+period|expiry\s+of\s+claims)\b/i.test(
            sent
          )
        ) {
          const shortPeriod =
            /(?:\b(?:1|2|ein(?:e|en|em)?|zwei|one|two)\s*(?:\(\d+\)\s*)?(?:Monat(?:e|en)?|months?)\b|\b(?:[1-8]?\d)\s*(?:Tage?|days?)\b|\b(?:[1-9]|1[01])\s*(?:Wochen|weeks?)\b)/i.test(
              sent
            );
          if (shortPeriod) {
            warnings.push(
              `[DE 用工 / BGB § 307] ${u.id}: 德国劳动合同除斥期间（Ausschlussfrist）疑似短于 3 个月，依联邦劳动法院 (BAG) 判例格式条款不足 3 个月整体无效`
            );
          }
        }
      }
    }

    // US employee PIIA statutory carve-out & DTSA immunity notice
    if (isUsEmploy && !isContractor) {
      const hasInventionAssignment =
        /\b(?:inventions?|intellectual\s+property|work\s+product|PIIA|assign(?:s|ment)?\s+of\s+inventions?)\b/i.test(
          fullText
        );
      if (hasInventionAssignment) {
        const hasStatutoryCarveout =
          /\b(?:2870|49\.44\.140|765\s+ILCS\s+1060|203-?f|19\s+Del\.\s*C\.|statutory\s+invention\s+(?:exclusion|carve-?out|notice)|entirely\s+on\s+(?:the\s+)?employee'?s\s+own\s+time\s+without\s+using\s+(?:the\s+)?employer'?s)\b/i.test(
            fullText
          );
        if (!hasStatutoryCarveout) {
          warnings.push(
            `[US 用工 / PIIA 法定豁免] 美区雇佣/PIIA 协议涉职务发明转让但未见州法定豁免条款（如 CA Lab. Code § 2870 / WA RCW 49.44.140 / IL 765 ILCS 1060 / NY § 203-f）`
          );
        }
      }

      const hasConfidentiality = /\b(?:confidential|trade\s+secrets?|proprietary\s+information|NDA|PIIA)\b/i.test(
        fullText
      );
      if (
        hasConfidentiality &&
        !/\b(?:18\s+U\.S\.C\.\s*§?\s*1833|Defend\s+Trade\s+Secrets\s+Act|DTSA|whistleblower\s+immunity)\b/i.test(
          fullText
        )
      ) {
        warnings.push(
          `[US 用工 / DTSA] 美区含保密/商业秘密条款的用工协议未见 18 U.S.C. § 1833(b) DTSA 吹哨人豁免通知`
        );
      }
    }

    // Contractor agreement missing subcontract / substitution clause
    if (
      isContractor &&
      !/\b(?:subcontract(?:ing|or)?|substitut(?:e|ion)|right\s+of\s+substitution)\b/i.test(fullText)
    ) {
      warnings.push(
        `[承包风控 / 替换权] 独立承包商协议未见有条件转委托或替换人员条款（subcontract / Right of Substitution），易削弱独立承包商抗辩`
      );
    }

    // German single-pool vacation check
    if (
      isDeEmploy &&
      !isContractor &&
      /\b(?:Urlaub|Erholungsurlaub|Jahresurlaub|Urlaubstage|vacation|annual\s+leave)\b/i.test(fullText) &&
      !/\b(?:gesetzliche[rn]?\s+Mindesturlaub|vertragliche[rn]?\s+Zusatzurlaub|statutory\s+minimum\s+(?:leave|vacation)|additional\s+contractual\s+(?:leave|vacation))\b/i.test(
        fullText
      )
    ) {
      warnings.push(
        `[DE 用工 / BUrlG] 德国劳动合同约定年假但未将“法定最低假（gesetzlicher Mindesturlaub）”与“合同额外假（vertraglicher Zusatzurlaub）”分池约定`
      );
    }
  }

  // 4. Chinese report compliance gate
  if (reportPath) {
    if (!fs.existsSync(reportPath)) {
      errors.push(`找不到指定的审核报告文件: "${reportPath}"`);
    } else {
      const repText = fs.readFileSync(reportPath, 'utf8');
      if (!repText.includes(STANDARD_DISCLAIMER)) {
        errors.push(`审核报告 "${path.basename(reportPath)}" 缺少标准免责声明：${STANDARD_DISCLAIMER}`);
      }
      if (/[🔴🟠]|高风险|中风险/.test(repText)) {
        const hasFirst = /首选/.test(repText);
        const hasSecond = /(?:退而求其次|可接受|折中)/.test(repText);
        const hasBottom = /底线/.test(repText);
        if (!hasFirst || !hasSecond || !hasBottom) {
          errors.push(
            `审核报告 "${path.basename(reportPath)}" 包含中高风险项，但缺少完整三档修改建议结构（首选=${hasFirst}，退而求其次/折中=${hasSecond}，底线=${hasBottom}）`
          );
        }
      }
      checkPerSectionReportGate(repText, path.basename(reportPath), errors, warnings);
      checkReportCitationGrounding(repText, units, path.basename(reportPath), warnings, info);
      if (totalPlaceholders > 0 && !/(?:占位符|待填|待补充|待确认|\[●\])/.test(repText)) {
        warnings.push(`合同含 ${totalPlaceholders} 处未填占位符，但审核报告未提示待填事项`);
      }
      info.push(`审核报告结构门禁检查完成: ${path.basename(reportPath)}`);
    }
  }

  return {
    errors,
    highs,
    warnings,
    info,
    totalPlaceholders,
    detectedEntities,
    detectedStance,
    isBilingualDocx,
  };
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  const args = process.argv.slice(2);
  if (args.length === 0 || args.includes('--help') || args.includes('-h')) {
    printHelp();
    process.exit(args.length === 0 ? 1 : 0);
  }

  let contractPath = null;
  let stance = null;
  let jurisdiction = '';
  let redlinePath = null;
  let reportPath = null;
  let strict = false;
  let jsonOut = false;

  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--stance' && args[i + 1]) stance = args[++i].toLowerCase();
    else if (a === '--jurisdiction' && args[i + 1]) jurisdiction = args[++i];
    else if (a === '--redline' && args[i + 1]) redlinePath = args[++i];
    else if (a === '--report' && args[i + 1]) reportPath = args[++i];
    else if (a === '--strict') strict = true;
    else if (a === '--json') jsonOut = true;
    else if (!contractPath && !a.startsWith('--')) contractPath = a;
  }

  if (!contractPath) {
    printHelp();
    process.exit(1);
  }
  if (stance && !VALID_STANCES.has(stance)) {
    console.error(`错误: --stance 仅支持 sell、buy、employ 或 auto，实际为 "${stance}"`);
    process.exit(1);
  }

  try {
    const res = await lintContractAndDeliverables({
      contractPath,
      stance,
      jurisdiction,
      redlinePath,
      reportPath,
    });
    const failed = res.errors.length > 0 || (strict && res.highs.length > 0);

    if (jsonOut) {
      process.stdout.write(JSON.stringify(res, null, 2) + '\n');
      process.exit(failed ? 1 : 0);
    }

    for (const msg of res.info) console.log(`[INFO] ${msg}`);
    for (const msg of res.warnings) console.log(`[WARN] ${msg}`);
    for (const msg of res.highs) console.log(`[HIGH] ${msg}`);
    for (const msg of res.errors) console.error(`[ERROR] ${msg}`);

    if (failed) {
      console.error(
        `静态门禁未通过: ${res.errors.length} 项错误, ${res.highs.length} 项高危提示, ${res.warnings.length} 项警告`
      );
      process.exit(1);
    }
    console.log(
      `静态扫描完成: 0 项错误, ${res.highs.length} 项高危提示, ${res.warnings.length} 项警告`
    );
  } catch (err) {
    console.error(`错误: contract-lint 执行失败 — ${err.message}`);
    process.exit(1);
  }
}
