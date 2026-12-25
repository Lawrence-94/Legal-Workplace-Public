#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { createCanvas } from '@napi-rs/canvas';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  LevelFormat,
  Packer,
  PageNumber,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  convertInchesToTwip,
} from 'docx';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const FIXTURES_DIR = path.join(__dirname, 'fixtures');

function buildFixtureDoc({ modifiedClause = false } = {}) {
  const borderSpec = { style: BorderStyle.SINGLE, size: 4, color: '999999' };
  const borders = { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec };
  const font = { ascii: 'Calibri', hAnsi: 'Calibri', eastAsia: 'SimSun', cs: 'Calibri' };

  return new Document({
    numbering: {
      config: [
        {
          reference: 'clause-num',
          levels: [
            {
              level: 0,
              format: LevelFormat.DECIMAL,
              text: '%1.',
              alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: convertInchesToTwip(0.35), hanging: convertInchesToTwip(0.25) } } },
            },
          ],
        },
      ],
    },
    sections: [
      {
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [new TextRun({ text: 'CONFIDENTIAL DISTRIBUTION AGREEMENT', font, size: 18 })],
              }),
            ],
          }),
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({ text: 'Page ', font, size: 18 }),
                  new TextRun({ children: [PageNumber.CURRENT], font, size: 18 }),
                  new TextRun({ text: ' of ', font, size: 18 }),
                  new TextRun({ children: [PageNumber.TOTAL_PAGES], font, size: 18 }),
                ],
              }),
            ],
          }),
        },
        children: [
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [new TextRun({ text: 'EXCLUSIVE DISTRIBUTION AGREEMENT', font, bold: true, size: 28 })],
          }),
          new Paragraph({
            children: [
              new TextRun({
                text: 'This Agreement is made as of 1 January 2027 between SmartBot Robotics Co., Ltd. and Sample Distributor Ltd. (legal@example.com, +971 50 123 4567).',
                font,
              }),
            ],
          }),
          new Paragraph({
            numbering: { reference: 'clause-num', level: 0 },
            children: [
              new TextRun({ text: 'Appointment: ', font, bold: true }),
              new TextRun({
                text: modifiedClause
                  ? 'Distributor shall use commercially reasonable efforts to promote the Products in the Territory.'
                  : 'Distributor shall use best efforts to promote the Products in the Territory.',
                font,
              }),
            ],
          }),
          new Paragraph({
            numbering: { reference: 'clause-num', level: 0 },
            children: [
              new TextRun({ text: 'Liability Cap: ', font, bold: true }),
              new TextRun({ text: 'Supplier aggregate liability shall NOT exceed ', font }),
              new TextRun({ text: 'USD 1,250,000', font, bold: true }),
              new TextRun({ text: ' prior to 1 January 2027.', font }),
            ],
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  new TableCell({ borders, children: [new Paragraph({ children: [new TextRun({ text: 'Product', font, bold: true })] })] }),
                  new TableCell({ borders, children: [new Paragraph({ children: [new TextRun({ text: 'Unit Price', font, bold: true })] })] }),
                  new TableCell({ borders, children: [new Paragraph({ children: [new TextRun({ text: 'MOQ', font, bold: true })] })] }),
                ],
              }),
              new TableRow({
                children: [
                  new TableCell({ borders, children: [new Paragraph({ children: [new TextRun({ text: 'RoboVac X9', font })] })] }),
                  new TableCell({ borders, children: [new Paragraph({ children: [new TextRun({ text: 'USD 350', font })] })] }),
                  new TableCell({ borders, children: [new Paragraph({ children: [new TextRun({ text: '1,000', font })] })] }),
                ],
              }),
            ],
          }),
          new Paragraph({ children: [] }), // deliberate empty paragraph to test bilingual count
        ],
      },
    ],
  });
}

export async function makeFixtures({ force = false } = {}) {
  fs.mkdirSync(FIXTURES_DIR, { recursive: true });
  const expectedFiles = ['fixture.docx', 'fixture_v2.docx', 'fixture.pdf', 'fixture.png'].map((f) =>
    path.join(FIXTURES_DIR, f)
  );
  if (!force) {
    const scriptMtime = fs.statSync(__filename).mtimeMs;
    const allFresh = expectedFiles.every((fp) => fs.existsSync(fp) && fs.statSync(fp).mtimeMs >= scriptMtime);
    if (allFresh) return false;
  }

  const genDocx = async () => {
    const [buf1, buf2] = await Promise.all([
      Packer.toBuffer(buildFixtureDoc({ modifiedClause: false })),
      Packer.toBuffer(buildFixtureDoc({ modifiedClause: true })),
    ]);
    fs.writeFileSync(path.join(FIXTURES_DIR, 'fixture.docx'), buf1);
    fs.writeFileSync(path.join(FIXTURES_DIR, 'fixture_v2.docx'), buf2);
  };

  const genPdf = async () => {
    const pdfDoc = await PDFDocument.create();
    const page = pdfDoc.addPage([600, 400]);
    const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
    page.drawText('EXCLUSIVE DISTRIBUTION AGREEMENT', { x: 50, y: 340, size: 18, font, color: rgb(0, 0, 0) });
    page.drawText('Effective Date: 1 January 2027. Minimum Purchase Target: USD 1,250,000 per year.', {
      x: 50,
      y: 300,
      size: 12,
      font,
      color: rgb(0, 0, 0),
    });
    page.drawText('Territory: United Arab Emirates and Kingdom of Saudi Arabia.', {
      x: 50,
      y: 275,
      size: 12,
      font,
      color: rgb(0, 0, 0),
    });
    const pdfBytes = await pdfDoc.save();
    fs.writeFileSync(path.join(FIXTURES_DIR, 'fixture.pdf'), pdfBytes);
  };

  const genPng = async () => {
    const canvas = createCanvas(1100, 260);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.fillStyle = '#000000';
    ctx.font = 'bold 46px Arial, sans-serif';
    ctx.fillText('EXCLUSIVE DISTRIBUTION', 50, 100);
    ctx.fillText('AGREEMENT 2027', 50, 180);
    fs.writeFileSync(path.join(FIXTURES_DIR, 'fixture.png'), canvas.toBuffer('image/png'));
  };

  await Promise.all([genDocx(), genPdf(), genPng()]);
  console.log(`已生成测试样本到: ${FIXTURES_DIR}`);
  return true;
}

const isCli = process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href;
if (isCli) {
  await makeFixtures({ force: process.argv.includes('--force') });
}
