import assert from 'assert';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';

import {
  sanitizeCustomFilename,
  detectOfficeType,
  mimeTypeForExtension
} from '../core/ooxml-utils.js';

import {
  createBlankWorkbook,
  createSampleSpreadsheetWorkbook,
  parseSpreadsheetBuffer,
  exportSpreadsheetBuffer,
  setRawCell,
  recalculateWorkbook,
  getCell,
  addSheet,
  renameSheet,
  insertRow,
  sortSheetByColumn
} from '../core/spreadsheet-engine.js';

import {
  createBlankWordDocument,
  createSampleWordDocument,
  parseDocxBuffer,
  exportDocxBuffer,
  blocksToHtml,
  htmlToBlocks,
  exportWordHtml
} from '../core/docx-engine.js';

import {
  createBlankPresentation,
  createSamplePresentation,
  parsePptxBuffer,
  exportPptxBuffer,
  addSlide,
  duplicateSlide,
  deleteSlide,
  moveSlide,
  createDefaultTextElement
} from '../core/pptx-engine.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const repoRoot = path.resolve(__dirname, '..', '..');

let passed = 0;
async function test(name, fn) {
  try {
    await fn();
    passed++;
    console.log(`✅ ${name}`);
  } catch (err) {
    console.error(`❌ ${name}`);
    console.error(err);
    process.exitCode = 1;
  }
}

await test('Filename sanitization & office type detection', () => {
  assert.strictEqual(sanitizeCustomFilename('Q4: Budget / Draft*?', 'xlsx'), 'Q4_ Budget _ Draft__.xlsx');
  assert.strictEqual(sanitizeCustomFilename('My Report.docx', '.docx'), 'My Report.docx');
  assert.strictEqual(sanitizeCustomFilename('Deck.pptx', 'pptx'), 'Deck.pptx');
  assert.strictEqual(sanitizeCustomFilename('   ', 'docx'), 'Untitled_Document.docx');
  assert.strictEqual(detectOfficeType('budget.XLSX'), 'spreadsheet');
  assert.strictEqual(detectOfficeType('data.csv'), 'spreadsheet');
  assert.strictEqual(detectOfficeType('notes.docx'), 'word');
  assert.strictEqual(detectOfficeType('slides.pptx'), 'powerpoint');
  assert.strictEqual(mimeTypeForExtension('.xlsx'), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
});

await test('Spreadsheet formulas, editing, sorting, and .xlsx/.csv round-trip', () => {
  const wb = createSampleSpreadsheetWorkbook();
  const budget = wb.sheets[0];
  assert.strictEqual(getCell(budget, 6, 1).value, 28400); // SUM(B2:B6)
  assert.strictEqual(getCell(budget, 6, 3).value, 1650);  // SUM(D2:D6)
  assert.strictEqual(getCell(budget, 6, 4).value, 'Healthy');
  assert.strictEqual(getCell(wb.sheets[1], 1, 1).value, 5); // COUNT(Budget!B2:B6)

  // Edit cell and recalculate
  setRawCell(budget, 1, 2, '15000'); // Engineering actual = 15000
  recalculateWorkbook(wb);
  assert.strictEqual(getCell(budget, 1, 3).value, -2500);
  assert.strictEqual(getCell(budget, 1, 4).value, 'Over Budget');

  // Add sheet, rename, insert row, sort
  addSheet(wb, 'Notes');
  assert.strictEqual(renameSheet(wb, 2, 'ActionItems'), true);
  setRawCell(wb.sheets[2], 0, 0, 'Item');
  setRawCell(wb.sheets[2], 1, 0, 'Zebra');
  setRawCell(wb.sheets[2], 2, 0, 'Alpha');
  sortSheetByColumn(wb.sheets[2], 0, true, true);
  assert.strictEqual(getCell(wb.sheets[2], 1, 0).value, 'Alpha');
  insertRow(wb.sheets[2], 1);
  assert.strictEqual(getCell(wb.sheets[2], 2, 0).value, 'Alpha');

  // Export to .xlsx & re-parse
  const xlsxBytes = exportSpreadsheetBuffer(wb, 'xlsx', XLSX);
  assert.ok(xlsxBytes instanceof Uint8Array && xlsxBytes.length > 500);
  const reloaded = parseSpreadsheetBuffer(xlsxBytes, 'Custom_Budget.xlsx', XLSX);
  assert.strictEqual(reloaded.sheets.length, 3);
  assert.strictEqual(reloaded.sheets[2].name, 'ActionItems');
  assert.strictEqual(getCell(reloaded.sheets[0], 6, 1).value, 28400);

  // Export to .csv
  const csvBytes = exportSpreadsheetBuffer(wb, 'csv', XLSX);
  const csvText = new TextDecoder().decode(csvBytes);
  assert.ok(csvText.includes('ActionItems') || csvText.includes('Alpha'));
});

await test('Word (.docx) creation, HTML conversion, embedded image, and OOXML round-trip', async () => {
  const doc = createSampleWordDocument();
  // Add a 1x1 PNG pixel image block to verify media embedding round-trip
  const tinyPngBase64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  doc.blocks.push({
    kind: 'image',
    src: `data:image/png;base64,${tinyPngBase64}`,
    alt: 'Tiny Pixel',
    align: 'center'
  });

  const html = blocksToHtml(doc.blocks);
  assert.ok(html.includes('<h1>'));
  assert.ok(html.includes('<ul>'));
  assert.ok(html.includes('<table'));

  const docxBytes = await exportDocxBuffer(doc, JSZip);
  assert.ok(docxBytes instanceof Uint8Array && docxBytes.length > 1000);

  // Re-parse exported .docx
  const reparsed = await parseDocxBuffer(docxBytes, 'My_Custom_Proposal.docx', JSZip);
  assert.strictEqual(reparsed.title, 'My_Custom_Proposal');
  assert.ok(reparsed.blocks.some((b) => b.kind === 'paragraph' && b.style === 'h1'));
  assert.ok(reparsed.blocks.some((b) => b.kind === 'listItem' && b.listType === 'ul'));
  assert.ok(reparsed.blocks.some((b) => b.kind === 'table' && b.rows.length === 3));
  assert.ok(reparsed.blocks.some((b) => b.kind === 'image' && b.src.startsWith('data:image/png;base64,')));

  const fallbackBlocks = htmlToBlocks('<h1>Edited Title</h1><p>Updated paragraph text.</p>');
  assert.strictEqual(fallbackBlocks[0].style, 'h1');
  assert.strictEqual(fallbackBlocks[1].runs[0].text, 'Updated paragraph text.');

  const htmlExport = exportWordHtml(reparsed);
  assert.ok(htmlExport.includes('Q4 Product Launch'));
});

await test('PowerPoint (.pptx) slide operations, speaker notes, and OOXML round-trip', async () => {
  const deck = createSamplePresentation();
  assert.strictEqual(deck.slides.length, 2);

  addSlide(deck, 'twoColumn');
  assert.strictEqual(deck.slides.length, 3);
  deck.slides[2].notes = 'Discuss left vs right column tradeoffs.';

  // Add an image element and custom text box
  const tinyPngBase64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  deck.slides[2].elements.push({
    id: 'img_1',
    kind: 'image',
    x: 10,
    y: 10,
    w: 15,
    h: 15,
    src: `data:image/png;base64,${tinyPngBase64}`,
    alt: 'Logo'
  });
  deck.slides[0].elements.push(createDefaultTextElement({ text: 'Custom Footer 2026' }));

  duplicateSlide(deck, 0);
  assert.strictEqual(deck.slides.length, 4);
  deleteSlide(deck, 1);
  assert.strictEqual(deck.slides.length, 3);
  moveSlide(deck, 2, 1);

  const pptxBytes = await exportPptxBuffer(deck, JSZip);
  assert.ok(pptxBytes instanceof Uint8Array && pptxBytes.length > 1500);

  const reparsed = await parsePptxBuffer(pptxBytes, 'Custom_Deck.pptx', JSZip);
  assert.strictEqual(reparsed.title, 'Custom_Deck');
  assert.strictEqual(reparsed.slides.length, 3);
  assert.strictEqual(reparsed.slides[0].bg, '#0F172A');
  assert.ok(reparsed.slides[0].elements.some((e) => e.text && e.text.includes('Custom Footer 2026')));
  assert.strictEqual(reparsed.slides[1].notes, 'Discuss left vs right column tradeoffs.');
  assert.ok(reparsed.slides[1].elements.some((e) => e.kind === 'image' && e.src.startsWith('data:image/png;base64,')));
});

await test('Real workspace files compatibility (Testers-List.xlsx & List of Government exams.docx)', async () => {
  const xlsxPath = path.join(repoRoot, 'Testers-List.xlsx');
  if (fs.existsSync(xlsxPath)) {
    const buf = fs.readFileSync(xlsxPath);
    const wb = parseSpreadsheetBuffer(buf, 'Testers-List.xlsx', XLSX);
    assert.ok(wb.sheets.length >= 1);
    const out = exportSpreadsheetBuffer(wb, 'xlsx', XLSX);
    assert.ok(out.length > 0);
  }

  const docxPath = path.join(repoRoot, 'List of Government exams.docx');
  if (fs.existsSync(docxPath)) {
    const buf = fs.readFileSync(docxPath);
    const doc = await parseDocxBuffer(buf, 'List of Government exams.docx', JSZip);
    assert.ok(doc.blocks.length >= 1);
    const out = await exportDocxBuffer(doc, JSZip);
    assert.ok(out.length > 0);
  }
});

console.log(`\n🎉 All ${passed} core Office Engine tests completed.`);
