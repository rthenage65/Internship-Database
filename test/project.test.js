'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const XLSX = require('xlsx');
const JSZip = require('jszip');
const common = require('../scripts/common');
const { convertJsonToExcel } = require('../scripts/json-to-excel');
const { convertExcelToJson } = require('../scripts/excel-to-json');
const { convertJsonToHtml } = require('../scripts/json-to-html');
const { startServer } = require('../scripts/server');

const fixturePath = path.join(__dirname, 'fixture.json');

test('real-entry fixture preserves rich content through Excel import and HTML generation', async (t) => {
  assert.ok(fs.existsSync(fixturePath), 'Run npm run fixture after npm run parse.');
  const fixture = common.readJson(fixturePath);
  assert.ok(fixture.records.length >= 3);
  assert.ok(fixture.records.some((record) => !record.fields.compensation.present));
  assert.ok(fixture.records.some((record) => /\{\{f:\d+\}\}/.test(record.panelHtml)));
  assert.ok(fixture.records.some((record) => Object.values(record.fields).some((field) =>
    (field.html.match(/<p\b/gi) || []).length >= 2 &&
    (field.html.match(/<a\b/gi) || []).length >= 2
  )));

  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'internship-db-'));
  t.after(() => fs.rmSync(tempDir, { recursive: true, force: true }));
  const workbookPath = path.join(tempDir, 'fixture.xlsx');
  const importedPath = path.join(tempDir, 'imported.json');
  const generatedPath = path.join(tempDir, 'generated.html');
  await convertJsonToExcel(fixturePath, workbookPath);

  const workbook = XLSX.readFile(workbookPath);
  const archive = await JSZip.loadAsync(fs.readFileSync(workbookPath));
  const internshipsXml = await archive.file('xl/worksheets/sheet1.xml').async('string');
  assert.ok(internshipsXml.indexOf('<autoFilter') < internshipsXml.indexOf('<dataValidations'));
  assert.ok(internshipsXml.indexOf('</dataValidations>') < internshipsXml.indexOf('<ignoredErrors'));
  const sheet = workbook.Sheets.Internships;
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false });
  const headers = XLSX.utils.sheet_to_json(sheet, { header: 1 })[0];
  const firstRecord = fixture.records[0];
  const editColumn = 'Responsibilities';
  const editRowNumber = rows.findIndex((row) => row.ID === firstRecord.id) + 2;
  assert.ok(editRowNumber >= 2);
  sheet[`${XLSX.utils.encode_col(Object.keys(rows[0]).indexOf(editColumn))}${editRowNumber}`] = {
    t: 's',
    v: 'Edited responsibility <safe> & clear'
  };

  const deletedRecord = fixture.records[fixture.records.length - 1];
  const actionColumn = Object.keys(rows[0]).indexOf('Action');
  sheet[`${XLSX.utils.encode_col(actionColumn)}${rows.findIndex((row) => row.ID === deletedRecord.id) + 2}`] = {
    t: 's',
    v: 'Delete'
  };

  const missingRowRecord = fixture.records[1];
  const missingRow = rows.findIndex((row) => row.ID === missingRowRecord.id) + 2;
  headers.forEach((_, index) => {
    delete sheet[`${XLSX.utils.encode_col(index)}${missingRow}`];
  });

  const newRowNumber = rows.length + 2;
  const newValues = {
    Organization: 'Fixture New <Organization>',
    Website: 'https://example.test/apply?a=1&b=2',
    Categories: 'cat1, cat14',
    'Internship(s) Available': 'Research assistant',
    Responsibilities: 'Support the team',
    Training: '',
    Compensation: 'Paid',
    Address: 'Remote',
    Contact: 'Email the coordinator',
    Action: 'Keep'
  };
  headers.forEach((header, index) => {
    const column = XLSX.utils.encode_col(index);
    sheet[`${column}${newRowNumber}`] = { t: 's', v: newValues[header] || '' };
  });
  sheet['!ref'] = `A1:${XLSX.utils.encode_col(headers.length - 1)}${newRowNumber}`;
  XLSX.writeFile(workbook, workbookPath, { compression: true });

  const imported = convertExcelToJson(workbookPath, importedPath);
  assert.equal(imported.records.length, fixture.records.length);
  assert.equal(imported.warnings.deleted.length, 1);
  assert.ok(imported.warnings.missingRows.includes(missingRowRecord.id));
  assert.equal(imported.warnings.newRecords.length, 1);
  assert.ok(imported.records[0].fields.responsibilities.html.includes('&lt;safe&gt;'));
  const untouchedField = imported.records.find((record) => record.id === firstRecord.id)
    .fields.internshipsAvailable.html;
  assert.equal(untouchedField, firstRecord.fields.internshipsAvailable.html);
  assert.ok(imported.records.find((record) => record.id === firstRecord.id).originalPanelHtml);
  assert.ok(imported.records.some((record) => record.organization === 'Fixture New <Organization>'));
  assert.equal(common.readJson(importedPath).pageHtml, fixture.pageHtml);
  assert.equal(common.readJson(importedPath).sourceSha256, fixture.sourceSha256);

  const generated = convertJsonToHtml(importedPath, generatedPath);
  assert.equal(generated.generatedCount, imported.records.length);
  const html = fs.readFileSync(generatedPath, 'utf8');
  assert.ok(html.includes('data-utrans="utransform-grid-filter-select"'));
  assert.ok(html.includes('data-utrans="utransform-grid-filter"'));
  assert.ok(html.includes('href="{{f:'));
  assert.ok(html.includes('Fixture New &lt;Organization&gt;'));
});

test('browser upload endpoint returns generated HTML without saving uploads', async (t) => {
  assert.ok(fs.existsSync(fixturePath), 'Run npm run fixture after npm run parse.');
  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'internship-web-'));
  t.after(() => fs.rmSync(tempDir, { recursive: true, force: true }));
  const workbookPath = path.join(tempDir, 'fixture.xlsx');
  await convertJsonToExcel(fixturePath, workbookPath);

  const server = startServer({ port: 0 });
  t.after(() => new Promise((resolve, reject) => {
    server.close((error) => error ? reject(error) : resolve());
  }));
  await new Promise((resolve, reject) => {
    server.once('listening', resolve);
    server.once('error', reject);
  });
  const address = server.address();
  const baseUrl = `http://127.0.0.1:${address.port}`;

  const pageResponse = await fetch(baseUrl);
  assert.equal(pageResponse.status, 200);
  assert.match(await pageResponse.text(), /Your spreadsheet/);

  const form = new FormData();
  form.append('workbook', new Blob([fs.readFileSync(workbookPath)]), 'internships.xlsx');
  const response = await fetch(`${baseUrl}/api/convert`, { method: 'POST', body: form });
  assert.equal(response.status, 200);
  const result = await response.json();
  assert.equal(result.summary.recordCount, 3);
  assert.equal(result.summary.categoryCount, 20);
  assert.match(result.html, /data-utrans="utransform-grid-filter"/);
  assert.match(result.html, /href="\{\{f:/);
  assert.equal(fs.readdirSync(tempDir).filter((file) => file.endsWith('.html')).length, 0);

  const invalidForm = new FormData();
  invalidForm.append('workbook', new Blob(['not a workbook']), 'notes.txt');
  const invalidResponse = await fetch(`${baseUrl}/api/convert`, { method: 'POST', body: invalidForm });
  assert.equal(invalidResponse.status, 400);
});
