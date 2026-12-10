'use strict';

const XLSX = require('xlsx');
const common = require('./common');
const { FIELD_COLUMNS } = require('./field-columns');
const PAGE_TEMPLATE_PREFIX = '__PAGE_TEMPLATE__';

function decodeBase64Utf8(value) {
  const binary = atob(value);
  const bytes = Uint8Array.from(binary, (character) => character.charCodeAt(0));
  return new TextDecoder().decode(bytes);
}

function rowObjects(workbook, sheetName) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) throw new Error(`Workbook is missing the "${sheetName}" worksheet.`);
  return XLSX.utils.sheet_to_json(sheet, { defval: '', raw: true });
}

function stringValue(value) {
  return value == null ? '' : String(value).trim();
}

function splitCategoryCodes(value) {
  return [...new Set(stringValue(value).split(/[\s,;]+/).filter(Boolean))];
}

function nextId(records) {
  const existing = new Set(records.map((record) => record.id));
  let number = 1;
  while (existing.has(`internship-new-${String(number).padStart(3, '0')}`)) number++;
  return `internship-new-${String(number).padStart(3, '0')}`;
}

function updateRecordFromRow(record, row, warnings) {
  const organization = stringValue(row.Organization);
  const website = stringValue(row.Website);
  if (organization !== (record.organization || '')) {
    record.panelHtml = common.updateOrganizationHtml(record.panelHtml || '', organization, website);
    record.organization = organization;
  } else if (website !== (record.website || '')) {
    record.panelHtml = common.updateOrganizationHtml(record.panelHtml || '', organization, website);
  }
  record.website = website;
  record.categoryCodes = splitCategoryCodes(row.Categories);

  for (const [key, label] of FIELD_COLUMNS) {
    const editedText = stringValue(row[label]);
    const currentText = record.fields?.[key]?.text || '';
    if (editedText === currentText) continue;
    record.panelHtml = common.updateFieldHtml(record.panelHtml || '', key, editedText);
    const html = editedText === '' ? '' : common.plainTextToHtml(editedText);
    const $ = common.loadHtml(html);
    record.fields[key] = {
      text: editedText,
      html: $.root().html() || '',
      nodes: common.serializeNodes($.root().contents().toArray()),
      present: editedText !== '',
      rowIndices: record.fields?.[key]?.rowIndices || []
    };
    warnings.changedFields++;
  }
  return record;
}

function makeNewRecord(row, id) {
  const record = {
    id,
    sourceOrder: null,
    organization: stringValue(row.Organization),
    website: stringValue(row.Website),
    categoryCodes: splitCategoryCodes(row.Categories),
    fields: Object.fromEntries(FIELD_COLUMNS.map(([key, label]) => {
      const text = stringValue(row[label]);
      return [key, {
        text,
        html: text === '' ? '' : common.plainTextToHtml(text),
        nodes: [],
        present: text !== '',
        rowIndices: []
      }];
    })),
    extraRows: [],
    panelHtml: '',
    originalPanelHtml: '',
    contentHtml: '',
    warnings: { missingContent: false, missingTable: false, unknownCategoryCodes: [] }
  };
  record.panelHtml = common.createPanelHtml(record);
  return record;
}

function importWorkbook(workbook) {
  const rows = rowObjects(workbook, 'Internships');
  const backupRows = rowObjects(workbook, 'HTML Backup');
  const categoryRows = rowObjects(workbook, 'Categories');
  const baselineById = new Map();
  const pageChunks = new Map();
  let sourceSha256 = '';
  for (const row of backupRows) {
    if (!sourceSha256) sourceSha256 = stringValue(row['Source SHA-256']);
    const id = stringValue(row.ID);
    if (!id) continue;
    if (id.startsWith(PAGE_TEMPLATE_PREFIX)) {
      const chunkNumber = Number(id.slice(PAGE_TEMPLATE_PREFIX.length));
      if (!Number.isInteger(chunkNumber) || chunkNumber < 1 || pageChunks.has(chunkNumber)) {
        throw new Error(`Invalid or duplicate page-template chunk ID "${id}".`);
      }
      pageChunks.set(chunkNumber, String(row['Page Template Chunk'] || ''));
      continue;
    }
    if (baselineById.has(id)) throw new Error(`Duplicate ID "${id}" in HTML Backup.`);
    let record;
    try {
      record = JSON.parse(row['Baseline JSON']);
    } catch (error) {
      throw new Error(`Invalid baseline JSON for ID "${id}": ${error.message}`);
    }
    if (record.id !== id) throw new Error(`Baseline ID mismatch in HTML Backup for "${id}".`);
    baselineById.set(id, record);
  }
  const pageHtmlEncoded = [...pageChunks.entries()]
    .sort(([left], [right]) => left - right)
    .map(([, chunk]) => chunk)
    .join('');
  if (pageChunks.size && pageChunks.size !== Math.max(...pageChunks.keys())) {
    throw new Error('HTML Backup is missing one or more page-template chunks.');
  }
  const pageHtml = pageChunks.size ? decodeBase64Utf8(pageHtmlEncoded) : '';
  const categories = categoryRows
    .map((row) => ({ code: stringValue(row['Category Code']), label: stringValue(row.Label) }))
    .filter((category) => /^cat\d+$/.test(category.code));
  if (!categories.length) throw new Error('The Categories worksheet contains no category definitions.');

  const warnings = { changedFields: 0, deleted: [], missingRows: [], newRecords: [] };
  const records = [];
  const seenIds = new Set();
  for (const row of rows) {
    const id = stringValue(row.ID);
    const action = stringValue(row.Action).toLowerCase();
    if (!id && !stringValue(row.Organization)) {
      warnings.missingRows.push('A row without an ID or organization was ignored.');
      continue;
    }
    if (id && seenIds.has(id)) throw new Error(`Duplicate ID "${id}" in Internships worksheet.`);
    if (id) seenIds.add(id);
    if (action === 'delete') {
      if (id && !baselineById.has(id)) throw new Error(`Cannot delete unknown ID "${id}".`);
      warnings.deleted.push(id || '(new row)');
      continue;
    }
    if (action && action !== 'keep') throw new Error(`ID "${id || '(new)'}" has unsupported Action "${row.Action}". Use Keep or Delete.`);

    if (!id) {
      const record = makeNewRecord(row, nextId([...baselineById.values(), ...records]));
      warnings.newRecords.push(record.id);
      records.push(record);
      continue;
    }
    const baseline = baselineById.get(id);
    if (!baseline) throw new Error(`ID "${id}" is not present in HTML Backup. New records must leave ID blank.`);
    records.push(updateRecordFromRow(baseline, row, warnings));
  }

  const includedIds = new Set(records.map((record) => record.id));
  for (const [id, baseline] of baselineById) {
    if (includedIds.has(id) || warnings.deleted.includes(id)) continue;
    records.push(baseline);
    warnings.missingRows.push(id);
  }

  const validation = common.validateRecords(records, categories);
  const data = {
    schemaVersion: 1,
    source: 'Excel import',
    pageHtml,
    sourceSha256,
    categories,
    records
  };
  if (validation.errors.length) throw new Error('Imported data has validation errors; review the warnings before generating HTML.');
  return { data, validation, warnings };
}

function convertExcelToJson(excelPath = common.XLSX_PATH, jsonPath = common.JSON_PATH) {
  const workbook = XLSX.readFile(excelPath, { cellText: true });
  const result = importWorkbook(workbook);
  common.writeJson(jsonPath, result.data);
  console.log(`Imported ${result.data.records.length} record(s): ${result.data.records.length - result.warnings.newRecords.length} existing, ${result.warnings.newRecords.length} new, ${result.warnings.deleted.length} explicitly deleted.`);
  console.log(`Updated ${result.warnings.changedFields} field value(s).`);
  for (const id of result.warnings.newRecords) console.log(`NEW: ${id}`);
  for (const id of result.warnings.deleted) console.warn(`DELETED by explicit Action: ${id}`);
  for (const id of result.warnings.missingRows) console.warn(`MISSING ROW: ${id} was retained from HTML Backup.`);
  common.reportValidation(result.validation);
  return { ...result, records: result.data.records };
}

if (require.main === module) {
  try {
    convertExcelToJson(process.argv[2], process.argv[3]);
  } catch (error) {
    console.error(`Import failed: ${error.message}`);
    process.exitCode = 1;
  }
}

module.exports = { convertExcelToJson, importWorkbook, makeNewRecord };
