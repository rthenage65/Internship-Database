'use strict';

const path = require('node:path');
const common = require('./common');

const outputPath = path.join(common.ROOT, 'test', 'fixture.json');

function fieldHtml(record) {
  return Object.values(record.fields || {}).map((field) => field.html || '').join('\n');
}

function createFixture() {
  const data = common.readJson(common.JSON_PATH);
  const selected = [];
  const add = (record) => {
    if (record && !selected.some((item) => item.id === record.id)) selected.push(record);
  };
  add(data.records.find((record) => !record.fields.compensation.present));
  add(data.records.find((record) => /\{\{f:\d+\}\}/.test(record.panelHtml)));
  add(data.records.find((record) => Object.values(record.fields).some((field) =>
    (field.html.match(/<p\b/gi) || []).length >= 2 &&
    (field.html.match(/<a\b/gi) || []).length >= 2
  )));
  for (const record of data.records) {
    if (selected.length >= 3) break;
    add(record);
  }
  if (selected.length < 3) throw new Error('Could not select three real records for the fixture.');

  const $ = common.loadHtml(data.pageHtml);
  const $categoryTable = $('table[data-utrans="utransform-grid-filter-select"]').first();
  if (!$categoryTable.length) throw new Error('Source JSON does not contain the category/filter table.');
  const panelRows = selected.map((record, index) =>
    `<tr><td>${record.panelHtml}</td></tr>${index < selected.length - 1 ? '<tr><td>&nbsp;</td></tr>' : ''}`
  ).join('');
  const pageHtml = `${$categoryTable.toString()}<table data-utrans="utransform-grid-filter"><caption>&nbsp;</caption><tbody>${panelRows}</tbody></table>`;
  const fixture = {
    ...data,
    source: 'test fixture selected from original.html',
    pageHtml,
    records: selected.map((record, sourceOrder) => ({ ...record, sourceOrder }))
  };
  common.writeJson(outputPath, fixture);
  console.log(`Created ${outputPath} using ${selected.length} real records: ${selected.map((record) => record.organization).join('; ')}.`);
  console.log(`Fixture cases: ${selected.filter((record) => !record.fields.compensation.present).length} missing compensation; ${selected.filter((record) => /\{\{f:\d+\}\}/.test(record.panelHtml)).length} with university file references.`);
  return fixture;
}

if (require.main === module) {
  try {
    createFixture();
  } catch (error) {
    console.error(`Fixture creation failed: ${error.message}`);
    process.exitCode = 1;
  }
}

module.exports = { createFixture };
