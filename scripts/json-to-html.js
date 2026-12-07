'use strict';

const fs = require('node:fs');
const common = require('./common');

function updateCategoryLabels($, categories) {
  const $table = $('table[data-utrans="utransform-grid-filter-select"]').first();
  if (!$table.length) throw new Error('Original page is missing the category/filter table.');
  const labels = new Map(categories.map(({ code, label }) => [code, label]));
  const found = new Set();
  $table.find('tr').each((_, row) => {
    const $cells = $(row).children('td, th');
    const code = common.normalizeText($cells.eq(0).text());
    if (!labels.has(code) || $cells.length < 2) return;
    $cells.eq(1).text(labels.get(code));
    found.add(code);
  });
  const missing = categories.filter(({ code }) => !found.has(code));
  if (missing.length) {
    const $body = $table.find('tbody').first();
    if (!$body.length) throw new Error('Category table has no tbody for new category rows.');
    for (const category of missing) {
      $body.append(`<tr><td>${common.escapeHtml(category.code)}</td><td>${common.escapeHtml(category.label)}</td></tr>`);
    }
  }
}

function panelForRecord(record) {
  const html = record.panelHtml || common.createPanelHtml(record);
  return common.updatePanelCategories(html, record);
}

function generateHtml(data) {
  if (!data.pageHtml) throw new Error('JSON data has no preserved pageHtml template.');
  const validation = common.validateRecords(data.records || [], data.categories || []);
  if (!common.reportValidation(validation)) throw new Error('HTML generation stopped because data validation failed.');
  const $ = common.loadHtml(data.pageHtml);
  const $grid = $('table[data-utrans="utransform-grid-filter"]').first();
  if (!$grid.length) throw new Error('Preserved page is missing the outer grid-filter table.');
  updateCategoryLabels($, data.categories);

  const $oldPanels = $grid.find('table.has-filter[data-utrans="utransform-panel"]');
  const recordsByOrder = new Map();
  const newRecords = [];
  for (const record of data.records) {
    if (Number.isInteger(record.sourceOrder)) {
      if (recordsByOrder.has(record.sourceOrder)) throw new Error(`Duplicate sourceOrder ${record.sourceOrder}.`);
      recordsByOrder.set(record.sourceOrder, record);
    } else {
      newRecords.push(record);
    }
  }
  if (recordsByOrder.size > $oldPanels.length) throw new Error('A record references a sourceOrder beyond the original panel list.');

  $oldPanels.each((index, element) => {
    const record = recordsByOrder.get(index);
    const $old = $(element);
    if (record) {
      $old.replaceWith(panelForRecord(record));
    } else {
      const $row = $old.parents('tr').first();
      if ($row.length) $row.remove();
      else $old.remove();
    }
  });

  if (newRecords.length) {
    let $body = $grid.children('tbody').first();
    if (!$body.length) {
      $grid.append('<tbody></tbody>');
      $body = $grid.children('tbody').first();
    }
    for (const record of newRecords) {
      $body.append(`<tr><td>${panelForRecord(record)}</td></tr><tr><td>&nbsp;</td></tr>`);
    }
  }

  const output = $.root().html();
  const $check = common.loadHtml(output);
  const generatedCount = $check('table.has-filter[data-utrans="utransform-panel"]').length;
  if (generatedCount !== data.records.length) {
    throw new Error(`Generated HTML contains ${generatedCount} panels; expected ${data.records.length}.`);
  }
  const outputValidation = common.validateRecords(
    data.records.map((record) => ({ ...record, panelHtml: panelForRecord(record) })),
    data.categories
  );
  if (!common.reportValidation(outputValidation)) throw new Error('Generated HTML failed final record validation.');
  return { output, generatedCount, categoryCount: data.categories.length, validation: outputValidation };
}

function convertJsonToHtml(jsonPath = common.JSON_PATH, htmlPath = common.HTML_PATH) {
  const result = generateHtml(common.readJson(jsonPath));
  common.ensureDir(htmlPath);
  fs.writeFileSync(htmlPath, result.output, 'utf8');
  console.log(`Generated ${result.generatedCount} internship panel(s) using the preserved page structure.`);
  console.log(`Categories: ${result.categoryCount}; links checked: ${result.validation.counts.linksChecked}; malformed links: ${result.validation.counts.malformedLinks}.`);
  return result;
}

if (require.main === module) {
  try {
    convertJsonToHtml(process.argv[2], process.argv[3]);
  } catch (error) {
    console.error(`Generate failed: ${error.message}`);
    process.exitCode = 1;
  }
}

module.exports = { convertJsonToHtml, generateHtml };
