'use strict';

const fs = require('node:fs');
const common = require('./common');
const { SUPPORTED_MAJORS, normalizeLabel } = require('./submission-import');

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

  const $body = $table.find('tbody').first();
  if ($body.length) {
    const order = new Map(categories.map((category, index) => [category.code, index]));
    const rows = $body.children('tr').toArray().sort((left, right) => {
      const leftCode = common.normalizeText($(left).children('td, th').eq(0).text());
      const rightCode = common.normalizeText($(right).children('td, th').eq(0).text());
      return (order.get(leftCode) ?? Number.MAX_SAFE_INTEGER) - (order.get(rightCode) ?? Number.MAX_SAFE_INTEGER);
    });
    $body.append(rows);
  }
}

function panelForRecord(record) {
  return common.createPanelHtml(record);
}

function generateHtml(data) {
  if (!data.pageHtml) throw new Error('JSON data has no preserved pageHtml template.');
  data.categories = sortCategories(data.categories || []);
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
  console.log(`Generated ${result.generatedCount} consistent internship panel(s) from workbook data.`);
  console.log(`Categories: ${result.categoryCount}; links checked: ${result.validation.counts.linksChecked}; malformed links: ${result.validation.counts.malformedLinks}.`);
  return result;
}

function sortCategories(categories) {
  const bottomCategoryLabels = [
    'Online/Remote',
    'Opportunity with Hinkley',
    'Paid',
    'Unpaid',
    'New'
  ];

  const bottomRank = (label) => {
    const normalized = normalizeLabel(label);
    if (/^opportunity with (?:both )?(?:hinkley|hinckley)/.test(normalized)) return 1;
    const index = bottomCategoryLabels.findIndex((bottomLabel) => {
      const normalizedBottom = normalizeLabel(bottomLabel);
      return normalized === normalizedBottom || normalized.startsWith(`${normalizedBottom} `);
    });
    return index >= 0 ? index : -1;
  };

  return [...categories].sort((left, right) => {
    const leftBottom = bottomRank(left.label);
    const rightBottom = bottomRank(right.label);
    if (leftBottom >= 0 || rightBottom >= 0) {
      if (leftBottom < 0) return -1;
      if (rightBottom < 0) return 1;
      return leftBottom - rightBottom;
    }

    const leftIndex = SUPPORTED_MAJORS.findIndex((major) => normalizeLabel(major) === normalizeLabel(left.label));
    const rightIndex = SUPPORTED_MAJORS.findIndex((major) => normalizeLabel(major) === normalizeLabel(right.label));
    if (leftIndex >= 0 || rightIndex >= 0) {
      if (leftIndex < 0) return 1;
      if (rightIndex < 0) return -1;
      return leftIndex - rightIndex;
    }
    return left.label.localeCompare(right.label, undefined, { sensitivity: 'base' });
  });
}

if (require.main === module) {
  try {
    convertJsonToHtml(process.argv[2], process.argv[3]);
  } catch (error) {
    console.error(`Generate failed: ${error.message}`);
    process.exitCode = 1;
  }
}

module.exports = { convertJsonToHtml, generateHtml, sortCategories };
