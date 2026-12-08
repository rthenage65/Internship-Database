'use strict';

const { importWorkbook } = require('./excel-to-json');
const { generateHtml } = require('./json-to-html');

function convertWorkbook(workbook) {
  const imported = importWorkbook(workbook);
  const generated = generateHtml(imported.data);
  const warnings = [
    ...imported.validation.warnings,
    ...imported.warnings.deleted.map((id) => `Entry ${id} is marked for deletion.`),
    ...imported.warnings.missingRows.map((id) => `Entry ${id} was missing from the sheet and restored from the backup.`),
    ...imported.warnings.newRecords.map((id) => `A new entry was added as ${id}.`)
  ];
  return {
    html: generated.output,
    summary: {
      recordCount: generated.generatedCount,
      categoryCount: generated.categoryCount,
      linkCount: generated.validation.counts.linksChecked,
      warnings
    }
  };
}

module.exports = { convertWorkbook };
