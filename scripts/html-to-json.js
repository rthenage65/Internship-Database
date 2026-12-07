'use strict';

const fs = require('node:fs');
const crypto = require('node:crypto');
const common = require('./common');

function convertHtmlToJson(inputPath = common.INPUT_HTML, outputPath = common.JSON_PATH) {
  if (!fs.existsSync(inputPath)) throw new Error(`Source HTML not found: ${inputPath}`);
  const source = fs.readFileSync(inputPath, 'utf8');
  const $ = common.loadHtml(source);
  const categories = common.parseCategories($);
  const $panels = $('table.has-filter[data-utrans="utransform-panel"]');
  const records = [];
  $panels.each((index, element) => {
    const parsed = common.parsePanel($, $(element), index, categories);
    records.push(parsed.record);
  });
  const data = {
    schemaVersion: 1,
    source: inputPath,
    sourceSha256: crypto.createHash('sha256').update(source).digest('hex'),
    pageHtml: source,
    categories,
    records
  };
  const validation = common.validateRecords(records, categories);
  common.writeJson(outputPath, data);
  console.log(`Parsed ${records.length} of ${$panels.length} internship panels.`);
  console.log(`Loaded ${categories.length} category definitions.`);
  console.log(`Unique IDs: ${validation.counts.uniqueIds}; links checked: ${validation.counts.linksChecked}; malformed links: ${validation.counts.malformedLinks}.`);
  common.reportValidation(validation);
  return { data, validation };
}

if (require.main === module) {
  try {
    convertHtmlToJson(process.argv[2], process.argv[3]);
  } catch (error) {
    console.error(`Parse failed: ${error.message}`);
    process.exitCode = 1;
  }
}

module.exports = { convertHtmlToJson };
