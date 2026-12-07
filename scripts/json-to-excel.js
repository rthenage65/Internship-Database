'use strict';

const XLSX = require('xlsx');
const common = require('./common');
const { finalizeWorkbook } = require('./style-workbook');

const MISSING_FIELDS_HEADER = 'Missing Fields';
const ACTION_HEADER = 'Action';
const PAGE_TEMPLATE_PREFIX = '__PAGE_TEMPLATE__';
const PAGE_TEMPLATE_CHUNK_SIZE = 30000;
const FIELD_COLUMNS = [
  ['internshipsAvailable', 'Internship(s) Available'],
  ['responsibilities', 'Responsibilities'],
  ['training', 'Training'],
  ['compensation', 'Compensation'],
  ['address', 'Address'],
  ['contact', 'Contact']
];

async function convertJsonToExcel(jsonPath = common.JSON_PATH, excelPath = common.XLSX_PATH) {
  const data = common.readJson(jsonPath);
  const validation = common.validateRecords(data.records || [], data.categories || []);
  if (!common.reportValidation(validation)) throw new Error('JSON validation failed; workbook was not generated.');

  const workbook = XLSX.utils.book_new();
  const headers = [
    'ID', 'Organization', 'Website', 'Categories',
    ...FIELD_COLUMNS.map(([, label]) => label),
    ACTION_HEADER, MISSING_FIELDS_HEADER
  ];
  const rows = (data.records || []).map((record) => {
    const missing = FIELD_COLUMNS
      .filter(([key]) => !record.fields?.[key]?.present)
      .map(([, label]) => label)
      .join(', ');
    return [
      record.id,
      record.organization,
      record.website,
      (record.categoryCodes || []).join(', '),
      ...FIELD_COLUMNS.map(([key]) => record.fields?.[key]?.text || ''),
      'Keep',
      missing
    ];
  });
  const internships = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  internships['!autofilter'] = { ref: `A1:${XLSX.utils.encode_col(headers.length - 1)}${rows.length + 1}` };
  internships['!freeze'] = {
    xSplit: 0, ySplit: 1, topLeftCell: 'A2', activePane: 'bottomLeft', state: 'frozen'
  };
  internships['!cols'] = [
    { wch: 20 }, { wch: 32 }, { wch: 36 }, { wch: 26 },
    { wch: 48 }, { wch: 60 }, { wch: 38 }, { wch: 24 },
    { wch: 38 }, { wch: 54 }, { wch: 14 }, { wch: 48 }
  ];
  for (let row = 1; row <= rows.length; row++) {
    internships[`!rows`] ||= [];
    internships['!rows'][row] = { hpt: 42 };
  }

  const categories = XLSX.utils.aoa_to_sheet([
    ['Category Code', 'Label'],
    ...(data.categories || []).map(({ code, label }) => [code, label])
  ]);
  categories['!autofilter'] = { ref: `A1:B${(data.categories || []).length + 1}` };
  categories['!freeze'] = {
    xSplit: 0, ySplit: 1, topLeftCell: 'A2', activePane: 'bottomLeft', state: 'frozen'
  };
  categories['!cols'] = [{ wch: 20 }, { wch: 52 }];

  const backupRows = [
    ['ID', 'Original Panel HTML', 'Baseline JSON', 'Page Template Chunk', 'Source SHA-256'],
    ...(data.records || []).map((record) => [
      record.id,
      record.originalPanelHtml || record.panelHtml || '',
      JSON.stringify(record),
      '',
      ''
    ]),
    ...(() => {
      const encodedPage = Buffer.from(data.pageHtml || '', 'utf8').toString('base64');
      return Array.from(
        { length: Math.ceil(encodedPage.length / PAGE_TEMPLATE_CHUNK_SIZE) },
        (_, index) => [
          `${PAGE_TEMPLATE_PREFIX}${String(index + 1).padStart(3, '0')}`,
          '',
          '',
          encodedPage.slice(index * PAGE_TEMPLATE_CHUNK_SIZE, (index + 1) * PAGE_TEMPLATE_CHUNK_SIZE),
          index === 0 ? data.sourceSha256 || '' : ''
        ]
      );
    })()
  ];
  const backup = XLSX.utils.aoa_to_sheet(backupRows);
  backup['!cols'] = [{ wch: 20 }, { wch: 80 }, { wch: 80 }, { wch: 80 }, { wch: 24 }];

  XLSX.utils.book_append_sheet(workbook, internships, 'Internships');
  XLSX.utils.book_append_sheet(workbook, categories, 'Categories');
  XLSX.utils.book_append_sheet(workbook, backup, 'HTML Backup');
  const validationList = '"Paid,Unpaid,Stipend,Varies,Volunteer,To be discussed"';
  internships['!dataValidation'] = {
    type: 'list',
    allowBlank: true,
    sqref: `H2:H${rows.length + 1}`,
    formula1: validationList
  };
  common.ensureDir(excelPath);
  XLSX.writeFile(workbook, excelPath, { compression: true });
  await finalizeWorkbook(excelPath, rows.length);
  console.log(`Exported ${rows.length} internship row(s) and ${(data.categories || []).length} categories to ${excelPath}.`);
  const pageChunkCount = Math.ceil(Buffer.from(data.pageHtml || '', 'utf8').toString('base64').length / PAGE_TEMPLATE_CHUNK_SIZE);
  console.log(`HTML Backup contains ${data.records.length} original panel(s) and ${pageChunkCount} encoded page-template chunk(s); missing values are listed in "${MISSING_FIELDS_HEADER}".`);
  return workbook;
}

if (require.main === module) {
  convertJsonToExcel(process.argv[2], process.argv[3]).catch((error) => {
    console.error(`Export failed: ${error.message}`);
    process.exitCode = 1;
  });
}

module.exports = { convertJsonToExcel, FIELD_COLUMNS };
