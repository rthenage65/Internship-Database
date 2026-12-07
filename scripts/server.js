'use strict';

const path = require('node:path');
const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const common = require('./common');
const { importWorkbook } = require('./excel-to-json');
const { generateHtml } = require('./json-to-html');

const app = express();
const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 15 * 1024 * 1024, files: 1, fields: 0 },
  fileFilter(_request, file, callback) {
    if (path.extname(file.originalname).toLowerCase() !== '.xlsx') {
      callback(new Error('Choose an .xlsx workbook exported by this project.'));
      return;
    }
    callback(null, true);
  }
});

app.disable('x-powered-by');
app.use(express.static(path.join(common.ROOT, 'public'), {
  extensions: ['html'],
  maxAge: 0
}));

app.post('/api/convert', (request, response) => {
  upload.single('workbook')(request, response, (uploadError) => {
    if (uploadError) {
      const tooLarge = uploadError.code === 'LIMIT_FILE_SIZE';
      response.status(tooLarge ? 413 : 400).json({
        error: tooLarge ? 'The workbook must be 15 MB or smaller.' : uploadError.message
      });
      return;
    }
    if (!request.file) {
      response.status(400).json({ error: 'Select an .xlsx workbook to continue.' });
      return;
    }

    try {
      const workbook = XLSX.read(request.file.buffer, { type: 'buffer', cellText: true });
      const imported = importWorkbook(workbook);
      const generated = generateHtml(imported.data);
      const warnings = [
        ...imported.validation.warnings,
        ...imported.warnings.deleted.map((id) => `Entry ${id} is marked for deletion.`),
        ...imported.warnings.missingRows.map((id) => `Entry ${id} was missing from the sheet and restored from the backup.`),
        ...imported.warnings.newRecords.map((id) => `A new entry was added as ${id}.`)
      ];
      response.json({
        html: generated.output,
        summary: {
          recordCount: generated.generatedCount,
          categoryCount: generated.categoryCount,
          linkCount: generated.validation.counts.linksChecked,
          warnings
        }
      });
    } catch (error) {
      console.warn(`Workbook conversion failed: ${error.message}`);
      response.status(400).json({
        error: `Could not convert this workbook. ${error.message}`
      });
    }
  });
});

app.use((error, _request, response, _next) => {
  console.error(`Web server error: ${error.message}`);
  if (response.headersSent) return;
  response.status(500).json({ error: 'The server could not complete the request.' });
});

function startServer({ port = Number(process.env.PORT) || 3000, host = '127.0.0.1' } = {}) {
  const server = app.listen(port, host, () => {
    const address = server.address();
    console.log(`Internship Database is ready at http://${host}:${address.port}`);
    console.log('Uploaded workbooks are processed in memory and are not saved to disk.');
  });
  return server;
}

if (require.main === module) startServer();

module.exports = { app, startServer };
