'use strict';

const path = require('node:path');
const express = require('express');
const common = require('./common');

const app = express();
app.disable('x-powered-by');
app.use(express.static(path.join(common.ROOT, 'dist'), {
  extensions: ['html'],
  maxAge: 0
}));

function startServer({ port = Number(process.env.PORT) || 3000, host = '127.0.0.1' } = {}) {
  const server = app.listen(port, host, () => {
    const address = server.address();
    console.log(`Internship Database is ready at http://${host}:${address.port}`);
    console.log('The browser app processes workbooks locally; this server only hosts static files.');
  });
  return server;
}

if (require.main === module) startServer();

module.exports = { app, startServer };
