'use strict';

const unavailable = () => {
  throw new Error('Filesystem access is unavailable in the browser.');
};

module.exports = {
  existsSync: unavailable,
  mkdirSync: unavailable,
  readFileSync: unavailable,
  writeFileSync: unavailable
};
