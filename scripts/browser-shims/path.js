'use strict';

function join(...parts) {
  return parts.filter(Boolean).join('/').replace(/\/+/g, '/');
}

module.exports = {
  dirname(value) {
    return value.slice(0, value.lastIndexOf('/')) || '.';
  },
  join,
  resolve: join
};
