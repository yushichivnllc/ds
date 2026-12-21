'use strict';
const fs = require('fs');
const path = require('path');
const { sanitizeState } = require('./excel');

/** State mẫu CT2903 trích nguyên văn từ file gốc drl (1).xlsx trên Google Drive. */
function getTemplateState() {
  const raw = JSON.parse(
    fs.readFileSync(path.join(__dirname, 'template-data.json'), 'utf8')
  );
  return sanitizeState(raw);
}

module.exports = { getTemplateState };
