#!/usr/bin/env node
// Replace the data snapshot that opens by default: node tools/bundle-workbook.js path/to/Gulf_RRBO_EPR_Tracking_System.xlsx
const fs = require('fs'), path = require('path');
const file = process.argv[2];
if (!file) { console.error('Usage: node tools/bundle-workbook.js <workbook.xlsx>'); process.exit(1); }
const b64 = fs.readFileSync(file).toString('base64');
const name = path.basename(file);
const out = path.join(__dirname, '..', 'data', 'default-workbook.js');
fs.writeFileSync(out, `// Bundled snapshot of ${name}. Replace by running: node tools/bundle-workbook.js <file.xlsx>\nwindow.DEFAULT_WORKBOOK = ${JSON.stringify({ name, base64: b64 })};\n`);
console.log(`Bundled ${name} (${(b64.length / 1024).toFixed(0)} KB) into data/default-workbook.js`);
