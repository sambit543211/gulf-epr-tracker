#!/usr/bin/env node
// Bundle the saved copies of the two side files used when the live links are not reachable:
//   node tools/bundle-extras.js <batch-consumption.xlsx> <rrbo-summary.xlsx>
const fs = require('fs'), path = require('path');
const [cons, sap] = process.argv.slice(2);
if (!cons || !sap) { console.error('Usage: node tools/bundle-extras.js <batch-consumption.xlsx> <rrbo-summary.xlsx>'); process.exit(1); }
const pack = (f) => ({ name: path.basename(f), base64: fs.readFileSync(f).toString('base64') });
const out = path.join(__dirname, '..', 'data', 'default-extras.js');
fs.writeFileSync(out, `// Saved copies of the batch consumption file and the SAP RRBO summary. Rebuild: node tools/bundle-extras.js <cons.xlsx> <summary.xlsx>\nwindow.DEFAULT_CONS = ${JSON.stringify(pack(cons))};\nwindow.DEFAULT_SAP = ${JSON.stringify(pack(sap))};\n`);
console.log('Wrote data/default-extras.js');
