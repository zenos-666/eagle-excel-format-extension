/**
 * Removes unused browser/ESM/minified bundles inside node_modules/xlsx/dist
 * while keeping runtime-required dist/cpexcel.js intact, then self-checks require('xlsx').
 */
import fs from 'fs';
import path from 'path';
import { createRequire } from 'module';

const KEEP_DIST_FILES = new Set(['cpexcel.js']);
const distDir = path.resolve(process.cwd(), 'node_modules', 'xlsx', 'dist');

if (fs.existsSync(distDir)) {
  let removedCount = 0;
  for (const entry of fs.readdirSync(distDir, { withFileTypes: true })) {
    if (KEEP_DIST_FILES.has(entry.name)) continue;
    fs.rmSync(path.join(distDir, entry.name), { recursive: true, force: true });
    removedCount++;
  }
  console.log(`[slim-xlsx] Removed ${removedCount} unused entries in node_modules/xlsx/dist (kept: ${[...KEEP_DIST_FILES].join(', ')}).`);
} else {
  console.log('[slim-xlsx] node_modules/xlsx/dist not present; nothing to clean.');
}

// Self-check that require('xlsx') still loads and parses cleanly after slimming
const require = createRequire(import.meta.url);
const XLSX = require('xlsx');
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Key', 'Value'], ['check', 1]]), 'SelfCheck');
const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
const parsed = XLSX.read(buf, { type: 'buffer' });
if (!parsed.SheetNames.includes('SelfCheck')) {
  throw new Error('[slim-xlsx] Self-check failed: could not read back generated workbook.');
}
console.log(`[slim-xlsx] Self-check passed: xlsx ${XLSX.version} loads and parses cleanly.`);
