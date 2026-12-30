/**
 * Removes unused bundles, CLI scripts, sourcemaps, type definitions, and docs
 * inside node_modules so the packaged .eagleplugin stays lightweight and clean
 * for Eagle Plugin Center review, while keeping runtime-required dist/cpexcel.js intact.
 */
import fs from 'fs';
import path from 'path';
import { createRequire } from 'module';

const pluginRoot = process.cwd();
const nodeModulesDir = path.resolve(pluginRoot, 'node_modules');
const xlsxDir = path.join(nodeModulesDir, 'xlsx');
const distDir = path.join(xlsxDir, 'dist');

const KEEP_XLSX_DIST_FILES = new Set(['cpexcel.js']);

let removedCount = 0;

function removeTarget(targetPath) {
  if (fs.existsSync(targetPath)) {
    fs.rmSync(targetPath, { recursive: true, force: true });
    removedCount++;
  }
}

// 1. Clean unused bundles in node_modules/xlsx/dist (keep cpexcel.js)
if (fs.existsSync(distDir)) {
  for (const entry of fs.readdirSync(distDir, { withFileTypes: true })) {
    if (KEEP_XLSX_DIST_FILES.has(entry.name)) continue;
    removeTarget(path.join(distDir, entry.name));
  }
}

// 2. Remove unused ESM bundle, CLI binaries, docs, and static images in xlsx
removeTarget(path.join(xlsxDir, 'xlsx.mjs'));
removeTarget(path.join(xlsxDir, 'formats.png'));
removeTarget(path.join(xlsxDir, 'README.md'));
removeTarget(path.join(nodeModulesDir, '.bin'));

// 3. Walk node_modules to remove dev-only bin/, types/, tests/, *.map, *.d.ts, *.njs
function cleanNodeModules(dir) {
  if (!fs.existsSync(dir)) return;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      if (entry.name === 'bin' || entry.name === 'types' || entry.name === 'test' || entry.name === 'tests') {
        removeTarget(full);
      } else {
        cleanNodeModules(full);
      }
    } else {
      const lower = entry.name.toLowerCase();
      if (lower.endsWith('.map') || lower.endsWith('.d.ts') || lower.endsWith('.njs') || lower === '.ds_store' || lower === 'thumbs.db') {
        removeTarget(full);
      }
    }
  }
}

cleanNodeModules(nodeModulesDir);
console.log(`[slim-xlsx] Removed ${removedCount} unused files/directories from node_modules.`);

// 4. Self-check that require('xlsx') still loads and parses cleanly after slimming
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
