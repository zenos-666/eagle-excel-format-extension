const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const MAX_ROWS = 1000;
const MAX_COLS = 60;

const params = new URLSearchParams(window.location.search);
const filePath = params.get('path') || '';
const eagleTheme = (params.get('theme') || 'DARK').toUpperCase();
const rawLang = params.get('lang') || (typeof eagle !== 'undefined' && eagle.app && eagle.app.locale) || navigator.language || 'en';

document.documentElement.setAttribute('data-theme', eagleTheme);

function loadLocaleStrings(lang) {
  const normalized = String(lang).replace('-', '_');
  const candidates = [normalized, normalized.startsWith('zh') ? 'zh_CN' : 'en', 'en'];
  for (const code of candidates) {
    const localePath = path.join(__dirname, '..', '_locales', code + '.json');
    if (fs.existsSync(localePath)) {
      try {
        const parsed = JSON.parse(fs.readFileSync(localePath, 'utf8'));
        if (parsed && parsed.viewer) return parsed.viewer;
      } catch {}
    }
  }
  return {
    loading: 'Parsing spreadsheet...',
    missingPath: 'No file path parameter received.',
    searchPlaceholder: 'Search cells...',
    matchSuffix: 'matches',
    filterMatched: 'Matched rows only',
    firstRowHeader: '1st row header',
    exportCsv: 'Export CSV',
    formulaHint: 'Click any cell to inspect and copy',
    emptyCell: '(empty)',
    copied: 'Copied',
    emptySheet: 'Worksheet is empty',
    rowsUnit: 'rows',
    colsUnit: 'cols',
    truncatedNotice: 'Showing first {maxRows} × {maxCols} (full sheet: {totalRows} × {totalCols}).',
    loadErrorPrefix: 'Failed to load: ',
    loadErrorFallback: 'Unable to parse file.',
  };
}

const i18n = loadLocaleStrings(rawLang);

function decodeCsvBuffer(buffer) {
  const bytes = new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
  const hasUtf8Bom = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(hasUtf8Bom ? bytes.subarray(3) : bytes);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(bytes);
    } catch {
      return buffer.toString('utf8').replace(/^\uFEFF/, '');
    }
  }
}

const state = {
  workbook: null,
  activeSheetIndex: 0,
  searchQuery: '',
  filterMatchedOnly: false,
  firstRowIsHeader: true,
  zoom: 100,
  sortCol: -1,
  sortDir: 'asc',
};

const els = {
  extBadge: document.getElementById('extBadge'),
  fileTitle: document.getElementById('fileTitle'),
  sheetStats: document.getElementById('sheetStats'),
  searchInput: document.getElementById('searchInput'),
  searchCount: document.getElementById('searchCount'),
  filterMatchedBtn: document.getElementById('filterMatchedBtn'),
  firstRowHeaderCheck: document.getElementById('firstRowHeaderCheck'),
  firstRowHeaderLabel: document.getElementById('firstRowHeaderLabel'),
  zoomOutBtn: document.getElementById('zoomOutBtn'),
  zoomInBtn: document.getElementById('zoomInBtn'),
  zoomLabel: document.getElementById('zoomLabel'),
  exportCsvBtn: document.getElementById('exportCsvBtn'),
  truncationBanner: document.getElementById('truncationBanner'),
  activeCellRef: document.getElementById('activeCellRef'),
  activeCellFormula: document.getElementById('activeCellFormula'),
  copyToast: document.getElementById('copyToast'),
  statusMessage: document.getElementById('statusMessage'),
  sheetTable: document.getElementById('sheetTable'),
  tableHead: document.getElementById('tableHead'),
  tableBody: document.getElementById('tableBody'),
  sheetTabsBar: document.getElementById('sheetTabsBar'),
};

// Apply initial localized labels
if (els.searchInput) els.searchInput.placeholder = i18n.searchPlaceholder;
if (els.filterMatchedBtn) els.filterMatchedBtn.textContent = i18n.filterMatched;
if (els.firstRowHeaderLabel) els.firstRowHeaderLabel.textContent = i18n.firstRowHeader;
if (els.exportCsvBtn) els.exportCsvBtn.textContent = i18n.exportCsv;
if (els.activeCellFormula) els.activeCellFormula.textContent = i18n.formulaHint;
if (els.statusMessage) els.statusMessage.textContent = i18n.loading;

function colIndexToLetter(index) {
  let letter = '';
  let n = index;
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

function loadWorkbook() {
  if (!filePath) {
    els.statusMessage.textContent = i18n.missingPath;
    return;
  }

  try {
    const extLower = path.extname(filePath).toLowerCase();
    const buffer = fs.readFileSync(filePath);
    state.workbook = extLower === '.csv'
      ? XLSX.read(decodeCsvBuffer(buffer), {
          type: 'string',
          cellFormula: true,
          cellNF: true,
          cellText: true,
        })
      : XLSX.read(buffer, {
          type: 'buffer',
          cellFormula: true,
          cellNF: true,
          cellText: true,
        });

    const baseName = path.basename(filePath);
    const ext = extLower.replace('.', '').toUpperCase() || 'XLSX';
    els.fileTitle.textContent = baseName;
    els.extBadge.textContent = ext;

    renderSheetTabs();
    renderActiveSheet();
  } catch (err) {
    els.statusMessage.textContent = i18n.loadErrorPrefix + (err.message || i18n.loadErrorFallback);
    els.sheetTable.hidden = true;
  }
}

function renderSheetTabs() {
  els.sheetTabsBar.innerHTML = '';
  state.workbook.SheetNames.forEach((name, idx) => {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'sheet-tab' + (idx === state.activeSheetIndex ? ' active' : '');
    btn.textContent = name;
    btn.addEventListener('click', () => {
      state.activeSheetIndex = idx;
      state.sortCol = -1;
      renderSheetTabs();
      renderActiveSheet();
    });
    els.sheetTabsBar.appendChild(btn);
  });
}

function renderActiveSheet() {
  const sheetName = state.workbook.SheetNames[state.activeSheetIndex];
  const ws = state.workbook.Sheets[sheetName];

  if (!ws || !ws['!ref']) {
    els.statusMessage.hidden = false;
    els.statusMessage.textContent = i18n.emptySheet;
    els.sheetTable.hidden = true;
    els.truncationBanner.hidden = true;
    els.sheetStats.textContent = '0 × 0';
    return;
  }

  const range = XLSX.utils.decode_range(ws['!ref']);
  const totalRows = range.e.r - range.s.r + 1;
  const totalCols = range.e.c - range.s.c + 1;
  const renderRows = Math.min(totalRows, MAX_ROWS);
  const renderCols = Math.min(totalCols, MAX_COLS);

  els.sheetStats.textContent = `${totalRows} ${i18n.rowsUnit} × ${totalCols} ${i18n.colsUnit}`;
  els.statusMessage.hidden = true;
  els.sheetTable.hidden = false;

  if (totalRows > MAX_ROWS || totalCols > MAX_COLS) {
    els.truncationBanner.hidden = false;
    els.truncationBanner.textContent = i18n.truncatedNotice
      .replace('{maxRows}', String(renderRows))
      .replace('{maxCols}', String(renderCols))
      .replace('{totalRows}', String(totalRows))
      .replace('{totalCols}', String(totalCols));
  } else {
    els.truncationBanner.hidden = true;
  }

  const headTr = document.createElement('tr');
  const cornerTh = document.createElement('th');
  cornerTh.textContent = '#';
  headTr.appendChild(cornerTh);

  for (let c = 0; c < renderCols; c++) {
    const th = document.createElement('th');
    const colLabel = colIndexToLetter(range.s.c + c);
    th.textContent = state.sortCol === c ? `${colLabel} ${state.sortDir === 'asc' ? '↑' : '↓'}` : colLabel;
    th.addEventListener('click', () => {
      if (state.sortCol === c) {
        state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
      } else {
        state.sortCol = c;
        state.sortDir = 'asc';
      }
      renderActiveSheet();
    });
    headTr.appendChild(th);
  }
  els.tableHead.innerHTML = '';
  els.tableHead.appendChild(headTr);

  let rowObjects = [];
  for (let r = 0; r < renderRows; r++) {
    const cells = [];
    for (let c = 0; c < renderCols; c++) {
      const addr = XLSX.utils.encode_cell({ r: range.s.r + r, c: range.s.c + c });
      const cell = ws[addr];
      cells.push({
        addr,
        text: cell ? String(cell.w !== undefined ? cell.w : cell.v ?? '') : '',
        raw: cell ? cell.v : '',
        formula: cell && cell.f ? '=' + cell.f : '',
        isNum: Boolean(cell && cell.t === 'n'),
      });
    }
    rowObjects.push({ rowIndex: r + 1, cells });
  }

  if (state.sortCol >= 0 && rowObjects.length > 1) {
    const comparator = (a, b) => {
      const av = a.cells[state.sortCol]?.raw ?? '';
      const bv = b.cells[state.sortCol]?.raw ?? '';
      if (typeof av === 'number' && typeof bv === 'number') {
        return state.sortDir === 'asc' ? av - bv : bv - av;
      }
      return state.sortDir === 'asc'
        ? String(av).localeCompare(String(bv), rawLang)
        : String(bv).localeCompare(String(av), rawLang);
    };
    if (state.firstRowIsHeader) {
      rowObjects = [rowObjects[0], ...rowObjects.slice(1).sort(comparator)];
    } else {
      rowObjects = rowObjects.sort(comparator);
    }
  }

  const query = state.searchQuery.trim().toLowerCase();
  if (els.filterMatchedBtn) {
    els.filterMatchedBtn.hidden = !query;
    els.filterMatchedBtn.classList.toggle('active', state.filterMatchedOnly);
  }

  let matchCount = 0;
  if (query) {
    rowObjects.forEach((r) => {
      r.cells.forEach((c) => {
        if (c.text.toLowerCase().includes(query)) matchCount++;
      });
    });
  }

  const rowsToRender =
    query && state.filterMatchedOnly
      ? rowObjects.filter((r, idx) =>
          (state.firstRowIsHeader && idx === 0) ||
          r.cells.some((c) => c.text.toLowerCase().includes(query))
        )
      : rowObjects;

  const frag = document.createDocumentFragment();
  rowsToRender.forEach((rowObj) => {
    const tr = document.createElement('tr');
    const idxTd = document.createElement('td');
    idxTd.className = 'row-index';
    idxTd.textContent = String(rowObj.rowIndex);
    tr.appendChild(idxTd);

    rowObj.cells.forEach((cell) => {
      const td = document.createElement('td');
      td.textContent = cell.text;
      if (cell.isNum) td.classList.add('num');

      if (query && cell.text.toLowerCase().includes(query)) {
        td.classList.add('match');
      }

      td.addEventListener('click', () => {
        const prev = els.tableBody.querySelector('td.selected');
        if (prev) prev.classList.remove('selected');
        td.classList.add('selected');

        if (els.activeCellRef) els.activeCellRef.textContent = cell.addr;
        if (els.activeCellFormula) {
          els.activeCellFormula.textContent = cell.formula
            ? `${cell.formula}  →  ${cell.text}`
            : cell.text || i18n.emptyCell;
        }

        if (cell.text && navigator.clipboard) {
          navigator.clipboard.writeText(cell.text).then(() => {
            if (els.copyToast) {
              els.copyToast.textContent = i18n.copied;
              setTimeout(() => {
                els.copyToast.textContent = '';
              }, 1200);
            }
          }).catch(() => {});
        }
      });

      tr.appendChild(td);
    });

    frag.appendChild(tr);
  });

  els.tableBody.innerHTML = '';
  els.tableBody.appendChild(frag);

  if (els.searchCount) {
    els.searchCount.textContent = query ? `${matchCount} ${i18n.matchSuffix}` : '';
  }
}

function applyZoom() {
  els.zoomLabel.textContent = state.zoom + '%';
  // Real font-size scaling preserves sticky headers and crisp scroll boundaries
  els.sheetTable.style.fontSize = Math.round((13 * state.zoom) / 100) + 'px';
}

if (els.searchInput) {
  els.searchInput.addEventListener('input', (e) => {
    state.searchQuery = e.target.value;
    if (!state.searchQuery.trim()) state.filterMatchedOnly = false;
    renderActiveSheet();
  });
}

if (els.filterMatchedBtn) {
  els.filterMatchedBtn.addEventListener('click', () => {
    state.filterMatchedOnly = !state.filterMatchedOnly;
    renderActiveSheet();
  });
}

if (els.firstRowHeaderCheck) {
  els.firstRowHeaderCheck.addEventListener('change', (e) => {
    state.firstRowIsHeader = Boolean(e.target.checked);
    renderActiveSheet();
  });
}

els.zoomOutBtn.addEventListener('click', () => {
  state.zoom = Math.max(70, state.zoom - 10);
  applyZoom();
});

els.zoomInBtn.addEventListener('click', () => {
  state.zoom = Math.min(150, state.zoom + 10);
  applyZoom();
});

if (els.exportCsvBtn) {
  els.exportCsvBtn.addEventListener('click', () => {
    if (!state.workbook) return;
    const sheetName = state.workbook.SheetNames[state.activeSheetIndex];
    const csv = XLSX.utils.sheet_to_csv(state.workbook.Sheets[sheetName]);
    const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${sheetName}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  });
}

loadWorkbook();
