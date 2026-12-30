const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const CONFIG = {
  size: 600,
  style: 'sheet-card',
  maxRows: 12,
  maxCols: 6,
  showSheetFooter: true,
  accentColor: '#15803D',
  writeSummaryToAnnotation: false,
};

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

function colIndexToLetter(index) {
  let letter = '';
  let n = index;
  while (n >= 0) {
    letter = String.fromCharCode((n % 26) + 65) + letter;
    n = Math.floor(n / 26) - 1;
  }
  return letter;
}

function truncateText(ctx, text, maxWidth) {
  if (!text) return '';
  if (ctx.measureText(text).width <= maxWidth) return text;
  let result = text;
  while (result.length > 0 && ctx.measureText(result + '…').width > maxWidth) {
    result = result.slice(0, -1);
  }
  return result + '…';
}

/**
 * Eagle 4.0 Format Extension Thumbnail Generator
 * @param {{ src: string, dest: string, item: Record<string, any> }} params
 */
module.exports = async ({ src, dest, item }) => {
  return new Promise(async (resolve, reject) => {
    try {
      const extLower = path.extname(src).toLowerCase();
      const buffer = fs.readFileSync(src);
      const wb = extLower === '.csv'
        ? XLSX.read(decodeCsvBuffer(buffer), {
            type: 'string',
            sheetRows: CONFIG.maxRows + 2,
            cellText: true,
            cellNF: true,
          })
        : XLSX.read(buffer, {
            type: 'buffer',
            sheetRows: CONFIG.maxRows + 2,
            cellText: true,
            cellNF: true,
          });

      const fileName = path.basename(src);
      const ext = extLower.replace('.', '').toUpperCase() || 'XLSX';
      const firstSheetName = wb.SheetNames[0];
      const ws = firstSheetName ? wb.Sheets[firstSheetName] : null;

      let totalRows = 0;
      let totalCols = 0;
      const matrix = [];

      if (ws && ws['!ref']) {
        const range = XLSX.utils.decode_range(ws['!ref']);
        totalRows = range.e.r - range.s.r + 1;
        totalCols = range.e.c - range.s.c + 1;

        const rLimit = Math.min(totalRows, CONFIG.maxRows);
        const cLimit = Math.min(totalCols, CONFIG.maxCols);

        for (let r = 0; r < rLimit; r++) {
          const row = [];
          for (let c = 0; c < cLimit; c++) {
            const addr = XLSX.utils.encode_cell({ r: range.s.r + r, c: range.s.c + c });
            const cell = ws[addr];
            row.push({
              text: cell ? String(cell.w !== undefined ? cell.w : cell.v ?? '') : '',
              isNum: Boolean(cell && cell.t === 'n'),
            });
          }
          matrix.push(row);
        }
      }

      const width = CONFIG.size;
      const height = Math.round(CONFIG.size * 0.78);
      const dpr = 2;

      const canvas = document.createElement('canvas');
      canvas.width = width * dpr;
      canvas.height = height * dpr;
      const ctx = canvas.getContext('2d');
      ctx.scale(dpr, dpr);

      const scale = width / 600;
      const isHeaderBanner = CONFIG.style === 'header-banner';
      const bg = '#FFFFFF';
      const headerBg = '#F1F5F9';
      const gridLine = '#E2E8F0';
      const textPrimary = '#0F172A';
      const textMuted = '#64748B';
      const stripeBg = '#F8FAFC';

      ctx.fillStyle = bg;
      ctx.fillRect(0, 0, width, height);

      const topBannerH = Math.round((isHeaderBanner ? 58 : 42) * scale);
      const footerH = CONFIG.showSheetFooter ? Math.round(34 * scale) : 0;
      const gridTop = topBannerH;
      const gridHeight = height - topBannerH - footerH;
      const padX = Math.round(16 * scale);

      if (isHeaderBanner) {
        ctx.fillStyle = CONFIG.accentColor;
        ctx.fillRect(0, 0, width, topBannerH);
      } else {
        ctx.fillStyle = headerBg;
        ctx.fillRect(0, 0, width, topBannerH);
        ctx.fillStyle = CONFIG.accentColor;
        ctx.fillRect(0, 0, width, Math.max(3, Math.round(4 * scale)));
      }

      const badgeSize = Math.round(22 * scale);
      const badgeY = Math.round((topBannerH - badgeSize) / 2 + (isHeaderBanner ? 0 : 2 * scale));
      ctx.fillStyle = isHeaderBanner ? 'rgba(255,255,255,0.22)' : CONFIG.accentColor;
      ctx.beginPath();
      ctx.roundRect(padX, badgeY, badgeSize, badgeSize, Math.round(4 * scale));
      ctx.fill();

      ctx.fillStyle = '#FFFFFF';
      ctx.font = `700 ${Math.round(11 * scale)}px -apple-system, BlinkMacSystemFont, sans-serif`;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText('X', padX + badgeSize / 2, badgeY + badgeSize / 2 + 0.5);

      ctx.textAlign = 'left';
      ctx.fillStyle = isHeaderBanner ? '#FFFFFF' : textPrimary;
      ctx.font = `600 ${Math.round(13 * scale)}px "PingFang SC", "Microsoft YaHei", -apple-system, sans-serif`;
      const titleX = padX + badgeSize + Math.round(10 * scale);
      ctx.fillText(truncateText(ctx, fileName, width - titleX - Math.round(78 * scale)), titleX, badgeY + badgeSize / 2 + 0.5);

      ctx.textAlign = 'right';
      ctx.fillStyle = isHeaderBanner ? 'rgba(255,255,255,0.9)' : CONFIG.accentColor;
      ctx.font = `600 ${Math.round(11 * scale)}px ui-monospace, SFMono-Regular, Menlo, monospace`;
      ctx.fillText(ext, width - padX, badgeY + badgeSize / 2 + 0.5);

      const visibleCols = Math.min(Math.max(totalCols, 1), CONFIG.maxCols);
      const visibleRows = Math.min(Math.max(matrix.length, 1), CONFIG.maxRows);
      const rowNumColW = Math.round(32 * scale);
      const colHeaderH = Math.round(22 * scale);
      const dataAreaW = width - rowNumColW;
      const colW = dataAreaW / visibleCols;
      const rowH = Math.max(Math.round(22 * scale), Math.floor((gridHeight - colHeaderH) / visibleRows));

      ctx.fillStyle = headerBg;
      ctx.fillRect(0, gridTop, width, colHeaderH);
      ctx.strokeStyle = gridLine;
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(0, gridTop + colHeaderH + 0.5);
      ctx.lineTo(width, gridTop + colHeaderH + 0.5);
      ctx.stroke();

      ctx.fillStyle = textMuted;
      ctx.font = `500 ${Math.round(10 * scale)}px ui-monospace, SFMono-Regular, monospace`;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';

      for (let c = 0; c < visibleCols; c++) {
        const cx = rowNumColW + c * colW;
        ctx.fillText(colIndexToLetter(c), cx + colW / 2, gridTop + colHeaderH / 2);
        ctx.beginPath();
        ctx.moveTo(Math.round(cx) + 0.5, gridTop);
        ctx.lineTo(Math.round(cx) + 0.5, height - footerH);
        ctx.stroke();
      }

      for (let r = 0; r < matrix.length; r++) {
        const ry = gridTop + colHeaderH + r * rowH;
        if (ry >= height - footerH) break;

        if (r === 0) {
          ctx.fillStyle = 'rgba(21, 128, 61, 0.08)';
          ctx.fillRect(rowNumColW, ry, dataAreaW, rowH);
        } else if (r % 2 === 1) {
          ctx.fillStyle = stripeBg;
          ctx.fillRect(rowNumColW, ry, dataAreaW, rowH);
        }

        ctx.fillStyle = headerBg;
        ctx.fillRect(0, ry, rowNumColW, rowH);
        ctx.fillStyle = textMuted;
        ctx.font = `500 ${Math.round(9.5 * scale)}px ui-monospace, SFMono-Regular, monospace`;
        ctx.textAlign = 'center';
        ctx.fillText(String(r + 1), rowNumColW / 2, ry + rowH / 2);

        const rowData = matrix[r];
        for (let c = 0; c < visibleCols; c++) {
          const cell = rowData[c];
          if (!cell || !cell.text) continue;
          const cx = rowNumColW + c * colW;
          const cellPad = Math.round(7 * scale);
          ctx.fillStyle = textPrimary;
          ctx.font = r === 0
            ? `600 ${Math.round(11 * scale)}px "PingFang SC", "Microsoft YaHei", sans-serif`
            : cell.isNum
            ? `500 ${Math.round(10.5 * scale)}px ui-monospace, SFMono-Regular, monospace`
            : `400 ${Math.round(10.5 * scale)}px "PingFang SC", "Microsoft YaHei", sans-serif`;

          if (cell.isNum && r > 0) {
            ctx.textAlign = 'right';
            ctx.fillText(truncateText(ctx, cell.text, colW - cellPad * 2), cx + colW - cellPad, ry + rowH / 2);
          } else {
            ctx.textAlign = 'left';
            ctx.fillText(truncateText(ctx, cell.text, colW - cellPad * 2), cx + cellPad, ry + rowH / 2);
          }
        }

        ctx.strokeStyle = gridLine;
        ctx.beginPath();
        ctx.moveTo(0, Math.round(ry + rowH) + 0.5);
        ctx.lineTo(width, Math.round(ry + rowH) + 0.5);
        ctx.stroke();
      }

      if (CONFIG.showSheetFooter) {
        const fy = height - footerH;
        ctx.fillStyle = headerBg;
        ctx.fillRect(0, fy, width, footerH);
        ctx.strokeStyle = gridLine;
        ctx.beginPath();
        ctx.moveTo(0, fy + 0.5);
        ctx.lineTo(width, fy + 0.5);
        ctx.stroke();

        let tabX = padX;
        const maxTabs = Math.min(wb.SheetNames.length, 3);
        for (let i = 0; i < maxTabs; i++) {
          const label = truncateText(ctx, wb.SheetNames[i], Math.round(110 * scale));
          ctx.font = `${i === 0 ? '600' : '500'} ${Math.round(10.5 * scale)}px "PingFang SC", "Microsoft YaHei", sans-serif`;
          const tw = ctx.measureText(label).width + Math.round(18 * scale);
          if (i === 0) {
            ctx.fillStyle = bg;
            ctx.fillRect(tabX, fy, tw, footerH);
            ctx.fillStyle = CONFIG.accentColor;
            ctx.fillRect(tabX, fy, tw, Math.max(2, Math.round(2.5 * scale)));
          }
          ctx.fillStyle = i === 0 ? textPrimary : textMuted;
          ctx.textAlign = 'left';
          ctx.fillText(label, tabX + Math.round(9 * scale), fy + footerH / 2 + 1);
          tabX += tw + Math.round(4 * scale);
        }

        ctx.fillStyle = textMuted;
        ctx.font = `500 ${Math.round(10 * scale)}px ui-monospace, "PingFang SC", sans-serif`;
        ctx.textAlign = 'right';
        ctx.fillText(`${wb.SheetNames.length} · ${totalRows}×${totalCols}`, width - padX, fy + footerH / 2 + 1);
      }

      const dataUrl = canvas.toDataURL('image/png');
      const base64Data = dataUrl.replace(/^data:image\/png;base64,/, '');
      fs.writeFileSync(dest, Buffer.from(base64Data, 'base64'));

      item.width = width * dpr;
      item.height = height * dpr;

      if (CONFIG.writeSummaryToAnnotation && !item.annotation) {
        item.annotation = `Sheets (${wb.SheetNames.length}): ${wb.SheetNames.join(', ')}`;
      }

      resolve(item);
    } catch (err) {
      reject(err);
    }
  });
};
