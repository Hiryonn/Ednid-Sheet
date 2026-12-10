'use strict';
// Import et export Excel (.xlsx) d'Ednid Sheets, dans le processus principal (ExcelJS).
// Modèle échangé avec la page :
//   { sheets: [{ name, cells: { A1: { raw, value?, b, i, u, s, color, bg, align, fmt, dec, fs, bd } },
//                colW: { 0: px }, rowH: { 0: px }, filter: { c1, r1, c2, r2 } | null, freeze: bool }] }
const ExcelJS = require('exceljs');
const F = require('./renderer/formulas.js');

const PX_PER_CHAR = 7;
const toArgb = (hex) => (/^#[0-9a-f]{6}$/i.test(hex || '') ? 'FF' + hex.slice(1).toUpperCase() : null);
const fromArgb = (argb) => (/^[0-9a-f]{8}$/i.test(argb || '') ? '#' + argb.slice(2).toLowerCase() : null);

// ------------------------------------------------------------------ formats de nombre
function numFmtOf(cell) {
  const dec = cell.dec ?? null;
  const zeros = (d) => (d > 0 ? '.' + '0'.repeat(d) : '');
  switch (cell.fmt) {
    case 'number': return '#,##0' + zeros(dec ?? 2);
    case 'currency': return '#,##0' + zeros(dec ?? 2) + ' "€"';
    case 'percent': return '0' + zeros(dec ?? 0) + '%';
    case 'date': return 'dd/mm/yyyy';
    case 'datetime': return 'dd/mm/yyyy hh:mm';
    case 'time': return 'hh:mm';
    case 'longdate': return 'dddd d mmmm yyyy';
    case 'scientific': return '0' + zeros(dec ?? 2) + 'E+00';
    case 'text': return '@';
    default: return dec !== null ? '0' + zeros(dec) : null;
  }
}
function fmtFromNumFmt(code) {
  if (!code || code === 'General') return {};
  const c = String(code).replace(/"[^"]*"/g, (m) => (m.includes('€') ? '€' : ''));
  if (c === '@') return { fmt: 'text' };
  const decOf = () => { const m = /\.(0+)/.exec(c); return m ? m[1].length : 0; };
  if (/E\+/i.test(c)) return { fmt: 'scientific', dec: decOf() };
  if (c.includes('%')) return { fmt: 'percent', dec: decOf() };
  if (c.includes('€') || /\[\$€/.test(c)) return { fmt: 'currency', dec: decOf() };
  const plain = c.replace(/\[[^\]]*\]/g, '');
  if (/dddd|jjjj/i.test(plain)) return { fmt: 'longdate' };
  const hasDate = /[dy]|j|a{2}/i.test(plain);
  const hasTime = /h/i.test(plain);
  if (hasDate && hasTime) return { fmt: 'datetime' };
  if (hasDate || /^m+([/.-]|$)/i.test(plain)) return { fmt: 'date' };
  if (hasTime) return { fmt: 'time' };
  if (/[#0]/.test(c)) {
    const dec = decOf();
    if (/[#0],[#0]{3}/.test(c) || /#,##/.test(c)) return { fmt: 'number', dec };
    return dec ? { dec } : {};
  }
  return {};
}

// Nom de feuille accepté par Excel : 31 caractères, sans []:*?/\ , unique
function excelSheetName(name, used) {
  let n = String(name || 'Feuille').replace(/[[\]:*?/\\]/g, ' ').trim().slice(0, 31) || 'Feuille';
  let base = n, k = 2;
  while (used.has(n.toLowerCase())) { const suf = ' (' + k++ + ')'; n = base.slice(0, 31 - suf.length) + suf; }
  used.add(n.toLowerCase());
  return n;
}

// ------------------------------------------------------------------ export
async function exportWorkbook(model, file) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Ednid Sheets';
  wb.created = new Date();
  const used = new Set();
  for (const sh of model.sheets || []) {
    const ws = wb.addWorksheet(excelSheetName(sh.name, used), {
      views: sh.freeze ? [{ state: 'frozen', ySplit: 1, xSplit: 0 }] : [{}],
    });
    for (const [c, px] of Object.entries(sh.colW || {})) ws.getColumn(+c + 1).width = Math.max(1, Math.round(((+px - 5) / PX_PER_CHAR) * 10) / 10);
    for (const [r, px] of Object.entries(sh.rowH || {})) ws.getRow(+r + 1).height = Math.round(+px * 0.75 * 10) / 10;
    for (const [addr, cell] of Object.entries(sh.cells || {})) {
      if (!F.parseAddress(addr)) continue;
      const xc = ws.getCell(addr);
      const raw = String(cell.raw ?? '');
      const value = cell.value;
      const result = value && typeof value === 'object' && value.error ? { error: value.error } : value;
      if (raw.startsWith('=') && raw.length > 1 && cell.fmt !== 'text') {
        let formula;
        try { formula = F.toExcelFormula(raw); } catch { formula = null; }
        if (formula) xc.value = { formula, result: result === '' ? undefined : result };
        else xc.value = raw;
      } else if (raw !== '') {
        if (cell.fmt === 'text') xc.value = raw.replace(/^'/, '');
        else {
          const p = F.parseInput(raw);
          if (F.isErr(p.v)) xc.value = { error: p.v.code === '#VALEUR!' ? '#VALUE!' : p.v.code === '#NOM?' ? '#NAME?' : p.v.code === '#NOMBRE!' ? '#NUM!' : p.v.code };
          else xc.value = p.v;
        }
      }
      const font = {};
      if (cell.b) font.bold = true;
      if (cell.i) font.italic = true;
      if (cell.u) font.underline = true;
      if (cell.s) font.strike = true;
      if (cell.fs) font.size = cell.fs;
      if (toArgb(cell.color)) font.color = { argb: toArgb(cell.color) };
      if (Object.keys(font).length) xc.font = font;
      if (toArgb(cell.bg)) xc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: toArgb(cell.bg) } };
      if (cell.align || cell.wrap) xc.alignment = { ...(cell.align ? { horizontal: cell.align } : {}), ...(cell.wrap ? { wrapText: true, vertical: 'top' } : {}) };
      if (cell.bd) {
        const thin = { style: 'thin', color: { argb: 'FF808080' } };
        xc.border = { top: thin, left: thin, bottom: thin, right: thin };
      }
      const nf = numFmtOf(cell);
      if (nf) xc.numFmt = nf;
    }
    if (sh.filter) {
      ws.autoFilter = { from: F.addressOf(sh.filter.c1, sh.filter.r1), to: F.addressOf(sh.filter.c2, sh.filter.r2) };
    }
  }
  if (!wb.worksheets.length) wb.addWorksheet('Feuil1');
  await wb.xlsx.writeFile(file);
  return file;
}

// ------------------------------------------------------------------ import
function plainText(v) {
  if (v && Array.isArray(v.richText)) return v.richText.map((r) => r.text).join('');
  if (v && v.text !== undefined) return String(v.text);
  return v;
}
// Valeur Excel -> contenu brut d'Ednid Sheets
function rawOf(value, fmt) {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) {
    const serial = (value.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
    return { raw: String(Math.round(serial * 1e8) / 1e8).replace('.', ','), fmt: fmt || (serial % 1 ? 'datetime' : 'date') };
  }
  if (typeof value === 'number') return String(value).replace('.', ',');
  if (typeof value === 'boolean') return value ? 'VRAI' : 'FAUX';
  if (typeof value === 'object' && value.error) return (F.ERROR_CODES[value.error] || F.E.VALUE).code;
  const t = String(plainText(value) ?? '');
  // Un texte qui ressemblerait à un nombre ou une formule reste du texte
  if (t.startsWith('=') || typeof F.parseInput(t).v !== 'string') return "'" + t;
  return t;
}

async function importWorkbook(file) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const sheets = [];
  wb.eachSheet((ws) => {
    const cells = {};
    const colW = {};
    const rowH = {};
    let maxRow = 0, maxCol = 0;
    ws.eachRow({ includeEmpty: false }, (row, r) => {
      if (row.height && Math.abs(row.height - 15) > 0.5) rowH[r - 1] = Math.round(row.height / 0.75);
      row.eachCell({ includeEmpty: false }, (xc) => {
        const addr = xc.address;
        if (!F.parseAddress(addr)) return;
        if (xc.isMerged && xc.master && xc.master.address !== addr) return;
        const cell = {};
        const style = fmtFromNumFmt(xc.numFmt);
        Object.assign(cell, style);
        const v = xc.value;
        let formula = null;
        if (v && typeof v === 'object' && (v.formula || v.sharedFormula)) formula = xc.formula || v.formula;
        if (formula) cell.raw = F.fromExcelFormula(formula);
        else {
          const r = rawOf(v && typeof v === 'object' && 'result' in v ? v.result : v, style.fmt);
          if (r && typeof r === 'object') { cell.raw = r.raw; cell.fmt = r.fmt; }
          else cell.raw = r;
        }
        const font = xc.font || {};
        if (font.bold) cell.b = true;
        if (font.italic) cell.i = true;
        if (font.underline) cell.u = true;
        if (font.strike) cell.s = true;
        if (font.size && font.size !== 11) cell.fs = Math.round(font.size);
        const fc = fromArgb(font.color && font.color.argb);
        if (fc && fc !== '#000000') cell.color = fc;
        const fill = xc.fill;
        const bg = fill && fill.type === 'pattern' && fill.pattern === 'solid' && fromArgb(fill.fgColor && fill.fgColor.argb);
        if (bg) cell.bg = bg;
        const al = xc.alignment || {};
        if (['left', 'center', 'right'].includes(al.horizontal)) cell.align = al.horizontal;
        if (al.wrapText) cell.wrap = true;
        const bd = xc.border || {};
        if (bd.top || bd.bottom || bd.left || bd.right) cell.bd = true;
        if (cell.raw === '' && Object.keys(cell).length === 1) return;
        cells[addr] = cell;
        const p = F.parseAddress(addr);
        maxRow = Math.max(maxRow, p.row + 1);
        maxCol = Math.max(maxCol, p.col + 1);
      });
    });
    (ws.columns || []).forEach((col, i) => {
      if (col && col.width && Math.abs(col.width - 9.140625) > 0.2 && Math.abs(col.width - 8.43) > 0.2) colW[i] = Math.round(col.width * PX_PER_CHAR + 5);
    });
    let filter = null;
    const af = ws.autoFilter;
    if (af) {
      const ref = typeof af === 'string' ? af : `${typeof af.from === 'string' ? af.from : F.addressOf(af.from.column - 1, af.from.row - 1)}:${typeof af.to === 'string' ? af.to : F.addressOf(af.to.column - 1, af.to.row - 1)}`;
      const [a, b] = ref.split(':').map((x) => F.parseAddress(x));
      if (a && b) filter = { c1: a.col, r1: a.row, c2: b.col, r2: b.row, cols: {} };
    }
    const view = (ws.views || [])[0] || {};
    sheets.push({
      name: ws.name,
      cells,
      colW,
      rowH,
      rows: Math.max(200, maxRow + 50),
      cols: Math.max(26, maxCol + 2),
      filter,
      freeze: view.state === 'frozen' && view.ySplit === 1,
    });
  });
  if (!sheets.length) sheets.push({ name: 'Feuil1', cells: {}, colW: {}, rowH: {}, rows: 200, cols: 26, filter: null, freeze: false });
  return { sheets };
}

module.exports = { exportWorkbook, importWorkbook, numFmtOf, fmtFromNumFmt };
