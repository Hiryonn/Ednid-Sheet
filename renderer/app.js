'use strict';
// Ednid Sheets : tableur. Classeurs .esheet (JSON, plusieurs feuilles) ; import et export Excel (.xlsx) et CSV.
(function () {
  const F = window.Formulas;
  const $ = (id) => document.getElementById(id);
  const FORMAT = 'ednid-sheets';
  const DRAFT = 'sheets-brouillon.json';
  const RECENT = 'sheets-recent.json';
  const DEFAULT_ROWS = 200, DEFAULT_COLS = 26;
  const MAX_ROWS = 10000, MAX_COLS = 702;
  const DEFAULT_W = 100, DEFAULT_H = 24, MIN_W = 24, MIN_H = 16;
  const UNDO_LIMIT = 100;
  const MAX_CELLS = 400000; // lignes × colonnes affichées au plus (au-delà, la page deviendrait lente)

  // ------------------------------------------------------------ classeur
  const newSheetData = (name) => ({ name, cells: {}, colW: {}, rowH: {}, rows: DEFAULT_ROWS, cols: DEFAULT_COLS, filter: null, freeze: false, freezeCol: false });
  const wb = { title: '', sheets: [newSheetData('Feuil1')], active: 0 };
  const sheet = () => wb.sheets[wb.active];

  const state = {
    active: { col: 0, row: 0 },
    anchor: null,       // début de sélection (Maj / glisser)
    editing: null,      // { input, where: 'cell'|'bar', pick: {start, end} }
    dirty: false,
    path: null,
    values: new Map(),  // valeurs calculées, clé « feuille!A1 » (nom de feuille en minuscules)
    undo: [],
    redo: [],
    clip: null,         // copie interne (formules, mise en forme)
    zoom: 1,
  };

  // ------------------------------------------------------------ utilitaires
  let toastTimer = null;
  function toast(msg, kind) {
    let el = document.querySelector('.toast');
    if (!el) { el = document.createElement('div'); el.className = 'toast'; document.body.appendChild(el); }
    el.className = 'toast' + (kind === 'error' ? ' error' : '');
    el.textContent = msg;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.remove(), 3800);
  }
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const addr = (c, r) => F.addressOf(c, r);
  const keyOf = (name, a) => String(name).toLowerCase() + '!' + a;
  const cellOf = (a, sh = sheet()) => sh.cells[a] || null;
  const rawOf = (a, sh = sheet()) => (sh.cells[a] ? sh.cells[a].raw : '');
  const findSheet = (name) => wb.sheets.find((s) => s.name.toLowerCase() === String(name).toLowerCase()) || null;
  const valueAt = (c, r, sh = sheet()) => { const v = state.values.get(keyOf(sh.name, addr(c, r))); return v === undefined ? '' : v; };
  const isEmptyCell = (cell) => !cell || (cell.raw === '' && !hasStyle(cell));
  const STYLE_KEYS = ['b', 'i', 'u', 's', 'color', 'bg', 'align', 'fmt', 'dec', 'fs', 'bd', 'wrap'];
  const hasStyle = (cell) => STYLE_KEYS.some((k) => cell[k] !== undefined && cell[k] !== null && cell[k] !== false && cell[k] !== '');

  function setDirty(v) {
    state.dirty = v;
    $('saveState').textContent = v ? 'Modifié' : '';
  }

  function selectionRect() {
    const a = state.anchor || state.active;
    const b = state.active;
    return {
      c1: Math.min(a.col, b.col), c2: Math.max(a.col, b.col),
      r1: Math.min(a.row, b.row), r2: Math.max(a.row, b.row),
    };
  }
  const isMulti = (s) => s.c1 !== s.c2 || s.r1 !== s.r2;
  const rangeAddr = (s) => (isMulti(s) ? `${addr(s.c1, s.r1)}:${addr(s.c2, s.r2)}` : addr(s.c1, s.r1));
  const fullRows = (s) => s.c1 === 0 && s.c2 === sheet().cols - 1;
  const fullCols = (s) => s.r1 === 0 && s.r2 === sheet().rows - 1;
  function forEachInRect(s, fn) { for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) fn(c, r, addr(c, r)); }

  // Format affiché d'une cellule (format choisi, sinon suggéré par la formule)
  function display(v, cell) {
    if (cell && cell.fmt === 'text') return cell.raw;
    const fmt = cell ? cell.fmt || (String(cell.raw).startsWith('=') ? F.formulaHint(cell.raw) : null) : null;
    return F.formatValue(v, fmt, cell ? cell.dec : undefined);
  }
  const displayAt = (c, r, sh = sheet()) => display(valueAt(c, r, sh), cellOf(addr(c, r), sh));

  // ------------------------------------------------------------ annuler / rétablir
  const snapshot = () => JSON.stringify({ sheets: wb.sheets, active: wb.active, sel: { a: state.active, b: state.anchor } });
  function pushUndo() {
    state.undo.push(snapshot());
    if (state.undo.length > UNDO_LIMIT) state.undo.shift();
    state.redo = [];
    updateUndoButtons();
  }
  function restore(snap) {
    const d = JSON.parse(snap);
    wb.sheets = d.sheets;
    wb.active = Math.min(d.active, wb.sheets.length - 1);
    state.active = d.sel.a; state.anchor = d.sel.b;
    buildGrid();
    renderTabs();
    setDirty(true);
    render();
    scheduleDraft();
  }
  function undo() {
    if (state.editing) return;
    if (!state.undo.length) return toast('Rien à annuler.');
    state.redo.push(snapshot());
    restore(state.undo.pop());
    updateUndoButtons();
  }
  function redo() {
    if (state.editing) return;
    if (!state.redo.length) return toast('Rien à rétablir.');
    state.undo.push(snapshot());
    restore(state.redo.pop());
    updateUndoButtons();
  }
  function updateUndoButtons() {
    $('btnUndo').disabled = !state.undo.length;
    $('btnRedo').disabled = !state.redo.length;
  }
  // Toute modification passe par ici : annulable, marque le classeur modifié, recalcule
  function mutate(fn, { rebuild = false, keepClip = false } = {}) {
    if (state.editing) commitEdit(true);
    pushUndo();
    if (!keepClip && state.clip && !state.clip.cut) state.clip = null; // comme Excel : modifier annule le mode copie
    fn();
    setDirty(true);
    if (rebuild) buildGrid();
    render();
    scheduleDraft();
  }

  // ------------------------------------------------------------ calcul
  const env = (sh, a) => ({
    sheet: sh.name,
    here: F.parseAddress(a),
    hasSheet: (n) => !!findSheet(n),
    maxRow: (n) => { const s = findSheet(n); return s ? usedSize(s).rows : 0; },
  });
  function getRaw(a, name) {
    const sh = findSheet(name);
    if (!sh) return undefined;
    const cell = sh.cells[a];
    if (!cell) return undefined;
    return cell.fmt === 'text' && cell.raw !== '' ? "'" + cell.raw : cell.raw;
  }
  function recalc() {
    const memo = new Map();
    state.values = memo;
    for (const sh of wb.sheets) {
      for (const a of Object.keys(sh.cells)) {
        const k = keyOf(sh.name, a);
        if (memo.has(k)) continue;
        memo.set(k, F.evaluateRaw(getRaw(a, sh.name), getRaw, memo, new Set([k]), env(sh, a)));
      }
    }
  }
  // Taille utile d'une feuille (dernière ligne / colonne non vide)
  function usedSize(sh) {
    let rows = 0, cols = 0;
    for (const [a, cell] of Object.entries(sh.cells)) {
      if (cell.raw === '') continue;
      const p = F.parseAddress(a);
      if (p) { rows = Math.max(rows, p.row + 1); cols = Math.max(cols, p.col + 1); }
    }
    return { rows, cols };
  }

  // ------------------------------------------------------------ grille
  const grid = $('grid');
  const wrap = $('gridWrap');
  let tdIndex = [];       // tdIndex[r][c] -> <td>
  let trIndex = [];
  const colW = (c) => sheet().colW[c] || DEFAULT_W;
  const rowH = (r) => sheet().rowH[r] || DEFAULT_H;

  function buildGrid() {
    const sh = sheet();
    const colgroup = document.createElement('colgroup');
    const c0 = document.createElement('col');
    c0.style.width = '46px';
    colgroup.appendChild(c0);
    for (let c = 0; c < sh.cols; c++) {
      const col = document.createElement('col');
      col.style.width = colW(c) + 'px';
      colgroup.appendChild(col);
    }
    const thead = document.createElement('thead');
    const hr = document.createElement('tr');
    const corner = document.createElement('th');
    corner.className = 'corner';
    corner.title = 'Tout sélectionner (Ctrl+A)';
    hr.appendChild(corner);
    for (let c = 0; c < sh.cols; c++) {
      const th = document.createElement('th');
      th.className = 'colh';
      th.dataset.col = c;
      th.textContent = F.indexToCol(c);
      const grip = document.createElement('span');
      grip.className = 'col-grip';
      grip.title = 'Glisser pour élargir ; double-clic pour ajuster';
      th.appendChild(grip);
      hr.appendChild(th);
    }
    thead.appendChild(hr);
    const tbody = document.createElement('tbody');
    tdIndex = [];
    trIndex = [];
    for (let r = 0; r < sh.rows; r++) {
      const tr = document.createElement('tr');
      if (sh.rowH[r]) tr.style.height = sh.rowH[r] + 'px';
      const rh = document.createElement('th');
      rh.className = 'rowh';
      rh.dataset.row = r;
      rh.textContent = r + 1;
      const grip = document.createElement('span');
      grip.className = 'row-grip';
      rh.appendChild(grip);
      tr.appendChild(rh);
      const row = [];
      for (let c = 0; c < sh.cols; c++) {
        const td = document.createElement('td');
        td.dataset.c = c;
        td.dataset.r = r;
        tr.appendChild(td);
        row.push(td);
      }
      tbody.appendChild(tr);
      tdIndex.push(row);
      trIndex.push(tr);
    }
    grid.replaceChildren(colgroup, thead, tbody);
    colHeads = [...hr.querySelectorAll('th.colh')];
    lastSel = []; lastHeads = []; filteredHeads = []; copyMarked = []; refMarks = [];
    grid.classList.toggle('freeze-row', !!sh.freeze);
    grid.classList.toggle('freeze-col', !!sh.freezeCol);
    state.active.col = Math.min(state.active.col, sh.cols - 1);
    state.active.row = Math.min(state.active.row, sh.rows - 1);
    if (state.anchor) { state.anchor.col = Math.min(state.anchor.col, sh.cols - 1); state.anchor.row = Math.min(state.anchor.row, sh.rows - 1); }
  }
  const cellEl = (c, r) => (tdIndex[r] ? tdIndex[r][c] : null);

  // Agrandit la feuille quand on approche du bord (comme une grille infinie)
  function ensureSize(rows, cols) {
    const sh = sheet();
    const nc = Math.min(MAX_COLS, Math.max(sh.cols, cols));
    const nr = Math.min(MAX_ROWS, Math.floor(MAX_CELLS / nc), Math.max(sh.rows, rows));
    if (nr <= sh.rows && nc === sh.cols) return false;
    sh.rows = Math.max(sh.rows, nr); sh.cols = nc;
    buildGrid();
    return true;
  }

  const FS_BASE = 13 / 11; // taille 11 = 13 px
  function contrastText(hex) {
    const n = parseInt(hex.slice(1), 16);
    const l = (0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255;
    return l > 0.55 ? '#111111' : '#ffffff';
  }
  function paintCell(td, c, r, sh, filterHead) {
    const a = addr(c, r);
    const cell = sh.cells[a];
    const v = state.values.get(keyOf(sh.name, a));
    const text = cell ? display(v === undefined ? '' : v, cell) : '';
    const isNum = typeof v === 'number' && !(cell && cell.fmt === 'text');
    const err = v instanceof F.CellError;
    const align = (cell && cell.align) || (isNum ? 'right' : typeof v === 'boolean' || err ? 'center' : '');
    const sig = cell ? [text, align, cell.b, cell.i, cell.u, cell.s, cell.color, cell.bg, cell.fs, cell.bd, cell.wrap, err, filterHead].join('|') : '|' + filterHead;
    if (td._sig === sig) return;
    td._sig = sig;
    td.textContent = text;
    if (filterHead) {
      const b = document.createElement('button');
      b.className = 'filter-btn' + (sh.filter && sh.filter.cols && sh.filter.cols[c] && sh.filter.cols[c].length ? ' on' : '');
      b.dataset.fc = c;
      b.title = 'Filtrer et trier cette colonne';
      b.textContent = '▾';
      td.appendChild(b);
    }
    const st = td.style;
    st.textAlign = align;
    st.fontWeight = cell && cell.b ? '700' : '';
    st.fontStyle = cell && cell.i ? 'italic' : '';
    st.textDecoration = cell ? [cell.u ? 'underline' : '', cell.s ? 'line-through' : ''].filter(Boolean).join(' ') : '';
    // Fond coloré sans couleur de texte : texte noir ou blanc selon la clarté du fond (lisible en thème sombre)
    st.color = cell && cell.color ? cell.color : cell && cell.bg ? contrastText(cell.bg) : '';
    st.backgroundColor = cell && cell.bg ? cell.bg : '';
    st.fontSize = cell && cell.fs ? Math.round(cell.fs * FS_BASE) + 'px' : '';
    td.classList.toggle('bd', !!(cell && cell.bd));
    td.classList.toggle('wrap', !!(cell && cell.wrap));
    td.classList.toggle('error', err);
    td.classList.toggle('has-bg', !!(cell && cell.bg));
    td.classList.toggle('fh', !!filterHead);
  }

  function hiddenRows(sh) {
    const hidden = new Set();
    const f = sh.filter;
    if (!f || !f.cols) return hidden;
    const active = Object.entries(f.cols).filter(([, ex]) => ex && ex.length);
    if (!active.length) return hidden;
    const sets = active.map(([c, ex]) => [+c, new Set(ex)]);
    for (let r = f.r1 + 1; r <= f.r2; r++) {
      if (sets.some(([c, ex]) => ex.has(displayAt(c, r, sh)))) hidden.add(r);
    }
    return hidden;
  }

  // Lignes visibles à l'écran (approximation par les hauteurs connues), avec une marge
  function visibleRows(hidden) {
    const top = wrap.scrollTop / state.zoom, bottom = top + wrap.clientHeight / state.zoom;
    let y = 0, first = -1, last = tdIndex.length - 1;
    for (let r = 0; r < tdIndex.length; r++) {
      if (hidden.has(r)) continue;
      y += rowH(r);
      if (first < 0 && y >= top) first = r;
      if (y > bottom) { last = r; break; }
    }
    return [Math.max(0, (first < 0 ? 0 : first) - 60), Math.min(tdIndex.length - 1, last + 60)];
  }
  let paintEpoch = 0;
  let paintCtx = null;
  function paintRows(r1, r2) {
    if (!paintCtx) return;
    const { sh, f, epoch } = paintCtx;
    for (let r = r1; r <= r2; r++) {
      const tr = trIndex[r];
      if (!tr || tr._epoch === epoch) continue;
      tr._epoch = epoch;
      const row = tdIndex[r];
      for (let c = 0; c < row.length; c++) {
        const td = row[c];
        if (state.editing && state.editing.td === td) continue; // cellule en cours de saisie
        paintCell(td, c, r, sh, !!(f && r === f.r1 && c >= f.c1 && c <= f.c2));
      }
    }
  }
  let scrollRaf = 0;
  wrap.addEventListener('scroll', () => {
    if (scrollRaf) return;
    scrollRaf = requestAnimationFrame(() => {
      scrollRaf = 0;
      if (!paintCtx) return;
      const [a, b] = visibleRows(paintCtx.hidden);
      paintRows(a, b);
    });
  });

  function render() {
    recalc();
    const sh = sheet();
    const hidden = hiddenRows(sh);
    const f = sh.filter;
    for (let r = 0; r < trIndex.length; r++) {
      const tr = trIndex[r];
      const hide = hidden.has(r);
      if (tr._hidden !== hide) { tr._hidden = hide; tr.style.display = hide ? 'none' : ''; }
    }
    paintCtx = { sh, f, hidden, epoch: ++paintEpoch };
    const [a, b] = visibleRows(hidden);
    paintRows(a, b);
    // Lignes filtrées : numéro en bleu comme dans Excel
    for (const th of filteredHeads) th.classList.remove('filtered');
    filteredHeads = [];
    if (hidden.size && f) for (let r = f.r1 + 1; r <= f.r2; r++) if (!hidden.has(r) && trIndex[r]) { trIndex[r].firstChild.classList.add('filtered'); filteredHeads.push(trIndex[r].firstChild); }
    updateSelectionView();
    updateFormulaBar();
    updateStatus();
    updateToolbarState();
  }

  let lastSel = [];
  let lastHeads = [];
  let filteredHeads = [];
  let colHeads = [];
  let fillHandle = null;
  function updateSelectionView(scroll = true) {
    for (const td of lastSel) td.classList.remove('sel', 'active', 'sel-t', 'sel-b', 'sel-l', 'sel-r');
    lastSel = [];
    for (const th of lastHeads) th.classList.remove('hl');
    lastHeads = [];
    const s = selectionRect();
    const multi = isMulti(s);
    const r2 = Math.min(s.r2, tdIndex.length - 1);
    const huge = (r2 - s.r1 + 1) * (s.c2 - s.c1 + 1) > 60000;
    for (let r = s.r1; r <= r2; r++) {
      for (let c = s.c1; c <= s.c2; c++) {
        if (huge && r !== s.r1 && r !== s.r2 && c !== s.c1 && c !== s.c2) continue;
        const td = cellEl(c, r);
        if (!td) continue;
        if (multi && !huge) td.classList.add('sel');
        if (r === s.r1) td.classList.add('sel-t');
        if (r === s.r2) td.classList.add('sel-b');
        if (c === s.c1) td.classList.add('sel-l');
        if (c === s.c2) td.classList.add('sel-r');
        lastSel.push(td);
      }
    }
    const act = cellEl(state.active.col, state.active.row);
    if (act) { act.classList.add('active'); lastSel.push(act); }
    // En-têtes de la sélection
    for (let c = s.c1; c <= s.c2; c++) if (colHeads[c]) { colHeads[c].classList.add('hl'); lastHeads.push(colHeads[c]); }
    for (let r = s.r1; r <= Math.min(r2, s.r1 + 3000); r++) if (trIndex[r]) { trIndex[r].firstChild.classList.add('hl'); lastHeads.push(trIndex[r].firstChild); }
    // Poignée de recopie dans le coin bas-droit
    if (!fillHandle) { fillHandle = document.createElement('span'); fillHandle.className = 'fill-handle'; fillHandle.title = 'Glisser pour recopier (série automatique)'; }
    const corner = cellEl(s.c2, r2);
    if (corner && !state.editing) corner.appendChild(fillHandle); else fillHandle.remove();
    $('nameBox').value = multi ? rangeAddr(s) : addr(state.active.col, state.active.row);
    if (scroll) scrollIntoViewIfNeeded(act);
    updateCopyMarks();
  }

  function scrollIntoViewIfNeeded(el) {
    if (!el) return;
    const r = el.getBoundingClientRect();
    const w = wrap.getBoundingClientRect();
    const topBar = 26 * state.zoom + (sheet().freeze ? DEFAULT_H * state.zoom : 0);
    const leftBar = 46 * state.zoom + (sheet().freezeCol ? colW(0) * state.zoom : 0);
    if (r.bottom > w.bottom - 14) wrap.scrollTop += r.bottom - w.bottom + 18;
    if (r.top < w.top + topBar) wrap.scrollTop -= w.top + topBar - r.top + 2;
    if (r.right > w.right - 14) wrap.scrollLeft += r.right - w.right + 18;
    if (r.left < w.left + leftBar) wrap.scrollLeft -= w.left + leftBar - r.left + 2;
  }

  function updateStatus() {
    const s = selectionRect();
    let count = 0, nums = 0, sum = 0, min = Infinity, max = -Infinity;
    const r2 = Math.min(s.r2, sheet().rows - 1);
    for (let r = s.r1; r <= r2; r++) for (let c = s.c1; c <= s.c2; c++) {
      const v = valueAt(c, r);
      if (v !== '') count++;
      if (typeof v === 'number') { nums++; sum += v; if (v < min) min = v; if (v > max) max = v; }
    }
    const multi = isMulti(s);
    const fmt = (n) => F.formatValue(n);
    if (multi && nums) {
      $('stats').textContent = `Somme ${fmt(sum)} · Moyenne ${fmt(sum / nums)} · Min ${fmt(min)} · Max ${fmt(max)} · Nb ${count}`;
    } else {
      $('stats').textContent = multi && count ? `Nb (non vides) ${count}` : '';
    }
    $('rangeInfo').textContent = multi ? `${s.r2 - s.r1 + 1} L × ${s.c2 - s.c1 + 1} C` : '';
  }

  function updateFormulaBar() {
    if (state.editing) return;
    const cell = cellOf(addr(state.active.col, state.active.row));
    $('formulaInput').value = cell ? cell.raw : '';
  }

  function updateToolbarState() {
    const cell = cellOf(addr(state.active.col, state.active.row)) || {};
    $('btnBold').classList.toggle('on', !!cell.b);
    $('btnItalic').classList.toggle('on', !!cell.i);
    $('btnUnderline').classList.toggle('on', !!cell.u);
    $('btnStrike').classList.toggle('on', !!cell.s);
    $('btnBorders').classList.toggle('on', !!cell.bd);
    $('btnWrap').classList.toggle('on', !!cell.wrap);
    $('btnAlignL').classList.toggle('on', cell.align === 'left');
    $('btnAlignC').classList.toggle('on', cell.align === 'center');
    $('btnAlignR').classList.toggle('on', cell.align === 'right');
    $('selFormat').value = cell.fmt || '';
    $('selFontSize').value = String(cell.fs || 11);
    $('btnFilter').classList.toggle('on', !!sheet().filter);
    $('btnFreeze').classList.toggle('on', !!(sheet().freeze || sheet().freezeCol));
  }

  // ------------------------------------------------------------ sélection
  function setActive(c, r, extend) {
    if (state.editing) commitEdit(true);
    const sh = sheet();
    c = Math.max(0, Math.min(MAX_COLS - 1, c));
    r = Math.max(0, Math.min(MAX_ROWS - 1, r));
    if (r >= sh.rows - 1 || c >= sh.cols - 1) ensureSize(r >= sh.rows - 1 ? r + 101 : 0, c >= sh.cols - 1 ? c + 11 : 0);
    if (extend) { if (!state.anchor) state.anchor = { ...state.active }; }
    else state.anchor = null;
    state.active = { col: c, row: r };
    updateSelectionView();
    updateFormulaBar();
    updateStatus();
    updateToolbarState();
  }
  // La cellule active reste en haut à gauche de la plage (comme Excel)
  function selectRect(s, scroll = true) {
    state.anchor = { col: s.c2, row: s.r2 };
    state.active = { col: s.c1, row: s.r1 };
    updateSelectionView(scroll);
    updateFormulaBar(); updateStatus(); updateToolbarState();
  }

  // Bloc de données autour d'une cellule (comme Ctrl+A ou le tri d'Excel)
  function currentRegion(c, r) {
    const sh = sheet();
    const filled = (cc, rr) => cc >= 0 && rr >= 0 && rawOf(addr(cc, rr)) !== '';
    let s = { c1: c, c2: c, r1: r, r2: r };
    let grown = true;
    while (grown) {
      grown = false;
      const tryGrow = (k, d) => {
        const n = { ...s };
        n[k] += d;
        if (n.c1 < 0 || n.r1 < 0 || n.c2 >= sh.cols || n.r2 >= sh.rows) return;
        let any = false;
        if (k === 'r1' || k === 'r2') { const rr = n[k]; for (let cc = n.c1 - 1; cc <= n.c2 + 1; cc++) if (filled(cc, rr)) any = true; }
        else { const cc = n[k]; for (let rr = n.r1 - 1; rr <= n.r2 + 1; rr++) if (filled(cc, rr)) any = true; }
        if (any) { s = n; grown = true; }
      };
      tryGrow('r1', -1); tryGrow('r2', 1); tryGrow('c1', -1); tryGrow('c2', 1);
    }
    return s;
  }

  // Ctrl+flèche : saute au bord du bloc de données
  function jump(c, r, dc, dr) {
    const sh = sheet();
    const filled = (cc, rr) => rawOf(addr(cc, rr)) !== '';
    const inside = (cc, rr) => cc >= 0 && rr >= 0 && cc < sh.cols && rr < sh.rows;
    let cc = c, rr = r;
    if (!inside(cc + dc, rr + dr)) return { c: cc, r: rr };
    if (filled(cc, rr) && filled(cc + dc, rr + dr)) {
      while (inside(cc + dc, rr + dr) && filled(cc + dc, rr + dr)) { cc += dc; rr += dr; }
    } else {
      cc += dc; rr += dr;
      while (inside(cc, rr) && !filled(cc, rr) && inside(cc + dc, rr + dr)) { cc += dc; rr += dr; }
    }
    return { c: cc, r: rr };
  }

  // ------------------------------------------------------------ saisie
  // Écrit le contenu tapé ; le format est deviné à la première saisie (12 % -> pourcentage, 25/12/2026 -> date)
  function writeCellRaw(c, r, raw, sh = sheet()) {
    const a = addr(c, r);
    const text = String(raw ?? '');
    const old = sh.cells[a] || {};
    const cell = { ...old, raw: text };
    if (text === '') { if (!hasStyle(cell)) delete sh.cells[a]; else sh.cells[a] = cell; return; }
    if (!old.fmt && !text.startsWith('=')) {
      const p = F.parseInput(text);
      if (p.fmt) cell.fmt = p.fmt;
      // Ce qui est tapé « 12 % » ou « 12,5 € » est gardé sous forme de nombre (comme Excel)
      if (p.fmt === 'percent' || p.fmt === 'currency') cell.raw = F.formatNumber(p.v).replace('.', ',');
    } else if (!old.fmt) {
      const hint = F.formulaHint(text);
      if (hint) cell.fmt = hint;
    }
    if (old.fmt === 'percent' && !text.startsWith('=') && /%\s*$/.test(text)) {
      const p = F.parseInput(text);
      if (typeof p.v === 'number') cell.raw = F.formatNumber(p.v).replace('.', ',');
    }
    sh.cells[a] = cell;
  }
  function writeCell(c, r, raw) {
    mutate(() => writeCellRaw(c, r, raw));
  }

  const PICK_AFTER = /[=+\-*/^&(;,:<>%]\s*$/;
  function startEdit(initial, where = 'cell') {
    if (state.editing) return;
    const c = state.active.col, r = state.active.row;
    const td = cellEl(c, r);
    if (!td) return;
    const cell = cellOf(addr(c, r));
    let input;
    if (where === 'bar') {
      input = $('formulaInput');
    } else {
      input = document.createElement('input');
      input.className = 'cell-editor';
      input.spellcheck = false;
      input.autocomplete = 'off';
      const st = td.style;
      input.style.cssText = `text-align:${st.textAlign || 'left'};font-weight:${st.fontWeight};font-style:${st.fontStyle};font-size:${st.fontSize};color:${st.color}`;
      td.textContent = '';
      td._sig = null;
      td.appendChild(input);
      td.classList.add('editing');
      if (fillHandle) fillHandle.remove();
    }
    let value = initial !== undefined ? initial : cell ? cell.raw : '';
    // Pourcentage existant : on édite « 12 % » plutôt que 0,12
    if (initial === undefined && cell && cell.fmt === 'percent' && !String(cell.raw).startsWith('=') && cell.raw !== '') {
      const n = F.toNumber(cell.raw);
      if (typeof n === 'number') value = F.formatNumber(n * 100).replace('.', ',') + ' %';
    }
    input.value = value;
    state.editing = { input, where, td, c, r, pick: null, original: cell ? cell.raw : '' };
    input.focus();
    if (where === 'cell') {
      if (initial === undefined) input.setSelectionRange(input.value.length, input.value.length);
      else input.setSelectionRange(input.value.length, input.value.length);
    }
    // Annuler / rétablir pendant la saisie (Ctrl+Z dans la cellule) : historique propre à cette saisie.
    // L'annulation native n'enlevait qu'une lettre, car la barre de formule est recopiée à chaque frappe.
    const ed = state.editing;
    ed.hist = window.EdnidHistorique.create({
      read: () => ({ v: input.value, sel: [input.selectionStart, input.selectionEnd] }),
      getSel: () => [input.selectionStart, input.selectionEnd],
      write: (st, sel) => {
        input.value = st.v;
        try { input.setSelectionRange(...(sel || st.sel)); } catch { /* */ }
        ed.pick = null;
        syncEditors();
      },
      same: (a, b) => a.v === b.v,
    });
    ed.hist.reset();
    syncEditors();
  }
  // kind : type d'étape pour l'historique de saisie (voir historique.js)
  function syncEditors(kind = 'autre', breakAfter = false) {
    const ed = state.editing;
    if (!ed) return;
    if (ed.hist) ed.hist.record(kind, { breakAfter });
    if (ed.where === 'cell') $('formulaInput').value = ed.input.value;
    showAutocomplete(ed.input);
    highlightFormulaRefs(ed.input.value);
  }
  function commitEdit(save, dr = 0, dc = 0) {
    const ed = state.editing;
    if (!ed) return;
    state.editing = null;
    hideAutocomplete();
    highlightFormulaRefs('');
    let value = ed.input.value;
    if (ed.where === 'cell') { ed.input.remove(); ed.td.classList.remove('editing'); ed.td._sig = null; }
    // Parenthèses oubliées en fin de formule : on les ferme comme Excel
    if (value.startsWith('=')) {
      let depth = 0, inStr = false;
      for (const ch of value) { if (ch === '"') inStr = !inStr; else if (!inStr && ch === '(') depth++; else if (!inStr && ch === ')') depth--; }
      if (depth > 0 && !inStr) value += ')'.repeat(depth);
    }
    if (save && value !== ed.original) {
      pushUndo();
      if (state.clip && !state.clip.cut) state.clip = null;
      writeCellRaw(ed.c, ed.r, value);
      setDirty(true);
      scheduleDraft();
    }
    if (dr || dc) {
      state.anchor = null;
      const sh = sheet();
      let nr = Math.max(0, ed.r + dr), nc = Math.max(0, ed.c + dc);
      if (nr >= sh.rows - 1 || nc >= sh.cols - 1) ensureSize(nr + 101, nc + 11);
      const hidden = hiddenRows(sh);
      while (dr && hidden.has(nr) && nr > 0 && nr < sh.rows - 1) nr += Math.sign(dr);
      state.active = { col: nc, row: nr };
    }
    render();
    grid.focus({ preventScroll: true });
  }

  // Formule en cours : les références sont encadrées de couleur dans la grille
  const REF_COLORS = ['#4e8cff', '#e5484d', '#8f6bff', '#21a366', '#e08a00', '#d6409f'];
  let refMarks = [];
  function highlightFormulaRefs(text) {
    for (const td of refMarks) { td.style.removeProperty('--ref'); td.classList.remove('ref-mark'); }
    refMarks = [];
    if (!text || !text.startsWith('=')) return;
    let toks;
    try { toks = F.tokenize(text.slice(1)); } catch { return; }
    let k = 0;
    for (const t of toks) {
      if (t.t !== 'ref' || (t.sheet && t.sheet.toLowerCase() !== sheet().name.toLowerCase())) continue;
      const [a, b] = t.v.split(':');
      const p = F.parseAddress(a), q = b ? F.parseAddress(b) : p;
      if (!p || !q) continue;
      const color = REF_COLORS[k++ % REF_COLORS.length];
      const r2 = Math.min(Math.max(p.row, q.row), tdIndex.length - 1);
      for (let r = Math.min(p.row, q.row); r <= r2; r++) for (let c = Math.min(p.col, q.col); c <= Math.max(p.col, q.col); c++) {
        const td = cellEl(c, r);
        if (td) { td.style.setProperty('--ref', color); td.classList.add('ref-mark'); refMarks.push(td); }
      }
    }
  }

  // Pendant la saisie d'une formule, un clic sur une cellule insère sa référence
  function canPickRef() {
    const ed = state.editing;
    if (!ed) return false;
    const v = ed.input.value;
    if (!v.startsWith('=')) return false;
    if (ed.pick) return true;
    const pos = ed.input.selectionStart ?? v.length;
    return PICK_AFTER.test(v.slice(0, pos));
  }
  function pickRef(c1, r1, c2, r2) {
    const ed = state.editing;
    const input = ed.input;
    const text = c1 === c2 && r1 === r2 ? addr(c1, r1) : `${addr(Math.min(c1, c2), Math.min(r1, r2))}:${addr(Math.max(c1, c2), Math.max(r1, r2))}`;
    if (!ed.pick) { const pos = input.selectionStart ?? input.value.length; ed.pick = { start: pos, end: pos }; }
    const v = input.value;
    input.value = v.slice(0, ed.pick.start) + text + v.slice(ed.pick.end);
    ed.pick.end = ed.pick.start + text.length;
    input.focus();
    input.setSelectionRange(ed.pick.end, ed.pick.end);
    syncEditors();
  }

  // F4 : bascule $A$1 -> A$1 -> $A1 -> A1 sur la référence sous le curseur
  function toggleAbsolute(input) {
    const v = input.value;
    const pos = input.selectionStart;
    const re = /\$?[A-Za-z]{1,2}\$?\d{1,5}/g;
    let m;
    while ((m = re.exec(v))) {
      if (pos >= m.index && pos <= m.index + m[0].length) {
        const mm = /^(\$?)([A-Za-z]{1,2})(\$?)(\d+)$/.exec(m[0]);
        const state4 = (mm[1] ? 2 : 0) + (mm[3] ? 1 : 0); // 0 A1, 1 A$1, 2 $A1, 3 $A$1
        const next = { 0: [1, 1], 3: [0, 1], 1: [1, 0], 2: [0, 0] }[state4];
        const rep = (next[0] ? '$' : '') + mm[2] + (next[1] ? '$' : '') + mm[4];
        input.value = v.slice(0, m.index) + rep + v.slice(m.index + m[0].length);
        input.setSelectionRange(m.index + rep.length, m.index + rep.length);
        syncEditors();
        return;
      }
    }
  }

  // ------------------------------------------------------------ saisie semi-automatique des fonctions
  const ac = $('autocomplete');
  let acItems = [], acIndex = 0, acInput = null;
  function currentWord(input) {
    const pos = input.selectionStart ?? input.value.length;
    const before = input.value.slice(0, pos);
    const m = /([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)$/.exec(before);
    if (!m || !input.value.startsWith('=')) return null;
    const prev = before.slice(0, before.length - m[1].length);
    if (/[A-Za-z0-9$!'"]$/.test(prev)) return null;
    return { word: m[1], start: pos - m[1].length, end: pos };
  }
  // Fonction dont on est en train de taper les arguments (pour l'aide de syntaxe)
  function currentCall(input) {
    const pos = input.selectionStart ?? input.value.length;
    const before = input.value.slice(0, pos);
    let depth = 0, inStr = false;
    for (let i = before.length - 1; i >= 0; i--) {
      const ch = before[i];
      if (ch === '"') inStr = !inStr;
      if (inStr) continue;
      if (ch === ')') depth++;
      else if (ch === '(') {
        if (depth === 0) { const m = /([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)$/.exec(before.slice(0, i)); return m ? m[1].toUpperCase() : null; }
        depth--;
      }
    }
    return null;
  }
  function showAutocomplete(input) {
    acInput = input;
    const w = currentWord(input);
    acItems = [];
    if (w && w.word.length >= 1) {
      const up = w.word.toUpperCase();
      acItems = F.FUNCTION_LIST.filter((f) => f[1].startsWith(up) || (f[0].startsWith(up) && up.length >= 2)).slice(0, 8);
      if (acItems.length === 1 && acItems[0][1] === up) acItems = [];
    }
    let html = '';
    if (acItems.length) {
      acIndex = Math.min(acIndex, acItems.length - 1);
      html = acItems.map((f, i) => `<div class="ac-item${i === acIndex ? ' on' : ''}" data-i="${i}"><b>${esc(f[1])}</b><span>${esc(f[4])}</span></div>`).join('') + '<div class="ac-help">Tab ou Entrée pour insérer</div>';
    } else {
      const call = currentCall(input);
      const en = call && (F.FR_TO_EN[call] || call);
      const f = en && F.FUNCTION_LIST.find((x) => x[0] === en);
      if (f) html = `<div class="ac-sig"><b>${esc(f[3])}</b><span>${esc(f[4])}</span></div>`;
    }
    if (!html) return hideAutocomplete();
    ac.innerHTML = html;
    ac.hidden = false;
    const r = input.getBoundingClientRect();
    ac.style.left = Math.min(r.left, window.innerWidth - 380) + 'px';
    ac.style.top = r.bottom + 2 + 'px';
  }
  function hideAutocomplete() { ac.hidden = true; acItems = []; acIndex = 0; }
  function acceptAutocomplete() {
    if (!acItems.length || !acInput) return false;
    const f = acItems[acIndex];
    const w = currentWord(acInput);
    if (!w) return false;
    const v = acInput.value;
    const ins = f[1] + '(';
    acInput.value = v.slice(0, w.start) + ins + v.slice(w.end);
    acInput.setSelectionRange(w.start + ins.length, w.start + ins.length);
    acIndex = 0;
    syncEditors();
    return true;
  }
  ac.addEventListener('mousedown', (e) => {
    e.preventDefault();
    const it = e.target.closest('.ac-item');
    if (it) { acIndex = +it.dataset.i; acceptAutocomplete(); }
  });

  // Touches dans l'éditeur (cellule ou barre de formule)
  function editorKeydown(e) {
    const ed = state.editing;
    if (!ed || e.target !== ed.input) return;
    const histKey = window.EdnidHistorique.shortcut(e);
    if (histKey) {
      e.preventDefault();
      if (ed.hist) ed.hist[histKey]();
      return;
    }
    if (!ac.hidden && acItems.length) {
      if (e.key === 'ArrowDown') { e.preventDefault(); acIndex = (acIndex + 1) % acItems.length; showAutocomplete(ed.input); return; }
      if (e.key === 'ArrowUp') { e.preventDefault(); acIndex = (acIndex - 1 + acItems.length) % acItems.length; showAutocomplete(ed.input); return; }
      if (e.key === 'Tab' || e.key === 'Enter') { e.preventDefault(); acceptAutocomplete(); return; }
      if (e.key === 'Escape') { e.preventDefault(); hideAutocomplete(); return; }
    }
    if (e.key === 'Enter') { e.preventDefault(); commitEdit(true, e.shiftKey ? -1 : 1, 0); }
    else if (e.key === 'Tab') { e.preventDefault(); commitEdit(true, 0, e.shiftKey ? -1 : 1); }
    else if (e.key === 'Escape') { e.preventDefault(); commitEdit(false); }
    else if (e.key === 'F4') { e.preventDefault(); toggleAbsolute(ed.input); }
    else if (ed.where === 'cell' && !ed.input.value.startsWith('=') && !e.shiftKey && ['ArrowUp', 'ArrowDown'].includes(e.key)) {
      e.preventDefault(); commitEdit(true, e.key === 'ArrowUp' ? -1 : 1, 0);
    } else if (ed.where === 'cell' && !ed.input.value.startsWith('=') && !e.shiftKey && ed.typed && ['ArrowLeft', 'ArrowRight'].includes(e.key)) {
      e.preventDefault(); commitEdit(true, 0, e.key === 'ArrowLeft' ? -1 : 1);
    } else if (['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(e.key)) {
      ed.pick = null;
    }
  }
  document.addEventListener('keydown', editorKeydown, true);
  document.addEventListener('input', (e) => {
    const ed = state.editing;
    if (ed && e.target === ed.input) {
      ed.pick = null;
      const typed = (e.inputType === 'insertText' || e.inputType === 'insertCompositionText') && e.data;
      syncEditors(typed ? 'frappe' : e.inputType && e.inputType.startsWith('delete') ? 'effacement' : 'autre', !!(typed && /\s$/.test(e.data)));
    }
  }, true);
  document.addEventListener('beforeinput', (e) => {
    const ed = state.editing;
    if (!ed || e.target !== ed.input || !ed.hist) return;
    if (e.inputType === 'historyUndo' || e.inputType === 'historyRedo') {
      e.preventDefault();
      if (e.inputType === 'historyUndo') ed.hist.undo(); else ed.hist.redo();
    } else {
      ed.hist.before();
    }
  }, true);
  document.addEventListener('click', (e) => {
    const ed = state.editing;
    if (ed && e.target === ed.input) { ed.pick = null; showAutocomplete(ed.input); }
  }, true);

  // ------------------------------------------------------------ mise en forme
  function applyStyle(fn) {
    const s = selectionRect();
    mutate(() => forEachInRect(clampRect(s), (c, r, a) => {
      const cell = { ...(sheet().cells[a] || { raw: '' }) };
      fn(cell);
      for (const k of STYLE_KEYS) if (cell[k] === undefined || cell[k] === null || cell[k] === false || cell[k] === '') delete cell[k];
      if (cell.raw === '' && !hasStyle(cell)) delete sheet().cells[a]; else sheet().cells[a] = cell;
    }));
  }
  // Une sélection de colonnes entières ne touche que les lignes utilisées (sinon des milliers de cellules vides)
  function clampRect(s) {
    const sh = sheet();
    if (fullCols(s) || fullRows(s)) {
      const u = usedSize(sh);
      return { c1: s.c1, c2: fullRows(s) ? Math.max(s.c1, Math.min(s.c2, Math.max(u.cols, 1) - 1)) : s.c2, r1: s.r1, r2: fullCols(s) ? Math.max(s.r1, Math.min(s.r2, Math.max(u.rows, 1) - 1)) : s.r2 };
    }
    return s;
  }
  const activeCell = () => cellOf(addr(state.active.col, state.active.row)) || {};
  const toggleFlag = (k) => { const on = !activeCell()[k]; applyStyle((c) => { c[k] = on; }); };
  const setAlign = (al) => { const on = activeCell().align !== al; applyStyle((c) => { c.align = on ? al : undefined; }); };
  function setFormat(fmt, dec) {
    applyStyle((c) => { c.fmt = fmt || undefined; c.dec = dec; if (fmt === 'text' && c.raw.startsWith("'")) c.raw = c.raw.slice(1); });
  }
  function changeDecimals(delta) {
    const cell = activeCell();
    const v = valueAt(state.active.col, state.active.row);
    let cur = cell.dec;
    if (cur === undefined || cur === null) {
      if (['number', 'currency'].includes(cell.fmt)) cur = 2;
      else if (cell.fmt === 'percent') cur = 0;
      else { const t = typeof v === 'number' ? F.formatNumber(v) : ''; cur = t.includes('.') ? t.split('.')[1].length : 0; }
    }
    const dec = Math.max(0, Math.min(10, cur + delta));
    applyStyle((c) => { c.dec = dec; });
  }

  // Palette de couleurs (texte / remplissage)
  const PALETTE = [
    '#000000', '#434343', '#666666', '#999999', '#b7b7b7', '#cccccc', '#d9d9d9', '#efefef', '#f3f3f3', '#ffffff',
    '#980000', '#e5484d', '#ff9900', '#ffd84d', '#21a366', '#00b8d9', '#4e8cff', '#3046c5', '#8f6bff', '#d6409f',
    '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3', '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc', '#e6f4ea',
    '#cc0000', '#e69138', '#f1c232', '#6aa84f', '#45818e', '#3c78d8', '#3d85c6', '#674ea7', '#a64d79', '#0b5394',
  ];
  let lastColor = '#e5484d', lastFill = '#ffd84d';
  function openPalette(anchor, kind) {
    const html = `<div class="palette">${PALETTE.map((c) => `<button class="sw" data-color="${c}" style="background:${c}" title="${c}"></button>`).join('')}</div>
      <div class="pal-actions"><button data-color="">${kind === 'fill' ? 'Aucun remplissage' : 'Automatique'}</button>
      <label class="pal-custom">Autre… <input type="color" value="${kind === 'fill' ? lastFill : lastColor}"></label></div>`;
    openPopover(anchor, html, (pop) => {
      const apply = (color) => {
        closePopover();
        if (kind === 'fill') { if (color) { lastFill = color; $('fillBar').style.background = color; } applyStyle((c) => { c.bg = color || undefined; }); }
        else { if (color) { lastColor = color; $('colorBar').style.background = color; } applyStyle((c) => { c.color = color || undefined; }); }
      };
      pop.addEventListener('click', (e) => { const b = e.target.closest('[data-color]'); if (b) apply(b.dataset.color); });
      pop.querySelector('input[type=color]').addEventListener('change', (e) => apply(e.target.value));
    });
  }

  // ------------------------------------------------------------ menus et popovers
  const menuEl = $('menu');
  function openMenu(x, y, items) {
    menuEl.innerHTML = items.map((it, i) => (it === '-' ? '<div class="sep-h"></div>'
      : `<button data-i="${i}" ${it.disabled ? 'disabled' : ''}><span>${esc(it.label)}</span>${it.key ? `<kbd>${esc(it.key)}</kbd>` : ''}</button>`)).join('');
    menuEl.hidden = false;
    const w = menuEl.offsetWidth, h = menuEl.offsetHeight;
    menuEl.style.left = Math.min(x, window.innerWidth - w - 6) + 'px';
    menuEl.style.top = Math.min(y, window.innerHeight - h - 6) + 'px';
    menuEl.onclick = (e) => {
      const b = e.target.closest('button[data-i]');
      if (!b) return;
      closeMenu();
      items[+b.dataset.i].run();
    };
  }
  function closeMenu() { menuEl.hidden = true; }
  function menuUnder(btn, items) { const r = btn.getBoundingClientRect(); openMenu(r.left, r.bottom + 2, items); }

  const pop = $('popover');
  function openPopover(anchor, html, init) {
    pop.innerHTML = html;
    pop.hidden = false;
    const r = anchor.getBoundingClientRect();
    pop.style.left = Math.max(4, Math.min(r.left, window.innerWidth - pop.offsetWidth - 6)) + 'px';
    pop.style.top = Math.min(r.bottom + 2, window.innerHeight - pop.offsetHeight - 6) + 'px';
    if (init) init(pop);
  }
  function closePopover() { pop.hidden = true; pop.innerHTML = ''; }
  document.addEventListener('mousedown', (e) => {
    if (!menuEl.hidden && !menuEl.contains(e.target)) closeMenu();
    if (!pop.hidden && !pop.contains(e.target) && !e.target.closest('.filter-btn')) closePopover();
  }, true);

  // Fenêtre de dialogue générique : renvoie une promesse
  function openDialog(html, init) {
    return new Promise((resolve) => {
      const box = $('dialogBox');
      box.innerHTML = html;
      $('dialog').hidden = false;
      const done = (v) => { $('dialog').hidden = true; box.innerHTML = ''; document.removeEventListener('keydown', onKey, true); resolve(v); grid.focus({ preventScroll: true }); };
      const onKey = (e) => { if (e.key === 'Escape') { e.preventDefault(); done(null); } };
      document.addEventListener('keydown', onKey, true);
      box.querySelectorAll('[data-cancel]').forEach((b) => b.addEventListener('click', () => done(null)));
      init(box, done);
    });
  }
  async function confirmBox(title, text, okLabel = 'Confirmer') {
    return openDialog(`<h2>${esc(title)}</h2><p>${esc(text)}</p><div class="modal-actions"><button data-cancel>Annuler</button><button class="primary" id="dlgOk">${esc(okLabel)}</button></div>`,
      (box, done) => { const ok = box.querySelector('#dlgOk'); ok.focus(); ok.addEventListener('click', () => done(true)); });
  }
  async function promptBox(title, label, value = '', okLabel = 'OK') {
    return openDialog(`<h2>${esc(title)}</h2><label class="field">${esc(label)}<input id="dlgInput" value="${esc(value)}" spellcheck="false"></label><div class="modal-actions"><button data-cancel>Annuler</button><button class="primary" id="dlgOk">${esc(okLabel)}</button></div>`,
      (box, done) => {
        const input = box.querySelector('#dlgInput');
        input.focus(); input.select();
        const ok = () => done(input.value);
        box.querySelector('#dlgOk').addEventListener('click', ok);
        input.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); ok(); } });
      });
  }

  // ------------------------------------------------------------ lignes et colonnes
  function moveKeys(obj, at, n, max) {
    const out = {};
    for (const [k, v] of Object.entries(obj || {})) {
      const i = +k;
      if (n > 0) out[i >= at ? i + n : i] = v;
      else if (i < at) out[i] = v;
      else if (i >= at - n) out[i + n] = v;
    }
    for (const k of Object.keys(out)) if (+k >= max) delete out[k];
    return out;
  }
  // axis 'row' | 'col' ; count > 0 insère avant « at », count < 0 supprime à partir de « at »
  function shiftSheet(axis, at, count) {
    const sh = sheet();
    const op = { sheet: sh.name, axis, at, count };
    // 1) Les formules de tout le classeur suivent
    for (const s of wb.sheets) for (const cell of Object.values(s.cells)) {
      if (String(cell.raw).startsWith('=')) cell.raw = F.adjustRefs(cell.raw, op, s.name);
    }
    // 2) Les cellules bougent
    const cells = {};
    for (const [a, cell] of Object.entries(sh.cells)) {
      const p = F.parseAddress(a);
      let { col, row } = p;
      const v = axis === 'row' ? row : col;
      if (count < 0 && v >= at && v < at - count) continue;
      if (v >= at) { if (axis === 'row') row += count; else col += count; }
      if (row >= MAX_ROWS || col >= MAX_COLS) continue;
      cells[addr(col, row)] = cell;
    }
    sh.cells = cells;
    if (axis === 'row') {
      sh.rowH = moveKeys(sh.rowH, at, count, MAX_ROWS);
      sh.rows = Math.max(1, Math.min(MAX_ROWS, sh.rows + count));
    } else {
      sh.colW = moveKeys(sh.colW, at, count, MAX_COLS);
      sh.cols = Math.max(1, Math.min(MAX_COLS, sh.cols + count));
    }
    // 3) Le filtre suit
    const f = sh.filter;
    if (f) {
      const k1 = axis === 'row' ? 'r1' : 'c1', k2 = axis === 'row' ? 'r2' : 'c2';
      const fix = (x) => (count > 0 ? (x >= at ? x + count : x) : x >= at - count ? x + count : x >= at ? at : x);
      if (count < 0 && f[k1] >= at && f[k1] < at - count) sh.filter = null;
      else {
        f[k1] = fix(f[k1]); f[k2] = Math.max(f[k1], fix(f[k2]) - (count < 0 && f[k2] >= at && f[k2] < at - count ? 1 : 0));
        if (axis === 'col') f.cols = moveKeys(f.cols, at, count, MAX_COLS);
      }
    }
  }
  function insertRows(above = true) {
    const s = selectionRect();
    const n = s.r2 - s.r1 + 1;
    const at = above ? s.r1 : s.r2 + 1;
    mutate(() => shiftSheet('row', at, n), { rebuild: true });
    selectRect({ c1: 0, c2: sheet().cols - 1, r1: at, r2: at + n - 1 }, false);
  }
  function insertCols(left = true) {
    const s = selectionRect();
    const n = s.c2 - s.c1 + 1;
    const at = left ? s.c1 : s.c2 + 1;
    mutate(() => shiftSheet('col', at, n), { rebuild: true });
    selectRect({ c1: at, c2: at + n - 1, r1: 0, r2: sheet().rows - 1 }, false);
  }
  function deleteRows() {
    const s = selectionRect();
    if (fullCols(s)) return toast('Sélectionne des lignes (pas toute la feuille).', 'error');
    const wasFull = fullRows(s);
    mutate(() => shiftSheet('row', s.r1, -(s.r2 - s.r1 + 1)), { rebuild: true });
    const r = Math.min(s.r1, sheet().rows - 1);
    if (wasFull) selectRect({ c1: 0, c2: sheet().cols - 1, r1: r, r2: r }, false); else setActive(s.c1, r, false);
  }
  function deleteCols() {
    const s = selectionRect();
    if (fullRows(s)) return toast('Sélectionne des colonnes (pas des lignes entières).', 'error');
    const wasFull = fullCols(s);
    mutate(() => shiftSheet('col', s.c1, -(s.c2 - s.c1 + 1)), { rebuild: true });
    const c = Math.min(s.c1, sheet().cols - 1);
    if (wasFull) selectRect({ c1: c, c2: c, r1: 0, r2: sheet().rows - 1 }, false); else setActive(c, s.r1, false);
  }

  // Redimensionnement à la souris (bord des en-têtes) et ajustement automatique (double-clic)
  let resizing = null;
  function autofitCol(c) {
    const sh = sheet();
    const meas = document.createElement('span');
    meas.className = 'measure';
    document.body.appendChild(meas);
    let w = 0;
    const rows = Math.min(sh.rows, usedSize(sh).rows);
    for (let r = 0; r < rows; r++) {
      const cell = sh.cells[addr(c, r)];
      if (!cell || cell.raw === '') continue;
      meas.style.fontWeight = cell.b ? '700' : '';
      meas.style.fontSize = cell.fs ? Math.round(cell.fs * FS_BASE) + 'px' : '';
      meas.textContent = display(valueAt(c, r), cell);
      w = Math.max(w, meas.offsetWidth);
    }
    meas.remove();
    return Math.max(40, Math.min(600, Math.ceil(w + 18)));
  }

  // ------------------------------------------------------------ copier / couper / coller
  function rectText(s) {
    const lines = [];
    for (let r = s.r1; r <= s.r2; r++) {
      const cols = [];
      for (let c = s.c1; c <= s.c2; c++) {
        const t = displayAt(c, r);
        cols.push(/[\t\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
      }
      lines.push(cols.join('\t'));
    }
    return lines.join('\r\n');
  }
  async function copySelection(cut) {
    const s = clampRect(selectionRect());
    const cells = [];
    for (let r = s.r1; r <= s.r2; r++) {
      const row = [];
      for (let c = s.c1; c <= s.c2; c++) { const cell = cellOf(addr(c, r)); row.push(cell ? { ...cell } : null); }
      cells.push(row);
    }
    const text = rectText(s);
    state.clip = { sheet: sheet().name, rect: s, cells, text, cut };
    try { await window.app.writeClipboard(text); } catch { /* */ }
    updateCopyMarks();
    toast(cut ? 'Coupé : colle où tu veux (Ctrl+V).' : 'Copié.');
  }
  let copyMarked = [];
  function updateCopyMarks() {
    for (const td of copyMarked) td.classList.remove('cm-t', 'cm-b', 'cm-l', 'cm-r');
    copyMarked = [];
    const cl = state.clip;
    if (!cl || cl.sheet !== sheet().name) return;
    const s = cl.rect;
    const mark = (c, r, k) => { const td = cellEl(c, r); if (td) { td.classList.add(k); copyMarked.push(td); } };
    for (let c = s.c1; c <= s.c2; c++) { mark(c, s.r1, 'cm-t'); mark(c, s.r2, 'cm-b'); }
    for (let r = s.r1; r <= Math.min(s.r2, s.r1 + 2000); r++) { mark(s.c1, r, 'cm-l'); mark(s.c2, r, 'cm-r'); }
  }
  function parseTsv(text) {
    const rows = [];
    let row = [], field = '', q = false;
    const t = text.replace(/\r\n?/g, '\n').replace(/\n$/, '');
    for (let i = 0; i < t.length; i++) {
      const ch = t[i];
      if (q) {
        if (ch === '"' && t[i + 1] === '"') { field += '"'; i++; }
        else if (ch === '"') q = false;
        else field += ch;
      } else if (ch === '"' && field === '') q = true;
      else if (ch === '\t') { row.push(field); field = ''; }
      else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
      else field += ch;
    }
    row.push(field); rows.push(row);
    return rows;
  }
  // Valeur calculée -> contenu brut équivalent (pour « Coller les valeurs »)
  function valueToRaw(v) {
    if (v instanceof F.CellError) return v.code;
    if (typeof v === 'number') return F.formatNumber(v).replace('.', ',');
    if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
    const s = String(v ?? '');
    return s !== '' && (s.startsWith('=') || typeof F.parseInput(s).v !== 'string') ? "'" + s : s;
  }
  async function paste(valuesOnly) {
    if (state.editing) return;
    let text = '';
    try { text = await window.app.readClipboard(); } catch { /* */ }
    const s = selectionRect();
    const cl = state.clip;
    const internal = cl && (text === cl.text || !text);
    if (!internal && !text) return toast('Le presse-papiers est vide.');
    mutate(() => {
      if (internal) {
        const h = cl.cells.length, w = cl.cells[0].length;
        // Sélection plus grande et multiple de la copie : on répète (comme Excel)
        const reps = (s.r2 - s.r1 + 1) % h === 0 && (s.c2 - s.c1 + 1) % w === 0 ? { y: (s.r2 - s.r1 + 1) / h, x: (s.c2 - s.c1 + 1) / w } : { y: 1, x: 1 };
        const src = findSheet(cl.sheet);
        const srcValues = cl.cells.map((row, dr) => row.map((_, dc) => (src ? valueAt(cl.rect.c1 + dc, cl.rect.r1 + dr, src) : '')));
        if (cl.cut && src) forEachInRect(cl.rect, (c, r, a) => { delete src.cells[a]; });
        for (let ry = 0; ry < reps.y; ry++) for (let rx = 0; rx < reps.x; rx++) {
          cl.cells.forEach((row, dr) => row.forEach((cell, dc) => {
            const c = s.c1 + rx * w + dc, r = s.r1 + ry * h + dr;
            if (c >= MAX_COLS || r >= MAX_ROWS) return;
            ensureSizeQuiet(r + 1, c + 1);
            const a = addr(c, r);
            if (valuesOnly) {
              const raw = valueToRaw(srcValues[dr][dc]);
              const old = sheet().cells[a] || {};
              if (raw === '' && !hasStyle(old)) delete sheet().cells[a];
              else sheet().cells[a] = { ...old, raw };
              return;
            }
            if (!cell) { delete sheet().cells[a]; return; }
            const copy = { ...cell };
            if (String(copy.raw).startsWith('=') && !cl.cut) copy.raw = F.shiftFormula(copy.raw, r - (cl.rect.r1 + dr), c - (cl.rect.c1 + dc));
            sheet().cells[a] = copy;
          }));
        }
        if (cl.cut) state.clip = null;
        selectRect({ c1: s.c1, r1: s.r1, c2: s.c1 + w * reps.x - 1, r2: s.r1 + h * reps.y - 1 }, false);
      } else {
        const rows = parseTsv(text);
        rows.forEach((cols, dr) => cols.forEach((v, dc) => {
          const c = s.c1 + dc, r = s.r1 + dr;
          if (c >= MAX_COLS || r >= MAX_ROWS) return;
          ensureSizeQuiet(r + 1, c + 1);
          writeCellRaw(c, r, valuesOnly && v.startsWith('=') ? "'" + v : v);
        }));
        const w = Math.max(...rows.map((x) => x.length));
        selectRect({ c1: s.c1, r1: s.r1, c2: s.c1 + w - 1, r2: s.r1 + rows.length - 1 }, false);
      }
    }, { keepClip: true });
  }
  let needsRebuild = false;
  function ensureSizeQuiet(rows, cols) {
    const sh = sheet();
    if (cols > sh.cols) { sh.cols = Math.min(MAX_COLS, cols + 5); needsRebuild = true; }
    if (rows > sh.rows) { sh.rows = Math.min(MAX_ROWS, Math.floor(MAX_CELLS / sh.cols), rows + 50); needsRebuild = true; }
    if (needsRebuild) buildGrid();
    needsRebuild = false;
  }
  function clearSelection(what = 'content') {
    const s = clampRect(selectionRect());
    mutate(() => forEachInRect(s, (c, r, a) => {
      const cell = sheet().cells[a];
      if (!cell) return;
      if (what === 'all') { delete sheet().cells[a]; return; }
      if (what === 'format') { sheet().cells[a] = { raw: cell.raw }; if (cell.raw === '') delete sheet().cells[a]; return; }
      cell.raw = '';
      if (!hasStyle(cell)) delete sheet().cells[a];
    }));
  }

  // ------------------------------------------------------------ recopie (poignée, Ctrl+D, Ctrl+R)
  const lower = (s) => s.toLowerCase();
  const SERIES = [F.DAYS.slice(1).concat(F.DAYS[0]), F.MONTHS];
  function seriesOf(text) {
    const t = lower(String(text).trim());
    for (const list of SERIES) { const i = list.indexOf(t); if (i >= 0) return { list, i }; }
    return null;
  }
  const matchCase = (model, word) => (model === model.toUpperCase() ? word.toUpperCase() : model[0] === model[0].toUpperCase() ? word[0].toUpperCase() + word.slice(1) : word);
  // Remplit « dst » à partir de « src » (dans un sens : down/up/right/left)
  function fillRange(src, dst, dir) {
    const sh = sheet();
    const vertical = dir === 'down' || dir === 'up';
    const lines = vertical ? [src.c1, src.c2] : [src.r1, src.r2];
    const len = vertical ? src.r2 - src.r1 + 1 : src.c2 - src.c1 + 1;
    for (let line = lines[0]; line <= lines[1]; line++) {
      const srcCells = [];
      for (let k = 0; k < len; k++) {
        const c = vertical ? line : src.c1 + k, r = vertical ? src.r1 + k : line;
        srcCells.push({ c, r, cell: sh.cells[addr(c, r)] || null, v: valueAt(c, r) });
      }
      // Série numérique : 2 nombres ou plus (1, 2 -> 3, 4…) ; une date seule avance d'un jour
      const literals = srcCells.every((x) => x.cell && x.cell.raw !== '' && !String(x.cell.raw).startsWith('=') && typeof x.v === 'number');
      let step = null;
      if (literals && len >= 2) step = (srcCells[len - 1].v - srcCells[0].v) / (len - 1);
      else if (literals && len === 1 && ['date', 'longdate', 'datetime'].includes(srcCells[0].cell.fmt)) step = 1;
      const tCount = vertical ? dst.r2 - dst.r1 + 1 : dst.c2 - dst.c1 + 1;
      for (let t = 0; t < tCount; t++) {
        const c = vertical ? line : dst.c1 + t, r = vertical ? dst.r1 + t : line;
        // position relative à la source (négative si l'on recopie vers le haut / la gauche)
        const offset = vertical ? r - src.r1 : c - src.c1;
        const k = ((offset % len) + len) % len;
        const from = srcCells[k];
        const a = addr(c, r);
        if (!from.cell) { delete sh.cells[a]; continue; }
        const cell = { ...from.cell };
        if (String(cell.raw).startsWith('=')) cell.raw = F.shiftFormula(cell.raw, r - from.r, c - from.c);
        else if (step !== null) cell.raw = F.formatNumber(srcCells[0].v + step * offset).replace('.', ',');
        else if (typeof from.v === 'string' && from.cell.fmt !== 'text' && len === 1) {
          // lundi -> mardi, janvier -> février, « Article 1 » -> « Article 2 »
          const ser = seriesOf(from.v);
          if (ser) {
            const n = ser.list.length;
            cell.raw = matchCase(from.v.trim(), ser.list[(((ser.i + offset) % n) + n) % n]);
          } else {
            const m = /^(.*?)(\d+)(\D*)$/.exec(from.v);
            if (m) cell.raw = m[1] + String(Math.max(0, +m[2] + offset)).padStart(m[2].length, '0') + m[3];
          }
        }
        sh.cells[a] = cell;
      }
    }
  }
  function fillDownRight(dir) {
    const s = selectionRect();
    if (dir === 'down') {
      if (s.r1 === s.r2) { if (s.r1 === 0) return; mutate(() => fillRange({ ...s, r1: s.r1 - 1, r2: s.r1 - 1 }, s, 'down')); return; }
      mutate(() => fillRange({ ...s, r2: s.r1 }, { ...s, r1: s.r1 + 1 }, 'down'));
    } else {
      if (s.c1 === s.c2) { if (s.c1 === 0) return; mutate(() => fillRange({ ...s, c1: s.c1 - 1, c2: s.c1 - 1 }, s, 'right')); return; }
      mutate(() => fillRange({ ...s, c2: s.c1 }, { ...s, c1: s.c1 + 1 }, 'right'));
    }
  }

  // ------------------------------------------------------------ tri et filtre
  function sortTarget() {
    const s = selectionRect();
    if (isMulti(s) && !fullCols(s) && !fullRows(s)) return { rect: s, guessHeader: false };
    const f = sheet().filter;
    if (f && state.active.col >= f.c1 && state.active.col <= f.c2 && state.active.row >= f.r1 && state.active.row <= f.r2) {
      return { rect: { c1: f.c1, c2: f.c2, r1: f.r1, r2: filterBottom(f) }, header: true };
    }
    const reg = currentRegion(state.active.col, state.active.row);
    return { rect: reg, guessHeader: true };
  }
  // En-tête probable : première ligne en texte (ou en gras) alors que la colonne triée contient des nombres
  function guessHeader(rect, col) {
    if (rect.r2 <= rect.r1) return false;
    let allText = true, bold = true;
    for (let c = rect.c1; c <= rect.c2; c++) {
      const v = valueAt(c, rect.r1);
      const cell = cellOf(addr(c, rect.r1));
      if (typeof v !== 'string' || v === '') allText = false;
      if (!cell || !cell.b) bold = false;
    }
    if (bold) return true;
    if (!allText) return false;
    for (let r = rect.r1 + 1; r <= rect.r2; r++) if (typeof valueAt(col, r) !== 'string') return true;
    return false;
  }
  function sortRows(rect, col, asc, header) {
    const sh = sheet();
    const r0 = header ? rect.r1 + 1 : rect.r1;
    if (r0 >= rect.r2) return;
    const rows = [];
    for (let r = r0; r <= rect.r2; r++) {
      const cells = [];
      for (let c = rect.c1; c <= rect.c2; c++) cells.push(sh.cells[addr(c, r)] || null);
      rows.push({ r, key: valueAt(col, r), cells });
    }
    rows.sort((a, b) => {
      const ea = a.key === '', eb = b.key === '';
      if (ea || eb) return ea === eb ? a.r - b.r : ea ? 1 : -1; // vides toujours à la fin
      const x = F.sortCompare(a.key, b.key);
      return (asc ? x : -x) || a.r - b.r;
    });
    rows.forEach((row, i) => {
      const r = r0 + i;
      row.cells.forEach((cell, k) => {
        const a = addr(rect.c1 + k, r);
        if (!cell) { delete sh.cells[a]; return; }
        const copy = { ...cell };
        if (String(copy.raw).startsWith('=') && r !== row.r) copy.raw = F.shiftFormula(copy.raw, r - row.r, 0);
        sh.cells[a] = copy;
      });
    });
  }
  function quickSort(asc) {
    const t = sortTarget();
    const col = state.active.col;
    if (col < t.rect.c1 || col > t.rect.c2) return;
    if (rawOf(addr(state.active.col, state.active.row)) === '' && t.rect.r1 === t.rect.r2) return toast('Place-toi dans un tableau pour le trier.', 'error');
    const header = t.header ?? (t.guessHeader ? guessHeader(t.rect, col) : false);
    mutate(() => sortRows(t.rect, col, asc, header));
    toast(`Trié par la colonne ${F.indexToCol(col)}${header ? ' (en-têtes conservés)' : ''}.`);
  }
  async function customSort() {
    const t = sortTarget();
    const rect = t.rect;
    const headerGuess = t.header ?? guessHeader(rect, state.active.col);
    const colName = (c, hdr) => (hdr && displayAt(c, rect.r1) ? `${displayAt(c, rect.r1)} (${F.indexToCol(c)})` : `Colonne ${F.indexToCol(c)}`);
    const options = (hdr) => Array.from({ length: rect.c2 - rect.c1 + 1 }, (_, i) => rect.c1 + i).map((c) => `<option value="${c}" ${c === state.active.col ? 'selected' : ''}>${esc(colName(c, hdr))}</option>`).join('');
    const res = await openDialog(`<h2>Tri personnalisé</h2>
      <p class="muted">Plage ${esc(rangeAddr(rect))}</p>
      <label class="field">Trier par <select id="sCol">${options(headerGuess)}</select></label>
      <label class="field">Puis par <select id="sCol2"><option value="">(aucun)</option>${options(headerGuess)}</select></label>
      <label class="field">Ordre <select id="sOrder"><option value="asc">Croissant (A → Z, 1 → 9)</option><option value="desc">Décroissant (Z → A, 9 → 1)</option></select></label>
      <label class="check"><input type="checkbox" id="sHeader" ${headerGuess ? 'checked' : ''}> Ma plage a une ligne d’en-têtes</label>
      <div class="modal-actions"><button data-cancel>Annuler</button><button class="primary" id="dlgOk">Trier</button></div>`,
    (box, done) => {
      box.querySelector('#sCol2').value = '';
      box.querySelector('#sHeader').addEventListener('change', (e) => {
        const v1 = box.querySelector('#sCol').value, v2 = box.querySelector('#sCol2').value;
        box.querySelector('#sCol').innerHTML = options(e.target.checked);
        box.querySelector('#sCol2').innerHTML = '<option value="">(aucun)</option>' + options(e.target.checked);
        box.querySelector('#sCol').value = v1; box.querySelector('#sCol2').value = v2;
      });
      box.querySelector('#dlgOk').addEventListener('click', () => done({
        col: +box.querySelector('#sCol').value,
        col2: box.querySelector('#sCol2').value === '' ? null : +box.querySelector('#sCol2').value,
        asc: box.querySelector('#sOrder').value === 'asc',
        header: box.querySelector('#sHeader').checked,
      }));
    });
    if (!res) return;
    // Tri stable : d'abord la clé secondaire, puis la principale
    mutate(() => {
      if (res.col2 !== null && res.col2 !== res.col) sortRows(rect, res.col2, res.asc, res.header);
      sortRows(rect, res.col, res.asc, res.header);
    });
  }

  // Le bas d'un filtre suit les données ajoutées sous le tableau
  function filterBottom(f) {
    let r = f.r2;
    const sh = sheet();
    const rowFilled = (rr) => { for (let c = f.c1; c <= f.c2; c++) if (rawOf(addr(c, rr)) !== '') return true; return false; };
    while (r + 1 < sh.rows && rowFilled(r + 1)) r++;
    return r;
  }
  function toggleFilter() {
    const sh = sheet();
    if (sh.filter) { mutate(() => { sh.filter = null; }); toast('Filtre retiré.'); return; }
    const s = selectionRect();
    const rect = isMulti(s) && !fullCols(s) && !fullRows(s) ? s : currentRegion(state.active.col, state.active.row);
    if (rect.r1 === rect.r2 && rawOf(addr(rect.c1, rect.r1)) === '') return toast('Place-toi dans un tableau avec une ligne d’en-têtes pour le filtrer.', 'error');
    mutate(() => { sh.filter = { c1: rect.c1, c2: rect.c2, r1: rect.r1, r2: Math.max(rect.r2, rect.r1), cols: {} }; });
    toast('Filtre ajouté : clique sur ▾ dans les en-têtes.');
  }
  function openFilterMenu(btn, c) {
    const sh = sheet();
    const f = sh.filter;
    if (!f) return;
    f.r2 = filterBottom(f);
    // Valeurs visibles en tenant compte des autres colonnes filtrées
    const others = Object.entries(f.cols || {}).filter(([k, ex]) => +k !== c && ex && ex.length).map(([k, ex]) => [+k, new Set(ex)]);
    const counts = new Map();
    for (let r = f.r1 + 1; r <= f.r2; r++) {
      if (others.some(([k, ex]) => ex.has(displayAt(k, r)))) continue;
      const t = displayAt(c, r);
      counts.set(t, (counts.get(t) || 0) + 1);
    }
    const excluded = new Set((f.cols && f.cols[c]) || []);
    const values = [...counts.keys()].sort((a, b) => {
      if (a === '' || b === '') return a === '' ? 1 : -1;
      const na = F.parseInput(a).v, nb = F.parseInput(b).v;
      return F.sortCompare(typeof na === 'number' ? na : a, typeof nb === 'number' ? nb : b);
    });
    const html = `<div class="filter-pop">
      <button class="fp-act" data-sort="asc">Trier de A à Z</button>
      <button class="fp-act" data-sort="desc">Trier de Z à A</button>
      <div class="sep-h"></div>
      <button class="fp-act" data-clear ${excluded.size ? '' : 'disabled'}>Effacer le filtre de « ${esc(displayAt(c, f.r1) || F.indexToCol(c))} »</button>
      <input class="fp-search" placeholder="Rechercher" spellcheck="false">
      <div class="fp-list">
        <label class="fp-all"><input type="checkbox" data-all> (Tout sélectionner)</label>
        ${values.map((v, i) => `<label data-v="${esc(v.toLowerCase())}"><input type="checkbox" data-i="${i}" ${excluded.has(v) ? '' : 'checked'}> ${v === '' ? '<i>(vides)</i>' : esc(v)} <span class="muted">${counts.get(v)}</span></label>`).join('')}
      </div>
      <div class="modal-actions"><button data-close>Annuler</button><button class="primary" data-ok>OK</button></div>
    </div>`;
    openPopover(btn, html, (p) => {
      const boxes = [...p.querySelectorAll('input[data-i]')];
      const all = p.querySelector('[data-all]');
      const syncAll = () => { const n = boxes.filter((b) => b.checked).length; all.checked = n === boxes.length; all.indeterminate = n > 0 && n < boxes.length; };
      syncAll();
      all.addEventListener('change', () => { boxes.forEach((b) => { if (b.closest('label').style.display !== 'none') b.checked = all.checked; }); syncAll(); });
      boxes.forEach((b) => b.addEventListener('change', syncAll));
      const search = p.querySelector('.fp-search');
      search.focus();
      search.addEventListener('input', () => {
        const q = search.value.trim().toLowerCase();
        p.querySelectorAll('.fp-list label[data-v]').forEach((l) => { l.style.display = !q || l.dataset.v.includes(q) ? '' : 'none'; });
      });
      p.querySelector('[data-close]').addEventListener('click', closePopover);
      p.querySelector('[data-clear]').addEventListener('click', () => { closePopover(); mutate(() => { delete f.cols[c]; }); });
      p.querySelectorAll('[data-sort]').forEach((b) => b.addEventListener('click', () => {
        closePopover();
        mutate(() => sortRows({ c1: f.c1, c2: f.c2, r1: f.r1, r2: f.r2 }, c, b.dataset.sort === 'asc', true));
      }));
      p.querySelector('[data-ok]').addEventListener('click', () => {
        const q = search.value.trim();
        const ex = values.filter((v, i) => !boxes[i].checked || (q && boxes[i].closest('label').style.display === 'none'));
        closePopover();
        mutate(() => { f.cols = f.cols || {}; if (ex.length) f.cols[c] = ex; else delete f.cols[c]; });
      });
    });
  }

  // ------------------------------------------------------------ rechercher / remplacer
  function openFind(replace) {
    $('findBar').hidden = false;
    $('replaceText').hidden = !replace;
    $('replaceOne').hidden = !replace;
    $('replaceAll').hidden = !replace;
    $('findText').focus();
    $('findText').select();
  }
  function findMatches() {
    const q = $('findText').value;
    if (!q) return [];
    const cs = $('findCase').checked, whole = $('findWhole').checked;
    const norm = (s) => (cs ? s : s.toLowerCase());
    const nq = norm(q);
    const out = [];
    for (const [a, cell] of Object.entries(sheet().cells)) {
      if (cell.raw === '') continue;
      const p = F.parseAddress(a);
      const texts = [display(valueAt(p.col, p.row), cell), String(cell.raw)];
      if (texts.some((t) => (whole ? norm(t) === nq : norm(t).includes(nq)))) out.push(p);
    }
    return out.sort((x, y) => x.row - y.row || x.col - y.col);
  }
  function findNext() {
    const m = findMatches();
    if (!m.length) { $('findInfo').textContent = 'Introuvable'; return null; }
    const cur = state.active;
    const next = m.find((p) => p.row > cur.row || (p.row === cur.row && p.col > cur.col)) || m[0];
    setActive(next.col, next.row, false);
    $('findInfo').textContent = `${m.findIndex((p) => p === next) + 1} sur ${m.length}`;
    return next;
  }
  function replaceIn(raw) {
    const q = $('findText').value;
    const rep = $('replaceText').value;
    const flags = $('findCase').checked ? 'g' : 'gi';
    if ($('findWhole').checked) return (($('findCase').checked ? raw === q : raw.toLowerCase() === q.toLowerCase()) ? rep : raw);
    return raw.replace(new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), flags), rep);
  }
  function replaceOne() {
    const a = addr(state.active.col, state.active.row);
    const cell = cellOf(a);
    const q = $('findText').value;
    if (cell && q && replaceIn(String(cell.raw)) !== cell.raw) mutate(() => writeCellRaw(state.active.col, state.active.row, replaceIn(String(cell.raw))));
    findNext();
  }
  function replaceAll() {
    const q = $('findText').value;
    if (!q) return;
    let n = 0;
    mutate(() => {
      for (const [a, cell] of Object.entries(sheet().cells)) {
        const nv = replaceIn(String(cell.raw));
        if (nv !== cell.raw) { const p = F.parseAddress(a); writeCellRaw(p.col, p.row, nv); n++; }
      }
    });
    $('findInfo').textContent = `${n} remplacement${n > 1 ? 's' : ''}`;
  }

  // ------------------------------------------------------------ feuilles (onglets)
  function renderTabs() {
    const tabs = $('tabs');
    tabs.innerHTML = wb.sheets.map((s, i) => `<button class="tab${i === wb.active ? ' on' : ''}" data-i="${i}" role="tab" title="Double-clic pour renommer, clic droit pour plus d’options">${esc(s.name)}</button>`).join('');
  }
  function switchSheet(i) {
    if (i === wb.active || i < 0 || i >= wb.sheets.length) return;
    if (state.editing) commitEdit(true);
    sheet()._sel = { a: state.active, b: state.anchor, st: wrap.scrollTop, sl: wrap.scrollLeft };
    wb.active = i;
    const sel = sheet()._sel || { a: { col: 0, row: 0 }, b: null };
    state.active = sel.a; state.anchor = sel.b;
    buildGrid();
    renderTabs();
    render();
    wrap.scrollTop = sel.st || 0; wrap.scrollLeft = sel.sl || 0;
    grid.focus({ preventScroll: true });
  }
  function uniqueSheetName(base) {
    let n = 1, name = base;
    while (findSheet(name)) name = `${base.replace(/\s*\(\d+\)$/, '')} (${++n})`;
    return name;
  }
  function addSheet() {
    let k = wb.sheets.length + 1;
    while (findSheet('Feuil' + k)) k++;
    mutate(() => { wb.sheets.splice(wb.active + 1, 0, newSheetData('Feuil' + k)); });
    switchSheet(wb.active + 1);
    renderTabs();
  }
  const validSheetName = (n) => n && n.length <= 31 && !/[[\]:*?/\\]/.test(n) && !/^'|'$/.test(n);
  async function renameSheet(i) {
    const old = wb.sheets[i].name;
    const name = ((await promptBox('Renommer la feuille', 'Nouveau nom', old, 'Renommer')) || '').trim();
    if (!name || name === old) return;
    if (!validSheetName(name)) return toast('Nom refusé : 31 caractères au plus, sans [ ] : * ? / \\', 'error');
    if (findSheet(name) && findSheet(name) !== wb.sheets[i]) return toast('Une autre feuille porte déjà ce nom.', 'error');
    mutate(() => {
      for (const s of wb.sheets) for (const cell of Object.values(s.cells)) if (String(cell.raw).startsWith('=')) cell.raw = F.renameSheetRefs(cell.raw, old, name);
      wb.sheets[i].name = name;
    });
    renderTabs();
  }
  function duplicateSheet(i) {
    const copy = JSON.parse(JSON.stringify(wb.sheets[i]));
    delete copy._sel;
    copy.name = uniqueSheetName(wb.sheets[i].name);
    mutate(() => { wb.sheets.splice(i + 1, 0, copy); });
    switchSheet(i + 1);
    renderTabs();
  }
  async function deleteSheet(i) {
    if (wb.sheets.length === 1) return toast('Un classeur garde au moins une feuille.', 'error');
    const s = wb.sheets[i];
    if (Object.keys(s.cells).length && !(await confirmBox('Supprimer la feuille', `Supprimer « ${s.name} » et tout son contenu ? (Ctrl+Z pour revenir en arrière)`, 'Supprimer'))) return;
    mutate(() => {
      wb.sheets.splice(i, 1);
      wb.active = Math.max(0, Math.min(wb.active > i ? wb.active - 1 : wb.active, wb.sheets.length - 1));
      state.active = { col: 0, row: 0 }; state.anchor = null;
    }, { rebuild: true });
    renderTabs();
  }
  function moveSheet(i, d) {
    const j = i + d;
    if (j < 0 || j >= wb.sheets.length) return;
    mutate(() => { const [s] = wb.sheets.splice(i, 1); wb.sheets.splice(j, 0, s); if (wb.active === i) wb.active = j; else if (wb.active === j) wb.active = i; });
    renderTabs();
  }
  $('tabs').addEventListener('click', (e) => { const t = e.target.closest('.tab'); if (t) switchSheet(+t.dataset.i); });
  $('tabs').addEventListener('dblclick', (e) => { const t = e.target.closest('.tab'); if (t) renameSheet(+t.dataset.i); });
  $('tabs').addEventListener('contextmenu', (e) => {
    const t = e.target.closest('.tab');
    if (!t) return;
    e.preventDefault();
    const i = +t.dataset.i;
    openMenu(e.clientX, e.clientY, [
      { label: 'Renommer…', run: () => renameSheet(i) },
      { label: 'Dupliquer', run: () => duplicateSheet(i) },
      { label: 'Déplacer à gauche', disabled: i === 0, run: () => moveSheet(i, -1) },
      { label: 'Déplacer à droite', disabled: i === wb.sheets.length - 1, run: () => moveSheet(i, 1) },
      '-',
      { label: 'Supprimer', disabled: wb.sheets.length === 1, run: () => deleteSheet(i) },
    ]);
  });
  $('btnAddSheet').addEventListener('click', addSheet);

  // ------------------------------------------------------------ somme automatique et fonctions
  function autoSum(fn = 'SOMME') {
    const s = selectionRect();
    const multi = isMulti(s);
    if (multi) {
      // Total sous chaque colonne de la sélection
      mutate(() => {
        for (let c = s.c1; c <= s.c2; c++) {
          let r = s.r2 + 1;
          while (r < MAX_ROWS - 1 && rawOf(addr(c, r)) !== '') r++; // ne jamais écraser une cellule remplie
          ensureSizeQuiet(r + 1, c + 1);
          writeCellRaw(c, r, `=${fn}(${addr(c, s.r1)}:${addr(c, s.r2)})`);
        }
      });
      return;
    }
    const c = state.active.col, r = state.active.row;
    // Somme de la colonne au-dessus, sinon de la ligne à gauche
    let top = r - 1;
    while (top >= 0 && typeof valueAt(c, top) === 'number') top--;
    top++;
    let formula;
    if (top < r) formula = `=${fn}(${addr(c, top)}:${addr(c, r - 1)})`;
    else {
      let left = c - 1;
      while (left >= 0 && typeof valueAt(left, r) === 'number') left--;
      left++;
      formula = left < c ? `=${fn}(${addr(left, r)}:${addr(c - 1, r)})` : `=${fn}()`;
    }
    startEdit(formula);
    if (formula.endsWith('()')) { const i = state.editing.input; i.setSelectionRange(formula.length - 1, formula.length - 1); }
  }
  async function insertFunction() {
    const cats = [...new Set(F.FUNCTION_LIST.map((f) => f[2]))];
    const res = await openDialog(`<h2>Insérer une fonction</h2>
      <input id="fnSearch" class="fn-search" placeholder="Rechercher une fonction (ex. somme, date, recherche)" spellcheck="false">
      <div class="fn-cats">${['Toutes', ...cats].map((c, i) => `<button data-cat="${esc(c)}" class="${i ? '' : 'on'}">${esc(c)}</button>`).join('')}</div>
      <div class="fn-list" id="fnList"></div>
      <div class="modal-actions"><button data-cancel>Annuler</button><button class="primary" id="dlgOk">Insérer</button></div>`,
    (box, done) => {
      let cat = 'Toutes', chosen = null;
      const list = box.querySelector('#fnList');
      const search = box.querySelector('#fnSearch');
      const draw = () => {
        const q = search.value.trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
        const items = F.FUNCTION_LIST.filter((f) => (cat === 'Toutes' || f[2] === cat) && (!q || (f[1] + ' ' + f[0] + ' ' + f[4]).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').includes(q)));
        list.innerHTML = items.map((f) => `<button class="fn-item${chosen === f[1] ? ' on' : ''}" data-fn="${esc(f[1])}"><b>${esc(f[3])}</b><span>${esc(f[4])}</span></button>`).join('') || '<p class="muted">Aucune fonction trouvée.</p>';
      };
      draw();
      search.focus();
      search.addEventListener('input', draw);
      box.querySelector('.fn-cats').addEventListener('click', (e) => {
        const b = e.target.closest('[data-cat]'); if (!b) return;
        cat = b.dataset.cat;
        box.querySelectorAll('.fn-cats button').forEach((x) => x.classList.toggle('on', x === b));
        draw();
      });
      list.addEventListener('click', (e) => {
        const b = e.target.closest('[data-fn]');
        if (!b) return;
        chosen = b.dataset.fn;
        list.querySelectorAll('.fn-item').forEach((x) => x.classList.toggle('on', x === b));
      });
      list.addEventListener('dblclick', (e) => { const b = e.target.closest('[data-fn]'); if (b) done(b.dataset.fn); });
      box.querySelector('#dlgOk').addEventListener('click', () => done(chosen));
    });
    if (!res) return;
    const cur = rawOf(addr(state.active.col, state.active.row));
    startEdit(cur.startsWith('=') ? cur + res + '(' : '=' + res + '(');
  }

  // ------------------------------------------------------------ souris
  let drag = null;   // { kind: 'cells'|'cols'|'rows'|'fill'|'pick' }
  function cellFromEvent(e) {
    const td = e.target.closest && e.target.closest('td');
    if (!td || !grid.contains(td)) return null;
    return { c: +td.dataset.c, r: +td.dataset.r, td };
  }
  grid.addEventListener('mousedown', (e) => {
    if (e.button === 2) {
      // Clic droit hors de la sélection : on sélectionne d'abord la cellule
      const p = cellFromEvent(e);
      if (p) { const s = selectionRect(); if (p.c < s.c1 || p.c > s.c2 || p.r < s.r1 || p.r > s.r2) setActive(p.c, p.r, false); }
      return;
    }
    if (e.button !== 0) return;
    if (e.target.classList.contains('filter-btn')) { e.preventDefault(); openFilterMenu(e.target, +e.target.dataset.fc); return; }
    // Redimensionnement
    if (e.target.classList.contains('col-grip')) {
      e.preventDefault();
      const c = +e.target.parentElement.dataset.col;
      resizing = { axis: 'col', i: c, start: e.clientX, size: colW(c) };
      return;
    }
    if (e.target.classList.contains('row-grip')) {
      e.preventDefault();
      const r = +e.target.parentElement.dataset.row;
      resizing = { axis: 'row', i: r, start: e.clientY, size: rowH(r) };
      return;
    }
    if (e.target === fillHandle) {
      e.preventDefault();
      drag = { kind: 'fill', src: selectionRect(), dst: null };
      return;
    }
    const th = e.target.closest('th');
    if (th) {
      e.preventDefault();
      const sh = sheet();
      if (state.editing) commitEdit(true);
      if (th.classList.contains('corner')) { selectRect({ c1: 0, r1: 0, c2: sh.cols - 1, r2: sh.rows - 1 }, false); return; }
      if (th.dataset.col !== undefined) {
        const c = +th.dataset.col;
        const from = e.shiftKey ? (state.anchor || state.active).col : c;
        state.anchor = { col: from, row: sh.rows - 1 };
        state.active = { col: c, row: 0 };
        drag = { kind: 'cols', from };
      } else if (th.dataset.row !== undefined) {
        const r = +th.dataset.row;
        const from = e.shiftKey ? (state.anchor || state.active).row : r;
        state.anchor = { col: sh.cols - 1, row: from };
        state.active = { col: 0, row: r };
        drag = { kind: 'rows', from };
      }
      updateSelectionView(false); updateStatus(); updateFormulaBar(); updateToolbarState();
      grid.focus({ preventScroll: true });
      return;
    }
    const p = cellFromEvent(e);
    if (!p) return;
    if (state.editing && state.editing.td === p.td) return; // clic dans l'éditeur
    if (state.editing && canPickRef()) {
      e.preventDefault();
      pickRef(p.c, p.r, p.c, p.r);
      drag = { kind: 'pick', c: p.c, r: p.r };
      return;
    }
    if (state.editing) commitEdit(true);
    if (e.shiftKey) setActive(p.c, p.r, true);
    else { setActive(p.c, p.r, false); drag = { kind: 'cells' }; state.anchor = { col: p.c, row: p.r }; }
    e.preventDefault();
    grid.focus({ preventScroll: true });
  });
  document.addEventListener('mousemove', (e) => {
    if (resizing) {
      const z = state.zoom;
      if (resizing.axis === 'col') {
        const w = Math.max(MIN_W, Math.round(resizing.size + (e.clientX - resizing.start) / z));
        resizing.now = w;
        const col = grid.querySelector('colgroup').children[resizing.i + 1];
        if (col) col.style.width = w + 'px';
      } else {
        const h = Math.max(MIN_H, Math.round(resizing.size + (e.clientY - resizing.start) / z));
        resizing.now = h;
        trIndex[resizing.i].style.height = h + 'px';
      }
      return;
    }
    if (!drag) return;
    const el = document.elementFromPoint(e.clientX, e.clientY);
    const th = el && el.closest && el.closest('th');
    if (drag.kind === 'cols' && th && th.dataset.col !== undefined) {
      state.active = { col: +th.dataset.col, row: 0 };
      updateSelectionView(false); updateStatus();
      return;
    }
    if (drag.kind === 'rows' && th && th.dataset.row !== undefined) {
      state.active = { col: 0, row: +th.dataset.row };
      updateSelectionView(false); updateStatus();
      return;
    }
    const td = el && el.closest && el.closest('#grid td');
    if (!td) return;
    const c = +td.dataset.c, r = +td.dataset.r;
    if (drag.kind === 'cells') {
      if (state.active.col === c && state.active.row === r) return;
      state.active = { col: c, row: r };
      updateSelectionView(false); updateStatus();
    } else if (drag.kind === 'pick') {
      pickRef(drag.c, drag.r, c, r);
    } else if (drag.kind === 'fill') {
      const s = drag.src;
      let dst = null, dir = null;
      const down = r - s.r2, up = s.r1 - r, right = c - s.c2, left = s.c1 - c;
      const best = Math.max(down, up, right, left);
      if (best > 0) {
        if (best === down) { dst = { ...s, r1: s.r2 + 1, r2: r }; dir = 'down'; }
        else if (best === up) { dst = { ...s, r1: r, r2: s.r1 - 1 }; dir = 'up'; }
        else if (best === right) { dst = { ...s, c1: s.c2 + 1, c2: c }; dir = 'right'; }
        else { dst = { ...s, c1: c, c2: s.c1 - 1 }; dir = 'left'; }
      }
      drag.dst = dst; drag.dir = dir;
      for (const x of grid.querySelectorAll('td.fill-prev')) x.classList.remove('fill-prev');
      if (dst) forEachInRect(dst, (cc, rr) => { const t = cellEl(cc, rr); if (t) t.classList.add('fill-prev'); });
    }
  });
  document.addEventListener('mouseup', () => {
    if (resizing) {
      const rz = resizing;
      resizing = null;
      if (rz.now !== undefined && rz.now !== rz.size) {
        const s = selectionRect();
        // Si la colonne fait partie d'une sélection de colonnes entières, toutes prennent la même taille
        mutate(() => {
          if (rz.axis === 'col') {
            const cols = fullCols(s) && rz.i >= s.c1 && rz.i <= s.c2 ? range(s.c1, s.c2) : [rz.i];
            for (const c of cols) sheet().colW[c] = rz.now;
          } else {
            const rows = fullRows(s) && rz.i >= s.r1 && rz.i <= s.r2 ? range(s.r1, s.r2) : [rz.i];
            for (const r of rows) sheet().rowH[r] = rz.now;
          }
        }, { rebuild: true });
      }
      return;
    }
    if (!drag) return;
    const d = drag;
    drag = null;
    if (d.kind === 'fill') {
      for (const x of grid.querySelectorAll('td.fill-prev')) x.classList.remove('fill-prev');
      if (d.dst) {
        mutate(() => fillRange(d.src, d.dst, d.dir));
        const u = { c1: Math.min(d.src.c1, d.dst.c1), r1: Math.min(d.src.r1, d.dst.r1), c2: Math.max(d.src.c2, d.dst.c2), r2: Math.max(d.src.r2, d.dst.r2) };
        selectRect(u, false);
      }
    }
    if (d.kind === 'pick' && state.editing) state.editing.input.focus();
  });
  const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);

  grid.addEventListener('dblclick', (e) => {
    if (e.target.classList.contains('col-grip')) {
      const c = +e.target.parentElement.dataset.col;
      const w = autofitCol(c);
      mutate(() => { sheet().colW[c] = w; }, { rebuild: true });
      return;
    }
    if (e.target.classList.contains('row-grip')) {
      const r = +e.target.parentElement.dataset.row;
      mutate(() => { delete sheet().rowH[r]; }, { rebuild: true });
      return;
    }
    if (e.target === fillHandle) {
      // Double-clic sur la poignée : recopie jusqu'en bas du tableau voisin (comme Excel)
      const s = selectionRect();
      const neighbour = s.c1 > 0 ? s.c1 - 1 : s.c2 + 1;
      let r = s.r2;
      while (r + 1 < sheet().rows && rawOf(addr(neighbour, r + 1)) !== '') r++;
      if (r > s.r2) { mutate(() => fillRange(s, { ...s, r1: s.r2 + 1, r2: r }, 'down')); selectRect({ ...s, r2: r }, false); }
      return;
    }
    const p = cellFromEvent(e);
    if (p && !state.editing) startEdit();
  });

  grid.addEventListener('contextmenu', (e) => {
    e.preventDefault();
    const s = selectionRect();
    const onRows = !!e.target.closest('th.rowh') || fullRows(s);
    const onCols = !!e.target.closest('th.colh') || fullCols(s);
    const nR = s.r2 - s.r1 + 1, nC = s.c2 - s.c1 + 1;
    const items = [
      { label: 'Couper', key: 'Ctrl+X', run: () => copySelection(true) },
      { label: 'Copier', key: 'Ctrl+C', run: () => copySelection(false) },
      { label: 'Coller', key: 'Ctrl+V', run: () => paste(false) },
      { label: 'Coller les valeurs', key: 'Ctrl+Maj+V', run: () => paste(true) },
      '-',
    ];
    if (!onCols) items.push({ label: nR > 1 ? `Insérer ${nR} lignes au-dessus` : 'Insérer une ligne au-dessus', run: () => insertRows(true) });
    if (!onRows) items.push({ label: nC > 1 ? `Insérer ${nC} colonnes à gauche` : 'Insérer une colonne à gauche', run: () => insertCols(true) });
    if (!onCols) items.push({ label: nR > 1 ? `Supprimer ${nR} lignes` : 'Supprimer la ligne', run: deleteRows });
    if (!onRows) items.push({ label: nC > 1 ? `Supprimer ${nC} colonnes` : 'Supprimer la colonne', run: deleteCols });
    if (onCols) items.push({ label: 'Largeur de colonne…', run: askColWidth });
    if (onRows) items.push({ label: 'Hauteur de ligne…', run: askRowHeight });
    items.push('-',
      { label: 'Effacer le contenu', key: 'Suppr', run: () => clearSelection('content') },
      { label: 'Effacer la mise en forme', run: () => clearSelection('format') },
      '-',
      { label: 'Trier de A à Z', run: () => quickSort(true) },
      { label: 'Trier de Z à A', run: () => quickSort(false) },
      { label: sheet().filter ? 'Retirer le filtre' : 'Filtrer', run: toggleFilter });
    openMenu(e.clientX, e.clientY, items);
  });
  async function askColWidth() {
    const s = selectionRect();
    const v = await promptBox('Largeur de colonne', 'Largeur en pixels', String(colW(s.c1)));
    const n = parseInt(v, 10);
    if (!n || n < MIN_W || n > 1200) return;
    mutate(() => { for (let c = s.c1; c <= s.c2; c++) sheet().colW[c] = n; }, { rebuild: true });
  }
  async function askRowHeight() {
    const s = selectionRect();
    const v = await promptBox('Hauteur de ligne', 'Hauteur en pixels', String(rowH(s.r1)));
    const n = parseInt(v, 10);
    if (!n || n < MIN_H || n > 600) return;
    mutate(() => { for (let r = s.r1; r <= Math.min(s.r2, s.r1 + 5000); r++) sheet().rowH[r] = n; }, { rebuild: true });
  }

  // ------------------------------------------------------------ clavier
  document.addEventListener('keydown', (e) => {
    if (state.editing) return;
    if (!$('dialog').hidden || !$('unsaved').hidden) return;
    const t = e.target;
    const inField = t && (t.tagName === 'INPUT' || t.tagName === 'SELECT' || t.tagName === 'TEXTAREA') && t !== grid;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key;
    const lk = k.length === 1 ? k.toLowerCase() : k;
    // Raccourcis valables partout
    if (ctrl && lk === 's') { e.preventDefault(); saveSheet(e.shiftKey); return; }
    if (ctrl && lk === 'o') { e.preventDefault(); openSheet(); return; }
    if (ctrl && lk === 'n') { e.preventDefault(); newSheet(); return; }
    if (ctrl && lk === 'f') { e.preventDefault(); openFind(false); return; }
    if (ctrl && lk === 'h') { e.preventDefault(); openFind(true); return; }
    // Ctrl+Z / Ctrl+Y quand le focus est sur une liste ou un bouton de la barre d'outils (taille,
    // format, couleur…) : on annule dans la feuille. Seuls les vrais champs de texte gardent le leur.
    const histKey = ctrl && window.EdnidHistorique.shortcut(e);
    const textField = t && (t.tagName === 'TEXTAREA' || (t.tagName === 'INPUT' && /^(text|search|number|email|url|tel|password|)$/i.test(t.type)));
    if (histKey && !textField) { e.preventDefault(); if (histKey === 'undo') undo(); else redo(); return; }
    if (inField) {
      if (t === $('formulaInput') && !state.editing) return; // la barre de formule démarre l'édition à la saisie
      return;
    }
    if (!menuEl.hidden || !pop.hidden) { if (k === 'Escape') { closeMenu(); closePopover(); } return; }
    const { col, row } = state.active;
    const sh = sheet();
    if (ctrl) {
      if (lk === 'z' && !e.shiftKey) { e.preventDefault(); undo(); }
      else if (lk === 'y' || (lk === 'z' && e.shiftKey)) { e.preventDefault(); redo(); }
      else if (lk === 'c') { e.preventDefault(); copySelection(false); }
      else if (lk === 'x') { e.preventDefault(); copySelection(true); }
      else if (lk === 'v') { e.preventDefault(); paste(e.shiftKey); }
      else if (lk === 'b' || lk === 'g') { e.preventDefault(); toggleFlag('b'); }
      else if (lk === 'i') { e.preventDefault(); toggleFlag('i'); }
      else if (lk === 'u') { e.preventDefault(); toggleFlag('u'); }
      else if (lk === '5' || e.code === 'Digit5') { e.preventDefault(); toggleFlag('s'); }
      else if (lk === 'a') {
        e.preventDefault();
        const reg = currentRegion(col, row);
        const s = selectionRect();
        if (isMulti(reg) && !(s.c1 === reg.c1 && s.c2 === reg.c2 && s.r1 === reg.r1 && s.r2 === reg.r2)) selectRect(reg, false);
        else selectRect({ c1: 0, r1: 0, c2: sh.cols - 1, r2: sh.rows - 1 }, false);
      }
      else if (lk === 'd') { e.preventDefault(); fillDownRight('down'); }
      else if (lk === 'r') { e.preventDefault(); fillDownRight('right'); }
      else if (lk === 'l' && e.shiftKey) { e.preventDefault(); toggleFilter(); }
      else if (k === ';' || e.code === 'Comma') { e.preventDefault(); const d = new Date(); writeCell(col, row, `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`); }
      else if (k === '+' || k === '=' || e.code === 'NumpadAdd') { e.preventDefault(); const s = selectionRect(); if (fullCols(s)) insertCols(true); else insertRows(true); }
      else if (k === '-' || e.code === 'NumpadSubtract') { e.preventDefault(); const s = selectionRect(); if (fullCols(s)) deleteCols(); else deleteRows(); }
      else if (k === 'PageDown') { e.preventDefault(); switchSheet(wb.active + 1); }
      else if (k === 'PageUp') { e.preventDefault(); switchSheet(wb.active - 1); }
      else if (k === 'Home') { e.preventDefault(); setActive(0, 0, e.shiftKey); }
      else if (k === 'End') { e.preventDefault(); const u = usedSize(sh); setActive(Math.max(0, u.cols - 1), Math.max(0, u.rows - 1), e.shiftKey); }
      else if (k === ' ') { e.preventDefault(); const s = selectionRect(); selectRect({ c1: s.c1, c2: s.c2, r1: 0, r2: sh.rows - 1 }, false); }
      else if (k.startsWith('Arrow')) {
        e.preventDefault();
        const d = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] }[k];
        const p = jump(col, row, d[0], d[1]);
        setActive(p.c, p.r, e.shiftKey);
      }
      return;
    }
    if (e.altKey && (k === '=' || e.code === 'Equal')) { e.preventDefault(); autoSum(); return; }
    if (e.shiftKey && k === 'F11') { e.preventDefault(); addSheet(); return; }
    if (e.shiftKey && k === ' ') { e.preventDefault(); const s = selectionRect(); selectRect({ c1: 0, c2: sh.cols - 1, r1: s.r1, r2: s.r2 }, false); return; }
    const hidden = hiddenRows(sh);
    const stepRow = (r, d) => { let n = r + d; while (hidden.has(n) && n > 0 && n < sh.rows - 1) n += d; return n; };
    const moves = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] };
    if (moves[k]) {
      e.preventDefault();
      const [dc, dr] = moves[k];
      setActive(col + dc, dr ? stepRow(row, dr) : row, e.shiftKey);
      return;
    }
    if (k === 'PageDown' || k === 'PageUp') {
      e.preventDefault();
      const n = Math.max(5, Math.floor(wrap.clientHeight / (DEFAULT_H * state.zoom)) - 2);
      setActive(col, row + (k === 'PageDown' ? n : -n), e.shiftKey);
      return;
    }
    if (k === 'Home') { e.preventDefault(); setActive(0, row, e.shiftKey); return; }
    if (k === 'Enter') { e.preventDefault(); setActive(col, stepRow(row, e.shiftKey ? -1 : 1), false); return; }
    if (k === 'Tab') { e.preventDefault(); setActive(col + (e.shiftKey ? -1 : 1), row, false); return; }
    if (k === 'F2') { e.preventDefault(); startEdit(); return; }
    if (k === 'Escape') { if (state.clip) { state.clip = null; updateCopyMarks(); } $('findBar').hidden = true; return; }
    if (k === 'Delete' || k === 'Backspace') {
      e.preventDefault();
      if (k === 'Backspace' && !isMulti(selectionRect())) { startEdit(''); return; }
      clearSelection('content');
      return;
    }
    if (k.length === 1 && !e.altKey) { e.preventDefault(); startEdit(k); state.editing && (state.editing.typed = true); }
  });

  // Barre de formule : on y édite la cellule active
  const fi = $('formulaInput');
  fi.addEventListener('focus', () => { if (!state.editing) startEdit(undefined, 'bar'); });
  fi.addEventListener('blur', () => {
    setTimeout(() => {
      const ed = state.editing;
      if (ed && ed.where === 'bar' && document.activeElement !== fi && !drag) commitEdit(true);
    }, 0);
  });
  // Éditeur dans la cellule : quitter le champ valide la saisie (sauf clic de référence)
  document.addEventListener('focusout', (e) => {
    const ed = state.editing;
    if (!ed || ed.where !== 'cell' || e.target !== ed.input) return;
    setTimeout(() => {
      if (state.editing === ed && document.activeElement !== ed.input && !drag) commitEdit(true);
    }, 0);
  });
  $('nameBox').addEventListener('keydown', (e) => {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const v = e.target.value.trim().toUpperCase();
    const [a, b] = v.split(':');
    const p = F.parseAddress(a), q = b ? F.parseAddress(b) : p;
    if (!p || !q) return toast('Adresse inconnue (ex. B7 ou A1:C5).', 'error');
    ensureSize(Math.max(p.row, q.row) + 20, Math.max(p.col, q.col) + 5);
    selectRect({ c1: Math.min(p.col, q.col), r1: Math.min(p.row, q.row), c2: Math.max(p.col, q.col), r2: Math.max(p.row, q.row) });
    state.active = { col: p.col, row: p.row };
    state.anchor = b ? { col: q.col, row: q.row } : null;
    updateSelectionView();
    grid.focus({ preventScroll: true });
  });
  $('nameBox').addEventListener('focus', (e) => e.target.select());
  $('fxLabel').addEventListener('click', insertFunction);

  // ------------------------------------------------------------ fichiers
  // Nettoie une feuille lue depuis un fichier
  function sanitizeSheet(s, i) {
    const out = newSheetData(String(s && s.name ? s.name : 'Feuil' + (i + 1)).slice(0, 31));
    for (const [a, c] of Object.entries((s && s.cells) || {})) {
      const p = F.parseAddress(a);
      if (!p || p.row >= MAX_ROWS || p.col >= MAX_COLS || !c || typeof c !== 'object') continue;
      const cell = { raw: String(c.raw ?? '').slice(0, 32000) };
      for (const k of ['b', 'i', 'u', 's', 'bd', 'wrap']) if (c[k] === true) cell[k] = true;
      for (const k of ['color', 'bg']) if (/^#[0-9a-f]{6}$/i.test(c[k] || '')) cell[k] = c[k];
      if (['left', 'center', 'right'].includes(c.align)) cell.align = c.align;
      if (['number', 'currency', 'percent', 'date', 'datetime', 'time', 'longdate', 'scientific', 'text'].includes(c.fmt)) cell.fmt = c.fmt;
      if (Number.isInteger(c.dec) && c.dec >= 0 && c.dec <= 15) cell.dec = c.dec;
      if (typeof c.fs === 'number' && c.fs >= 6 && c.fs <= 72) cell.fs = Math.round(c.fs);
      out.cells[a.toUpperCase()] = cell;
      out.rows = Math.max(out.rows, p.row + 50);
      out.cols = Math.max(out.cols, p.col + 2);
    }
    const sizes = (o, min, max) => Object.fromEntries(Object.entries(o || {}).filter(([k, v]) => /^\d+$/.test(k) && +k < MAX_COLS * 20 && typeof v === 'number' && v >= min && v <= max).map(([k, v]) => [k, Math.round(v)]));
    out.colW = sizes(s && s.colW, MIN_W, 1200);
    out.rowH = sizes(s && s.rowH, MIN_H, 600);
    if (s && Number.isInteger(s.rows)) out.rows = Math.min(MAX_ROWS, Math.max(out.rows, s.rows));
    if (s && Number.isInteger(s.cols)) out.cols = Math.min(MAX_COLS, Math.max(out.cols, s.cols));
    out.cols = Math.min(out.cols, MAX_COLS);
    out.rows = Math.min(out.rows, MAX_ROWS, Math.max(DEFAULT_ROWS, Math.floor(MAX_CELLS / out.cols)));
    const f = s && s.filter;
    if (f && [f.c1, f.c2, f.r1, f.r2].every((x) => Number.isInteger(x) && x >= 0)) {
      const cols = {};
      for (const [k, v] of Object.entries(f.cols || {})) if (Array.isArray(v)) cols[k] = v.map(String);
      out.filter = { c1: f.c1, c2: f.c2, r1: f.r1, r2: f.r2, cols };
    }
    out.freeze = !!(s && s.freeze);
    out.freezeCol = !!(s && s.freezeCol);
    return out;
  }
  function workbookFromData(data) {
    let sheets;
    if (Array.isArray(data.sheets)) sheets = data.sheets.map(sanitizeSheet);
    else sheets = [sanitizeSheet({ name: 'Feuil1', cells: data.cells }, 0)]; // classeurs 1.0 : une seule feuille
    if (!sheets.length) sheets = [newSheetData('Feuil1')];
    // Noms uniques
    const seen = new Set();
    for (const s of sheets) { let n = s.name || 'Feuille', k = 2; while (seen.has(n.toLowerCase())) n = `${s.name} (${k++})`; s.name = n; seen.add(n.toLowerCase()); }
    return { title: String(data.title || '').slice(0, 120), sheets, active: Math.max(0, Math.min(sheets.length - 1, data.active | 0)) };
  }
  function toSheetJson() {
    const sheets = wb.sheets.map((s) => {
      const cells = {};
      for (const [a, c] of Object.entries(s.cells)) if (c.raw !== '' || hasStyle(c)) cells[a] = c;
      return { name: s.name, cells, colW: s.colW, rowH: s.rowH, rows: s.rows, cols: s.cols, filter: s.filter, freeze: s.freeze, freezeCol: s.freezeCol };
    });
    return JSON.stringify({ format: FORMAT, version: 2, title: wb.title, active: wb.active, sheets });
  }
  // Classeur pour l'export Excel : contenu, valeurs calculées (affichées sans recalcul) et mise en forme
  function toExcelModel() {
    recalc();
    return {
      sheets: wb.sheets.map((s) => {
        const cells = {};
        for (const [a, c] of Object.entries(s.cells)) {
          const v = state.values.get(keyOf(s.name, a));
          cells[a] = { ...c, value: v instanceof F.CellError ? { error: v.code === '#VALEUR!' ? '#VALUE!' : v.code === '#NOM?' ? '#NAME?' : v.code === '#NOMBRE!' ? '#NUM!' : v.code === '#CYCLE!' ? '#REF!' : v.code } : v };
        }
        return { name: s.name, cells, colW: s.colW, rowH: s.rowH, filter: s.filter, freeze: s.freeze, freezeCol: s.freezeCol };
      }),
    };
  }

  function loadWorkbook(data, path) {
    wb.title = data.title;
    wb.sheets = data.sheets;
    wb.active = data.active || 0;
    state.path = path || null;
    state.undo = []; state.redo = []; state.clip = null;
    updateUndoButtons();
    $('sheetTitle').value = wb.title;
    $('fileState').textContent = path || 'Nouveau classeur';
    setDirty(false);
    state.active = { col: 0, row: 0 };
    state.anchor = null;
    buildGrid();
    renderTabs();
    render();
    wrap.scrollTop = 0; wrap.scrollLeft = 0;
  }

  // Boîte intégrée « modifications non enregistrées » (confirm() n'est pas utilisé dans l'appli).
  // Renvoie 'save', 'discard' ou 'cancel'.
  let asking = false;
  function askUnsaved() {
    return new Promise((resolve) => {
      asking = true;
      const box = $('unsaved');
      const btnSave = $('unsavedSave');
      const btnDiscard = $('unsavedDiscard');
      const btnCancel = $('unsavedCancel');
      box.hidden = false;
      btnSave.focus();
      const finish = (choice) => {
        box.hidden = true;
        asking = false;
        btnSave.removeEventListener('click', onSave);
        btnDiscard.removeEventListener('click', onDiscard);
        btnCancel.removeEventListener('click', onCancel);
        document.removeEventListener('keydown', onKey, true);
        resolve(choice);
      };
      const onSave = () => finish('save');
      const onDiscard = () => finish('discard');
      const onCancel = () => finish('cancel');
      const onKey = (e) => { if (e.key === 'Escape') { e.preventDefault(); finish('cancel'); } };
      btnSave.addEventListener('click', onSave);
      btnDiscard.addEventListener('click', onDiscard);
      btnCancel.addEventListener('click', onCancel);
      document.addEventListener('keydown', onKey, true);
    });
  }

  // Vrai si l'on peut continuer (classeur sans modification, enregistré, ou abandonné volontairement)
  async function confirmDiscard() {
    if (state.editing) commitEdit(true);
    if (asking) return false;
    if (!state.dirty) return true;
    const choice = await askUnsaved();
    if (choice === 'cancel') return false;
    if (choice === 'save') return saveSheet(false);
    // Abandon volontaire : on efface le brouillon pour qu'il ne revienne pas au prochain lancement
    try { await window.app.writeStore(DRAFT, ''); } catch { /* */ }
    return true;
  }

  async function newSheet() {
    if (!(await confirmDiscard())) return;
    loadWorkbook({ title: '', sheets: [newSheetData('Feuil1')], active: 0 }, null);
  }

  async function openSheet(file) {
    if (!file && !(await confirmDiscard())) return;
    let f;
    try { f = await window.app.openSheet(file || null); } catch (e) { toast('Impossible d’ouvrir ce fichier : ' + (e.message || e), 'error'); return; }
    if (!f) return;
    openFromFile(f);
  }

  function openFromFile(f) {
    try {
      if (f.workbook) {
        const data = workbookFromData({ title: f.name.replace(/\.xls[xm]$/i, ''), sheets: f.workbook.sheets });
        loadWorkbook(data, /\.xlsx$/i.test(f.path) ? f.path : null);
        rememberRecent(f.path, data.title);
        toast('Classeur Excel ouvert. Enregistrer le garde en .xlsx ; « Enregistrer sous » propose aussi le format .esheet.');
      } else if (/\.(csv|txt)$/i.test(f.name)) {
        const rows = parseCsv(f.text);
        const sh = newSheetData(f.name.replace(/\.(csv|txt)$/i, '').slice(0, 31) || 'Feuil1');
        rows.forEach((cols, r) => cols.forEach((v, c) => {
          if (v === '' || c >= MAX_COLS || r >= MAX_ROWS) return;
          sh.cells[addr(c, r)] = { raw: v };
          const p = F.parseInput(v);
          if (p.fmt && p.fmt !== 'percent' && p.fmt !== 'currency') sh.cells[addr(c, r)].fmt = p.fmt;
          sh.rows = Math.max(sh.rows, r + 50);
          sh.cols = Math.max(sh.cols, c + 2);
        }));
        loadWorkbook({ title: f.name.replace(/\.(csv|txt)$/i, ''), sheets: [sh], active: 0 }, null);
        toast('CSV importé. Enregistre-le en .esheet ou .xlsx pour garder formules et mise en forme.');
      } else {
        const data = JSON.parse(f.text);
        if (data.format !== FORMAT) throw new Error('pas un classeur Ednid Sheets');
        const w = workbookFromData(data);
        loadWorkbook(w, f.path);
        rememberRecent(f.path, w.title || f.name);
        toast('Classeur ouvert.');
      }
    } catch (e) {
      toast('Impossible d’ouvrir ce fichier : ' + (e.message || e), 'error');
    }
  }

  async function saveSheet(saveAs, format) {
    if (state.editing) commitEdit(true);
    const name = wb.title || 'Sans titre';
    try {
      const target = await window.app.saveSheet({
        path: format ? null : state.path,
        saveAs: saveAs || !!format,
        format: format || (state.path && /\.xlsx$/i.test(state.path) ? 'xlsx' : 'esheet'),
        defaultName: name,
        esheet: toSheetJson(),
        model: toExcelModel(),
      });
      if (!target) return false;
      if (format === 'xlsx' && state.path && !saveAs) { toast('Exporté en Excel : ' + target); return true; }
      state.path = target;
      $('fileState').textContent = target;
      setDirty(false);
      rememberRecent(target, wb.title || 'Sans titre');
      try { await window.app.writeStore(DRAFT, ''); } catch { /* */ }
      toast(/\.xlsx$/i.test(target) ? 'Enregistré au format Excel.' : 'Enregistré.');
      return true;
    } catch (e) {
      toast('Enregistrement impossible : ' + (e.message || e), 'error');
      return false;
    }
  }

  // CSV : détection du séparateur (« ; » à la française, sinon « , » ou tabulation)
  function parseCsv(text) {
    text = text.replace(/^﻿/, '');
    const first = text.split(/\r?\n/)[0] || '';
    const count = (ch) => first.split(ch).length - 1;
    const sep = count('\t') > count(';') && count('\t') > count(',') ? '\t' : count(';') >= count(',') ? ';' : ',';
    const rows = [];
    let row = [], field = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) {
        if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
        else if (ch === '"') q = false;
        else field += ch;
      } else if (ch === '"') q = true;
      else if (ch === sep) { row.push(field); field = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(field); rows.push(row); row = []; field = '';
      } else field += ch;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    // Sépararateur « , » : les nombres anglais (1.5) deviennent français (1,5)
    if (sep === ',') return rows.map((r) => r.map((v) => (/^-?\d+\.\d+$/.test(v) ? v.replace('.', ',') : v)));
    return rows;
  }

  async function exportCsv() {
    const u = usedSize(sheet());
    const lines = [];
    for (let r = 0; r < u.rows; r++) {
      const cols = [];
      for (let c = 0; c < u.cols; c++) {
        const v = valueAt(c, r);
        const cell = cellOf(addr(c, r));
        // Nombres sans séparateur de milliers ni symbole : Excel les relit comme des nombres
        let t = typeof v === 'number' && !(cell && ['date', 'datetime', 'time', 'longdate', 'text'].includes(cell.fmt)) ? F.formatNumber(v).replace('.', ',') : display(v, cell);
        if (typeof v === 'number' && cell && cell.fmt === 'longdate') t = F.formatValue(v, 'date');
        cols.push(/[";\n\r]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
      }
      lines.push(cols.join(';'));
    }
    const name = (wb.title || 'Sans titre') + (wb.sheets.length > 1 ? ' - ' + sheet().name : '');
    const r = await window.app.save({
      title: 'Exporter en CSV', defaultPath: name + '.csv',
      filters: [{ name: 'CSV', extensions: ['csv'] }], content: '﻿' + lines.join('\r\n'),
    });
    if (r) toast(`Feuille « ${sheet().name} » exportée en CSV (séparateur « ; », compatible Excel).`);
  }

  async function exportPdf() {
    const sh = sheet();
    const u = usedSize(sh);
    if (!u.rows) return toast('La feuille est vide.', 'error');
    let html = '<table>';
    if (wb.title) html = `<h1>${esc(wb.title)}</h1>` + html;
    html += '<colgroup>' + range(0, u.cols - 1).map((c) => `<col style="width:${colW(c)}px">`).join('') + '</colgroup>';
    for (let r = 0; r < u.rows; r++) {
      html += '<tr>';
      for (let c = 0; c < u.cols; c++) {
        const cell = cellOf(addr(c, r));
        const v = valueAt(c, r);
        const st = [];
        if (cell) {
          if (cell.b) st.push('font-weight:700');
          if (cell.i) st.push('font-style:italic');
          if (cell.u || cell.s) st.push(`text-decoration:${cell.u ? 'underline' : ''} ${cell.s ? 'line-through' : ''}`);
          if (cell.color) st.push('color:' + cell.color);
          if (cell.bg) st.push('background:' + cell.bg);
          if (cell.fs) st.push(`font-size:${cell.fs}pt`);
          if (cell.bd) st.push('border:1px solid #888');
          if (cell.wrap) st.push('white-space:normal');
        }
        st.push('text-align:' + ((cell && cell.align) || (typeof v === 'number' ? 'right' : 'left')));
        html += `<td style="${st.join(';')}">${esc(cell ? display(v, cell) : '')}</td>`;
      }
      html += '</tr>';
    }
    html += '</table>';
    const doc = `<!doctype html><html lang="fr"><head><meta charset="utf-8"><style>
      body{font-family:"Segoe UI",Arial,sans-serif;font-size:10pt;color:#111;margin:0}
      h1{font-size:15pt;margin:0 0 10px}
      table{border-collapse:collapse;table-layout:fixed}
      td{padding:2px 5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;border:1px solid #e2e2e2}
    </style></head><body>${html}</body></html>`;
    const r = await window.app.exportPdf({ html: doc, defaultName: (wb.title || 'Sans titre') + (wb.sheets.length > 1 ? ' - ' + sh.name : '') });
    if (r) toast('Exporté en PDF.');
  }

  // Brouillon automatique et « Reprendre »
  let draftTimer = null;
  function scheduleDraft() {
    clearTimeout(draftTimer);
    draftTimer = setTimeout(() => window.app.writeStore(DRAFT, JSON.stringify({ ...JSON.parse(toSheetJson()), path: state.path })).catch(() => {}), 1500);
  }
  async function restoreDraft() {
    try {
      const text = await window.app.readStore(DRAFT);
      if (!text) return;
      const data = JSON.parse(text);
      if (data.format !== FORMAT) return;
      loadWorkbook(workbookFromData(data), typeof data.path === 'string' ? data.path : null);
      setDirty(true);
      toast('Ton dernier brouillon est revenu.');
    } catch { /* */ }
  }
  async function rememberRecent(file, title) {
    if (!file || !window.ednid?.resume) return;
    try {
      window.ednid.resume({ title, subtitle: 'Classeur Ednid Sheets', resume: 'file:' + file });
      const list = JSON.parse((await window.app.readStore(RECENT)) || '[]');
      await window.app.writeStore(RECENT, JSON.stringify([{ path: file, title, at: Date.now() }, ...list.filter((r) => r.path !== file)].slice(0, 10)));
    } catch { /* */ }
  }
  async function openResume(token) {
    if (typeof token !== 'string' || !token.startsWith('file:') || !/\.(esheet|xlsx)$/i.test(token.slice(5))) return;
    if (state.dirty && !(await confirmDiscard())) return;
    await openSheet(token.slice(5));
  }

  // ------------------------------------------------------------ boutons
  document.querySelectorAll('.toolbar button, .menu button').forEach((b) => b.addEventListener('mousedown', (e) => {
    // Les boutons ne prennent pas le focus : la saisie en cours reste active
    if (!state.editing) e.preventDefault();
  }));
  const on = (id, fn) => $(id).addEventListener('click', fn);
  on('btnNew', newSheet);
  on('btnOpen', () => openSheet());
  on('btnSave', () => saveSheet(false));
  on('btnSaveAs', () => saveSheet(true));
  on('btnExport', (e) => menuUnder(e.currentTarget, [
    { label: 'Excel (.xlsx)…', run: () => saveSheet(false, 'xlsx') },
    { label: 'CSV (feuille active)…', run: exportCsv },
    { label: 'PDF (feuille active)…', run: exportPdf },
  ]));
  on('btnUndo', undo);
  on('btnRedo', redo);
  on('btnBold', () => toggleFlag('b'));
  on('btnItalic', () => toggleFlag('i'));
  on('btnUnderline', () => toggleFlag('u'));
  on('btnStrike', () => toggleFlag('s'));
  on('btnBorders', () => toggleFlag('bd'));
  on('btnWrap', () => toggleFlag('wrap'));
  on('btnColor', (e) => openPalette(e.currentTarget, 'color'));
  on('btnFill', (e) => openPalette(e.currentTarget, 'fill'));
  on('btnAlignL', () => setAlign('left'));
  on('btnAlignC', () => setAlign('center'));
  on('btnAlignR', () => setAlign('right'));
  $('selFormat').addEventListener('change', (e) => { setFormat(e.target.value || undefined, undefined); grid.focus({ preventScroll: true }); });
  $('selFontSize').addEventListener('change', (e) => { const n = +e.target.value; applyStyle((c) => { c.fs = n === 11 ? undefined : n; }); grid.focus({ preventScroll: true }); });
  on('btnCurrency', () => setFormat('currency', 2));
  on('btnPercent', () => setFormat('percent', 0));
  on('btnThousands', () => setFormat('number', activeCell().dec ?? 2));
  on('btnDecPlus', () => changeDecimals(1));
  on('btnDecMinus', () => changeDecimals(-1));
  on('btnInsert', (e) => menuUnder(e.currentTarget, [
    { label: 'Lignes au-dessus', key: 'Ctrl++', run: () => insertRows(true) },
    { label: 'Lignes en dessous', run: () => insertRows(false) },
    { label: 'Colonnes à gauche', run: () => insertCols(true) },
    { label: 'Colonnes à droite', run: () => insertCols(false) },
    '-',
    { label: 'Nouvelle feuille', key: 'Maj+F11', run: addSheet },
  ]));
  on('btnDelete', (e) => menuUnder(e.currentTarget, [
    { label: 'Supprimer les lignes', key: 'Ctrl+-', run: deleteRows },
    { label: 'Supprimer les colonnes', run: deleteCols },
    '-',
    { label: 'Supprimer la feuille', disabled: wb.sheets.length === 1, run: () => deleteSheet(wb.active) },
  ]));
  on('btnSum', (e) => {
    const r = e.currentTarget.getBoundingClientRect();
    if (e.clientX > r.right - 16) {
      menuUnder(e.currentTarget, [
        { label: 'Somme', run: () => autoSum('SOMME') },
        { label: 'Moyenne', run: () => autoSum('MOYENNE') },
        { label: 'Nombre (NB)', run: () => autoSum('NB') },
        { label: 'Max', run: () => autoSum('MAX') },
        { label: 'Min', run: () => autoSum('MIN') },
        '-',
        { label: 'Autres fonctions…', run: insertFunction },
      ]);
    } else autoSum('SOMME');
  });
  on('btnFx', insertFunction);
  on('btnSortAsc', () => quickSort(true));
  on('btnSortDesc', () => quickSort(false));
  on('btnSortCustom', customSort);
  on('btnFilter', toggleFilter);
  on('btnFreeze', (e) => menuUnder(e.currentTarget, [
    { label: (sheet().freeze ? '✓ ' : '') + 'Figer la première ligne', run: () => mutate(() => { sheet().freeze = !sheet().freeze; }, { rebuild: true }) },
    { label: (sheet().freezeCol ? '✓ ' : '') + 'Figer la première colonne', run: () => mutate(() => { sheet().freezeCol = !sheet().freezeCol; }, { rebuild: true }) },
  ]));
  on('btnFind', () => openFind(true));
  on('findNext', findNext);
  on('replaceOne', replaceOne);
  on('replaceAll', replaceAll);
  on('findClose', () => { $('findBar').hidden = true; grid.focus({ preventScroll: true }); });
  $('findText').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); findNext(); } if (e.key === 'Escape') { $('findBar').hidden = true; grid.focus(); } });
  $('replaceText').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); replaceOne(); } if (e.key === 'Escape') { $('findBar').hidden = true; grid.focus(); } });
  $('sheetTitle').addEventListener('input', (e) => { wb.title = e.target.value; setDirty(true); scheduleDraft(); });
  $('selZoom').addEventListener('change', (e) => {
    state.zoom = +e.target.value || 1;
    grid.style.zoom = state.zoom;
    window.app.writeStore('sheets-reglages.json', JSON.stringify({ zoom: state.zoom })).catch(() => {});
    grid.focus({ preventScroll: true });
  });
  wrap.addEventListener('wheel', (e) => {
    if (!e.ctrlKey) return;
    e.preventDefault();
    const steps = [0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 2];
    let i = steps.indexOf(state.zoom); if (i < 0) i = 3;
    i = Math.max(0, Math.min(steps.length - 1, i + (e.deltaY < 0 ? 1 : -1)));
    $('selZoom').value = String(steps[i]);
    $('selZoom').dispatchEvent(new Event('change'));
  }, { passive: false });

  // ------------------------------------------------------------ démarrage
  (async function init() {
    buildGrid();
    renderTabs();
    await window.EdnidUI?.init({ accentVars: ['--accent'], softVar: '--accent-soft', accountEl: $('ednidAccount') });
    window.ednid?.on('resume-open', openResume);
    // Fermer la fenêtre : on demande confirmation si le classeur n'est pas enregistré
    window.app.onCloseRequest(async () => {
      if (await confirmDiscard()) window.app.closeNow();
    });
    try {
      const st = JSON.parse((await window.app.readStore('sheets-reglages.json')) || '{}');
      if (st.zoom) { state.zoom = st.zoom; grid.style.zoom = st.zoom; $('selZoom').value = String(st.zoom); }
    } catch { /* */ }
    try { await openResume(await window.ednid?.takeResume()); } catch { /* */ }
    if (!state.path && wb.sheets.length === 1 && !Object.keys(sheet().cells).length) await restoreDraft();
    render();
    grid.focus({ preventScroll: true });
  })();
})();
