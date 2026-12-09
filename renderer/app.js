'use strict';
// Ednid Sheets : tableur. Fichier .esheet (JSON) ; import et export CSV.
(function () {
  const F = window.Formulas;
  const $ = (id) => document.getElementById(id);
  const FORMAT = 'ednid-sheets';
  const COLS = 26;     // A … Z
  const ROWS = 200;
  const DRAFT = 'sheets-brouillon.json';
  const RECENT = 'sheets-recent.json';

  const state = {
    title: '',
    cells: {},          // 'A1' -> { raw, b, align }
    active: { col: 0, row: 0 },
    anchor: null,       // début de sélection (shift / glisser)
    editing: false,
    dirty: false,
    path: null,
    values: new Map(),  // valeurs calculées
  };

  // ------------------------------------------------------------ utilitaires
  let toastTimer = null;
  function toast(msg, kind) {
    let el = document.querySelector('.toast');
    if (!el) { el = document.createElement('div'); el.className = 'toast'; document.body.appendChild(el); }
    el.className = 'toast' + (kind === 'error' ? ' error' : '');
    el.textContent = msg;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.remove(), 3500);
  }
  const addr = (c, r) => F.addressOf(c, r);
  const cellOf = (a) => state.cells[a] || null;
  const rawOf = (a) => (state.cells[a] ? state.cells[a].raw : '');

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
  const inSelection = (c, r) => { const s = selectionRect(); return c >= s.c1 && c <= s.c2 && r >= s.r1 && r <= s.r2; };
  const rangeAddr = (s) => `${addr(s.c1, s.r1)}:${addr(s.c2, s.r2)}`;

  // Affichage à la française : virgule décimale, booléens en VRAI/FAUX
  function display(v) {
    if (v instanceof F.CellError) return v.code;
    if (typeof v === 'number') return F.formatNumber(v).replace('.', ',');
    if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
    return v === undefined || v === null ? '' : String(v);
  }

  // ------------------------------------------------------------ calcul
  function recalc() {
    const memo = new Map();
    const get = (a) => rawOf(a);
    state.values = memo;
    for (const a of Object.keys(state.cells)) {
      if (memo.has(a)) continue;
      const raw = rawOf(a);
      memo.set(a, F.evaluateRaw(raw, get, memo, new Set([a])));
    }
  }
  const valueOf = (a) => {
    if (state.values.has(a)) return state.values.get(a);
    return F.evaluateRaw(rawOf(a), rawOf, state.values, new Set([a]));
  };

  // ------------------------------------------------------------ grille
  const grid = $('grid');
  function buildGrid() {
    const thead = document.createElement('thead');
    const hr = document.createElement('tr');
    hr.appendChild(document.createElement('th')).className = 'corner';
    for (let c = 0; c < COLS; c++) {
      const th = document.createElement('th');
      th.textContent = F.indexToCol(c);
      th.dataset.col = c;
      hr.appendChild(th);
    }
    thead.appendChild(hr);
    const tbody = document.createElement('tbody');
    for (let r = 0; r < ROWS; r++) {
      const tr = document.createElement('tr');
      const rh = document.createElement('th');
      rh.textContent = r + 1;
      rh.className = 'rowh';
      tr.appendChild(rh);
      for (let c = 0; c < COLS; c++) {
        const td = document.createElement('td');
        td.dataset.c = c;
        td.dataset.r = r;
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    grid.replaceChildren(thead, tbody);
  }

  function paintCell(td) {
    const c = +td.dataset.c, r = +td.dataset.r;
    const a = addr(c, r);
    const cell = cellOf(a);
    const v = state.values.get(a);
    const text = display(v);
    td.textContent = text;
    td.classList.toggle('bold', !!(cell && cell.b));
    const isNum = typeof v === 'number';
    const align = (cell && cell.align) || (isNum ? 'right' : typeof v === 'boolean' ? 'center' : (v instanceof F.CellError ? 'center' : 'left'));
    td.style.textAlign = align;
    td.classList.toggle('error', v instanceof F.CellError);
    td.classList.toggle('formula', !!(cell && String(cell.raw).startsWith('=')));
  }

  function render() {
    recalc();
    for (const td of grid.querySelectorAll('td')) {
      if (td.querySelector('input')) continue; // cellule en cours de saisie : on n'y touche pas
      paintCell(td);
    }
    updateSelectionView();
    updateFormulaBar();
    updateStatus();
  }

  function cellEl(c, r) {
    return grid.querySelector(`td[data-c="${c}"][data-r="${r}"]`);
  }

  function updateSelectionView() {
    for (const td of grid.querySelectorAll('td.sel, td.active, td.in-range')) td.classList.remove('sel', 'active', 'in-range');
    for (const th of grid.querySelectorAll('th.colh-sel')) th.classList.remove('colh-sel');
    const s = selectionRect();
    const multi = s.c1 !== s.c2 || s.r1 !== s.r2;
    for (let r = s.r1; r <= s.r2; r++) {
      for (let c = s.c1; c <= s.c2; c++) {
        const td = cellEl(c, r);
        if (td) td.classList.add(multi ? 'sel' : 'in-range');
      }
    }
    const act = cellEl(state.active.col, state.active.row);
    if (act) act.classList.add('active');
    $('nameBox').value = addr(state.active.col, state.active.row);
    const ac = grid.querySelector(`th[data-col="${state.active.col}"]`);
    if (ac) ac.classList.add('colh-sel');
    scrollIntoViewIfNeeded(act);
  }

  function scrollIntoViewIfNeeded(el) {
    if (!el) return;
    const wrap = $('gridWrap');
    const r = el.getBoundingClientRect();
    const w = wrap.getBoundingClientRect();
    if (r.bottom > w.bottom) wrap.scrollTop += r.bottom - w.bottom + 8;
    if (r.top < w.top + 30) wrap.scrollTop -= w.top + 30 - r.top + 8;
    if (r.right > w.right) wrap.scrollLeft += r.right - w.right + 8;
    if (r.left < w.left + 40) wrap.scrollLeft -= w.left + 40 - r.left + 8;
  }

  function updateStatus() {
    const s = selectionRect();
    const nums = [];
    let count = 0;
    for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
      const v = state.values.get(addr(c, r));
      if (v !== undefined && v !== '') count++;
      if (typeof v === 'number') nums.push(v);
    }
    const multi = s.c1 !== s.c2 || s.r1 !== s.r2;
    if (multi && nums.length) {
      const sum = nums.reduce((a, b) => a + b, 0);
      $('stats').textContent = `Somme ${display(sum)} · Moyenne ${display(sum / nums.length)} · Nombre ${nums.length} · ${count} cellule${count > 1 ? 's' : ''} non vide${count > 1 ? 's' : ''}`;
    } else {
      $('stats').textContent = multi ? `${count} cellule${count > 1 ? 's' : ''} non vide${count > 1 ? 's' : ''}` : '';
    }
    $('rangeInfo').textContent = multi ? rangeAddr(s) : '';
  }

  function updateFormulaBar() {
    if (state.editing) return;
    $('formulaInput').value = rawOf(addr(state.active.col, state.active.row));
  }

  // ------------------------------------------------------------ sélection et saisie
  function setActive(c, r, extend) {
    if (state.editing) commitEdit(false);
    c = Math.max(0, Math.min(COLS - 1, c));
    r = Math.max(0, Math.min(ROWS - 1, r));
    if (extend) { if (!state.anchor) state.anchor = { ...state.active }; }
    else state.anchor = null;
    state.active = { col: c, row: r };
    updateSelectionView();
    updateFormulaBar();
    updateStatus();
  }

  function startEdit(initial) {
    const td = cellEl(state.active.col, state.active.row);
    if (!td) return;
    state.editing = true;
    const input = document.createElement('input');
    input.className = 'cell-editor';
    input.value = initial !== undefined ? initial : rawOf(addr(state.active.col, state.active.row));
    td.replaceChildren(input);
    td.classList.add('editing');
    input.focus();
    if (initial === undefined) input.select(); else input.setSelectionRange(input.value.length, input.value.length);
    input.addEventListener('input', () => { $('formulaInput').value = input.value; });
    input.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); commitEdit(true, e.shiftKey ? -1 : 1, 0); }
      else if (e.key === 'Tab') { e.preventDefault(); commitEdit(true, 0, e.shiftKey ? -1 : 1); }
      else if (e.key === 'Escape') { e.preventDefault(); commitEdit(false); }
      else if (e.key === 'ArrowUp' && !e.shiftKey && input.value.startsWith('=') === false) { e.preventDefault(); commitEdit(true, -1, 0); }
      else if (e.key === 'ArrowDown' && !input.value.startsWith('=')) { e.preventDefault(); commitEdit(true, 1, 0); }
    });
    input.addEventListener('blur', () => { if (state.editing) commitEdit(true); });
    $('formulaInput').value = input.value;
  }

  function commitEdit(save, dr = 0, dc = 0) {
    if (!state.editing) return;
    const td = cellEl(state.active.col, state.active.row);
    const input = td && td.querySelector('input.cell-editor');
    state.editing = false;
    if (td) td.classList.remove('editing');
    if (save && input) writeCell(state.active.col, state.active.row, input.value);
    if (td && input) input.remove();
    if (dr || dc) {
      state.anchor = null;
      state.active = { col: Math.max(0, Math.min(COLS - 1, state.active.col + dc)), row: Math.max(0, Math.min(ROWS - 1, state.active.row + dr)) };
    }
    render();
    grid.focus();
  }

  function writeCell(c, r, raw) {
    const a = addr(c, r);
    const text = String(raw ?? '');
    const old = state.cells[a] || {};
    if (text === '' && !old.b && !old.align) delete state.cells[a];
    else state.cells[a] = { ...old, raw: text };
    setDirty(true);
    scheduleDraft();
  }

  function clearSelection() {
    const s = selectionRect();
    for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
      const a = addr(c, r);
      if (state.cells[a]) { state.cells[a].raw = ''; if (!state.cells[a].b && !state.cells[a].align) delete state.cells[a]; }
    }
    setDirty(true);
    render();
    scheduleDraft();
  }

  function toggleBold() {
    const s = selectionRect();
    const cur = cellOf(addr(state.active.col, state.active.row));
    const on = !(cur && cur.b);
    for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
      const a = addr(c, r);
      state.cells[a] = { ...(state.cells[a] || { raw: '' }), b: on };
    }
    setDirty(true);
    render();
    scheduleDraft();
  }

  function setAlign(align) {
    const s = selectionRect();
    for (let r = s.r1; r <= s.r2; r++) for (let c = s.c1; c <= s.c2; c++) {
      const a = addr(c, r);
      state.cells[a] = { ...(state.cells[a] || { raw: '' }), align };
    }
    setDirty(true);
    render();
    scheduleDraft();
  }

  // Σ : insère =SUM(plage) juste sous la sélection (ou dans la cellule active)
  function insertSum() {
    const s = selectionRect();
    const multi = s.c1 !== s.c2 || s.r1 !== s.r2;
    let c = state.active.col, r = state.active.row;
    let formula;
    if (multi) {
      formula = `=SUM(${rangeAddr(s)})`;
      c = s.c1; r = Math.min(ROWS - 1, s.r2 + 1);
      while (r < ROWS - 1 && rawOf(addr(c, r)) !== '') r++; // ne jamais écraser une cellule remplie
    } else {
      // Somme de la colonne au-dessus de la cellule active
      let top = r - 1;
      while (top >= 0 && typeof valueOf(addr(c, top)) === 'number') top--;
      top++;
      formula = top < r ? `=SUM(${addr(c, top)}:${addr(c, r - 1)})` : '=0';
    }
    writeCell(c, r, formula);
    state.active = { col: c, row: r };
    state.anchor = null;
    render();
  }

  // ------------------------------------------------------------ souris et clavier
  grid.addEventListener('mousedown', (e) => {
    const td = e.target.closest('td');
    const th = e.target.closest('th');
    if (th && th.dataset.col !== undefined) { // en-tête de colonne : toute la colonne
      const c = +th.dataset.col;
      state.anchor = { col: c, row: 0 };
      state.active = { col: c, row: ROWS - 1 };
      updateSelectionView(); updateStatus(); updateFormulaBar();
      return;
    }
    if (!td) return;
    if (state.editing && td.querySelector('input')) return;
    const c = +td.dataset.c, r = +td.dataset.r;
    if (state.editing) commitEdit(true);
    if (e.shiftKey) setActive(c, r, true);
    else { setActive(c, r, false); state.anchor = { col: c, row: r }; state.dragging = true; }
  });
  grid.addEventListener('mouseover', (e) => {
    if (!state.dragging) return;
    const td = e.target.closest('td');
    if (!td) return;
    state.active = { col: +td.dataset.c, row: +td.dataset.r };
    updateSelectionView(); updateStatus();
  });
  document.addEventListener('mouseup', () => { state.dragging = false; });
  grid.addEventListener('dblclick', (e) => { if (e.target.closest('td')) startEdit(); });

  document.addEventListener('keydown', (e) => {
    if (state.editing) return;
    const t = e.target;
    if (t && (t.tagName === 'INPUT' || t.tagName === 'SELECT') && t.id !== 'gridFocus') return;
    const { col, row } = state.active;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = e.key;
    if (ctrl) {
      const lk = k.toLowerCase();
      if (lk === 's' && e.shiftKey) { e.preventDefault(); saveSheet(true); }
      else if (lk === 's') { e.preventDefault(); saveSheet(false); }
      else if (lk === 'o') { e.preventDefault(); openSheet(); }
      else if (lk === 'n') { e.preventDefault(); newSheet(); }
      else if (lk === 'b') { e.preventDefault(); toggleBold(); }
      return;
    }
    const moves = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] };
    if (moves[k]) {
      e.preventDefault();
      const [dc, dr] = moves[k];
      setActive(col + dc, row + dr, e.shiftKey);
      return;
    }
    if (k === 'Enter') { e.preventDefault(); setActive(col, row + (e.shiftKey ? -1 : 1), false); return; }
    if (k === 'Tab') { e.preventDefault(); setActive(col + (e.shiftKey ? -1 : 1), row, false); return; }
    if (k === 'F2') { e.preventDefault(); startEdit(); return; }
    if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); clearSelection(); return; }
    if (k.length === 1 && !e.altKey) { e.preventDefault(); startEdit(k); }
  });

  // Copier / coller entre cellules (et avec un tableur) : texte tabulé
  document.addEventListener('copy', (e) => {
    if (state.editing || document.activeElement.tagName === 'INPUT') return;
    const s = selectionRect();
    const lines = [];
    for (let r = s.r1; r <= s.r2; r++) {
      const cols = [];
      for (let c = s.c1; c <= s.c2; c++) cols.push(display(state.values.get(addr(c, r))));
      lines.push(cols.join('\t'));
    }
    e.clipboardData.setData('text/plain', lines.join('\n'));
    e.preventDefault();
  });
  document.addEventListener('paste', (e) => {
    if (state.editing || document.activeElement.tagName === 'INPUT') return;
    const text = (e.clipboardData || window.clipboardData).getData('text/plain');
    if (!text) return;
    e.preventDefault();
    const rows = text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
    rows.forEach((cols, dr) => cols.forEach((v, dc) => {
      const c = state.active.col + dc, r = state.active.row + dr;
      if (c < COLS && r < ROWS) writeCell(c, r, v);
    }));
    render();
  });

  // Barre de formules
  const fi = $('formulaInput');
  fi.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); writeCell(state.active.col, state.active.row, fi.value); render(); grid.focus(); }
    if (e.key === 'Escape') { fi.value = rawOf(addr(state.active.col, state.active.row)); fi.blur(); grid.focus(); }
  });
  $('nameBox').addEventListener('change', (e) => {
    const p = F.parseAddress(e.target.value);
    if (p) setActive(p.col, p.row, false); else toast('Adresse inconnue (ex. B7).', 'error');
  });

  // ------------------------------------------------------------ fichiers
  function toSheetJson() {
    const out = {};
    for (const [a, c] of Object.entries(state.cells)) if (c.raw !== '' || c.b || c.align) out[a] = c;
    return JSON.stringify({ format: FORMAT, version: 1, title: state.title, cells: out }, null, 2);
  }

  function loadSheet({ title, cells, path }) {
    state.cells = cells || {};
    state.title = title || '';
    state.path = path || null;
    $('sheetTitle').value = state.title;
    $('fileState').textContent = path || 'Nouveau classeur';
    setDirty(false);
    state.active = { col: 0, row: 0 };
    state.anchor = null;
    render();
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
    loadSheet({ title: '', cells: {}, path: null });
  }

  function sanitizeCells(obj) {
    const out = {};
    for (const [a, c] of Object.entries(obj || {})) {
      if (!F.parseAddress(a) || !c || typeof c !== 'object') continue;
      const cell = { raw: String(c.raw ?? '').slice(0, 2000) };
      if (c.b === true) cell.b = true;
      if (['left', 'center', 'right'].includes(c.align)) cell.align = c.align;
      out[a.toUpperCase()] = cell;
    }
    return out;
  }

  async function openSheet() {
    if (!(await confirmDiscard())) return;
    const f = await window.app.open({
      title: 'Ouvrir un classeur',
      filters: [{ name: 'Classeurs Ednid Sheets', extensions: ['esheet'] }, { name: 'CSV', extensions: ['csv'] }],
    });
    if (!f) return;
    openFromFile(f.path, f.name, f.text);
  }

  function openFromFile(path, name, text) {
    try {
      if (/\.csv$/i.test(name)) {
        const rows = parseCsv(text);
        const cells = {};
        rows.forEach((cols, r) => cols.forEach((v, c) => { if (v !== '' && c < COLS && r < ROWS) cells[addr(c, r)] = { raw: v }; }));
        loadSheet({ title: name.replace(/\.csv$/i, ''), cells, path: null });
        toast('CSV importé. Enregistre-le en .esheet pour garder les formules.');
      } else {
        const data = JSON.parse(text);
        if (data.format !== FORMAT) throw new Error('pas un classeur Ednid Sheets');
        loadSheet({ title: String(data.title || ''), cells: sanitizeCells(data.cells), path });
        rememberRecent(path, data.title || name);
        toast('Classeur ouvert.');
      }
    } catch (e) {
      toast('Impossible d’ouvrir ce fichier : ' + (e.message || e), 'error');
    }
  }

  async function saveSheet(saveAs) {
    const content = toSheetJson();
    const name = (state.title || 'Sans titre') + '.esheet';
    try {
      let target = state.path;
      if (!target || saveAs) {
        target = await window.app.save({
          title: 'Enregistrer le classeur', defaultPath: name,
          filters: [{ name: 'Classeur Ednid Sheets', extensions: ['esheet'] }], content,
        });
        if (!target) return false;
      } else {
        await window.app.writeFile(target, content);
      }
      state.path = target;
      $('fileState').textContent = target;
      setDirty(false);
      rememberRecent(target, state.title || 'Sans titre');
      toast('Enregistré.');
      return true;
    } catch (e) {
      toast('Enregistrement impossible : ' + (e.message || e), 'error');
      return false;
    }
  }

  // CSV : détection du séparateur (« ; » à la française, sinon « , »)
  function parseCsv(text) {
    const first = text.split(/\r?\n/)[0] || '';
    const sep = (first.match(/;/g) || []).length >= (first.match(/,/g) || []).length ? ';' : ',';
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
    return rows.map((r) => r.map((v) => v.replace(/^﻿/, '')));
  }

  async function exportCsv() {
    const lastRow = Math.max(0, ...Object.keys(state.cells).map((a) => F.parseAddress(a).row));
    const lastCol = Math.max(0, ...Object.keys(state.cells).map((a) => F.parseAddress(a).col));
    const lines = [];
    for (let r = 0; r <= lastRow; r++) {
      const cols = [];
      for (let c = 0; c <= lastCol; c++) {
        const t = display(state.values.get(addr(c, r)) ?? '');
        cols.push(/[";\n\r]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
      }
      lines.push(cols.join(';'));
    }
    const r = await window.app.save({
      title: 'Exporter en CSV', defaultPath: (state.title || 'Sans titre') + '.csv',
      filters: [{ name: 'CSV', extensions: ['csv'] }], content: '﻿' + lines.join('\r\n'),
    });
    if (r) toast('Exporté en CSV (séparateur « ; », compatible Excel).');
  }

  // Brouillon automatique et « Reprendre »
  let draftTimer = null;
  function scheduleDraft() {
    clearTimeout(draftTimer);
    draftTimer = setTimeout(() => window.app.writeStore(DRAFT, toSheetJson()).catch(() => {}), 1500);
  }
  async function restoreDraft() {
    try {
      const text = await window.app.readStore(DRAFT);
      if (!text) return;
      const data = JSON.parse(text);
      if (data.format !== FORMAT) return;
      loadSheet({ title: String(data.title || ''), cells: sanitizeCells(data.cells), path: null });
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
    if (typeof token !== 'string' || !token.startsWith('file:') || !/\.esheet$/i.test(token.slice(5))) return;
    const f = await window.app.readFile(token.slice(5)).catch(() => null);
    if (f) openFromFile(f.path, f.name, f.text);
  }

  // ------------------------------------------------------------ boutons
  document.querySelectorAll('[data-act]').forEach((b) => b.addEventListener('mousedown', (e) => e.preventDefault()));
  $('btnNew').addEventListener('click', newSheet);
  $('btnOpen').addEventListener('click', openSheet);
  $('btnSave').addEventListener('click', () => saveSheet(false));
  $('btnSaveAs').addEventListener('click', () => saveSheet(true));
  $('btnCsv').addEventListener('click', exportCsv);
  $('btnBold').addEventListener('click', () => { toggleBold(); grid.focus(); });
  $('btnAlignL').addEventListener('click', () => setAlign('left'));
  $('btnAlignC').addEventListener('click', () => setAlign('center'));
  $('btnAlignR').addEventListener('click', () => setAlign('right'));
  $('btnSum').addEventListener('click', insertSum);
  $('sheetTitle').addEventListener('input', (e) => { state.title = e.target.value; setDirty(true); scheduleDraft(); });

  // ------------------------------------------------------------ démarrage
  (async function init() {
    buildGrid();
    await window.EdnidUI?.init({ accentVars: ['--accent'], softVar: '--accent-soft', accountEl: $('ednidAccount') });
    window.ednid?.on('resume-open', openResume);
    // Fermer la fenêtre : on demande confirmation si le classeur n'est pas enregistré
    window.app.onCloseRequest(async () => {
      if (await confirmDiscard()) window.app.closeNow();
    });
    try { await openResume(await window.ednid?.takeResume()); } catch { /* */ }
    if (!Object.keys(state.cells).length && !state.path) {
      await restoreDraft();
    }
    render();
    grid.focus({ preventScroll: true });
  })();
})();
