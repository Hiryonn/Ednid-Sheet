'use strict';
// Moteur de formules d'Ednid Sheets (module pur, sans interface : testable avec Node).
//   =A1+B2*3        références, opérations + - * / ^ et &
//   =SUM(A1:A10)    SUM AVERAGE MIN MAX COUNT COUNTA ROUND ABS SQRT IF AND OR NOT CONCAT
//   =A1>10          comparaisons = <> < > <= >=
// Erreurs comme dans un tableur : #DIV/0!  #VALUE!  #REF!  #NAME?  #CYCLE!
(function (root) {
  class CellError {
    constructor(code) { this.code = code; }
    toString() { return this.code; }
  }
  const E = {
    DIV0: new CellError('#DIV/0!'),
    VALUE: new CellError('#VALUE!'),
    REF: new CellError('#REF!'),
    NAME: new CellError('#NAME?'),
    CYCLE: new CellError('#CYCLE!'),
  };
  const isErr = (v) => v instanceof CellError;

  // ----------------------------------------------------------- adresses
  const MAX_COLS = 26 * 26; // A … ZZ
  function colToIndex(letters) {
    let n = 0;
    for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  function indexToCol(i) {
    let s = '';
    let n = i + 1;
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  // « B3 » -> { col: 1, row: 2 } (0-indexées) ; null si invalide
  function parseAddress(a) {
    const m = /^\$?([A-Za-z]{1,2})\$?(\d{1,4})$/.exec(String(a || '').trim());
    if (!m) return null;
    const col = colToIndex(m[1]);
    const row = parseInt(m[2], 10) - 1;
    if (col < 0 || col >= MAX_COLS || row < 0) return null;
    return { col, row };
  }
  const addressOf = (col, row) => indexToCol(col) + (row + 1);

  // Noms français (SOMME, SI…) acceptés à côté des noms anglais
  const FUNCTION_ALIASES = {
    SOMME: 'SUM', MOYENNE: 'AVERAGE', NB: 'COUNT', NBVAL: 'COUNTA', ARRONDI: 'ROUND', RACINE: 'SQRT',
    SI: 'IF', ET: 'AND', OU: 'OR', NON: 'NOT', CONCATENER: 'CONCAT',
  };

  // ----------------------------------------------------------- analyse
  // Découpe une formule (sans le « = ») en jetons
  function tokenize(src) {
    const toks = [];
    let i = 0;
    const s = src;
    // Écriture française (séparateur « ; ») : la virgule est alors la décimale, « 2,5 ».
    // Sans « ; » : une virgule entre chiffres hors d'une fonction est aussi décimale (« =3,5*2 »),
    // mais dans une fonction « =SOMME(1,2) » elle reste un séparateur.
    const french = s.includes(';');
    const fnStack = []; // true pour une parenthèse d'appel de fonction (précédée d'un nom), false sinon
    while (i < s.length) {
      const c = s[i];
      if (/\s/.test(c)) { i++; continue; }
      if (c === '"') {
        let j = i + 1; let out = '';
        while (j < s.length) {
          if (s[j] === '"' && s[j + 1] === '"') { out += '"'; j += 2; continue; }
          if (s[j] === '"') break;
          out += s[j++];
        }
        if (s[j] !== '"') throw E.VALUE;
        toks.push({ t: 'str', v: out }); i = j + 1; continue;
      }
      const num = /^(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?/.exec(s.slice(i));
      const inFunction = fnStack.includes(true);
      const frNum = (french || !inFunction) && /^\d+,\d+/.exec(s.slice(i));
      if (frNum) { toks.push({ t: 'num', v: parseFloat(frNum[0].replace(',', '.')) }); i += frNum[0].length; continue; }
      if (num) { toks.push({ t: 'num', v: parseFloat(num[0]) }); i += num[0].length; continue; }
      const ref = /^\$?[A-Za-z]{1,2}\$?\d{1,4}(:\$?[A-Za-z]{1,2}\$?\d{1,4})?(?![A-Za-z0-9_(])/.exec(s.slice(i));
      if (ref) { toks.push({ t: 'ref', v: ref[0].replace(/\$/g, '') }); i += ref[0].length; continue; }
      const id = /^[A-Za-z][A-Za-z0-9.]*/.exec(s.slice(i));
      if (id) { toks.push({ t: 'id', v: id[0].toUpperCase() }); i += id[0].length; continue; }
      const op = /^(<>|<=|>=|[-+*/^&=<>(),;])/.exec(s.slice(i));
      if (op) {
        if (op[0] === '(') fnStack.push(!!toks.length && toks[toks.length - 1].t === 'id');
        else if (op[0] === ')') fnStack.pop();
        toks.push({ t: 'op', v: op[0] === ';' ? ',' : op[0] }); i += op[0].length; continue; // « ; » comme à la française
      }
      throw E.VALUE;
    }
    return toks;
  }

  // Arbre de syntaxe : nombres, chaînes, références, appels de fonctions, opérateurs
  function parse(src) {
    const toks = tokenize(src);
    let p = 0;
    const peek = () => toks[p];
    const isOp = (v) => peek() && peek().t === 'op' && peek().v === v;
    const expect = (v) => { if (!isOp(v)) throw E.VALUE; p++; };

    function parseCompare() {
      let left = parseConcat();
      while (peek() && peek().t === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(peek().v)) {
        const op = toks[p++].v;
        left = { k: 'bin', op, a: left, b: parseConcat() };
      }
      return left;
    }
    function parseConcat() {
      let left = parseAdd();
      while (isOp('&')) { p++; left = { k: 'bin', op: '&', a: left, b: parseAdd() }; }
      return left;
    }
    function parseAdd() {
      let left = parseMul();
      while (isOp('+') || isOp('-')) { const op = toks[p++].v; left = { k: 'bin', op, a: left, b: parseMul() }; }
      return left;
    }
    function parseMul() {
      let left = parsePow();
      while (isOp('*') || isOp('/')) { const op = toks[p++].v; left = { k: 'bin', op, a: left, b: parsePow() }; }
      return left;
    }
    function parsePow() {
      let left = parseUnary();
      while (isOp('^')) { p++; left = { k: 'bin', op: '^', a: left, b: parseUnary() }; }
      return left;
    }
    function parseUnary() {
      if (isOp('-')) { p++; return { k: 'neg', a: parseUnary() }; }
      if (isOp('+')) { p++; return parseUnary(); }
      return parsePrimary();
    }
    function parsePrimary() {
      const t = peek();
      if (!t) throw E.VALUE;
      if (t.t === 'num') { p++; return { k: 'lit', v: t.v }; }
      if (t.t === 'str') { p++; return { k: 'lit', v: t.v }; }
      if (t.t === 'ref') {
        p++;
        const [a, b] = t.v.split(':');
        const from = parseAddress(a);
        const to = b ? parseAddress(b) : from;
        if (!from || !to) throw E.REF;
        return { k: 'ref', from, to };
      }
      if (t.t === 'id') {
        p++;
        if (t.v === 'TRUE' && !isOp('(')) return { k: 'lit', v: true };
        if (t.v === 'FALSE' && !isOp('(')) return { k: 'lit', v: false };
        expect('(');
        const args = [];
        if (!isOp(')')) {
          args.push(parseCompare());
          while (isOp(',')) { p++; args.push(parseCompare()); }
        }
        expect(')');
        return { k: 'call', name: FUNCTION_ALIASES[t.v] || t.v, args };
      }
      if (t.t === 'op' && t.v === '(') {
        p++;
        const e = parseCompare();
        expect(')');
        return e;
      }
      throw E.VALUE;
    }

    const tree = parseCompare();
    if (p !== toks.length) throw E.VALUE;
    return tree;
  }

  // ----------------------------------------------------------- calcul
  // Convertit une valeur en nombre (pour + - * /) ; renvoie une erreur si impossible
  function toNumber(v) {
    if (isErr(v)) return v;
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'number') return v;
    const s = String(v).trim().replace(',', '.');
    if (s === '') return 0;
    const n = Number(s);
    return Number.isFinite(n) && /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(s) ? n : E.VALUE;
  }
  function toText(v) {
    if (isErr(v)) return v.code;
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
    if (typeof v === 'number') return formatNumber(v);
    return String(v);
  }
  function compare(a, b) {
    const na = typeof a === 'number' ? a : toNumber(a);
    const nb = typeof b === 'number' ? b : toNumber(b);
    if (typeof a === 'string' && typeof b === 'string' && (isNaN(na) || isNaN(nb))) {
      const x = a.toLowerCase(), y = b.toLowerCase();
      return x < y ? -1 : x > y ? 1 : 0;
    }
    if (isErr(na)) return na;
    if (isErr(nb)) return nb;
    return na < nb ? -1 : na > nb ? 1 : 0;
  }

  function formatNumber(n) {
    if (!Number.isFinite(n)) return E.DIV0.code;
    if (Number.isInteger(n)) return String(n);
    const r = Math.round(n * 1e10) / 1e10;
    return String(r);
  }

  // ctx : { get(addr) -> valeur brute (chaîne) ; cache ; stack }
  function evaluateTree(node, ctx) {
    switch (node.k) {
      case 'lit': return node.v;
      case 'neg': {
        const v = toNumber(evaluateTree(node.a, ctx));
        return isErr(v) ? v : -v;
      }
      case 'ref': return rangeValues(node, ctx);
      case 'bin': {
        const a = evaluateTree(node.a, ctx);
        const b = evaluateTree(node.b, ctx);
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        if (node.op === '&') return toText(a) + toText(b);
        if (['=', '<>', '<', '>', '<=', '>='].includes(node.op)) {
          const c = compare(a, b);
          if (isErr(c)) return c;
          return { '=': c === 0, '<>': c !== 0, '<': c < 0, '>': c > 0, '<=': c <= 0, '>=': c >= 0 }[node.op];
        }
        const x = toNumber(a), y = toNumber(b);
        if (isErr(x)) return x;
        if (isErr(y)) return y;
        switch (node.op) {
          case '+': return x + y;
          case '-': return x - y;
          case '*': return x * y;
          case '/': return y === 0 ? E.DIV0 : x / y;
          case '^': return Math.pow(x, y);
        }
        return E.VALUE;
      }
      case 'call': return callFunction(node, ctx);
    }
    return E.VALUE;
  }

  // Valeurs d'une référence : une cellule seule -> sa valeur ; une plage -> tableau aplati
  function rangeValues(node, ctx, asRange = false) {
    const c1 = Math.min(node.from.col, node.to.col), c2 = Math.max(node.from.col, node.to.col);
    const r1 = Math.min(node.from.row, node.to.row), r2 = Math.max(node.from.row, node.to.row);
    if (c1 === c2 && r1 === r2 && !asRange) return ctx.value(addressOf(c1, r1));
    const out = [];
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(ctx.value(addressOf(c, r)));
    return { range: out };
  }

  // Liste de valeurs d'un argument (plage ou valeur seule)
  function flat(v) { return v && v.range ? v.range : [v]; }
  // Dans une fonction, une référence est toujours lue comme une plage (une cellule texte est ignorée par SUM)
  const evalArg = (n, ctx) => (n.k === 'ref' ? rangeValues(n, ctx, true) : evaluateTree(n, ctx));

  function numbersOf(args, ctx) {
    const out = [];
    for (const a of args) {
      const v = evalArg(a, ctx);
      if (isErr(v)) return v;
      if (v && v.range) {
        for (const x of v.range) { if (isErr(x)) return x; if (typeof x === 'number') out.push(x); }
      } else {
        const n = toNumber(v);
        if (isErr(n)) return n;
        out.push(n);
      }
    }
    return out;
  }

  function callFunction(node, ctx) {
    const { name, args } = node;
    const need = (n) => { if (args.length < n) throw E.VALUE; };
    const arg = (i) => evaluateTree(args[i], ctx);
    switch (name) {
      case 'SUM': { const xs = numbersOf(args, ctx); return isErr(xs) ? xs : xs.reduce((a, b) => a + b, 0); }
      case 'AVERAGE': {
        const xs = numbersOf(args, ctx);
        if (isErr(xs)) return xs;
        return xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : E.DIV0;
      }
      case 'MIN': { const xs = numbersOf(args, ctx); return isErr(xs) ? xs : xs.length ? Math.min(...xs) : 0; }
      case 'MAX': { const xs = numbersOf(args, ctx); return isErr(xs) ? xs : xs.length ? Math.max(...xs) : 0; }
      case 'COUNT': {
        let n = 0;
        for (const a of args) for (const x of flat(evalArg(a, ctx))) if (typeof x === 'number') n++;
        return n;
      }
      case 'COUNTA': {
        let n = 0;
        for (const a of args) for (const x of flat(evalArg(a, ctx))) if (x !== null && x !== undefined && x !== '') n++;
        return n;
      }
      case 'ROUND': {
        need(1);
        const x = toNumber(arg(0));
        const d = args[1] ? toNumber(arg(1)) : 0;
        if (isErr(x)) return x;
        if (isErr(d)) return d;
        const f = Math.pow(10, Math.trunc(d));
        return Math.round(x * f) / f;
      }
      case 'ABS': { need(1); const x = toNumber(arg(0)); return isErr(x) ? x : Math.abs(x); }
      case 'SQRT': { need(1); const x = toNumber(arg(0)); return isErr(x) ? x : x < 0 ? E.VALUE : Math.sqrt(x); }
      case 'IF': {
        need(2);
        const c = arg(0);
        if (isErr(c)) return c;
        const truthy = typeof c === 'boolean' ? c : (typeof c === 'number' ? c !== 0 : (c === '' ? false : toNumber(c) !== 0));
        if (truthy) return arg(1);
        return args.length > 2 ? arg(2) : false;
      }
      case 'AND':
      case 'OR': {
        const vals = [];
        for (const a of args) for (const x of flat(evalArg(a, ctx))) {
          if (isErr(x)) return x;
          if (x === null || x === undefined || x === '') continue;
          vals.push(typeof x === 'boolean' ? x : toNumber(x) !== 0);
        }
        if (!vals.length) return E.VALUE;
        return name === 'AND' ? vals.every(Boolean) : vals.some(Boolean);
      }
      case 'NOT': {
        need(1);
        const c = arg(0);
        if (isErr(c)) return c;
        return typeof c === 'boolean' ? !c : toNumber(c) === 0;
      }
      case 'CONCAT': {
        let s = '';
        for (const a of args) for (const x of flat(evalArg(a, ctx))) { if (isErr(x)) return x; s += toText(x); }
        return s;
      }
      default:
        return E.NAME;
    }
  }

  // Valeur d'une cellule à partir de son contenu brut (« 12 », « texte », « =A1+1 »)
  //   get(addr) -> contenu brut de la cellule (ou undefined)
  function evaluateRaw(raw, get, memo = new Map(), stack = new Set()) {
    if (raw === undefined || raw === null) return '';
    const s = String(raw);
    if (!s.startsWith('=')) {
      const t = s.trim();
      if (t === '') return '';
      if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return Number(t);
      if (/^[-+]?\d+,\d+$/.test(t)) return Number(t.replace(',', '.')); // « 3,5 » à la française
      if (/^(TRUE|VRAI)$/i.test(t)) return true;
      if (/^(FALSE|FAUX)$/i.test(t)) return false;
      return s;
    }
    let tree;
    try { tree = parse(s.slice(1)); } catch (e) { return isErr(e) ? e : E.VALUE; }
    const value = (addr) => {
      if (memo.has(addr)) return memo.get(addr);
      if (stack.has(addr)) return E.CYCLE;
      stack.add(addr);
      const v = evaluateRaw(get(addr), get, memo, stack);
      stack.delete(addr);
      memo.set(addr, v);
      return v;
    };
    try {
      const v = evaluateTree(tree, { value });
      return v && v.range ? E.VALUE : v;
    } catch (e) {
      return isErr(e) ? e : E.VALUE;
    }
  }

  const api = { CellError, E, colToIndex, indexToCol, parseAddress, addressOf, parse, evaluateRaw, formatNumber, toText };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.Formulas = api;
})(typeof window !== 'undefined' ? window : globalThis);
