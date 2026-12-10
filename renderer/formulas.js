'use strict';
// Moteur de formules d'Ednid Sheets (module pur, sans interface : testable avec Node).
//   =A1+B2*3            références, opérations + - * / ^ & et % (=50%)
//   =SOMME(A1:A10)      noms français (SOMME, SI, RECHERCHEV…) ou anglais (SUM, IF, VLOOKUP…)
//   =Feuil2!A1          référence vers une autre feuille ('Ma feuille'!A1:B3 avec des espaces)
//   =SOMME(A:A)         colonne entière
// Erreurs comme dans Excel en français : #DIV/0!  #VALEUR!  #REF!  #NOM?  #N/A  #NOMBRE!  #CYCLE!
(function (root) {
  class CellError {
    constructor(code) { this.code = code; }
    toString() { return this.code; }
  }
  const E = {
    DIV0: new CellError('#DIV/0!'),
    VALUE: new CellError('#VALEUR!'),
    REF: new CellError('#REF!'),
    NAME: new CellError('#NOM?'),
    NA: new CellError('#N/A'),
    NUM: new CellError('#NOMBRE!'),
    CYCLE: new CellError('#CYCLE!'),
  };
  const ERROR_CODES = Object.fromEntries(Object.values(E).map((e) => [e.code, e]));
  // Codes anglais (fichiers Excel) -> erreurs françaises
  Object.assign(ERROR_CODES, { '#VALUE!': E.VALUE, '#NAME?': E.NAME, '#NUM!': E.NUM });
  const isErr = (v) => v instanceof CellError;

  // ----------------------------------------------------------- adresses
  const MAX_COLS = 26 * 27; // A … ZZ
  const MAX_ROWS = 99999;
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
    const m = /^\$?([A-Za-z]{1,2})\$?(\d{1,5})$/.exec(String(a || '').trim());
    if (!m) return null;
    const col = colToIndex(m[1]);
    const row = parseInt(m[2], 10) - 1;
    if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null;
    return { col, row };
  }
  const addressOf = (col, row) => indexToCol(col) + (row + 1);

  // Nom de feuille dans une formule : entre apostrophes s'il contient autre chose que lettres/chiffres
  function quoteSheet(name) {
    const s = String(name);
    return /^[A-Za-zÀ-ÖØ-öø-ÿ_][\wÀ-ÖØ-öø-ÿ.]*$/.test(s) && !/^[A-Za-z]{1,3}\d+$/.test(s) ? s : "'" + s.replace(/'/g, "''") + "'";
  }

  // ----------------------------------------------------------- fonctions
  // [nom anglais (celui d'Excel), nom français, catégorie, syntaxe, description]
  const FUNCTION_LIST = [
    ['SUM', 'SOMME', 'Maths', 'SOMME(nombre1; [nombre2]; …)', 'Additionne des nombres ou des plages.'],
    ['SUMIF', 'SOMME.SI', 'Maths', 'SOMME.SI(plage; critère; [plage_somme])', 'Additionne les cellules qui respectent un critère.'],
    ['SUMIFS', 'SOMME.SI.ENS', 'Maths', 'SOMME.SI.ENS(plage_somme; plage1; critère1; …)', 'Additionne selon plusieurs critères.'],
    ['SUMPRODUCT', 'SOMMEPROD', 'Maths', 'SOMMEPROD(plage1; [plage2]; …)', 'Somme des produits de plages de même taille.'],
    ['PRODUCT', 'PRODUIT', 'Maths', 'PRODUIT(nombre1; [nombre2]; …)', 'Multiplie des nombres.'],
    ['ROUND', 'ARRONDI', 'Maths', 'ARRONDI(nombre; [décimales])', 'Arrondit au nombre de décimales voulu.'],
    ['ROUNDUP', 'ARRONDI.SUP', 'Maths', 'ARRONDI.SUP(nombre; [décimales])', 'Arrondit en s’éloignant de zéro.'],
    ['ROUNDDOWN', 'ARRONDI.INF', 'Maths', 'ARRONDI.INF(nombre; [décimales])', 'Arrondit en se rapprochant de zéro.'],
    ['TRUNC', 'TRONQUE', 'Maths', 'TRONQUE(nombre; [décimales])', 'Coupe les décimales sans arrondir.'],
    ['INT', 'ENT', 'Maths', 'ENT(nombre)', 'Partie entière (arrondi vers le bas).'],
    ['MOD', 'MOD', 'Maths', 'MOD(nombre; diviseur)', 'Reste d’une division.'],
    ['ABS', 'ABS', 'Maths', 'ABS(nombre)', 'Valeur absolue.'],
    ['SQRT', 'RACINE', 'Maths', 'RACINE(nombre)', 'Racine carrée.'],
    ['POWER', 'PUISSANCE', 'Maths', 'PUISSANCE(nombre; puissance)', 'Élève un nombre à une puissance.'],
    ['EXP', 'EXP', 'Maths', 'EXP(nombre)', 'e puissance nombre.'],
    ['LN', 'LN', 'Maths', 'LN(nombre)', 'Logarithme népérien.'],
    ['LOG', 'LOG', 'Maths', 'LOG(nombre; [base])', 'Logarithme (base 10 par défaut).'],
    ['LOG10', 'LOG10', 'Maths', 'LOG10(nombre)', 'Logarithme en base 10.'],
    ['PI', 'PI', 'Maths', 'PI()', 'Le nombre π.'],
    ['SIGN', 'SIGNE', 'Maths', 'SIGNE(nombre)', '1, 0 ou -1 selon le signe.'],
    ['CEILING', 'PLAFOND', 'Maths', 'PLAFOND(nombre; [multiple])', 'Arrondit au multiple supérieur.'],
    ['FLOOR', 'PLANCHER', 'Maths', 'PLANCHER(nombre; [multiple])', 'Arrondit au multiple inférieur.'],
    ['RAND', 'ALEA', 'Maths', 'ALEA()', 'Nombre aléatoire entre 0 et 1.'],
    ['RANDBETWEEN', 'ALEA.ENTRE.BORNES', 'Maths', 'ALEA.ENTRE.BORNES(min; max)', 'Entier aléatoire entre deux bornes.'],
    ['AVERAGE', 'MOYENNE', 'Statistiques', 'MOYENNE(nombre1; [nombre2]; …)', 'Moyenne des nombres.'],
    ['AVERAGEIF', 'MOYENNE.SI', 'Statistiques', 'MOYENNE.SI(plage; critère; [plage_moyenne])', 'Moyenne des cellules qui respectent un critère.'],
    ['AVERAGEIFS', 'MOYENNE.SI.ENS', 'Statistiques', 'MOYENNE.SI.ENS(plage_moyenne; plage1; critère1; …)', 'Moyenne selon plusieurs critères.'],
    ['MIN', 'MIN', 'Statistiques', 'MIN(nombre1; [nombre2]; …)', 'Plus petite valeur.'],
    ['MAX', 'MAX', 'Statistiques', 'MAX(nombre1; [nombre2]; …)', 'Plus grande valeur.'],
    ['MINIFS', 'MIN.SI.ENS', 'Statistiques', 'MIN.SI.ENS(plage_min; plage1; critère1; …)', 'Minimum selon des critères.'],
    ['MAXIFS', 'MAX.SI.ENS', 'Statistiques', 'MAX.SI.ENS(plage_max; plage1; critère1; …)', 'Maximum selon des critères.'],
    ['MEDIAN', 'MEDIANE', 'Statistiques', 'MEDIANE(nombre1; [nombre2]; …)', 'Valeur du milieu.'],
    ['MODE', 'MODE', 'Statistiques', 'MODE(nombre1; [nombre2]; …)', 'Valeur la plus fréquente.'],
    ['STDEV', 'ECARTYPE', 'Statistiques', 'ECARTYPE(nombre1; [nombre2]; …)', 'Écart type (échantillon).'],
    ['STDEVP', 'ECARTYPEP', 'Statistiques', 'ECARTYPEP(nombre1; [nombre2]; …)', 'Écart type (population).'],
    ['VAR', 'VAR', 'Statistiques', 'VAR(nombre1; [nombre2]; …)', 'Variance (échantillon).'],
    ['LARGE', 'GRANDE.VALEUR', 'Statistiques', 'GRANDE.VALEUR(plage; k)', 'k-ième plus grande valeur.'],
    ['SMALL', 'PETITE.VALEUR', 'Statistiques', 'PETITE.VALEUR(plage; k)', 'k-ième plus petite valeur.'],
    ['RANK', 'RANG', 'Statistiques', 'RANG(nombre; plage; [ordre])', 'Rang d’un nombre dans une liste (0 = décroissant).'],
    ['COUNT', 'NB', 'Statistiques', 'NB(valeur1; [valeur2]; …)', 'Compte les nombres.'],
    ['COUNTA', 'NBVAL', 'Statistiques', 'NBVAL(valeur1; [valeur2]; …)', 'Compte les cellules non vides.'],
    ['COUNTBLANK', 'NB.VIDE', 'Statistiques', 'NB.VIDE(plage)', 'Compte les cellules vides.'],
    ['COUNTIF', 'NB.SI', 'Statistiques', 'NB.SI(plage; critère)', 'Compte les cellules qui respectent un critère.'],
    ['COUNTIFS', 'NB.SI.ENS', 'Statistiques', 'NB.SI.ENS(plage1; critère1; …)', 'Compte selon plusieurs critères.'],
    ['IF', 'SI', 'Logique', 'SI(test; valeur_si_vrai; [valeur_si_faux])', 'Renvoie une valeur selon une condition.'],
    ['IFS', 'SI.CONDITIONS', 'Logique', 'SI.CONDITIONS(test1; valeur1; [test2; valeur2]; …)', 'Première valeur dont le test est vrai.'],
    ['IFERROR', 'SIERREUR', 'Logique', 'SIERREUR(valeur; valeur_si_erreur)', 'Remplace une erreur par une autre valeur.'],
    ['IFNA', 'SI.NON.DISP', 'Logique', 'SI.NON.DISP(valeur; valeur_si_na)', 'Remplace #N/A par une autre valeur.'],
    ['AND', 'ET', 'Logique', 'ET(test1; [test2]; …)', 'VRAI si tous les tests sont vrais.'],
    ['OR', 'OU', 'Logique', 'OU(test1; [test2]; …)', 'VRAI si au moins un test est vrai.'],
    ['XOR', 'OUX', 'Logique', 'OUX(test1; [test2]; …)', 'VRAI si un nombre impair de tests est vrai.'],
    ['NOT', 'NON', 'Logique', 'NON(test)', 'Inverse VRAI et FAUX.'],
    ['TRUE', 'VRAI', 'Logique', 'VRAI()', 'La valeur VRAI.'],
    ['FALSE', 'FAUX', 'Logique', 'FAUX()', 'La valeur FAUX.'],
    ['CHOOSE', 'CHOISIR', 'Logique', 'CHOISIR(index; valeur1; [valeur2]; …)', 'Choisit une valeur dans une liste.'],
    ['VLOOKUP', 'RECHERCHEV', 'Recherche', 'RECHERCHEV(valeur; table; colonne; [valeur_proche])', 'Cherche dans la première colonne et renvoie la valeur d’une autre colonne. Mettez FAUX pour une recherche exacte.'],
    ['HLOOKUP', 'RECHERCHEH', 'Recherche', 'RECHERCHEH(valeur; table; ligne; [valeur_proche])', 'Cherche dans la première ligne et renvoie la valeur d’une autre ligne.'],
    ['XLOOKUP', 'RECHERCHEX', 'Recherche', 'RECHERCHEX(valeur; plage_cherchée; plage_renvoyée; [si_absent])', 'Recherche exacte dans une plage, renvoie la valeur correspondante.'],
    ['MATCH', 'EQUIV', 'Recherche', 'EQUIV(valeur; plage; [type])', 'Position d’une valeur dans une plage (0 = exacte).'],
    ['INDEX', 'INDEX', 'Recherche', 'INDEX(plage; ligne; [colonne])', 'Valeur à une position dans une plage.'],
    ['ROW', 'LIGNE', 'Recherche', 'LIGNE([référence])', 'Numéro de ligne.'],
    ['COLUMN', 'COLONNE', 'Recherche', 'COLONNE([référence])', 'Numéro de colonne.'],
    ['ROWS', 'LIGNES', 'Recherche', 'LIGNES(plage)', 'Nombre de lignes d’une plage.'],
    ['COLUMNS', 'COLONNES', 'Recherche', 'COLONNES(plage)', 'Nombre de colonnes d’une plage.'],
    ['CONCAT', 'CONCAT', 'Texte', 'CONCAT(texte1; [texte2]; …)', 'Assemble des textes.'],
    ['CONCATENATE', 'CONCATENER', 'Texte', 'CONCATENER(texte1; [texte2]; …)', 'Assemble des textes.'],
    ['TEXTJOIN', 'JOINDRE.TEXTE', 'Texte', 'JOINDRE.TEXTE(séparateur; ignorer_vides; texte1; …)', 'Assemble des textes avec un séparateur.'],
    ['LEN', 'NBCAR', 'Texte', 'NBCAR(texte)', 'Nombre de caractères.'],
    ['LEFT', 'GAUCHE', 'Texte', 'GAUCHE(texte; [nb_car])', 'Premiers caractères.'],
    ['RIGHT', 'DROITE', 'Texte', 'DROITE(texte; [nb_car])', 'Derniers caractères.'],
    ['MID', 'STXT', 'Texte', 'STXT(texte; début; nb_car)', 'Caractères au milieu d’un texte.'],
    ['UPPER', 'MAJUSCULE', 'Texte', 'MAJUSCULE(texte)', 'Met en majuscules.'],
    ['LOWER', 'MINUSCULE', 'Texte', 'MINUSCULE(texte)', 'Met en minuscules.'],
    ['PROPER', 'NOMPROPRE', 'Texte', 'NOMPROPRE(texte)', 'Majuscule au début de chaque mot.'],
    ['TRIM', 'SUPPRESPACE', 'Texte', 'SUPPRESPACE(texte)', 'Supprime les espaces en trop.'],
    ['SUBSTITUTE', 'SUBSTITUE', 'Texte', 'SUBSTITUE(texte; ancien; nouveau; [occurrence])', 'Remplace un texte par un autre.'],
    ['REPLACE', 'REMPLACER', 'Texte', 'REMPLACER(texte; début; nb_car; nouveau)', 'Remplace des caractères à une position.'],
    ['FIND', 'TROUVE', 'Texte', 'TROUVE(cherché; texte; [début])', 'Position d’un texte (respecte la casse).'],
    ['SEARCH', 'CHERCHE', 'Texte', 'CHERCHE(cherché; texte; [début])', 'Position d’un texte (sans tenir compte de la casse).'],
    ['REPT', 'REPT', 'Texte', 'REPT(texte; nombre)', 'Répète un texte.'],
    ['EXACT', 'EXACT', 'Texte', 'EXACT(texte1; texte2)', 'VRAI si deux textes sont identiques (casse comprise).'],
    ['TEXT', 'TEXTE', 'Texte', 'TEXTE(valeur; format)', 'Met en forme un nombre ou une date, ex. "jj/mm/aaaa" ou "0,00".'],
    ['VALUE', 'CNUM', 'Texte', 'CNUM(texte)', 'Convertit un texte en nombre.'],
    ['TODAY', 'AUJOURDHUI', 'Date', 'AUJOURDHUI()', 'Date du jour.'],
    ['NOW', 'MAINTENANT', 'Date', 'MAINTENANT()', 'Date et heure actuelles.'],
    ['DATE', 'DATE', 'Date', 'DATE(année; mois; jour)', 'Construit une date.'],
    ['TIME', 'TEMPS', 'Date', 'TEMPS(heure; minute; seconde)', 'Construit une heure.'],
    ['YEAR', 'ANNEE', 'Date', 'ANNEE(date)', 'Année d’une date.'],
    ['MONTH', 'MOIS', 'Date', 'MOIS(date)', 'Mois d’une date (1 à 12).'],
    ['DAY', 'JOUR', 'Date', 'JOUR(date)', 'Jour du mois.'],
    ['HOUR', 'HEURE', 'Date', 'HEURE(heure)', 'Heure (0 à 23).'],
    ['MINUTE', 'MINUTE', 'Date', 'MINUTE(heure)', 'Minutes.'],
    ['SECOND', 'SECONDE', 'Date', 'SECONDE(heure)', 'Secondes.'],
    ['WEEKDAY', 'JOURSEM', 'Date', 'JOURSEM(date; [type])', 'Jour de la semaine (type 2 : lundi = 1).'],
    ['WEEKNUM', 'NO.SEMAINE', 'Date', 'NO.SEMAINE(date; [type])', 'Numéro de semaine (type 21 : norme ISO).'],
    ['ISOWEEKNUM', 'NO.SEMAINE.ISO', 'Date', 'NO.SEMAINE.ISO(date)', 'Numéro de semaine ISO.'],
    ['DAYS', 'JOURS', 'Date', 'JOURS(date_fin; date_début)', 'Nombre de jours entre deux dates.'],
    ['DATEDIF', 'DATEDIF', 'Date', 'DATEDIF(début; fin; "J"|"M"|"A")', 'Écart entre deux dates en jours, mois ou années.'],
    ['EDATE', 'MOIS.DECALER', 'Date', 'MOIS.DECALER(date; mois)', 'Date décalée de quelques mois.'],
    ['EOMONTH', 'FIN.MOIS', 'Date', 'FIN.MOIS(date; mois)', 'Dernier jour du mois.'],
    ['NETWORKDAYS', 'NB.JOURS.OUVRES', 'Date', 'NB.JOURS.OUVRES(début; fin)', 'Jours ouvrés (lundi à vendredi) entre deux dates.'],
    ['ISBLANK', 'ESTVIDE', 'Information', 'ESTVIDE(valeur)', 'VRAI si la cellule est vide.'],
    ['ISNUMBER', 'ESTNUM', 'Information', 'ESTNUM(valeur)', 'VRAI si c’est un nombre.'],
    ['ISTEXT', 'ESTTEXTE', 'Information', 'ESTTEXTE(valeur)', 'VRAI si c’est du texte.'],
    ['ISERROR', 'ESTERREUR', 'Information', 'ESTERREUR(valeur)', 'VRAI si c’est une erreur.'],
    ['ISNA', 'ESTNA', 'Information', 'ESTNA(valeur)', 'VRAI si c’est #N/A.'],
    ['ISEVEN', 'EST.PAIR', 'Information', 'EST.PAIR(nombre)', 'VRAI si le nombre est pair.'],
    ['ISODD', 'EST.IMPAIR', 'Information', 'EST.IMPAIR(nombre)', 'VRAI si le nombre est impair.'],
    ['NA', 'NA', 'Information', 'NA()', 'Renvoie l’erreur #N/A.'],
  ];
  const FR_TO_EN = {};
  const EN_TO_FR = {};
  for (const [en, fr] of FUNCTION_LIST) { FR_TO_EN[fr] = en; EN_TO_FR[en] = fr; }
  // Autres écritures acceptées
  Object.assign(FR_TO_EN, { 'ECARTYPE.STANDARD': 'STDEV', 'ECARTYPE.PEARSON': 'STDEVP', 'RANG.EQ': 'RANK', 'MODE.SIMPLE': 'MODE', 'AUJOURD.HUI': 'TODAY', 'ANNÉE': 'YEAR', 'MÉDIANE': 'MEDIAN' });
  const KNOWN = new Set(FUNCTION_LIST.map((f) => f[0]));
  // Fonctions récentes : Excel les enregistre avec le préfixe _xlfn.
  const XLFN = new Set(['IFS', 'IFNA', 'XOR', 'XLOOKUP', 'TEXTJOIN', 'CONCAT', 'DAYS', 'MAXIFS', 'MINIFS', 'ISOWEEKNUM']);
  const canonical = (name) => {
    const n = String(name).toUpperCase().replace(/^_XLFN\./, '').replace(/^_XLWS\./, '');
    return FR_TO_EN[n] || n;
  };

  // ----------------------------------------------------------- jetons
  const SHEET_RE = "(?:'(?:[^']|'')+'|[A-Za-zÀ-ÖØ-öø-ÿ_][\\wÀ-ÖØ-öø-ÿ.]*)!";
  const CELL_RE = '\\$?[A-Za-z]{1,2}\\$?\\d{1,5}';
  const COLR_RE = '\\$?[A-Za-z]{1,2}:\\$?[A-Za-z]{1,2}';
  const REF_RE = new RegExp(`^(${SHEET_RE})?(${CELL_RE}(?::${CELL_RE})?|${COLR_RE})(?![A-Za-z0-9_(.!])`);
  const unquoteSheet = (s) => (s.startsWith("'") ? s.slice(1, -1).replace(/''/g, "'") : s);

  // Découpe une formule (sans le « = ») en jetons
  //   { t: 'num'|'str'|'ref'|'id'|'op'|'err', v, src }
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
      const rest = s.slice(i);
      if (c === '"') {
        let j = i + 1; let out = '';
        while (j < s.length) {
          if (s[j] === '"' && s[j + 1] === '"') { out += '"'; j += 2; continue; }
          if (s[j] === '"') break;
          out += s[j++];
        }
        if (s[j] !== '"') throw E.VALUE;
        toks.push({ t: 'str', v: out, src: s.slice(i, j + 1) }); i = j + 1; continue;
      }
      if (c === '#') {
        const m = /^#(DIV\/0!|VALEUR!|VALUE!|REF!|NOM\?|NAME\?|N\/A|NOMBRE!|NUM!|CYCLE!)/i.exec(rest);
        if (!m) throw E.VALUE;
        toks.push({ t: 'err', v: ERROR_CODES[m[0].toUpperCase()], src: m[0] }); i += m[0].length; continue;
      }
      const inFunction = fnStack.includes(true);
      const frNum = (french || !inFunction) && /^\d+,\d+([eE][+-]?\d+)?/.exec(rest);
      if (frNum) { toks.push({ t: 'num', v: parseFloat(frNum[0].replace(',', '.')), src: frNum[0] }); i += frNum[0].length; continue; }
      const num = /^(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?/.exec(rest);
      if (num) { toks.push({ t: 'num', v: parseFloat(num[0]), src: num[0] }); i += num[0].length; continue; }
      const ref = REF_RE.exec(rest);
      if (ref) {
        const sheet = ref[1] ? unquoteSheet(ref[1].slice(0, -1)) : null;
        toks.push({ t: 'ref', v: ref[2].replace(/\$/g, ''), sheet, src: ref[0] });
        i += ref[0].length; continue;
      }
      const id = /^[A-Za-zÀ-ÖØ-öø-ÿ_][A-Za-z0-9À-ÖØ-öø-ÿ._]*/.exec(rest);
      if (id) { toks.push({ t: 'id', v: id[0].toUpperCase(), src: id[0] }); i += id[0].length; continue; }
      const op = /^(<>|<=|>=|[-+*/^&=<>(),;%:])/.exec(rest);
      if (op) {
        if (op[0] === '(') fnStack.push(!!toks.length && toks[toks.length - 1].t === 'id');
        else if (op[0] === ')') fnStack.pop();
        toks.push({ t: 'op', v: op[0] === ';' ? ',' : op[0], src: op[0] }); i += op[0].length; continue; // « ; » comme à la française
      }
      throw E.VALUE;
    }
    return toks;
  }

  // Analyse d'une référence « A1 », « A1:B3 », « A:C » -> { from, to } (to.row = null pour une colonne entière)
  function parseRefText(v) {
    const [a, b] = v.split(':');
    if (/^[A-Za-z]{1,2}$/.test(a)) {
      const c1 = colToIndex(a), c2 = colToIndex(b);
      if (c1 >= MAX_COLS || c2 >= MAX_COLS) return null;
      return { from: { col: c1, row: 0 }, to: { col: c2, row: null }, wholeCol: true };
    }
    const from = parseAddress(a);
    const to = b ? parseAddress(b) : from;
    if (!from || !to) return null;
    return { from, to };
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
      return parsePercent();
    }
    function parsePercent() {
      let e = parsePrimary();
      while (isOp('%')) { p++; e = { k: 'pct', a: e }; }
      return e;
    }
    function parsePrimary() {
      const t = peek();
      if (!t) throw E.VALUE;
      if (t.t === 'num') { p++; return { k: 'lit', v: t.v }; }
      if (t.t === 'str') { p++; return { k: 'lit', v: t.v }; }
      if (t.t === 'err') { p++; return { k: 'lit', v: t.v }; }
      if (t.t === 'ref') {
        p++;
        const r = parseRefText(t.v);
        if (!r) throw E.REF;
        return { k: 'ref', sheet: t.sheet, ...r };
      }
      if (t.t === 'id') {
        p++;
        if ((t.v === 'TRUE' || t.v === 'VRAI') && !isOp('(')) return { k: 'lit', v: true };
        if ((t.v === 'FALSE' || t.v === 'FAUX') && !isOp('(')) return { k: 'lit', v: false };
        if (!isOp('(')) return { k: 'lit', v: E.NAME };
        expect('(');
        const args = [];
        if (!isOp(')')) {
          args.push(isOp(',') ? { k: 'lit', v: '' } : parseCompare());
          while (isOp(',')) { p++; args.push(isOp(',') || isOp(')') ? { k: 'lit', v: '' } : parseCompare()); }
        }
        expect(')');
        return { k: 'call', name: canonical(t.v), args };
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

  // ----------------------------------------------------------- dates (numéros de série comme Excel)
  const DAY_MS = 86400000;
  const EPOCH = Date.UTC(1899, 11, 30);
  function dateToSerial(y, m, d) { return (Date.UTC(y, m - 1, d) - EPOCH) / DAY_MS; }
  function serialToDate(n) { return new Date(EPOCH + Math.round(n * DAY_MS)); } // UTC
  function nowSerial(withTime) {
    const d = new Date();
    const base = dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate());
    return withTime ? base + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400 : base;
  }
  const MONTHS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  const DAYS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
  const pad = (n, w = 2) => String(n).padStart(w, '0');

  // ----------------------------------------------------------- saisie d'une cellule
  // Interprète ce qui est tapé (hors formule) : nombre, pourcentage, montant en euros, date, heure…
  // Renvoie { v, fmt } (fmt : format suggéré pour la cellule) ou { v } pour un texte.
  const NUM_FR = /^[-+]?(\d{1,3}(?:[   ]\d{3})+|\d+)(?:[,.](\d+))?$/;
  function parseNumberText(t) {
    const s = t.trim();
    if (/^[-+]?(\d+\.?\d*|\.\d+)[eE][-+]?\d+$/.test(s)) return Number(s);
    if (/^[-+]?\d+\.\d+\.\d+/.test(s) || /^[-+]?\d+,\d+,\d+/.test(s)) return null;
    const m = NUM_FR.exec(s);
    if (!m) return null;
    return Number(s.replace(/[   ]/g, '').replace(',', '.'));
  }
  function parseInput(raw) {
    if (raw === undefined || raw === null) return { v: '' };
    const s = String(raw);
    const t = s.trim();
    if (t === '') return { v: '' };
    if (s.startsWith("'")) return { v: s.slice(1) };
    const n = parseNumberText(t);
    if (n !== null) return { v: n };
    let m = /^([-+]?[\d   ]+(?:[,.]\d+)?)\s*%$/.exec(t);
    if (m) { const x = parseNumberText(m[1]); if (x !== null) return { v: x / 100, fmt: 'percent' }; }
    m = /^([-+]?[\d   ]+(?:[,.]\d+)?)\s*€$/.exec(t) || /^€\s*([-+]?[\d   ]+(?:[,.]\d+)?)$/.exec(t);
    if (m) { const x = parseNumberText(m[1]); if (x !== null) return { v: x, fmt: 'currency' }; }
    // Dates : 25/12/2026, 25/12/26, 25-12-2026, 2026-12-25, avec heure facultative
    m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
    let y, mo, d, hh, mi, ss;
    if (m) { d = +m[1]; mo = +m[2]; y = +m[3]; if (m[3].length === 2) y += y < 30 ? 2000 : 1900; [hh, mi, ss] = [m[4], m[5], m[6]]; }
    else if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t))) { y = +m[1]; mo = +m[2]; d = +m[3]; [hh, mi, ss] = [m[4], m[5], m[6]]; }
    if (y !== undefined) {
      const dt = new Date(Date.UTC(y, mo - 1, d));
      if (dt.getUTCFullYear() === y && dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d) {
        let v = dateToSerial(y, mo, d);
        if (hh !== undefined) {
          if (+hh > 23 || +mi > 59 || +(ss || 0) > 59) return { v: s };
          v += (+hh * 3600 + +mi * 60 + +(ss || 0)) / 86400;
          return { v, fmt: 'datetime' };
        }
        return { v, fmt: 'date' };
      }
      return { v: s };
    }
    m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t);
    if (m && +m[1] < 24 && +m[2] < 60 && +(m[3] || 0) < 60) return { v: (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400, fmt: 'time' };
    if (/^(TRUE|VRAI)$/i.test(t)) return { v: true };
    if (/^(FALSE|FAUX)$/i.test(t)) return { v: false };
    if (ERROR_CODES[t.toUpperCase()]) return { v: ERROR_CODES[t.toUpperCase()] };
    return { v: s };
  }

  // ----------------------------------------------------------- affichage
  function formatNumber(n) {
    if (!Number.isFinite(n)) return E.NUM.code;
    if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
    const r = Number(n.toPrecision(15));
    if (Math.abs(r) >= 1e15 || (Math.abs(r) < 1e-9 && r !== 0)) return r.toExponential(5).replace(/\.?0+e/, 'e').toUpperCase();
    return String(Math.round(r * 1e10) / 1e10);
  }
  // Groupe les milliers avec une espace insécable : 1 234 567
  function groupThousands(intPart) { return intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ' '); }
  function fixed(n, dec, group) {
    const neg = n < 0;
    let s = Math.abs(n).toFixed(Math.max(0, Math.min(15, dec)));
    let [i, f] = s.split('.');
    if (group) i = groupThousands(i);
    s = f ? i + ',' + f : i;
    return (neg && /[1-9]/.test(s) ? '-' : '') + s;
  }
  function formatDate(n, withTime, timeOnly) {
    const d = serialToDate(n);
    const date = `${pad(d.getUTCDate())}/${pad(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`;
    const time = `${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}`;
    if (timeOnly) return time + (d.getUTCSeconds() ? ':' + pad(d.getUTCSeconds()) : '');
    return withTime ? date + ' ' + time : date;
  }
  // Valeur -> texte affiché, selon le format de la cellule
  //   fmt : undefined (standard) | number | currency | percent | date | datetime | time | longdate | text
  function formatValue(v, fmt, dec) {
    if (isErr(v)) return v.code;
    if (v === undefined || v === null || v === '') return '';
    if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
    if (typeof v !== 'number') return String(v);
    if (!Number.isFinite(v)) return E.NUM.code;
    const d = dec === undefined || dec === null ? null : dec;
    switch (fmt) {
      case 'number': return fixed(v, d ?? 2, true);
      case 'currency': return fixed(v, d ?? 2, true) + ' €';
      case 'percent': return fixed(v * 100, d ?? 0, true) + ' %';
      case 'date': return formatDate(v);
      case 'datetime': return formatDate(v, true);
      case 'time': return formatDate(v, false, true);
      case 'longdate': {
        const x = serialToDate(v);
        return `${DAYS[x.getUTCDay()]} ${x.getUTCDate()} ${MONTHS[x.getUTCMonth()]} ${x.getUTCFullYear()}`;
      }
      case 'scientific': return v.toExponential(d ?? 2).replace('.', ',').toUpperCase();
      default:
        if (d !== null) return fixed(v, d, false);
        return formatNumber(v).replace('.', ',');
    }
  }

  // Format personnalisé (fonction TEXTE) : "0,00", "# ##0", "0%", "jj/mm/aaaa", "mmmm aaaa", "hh:mm"…
  function formatCode(v, code) {
    code = String(code);
    if (typeof v !== 'number') return toText(v);
    const isDate = /[jJdDaAyYhHsS]/.test(code.replace(/"[^"]*"/g, '')) || /^m+$/i.test(code);
    if (isDate) {
      const d = serialToDate(v);
      const parts = { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), wd: d.getUTCDay(), h: d.getUTCHours(), mi: d.getUTCMinutes(), s: d.getUTCSeconds() };
      let out = '';
      let lastWasHour = false;
      const re = /"([^"]*)"|(j{1,4}|d{1,4}|m{1,5}|a{2,4}|y{2,4}|h{1,2}|s{1,2}|M{1,5}|J{1,4}|D{1,4}|A{2,4}|Y{2,4}|H{1,2}|S{1,2})|([\s\S])/g;
      let m;
      while ((m = re.exec(code))) {
        if (m[1] !== undefined) { out += m[1]; continue; }
        if (m[3] !== undefined) { out += m[3]; continue; }
        const tk = m[2].toLowerCase();
        const c = tk[0];
        if (c === 'j' || c === 'd') {
          out += tk.length === 1 ? parts.d : tk.length === 2 ? pad(parts.d) : tk.length === 3 ? DAYS[parts.wd].slice(0, 3) + '.' : DAYS[parts.wd];
          lastWasHour = false;
        } else if (c === 'm') {
          const rest = code.slice(re.lastIndex);
          const minutes = (lastWasHour || /^[^"a-zA-Z]*s/i.test(rest)) && tk.length <= 2;
          if (minutes) out += tk.length === 1 ? parts.mi : pad(parts.mi);
          else out += tk.length === 1 ? parts.m : tk.length === 2 ? pad(parts.m) : tk.length === 3 ? MONTHS[parts.m - 1].slice(0, 4).replace(/\.?$/, '.') : MONTHS[parts.m - 1];
          lastWasHour = false;
        } else if (c === 'a' || c === 'y') { out += tk.length === 2 ? pad(parts.y % 100) : parts.y; lastWasHour = false; }
        else if (c === 'h') { out += tk.length === 1 ? parts.h : pad(parts.h); lastWasHour = true; }
        else if (c === 's') { out += tk.length === 1 ? parts.s : pad(parts.s); lastWasHour = false; }
      }
      return out;
    }
    const clean = code.replace(/"([^"]*)"/g, '$1');
    const first = clean.search(/[0#]/);
    if (first < 0) return clean;
    let last = -1;
    for (let i = clean.length - 1; i >= 0; i--) if (/[0#]/.test(clean[i])) { last = i; break; }
    const prefix = clean.slice(0, first);
    const body = clean.slice(first, last + 1);
    let suffix = clean.slice(last + 1);
    const percent = clean.includes('%');
    // Décimales : après la dernière virgule (écriture française) ou le point
    const dm = /[,.]([0#]+)$/.exec(body);
    const dec = dm ? dm[1].length : 0;
    const group = /[0#][  ][0#]{3}/.test(body) || /[0#],[0#]{3}[.]/.test(body) || /#,##0$/.test(body);
    const x = percent ? v * 100 : v;
    return prefix.replace('%', '') + fixed(x, dec, group) + suffix;
  }

  // ----------------------------------------------------------- calcul
  // Convertit une valeur en nombre (pour + - * /) ; renvoie une erreur si impossible
  function toNumber(v) {
    if (isErr(v)) return v;
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'number') return v;
    const p = parseInput(String(v));
    return typeof p.v === 'number' ? p.v : E.VALUE;
  }
  function toText(v) {
    if (isErr(v)) return v.code;
    if (v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'VRAI' : 'FAUX';
    if (typeof v === 'number') return formatNumber(v).replace('.', ',');
    return String(v);
  }
  function toBool(v) {
    if (isErr(v)) return v;
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (v === '' || v === null || v === undefined) return false;
    if (/^(VRAI|TRUE)$/i.test(v)) return true;
    if (/^(FAUX|FALSE)$/i.test(v)) return false;
    const n = toNumber(v);
    return isErr(n) ? E.VALUE : n !== 0;
  }
  function compare(a, b) {
    if (a === '' || a === null || a === undefined) a = typeof b === 'number' ? 0 : typeof b === 'boolean' ? false : '';
    if (b === '' || b === null || b === undefined) b = typeof a === 'number' ? 0 : typeof a === 'boolean' ? false : '';
    // Ordre d'Excel : nombres < textes < booléens
    const rank = (x) => (typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : 2);
    if (rank(a) !== rank(b)) return rank(a) < rank(b) ? -1 : 1;
    if (typeof a === 'string') {
      const r = a.localeCompare(b, 'fr', { sensitivity: 'base' });
      return r < 0 ? -1 : r > 0 ? 1 : 0;
    }
    if (typeof a === 'boolean') return a === b ? 0 : a ? 1 : -1;
    return a < b ? -1 : a > b ? 1 : 0;
  }
  // Comparaison pour le tri : vides toujours à la fin
  function sortCompare(a, b) {
    const ea = a === '' || a === null || a === undefined, eb = b === '' || b === null || b === undefined;
    if (ea || eb) return ea === eb ? 0 : ea ? 1 : -1;
    if (isErr(a) || isErr(b)) return isErr(a) === isErr(b) ? 0 : isErr(a) ? 1 : -1;
    return compare(a, b);
  }

  // Critère de NB.SI, SOMME.SI… : 5, ">10", "<>x", "a*", ""
  function makeCriterion(c) {
    if (isErr(c)) return (v) => isErr(v) && v.code === c.code;
    if (typeof c === 'number' || typeof c === 'boolean') return (v) => v === c || (typeof v === 'string' && toNumber(v) === c);
    const s = String(c ?? '');
    const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(s);
    const op = m[1] || '=';
    const target = m[2];
    const p = parseInput(target);
    const isNum = target !== '' && typeof p.v === 'number';
    if (isNum) {
      const n = p.v;
      return (v) => {
        if (typeof v !== 'number') return op === '<>';
        return { '=': v === n, '<>': v !== n, '<': v < n, '>': v > n, '<=': v <= n, '>=': v >= n }[op];
      };
    }
    if (target === '') {
      if (op === '=') return (v) => v === '' || v === null || v === undefined;
      if (op === '<>') return (v) => !(v === '' || v === null || v === undefined);
    }
    const wild = /[*?]/.test(target);
    const re = wild ? new RegExp('^' + target.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '[\\s\\S]*').replace(/\?/g, '[\\s\\S]') + '$', 'i') : null;
    const low = target.toLowerCase();
    const eq = (v) => {
      if (typeof v === 'boolean') return (v ? 'vrai' : 'faux') === low || (v ? 'true' : 'false') === low;
      const t = toText(v).toLowerCase();
      return re ? re.test(t) : t === low;
    };
    if (op === '=') return eq;
    if (op === '<>') return (v) => !eq(v);
    return (v) => {
      if (typeof v !== 'string' || v === '') return false;
      const r = compare(v, target);
      return { '<': r < 0, '>': r > 0, '<=': r <= 0, '>=': r >= 0 }[op];
    };
  }

  // ctx : { value(addr, sheet), sheet, env }
  function evaluateTree(node, ctx) {
    switch (node.k) {
      case 'lit': return node.v;
      case 'neg': {
        const v = toNumber(single(evaluateTree(node.a, ctx)));
        return isErr(v) ? v : -v;
      }
      case 'pct': {
        const v = toNumber(single(evaluateTree(node.a, ctx)));
        return isErr(v) ? v : v / 100;
      }
      case 'ref': return rangeValues(node, ctx);
      case 'bin': {
        const a = single(evaluateTree(node.a, ctx));
        const b = single(evaluateTree(node.b, ctx));
        if (isErr(a)) return a;
        if (isErr(b)) return b;
        if (node.op === '&') return toText(a) + toText(b);
        if (['=', '<>', '<', '>', '<=', '>='].includes(node.op)) {
          const c = compare(a, b);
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
          case '^': { const r = Math.pow(x, y); return Number.isFinite(r) ? r : E.NUM; }
        }
        return E.VALUE;
      }
      case 'call': return callFunction(node, ctx);
    }
    return E.VALUE;
  }
  // Une plage utilisée là où une seule valeur est attendue : #VALEUR!
  const single = (v) => (v && v.range ? (v.range.length === 1 ? v.range[0] : E.VALUE) : v);

  function refBounds(node, ctx) {
    const sheet = node.sheet || ctx.sheet;
    if (node.sheet && ctx.env.hasSheet && !ctx.env.hasSheet(node.sheet)) throw E.REF;
    const c1 = Math.min(node.from.col, node.to.col), c2 = Math.max(node.from.col, node.to.col);
    let r1, r2;
    if (node.wholeCol) { r1 = 0; r2 = Math.max(0, (ctx.env.maxRow ? ctx.env.maxRow(sheet) : 1000) - 1); }
    else { r1 = Math.min(node.from.row, node.to.row); r2 = Math.max(node.from.row, node.to.row); }
    return { sheet, c1, c2, r1, r2 };
  }
  // Valeurs d'une référence : une cellule seule -> sa valeur ; une plage -> { range, rows, cols }
  function rangeValues(node, ctx, asRange = false) {
    const { sheet, c1, c2, r1, r2 } = refBounds(node, ctx);
    if (c1 === c2 && r1 === r2 && !asRange) return ctx.value(addressOf(c1, r1), sheet);
    const out = [];
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(ctx.value(addressOf(c, r), sheet));
    return { range: out, rows: r2 - r1 + 1, cols: c2 - c1 + 1, r1, c1 };
  }

  // Liste de valeurs d'un argument (plage ou valeur seule)
  function flat(v) { return v && v.range ? v.range : [v]; }
  // Dans une fonction, une référence est toujours lue comme une plage (une cellule texte est ignorée par SOMME)
  const evalArg = (n, ctx) => (n.k === 'ref' ? rangeValues(n, ctx, true) : evaluateTree(n, ctx));
  const asGrid = (v) => (v && v.range ? v : { range: [v], rows: 1, cols: 1 });

  function numbersOf(args, ctx) {
    const out = [];
    for (const a of args) {
      const v = evalArg(a, ctx);
      if (isErr(v)) throw v;
      if (v && v.range) {
        for (const x of v.range) { if (isErr(x)) throw x; if (typeof x === 'number') out.push(x); }
      } else {
        const n = toNumber(v);
        if (isErr(n)) throw n;
        out.push(n);
      }
    }
    return out;
  }
  const sum = (xs) => xs.reduce((a, b) => a + b, 0);
  function variance(xs, sample) {
    if (xs.length < (sample ? 2 : 1)) throw E.DIV0;
    const m = sum(xs) / xs.length;
    return sum(xs.map((x) => (x - m) ** 2)) / (xs.length - (sample ? 1 : 0));
  }

  // Recherche exacte (avec jokers pour le texte) ou approchée (liste triée croissante)
  function lookupIndex(list, needle, mode) {
    if (mode === 0) {
      const match = typeof needle === 'string' ? makeCriterion(needle.replace(/^([<>=])/, '=$1')) : (v) => compare(v, needle) === 0 && typeof v === typeof needle;
      for (let i = 0; i < list.length; i++) if (match(list[i])) return i;
      return -1;
    }
    let best = -1;
    for (let i = 0; i < list.length; i++) {
      const v = list[i];
      if (v === '' || v === null || v === undefined || isErr(v)) continue;
      if (typeof v !== typeof needle && !(typeof needle === 'number' && typeof v === 'number')) continue;
      const c = compare(v, needle);
      if (mode === 1 ? c <= 0 : c >= 0) best = i;
      else if (mode === 1) break;
    }
    return best;
  }

  // Couples (plage, critère) des fonctions *.SI.ENS
  function criteriaMask(args, start, ctx, size) {
    const mask = new Array(size).fill(true);
    for (let i = start; i + 1 < args.length; i += 2) {
      const r = asGrid(evalArg(args[i], ctx));
      if (r.range.length !== size) throw E.VALUE;
      const crit = makeCriterion(single(evaluateTree(args[i + 1], ctx)));
      r.range.forEach((v, j) => { if (mask[j] && !crit(v)) mask[j] = false; });
    }
    return mask;
  }

  function addMonths(serial, months) {
    const d = serialToDate(serial);
    const y = d.getUTCFullYear(), m = d.getUTCMonth() + months, day = d.getUTCDate();
    const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    return dateToSerial(new Date(Date.UTC(y, m, 1)).getUTCFullYear(), new Date(Date.UTC(y, m, 1)).getUTCMonth() + 1, Math.min(day, last));
  }
  function isoWeek(serial) {
    const d = serialToDate(Math.floor(serial));
    const day = (d.getUTCDay() + 6) % 7;
    d.setUTCDate(d.getUTCDate() - day + 3);
    const firstThursday = new Date(Date.UTC(d.getUTCFullYear(), 0, 4));
    return 1 + Math.round(((d - firstThursday) / DAY_MS - 3 + ((firstThursday.getUTCDay() + 6) % 7)) / 7);
  }

  function callFunction(node, ctx) {
    const { name, args } = node;
    const need = (n, max = Infinity) => { if (args.length < n || args.length > max) throw E.VALUE; };
    const arg = (i) => { const v = single(evaluateTree(args[i], ctx)); if (isErr(v)) throw v; return v; };
    const num = (i, def) => {
      if (i >= args.length || (def !== undefined && args[i].k === 'lit' && args[i].v === '')) { if (def === undefined) throw E.VALUE; return def; }
      const n = toNumber(arg(i));
      if (isErr(n)) throw n;
      return n;
    };
    const text = (i, def) => (i >= args.length ? def : toText(arg(i)));
    const bool = (i, def) => { if (i >= args.length) return def; const b = toBool(arg(i)); if (isErr(b)) throw b; return b; };
    const tryArg = (i) => { try { return single(evaluateTree(args[i], ctx)); } catch (e) { if (isErr(e)) return e; throw e; } };
    const round = (x, d, fn) => { const f = Math.pow(10, Math.trunc(d)); return fn(Number((x * f).toPrecision(15))) / f; };
    switch (name) {
      // --- maths
      case 'SUM': return sum(numbersOf(args, ctx));
      case 'PRODUCT': { const xs = numbersOf(args, ctx); return xs.length ? xs.reduce((a, b) => a * b, 1) : 0; }
      case 'SUMPRODUCT': {
        need(1);
        const grids = args.map((a) => asGrid(evalArg(a, ctx)));
        const n = grids[0].range.length;
        if (grids.some((g) => g.range.length !== n)) throw E.VALUE;
        let s = 0;
        for (let i = 0; i < n; i++) s += grids.reduce((p, g) => { const v = g.range[i]; if (isErr(v)) throw v; return p * (typeof v === 'number' ? v : 0); }, 1);
        return s;
      }
      case 'ROUND': need(1, 2); return round(num(0), num(1, 0), (x) => Math.sign(x) * Math.round(Math.abs(x)));
      case 'ROUNDUP': need(1, 2); return round(num(0), num(1, 0), (x) => Math.sign(x) * Math.ceil(Math.abs(x)));
      case 'ROUNDDOWN': case 'TRUNC': need(1, 2); return round(num(0), num(1, 0), (x) => Math.sign(x) * Math.floor(Math.abs(x)));
      case 'INT': need(1, 1); return Math.floor(num(0));
      case 'MOD': { need(2, 2); const a = num(0), b = num(1); if (b === 0) return E.DIV0; return a - b * Math.floor(a / b); }
      case 'ABS': need(1, 1); return Math.abs(num(0));
      case 'SQRT': { need(1, 1); const x = num(0); return x < 0 ? E.NUM : Math.sqrt(x); }
      case 'POWER': { need(2, 2); const r = Math.pow(num(0), num(1)); return Number.isFinite(r) ? r : E.NUM; }
      case 'EXP': need(1, 1); return Math.exp(num(0));
      case 'LN': { need(1, 1); const x = num(0); return x <= 0 ? E.NUM : Math.log(x); }
      case 'LOG10': { need(1, 1); const x = num(0); return x <= 0 ? E.NUM : Math.log10(x); }
      case 'LOG': { need(1, 2); const x = num(0), b = num(1, 10); return x <= 0 || b <= 0 || b === 1 ? E.NUM : Math.log(x) / Math.log(b); }
      case 'PI': need(0, 0); return Math.PI;
      case 'SIGN': need(1, 1); return Math.sign(num(0));
      case 'CEILING': case 'FLOOR': {
        need(1, 2);
        const x = num(0), m = num(1, 1);
        if (m === 0) return 0;
        const q = x / m;
        return (name === 'CEILING' ? Math.ceil(Number(q.toPrecision(15))) : Math.floor(Number(q.toPrecision(15)))) * m;
      }
      case 'RAND': need(0, 0); return Math.random();
      case 'RANDBETWEEN': { need(2, 2); const a = Math.ceil(num(0)), b = Math.floor(num(1)); if (b < a) return E.NUM; return a + Math.floor(Math.random() * (b - a + 1)); }
      // --- statistiques
      case 'AVERAGE': { const xs = numbersOf(args, ctx); return xs.length ? sum(xs) / xs.length : E.DIV0; }
      case 'MIN': { const xs = numbersOf(args, ctx); return xs.length ? Math.min(...xs) : 0; }
      case 'MAX': { const xs = numbersOf(args, ctx); return xs.length ? Math.max(...xs) : 0; }
      case 'MEDIAN': {
        const xs = numbersOf(args, ctx).sort((a, b) => a - b);
        if (!xs.length) return E.NUM;
        const h = Math.floor(xs.length / 2);
        return xs.length % 2 ? xs[h] : (xs[h - 1] + xs[h]) / 2;
      }
      case 'MODE': {
        const xs = numbersOf(args, ctx);
        const counts = new Map();
        let best = null, bestN = 1;
        for (const x of xs) { const n = (counts.get(x) || 0) + 1; counts.set(x, n); if (n > bestN) { best = x; bestN = n; } }
        return best === null ? E.NA : best;
      }
      case 'STDEV': return Math.sqrt(variance(numbersOf(args, ctx), true));
      case 'STDEVP': return Math.sqrt(variance(numbersOf(args, ctx), false));
      case 'VAR': return variance(numbersOf(args, ctx), true);
      case 'LARGE': case 'SMALL': {
        need(2, 2);
        const xs = numbersOf([args[0]], ctx).sort((a, b) => (name === 'LARGE' ? b - a : a - b));
        const k = Math.ceil(num(1));
        return k < 1 || k > xs.length ? E.NUM : xs[k - 1];
      }
      case 'RANK': {
        need(2, 3);
        const x = num(0);
        const xs = numbersOf([args[1]], ctx);
        const asc = num(2, 0) !== 0;
        if (!xs.includes(x)) return E.NA;
        return 1 + xs.filter((y) => (asc ? y < x : y > x)).length;
      }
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
      case 'COUNTBLANK': {
        need(1, 1);
        return flat(evalArg(args[0], ctx)).filter((x) => x === '' || x === null || x === undefined).length;
      }
      case 'COUNTIF': {
        need(2, 2);
        const crit = makeCriterion(arg(1));
        return flat(evalArg(args[0], ctx)).filter(crit).length;
      }
      case 'COUNTIFS': {
        need(2);
        if (args.length % 2) throw E.VALUE;
        const size = asGrid(evalArg(args[0], ctx)).range.length;
        return criteriaMask(args, 0, ctx, size).filter(Boolean).length;
      }
      case 'SUMIF': case 'AVERAGEIF': {
        need(2, 3);
        const crit = makeCriterion(arg(1));
        const test = asGrid(evalArg(args[0], ctx));
        const vals = args[2] ? asGrid(evalArg(args[2], ctx)) : test;
        const xs = [];
        test.range.forEach((v, i) => {
          if (!crit(v)) return;
          const x = vals.range[i];
          if (isErr(x)) throw x;
          if (typeof x === 'number') xs.push(x);
        });
        if (name === 'SUMIF') return sum(xs);
        return xs.length ? sum(xs) / xs.length : E.DIV0;
      }
      case 'SUMIFS': case 'AVERAGEIFS': case 'MAXIFS': case 'MINIFS': {
        need(3);
        if (args.length % 2 === 0) throw E.VALUE;
        const vals = asGrid(evalArg(args[0], ctx));
        const mask = criteriaMask(args, 1, ctx, vals.range.length);
        const xs = [];
        vals.range.forEach((x, i) => { if (!mask[i]) return; if (isErr(x)) throw x; if (typeof x === 'number') xs.push(x); });
        if (name === 'SUMIFS') return sum(xs);
        if (name === 'AVERAGEIFS') return xs.length ? sum(xs) / xs.length : E.DIV0;
        if (!xs.length) return 0;
        return name === 'MAXIFS' ? Math.max(...xs) : Math.min(...xs);
      }
      // --- logique
      case 'IF': {
        need(2, 3);
        const c = toBool(arg(0));
        if (isErr(c)) return c;
        if (c) return single(evaluateTree(args[1], ctx));
        return args.length > 2 ? single(evaluateTree(args[2], ctx)) : false;
      }
      case 'IFS': {
        need(2);
        for (let i = 0; i + 1 < args.length; i += 2) {
          const c = toBool(arg(i));
          if (isErr(c)) return c;
          if (c) return single(evaluateTree(args[i + 1], ctx));
        }
        return E.NA;
      }
      case 'IFERROR': { need(2, 2); const v = tryArg(0); return isErr(v) ? single(evaluateTree(args[1], ctx)) : v; }
      case 'IFNA': { need(2, 2); const v = tryArg(0); return isErr(v) && v.code === '#N/A' ? single(evaluateTree(args[1], ctx)) : v; }
      case 'AND': case 'OR': case 'XOR': {
        const vals = [];
        for (const a of args) for (const x of flat(evalArg(a, ctx))) {
          if (isErr(x)) return x;
          if (x === null || x === undefined || x === '') continue;
          const b = typeof x === 'string' && a.k === 'ref' ? null : toBool(x);
          if (isErr(b)) return b;
          if (b !== null) vals.push(b);
        }
        if (!vals.length) return E.VALUE;
        if (name === 'AND') return vals.every(Boolean);
        if (name === 'OR') return vals.some(Boolean);
        return vals.filter(Boolean).length % 2 === 1;
      }
      case 'NOT': { need(1, 1); return !bool(0); }
      case 'TRUE': return true;
      case 'FALSE': return false;
      case 'CHOOSE': {
        need(2);
        const i = Math.trunc(num(0));
        if (i < 1 || i >= args.length) return E.VALUE;
        return single(evaluateTree(args[i], ctx));
      }
      // --- recherche
      case 'VLOOKUP': case 'HLOOKUP': {
        need(3, 4);
        const needle = arg(0);
        const g = asGrid(evalArg(args[1], ctx));
        const idx = Math.trunc(num(2));
        const approx = args.length > 3 && !(args[3].k === 'lit' && args[3].v === '') ? bool(3, true) : args.length > 3 ? false : true;
        const vertical = name === 'VLOOKUP';
        const outer = vertical ? g.rows : g.cols;
        const inner = vertical ? g.cols : g.rows;
        if (idx < 1) return E.VALUE;
        if (idx > inner) return E.REF;
        const at = (o, i) => (vertical ? g.range[o * g.cols + i] : g.range[i * g.cols + o]);
        const keys = Array.from({ length: outer }, (_, o) => at(o, 0));
        const k = lookupIndex(keys, needle, approx ? 1 : 0);
        return k < 0 ? E.NA : at(k, idx - 1);
      }
      case 'XLOOKUP': {
        need(3, 4);
        const needle = arg(0);
        const look = asGrid(evalArg(args[1], ctx));
        const ret = asGrid(evalArg(args[2], ctx));
        const k = lookupIndex(look.range, needle, 0);
        if (k < 0) return args.length > 3 ? single(evaluateTree(args[3], ctx)) : E.NA;
        if (ret.range.length === look.range.length) return ret.range[k];
        // Plage renvoyée plus large : on renvoie la première valeur de la ligne/colonne trouvée
        if (look.cols === 1 && ret.rows === look.rows) return ret.range[k * ret.cols];
        if (look.rows === 1 && ret.cols === look.cols) return ret.range[k];
        return E.VALUE;
      }
      case 'MATCH': {
        need(2, 3);
        const needle = arg(0);
        const g = asGrid(evalArg(args[1], ctx));
        const type = Math.sign(num(2, 1));
        const k = lookupIndex(g.range, needle, type === 0 ? 0 : type);
        return k < 0 ? E.NA : k + 1;
      }
      case 'INDEX': {
        need(2, 3);
        const g = asGrid(evalArg(args[0], ctx));
        let r = Math.trunc(num(1));
        let c = Math.trunc(num(2, 1));
        if (g.rows === 1 && args.length === 2) { c = r; r = 1; }
        if (r < 1 || c < 1 || r > g.rows || c > g.cols) return E.REF;
        return g.range[(r - 1) * g.cols + (c - 1)];
      }
      case 'ROW': case 'COLUMN': {
        need(0, 1);
        if (!args.length) return name === 'ROW' ? ctx.here.row + 1 : ctx.here.col + 1;
        if (args[0].k !== 'ref') return E.VALUE;
        const b = refBounds(args[0], ctx);
        return name === 'ROW' ? b.r1 + 1 : b.c1 + 1;
      }
      case 'ROWS': case 'COLUMNS': {
        need(1, 1);
        const g = asGrid(evalArg(args[0], ctx));
        return name === 'ROWS' ? g.rows : g.cols;
      }
      // --- texte
      case 'CONCAT': case 'CONCATENATE': {
        let s = '';
        for (const a of args) for (const x of flat(evalArg(a, ctx))) { if (isErr(x)) return x; s += toText(x); }
        return s;
      }
      case 'TEXTJOIN': {
        need(3);
        const sep = text(0);
        const skip = bool(1);
        const parts = [];
        for (const a of args.slice(2)) for (const x of flat(evalArg(a, ctx))) {
          if (isErr(x)) return x;
          if (skip && (x === '' || x === null || x === undefined)) continue;
          parts.push(toText(x));
        }
        return parts.join(sep);
      }
      case 'LEN': need(1, 1); return text(0).length;
      case 'LEFT': { need(1, 2); const n = num(1, 1); return n < 0 ? E.VALUE : text(0).slice(0, n); }
      case 'RIGHT': { need(1, 2); const n = num(1, 1); if (n < 0) return E.VALUE; const t = text(0); return n === 0 ? '' : t.slice(-n); }
      case 'MID': { need(3, 3); const st = num(1), n = num(2); if (st < 1 || n < 0) return E.VALUE; return text(0).substr(st - 1, n); }
      case 'UPPER': need(1, 1); return text(0).toLocaleUpperCase('fr');
      case 'LOWER': need(1, 1); return text(0).toLocaleLowerCase('fr');
      case 'PROPER': need(1, 1); return text(0).toLocaleLowerCase('fr').replace(/(^|[^\p{L}])(\p{L})/gu, (_, a, b) => a + b.toLocaleUpperCase('fr'));
      case 'TRIM': need(1, 1); return text(0).trim().replace(/ {2,}/g, ' ');
      case 'SUBSTITUTE': {
        need(3, 4);
        const t = text(0), from = text(1), to = text(2);
        if (!from) return t;
        if (args.length < 4) return t.split(from).join(to);
        const nth = num(3);
        let idx = -1;
        for (let i = 0; i < nth; i++) { idx = t.indexOf(from, idx + 1); if (idx < 0) return t; }
        return t.slice(0, idx) + to + t.slice(idx + from.length);
      }
      case 'REPLACE': { need(4, 4); const t = text(0), st = num(1), n = num(2); return t.slice(0, st - 1) + text(3) + t.slice(st - 1 + n); }
      case 'FIND': case 'SEARCH': {
        need(2, 3);
        const needle = text(0), hay = text(1), st = num(2, 1);
        const i = name === 'FIND' ? hay.indexOf(needle, st - 1) : hay.toLowerCase().indexOf(needle.toLowerCase(), st - 1);
        return i < 0 ? E.VALUE : i + 1;
      }
      case 'REPT': { need(2, 2); const n = num(1); return n < 0 ? E.VALUE : text(0).repeat(Math.min(32767, Math.trunc(n))); }
      case 'EXACT': need(2, 2); return text(0) === text(1);
      case 'TEXT': need(2, 2); return formatCode(arg(0), text(1));
      case 'VALUE': { need(1, 1); const v = arg(0); return typeof v === 'number' ? v : toNumber(String(v)); }
      // --- dates
      case 'TODAY': need(0, 0); return nowSerial(false);
      case 'NOW': need(0, 0); return nowSerial(true);
      case 'DATE': {
        need(3, 3);
        const y = Math.trunc(num(0)), m = Math.trunc(num(1)), d = Math.trunc(num(2));
        const yy = y < 1900 ? y + 1900 : y;
        return (Date.UTC(yy, m - 1, d) - EPOCH) / DAY_MS;
      }
      case 'TIME': { need(3, 3); const s = (num(0) * 3600 + num(1) * 60 + num(2)) / 86400; return s - Math.floor(s); }
      case 'YEAR': need(1, 1); return serialToDate(num(0)).getUTCFullYear();
      case 'MONTH': need(1, 1); return serialToDate(num(0)).getUTCMonth() + 1;
      case 'DAY': need(1, 1); return serialToDate(num(0)).getUTCDate();
      case 'HOUR': need(1, 1); return serialToDate(num(0)).getUTCHours();
      case 'MINUTE': need(1, 1); return serialToDate(num(0)).getUTCMinutes();
      case 'SECOND': need(1, 1); return serialToDate(num(0)).getUTCSeconds();
      case 'WEEKDAY': {
        need(1, 2);
        const wd = serialToDate(num(0)).getUTCDay(); // 0 = dimanche
        const type = num(1, 1);
        if (type === 2) return wd === 0 ? 7 : wd;
        if (type === 3) return wd === 0 ? 6 : wd - 1;
        return wd + 1;
      }
      case 'ISOWEEKNUM': need(1, 1); return isoWeek(num(0));
      case 'WEEKNUM': {
        need(1, 2);
        const n = num(0), type = num(1, 1);
        if (type === 21) return isoWeek(n);
        const d = serialToDate(n);
        const jan1 = dateToSerial(d.getUTCFullYear(), 1, 1);
        const startDay = type === 2 ? 1 : 0; // 1 : semaine commençant le dimanche, 2 : le lundi
        const off = (serialToDate(jan1).getUTCDay() - startDay + 7) % 7;
        return Math.floor((Math.floor(n) - jan1 + off) / 7) + 1;
      }
      case 'DAYS': need(2, 2); return Math.floor(num(0)) - Math.floor(num(1));
      case 'DATEDIF': {
        need(3, 3);
        const a = Math.floor(num(0)), b = Math.floor(num(1));
        if (b < a) return E.NUM;
        const unit = text(2).toUpperCase();
        const da = serialToDate(a), db = serialToDate(b);
        let months = (db.getUTCFullYear() - da.getUTCFullYear()) * 12 + db.getUTCMonth() - da.getUTCMonth();
        if (db.getUTCDate() < da.getUTCDate()) months--;
        if (unit === 'J' || unit === 'D') return b - a;
        if (unit === 'M') return months;
        if (unit === 'A' || unit === 'Y') return Math.floor(months / 12);
        return E.NUM;
      }
      case 'EDATE': need(2, 2); return addMonths(Math.floor(num(0)), Math.trunc(num(1)));
      case 'EOMONTH': {
        need(2, 2);
        const d = serialToDate(addMonths(Math.floor(num(0)), Math.trunc(num(1))));
        return dateToSerial(d.getUTCFullYear(), d.getUTCMonth() + 2, 0);
      }
      case 'NETWORKDAYS': {
        need(2, 2);
        let a = Math.floor(num(0)), b = Math.floor(num(1));
        const sign = b < a ? -1 : 1;
        if (b < a) [a, b] = [b, a];
        let n = 0;
        for (let x = a; x <= b && n < 1e6; x++) { const wd = serialToDate(x).getUTCDay(); if (wd !== 0 && wd !== 6) n++; }
        return sign * n;
      }
      // --- information
      case 'ISBLANK': { need(1, 1); const v = args[0].k === 'ref' ? single(evaluateTree(args[0], ctx)) : tryArg(0); return v === '' || v === null || v === undefined; }
      case 'ISNUMBER': need(1, 1); return typeof tryArg(0) === 'number';
      case 'ISTEXT': { need(1, 1); const v = tryArg(0); return typeof v === 'string' && v !== ''; }
      case 'ISERROR': need(1, 1); return isErr(tryArg(0));
      case 'ISNA': { need(1, 1); const v = tryArg(0); return isErr(v) && v.code === '#N/A'; }
      case 'ISEVEN': need(1, 1); return Math.trunc(num(0)) % 2 === 0;
      case 'ISODD': need(1, 1); return Math.abs(Math.trunc(num(0)) % 2) === 1;
      case 'NA': return E.NA;
      default:
        return E.NAME;
    }
  }

  // Valeur d'une cellule à partir de son contenu brut (« 12 », « texte », « =A1+1 »)
  //   get(addr, sheet) -> contenu brut de la cellule (ou undefined)
  //   env : { sheet, hasSheet(nom), maxRow(feuille) } (facultatif : une seule feuille)
  function evaluateRaw(raw, get, memo = new Map(), stack = new Set(), env = {}) {
    if (raw === undefined || raw === null) return '';
    const s = String(raw);
    if (!s.startsWith('=') || s.length === 1) return parseInput(s).v;
    let tree;
    try { tree = parse(s.slice(1)); } catch (e) { return isErr(e) ? e : E.VALUE; }
    const keyOf = (addr, sheet) => (sheet ? String(sheet).toLowerCase() + '!' + addr : addr);
    const value = (addr, sheet) => {
      const key = keyOf(addr, sheet);
      if (memo.has(key)) return memo.get(key);
      if (stack.has(key)) return E.CYCLE;
      stack.add(key);
      const v = evaluateRaw(get(addr, sheet), get, memo, stack, { ...env, sheet, here: parseAddress(addr) });
      stack.delete(key);
      memo.set(key, v);
      return v;
    };
    try {
      const v = evaluateTree(tree, { value, sheet: env.sheet || null, env, here: env.here || { col: 0, row: 0 } });
      if (v && v.range) return v.range.length === 1 ? v.range[0] : E.VALUE;
      if (v === '' || v === null || v === undefined) return 0; // =A1 sur une cellule vide : 0 comme Excel
      if (typeof v === 'number' && !Number.isFinite(v)) return E.NUM;
      return v;
    } catch (e) {
      if (isErr(e)) return e;
      if (e instanceof RangeError) return E.NUM; // ex. pile trop profonde
      return E.VALUE;
    }
  }

  // Format suggéré pour le résultat d'une formule (=AUJOURDHUI() s'affiche en date)
  function formulaHint(raw) {
    const m = /^=\s*([A-Za-zÀ-ÿ.]+)\s*\(/.exec(String(raw || ''));
    if (!m) return null;
    const n = canonical(m[1]);
    if (['TODAY', 'DATE', 'EDATE', 'EOMONTH'].includes(n)) return 'date';
    if (n === 'NOW') return 'datetime';
    if (n === 'TIME') return 'time';
    return null;
  }

  // ----------------------------------------------------------- réécriture des formules
  // Parcourt les références d'une formule (hors chaînes) et les remplace : fn(ref) -> texte
  //   ref : { sheet, sheetSrc, a: {col,row,absC,absR}, b?: {…}, wholeCol }
  function rewriteRefs(raw, fn) {
    const s = String(raw);
    if (!s.startsWith('=')) return s;
    let out = '=';
    let i = 1;
    const isWordChar = (ch) => !!ch && /[A-Za-z0-9_.À-ÿ$]/.test(ch);
    while (i < s.length) {
      const c = s[i];
      if (c === '"') {
        let j = i + 1;
        while (j < s.length) { if (s[j] === '"' && s[j + 1] === '"') { j += 2; continue; } if (s[j] === '"') break; j++; }
        out += s.slice(i, j + 1); i = j + 1; continue;
      }
      if (!isWordChar(s[i - 1]) || c === "'") {
        const m = REF_RE.exec(s.slice(i));
        if (m && !(s[i - 1] === "'" )) {
          const sheetSrc = m[1] ? m[1].slice(0, -1) : null;
          const parts = m[2].split(':');
          const cellPart = (p) => {
            const mm = /^(\$?)([A-Za-z]{1,2})(\$?)(\d+)?$/.exec(p);
            return { col: colToIndex(mm[2]), absC: !!mm[1], row: mm[4] ? +mm[4] - 1 : null, absR: !!mm[3] };
          };
          const ref = { sheet: sheetSrc ? unquoteSheet(sheetSrc) : null, sheetSrc, a: cellPart(parts[0]), b: parts[1] ? cellPart(parts[1]) : null, wholeCol: parts[0].replace('$', '').match(/^[A-Za-z]+$/) !== null };
          const rep = fn(ref);
          out += rep === undefined ? m[0] : rep;
          i += m[0].length;
          continue;
        }
      }
      out += c; i++;
    }
    return out;
  }
  function refText(ref) {
    const cell = (p) => (p.absC ? '$' : '') + indexToCol(p.col) + (p.row === null ? '' : (p.absR ? '$' : '') + (p.row + 1));
    const sheet = ref.sheet !== null && ref.sheet !== undefined ? quoteSheet(ref.sheet) + '!' : '';
    return sheet + cell(ref.a) + (ref.b ? ':' + cell(ref.b) : '');
  }
  const okCell = (p) => p.col >= 0 && p.col < MAX_COLS && (p.row === null || (p.row >= 0 && p.row < MAX_ROWS));

  // Recopie : décale les références relatives (sans $) de dRow lignes et dCol colonnes
  function shiftFormula(raw, dRow, dCol) {
    return rewriteRefs(raw, (ref) => {
      const mv = (p) => ({ ...p, col: p.absC ? p.col : p.col + dCol, row: p.row === null || p.absR ? p.row : p.row + dRow });
      const r = { ...ref, a: mv(ref.a), b: ref.b ? mv(ref.b) : null };
      if (!okCell(r.a) || (r.b && !okCell(r.b))) return (ref.sheet ? quoteSheet(ref.sheet) + '!' : '') + '#REF!';
      return refText(r);
    });
  }

  // Insertion (count > 0) ou suppression (count < 0) de lignes/colonnes dans la feuille « sheet »
  //   formulaSheet : feuille où se trouve la formule (pour les références sans nom de feuille)
  function adjustRefs(raw, { sheet, axis, at, count }, formulaSheet) {
    const same = (a, b) => String(a || '').toLowerCase() === String(b || '').toLowerCase();
    return rewriteRefs(raw, (ref) => {
      const target = ref.sheet !== null ? ref.sheet : formulaSheet;
      if (!same(target, sheet)) return undefined;
      const key = axis === 'row' ? 'row' : 'col';
      if (key === 'row' && ref.wholeCol) return undefined;
      const a = { ...ref.a }, b = ref.b ? { ...ref.b } : null;
      if (count > 0) {
        if (a[key] >= at) a[key] += count;
        if (b && b[key] >= at) b[key] += count;
      } else {
        const n = -count, end = at + n; // lignes [at, end) supprimées
        const lo = b ? Math.min(a[key], b[key]) : a[key];
        const hi = b ? Math.max(a[key], b[key]) : a[key];
        if (lo >= at && hi < end) return (ref.sheet ? quoteSheet(ref.sheet) + '!' : '') + '#REF!';
        const fix = (x, isLo) => (x >= end ? x - n : x >= at ? (isLo ? at : at - 1) : x);
        if (!b) a[key] = fix(a[key], true);
        else if (a[key] <= b[key]) { a[key] = fix(a[key], true); b[key] = fix(b[key], false); }
        else { b[key] = fix(b[key], true); a[key] = fix(a[key], false); }
      }
      return refText({ ...ref, a, b });
    });
  }

  // Renommage d'une feuille : met à jour « Ancien!A1 » dans les formules
  function renameSheetRefs(raw, oldName, newName) {
    return rewriteRefs(raw, (ref) => (ref.sheet !== null && ref.sheet.toLowerCase() === String(oldName).toLowerCase() ? refText({ ...ref, sheet: newName }) : undefined));
  }

  // Formule Ednid (française) -> formule Excel (anglaise, « , » et « . »), pour l'export xlsx
  function toExcelFormula(raw) {
    const toks = tokenize(String(raw).replace(/^=/, ''));
    let out = '';
    toks.forEach((t, i) => {
      const next = toks[i + 1];
      if (t.t === 'id' && next && next.t === 'op' && next.v === '(') {
        const en = canonical(t.v);
        out += (XLFN.has(en) ? '_xlfn.' : '') + en;
      } else if (t.t === 'id') out += t.v === 'VRAI' ? 'TRUE' : t.v === 'FAUX' ? 'FALSE' : t.v;
      else if (t.t === 'num') out += String(t.v);
      else if (t.t === 'str') out += '"' + t.v.replace(/"/g, '""') + '"';
      else if (t.t === 'err') out += t.v.code === '#VALEUR!' ? '#VALUE!' : t.v.code === '#NOM?' ? '#NAME?' : t.v.code === '#NOMBRE!' ? '#NUM!' : t.v.code;
      else if (t.t === 'ref') {
        const sheet = t.sheet !== null ? quoteSheet(t.sheet) + '!' : '';
        out += sheet + t.src.replace(/^.*!/, '');
      } else out += t.v;
    });
    return out;
  }

  // Formule Excel (anglaise) -> écriture française d'Ednid Sheets, pour l'import xlsx
  function fromExcelFormula(f) {
    let toks;
    try { toks = tokenize(String(f).replace(/^=/, '')); } catch { return '=' + String(f).replace(/^=/, ''); }
    const out = [];
    const fnDepth = [];
    toks.forEach((t, i) => {
      const next = toks[i + 1];
      if (t.t === 'op' && t.v === '(') fnDepth.push(i > 0 && toks[i - 1].t === 'id');
      if (t.t === 'op' && t.v === ')') fnDepth.pop();
      if (t.t === 'id' && next && next.t === 'op' && next.v === '(') { const en = canonical(t.v); out.push({ t, s: EN_TO_FR[en] || en }); }
      else if (t.t === 'id') out.push({ t, s: t.v === 'TRUE' ? 'VRAI' : t.v === 'FALSE' ? 'FAUX' : t.v });
      else if (t.t === 'num') out.push({ t, s: String(t.v), inFn: fnDepth.includes(true) });
      else if (t.t === 'str') out.push({ t, s: '"' + t.v.replace(/"/g, '""') + '"' });
      else if (t.t === 'err') out.push({ t, s: t.v.code });
      else if (t.t === 'ref') out.push({ t, s: t.src });
      else if (t.t === 'op' && t.v === ',') out.push({ t, s: ';' });
      else out.push({ t, s: t.v });
    });
    const french = out.some((o) => o.s === ';');
    // Décimales : virgule, sauf dans une fonction sans « ; » (où elle serait lue comme un séparateur)
    return '=' + out.map((o) => (o.t.t === 'num' && (french || !o.inFn) ? o.s.replace('.', ',') : o.s)).join('');
  }

  const api = {
    CellError, E, ERROR_CODES, isErr, MAX_COLS, MAX_ROWS,
    colToIndex, indexToCol, parseAddress, addressOf, quoteSheet,
    parse, tokenize, evaluateRaw, parseInput, formatNumber, formatValue, formatCode, toText, toNumber,
    compare, sortCompare, makeCriterion, formulaHint,
    shiftFormula, adjustRefs, renameSheetRefs, toExcelFormula, fromExcelFormula,
    dateToSerial, serialToDate, MONTHS, DAYS,
    FUNCTION_LIST, FR_TO_EN, EN_TO_FR,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.Formulas = api;
})(typeof window !== 'undefined' ? window : globalThis);
