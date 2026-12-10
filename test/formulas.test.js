'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const F = require('../renderer/formulas.js');

// Petit classeur de test : cellules brutes par adresse
function sheet(cells) {
  const get = (a) => cells[a];
  return (raw) => {
    const r = F.evaluateRaw(raw, get);
    return r instanceof F.CellError ? r.code : r;
  };
}
const show = (v) => (v === '' ? '' : typeof v === 'number' ? F.formatNumber(v) : String(v));

test('nombres, texte, booléens bruts', () => {
  const s = sheet({});
  assert.equal(s('12'), 12);
  assert.equal(s('3,5'), 3.5);          // décimale à la française
  assert.equal(s('1,2,3'), '1,2,3');    // pas un nombre : reste du texte
  assert.equal(s('bonjour'), 'bonjour');
  assert.equal(s('VRAI'), true);
  assert.equal(s(''), '');
});

test('opérations et précédence', () => {
  const s = sheet({});
  assert.equal(s('=1+2*3'), 7);
  assert.equal(s('=(1+2)*3'), 9);
  assert.equal(s('=2^3^2'), 64);        // associativité à gauche comme le tableur : (2^3)^2
  assert.equal(s('=-2^2'), 4);          // négation avant la puissance
  assert.equal(s('=10/4'), 2.5);
  assert.equal(s('="a"&"b"&1'), 'ab1');
  assert.equal(s('=1<2'), true);
  assert.equal(s('=2<>2'), false);
  assert.equal(s('="abc"="ABC"'), true); // texte insensible à la casse
});

test('références et plages', () => {
  const s = sheet({ A1: '2', B1: '3', A2: '=A1*10', C1: 'texte', C2: '' });
  assert.equal(s('=A1+B1'), 5);
  assert.equal(s('=A2+1'), 21);
  assert.equal(s('=$A$1+B1'), 5);
  assert.equal(s('=SUM(A1:B1)'), 5);
  assert.equal(s('=SUM(A1:A2)'), 22);
  assert.equal(s('=COUNT(A1:C2)'), 3);     // 2, 3 et 'texte' ne compte pas : A1, B1, A2 -> 3 nombres
  assert.equal(s('=COUNTA(A1:C2)'), 4);     // A1, B1, A2, C1 (les vides ne comptent pas)
  assert.equal(s('=B1+D9'), 3);             // case vide = 0
});

test('fonctions usuelles', () => {
  const s = sheet({ A1: '4', A2: '10', A3: '7', A4: 'x' });
  assert.equal(s('=SUM(A1:A3)'), 21);
  assert.equal(s('=AVERAGE(A1:A3)'), 7);
  assert.equal(s('=MIN(A1:A3)'), 4);
  assert.equal(s('=MAX(A1:A3, 100)'), 100);
  assert.equal(s('=ROUND(2.345, 2)'), 2.35);
  assert.equal(s('=ROUND(2.5)'), 3);
  assert.equal(s('=ABS(-3)'), 3);
  assert.equal(s('=SQRT(16)'), 4);
  assert.equal(s('=IF(A1>3,"grand","petit")'), 'grand');
  assert.equal(s('=IF(A1>30,"grand","petit")'), 'petit');
  assert.equal(s('=IF(FALSE,1)'), false);
  assert.equal(s('=AND(A1>1, A2>1)'), true);
  assert.equal(s('=OR(A1>100, A2>100)'), false);
  assert.equal(s('=NOT(A1=4)'), false);
  assert.equal(s('=CONCAT("n°", A1, "-", A2)'), 'n°4-10');
});

test('erreurs', () => {
  const s = sheet({ A1: '0', A2: 'texte' });
  assert.equal(s('=1/A1'), '#DIV/0!');
  assert.equal(s('=AVERAGE(Z9:Z10)'), '#DIV/0!');
  assert.equal(s('=A2+1'), '#VALEUR!');
  assert.equal(s('=FOO(1)'), '#NOM?');
  assert.equal(s('=1+'), '#VALEUR!');
  assert.equal(s('=(1+2'), '#VALEUR!');
  assert.equal(s('=1+#'), '#VALEUR!');
  assert.equal(s('=1/0 + 1'), '#DIV/0!');
  assert.equal(s('=A1'), 0);
  assert.equal(s('=SQRT(-1)'), '#NOMBRE!');
  assert.equal(s('=SUM(A2:A2)'), 0);       // texte dans une plage : ignoré par SUM
});

test('dépendances en chaîne et cycles', () => {
  const s = sheet({ A1: '=B1+1', B1: '=C1*2', C1: '5', A2: '=A3', A3: '=A2' });
  assert.equal(s('=A1'), 11);
  assert.equal(s('=A2'), '#CYCLE!');
  assert.equal(s('=A2+1'), '#CYCLE!');
  const self = sheet({ A1: '=A1+1' });
  assert.equal(self('=A1'), '#CYCLE!');
});

test('référence au-delà de Z et adresses invalides', () => {
  const s = sheet({ AA1: '9' });
  assert.equal(s('=AA1+1'), 10);
  assert.equal(F.colToIndex('AA'), 26);
  assert.equal(F.indexToCol(26), 'AA');
  assert.equal(F.parseAddress('a0'), null);
  assert.deepEqual(F.parseAddress('b3'), { col: 1, row: 2 });
});

test('formatage des nombres', () => {
  assert.equal(show(F.formatNumber(0.1 + 0.2)), '0.3');
  assert.equal(show(1234), '1234');
  assert.equal(F.formatNumber(1 / 3), '0.3333333333');
});

test('noms français et séparateur « ; »', () => {
  const s = sheet({ A1: '4', A2: '10', A3: '7' });
  assert.equal(s('=SOMME(A1;A3)'), 11);
  assert.equal(s('=MOYENNE(A1:A3)'), 7);
  assert.equal(s('=SI(A1>3;"grand";"petit")'), 'grand');
  assert.equal(s('=ARRONDI(2,5;0)'), 3);
  assert.equal(s('=SOMME(A1;0,5)'), 4.5);
  assert.equal(s('=NB(A1:A3)'), 3);
  assert.equal(s('=ET(A1>1;A2>1)'), true);
});

test('virgule décimale : hors fonction sans « ; », dans une fonction il faut « ; »', () => {
  const F = require('../renderer/formulas.js');
  const none = () => '';
  const ev = (s) => F.evaluateRaw(s, none, new Map(), new Set(['A9']));
  assert.equal(ev('=3,5*2'), 7);
  assert.equal(ev('=(1,5+1)*2'), 5);
  assert.equal(ev('=SOMME(1,2)'), 3);
  assert.equal(ev('=SOMME(1,5;2)*2,5'), 8.75);
  assert.equal(ev('=ARRONDI(2,345;2)'), 2.35);
});

// ------------------------------------------------------------------ 1.1.0
function book(sheets) {
  // sheets : { Feuil1: { A1: '…' }, … } ; la première feuille est la feuille courante
  const names = Object.keys(sheets);
  const find = (n) => names.find((x) => x.toLowerCase() === String(n).toLowerCase());
  const get = (a, sh) => (sheets[find(sh || names[0])] || {})[a];
  return (raw, sheet = names[0]) => {
    const r = F.evaluateRaw(raw, get, new Map(), new Set(), { sheet, hasSheet: (n) => !!find(n), maxRow: () => 50 });
    return r instanceof F.CellError ? r.code : r;
  };
}

test('saisie : pourcentages, euros, dates, heures, milliers', () => {
  assert.deepEqual(F.parseInput('12%'), { v: 0.12, fmt: 'percent' });
  assert.deepEqual(F.parseInput('12,5 €'), { v: 12.5, fmt: 'currency' });
  assert.deepEqual(F.parseInput('1 234,5'), { v: 1234.5 });
  assert.deepEqual(F.parseInput('09/12/2026'), { v: F.dateToSerial(2026, 12, 9), fmt: 'date' });
  assert.equal(F.dateToSerial(2026, 12, 9), 46365);
  assert.equal(F.parseInput('31/02/2026').v, '31/02/2026'); // date impossible : texte
  assert.deepEqual(F.parseInput('08:30'), { v: 8.5 / 24, fmt: 'time' });
  assert.equal(F.parseInput("'0123").v, '0123');
  assert.equal(F.formatValue(1234.5, 'number'), '1 234,50');
  assert.equal(F.formatValue(0.256, 'percent', 1), '25,6 %');
  assert.equal(F.formatValue(9.9, 'currency'), '9,90 €');
  assert.equal(F.formatValue(46365, 'date'), '09/12/2026');
  assert.equal(F.formatValue(46365, 'longdate'), 'mercredi 9 décembre 2026');
  assert.equal(F.formatValue(2.5), '2,5');
});

test('nouvelles fonctions : maths et statistiques', () => {
  const s = book({ F: { A1: '1', A2: '2', A3: '3', A4: '4', B1: 'x', B2: 'y', B3: 'x', B4: 'z' } });
  assert.equal(s('=SOMME.SI(B1:B4;"x";A1:A4)'), 4);
  assert.equal(s('=NB.SI(A1:A4;">2")'), 2);
  assert.equal(s('=NB.SI(B1:B4;"<>x")'), 2);
  assert.equal(s('=MOYENNE.SI(A1:A4;">=2")'), 3);
  assert.equal(s('=SOMME.SI.ENS(A1:A4;B1:B4;"x";A1:A4;">1")'), 3);
  assert.equal(s('=NB.SI.ENS(B1:B4;"x";A1:A4;"<3")'), 1);
  assert.equal(s('=MAX.SI.ENS(A1:A4;B1:B4;"x")'), 3);
  assert.equal(s('=SOMMEPROD(A1:A2;A3:A4)'), 11);
  assert.equal(s('=PRODUIT(A1:A4)'), 24);
  assert.equal(s('=MEDIANE(A1:A4)'), 2.5);
  assert.equal(s('=GRANDE.VALEUR(A1:A4;1)'), 4);
  assert.equal(s('=RANG(3;A1:A4)'), 2);
  assert.equal(s('=MOD(-3;2)'), 1);
  assert.equal(s('=ARRONDI.SUP(2,01;0)'), 3);
  assert.equal(s('=ARRONDI.INF(-2,9;0)'), -2);
  assert.equal(s('=ENT(-2.5)'), -3);
  assert.equal(s('=NB.VIDE(A1:C4)'), 4);
  assert.equal(s('=SOMME(A:A)'), 10);
  assert.equal(s('=50%*A4'), 2);
});

test('nouvelles fonctions : logique, recherche, texte, dates', () => {
  const s = book({
    Feuil1: { A1: 'pomme', B1: '1,5', A2: 'poire', B2: '2', A3: 'kiwi', B3: '3', C1: '10', C2: '20', C3: '30' },
    'Prix 2026': { A1: '100' },
  });
  assert.equal(s('=RECHERCHEV("poire";A1:B3;2;FAUX)'), 2);
  assert.equal(s('=RECHERCHEV("ananas";A1:B3;2;0)'), '#N/A');
  assert.equal(s('=SIERREUR(RECHERCHEV("ananas";A1:B3;2;0);"absent")'), 'absent');
  assert.equal(s('=RECHERCHEV(25;C1:C3;1)'), 20); // recherche approchée
  assert.equal(s('=RECHERCHEX("kiwi";A1:A3;C1:C3)'), 30);
  assert.equal(s('=INDEX(C1:C3;EQUIV("poire";A1:A3;0))'), 20);
  assert.equal(s('=SI.CONDITIONS(B3>5;"a";B3>2;"b")'), 'b');
  assert.equal(s('=CHOISIR(2;"un";"deux")'), 'deux');
  assert.equal(s("='Prix 2026'!A1*2"), 200);
  assert.equal(s('=Inconnue!A1'), '#REF!');
  assert.equal(s('=MAJUSCULE(GAUCHE(A1;3))'), 'POM');
  assert.equal(s('=NBCAR(A2)&"-"&DROITE(A2;2)'), '5-re');
  assert.equal(s('=STXT("Bonjour";4;4)'), 'jour');
  assert.equal(s('=SUBSTITUE("a-b-c";"-";"/")'), 'a/b/c');
  assert.equal(s('=NOMPROPRE("jean-pierre dupont")'), 'Jean-Pierre Dupont');
  assert.equal(s('=JOINDRE.TEXTE(", ";VRAI;A1:A3)'), 'pomme, poire, kiwi');
  assert.equal(s('=TEXTE(1234,5;"# ##0,00")'), '1 234,50');
  assert.equal(s('=TEXTE(DATE(2026;12;9);"jjjj j mmmm aaaa")'), 'mercredi 9 décembre 2026');
  assert.equal(s('=TEXTE(0,256;"0,0%")'), '25,6%');
  assert.equal(s('=ANNEE(DATE(2026;12;9))'), 2026);
  assert.equal(s('=JOURSEM(DATE(2026;12;9);2)'), 3);
  assert.equal(s('=DATEDIF(DATE(2000;5;10);DATE(2026;5;9);"A")'), 25);
  assert.equal(s('=FIN.MOIS(DATE(2026;2;10);0)'), F.dateToSerial(2026, 2, 28));
  assert.equal(s('=MOIS.DECALER(DATE(2026;1;31);1)'), F.dateToSerial(2026, 2, 28));
  assert.equal(s('=NB.JOURS.OUVRES(DATE(2026;12;7);DATE(2026;12;13))'), 5);
  assert.equal(s('=ESTVIDE(Z9)'), true);
  assert.equal(s('=ESTNUM(B1)'), true);
  assert.equal(s('="09/12/2026"+1'), 46366);
});

test('recopie et insertion : les références suivent', () => {
  assert.equal(F.shiftFormula('=A1+$B$2+B$3+$C4', 2, 1), '=B3+$B$2+C$3+$C6');
  assert.equal(F.shiftFormula('=SOMME(A1:A3)&"A1"', 1, 0), '=SOMME(A2:A4)&"A1"');
  assert.equal(F.shiftFormula('=A1', -1, 0), '=#REF!');
  assert.equal(F.shiftFormula("='Ma feuille'!A1+Feuil2!B2", 1, 0), "='Ma feuille'!A2+Feuil2!B3");
  assert.equal(F.shiftFormula('=LOG10(A1)', 1, 0), '=LOG10(A2)');
  const ins = { sheet: 'F', axis: 'row', at: 2, count: 1 };
  assert.equal(F.adjustRefs('=A1+A3+SOMME(A1:A5)', ins, 'F'), '=A1+A4+SOMME(A1:A6)');
  assert.equal(F.adjustRefs('=A3', ins, 'Autre'), '=A3');
  assert.equal(F.adjustRefs('=F!A3', ins, 'Autre'), '=F!A4');
  const del = { sheet: 'F', axis: 'row', at: 1, count: -2 }; // supprime les lignes 2 et 3
  assert.equal(F.adjustRefs('=A2', del, 'F'), '=#REF!');
  assert.equal(F.adjustRefs('=A5+SOMME(A1:A4)', del, 'F'), '=A3+SOMME(A1:A2)');
  const delc = { sheet: 'F', axis: 'col', at: 0, count: -1 };
  assert.equal(F.adjustRefs('=B1+SOMME(A1:C1)', delc, 'F'), '=A1+SOMME(A1:B1)');
  assert.equal(F.renameSheetRefs('=Feuil2!A1+feuil2!B1', 'Feuil2', 'Ventes 2026'), "='Ventes 2026'!A1+'Ventes 2026'!B1");
});

test('conversion des formules pour Excel (xlsx)', () => {
  assert.equal(F.toExcelFormula('=SOMME.SI(A1:A3;">2";B1:B3)*1,5'), 'SUMIF(A1:A3,">2",B1:B3)*1.5');
  assert.equal(F.toExcelFormula('=SI.CONDITIONS(A1>1;VRAI;$B$2)'), '_xlfn.IFS(A1>1,TRUE,$B$2)');
  assert.equal(F.toExcelFormula("='Ma feuille'!A1"), "'Ma feuille'!A1");
  assert.equal(F.fromExcelFormula('SUMIF(A1:A3,">2",B1:B3)*1.5'), '=SOMME.SI(A1:A3;">2";B1:B3)*1,5');
  assert.equal(F.fromExcelFormula('_xlfn.XLOOKUP(A1,B:B,C:C)'), '=RECHERCHEX(A1;B:B;C:C)');
  assert.equal(F.fromExcelFormula('ROUND(A1*1.5)'), '=ARRONDI(A1*1.5)');
  assert.equal(F.fromExcelFormula('A1*1.5'), '=A1*1,5');
});
