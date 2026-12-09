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
  assert.equal(s('=A2+1'), '#VALUE!');
  assert.equal(s('=FOO(1)'), '#NAME?');
  assert.equal(s('=1+'), '#VALUE!');
  assert.equal(s('=(1+2'), '#VALUE!');
  assert.equal(s('=1+#'), '#VALUE!');
  assert.equal(s('=1/0 + 1'), '#DIV/0!');
  assert.equal(s('=A1'), 0);
  assert.equal(s('=SQRT(-1)'), '#VALUE!');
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
