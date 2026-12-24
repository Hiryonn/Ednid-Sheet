'use strict';
// Ednid Sheets sur téléphone : menu ⋮, gestes du doigt sur la grille, touche Retour.
(() => {
  const $ = (id) => document.getElementById(id);
  const round = (d, label, run) => {
    const b = document.createElement('button');
    b.className = 'm-rond';
    b.innerHTML = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${d}</svg>`;
    b.setAttribute('aria-label', label);
    b.addEventListener('mousedown', (e) => e.preventDefault()); // garde la sélection
    b.addEventListener('click', run);
    return b;
  };

  // Un fichier choisi sur Android s'appelle /documents/3/budget.esheet : on ne montre que son nom
  new MutationObserver(() => {
    const el = $('fileState');
    const name = el.textContent.replace(/\/documents\/\d+\//, '');
    if (name !== el.textContent) el.textContent = name;
  }).observe($('fileState'), { childList: true, characterData: true, subtree: true });

  // Les boutons du haut deviennent un menu ⋮
  const menu = document.querySelector('.menu');
  const more = round('<circle cx="12" cy="5" r="1"/><circle cx="12" cy="12" r="1"/><circle cx="12" cy="19" r="1"/>', 'Menu', () => menu.classList.toggle('ouvert'));
  const save = round('<path d="M5 4h11l3 3v13H5zM8 4v5h7V4M8 20v-6h8v6"/>', 'Enregistrer', () => $('btnSave').click());
  document.querySelector('.topbar').append(save, more);
  document.addEventListener('click', (e) => {
    if (!more.contains(e.target)) setTimeout(() => menu.classList.remove('ouvert'), 0);
  });

  const grid = $('grid');
  // Toucher une cellule la choisit ; la toucher encore ouvre le clavier dans la barre de formule, toujours visible
  let before = null;
  grid.addEventListener('mousedown', (e) => {
    const td = e.target.closest('td');
    before = td && td.classList.contains('active') && !td.classList.contains('editing') ? td : null;
  }, true);
  grid.addEventListener('click', (e) => {
    const td = e.target.closest('td');
    if (td && td === before && !e.target.closest('.fill-handle, .filter-btn')) $('formulaInput').focus();
  });

  // Glisser depuis la cellule choisie étend la sélection ; la poignée recopie ; les bords de l'en-tête changent la taille.
  // Partout ailleurs, le doigt fait défiler la feuille.
  let drag = null;
  const mouse = (type, t, target) => target.dispatchEvent(new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, clientX: t.clientX, clientY: t.clientY }));
  grid.addEventListener('touchstart', (e) => {
    drag = null;
    if (e.touches.length > 1 || !e.target.closest('.fill-handle, .col-grip, .row-grip, td.active:not(.editing)')) return;
    drag = { target: e.target, x: e.touches[0].clientX, y: e.touches[0].clientY, on: false };
  }, { passive: true });
  grid.addEventListener('touchmove', (e) => {
    if (!drag) return;
    const t = e.touches[0];
    if (!drag.on) {
      if (Math.hypot(t.clientX - drag.x, t.clientY - drag.y) < 6) return;
      drag.on = true;
      mouse('mousedown', { clientX: drag.x, clientY: drag.y }, drag.target);
    }
    e.preventDefault();
    mouse('mousemove', t, document);
  }, { passive: false });
  const end = (e) => {
    if (drag && drag.on) {
      e.preventDefault();
      mouse('mouseup', e.changedTouches[0], document);
    }
    drag = null;
  };
  grid.addEventListener('touchend', end);
  grid.addEventListener('touchcancel', end);

  // Valider sans chercher la touche Entrée du clavier
  const ok = document.createElement('button');
  ok.className = 'm-valider';
  ok.hidden = true;
  ok.setAttribute('aria-label', 'Valider');
  ok.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12.5l4.5 4.5L19 7"/></svg>';
  document.querySelector('.formulabar').append(ok);
  let field = null;
  document.addEventListener('focusin', (e) => {
    field = e.target === $('formulaInput') ? e.target : null;
    ok.hidden = !field;
  });
  ok.addEventListener('mousedown', (e) => e.preventDefault());
  ok.addEventListener('click', () => {
    if (field) field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
  });
  $('formulaInput').placeholder = 'Valeur ou =formule';
  $('formulaInput').enterKeyHint = 'done';

  const escape = () => (document.activeElement || document.body).dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
  window.ednidRetour = () => {
    if (menu.classList.contains('ouvert')) { menu.classList.remove('ouvert'); return true; }
    if (!$('menu').hidden) { $('menu').hidden = true; return true; }
    if (!$('popover').hidden) { $('popover').hidden = true; return true; }
    if (!$('unsaved').hidden) { $('unsavedCancel').click(); return true; }
    if (!$('dialog').hidden) { escape(); return true; }
    if (!$('findBar').hidden) { $('findClose').click(); return true; }
    if (field) { escape(); return true; }
    return false;
  };
})();
