# Ednid Sheets

Tableur dans l'esprit d'Excel, entièrement en français : plus de 100 fonctions, plusieurs feuilles, mise en forme, tri, filtres, import et export Excel (.xlsx) et CSV.

## Fonctions

- **Grille** qui s'agrandit toute seule (lignes et colonnes ajoutées quand on approche du bord), plusieurs **feuilles** (onglets : ajouter, renommer, dupliquer, déplacer, supprimer).
- **Formules** en français ou en anglais (`=SOMME(A1:A9)` ou `=SUM(A1:A9)`), séparateur `;`, références `A1`, `$A$1` (F4 pour basculer), plages `A1:C9`, colonnes entières `A:A`, autres feuilles `Feuil2!A1` ou `'Ma feuille'!A1`, opérateur `%`.
- **Plus de 100 fonctions** : SOMME, MOYENNE, MIN, MAX, NB, NBVAL, NB.VIDE, SI, SI.CONDITIONS, SIERREUR, ET, OU, NON, SOMME.SI(.ENS), NB.SI(.ENS), MOYENNE.SI(.ENS), MAX.SI.ENS, MIN.SI.ENS, SOMMEPROD, RECHERCHEV, RECHERCHEH, RECHERCHEX, INDEX, EQUIV, ARRONDI(.SUP/.INF), ENT, MOD, MEDIANE, ECARTYPE, RANG, GRANDE.VALEUR, CONCAT, JOINDRE.TEXTE, GAUCHE, DROITE, STXT, NBCAR, MAJUSCULE, SUBSTITUE, TEXTE, AUJOURDHUI, MAINTENANT, DATE, ANNEE, MOIS, JOUR, JOURSEM, DATEDIF, FIN.MOIS, NB.JOURS.OUVRES, ESTVIDE, ESTNUM…
- **Aide à la saisie** : liste des fonctions pendant la frappe, syntaxe affichée, bouton ƒx pour chercher une fonction, clic sur une cellule pendant une formule pour insérer sa référence (références colorées dans la grille), parenthèses fermées automatiquement.
- **Saisie intelligente** : `12 %` devient un pourcentage, `12,50 €` un montant, `25/12/2026` une date, `08:30` une heure ; `'0123` force du texte.
- **Mise en forme** : gras, italique, souligné, barré, taille, couleur du texte et du fond, bordures, alignement, renvoi à la ligne, formats de nombre (nombre, monétaire, pourcentage, date courte et longue, heure, scientifique, texte) et décimales.
- **Recopie** : poignée en bas à droite de la sélection (séries 1, 2, 3…, dates, lundi → mardi, janvier → février, « Article 1 » → « Article 2 », formules dont les références suivent), double-clic sur la poignée, Ctrl+D et Ctrl+R.
- **Lignes et colonnes** : insérer, supprimer (les formules suivent, `#REF!` si la cible disparaît), redimensionner à la souris, double-clic pour ajuster, figer la première ligne ou colonne.
- **Copier, couper, coller** (aussi avec Excel ou un autre logiciel), **coller les valeurs** (Ctrl+Maj+V), **annuler / rétablir** (100 étapes).
- **Tri** A → Z / Z → A et tri personnalisé (deux clés, ligne d'en-têtes), **filtres** par colonne avec recherche, **rechercher et remplacer**.
- Barre d'état : somme, moyenne, min, max et nombre de la sélection ; zoom.
- **Fichiers** : format `.esheet` (complet), ouverture et enregistrement **Excel .xlsx** (formules converties en anglais, mise en forme, largeurs, filtre, volet figé), **CSV** (séparateur `;`, compatible Excel), export **PDF** de la feuille. Brouillon automatique et « Reprendre » depuis le launcher.

## Raccourcis

| Touches | Action |
| --- | --- |
| Ctrl+Z / Ctrl+Y | Annuler / rétablir |
| Ctrl+C / Ctrl+X / Ctrl+V | Copier / couper / coller |
| Ctrl+Maj+V | Coller les valeurs |
| Ctrl+B (ou G) / Ctrl+I / Ctrl+U / Ctrl+5 | Gras / italique / souligné / barré |
| Ctrl+D / Ctrl+R | Recopier vers le bas / à droite |
| Ctrl++ / Ctrl+- | Insérer / supprimer des lignes (ou colonnes si des colonnes sont sélectionnées) |
| Ctrl+flèche, Ctrl+Maj+flèche | Aller au bord des données / étendre la sélection |
| Ctrl+A | Sélectionner le tableau, puis toute la feuille |
| Ctrl+F / Ctrl+H | Rechercher / remplacer |
| Ctrl+Maj+L | Filtrer |
| Ctrl+; | Date du jour |
| Alt+= | Somme automatique |
| F2 / F4 | Modifier la cellule / basculer `$` sur la référence |
| Maj+F11, Ctrl+Page suiv./préc. | Nouvelle feuille, feuille suivante / précédente |

## Développer

```
npm install
npm start
npm test
```

## Limites connues

- Pas de fusion de cellules, de graphiques ni de mise en forme conditionnelle (ces éléments d'un fichier Excel ouvert ne sont pas repris).
- Virgule décimale : dans une fonction, séparez les arguments par `;` (`=SOMME(1,5;2)`) ; `=SOMME(1,2)` reste une somme de deux arguments.
- Au-delà de quelques milliers de lignes remplies, la saisie devient moins fluide.

## Publier

Même procédure que les autres logiciels Ednid Factory : `publier-logiciel.bat` depuis ce dossier.
