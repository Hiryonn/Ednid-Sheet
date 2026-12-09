# Ednid Sheets

Tableur dans l'esprit d'Excel : formules, plages, import et export CSV.

## Fonctions

- Grille de 26 colonnes (A à Z) × 200 lignes, saisie directe ou dans la barre de formule.
- Formules : `SOMME`, `MOYENNE`, `NB`, `NBVAL`, `MIN`, `MAX`, `ARRONDI`, `RACINE`, `SI`, `ET`, `OU`, `NON`, `CONCATENER`, etc. (noms anglais acceptés), plages `A1:B9`, détection des cycles (`#CYCLE!`).
- Bouton Σ : insère une somme sous ou à côté de la sélection, sans écraser une cellule remplie.
- Format `.esheet`, brouillon automatique, import et export CSV (séparateur `;`, BOM pour Excel).

## Développer

```
npm install
npm start
npm test
```

## Limites connues

- Grille fixe de 26 × 200 cellules.
- Décimale : la virgule est décimale (`2,5`) partout, sauf à l'intérieur d'une fonction. Dans une fonction, séparez les arguments par `;` (`=SOMME(1,5;2)`) ; `=SOMME(1,2)` reste une somme de deux arguments.

## Publier

Même procédure que les autres logiciels Ednid Factory : `publier-logiciel.bat` depuis ce dossier.
