// ExcelJS pour navigateur : il ne sait pas ouvrir un fichier par son chemin, on lui donne le contenu.
'use strict';
const fs = require('fs');
const ExcelJS = require('exceljs/dist/exceljs.min.js');
const Xlsx = Object.getPrototypeOf(new ExcelJS.Workbook().xlsx);
Xlsx.readFile = async function (file) {
  return this.load(fs.readFileSync(file));
};
Xlsx.writeFile = async function (file) {
  fs.writeFileSync(file, Buffer.from(await this.writeBuffer()));
};
module.exports = ExcelJS;
