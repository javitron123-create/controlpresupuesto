const XLSX = require('xlsx');
const path = require('path');

const filePath = path.resolve('..', 'matriz', 'FLUJO DE CAJA MATRIZ.xlsx');
console.log('Leyendo:', filePath);
const workbook = XLSX.readFile(filePath);
const sheetName = workbook.SheetNames[0];
const worksheet = workbook.Sheets[sheetName];
const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

console.log('FILAS:', data.length);
console.log(JSON.stringify(data.slice(0, 30), null, 2));
