const fs = require('fs');
const path = 'frontend/src/App.jsx';
let code = fs.readFileSync(path, 'utf8');
const lines = code.split(/\r?\n/);
let log = '';
const i = 797; // Línea 798
log += `Línea ${i+1}: [${lines[i]}]\n`;
log += `Trim: [${lines[i].trim()}]\n`;
log += `Codes: ${Array.from(lines[i].trim()).map(c => c.charCodeAt(0)).join(',')}\n`;
fs.writeFileSync('char_codes.txt', log);
console.log('Análisis de caracteres generado');
