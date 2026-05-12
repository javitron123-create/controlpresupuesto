const fs = require('fs');
const path = 'frontend/src/App.jsx';
let code = fs.readFileSync(path, 'utf8');
const lines = code.split(/\r?\n/);
let log = '';
for (let i = 790; i < 810; i++) {
  log += `${i+1}: [${lines[i]}] (trim: ${lines[i]?.trim()})\n`;
}
fs.writeFileSync('lines_log.txt', log);
console.log('Log de líneas generado en lines_log.txt');
