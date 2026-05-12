const fs = require('fs');
const path = 'frontend/src/App.jsx';
let code = fs.readFileSync(path, 'utf8');

// 1. Extraer el modal de donde está mal puesto (final del Dashboard)
const lines = code.split(/\r?\n/);
let modalStartIndex = -1;
let modalEndIndex = -1;

for (let i = 0; i < lines.length; i++) {
  if (lines[i].includes('{/* Modal de Detalle de Cobros Tardíos */}')) {
    modalStartIndex = i;
  }
  if (modalStartIndex !== -1 && lines[i].trim() === ')}' && i > modalStartIndex) {
    // Verificar si es el cierre del modal
    if (lines[i-1].trim() === '</div>' && lines[i-2].trim() === '</div>') {
       modalEndIndex = i;
       break;
    }
  }
}

if (modalStartIndex === -1 || modalEndIndex === -1) {
  console.log('Error: No se pudo localizar el modal para moverlo');
  process.exit(1);
}

const modalContent = lines.slice(modalStartIndex, modalEndIndex + 1).join('\n');
lines.splice(modalStartIndex, modalEndIndex - modalStartIndex + 1);

// 2. Insertar el modal en VistaGraficaGeneral
let insertIndex = -1;
for (let i = 0; i < lines.length; i++) {
  // Buscar el cierre del bloque de ingresos o similar en VistaGraficaGeneral
  if (lines[i].trim() === ')}' && i > 0 && lines[i-1].trim() === '</div>') {
    if (i < 1200) { // Estamos en la primera mitad del archivo (VistaGraficaGeneral)
      insertIndex = i;
      break;
    }
  }
}

if (insertIndex !== -1) {
  lines.splice(insertIndex, 0, modalContent);
  fs.writeFileSync(path, lines.join('\n'));
  console.log('Movimiento exitoso: Modal reubicado en VistaGraficaGeneral');
} else {
  console.log('Error: No se encontró el punto de inserción en VistaGraficaGeneral');
}
