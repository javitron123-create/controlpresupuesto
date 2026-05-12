const fs = require('fs');
const path = 'frontend/src/App.jsx';
let code = fs.readFileSync(path, 'utf8');

const modalCode = `
      {/* Modal de Detalle de Cobros Tardíos */}
      {lateInvoicesModal && (
        <div style={{
          position: 'fixed', top: 0, left: 0, width: '100%', height: '100%', 
          backgroundColor: 'rgba(0,0,0,0.6)', zIndex: 3000,
          display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(5px)'
        }}>
          <div style={{
            backgroundColor: '#fff', borderRadius: '16px', width: '90%', maxWidth: '900px',
            padding: '2.5rem', boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.5)',
            animation: 'slideUp 0.3s ease-out', maxHeight: '85vh', display: 'flex', flexDirection: 'column'
          }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '2rem', borderBottom: '2px solid #f1f5f9', paddingBottom: '1rem' }}>
              <div>
                <h2 style={{ color: '#ef4444', margin: 0, fontSize: '1.5rem', display: 'flex', alignItems: 'center', gap: '0.7rem' }}>
                  🚨 Detalle de Cobros Tardíos (> 90 días)
                </h2>
                <p style={{ margin: '0.5rem 0 0 0', color: 'var(--text-muted)', fontSize: '0.9rem' }}>
                  Listado de facturas cuya cobranza superó el tiempo estipulado de 90 días.
                </p>
              </div>
              <button onClick={() => setLateInvoicesModal(null)} style={{ background: '#f1f5f9', border: 'none', width: '40px', height: '40px', borderRadius: '50%', cursor: 'pointer', color: '#64748b', fontSize: '1.2rem', display: 'flex', justifyContent: 'center', alignItems: 'center' }}>✖</button>
            </div>

            <div className="table-container" style={{ overflowY: 'auto', flex: 1 }}>
              <table style={{ width: '100%', borderCollapse: 'separate', borderSpacing: '0 8px' }}>
                <thead style={{ backgroundColor: '#f8fafc', position: 'sticky', top: 0, zIndex: 10 }}>
                  <tr>
                    <th style={{ padding: '1rem', textAlign: 'left', borderRadius: '8px 0 0 8px' }}>Factura / Cliente</th>
                    <th style={{ padding: '1rem', textAlign: 'center' }}>Fechas (Ems -> Pago)</th>
                    <th style={{ padding: '1rem', textAlign: 'right' }}>Monto</th>
                    <th style={{ padding: '1rem', textAlign: 'center', borderRadius: '0 8px 8px 0' }}>Días Retraso</th>
                  </tr>
                </thead>
                <tbody>
                  {lateInvoicesModal.map((f, idx) => (
                    <tr key={idx} style={{ backgroundColor: '#fff', boxShadow: '0 1px 3px rgba(0,0,0,0.1)' }}>
                      <td style={{ padding: '1rem' }}>
                        <div style={{ fontWeight: 'bold' }}>{f['Número Factura']}</div>
                        <div style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>{f['Cliente'] || 'N/A'}</div>
                      </td>
                      <td style={{ padding: '1rem', textAlign: 'center', fontSize: '0.85rem' }}>
                        <span style={{ color: 'var(--text-muted)' }}>
                          {typeof f['Emisión'] === 'number' ? new Date(Math.round((f['Emisión'] - 25569) * 86400 * 1000)).toLocaleDateString() : f['Emisión']}
                        </span> 
                        <span style={{ margin: '0 5px' }}>➡</span> 
                        <span style={{ fontWeight: 'bold' }}>
                          {typeof f['Fecha Pago'] === 'number' ? new Date(Math.round((f['Fecha Pago'] - 25569) * 86400 * 1000)).toLocaleDateString() : f['Fecha Pago']}
                        </span>
                      </td>
                      <td style={{ padding: '1rem', textAlign: 'right', fontWeight: 'bold', color: 'var(--text-dark)' }}>
                        $\{(parseFloat(String(f.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0).toLocaleString()\}
                      </td>
                      <td style={{ padding: '1rem', textAlign: 'center' }}>
                        <span style={{ 
                          padding: '4px 12px', borderRadius: '20px', 
                          backgroundColor: '#fef2f2', color: '#ef4444', 
                          fontWeight: 'bold', fontSize: '0.85rem',
                          border: '1px solid #fee2e2'
                        }}>
                          \{f._diasRetraso\} días
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            
            <div style={{ marginTop: '1.5rem', paddingTop: '1rem', borderTop: '1px solid #f1f5f9', display: 'flex', justifyContent: 'flex-end' }}>
              <div style={{ textAlign: 'right' }}>
                <span style={{ fontSize: '0.8rem', color: 'var(--text-muted)' }}>TOTAL IMPACTO TARDÍO:</span>
                <div style={{ fontSize: '1.4rem', fontWeight: 'bold', color: '#ef4444' }}>
                  $\{(lateInvoicesModal.reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0).toLocaleString())\}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
`;

const lines = code.split(/\r?\n/).map(l => l.trimEnd());
let found = false;

for (let i = 0; i < lines.length; i++) {
  if (lines[i].trim() === ')}' && i < lines.length - 2) {
    if (lines[i+1].trim() === '</div>' && lines[i+2].trim() === ');') {
       console.log('Punto de inserción encontrado en línea ' + (i + 2));
       lines.splice(i + 1, 0, modalCode);
       found = true;
       break;
    }
  }
}

if (found) {
  fs.writeFileSync(path, lines.join('\n'));
  console.log('Inyección de modal exitosa');
} else {
  console.log('Error: No se pudo localizar el punto de inserción estructural');
}
