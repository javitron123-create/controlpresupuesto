import React, { useState, useEffect, useRef } from 'react';
import { BrowserRouter, Routes, Route, NavLink } from 'react-router-dom';
import { 
  Chart as ChartJS, 
  ArcElement, 
  Tooltip, 
  Legend, 
  CategoryScale, 
  LinearScale, 
  PointElement, 
  LineElement, 
  BarElement, 
  Filler,
  LineController,
  BarController
} from 'chart.js';
import { Doughnut, Line, Bar } from 'react-chartjs-2';
import * as XLSX from 'xlsx';
import { initializeApp as initializeSecondaryApp } from 'firebase/app';
import { getAuth as getSecondaryAuth, onAuthStateChanged, signInWithEmailAndPassword, signOut, createUserWithEmailAndPassword, signOut as signSecondaryOut } from 'firebase/auth';
import { collection, addDoc, getDocs, onSnapshot, query, where, doc, updateDoc, setDoc, deleteDoc } from 'firebase/firestore';
import { auth, db, firebaseConfig } from './firebase';
import './index.css';

const formatDateValue = (val) => {
  if (!val) return '-';
  if (typeof val === 'number') {
    // Excel date serial number conversion (1900 system)
    const date = new Date(Math.round((val - 25569) * 86400 * 1000));
    if (!isNaN(date.getTime())) {
      const day = String(date.getDate()).padStart(2, '0');
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const year = date.getFullYear();
      return `${day}/${month}/${year}`;
    }
  }
  return val;
};

ChartJS.register(
  ArcElement, 
  Tooltip, 
  Legend, 
  CategoryScale, 
  LinearScale, 
  PointElement, 
  LineElement, 
  BarElement, 
  Filler,
  LineController,
  BarController
);

const PROJECT_COLUMNS = [
  'Código Proyecto', 'Nombre Proyecto' // Solo estos son obligatorios ahora
];

// Mantenemos la lista completa para referencia o para mapeo futuro si se desea
const PROJECT_COLUMNS_OPTIONAL = [
  'Área', 'Cliente', 'Nombre Corto',
  'Observación Proyecto', 'País', 'Código País', 'Fecha Inicio Contractual',
  'Fecha Fin Contractual', 'Forma de Pago', 'Tiempo de Pago [Días]',
  'Monto del Contrato [USD]', 'Tiempo de Entrega [Días]', 'Código Contrato',
  'Coodinador', 'Coordinador Secundario', 'Proyecto Principal',
  'Margen Bruto Presupuestado [%]', 'IRA', 'Línea Negocio Costo',
  'Línea Negocio Ingreso', 'Suspensión de Dimensiones', 'Fecha Fin Proyectado',
  'Monto Proyectado [USD]', 'Margen Bruto Proyectado [%]', 'Estado',
  'Estado RDO', 'ETC', 'Time Line Planillaje', 'Hoja de Ruta',
  'Contratos', 'RDO Carpeta', 'Presupuesto', 'Histograma'
];

const BUDGET_COLUMNS = ['Partida', 'Monto', 'Fecha', 'Categoría'];

const COST_COLUMNS = [
  'Clasificación', 'Cuenta contable', 'Línea de Negocio', 'Centro de Costo',
  'Monto', 'Área', 'Fecha', 'Asiento', 'Descripción del Asiento Contable',
  'Nombre del producto', 'Categoría de proyecto', 'Documento',
  'Fecha de Documento', 'Tipo de Registro', 'Nombre de la Cuenta Principal'
];

const INVOICE_COLUMNS = [
  'Código', 'Número Factura', 'Emisión', 'Vencimiento', 'Monto',
  'Estado F.', 'Dias Pago', 'Fecha Pago'
];

const PLANILLAJE_COLUMNS = [
  'Código', 'Número Planilla', 'F. Inicio', 'F. Fin', 'Monto Planilla',
  'Estado', 'Observación', 'F. Envio', 'F. Aprobacion'
];

// Normaliza texto: quita tildes, espacios y caracteres especiales para comparar
const normalizeStr = (str) =>
  str.trim().toLowerCase()
    .normalize('NFD')
    .replace(/[^a-z0-9]/g, '');

const OFFICIAL_COST_LABELS = [
  'REMUNERACIONES (SALARIOS Y JORNALES)',
  'EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)',
  'EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)',
  'SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)',
  'TRANSPORTE',
  'COMBUSTIBLES Y LUBRICANTES',
  'MATERIALES',
  'VARIOS'
];

const validateColumns = (data, expectedColumns, moduleName) => {
  if (data.length === 0) return true;
  
  const actualColumnsNormalized = Object.keys(data[0]).map(col => normalizeStr(col));
  
  const missingColumns = expectedColumns.filter(expectedCol =>
    !actualColumnsNormalized.includes(normalizeStr(expectedCol))
  );
  
  if (missingColumns.length > 0) {
    alert(`⚠️ Error en la plantilla de ${moduleName}.\n\nNo se encontraron las siguientes columnas:\n${missingColumns.join(', ')}\n\nRevisa que los nombres en el Excel coincidan con la carga manual.`);
    return false;
  }
  return true;
};

// Función recursiva para sanitizar objetos antes de guardarlos en Firestore, eliminando valores 'undefined'
const cleanUndefined = (obj) => {
  if (obj === null || obj === undefined) {
    return '';
  }
  if (Array.isArray(obj)) {
    return obj.map(item => cleanUndefined(item));
  }
  if (typeof obj === 'object') {
    const cleaned = {};
    Object.keys(obj).forEach(key => {
      const val = obj[key];
      cleaned[key] = val === undefined ? '' : cleanUndefined(val);
    });
    return cleaned;
  }
  return obj;
};

// Remapea las llaves de un objeto para que coincidan con las esperadas (ignora mayúsculas/minúsculas)
const remapKeys = (data, expectedColumns) => {
  if (data.length === 0) return data;
  
  // Recopilar todas las llaves únicas presentes en cualquier objeto del array
  const allKeys = new Set();
  data.forEach(row => {
    if (row && typeof row === 'object') {
      Object.keys(row).forEach(k => allKeys.add(k));
    }
  });
  const actualKeys = Array.from(allKeys);
  
  const mapping = {};
  expectedColumns.forEach(exp => {
    const normExp = normalizeStr(exp);
    const match = actualKeys.find(k => normalizeStr(k) === normExp);
    if (match) mapping[match] = exp;
  });
  
  return data.map(row => {
    const newRow = {};
    actualKeys.forEach(k => {
      const targetKey = mapping[k] || k;
      const val = row[k];
      // Convertir 'undefined' a una cadena vacía para evitar errores de Firestore
      newRow[targetKey] = val === undefined ? '' : val;
    });
    return newRow;
  });
};

// --- COMPONENTE DE LOGIN ---
const Login = ({ setUser }) => {
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(false);

  const handleSubmit = async (e) => {
    e.preventDefault();
    setError('');
    setLoading(true);
    try {
      const cleanEmail = email.trim().toLowerCase();
      
      // 1. BYPASS TEMPORAL PARA ADMIN MAESTRO
      if (cleanEmail === 'admin@control.com' && password.trim() === 'admin1234') {
        try {
          const { signInAnonymously } = await import('firebase/auth');
          await signInAnonymously(auth);
        } catch (e) { console.error("Anonymous auth failed", e); }
        setUser({ email: 'admin@control.com', uid: 'temp_admin', rol: 'Administrador', nombre: 'Administrador Maestro' });
        return;
      }

      // 2. BUSCAR EN COLECCIÓN DE USUARIOS (FIRESTORE)
      const q = query(collection(db, "usuarios"), where("email", "==", cleanEmail));
      const querySnapshot = await getDocs(q);
      
      if (!querySnapshot.empty) {
        const userData = querySnapshot.docs[0].data();
        if (userData.password.trim() === password.trim()) {
          setUser({ ...userData, id: querySnapshot.docs[0].id });
          return;
        }
      }

      // 3. INTENTAR CON FIREBASE AUTH
      await signInWithEmailAndPassword(auth, cleanEmail, password);
    } catch (err) {
      console.error("Login Error Details:", err);
      setError(`Fallo de entrada: ${err.message}`);
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={{ 
      height: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', 
      background: 'linear-gradient(135deg, #0f172a 0%, #1e293b 100%)', padding: '1rem' 
    }}>
      <div className="card" style={{ maxWidth: '400px', width: '100%', padding: '2.5rem', boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.5)' }}>
        <div style={{ textAlign: 'center', marginBottom: '2rem' }}>
          <div style={{ fontSize: '3rem', marginBottom: '1rem' }}>🛡️</div>
          <h2 style={{ margin: 0, color: 'var(--text-dark)' }}>Control de Proyectos</h2>
          <p style={{ color: 'var(--text-muted)', fontSize: '0.9rem', marginTop: '0.5rem' }}>Ingrese sus credenciales para continuar</p>
        </div>

        <form onSubmit={handleSubmit} style={{ display: 'flex', flexDirection: 'column', gap: '1.2rem' }}>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-muted)' }}>CORREO ELECTRÓNICO</label>
            <input 
              type="email" 
              className="form-control" 
              placeholder="admin@empresa.com" 
              value={email}
              onChange={(e) => setEmail(e.target.value)}
              required
              style={{ width: '100%', padding: '0.8rem', borderRadius: '8px', border: '1px solid #e2e8f0' }}
            />
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-muted)' }}>CONTRASEÑA</label>
            <input 
              type="password" 
              className="form-control" 
              placeholder="••••••••" 
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              required
              style={{ width: '100%', padding: '0.8rem', borderRadius: '8px', border: '1px solid #e2e8f0' }}
            />
          </div>

          {error && <div style={{ color: '#ef4444', fontSize: '0.85rem', textAlign: 'center', backgroundColor: '#fef2f2', padding: '0.5rem', borderRadius: '6px' }}>{error}</div>}

          <button type="submit" className="btn btn-green" disabled={loading} style={{ width: '100%', padding: '1rem', fontWeight: 'bold' }}>
            {loading ? 'Iniciando sesión...' : 'Entrar al Sistema'}
          </button>
        </form>
      </div>
    </div>
  );
};

const UsuarioFormModal = ({ initialData, onClose, onSave }) => {
  const [formData, setFormData] = useState(initialData || { nombre: '', email: '', password: '', rol: 'Colaborador' });

  const handleSubmit = (e) => {
    e.preventDefault();
    onSave(formData);
    onClose();
  };

  return (
    <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
      <div className="card" style={{ padding: '2rem', width: '400px', maxWidth: '90%', backgroundColor: 'white', borderRadius: '12px' }}>
        <h3 style={{ marginBottom: '1.5rem', marginTop: 0 }}>{initialData ? '✏️ Editar Usuario' : '➕ Crear Usuario'}</h3>
        <form onSubmit={handleSubmit} style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
          <div className="form-group">
            <label style={{ fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-muted)' }}>Nombre Completo</label>
            <input type="text" className="form-control" value={formData.nombre} onChange={e => setFormData({...formData, nombre: e.target.value})} required style={{ width: '100%', padding: '0.8rem', borderRadius: '8px', border: '1px solid #e2e8f0' }} />
          </div>
          <div className="form-group">
            <label style={{ fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-muted)' }}>Correo Electrónico</label>
            <input type="email" className="form-control" value={formData.email} onChange={e => setFormData({...formData, email: e.target.value})} required style={{ width: '100%', padding: '0.8rem', borderRadius: '8px', border: '1px solid #e2e8f0' }} />
          </div>
          <div className="form-group">
            <label style={{ fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-muted)' }}>Contraseña</label>
            <input type="text" className="form-control" value={formData.password} onChange={e => setFormData({...formData, password: e.target.value})} required style={{ width: '100%', padding: '0.8rem', borderRadius: '8px', border: '1px solid #e2e8f0' }} />
          </div>
          <div className="form-group">
            <label style={{ fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-muted)' }}>Rol</label>
            <select className="form-control" value={formData.rol} onChange={e => setFormData({...formData, rol: e.target.value})} style={{ width: '100%', padding: '0.8rem', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
              <option value="Administrador">Administrador</option>
              <option value="Colaborador">Colaborador</option>
              <option value="Espectador">Espectador</option>
            </select>
          </div>
          <div style={{ display: 'flex', gap: '1rem', marginTop: '1rem' }}>
            <button type="button" className="btn btn-slate" style={{ flex: 1, padding: '0.8rem' }} onClick={onClose}>Cancelar</button>
            <button type="submit" className="btn btn-green" style={{ flex: 1, padding: '0.8rem' }}>Guardar</button>
          </div>
        </form>
      </div>
    </div>
  );
};

function App() {
  const [user, setUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [proyectosData, setProyectosData] = useState([]);
  const [usuariosData, setUsuariosData] = useState([]);
  const [selectedProject, setSelectedProject] = useState(null);
  const [dbStatus, setDbStatus] = useState('conectando');

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      if (u) setUser(u);
      setAuthLoading(false);
    });
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    if (!user) return;
    const q = query(collection(db, "proyectos"));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const data = snapshot.docs.map(doc => ({ ...doc.data(), id: doc.id }));
      setProyectosData(data);
      setDbStatus('conectado');
    }, (err) => {
      console.error(err);
      setDbStatus('error');
    });
    return () => unsubscribe();
  }, [user]);

  useEffect(() => {
    if (!user) return;
    const qUsuarios = query(collection(db, "usuarios"));
    const unsubUsuarios = onSnapshot(qUsuarios, (snapshot) => {
      const data = snapshot.docs.map(doc => ({ ...doc.data(), id: doc.id }));
      setUsuariosData(data);
    }, (err) => {
      console.error(err);
    });
    return () => unsubUsuarios();
  }, [user]);

  const handleManualSave = async (newProyecto) => {
    try {
      await addDoc(collection(db, "proyectos"), newProyecto);
      alert('Proyecto guardado en la nube');
    } catch (e) {
      alert('Error al sincronizar con la nube');
    }
  };

  const handleProyectoFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json(ws);
        if (!validateColumns(data, PROJECT_COLUMNS, 'Proyectos')) return;

        const promises = data.map(row => {
          const newRow = { ...row };
          PROJECT_COLUMNS_OPTIONAL.forEach(col => { if (!(col in newRow)) newRow[col] = ''; });
          return addDoc(collection(db, "proyectos"), newRow);
        });
        await Promise.all(promises);
        alert(`¡Éxito! ${data.length} proyectos sincronizados en la nube.`);
      } catch (error) {
        alert('Error: ' + error.message);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = null;
  };

  const handleClearAll = async () => {
    if (window.confirm("¿Eliminar TODOS los proyectos de la nube?")) {
      const snapshot = await getDocs(collection(db, "proyectos"));
      const promises = snapshot.docs.map(d => deleteDoc(doc(db, "proyectos", d.id)));
      await Promise.all(promises);
      alert("Nube limpia.");
    }
  };

  const handleUpdateProject = async (updatedProject) => {
    try {
      const { id, ...data } = updatedProject;
      if (id) {
        await updateDoc(doc(db, "proyectos", id), data);
      } else {
        // Buscar por código si no hay ID de Firestore
        const code = updatedProject['Código Proyecto'] || updatedProject['CÓDIGO PROYECTO'];
        const q = query(collection(db, "proyectos"), where("Código Proyecto", "==", code));
        const snap = await getDocs(q);
        if (!snap.empty) {
          await updateDoc(doc(db, "proyectos", snap.docs[0].id), data);
        }
      }
    } catch (e) {
      console.error("Error sync:", e);
    }
  };

  const handleAddUser = async (newUser) => {
    try {
      await addDoc(collection(db, "usuarios"), newUser);
      alert('Usuario creado exitosamente');
    } catch (e) {
      alert('Error al crear usuario');
    }
  };

  const handleUpdateUser = async (updatedUser) => {
    try {
      const { id, ...data } = updatedUser;
      await updateDoc(doc(db, "usuarios", id), data);
      alert('Usuario actualizado');
    } catch (e) {
      console.error("Error sync:", e);
    }
  };

  const handleDeleteUser = async (id) => {
    if (window.confirm("¿Estás seguro de eliminar este usuario?")) {
      try {
        await deleteDoc(doc(db, "usuarios", id));
        alert('Usuario eliminado');
      } catch (e) {
        console.error("Error eliminando:", e);
      }
    }
  };

  if (authLoading) return <div style={{ height: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', backgroundColor: '#0f172a', color: '#fff' }}>Cargando sistema...</div>;
  if (!user) return <Login setUser={setUser} />;

  return (
    <BrowserRouter>
      <div className="app-container">
        <aside className="sidebar">
          <div className="sidebar-logo">💰 REPORTE CTAS POR COBRAR</div>
          <nav className="nav-menu">
            <NavLink to="/informacion" className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`} onClick={() => setSelectedProject(null)}>
              <div className="icon-box">📋</div> Información
            </NavLink>
            <NavLink to="/proyectos" className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`} onClick={() => setSelectedProject(null)}>
              <div className="icon-box">📂</div> Proyectos
            </NavLink>
            <NavLink to="/presupuesto" className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`} onClick={() => setSelectedProject(null)}>
              <div className="icon-box">📑</div> Detalles de Presupuestos
            </NavLink>
            <NavLink to="/dashboard" className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`}><div className="icon-box">📊</div> Dashboard General</NavLink>
          </nav>

          <div style={{ marginTop: 'auto', padding: '1.5rem', borderTop: '1px solid rgba(255,255,255,0.1)' }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem', marginBottom: '1rem' }}>
              <div style={{ width: '35px', height: '35px', backgroundColor: '#6366f1', borderRadius: '50%', display: 'flex', alignItems: 'center', justifyContent: 'center', fontWeight: 'bold', color: 'white' }}>
                {user.email ? user.email[0].toUpperCase() : 'U'}
              </div>
              <div style={{ overflow: 'hidden' }}>
                <div style={{ fontSize: '0.8rem', fontWeight: 'bold', color: 'white', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{user.email}</div>
                <div style={{ fontSize: '0.7rem', color: '#94a3b8' }}>Usuario Activo</div>
              </div>
            </div>
            <div style={{ marginTop: '1rem', padding: '0.5rem', borderRadius: '6px', fontSize: '0.7rem', backgroundColor: dbStatus === 'conectado' ? '#065f46' : '#991b1b', color: 'white', textAlign: 'center' }}>
              {dbStatus === 'conectado' ? '✅ NUBE SINCRONIZADA' : `❌ NUBE: ${dbStatus.toUpperCase()}`}
            </div>
            <button onClick={() => { signOut(auth); setUser(null); }} style={{ width: '100%', marginTop: '1rem', padding: '0.5rem', backgroundColor: 'transparent', border: '1px solid #ef4444', color: '#ef4444', borderRadius: '6px', cursor: 'pointer', fontSize: '0.75rem' }}>Cerrar Sesión</button>
          </div>
        </aside>

        <main className="main-content">
          <h1 className="page-title" style={{ marginBottom: '1.5rem' }}>REPORTE CTAS POR COBRAR</h1>
          <Routes>
            <Route path="/" element={<ProyectosModule proyectosData={proyectosData} selectedProject={selectedProject} setSelectedProject={setSelectedProject} />} />
            <Route path="/informacion" element={<InformacionModule proyectosData={proyectosData} usuariosData={usuariosData} onSaveManual={handleManualSave} onUpload={handleProyectoFileUpload} onClear={handleClearAll} onUpdateProject={handleUpdateProject} onAddUser={handleAddUser} onUpdateUser={handleUpdateUser} onDeleteUser={handleDeleteUser} />} />
            <Route path="/proyectos" element={<ProyectosModule proyectosData={proyectosData} selectedProject={selectedProject} setSelectedProject={setSelectedProject} onUpdateProject={handleUpdateProject} />} />
            <Route path="/presupuesto" element={<Presupuesto proyectosData={proyectosData} />} />
            <Route path="/costo" element={<CostoFinanciero />} />
            <Route path="/dashboard" element={<Dashboard proyectosData={proyectosData} selectedProject={selectedProject} setSelectedProject={setSelectedProject} />} />
          </Routes>
        </main>
      </div>
    </BrowserRouter>
  );
}

const InformacionModule = ({ proyectosData, usuariosData, onSaveManual, onUpload, onClear, onUpdateProject, onAddUser, onUpdateUser, onDeleteUser }) => {
  const [activeTab, setActiveTab] = useState('proyectos');
  const [showProyectoForm, setShowProyectoForm] = useState(false);
  const [editingProject, setEditingProject] = useState(null);
  const [showUserForm, setShowUserForm] = useState(false);
  const [editingUser, setEditingUser] = useState(null);

  return (
    <div className="card">
      <div style={{ display: 'flex', gap: '1rem', marginBottom: '2rem', flexWrap: 'wrap', borderBottom: '1px solid var(--border-color)', paddingBottom: '1rem' }}>
        <button className="btn" style={{ backgroundColor: activeTab === 'parametrizacion' ? '#0ea5e9' : '#94a3b8', color: 'white', fontWeight: 'bold' }} onClick={() => setActiveTab('parametrizacion')}>⚙️ PARAMETRIZACIÓN</button>
        <button className="btn" style={{ backgroundColor: activeTab === 'proyectos' ? '#f97316' : '#94a3b8', color: 'white', fontWeight: 'bold' }} onClick={() => setActiveTab('proyectos')}>📁 PROYECTOS</button>
        <button className="btn" style={{ backgroundColor: activeTab === 'usuarios' ? '#8b5cf6' : '#94a3b8', color: 'white', fontWeight: 'bold' }} onClick={() => setActiveTab('usuarios')}>👥 USUARIOS</button>
      </div>

      {activeTab === 'usuarios' && (
        <div style={{ animation: 'fadeIn 0.3s ease-in' }}>
          <h3 style={{ marginBottom: '1.5rem' }}>👥 Gestión de Colaboradores (Firestore)</h3>
          <div style={{ marginBottom: '1rem' }}>
            <button className="btn btn-green" onClick={() => setShowUserForm(true)}>➕ CREAR USUARIO</button>
          </div>
          <div className="table-container" style={{ border: '1px solid var(--border-color)', borderRadius: '8px' }}>
            <table style={{ width: '100%', fontSize: '0.85rem' }}>
              <thead style={{ backgroundColor: '#f4f6f8' }}>
                <tr><th>Nombre</th><th>Email</th><th>Rol</th><th>Contraseña</th><th>Acciones</th></tr>
              </thead>
              <tbody>
                <tr style={{ borderBottom: '1px solid #eee' }}>
                  <td style={{ padding: '1rem' }}>Admin Maestro</td>
                  <td style={{ padding: '1rem' }}>admin@control.com</td>
                  <td style={{ textAlign: 'center' }}>Administrador</td>
                  <td style={{ textAlign: 'center' }}>***</td>
                  <td style={{ textAlign: 'center' }}>🛡️ Sistema</td>
                </tr>
                {usuariosData && usuariosData.map((u, i) => (
                  <tr key={i} style={{ borderBottom: '1px solid #eee', transition: 'background 0.2s' }} onMouseOver={e => e.currentTarget.style.backgroundColor = '#f8fafc'} onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}>
                    <td style={{ padding: '1rem' }}>{u.nombre || '-'}</td>
                    <td style={{ padding: '1rem' }}>{u.email}</td>
                    <td style={{ textAlign: 'center' }}>{u.rol}</td>
                    <td style={{ textAlign: 'center' }}>{u.password}</td>
                    <td style={{ textAlign: 'center' }}>
                       <button className="btn btn-yellow" style={{ padding: '0.3rem 0.6rem', fontSize: '0.7rem', marginRight: '0.5rem' }} onClick={() => setEditingUser(u)}>✏️</button>
                       <button className="btn" style={{ backgroundColor: '#ef4444', color: 'white', padding: '0.3rem 0.6rem', fontSize: '0.7rem' }} onClick={() => onDeleteUser(u.id)}>🗑️</button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p style={{ fontSize: '0.8rem', color: 'var(--text-muted)', marginTop: '1rem' }}>Nota: Los permisos se gestionan desde el Panel de Firebase para máxima seguridad.</p>
        </div>
      )}

      {showUserForm && <UsuarioFormModal onClose={() => setShowUserForm(false)} onSave={onAddUser} />}
      {editingUser && <UsuarioFormModal initialData={editingUser} onClose={() => setEditingUser(null)} onSave={(updated) => { onUpdateUser(updated); setEditingUser(null); }} />}
      {activeTab === 'proyectos' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem', animation: 'fadeIn 0.3s ease-in' }}>
          <div style={{ display: 'flex', flexDirection: 'row', alignItems: 'center', gap: '1rem', padding: '1rem 1.5rem', backgroundColor: '#f4f6f8', borderRadius: '8px', flexWrap: 'wrap' }}>
            <h3 style={{ fontSize: '0.95rem', color: 'var(--text-dark)', fontWeight: 'bold', margin: 0, marginRight: '1rem' }}>Opciones de carga:</h3>
            <button className="btn btn-green" onClick={() => setShowProyectoForm(true)}>✍️ CARGA MANUAL</button>
            <label className="btn btn-slate" style={{ cursor: 'pointer' }}>📄 CARGA MASIVA<input type="file" style={{ display: 'none' }} onChange={onUpload} /></label>
            <button className="btn btn-yellow">✏️ MODIFICADOR</button>
            <button className="btn" style={{backgroundColor: '#ef4444', color: 'white'}} onClick={onClear}>🗑️ LIMPIAR TODO</button>
          </div>

          <div style={{ width: '100%' }}>
            <h3 style={{ fontSize: '1.2rem', color: 'var(--text-dark)', marginBottom: '1rem' }}>📊 Resumen de Proyectos ({proyectosData.length})</h3>
            <div className="table-container" style={{ maxHeight: '500px', overflowY: 'auto', border: '1px solid var(--border-color)', borderRadius: '8px' }}>
              <table style={{ width: '100%', fontSize: '0.85rem' }}>
                <thead style={{ backgroundColor: '#1e293b', color: '#fff', position: 'sticky', top: 0, zIndex: 10 }}>
                  <tr style={{ whiteSpace: 'nowrap' }}>
                    <th style={{ padding: '0.8rem', textAlign: 'center', fontSize: '0.75rem', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Acciones</th>
                    {[
                      'Código Proyecto', 'Nombre Proyecto', 'Área', 'Cliente', 'Nombre Corto',
                      'Observación Proyecto', 'País', 'Código País', 'Fecha Inicio Contractual',
                      'Fecha Fin Contractual', 'Forma de Pago', 'Tiempo de Pago [Días]',
                      'Monto del Contrato [USD]', 'Tiempo de Entrega [Días]', 'Código Contrato',
                      'Coodinador', 'Coordinador Secundario', 'Proyecto Principal',
                      'Margen Bruto Presupuestado [%]', 'IRA', 'Línea Negocio Costo',
                      'Línea Negocio Ingreso', 'Suspensión de Dimensiones', 'Fecha Fin Proyectado',
                      'Monto Proyectado [USD]', 'Margen Bruto Proyectado [%]', 'Estado',
                      'Estado RDO', 'ETC', 'Time Line Planillaje', 'Hoja de Ruta',
                      'Contratos', 'RDO Carpeta', 'Presupuesto', 'Histograma'
                    ].map(h => (
                      <th key={h} style={{ padding: '0.8rem', textAlign: h.includes('Monto') || h.includes('%') ? 'right' : 'left', fontSize: '0.75rem', textTransform: 'uppercase', letterSpacing: '0.5px' }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {proyectosData.map((p, idx) => (
                    <tr key={idx} style={{ borderBottom: '1px solid #f1f5f9', transition: 'background 0.2s', whiteSpace: 'nowrap' }} onMouseOver={e => e.currentTarget.style.backgroundColor = '#f8fafc'} onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}>
                      <td style={{ padding: '0.5rem', textAlign: 'center' }}>
                        <button 
                          className="btn btn-yellow" 
                          style={{ padding: '0.3rem 0.6rem', fontSize: '0.7rem' }}
                          onClick={() => setEditingProject(p)}
                        >✏️ Editar</button>
                      </td>
                      {[
                        'Código Proyecto', 'Nombre Proyecto', 'Área', 'Cliente', 'Nombre Corto',
                        'Observación Proyecto', 'País', 'Código País', 'Fecha Inicio Contractual',
                        'Fecha Fin Contractual', 'Forma de Pago', 'Tiempo de Pago [Días]',
                        'Monto del Contrato [USD]', 'Tiempo de Entrega [Días]', 'Código Contrato',
                        'Coodinador', 'Coordinador Secundario', 'Proyecto Principal',
                        'Margen Bruto Presupuestado [%]', 'IRA', 'Línea Negocio Costo',
                        'Línea Negocio Ingreso', 'Suspensión de Dimensiones', 'Fecha Fin Proyectado',
                        'Monto Proyectado [USD]', 'Margen Bruto Proyectado [%]', 'Estado',
                        'Estado RDO', 'ETC', 'Time Line Planillaje', 'Hoja de Ruta',
                        'Contratos', 'RDO Carpeta', 'Presupuesto', 'Histograma'
                      ].map(col => {
                        let val = p[col] || p[col.toUpperCase()] || '-';
                        
                        // Formateo especial para dinero y porcentajes
                        if (col.includes('Monto') || col.includes('[USD]')) {
                          val = `$${(parseFloat(String(val).replace(/[^0-9.-]+/g,"")) || 0).toLocaleString(undefined, { minimumFractionDigits: 2 })}`;
                        } else if (col.includes('%')) {
                          val = `${(parseFloat(String(val).replace(/[^0-9.-]+/g,"")) || 0).toLocaleString()}%`;
                        } else if (col.includes('Fecha')) {
                          val = formatDateValue(val);
                        }

                        return (
                          <td key={col} style={{ 
                            padding: '0.8rem', 
                            textAlign: col.includes('Monto') || col.includes('%') ? 'right' : 'left',
                            color: col === 'Código Proyecto' ? '#1e293b' : '#64748b',
                            fontWeight: col === 'Código Proyecto' || col.includes('Monto') ? 'bold' : 'normal',
                            fontSize: '0.8rem'
                          }}>
                            {col === 'Estado' ? (
                               <span style={{ 
                                padding: '3px 8px', borderRadius: '6px', 
                                backgroundColor: String(val).toLowerCase() === 'activo' ? '#dcfce7' : '#f1f5f9', 
                                color: String(val).toLowerCase() === 'activo' ? '#166534' : '#64748b', 
                                fontWeight: 'bold', fontSize: '0.7rem', border: '1px solid currentColor' 
                              }}>
                                {val}
                              </span>
                            ) : val}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {showProyectoForm && <ProyectoManualFormModal onClose={() => setShowProyectoForm(false)} onSave={onSaveManual} />}
      {editingProject && <ProyectoManualFormModal initialData={editingProject} onClose={() => setEditingProject(null)} onSave={(updated) => { onUpdateProject(updated); setEditingProject(null); }} />}
      {activeTab === 'parametrizacion' && <h3>Módulo de Parametrización</h3>}
      {activeTab === 'usuarios' && <h3>Módulo de Usuarios</h3>}
    </div>
  );
};

const ProyectosModule = ({ proyectosData, selectedProject, setSelectedProject, onUpdateProject }) => {
  const [searchMode, setSearchMode] = useState('id'); // 'id', 'client', 'coordinator'
  const [searchID, setSearchID] = useState('');
  const [suggestions, setSuggestions] = useState([]);
  const [filteredList, setFilteredList] = useState([]); // Para mostrar la lista de clientes o coordinadores

  // Obtener listas únicas
  const allClients = Array.from(new Set(proyectosData.map(p => p['Cliente'] || p['CLIENTE'] || 'Sin Cliente'))).sort();
  const allCoordinators = Array.from(new Set(proyectosData.map(p => p['Coordinador'] || p['COORDINADOR'] || p['Coodinador'] || 'Sin Asignar'))).sort();

  useEffect(() => {
    if (searchMode === 'id') {
      if (searchID.trim() === '') {
        setSuggestions([]);
        return;
      }
      const term = searchID.toLowerCase();
      const matches = proyectosData.filter(p => {
        const code = String(p['Código Proyecto'] || p['CÓDIGO PROYECTO'] || '').toLowerCase();
        const name = String(p['Nombre Proyecto'] || p['NOMBRE PROYECTO'] || '').toLowerCase();
        return code.includes(term) || name.includes(term);
      }).slice(0, 10);
      setSuggestions(matches);
    } else if (searchMode === 'client') {
      const term = searchID.toLowerCase();
      setFilteredList(allClients.filter(c => c.toLowerCase().includes(term)));
    } else if (searchMode === 'coordinator') {
      const term = searchID.toLowerCase();
      setFilteredList(allCoordinators.filter(c => c.toLowerCase().includes(term)));
    }
  }, [searchID, searchMode, proyectosData]);

  const handleOpenProject = (p) => {
    setSelectedProject(p);
    setSearchID('');
    setSuggestions([]);
  };

  const handleSelectFilter = (value) => {
    // Cuando selecciona un cliente o coordinador, mostramos sus proyectos en el buscador de ID
    const matches = proyectosData.filter(p => {
      if (searchMode === 'client') return (p['Cliente'] || p['CLIENTE'] || 'Sin Cliente') === value;
      if (searchMode === 'coordinator') return (p['Coordinador'] || p['COORDINADOR'] || p['Coodinador'] || 'Sin Asignar') === value;
      return false;
    });
    setSuggestions(matches);
    setSearchID(value); // Para que se vea qué seleccionó
  };

  if (selectedProject) return <div className="card"><VistaDetalleProyecto project={selectedProject} onBack={() => setSelectedProject(null)} onUpdateProject={onUpdateProject} proyectosData={proyectosData} /></div>;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem', animation: 'fadeIn 0.3s ease-in' }}>

      {/* Botones de Selección de Modo */}
      <div style={{ display: 'flex', gap: '1rem', flexWrap: 'wrap' }}>
        <button
          className="btn"
          style={{ flex: 1, padding: '1.2rem', backgroundColor: searchMode === 'id' ? '#8b5cf6' : '#fff', color: searchMode === 'id' ? '#fff' : '#475569', border: '2px solid #8b5cf6', fontWeight: 'bold', fontSize: '1rem' }}
          onClick={() => { setSearchMode('id'); setSearchID(''); }}
        >🔍 BUSCAR POR ID</button>
        <button
          className="btn"
          style={{ flex: 1, padding: '1.2rem', backgroundColor: searchMode === 'client' ? '#0ea5e9' : '#fff', color: searchMode === 'client' ? '#fff' : '#475569', border: '2px solid #0ea5e9', fontWeight: 'bold', fontSize: '1rem' }}
          onClick={() => { setSearchMode('client'); setSearchID(''); }}
        >🏢 BUSCAR POR CLIENTE</button>
        <button
          className="btn"
          style={{ flex: 1, padding: '1.2rem', backgroundColor: searchMode === 'coordinator' ? '#f59e0b' : '#fff', color: searchMode === 'coordinator' ? '#fff' : '#475569', border: '2px solid #f59e0b', fontWeight: 'bold', fontSize: '1rem' }}
          onClick={() => { setSearchMode('coordinator'); setSearchID(''); }}
        >👤 BUSCAR POR COORDINADOR</button>
      </div>

      <div className="card" style={{ padding: '2rem' }}>
        <div style={{ position: 'relative' }}>
          <span style={{ position: 'absolute', left: '15px', top: '50%', transform: 'translateY(-50%)', fontSize: '1.2rem' }}>
            {searchMode === 'id' ? '🔍' : searchMode === 'client' ? '🏢' : '👤'}
          </span>
          <input
            type="text"
            placeholder={searchMode === 'id' ? "Digitar ID o Nombre del Proyecto..." : searchMode === 'client' ? "Escribe el nombre del cliente para ver sus proyectos..." : "Escribe el nombre del coordinador..."}
            value={searchID}
            onChange={(e) => setSearchID(e.target.value)}
            style={{ width: '100%', padding: '1rem 1rem 1rem 3.5rem', borderRadius: '8px', border: '1px solid #e2e8f0', outline: 'none', fontSize: '1.1rem', backgroundColor: '#f8fafc' }}
          />

          {/* Lista Dinámica según el modo */}
          {(searchMode !== 'id' && searchID !== '' && filteredList.length > 0) && (
             <div style={{ position: 'absolute', top: '100%', left: 0, right: 0, backgroundColor: '#fff', border: '1px solid #e2e8f0', borderRadius: '8px', marginTop: '0.5rem', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)', zIndex: 100, maxHeight: '300px', overflowY: 'auto' }}>
               {filteredList.map((item, i) => (
                 <div key={i} style={{ padding: '1rem', cursor: 'pointer', borderBottom: '1px solid #f1f5f9' }} onClick={() => handleSelectFilter(item)} onMouseOver={e => e.currentTarget.style.backgroundColor = '#f8fafc'} onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}>
                   <b>{item}</b>
                 </div>
               ))}
             </div>
          )}

          {/* Sugerencias de Proyectos (Resultados finales) */}
          {suggestions.length > 0 && (
            <div style={{
              position: 'absolute', top: '100%', left: 0, right: 0,
              backgroundColor: '#fff', border: '2px solid #8b5cf6', borderRadius: '8px',
              marginTop: '0.5rem', boxShadow: '0 20px 25px -5px rgba(0,0,0,0.1)', zIndex: 110,
              maxHeight: '500px', overflowY: 'auto'
            }}>
              <div style={{ padding: '0.5rem 1rem', backgroundColor: '#f5f3ff', color: '#6d28d9', fontSize: '0.8rem', fontWeight: 'bold', borderBottom: '1px solid #ddd' }}>
                {searchMode === 'id' ? 'PROYECTOS ENCONTRADOS:' : `PROYECTOS ASOCIADOS A: ${searchID}`}
              </div>
              {suggestions.map((p, i) => (
                <div
                  key={i}
                  style={{ padding: '1rem', cursor: 'pointer', borderBottom: i === suggestions.length - 1 ? 'none' : '1px solid #f1f5f9', transition: 'background 0.2s' }}
                  onMouseOver={e => e.currentTarget.style.backgroundColor = '#f8fafc'}
                  onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}
                  onClick={() => handleOpenProject(p)}
                >
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                    <div style={{ fontWeight: 'bold', fontSize: '1rem', color: '#1e293b' }}>{p['Código Proyecto'] || p['CÓDIGO PROYECTO']}</div>
                    <span style={{ fontSize: '0.75rem', padding: '2px 8px', borderRadius: '4px', backgroundColor: '#e0f2fe', color: '#0369a1', fontWeight: 'bold' }}>{p['Estado'] || 'N/A'}</span>
                  </div>
                  <div style={{ fontSize: '0.9rem', fontWeight: '600', color: '#475569', marginTop: '0.2rem' }}>{p['Nombre Proyecto'] || p['NOMBRE PROYECTO']}</div>
                  <div style={{ display: 'flex', gap: '1rem', marginTop: '0.4rem', fontSize: '0.8rem', color: 'var(--text-muted)' }}>
                    <span>🏢 <b>Cliente:</b> {p['Cliente'] || p['CLIENTE'] || 'N/A'}</span>
                    <span>👤 <b>Coord:</b> {p['Coordinador'] || p['COORDINADOR'] || p['Coodinador'] || 'N/A'}</span>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>

        <div style={{ marginTop: '1.5rem', textAlign: 'center', color: 'var(--text-muted)', fontSize: '0.9rem' }}>
          💡 Tip: Selecciona el modo de búsqueda arriba para encontrar proyectos más rápido.
        </div>
      </div>
    </div>
  );
};

const VistaGraficaGeneral = ({ projectID }) => {
  const [activePanel, setActivePanel] = useState('presupuesto');
  const [filterStatus, setFilterStatus] = useState('all');
  const [presupuestoData, setPresupuestoData] = useState([]);
  const [costosData, setCostsData] = useState([]);
  const [ingresosData, setIngresosData] = useState([]);
  const [planillajeData, setPlanillajeData] = useState([]);
  const [presupuestoSettings, setPresupuestoSettings] = useState(null);
  const [efficiencyModal, setEfficiencyModal] = useState(false);
  const [costEfficiencyModal, setCostEfficiencyModal] = useState(false);
  const [lateInvoicesModal, setLateInvoicesModal] = useState(null);

  const parseExcelDate = (val) => {
    if (!val) return null;
    if (val instanceof Date) return val;
    if (typeof val === 'number') {
      // Conversión de número de Excel a fecha de JS
      return new Date(Math.round((val - 25569) * 86400 * 1000));
    }
    const d = new Date(val);
    return isNaN(d.getTime()) ? null : d;
  };

  const cleanAmount = (val) => {
    if (val === undefined || val === null || val === '') return 0;
    if (typeof val === 'number') return val;
    
    let str = String(val).trim().replace(/[^0-9.,-]/g, ""); // Solo dejar dígitos, puntos, comas y signos
    
    if (str === '') return 0;

    // Caso: 1.234.567,89 (Puntos miles, coma decimal)
    if (str.includes('.') && str.includes(',')) {
      const lastDot = str.lastIndexOf('.');
      const lastComma = str.lastIndexOf(',');
      if (lastComma > lastDot) {
        str = str.replace(/\./g, '').replace(',', '.');
      } else {
        str = str.replace(/,/g, '');
      }
    } else if (str.includes('.')) {
      // Caso: 1.234.567 (Solo puntos) -> ¿Son miles o decimal?
      const parts = str.split('.');
      if (parts.length > 2) {
        // Más de un punto = Miles
        str = str.replace(/\./g, '');
      } else {
        // Un solo punto. Si tiene 3 dígitos después, es probable que sea miles (ej. 1.234)
        // Excepto si es un formato de moneda muy pequeño.
        // Pero en construcción/proyectos, usualmente montos > 1000 no llevan un solo decimal.
        if (parts[1].length === 3) str = str.replace(/\./g, '');
      }
    } else if (str.includes(',')) {
      // Caso: 1,234,567 (Solo comas)
      const parts = str.split(',');
      if (parts.length > 2) {
        str = str.replace(/,/g, '');
      } else {
        if (parts[1].length === 3) str = str.replace(/,/g, '');
        else str = str.replace(',', '.'); // Ej: 12,50 -> 12.50
      }
    }
    
    const clean = parseFloat(str);
    return isNaN(clean) ? 0 : clean;
  };


  const isRealDate = (val) => {

    if (!val || val === '-' || String(val).trim() === '') return false;
    const d = parseExcelDate(val);
    return d && !isNaN(d.getTime()) && d.getFullYear() > 1900;
  };

  useEffect(() => {
    if (!projectID) return;
    
    const unsubPres = onSnapshot(doc(db, "presupuesto_data", projectID), (snapshot) => {
      if (snapshot.exists()) setPresupuestoData(snapshot.data().items || []);
    });
    
    const unsubSettings = onSnapshot(doc(db, "presupuesto_settings", projectID), (snapshot) => {
      if (snapshot.exists()) setPresupuestoSettings(snapshot.data());
    });
    
    // Escuchar colección de chunks de costos (para manejar archivos grandes > 1MB)
    const costsCol = collection(db, "costos_proyectos", projectID, "items");
    const unsubCosts = onSnapshot(costsCol, (snapshot) => {
      let allItems = [];
      snapshot.docs.forEach(d => {
        const data = d.data();
        if (data && data.items) allItems = allItems.concat(data.items);
      });
      setCostsData(allItems);
    });
    
    const unsubFacts = onSnapshot(doc(db, "facturas_proyectos", projectID), (snapshot) => {
      if (snapshot.exists()) {
        const iDataRaw = snapshot.data().items || [];
        const iData = iDataRaw.filter(f => {
          const numFactura = String(f['Número Factura'] || '').trim();
          const monto = parseFloat(String(f['Monto'] || 0).replace(/[^0-9.-]+/g,"")) || 0;
          const codigo = String(f['Código'] || f['Codigo'] || '').toLowerCase();
          const isTotalRow = numFactura.toLowerCase().includes('total') || 
                            codigo.includes('total') || 
                            Object.values(f).some(v => String(v).toLowerCase().includes('total'));
          return numFactura !== '' && numFactura !== '-' && !isTotalRow && monto !== 0;
        });
        setIngresosData(iData);
      }
    });

    const unsubPlan = onSnapshot(doc(db, "planillaje_proyectos", projectID), (snapshot) => {
      if (snapshot.exists()) setPlanillajeData(snapshot.data().items || []);
    });

    return () => { 
      unsubPres(); unsubSettings(); unsubCosts(); unsubFacts(); unsubPlan();
    };
  }, [projectID]);

  // Cálculos Globales para Análisis
  const totalPresupuesto = presupuestoData.filter(r => {
    const partida = String(r.Partida || '').trim().toUpperCase();
    return partida === 'INGRESOS';
  }).reduce((acc, curr) => acc + cleanAmount(curr.Monto), 0);

  const totalPresupuestoCostos = presupuestoData.filter(r => {
    const partida = String(r.Partida || '').trim().toUpperCase();
    return OFFICIAL_COST_LABELS.includes(partida);
  }).reduce((acc, curr) => acc + cleanAmount(curr.Monto), 0);
  const totalCostos = costosData.reduce((acc, curr) => acc + cleanAmount(curr.Monto), 0);
  const totalIngresos = ingresosData.filter(f => {
    const st = String(f['Estado F.'] || '').toLowerCase();
    const hasPago = isRealDate(f['Fecha Pago']);
    return !st.includes('anulad') && !st.includes('revers') && (hasPago || st.includes('cobrad') || st.includes('pagad'));
  }).reduce((acc, curr) => acc + cleanAmount(curr.Monto), 0);

  const totalEmitidasGlobal = ingresosData.filter(f => {
    const st = String(f['Estado F.'] || '').toLowerCase();
    const hasPago = isRealDate(f['Fecha Pago']);
    return !st.includes('anulad') && !st.includes('revers') && !hasPago && st.includes('emitid');
  }).reduce((acc, curr) => acc + cleanAmount(curr.Monto), 0);

  const margen = totalIngresos - totalCostos;

  const rentabilidad = totalIngresos > 0 ? (margen / totalIngresos) * 100 : 0;

  // --- LÓGICA DE COMPARACIÓN MENSUAL (BUDGET VS ACTUAL) ---
  const monthlyComparison = [];
  
  // Extraer parámetros o autodetectar
  let plazo = presupuestoSettings?.plazo || 12;
  let mesInicio = presupuestoSettings?.mesInicio;
  let anioInicio = presupuestoSettings?.anioInicio;

  // Autodetectar fecha de inicio si no existe configuración
  if (mesInicio === undefined || anioInicio === undefined) {
    const allDates = [
      ...presupuestoData.map(r => parseExcelDate(r.Fecha)),
      ...costosData.map(r => parseExcelDate(r.Fecha || r['Fecha'])),
      ...ingresosData.map(f => isRealDate(f['Fecha Pago']) ? parseExcelDate(f['Fecha Pago']) : null)
    ].filter(d => d instanceof Date && !isNaN(d.getTime()));

    if (allDates.length > 0) {
      const minDate = new Date(Math.min(...allDates.map(d => d.getTime())));
      mesInicio = minDate.getMonth();
      anioInicio = minDate.getFullYear();
    } else {
      // Fallback total
      mesInicio = new Date().getMonth();
      anioInicio = new Date().getFullYear();
    }
  }

  // Calculamos el rango real necesario (presupuesto + datos reales)
  const allDatesForRange = [
    ...presupuestoData.map(r => parseExcelDate(r.Fecha)),
    ...costosData.map(r => parseExcelDate(r.Fecha || r['Fecha'])),
    ...ingresosData.map(f => isRealDate(f['Fecha Pago']) ? parseExcelDate(f['Fecha Pago']) : null)
  ].filter(d => d instanceof Date && !isNaN(d.getTime()));

  let maxDate = new Date(anioInicio, mesInicio + plazo - 1, 1);
  if (allDatesForRange.length > 0) {
    const dataMax = new Date(Math.max(...allDatesForRange.map(d => d.getTime())));
    if (dataMax > maxDate) maxDate = dataMax;
  }

  const totalMonths = (maxDate.getFullYear() - anioInicio) * 12 + (maxDate.getMonth() - mesInicio) + 1;

  for (let i = 0; i < totalMonths; i++) {
    const d = new Date(anioInicio, mesInicio + i, 1);
    const mLabel = d.toLocaleString('es-ES', { month: 'short', year: 'numeric' });

    const budgetCostForMonth = presupuestoData.filter(r => {
      const rd = parseExcelDate(r.Fecha);
      const partida = String(r.Partida || '').trim().toUpperCase();
      return rd && OFFICIAL_COST_LABELS.includes(partida) && rd.getMonth() === d.getMonth() && rd.getFullYear() === d.getFullYear();
    }).reduce((sum, r) => sum + cleanAmount(r.Monto), 0);

    const budgetIncomeForMonth = presupuestoData.filter(r => {
      const rd = parseExcelDate(r.Fecha);
      const partida = String(r.Partida || '').toLowerCase();
      return rd && partida === 'ingresos' && !partida.includes('total') && !partida.includes('subtotal') && rd.getMonth() === d.getMonth() && rd.getFullYear() === d.getFullYear();
    }).reduce((sum, r) => sum + cleanAmount(r.Monto), 0);

    const costRealForMonth = costosData.filter(r => {
      const rd = parseExcelDate(r.Fecha || r['Fecha']);
      return rd && rd.getMonth() === d.getMonth() && rd.getFullYear() === d.getFullYear();
    }).reduce((sum, r) => sum + cleanAmount(r.Monto || r['Monto']), 0);

    const incomeRealForMonth = ingresosData.filter(f => {
      const hasPago = isRealDate(f['Fecha Pago']);
      const rd = hasPago ? parseExcelDate(f['Fecha Pago']) : null;
      const st = String(f['Estado F.'] || '').toLowerCase();
      const isValid = !st.includes('anulad') && !st.includes('revers') && (hasPago || st.includes('cobrad') || st.includes('pagad'));
      return rd && isValid && rd.getMonth() === d.getMonth() && rd.getFullYear() === d.getFullYear();
    }).reduce((sum, r) => sum + cleanAmount(r.Monto), 0);

    const incomeIssuedForMonth = ingresosData.filter(f => {
      const rd = parseExcelDate(f['Emisión']);
      const st = String(f['Estado F.'] || '').toLowerCase();
      const isValidEmission = !st.includes('anulad') && !st.includes('revers');
      return rd && isValidEmission && rd.getMonth() === d.getMonth() && rd.getFullYear() === d.getFullYear();
    }).reduce((sum, r) => sum + cleanAmount(r.Monto), 0);

    monthlyComparison.push({ 
      label: mLabel, 
      budgetCost: budgetCostForMonth, 
      costReal: costRealForMonth, 
      budgetIncome: budgetIncomeForMonth, 
      incomeReal: incomeRealForMonth,
      incomeIssued: incomeIssuedForMonth
    });
  }

  // --- LÓGICA PARA GRÁFICO DE INGRESOS (ACUMULADO) ---
  let cumBudgetInc = 0;
  let cumIncomeReal = 0;
  let cumIssued = 0;
  const trendLabels = monthlyComparison.map(m => m.label);
  const trendBudgetIncData = monthlyComparison.map(m => { cumBudgetInc += m.budgetIncome; return cumBudgetInc; });
  const trendIncomeRealData = monthlyComparison.map(m => { cumIncomeReal += m.incomeReal; return cumIncomeReal; });
  const trendIssuedData = monthlyComparison.map(m => { cumIssued += m.incomeIssued; return cumIssued; });

  const incomeTrendData = {
    labels: trendLabels,
    datasets: [
      {
        label: 'Meta de Ingresos (Plan)',
        data: trendBudgetIncData,
        borderColor: '#8b5cf6',
        backgroundColor: 'rgba(139, 92, 246, 0.1)',
        borderWidth: 2,
        fill: true,
        tension: 0.4
      },
      {
        label: 'Cobrado Real',
        data: trendIncomeRealData,
        borderColor: '#10b981',
        backgroundColor: 'transparent',
        borderWidth: 4,
        pointRadius: 4,
        tension: 0.4
      },
      {
        label: 'Facturado (Avance)',
        data: trendIssuedData,
        borderColor: '#0ea5e9',
        borderDash: [5, 5],
        borderWidth: 2,
        tension: 0.4
      }
    ]
  };

  // --- LÓGICA PARA GRÁFICO DE COSTOS (ACUMULADO) ---
  let cumBudgetCost = 0;
  let cumCostReal = 0;
  const trendBudgetCostData = monthlyComparison.map(m => { cumBudgetCost += m.budgetCost; return cumBudgetCost; });
  const trendCostRealData = monthlyComparison.map(m => { cumCostReal += m.costReal; return cumCostReal; });

  const costTrendData = {
    labels: trendLabels,
    datasets: [
      {
        label: 'Presupuesto de Costos (Límite)',
        data: trendBudgetCostData,
        borderColor: '#64748b',
        borderWidth: 2,
        borderDash: [5, 5],
        tension: 0.4
      },
      {
        label: 'Costo Real Ejecutado',
        data: trendCostRealData,
        borderColor: '#ef4444',
        backgroundColor: 'rgba(239, 68, 68, 0.1)',
        borderWidth: 3,
        fill: true,
        tension: 0.4
      }
    ]
  };


  // --- GRÁFICO DE COMPARACIÓN ORIGINAL (BARRAS Y LÍNEAS) ---
  const comparisonChartData = {
    labels: monthlyComparison.map(m => m.label),
    datasets: [
      { label: 'Costo Planificado (Presupuesto)', data: monthlyComparison.map(m => m.budgetCost), backgroundColor: 'rgba(139, 92, 246, 0.4)', borderColor: '#8b5cf6', borderWidth: 1, type: 'bar' },
      { label: 'Costo Real (Ejecutado)', data: monthlyComparison.map(m => m.costReal), backgroundColor: 'rgba(239, 68, 68, 0.8)', borderColor: '#ef4444', borderWidth: 1, type: 'bar' },
      { label: 'Ingreso Emitido (Facturado)', data: monthlyComparison.map(m => m.incomeIssued), borderColor: '#0ea5e9', backgroundColor: 'rgba(14, 165, 233, 0.2)', borderWidth: 2, type: 'line', tension: 0.3 },
      { label: 'Ingreso Real (Caja)', data: monthlyComparison.map(m => m.incomeReal), borderColor: '#10b981', backgroundColor: 'rgba(16, 185, 129, 0.2)', borderWidth: 2, type: 'line', tension: 0.3 }
    ]
  };

  return (
    <div style={{ animation: 'fadeIn 0.3s ease-in' }}>
      <div style={{ display: 'flex', gap: '1rem', marginBottom: '1.5rem', backgroundColor: '#fff', padding: '1rem', borderRadius: '12px', border: '1px solid var(--border-color)', flexWrap: 'wrap' }}>
        <button
          className={`btn ${activePanel === 'presupuesto' ? 'btn-purple' : 'btn-slate'}`}
          onClick={() => setActivePanel('presupuesto')}
        >🧮 Dashboard Presupuesto</button>
        <button
          className={`btn ${activePanel === 'costos' ? 'btn-red' : 'btn-slate'}`}
          style={{ backgroundColor: activePanel === 'costos' ? '#ef4444' : undefined }}
          onClick={() => setActivePanel('costos')}
        >📉 Dashboard Costos</button>
        <button
          className={`btn ${activePanel === 'ingresos' ? 'btn-green' : 'btn-slate'}`}
          onClick={() => { setActivePanel('ingresos'); setFilterStatus('all'); }}
        >💰 Dashboard Ingresos</button>
        <button
          className={`btn ${activePanel === 'analisis' ? 'btn-blue' : 'btn-slate'}`}
          style={{ backgroundColor: activePanel === 'analisis' ? '#3b82f6' : undefined }}
          onClick={() => setActivePanel('analisis')}
        >📊 Análisis del Proyecto</button>
      </div>

      {activePanel === 'presupuesto' && (() => {
        const totalBudgetIncome = presupuestoData.filter(r => {
          const partida = String(r.Partida || '').trim().toUpperCase();
          return partida === 'INGRESOS';
        }).reduce((acc, curr) => acc + cleanAmount(curr.Monto), 0);

        const totalBudgetCost = presupuestoData.filter(r => {
          const partida = String(r.Partida || '').trim().toUpperCase();
          return OFFICIAL_COST_LABELS.includes(partida);
        }).reduce((acc, curr) => acc + cleanAmount(curr.Monto), 0);
        
        return (
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '1.5rem' }}>
            <div className="card" style={{ padding: '1.5rem' }}>
              <h3 style={{ fontSize: '1.1rem', marginBottom: '1.5rem', color: 'var(--text-dark)' }}>📈 Planificación Mensual (Meta vs. Presupuesto)</h3>
              <div style={{ height: '350px' }}>
                <Bar 
                  data={{
                    labels: monthlyComparison.map(m => m.label),
                    datasets: [
                      {
                        label: 'Meta de Ingresos (Plan)',
                        data: monthlyComparison.map(m => m.budgetIncome),
                        backgroundColor: '#10b981', // Verde esmeralda
                        borderRadius: 4,
                      },
                      {
                        label: 'Presupuesto de Costos (Plan)',
                        data: monthlyComparison.map(m => m.budgetCost),
                        backgroundColor: '#8b5cf6', // Morado suave
                        borderRadius: 4,
                      }
                    ]
                  }}
                  options={{
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                      legend: { position: 'bottom' },
                      tooltip: {
                        callbacks: {
                          label: (context) => `${context.dataset.label}: $${context.raw.toLocaleString()}`
                        }
                      }
                    },
                    scales: {
                      y: {
                        beginAtZero: true,
                        ticks: {
                          callback: (value) => '$' + value.toLocaleString()
                        }
                      }
                    }
                  }}
                />
              </div>
            </div>
            <div className="card" style={{ padding: '1.5rem' }}>
              <h3 style={{ fontSize: '1rem', marginBottom: '1.5rem' }}>Métricas de Planificación</h3>
              <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
                <div style={{ padding: '1rem', backgroundColor: '#f5f3ff', borderRadius: '8px', borderLeft: '4px solid #8b5cf6' }}>
                  <span style={{ fontSize: '0.8rem', color: '#6d28d9', fontWeight: 'bold' }}>VALOR TOTAL CONTRATO (META)</span>
                  <h2 style={{ margin: 0 }}>${totalBudgetIncome.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</h2>
                </div>
                <div style={{ padding: '1rem', backgroundColor: '#fff7ed', borderRadius: '8px', borderLeft: '4px solid #f97316' }}>
                  <span style={{ fontSize: '0.8rem', color: '#c2410c', fontWeight: 'bold' }}>TOTAL COSTOS PRESUPUESTADOS</span>
                  <h2 style={{ margin: 0 }}>${totalBudgetCost.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</h2>
                </div>
                <div style={{ padding: '1rem', backgroundColor: '#f0f9ff', borderRadius: '8px', borderLeft: '4px solid #0ea5e9' }}>
                  <span style={{ fontSize: '0.8rem', color: '#0369a1', fontWeight: 'bold' }}>PARTIDAS ÚNICAS EN MATRIZ</span>
                  <h2 style={{ margin: 0 }}>{presupuestoData.length}</h2>
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      {activePanel === 'costos' && (() => {
        const totalMonto = costosData.reduce((acc, curr) => acc + (parseFloat(String(curr.Monto).replace(/[^0-9.-]+/g,"")) || 0), 0);
        const count = costosData.length;
        const prom = count > 0 ? totalMonto / count : 0;

        // Clasificación
        const clasif = costosData.reduce((acc, curr) => {
          const c = String(curr['Clasificación'] || 'Otros').trim();
          acc[c] = (acc[c] || 0) + (parseFloat(String(curr.Monto).replace(/[^0-9.-]+/g,"")) || 0);
          return acc;
        }, {});
        
        // Centro
        const centros = costosData.reduce((acc, curr) => {
          const c = String(curr['Centro de Costo'] || 'Otros').trim();
          acc[c] = (acc[c] || 0) + (parseFloat(String(curr.Monto).replace(/[^0-9.-]+/g,"")) || 0);
          return acc;
        }, {});
        const topCentros = Object.entries(centros).sort((a,b) => b[1] - a[1]).slice(0, 5);

        // Línea
        const lineas = costosData.reduce((acc, curr) => {
          const c = String(curr['Línea de Negocio'] || 'Otros').trim();
          acc[c] = (acc[c] || 0) + (parseFloat(String(curr.Monto).replace(/[^0-9.-]+/g,"")) || 0);
          return acc;
        }, {});
        const topLineas = Object.entries(lineas).sort((a,b) => b[1] - a[1]).slice(0, 5);

        const doughnutData = {
          labels: Object.keys(clasif),
          datasets: [{
            data: Object.values(clasif),
            backgroundColor: ['#ef4444', '#f97316', '#f59e0b', '#84cc16', '#06b6d4', '#8b5cf6', '#ec4899', '#64748b'],
            borderWidth: 2,
            borderColor: '#ffffff',
          }]
        };

        return (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '2rem' }}>
            
            {/* KPIs */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1.5rem' }}>
              <div className="card" style={{ padding: '1.5rem', backgroundColor: '#fef2f2', border: '1px solid #fee2e2' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '1rem' }}>
                  <div style={{ padding: '1rem', backgroundColor: '#fecaca', borderRadius: '50%', color: '#991b1b', fontSize: '1.5rem', display: 'flex', justifyContent: 'center', alignItems: 'center', width: '50px', height: '50px' }}>💸</div>
                  <div>
                    <span style={{ fontSize: '0.85rem', color: '#991b1b', fontWeight: 'bold' }}>TOTAL GASTADO</span>
                    <h2 style={{ margin: 0, color: '#7f1d1d' }}>${totalMonto.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</h2>
                  </div>
                </div>
              </div>
              <div className="card" style={{ padding: '1.5rem', border: '1px solid var(--border-color)' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '1rem' }}>
                  <div style={{ padding: '1rem', backgroundColor: '#f1f5f9', borderRadius: '50%', color: '#475569', fontSize: '1.5rem', display: 'flex', justifyContent: 'center', alignItems: 'center', width: '50px', height: '50px' }}>🧾</div>
                  <div>
                    <span style={{ fontSize: '0.85rem', color: '#475569', fontWeight: 'bold' }}>TRANSACCIONES</span>
                    <h2 style={{ margin: 0, color: '#1e293b' }}>{count.toLocaleString('en-US')}</h2>
                  </div>
                </div>
              </div>
              <div className="card" style={{ padding: '1.5rem', border: '1px solid var(--border-color)' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '1rem' }}>
                  <div style={{ padding: '1rem', backgroundColor: '#fdf4ff', borderRadius: '50%', color: '#c026d3', fontSize: '1.5rem', display: 'flex', justifyContent: 'center', alignItems: 'center', width: '50px', height: '50px' }}>📊</div>
                  <div>
                    <span style={{ fontSize: '0.85rem', color: '#a21caf', fontWeight: 'bold' }}>PROMEDIO DE GASTO</span>
                    <h2 style={{ margin: 0, color: '#701a75' }}>${prom.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</h2>
                  </div>
                </div>
              </div>
            </div>

            {/* Charts Row */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(400px, 1fr))', gap: '1.5rem' }}>
              <div className="card" style={{ padding: '1.5rem', flex: 2 }}>
                <h3 style={{ fontSize: '1.1rem', marginBottom: '1.5rem', color: 'var(--text-dark)' }}>Evolución Mensual de Costos</h3>
                <div style={{ height: '350px' }}>
                  <TimelineChart dataList={costosData} valueKey="Monto" dateKey="Fecha" labelPrefix="Gasto Mensual" />
                </div>
              </div>
              
              <div className="card" style={{ padding: '1.5rem', display: 'flex', flexDirection: 'column', alignItems: 'center', flex: 1 }}>
                <h3 style={{ fontSize: '1.1rem', marginBottom: '1rem', color: 'var(--text-dark)', width: '100%' }}>Clasificación de Costos</h3>
                <div style={{ height: '280px', width: '100%', display: 'flex', justifyContent: 'center', marginTop: '1rem' }}>
                  {Object.keys(clasif).length > 0 ? (
                    <Doughnut data={doughnutData} options={{ maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 12, padding: 15 } } }, cutout: '65%' }} />
                  ) : (
                    <div style={{ display: 'flex', alignItems: 'center', color: 'var(--text-muted)' }}>Sin datos de clasificación</div>
                  )}
                </div>
              </div>
            </div>

            {/* Top Lists */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(400px, 1fr))', gap: '1.5rem' }}>
              <div className="card" style={{ padding: '1.5rem' }}>
                <h3 style={{ fontSize: '1.1rem', marginBottom: '1.5rem', color: 'var(--text-dark)' }}>Top 5: Centros de Costo</h3>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '1.2rem' }}>
                  {topCentros.length > 0 ? topCentros.map(([nombre, monto], idx) => (
                    <div key={idx}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '0.4rem', fontSize: '0.95rem' }}>
                        <span style={{ fontWeight: '500', color: '#334155' }}>{nombre}</span>
                        <span style={{ fontWeight: 'bold', color: '#0f172a' }}>${monto.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
                      </div>
                      <div style={{ width: '100%', backgroundColor: '#f1f5f9', borderRadius: '6px', height: '10px', overflow: 'hidden' }}>
                        <div style={{ width: `${Math.min((monto / topCentros[0][1]) * 100, 100)}%`, backgroundColor: '#3b82f6', height: '100%', borderRadius: '6px', transition: 'width 1s ease-out' }}></div>
                      </div>
                    </div>
                  )) : <p style={{ color: 'var(--text-muted)' }}>No hay datos.</p>}
                </div>
              </div>

              <div className="card" style={{ padding: '1.5rem' }}>
                <h3 style={{ fontSize: '1.1rem', marginBottom: '1.5rem', color: 'var(--text-dark)' }}>Top 5: Líneas de Negocio</h3>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '1.2rem' }}>
                  {topLineas.length > 0 ? topLineas.map(([nombre, monto], idx) => (
                    <div key={idx}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '0.4rem', fontSize: '0.95rem' }}>
                        <span style={{ fontWeight: '500', color: '#334155' }}>{nombre}</span>
                        <span style={{ fontWeight: 'bold', color: '#0f172a' }}>${monto.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
                      </div>
                      <div style={{ width: '100%', backgroundColor: '#f1f5f9', borderRadius: '6px', height: '10px', overflow: 'hidden' }}>
                        <div style={{ width: `${Math.min((monto / topLineas[0][1]) * 100, 100)}%`, backgroundColor: '#10b981', height: '100%', borderRadius: '6px', transition: 'width 1s ease-out' }}></div>
                      </div>
                    </div>
                  )) : <p style={{ color: 'var(--text-muted)' }}>No hay datos.</p>}
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      {activePanel === 'ingresos' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '2rem' }}>
          {/* KPIs de Cobranza (Excluyendo Anuladas) */}
          {(() => {
            const getStatusKey = (f) => {
              const estadoRaw = String(f['Estado F.'] || '').toLowerCase();
              const hasPago = isRealDate(f['Fecha Pago']);

              if (estadoRaw.includes('anulad')) return 'anulada';
              if (estadoRaw.includes('revers')) return 'reverso';
              if (hasPago || estadoRaw.includes('cobrad') || estadoRaw.includes('pagad')) return 'cobrada';
              if (estadoRaw.includes('emitid')) return 'emitida';
              return 'pendiente';
            };

            const dataWithStatus = ingresosData.map(f => ({ ...f, _statusKey: getStatusKey(f) }));
            // Emisión Real = Todo lo que no es anulado ni reverso
            const validData = dataWithStatus.filter(f => f._statusKey !== 'anulada' && f._statusKey !== 'reverso');

            const totalEmitido = validData.reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);
            const totalCobrado = validData.filter(f => f._statusKey === 'cobrada').reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);
            
            // Pendiente = Emitidas + Pendientes (Todo lo que falta por cobrar)
            const totalPendiente = validData.filter(f => f._statusKey === 'pendiente' || f._statusKey === 'emitida').reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);
            const countPendiente = validData.filter(f => f._statusKey === 'pendiente' || f._statusKey === 'emitida').length;

            // Valor Total Planillaje
            const totalPlanillaje = planillajeData.reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);

            return (
              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '1rem' }}>
                <div className="card" style={{ borderLeft: '5px solid #64748b', padding: '1.2rem', backgroundColor: '#f8fafc' }}>
                  <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>VALOR TOTAL PLANILLAJE</span>
                  <h2 style={{ margin: '0.4rem 0', color: 'var(--text-dark)', fontSize: '1.4rem' }}>${totalPlanillaje.toLocaleString()}</h2>
                  <p style={{ margin: 0, fontSize: '0.7rem', color: 'var(--text-muted)' }}>{planillajeData.length} registros en planilla</p>
                </div>

                <div className="card" style={{ borderLeft: '5px solid #10b981', padding: '1.2rem' }}>
                  <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>EMISIÓN REAL TOTAL</span>
                  <h2 style={{ margin: '0.4rem 0', color: 'var(--text-dark)', fontSize: '1.4rem' }}>${totalEmitido.toLocaleString()}</h2>
                  <p style={{ margin: 0, fontSize: '0.7rem', color: 'var(--text-muted)' }}>{validData.length} facturas válidas</p>
                </div>
                <div className="card" style={{ borderLeft: '5px solid #8b5cf6', padding: '1.2rem' }}>
                  <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>TOTAL COBRADO</span>
                  <h2 style={{ margin: '0.4rem 0', color: '#8b5cf6', fontSize: '1.4rem' }}>${totalCobrado.toLocaleString()}</h2>
                  <p style={{ margin: 0, fontSize: '0.7rem', color: '#8b5cf6', fontWeight: 'bold' }}>
                    {((totalCobrado / (totalEmitido || 1)) * 100).toFixed(1)}% Cobrado
                  </p>
                </div>
                <div className="card" style={{ borderLeft: '5px solid #ef4444', padding: '1.2rem' }}>
                  <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>POR COBRAR (EFECTIVO)</span>
                  <h2 style={{ margin: '0.4rem 0', color: '#ef4444', fontSize: '1.4rem' }}>${totalPendiente.toLocaleString()}</h2>
                  <p style={{ margin: 0, fontSize: '0.7rem', color: '#ef4444' }}>{countPendiente} pendientes (inc. emitidas)</p>
                </div>
              </div>
            );
          })()}

          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(400px, 1fr))', gap: '2rem' }}>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem' }}>
              {/* Resumen por Estado de Facturación (Clickable) */}
              <div className="card" style={{ padding: '1.5rem', backgroundColor: '#f8fafc' }}>
                <h3 style={{ fontSize: '1rem', marginBottom: '1.2rem', display: 'flex', alignItems: 'center', gap: '0.5rem' }}>
                  📋 Resumen por Estado (Clic para filtrar tabla)
                  {filterStatus !== 'all' && <button className="btn btn-slate" style={{ padding: '2px 8px', fontSize: '0.7rem' }} onClick={() => setFilterStatus('all')}>Ver Todas</button>}
                </h3>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, 1fr)', gap: '1rem' }}>
                  {(() => {
                    const getStatusKey = (f) => {
                      const estadoRaw = String(f['Estado F.'] || '').toLowerCase();
                      const hasPago = isRealDate(f['Fecha Pago']);
                      if (estadoRaw.includes('anulad')) return 'anulada';
                      if (estadoRaw.includes('revers')) return 'reverso';
                      if (hasPago || estadoRaw.includes('cobrad') || estadoRaw.includes('pagad')) return 'cobrada';
                      if (estadoRaw.includes('emitid')) return 'emitida';
                      return 'pendiente';
                    };

                    const stats = ingresosData.reduce((acc, f) => {
                      const key = getStatusKey(f);
                      const monto = parseFloat(String(f['Monto'] || 0).replace(/[^0-9.-]+/g,"")) || 0;
                      if (!acc[key]) {
                        acc[key] = { count: 0, total: 0 };
                      }
                      acc[key].count += 1;
                      acc[key].total += monto;
                      return acc;
                    }, {
                      cobrada: {count:0, total:0},
                      emitida: {count:0, total:0},
                      anulada: {count:0, total:0},
                      reverso: {count:0, total:0},
                      pendiente: {count:0, total:0}
                    });

                    const config = {
                      cobrada: { label: 'COBRADAS', color: '#10b981', icon: '✅' },
                      emitida: { label: 'EMITIDAS', color: '#0ea5e9', icon: '📄' },
                      anulada: { label: 'ANULADAS', color: '#94a3b8', icon: '🚫' },
                      reverso: { label: 'REVERSOS', color: '#f59e0b', icon: '🔄' },
                      pendiente: { label: 'PENDIENTES', color: '#ef4444', icon: '⏳' }
                    };

                    return Object.entries(stats).map(([key, data]) => (
                      <div
                        key={key}
                        onClick={() => setFilterStatus(key)}
                        style={{
                          padding: '1rem',
                          backgroundColor: filterStatus === key ? `${config[key].color}11` : '#fff',
                          borderRadius: '8px',
                          border: filterStatus === key ? `2px solid ${config[key].color}` : `1px solid ${config[key].color}33`,
                          borderLeft: filterStatus === key ? `6px solid ${config[key].color}` : `4px solid ${config[key].color}`,
                          cursor: 'pointer',
                          transition: 'all 0.2s ease',
                          transform: filterStatus === key ? 'scale(1.02)' : 'scale(1)'
                        }}
                      >
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                          <span style={{ fontSize: '0.7rem', fontWeight: 'bold', color: 'var(--text-muted)' }}>{config[key].icon} {config[key].label}</span>
                          <span style={{ fontSize: '0.75rem', backgroundColor: '#f1f5f9', padding: '2px 6px', borderRadius: '4px' }}>{data.count}</span>
                        </div>
                        <div style={{ fontSize: '1.1rem', fontWeight: 'bold', marginTop: '0.4rem', color: 'var(--text-dark)' }}>
                          ${data.total.toLocaleString()}
                        </div>
                      </div>
                    ));
                  })()}
                </div>
              </div>

              {/* Informe de Puntualidad y Estado */}
              <div className="card" style={{ padding: '2rem', flex: 1 }}>
                <h3 style={{ marginBottom: '1.5rem' }}>⏱️ Análisis: {filterStatus === 'all' ? 'Todas las Facturas' : filterStatus.toUpperCase()}</h3>
                <div className="table-container" style={{ maxHeight: '400px', overflowY: 'auto' }}>
                <table style={{ width: '100%', fontSize: '0.9rem' }}>
                  <thead style={{ backgroundColor: '#f8fafc', position: 'sticky', top: 0 }}>
                    <tr>
                      <th>Factura</th>
                      <th>Estado</th>
                      <th style={{ textAlign: 'center' }}>Ciclo (Emis-Pago)</th>
                      <th style={{ textAlign: 'right' }}>Análisis Cobranza</th>
                    </tr>
                  </thead>
                  <tbody>
                    {ingresosData
                      .filter(f => {
                        if (filterStatus === 'all') return true;
                        const estadoRaw = String(f['Estado F.'] || '').toLowerCase();
                        const hasPago = isRealDate(f['Fecha Pago']);
                        let key = 'pendiente';
                        if (estadoRaw.includes('anulad')) key = 'anulada';
                        else if (estadoRaw.includes('revers')) key = 'reverso';
                        else if (hasPago || estadoRaw.includes('cobrad') || estadoRaw.includes('pagad')) key = 'cobrada';
                        else if (estadoRaw.includes('emitid')) key = 'emitida';
                        return key === filterStatus;
                      })
                      .map((f, i) => {
                        const estadoRaw = String(f['Estado F.'] || '').toLowerCase();
                        const pagoRaw = f['Fecha Pago'];

                        // PRIORIDAD: Si es anulada o reverso, no es cobrada
                        const isAnulada = estadoRaw.includes('anulad');
                        const isReverso = estadoRaw.includes('revers');

                        // Solo es pagada si NO es anulada NI reverso Y tiene fecha de pago real o estado cobrada
                        const hasFechaPago = isRealDate(pagoRaw);
                        const isPaid = !isAnulada && !isReverso && (hasFechaPago || estadoRaw.includes('cobrad') || estadoRaw.includes('pagad'));

                        const emisionRaw = f['Emisión'];
                        let diasCiclo = 0;
                        let isDelayed90 = false;

                        if (isPaid && emisionRaw && hasFechaPago) {
                          const dEmis = typeof emisionRaw === 'number' ? new Date(Math.round((emisionRaw - 25569) * 86400 * 1000)) : new Date(emisionRaw);
                          const dPago = typeof pagoRaw === 'number' ? new Date(Math.round((pagoRaw - 25569) * 86400 * 1000)) : new Date(pagoRaw);

                          if (!isNaN(dEmis.getTime()) && !isNaN(dPago.getTime())) {
                            const diffTime = dPago.getTime() - dEmis.getTime();
                            diasCiclo = Math.ceil(diffTime / (1000 * 60 * 60 * 24));
                            if (diasCiclo < 0) diasCiclo = 0;
                            isDelayed90 = diasCiclo > 90;
                          }
                        }

                        const isEmitida = !isAnulada && !isReverso && !isPaid && estadoRaw.includes('emitid');

                        // Lógica de Vencimiento para Emitidas
                        const vencimientoRaw = f['Vencimiento'];
                        let alertaVencimiento = null;
                        let diasRestantes = null;
                        if (isEmitida && vencimientoRaw) {
                          const dVenc = parseExcelDate(vencimientoRaw);
                          const hoy = new Date();
                          if (dVenc) {
                            diasRestantes = Math.ceil((dVenc.getTime() - hoy.getTime()) / (1000 * 60 * 60 * 24));
                            if (diasRestantes < 0) alertaVencimiento = <span style={{ color: '#ef4444', fontWeight: 'bold' }}>🚨 VENCIDA</span>;
                            else if (diasRestantes <= 15) alertaVencimiento = <span style={{ color: '#f59e0b', fontWeight: 'bold' }}>⚠️ PRÓX. A VENCER</span>;
                          }
                        }

                        return (
                          <tr key={i} style={{ opacity: (isAnulada || isReverso) ? 0.6 : 1, backgroundColor: (isAnulada || isReverso) ? '#f8fafc' : (isDelayed90 && isPaid ? '#fff1f2' : (isEmitida ? '#f0f9ff' : 'transparent')) }}>
                            <td style={{ fontWeight: '500' }}>{f['Número Factura'] || '-'}</td>
                            <td>
                              <span style={{
                                padding: '2px 6px', borderRadius: '4px', fontSize: '0.75rem',
                                backgroundColor: isAnulada ? '#94a3b8' : (isReverso ? '#f59e0b' : (isPaid ? '#dcfce7' : (isEmitida ? '#0ea5e9' : '#fef2f2'))),
                                color: isAnulada || isReverso || isEmitida ? '#fff' : (isPaid ? '#166534' : '#991b1b')
                              }}>
                                {isAnulada ? 'Anulada' : (isReverso ? 'Reverso' : (isPaid ? 'Pagado' : (isEmitida ? 'Emitido' : 'Pendiente')))}
                              </span>
                            </td>
                            <td style={{ textAlign: 'center', fontWeight: 'bold', color: isEmitida ? (diasRestantes < 0 ? '#ef4444' : '#0ea5e9') : ((isAnulada || isReverso) ? 'var(--text-muted)' : (isDelayed90 ? '#ef4444' : '#10b981')) }}>
                              {isEmitida ? (diasRestantes !== null ? (diasRestantes > 0 ? `Faltan ${diasRestantes} d.` : `Vencida ${Math.abs(diasRestantes)} d.`) : '-') : (isAnulada || isReverso || !isPaid) ? '-' : `${diasCiclo} días`}
                            </td>
                            <td style={{ textAlign: 'right' }}>
                              {(isAnulada || isReverso) ? (
                                <span style={{ color: 'var(--text-muted)' }}>{isAnulada ? '🚫 Anulada' : '🔄 Reversada'}</span>
                              ) : (
                                isPaid ? (
                                  isDelayed90 ? (
                                    <span style={{ color: '#ef4444', fontWeight: 'bold', animation: 'pulse 2s infinite' }}>🚨 ALERTA: &gt; 90 DÍAS</span>
                                  ) : (
                                    <span style={{ color: '#10b981' }}>✅ Cobro Eficiente</span>
                                  )
                                ) : (
                                  isEmitida ? (
                                    alertaVencimiento || <span style={{ color: '#0ea5e9' }}>📄 Emitida</span>
                                  ) : (
                                    <span style={{ color: 'var(--text-muted)' }}>⏳ En espera...</span>
                                  )
                                )
                              )}
                            </td>
                          </tr>
                        );
                      })
                    }
                  </tbody>
                </table>
              </div>
            </div>
          </div>

            {/* Sección de Gráficos - Solo Efectividad */}
            <div style={{ display: 'flex', justifyContent: 'center', gap: '2rem' }}>
              {/* Gráfico de Efectividad de Cobro */}
              <div className="card" style={{ padding: '2rem', display: 'flex', flexDirection: 'column', alignItems: 'center', width: '100%', maxWidth: '600px' }}>
                <h3 style={{ marginBottom: '1.5rem', width: '100%', textAlign: 'left' }}>🎯 Efectividad de Cobranza (Pagadas)</h3>
                {(() => {
                  const pagadas = ingresosData.filter(f => {
                    const st = String(f['Estado F.'] || '').toLowerCase();
                    const hasPago = isRealDate(f['Fecha Pago']);
                    return !st.includes('anulad') && !st.includes('revers') && (hasPago || st.includes('cobrad') || st.includes('pagad'));
                  });

                  const emitidas = ingresosData.filter(f => {
                    const st = String(f['Estado F.'] || '').toLowerCase();
                    const hasPago = isRealDate(f['Fecha Pago']);
                    return !st.includes('anulad') && !st.includes('revers') && !hasPago && st.includes('emitid');
                  });

                  let aTiempo = 0, totalATiempo = 0;
                  let tarde = 0, totalTarde = 0;
                  let emitidasCount = 0, totalEmitidasValue = 0;
                  const lateList = [];

                  pagadas.forEach(f => {
                    const monto = parseFloat(String(f['Monto'] || 0).replace(/[^0-9.-]+/g,"")) || 0;
                    const dEmis = parseExcelDate(f['Emisión']);
                    const dPago = parseExcelDate(f['Fecha Pago']);

                    if (dEmis && dPago) {
                      const diffDays = Math.ceil((dPago.getTime() - dEmis.getTime()) / (1000 * 60 * 60 * 24));
                      if (diffDays <= 90) {
                        aTiempo++;
                        totalATiempo += monto;
                      } else {
                        tarde++;
                        totalTarde += monto;
                        lateList.push({ ...f, _diasRetraso: diffDays });
                      }
                    }
                  });

                  emitidas.forEach(f => {
                    const monto = parseFloat(String(f['Monto'] || 0).replace(/[^0-9.-]+/g,"")) || 0;
                    emitidasCount++;
                    totalEmitidasValue += monto;
                  });

                  const totalCount = aTiempo + tarde + emitidasCount;
                  const porcATiempo = totalCount > 0 ? Math.round((aTiempo / totalCount) * 100) : 0;
                  const porcTarde = totalCount > 0 ? Math.round((tarde / totalCount) * 100) : 0;
                  const porcPendiente = totalCount > 0 ? Math.round((emitidasCount / totalCount) * 100) : 0;

                  return (
                    <div style={{ flex: 1, display: 'flex', flexDirection: 'column', justifyContent: 'center', alignItems: 'center', width: '100%' }}>
                      <div style={{ position: 'relative', width: '180px', height: '180px', marginBottom: '1.5rem' }}>
                        <svg viewBox="0 0 36 36" style={{ transform: 'rotate(-90deg)', width: '100%', height: '100%' }}>
                          <circle cx="18" cy="18" r="16" fill="none" stroke="#f1f5f9" strokeWidth="3" />
                          {/* Cobradas a tiempo (Verde) */}
                          <circle cx="18" cy="18" r="16" fill="none" stroke="#10b981" strokeWidth="3" strokeDasharray={`${porcATiempo} 100`} />
                          {/* Tardías (Rojo) */}
                          <circle cx="18" cy="18" r="16" fill="none" stroke="#ef4444" strokeWidth="3" strokeDasharray={`${porcTarde} 100`} strokeDashoffset={`-${porcATiempo}`} />
                          {/* Emitidas/Pendientes (Azul) */}
                          <circle cx="18" cy="18" r="16" fill="none" stroke="#0ea5e9" strokeWidth="3" strokeDasharray={`${porcPendiente} 100`} strokeDashoffset={`-${porcATiempo + porcTarde}`} />
                        </svg>
                        <div style={{ position: 'absolute', top: '50%', left: '50%', transform: 'translate(-50%, -50%)', textAlign: 'center' }}>
                          <span style={{ fontSize: '1.5rem', fontWeight: 'bold', color: 'var(--text-dark)' }}>{porcATiempo}%</span>
                          <span style={{ display: 'block', fontSize: '0.75rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>EFICIENCIA</span>
                        </div>
                      </div>
                      <div style={{ width: '100%', display: 'flex', flexDirection: 'column', gap: '1rem' }}>
                        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '1rem' }}>
                          <div style={{ textAlign: 'center', padding: '1rem', backgroundColor: '#f0fdf4', borderRadius: '12px', border: '1px solid #bbf7d0' }}>
                            <span style={{ fontSize: '1.5rem' }}>✅</span>
                            <h4 style={{ margin: '0.3rem 0', color: '#166534', fontSize: '1rem' }}>{aTiempo} Cobros</h4>
                            <div style={{ fontWeight: 'bold', color: '#15803d', fontSize: '0.9rem' }}>${totalATiempo.toLocaleString()}</div>
                            <span style={{ fontSize: '0.65rem', color: '#15803d', fontWeight: 'bold' }}>A TIEMPO</span>
                          </div>
                          <div
                            onClick={() => setLateInvoicesModal(lateList)}
                            style={{ textAlign: 'center', padding: '1rem', backgroundColor: '#fef2f2', borderRadius: '12px', border: '1px solid #fecaca', cursor: 'pointer' }}
                          >
                            <span style={{ fontSize: '1.5rem' }}>🚨</span>
                            <h4 style={{ margin: '0.3rem 0', color: '#991b1b', fontSize: '1rem' }}>{tarde} Tardíos</h4>
                            <div style={{ fontWeight: 'bold', color: '#b91c1c', fontSize: '0.9rem' }}>${totalTarde.toLocaleString()}</div>
                            <span style={{ fontSize: '0.65rem', color: '#b91c1c', fontWeight: 'bold' }}>FUERA DE TIEMPO</span>
                          </div>
                        </div>
                        <div 
                          onClick={() => setFilterStatus('emitida')}
                          style={{ 
                            textAlign: 'center', padding: '1.2rem', backgroundColor: '#f0f9ff', 
                            borderRadius: '12px', border: '1px solid #bae6fd', cursor: 'pointer',
                            display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '1.5rem'
                          }}
                        >
                          <div style={{ fontSize: '2rem' }}>📄</div>
                          <div style={{ textAlign: 'left' }}>
                            <div style={{ fontSize: '0.75rem', color: '#0369a1', fontWeight: 'bold', textTransform: 'uppercase' }}>Pendientes por Cobrar (Emitidas)</div>
                            <div style={{ fontSize: '1.4rem', fontWeight: '900', color: '#0c4a6e', margin: '2px 0' }}>${totalEmitidasValue.toLocaleString()}</div>
                            <div style={{ fontSize: '0.8rem', color: '#0369a1' }}>{emitidasCount} facturas en espera de pago</div>
                          </div>
                        </div>
                      </div>
                    </div>
                  );
                })()}
              </div>
            </div>
          </div>
        </div>
      )}
      {activePanel === 'analisis' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '2rem', animation: 'fadeIn 0.5s ease-out' }}>
          {/* Tarjetas de Resumen Ejecutivo */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '1.5rem' }}>
            <div className="card" style={{ borderLeft: '6px solid #3b82f6', padding: '1.5rem', backgroundColor: '#f8fafc' }}>
              <span style={{ fontSize: '0.8rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>💰 UTILIDAD REAL (CASH FLOW)</span>
              <h2 style={{ margin: '0.5rem 0', color: margen >= 0 ? '#10b981' : '#ef4444' }}>
                ${margen.toLocaleString()}
              </h2>
              <div style={{ display: 'flex', alignItems: 'center', gap: '0.5rem' }}>
                <span style={{
                  padding: '2px 10px', borderRadius: '20px', fontSize: '0.75rem', fontWeight: 'bold',
                  backgroundColor: margen >= 0 ? '#dcfce7' : '#fef2f2',
                  color: margen >= 0 ? '#166534' : '#991b1b'
                }}>
                  {rentabilidad.toFixed(1)}% Rentabilidad
                </span>
                <span style={{ fontSize: '0.7rem', color: 'var(--text-muted)' }}>Sobre ingresos cobrados</span>
              </div>
            </div>

            <div className="card" style={{ borderLeft: '6px solid #8b5cf6', padding: '1.5rem' }}>
              <span style={{ fontSize: '0.8rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>📊 EJECUCIÓN DE GASTOS</span>
              <h2 style={{ margin: '0.5rem 0' }}>{((totalCostos / (totalPresupuesto || 1)) * 100).toFixed(1)}%</h2>
              <p style={{ margin: 0, fontSize: '0.75rem', color: 'var(--text-muted)' }}>
                Gastado: ${totalCostos.toLocaleString()} de un presupuesto de ${totalPresupuesto.toLocaleString()}
              </p>
            </div>

            <div className="card" style={{ borderLeft: '6px solid #10b981', padding: '1.5rem' }}>
              <span style={{ fontSize: '0.8rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>📈 CUMPLIMIENTO DE COBROS</span>
              <h2 style={{ margin: '0.5rem 0' }}>{((totalIngresos / (totalPresupuesto || 1)) * 100).toFixed(1)}%</h2>
              <p style={{ margin: 0, fontSize: '0.75rem', color: 'var(--text-muted)' }}>
                Recuperado: ${totalIngresos.toLocaleString()} vs Meta inicial
              </p>
            </div>
          </div>

          {/* Gráfico Comparativo Barras */}
          <div className="card" style={{ padding: '2.5rem' }}>
            <h3 style={{ marginBottom: '2.5rem', display: 'flex', alignItems: 'center', gap: '0.5rem' }}>
              ⚖️ Balance Financiero General
              <span style={{ fontSize: '0.8rem', fontWeight: 'normal', color: 'var(--text-muted)', marginLeft: 'auto' }}>
                Valores expresados en moneda local ($)
              </span>
            </h3>
            <div style={{ display: 'flex', flexDirection: 'column', gap: '2rem' }}>
              {[
                { label: 'Presupuesto Inicial (Meta)', value: totalPresupuesto, color: '#8b5cf6', desc: 'Inversión/Ingreso proyectado' },
                { label: 'Costos Reales (Salidas)', value: totalCostos, color: '#ef4444', desc: 'Lo que realmente se ha gastado' },
                { label: 'Ingresos (Cobrado | Emitido)', value: totalIngresos, secondaryValue: totalEmitidasGlobal, isStacked: true, desc: 'Balance entre cobros reales y facturas en espera' }
              ].map((item, idx) => {
                const totalValue = item.isStacked ? (item.value + (item.secondaryValue || 0)) : item.value;
                const max = Math.max(totalPresupuesto, totalCostos, (totalIngresos + totalEmitidasGlobal)) || 1;
                const widthMain = (item.value / max) * 100;
                const widthSecondary = item.isStacked ? ((item.secondaryValue || 0) / max) * 100 : 0;

                return (
                  <div key={idx}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '0.6rem', alignItems: 'flex-end' }}>
                      <div>
                        <span style={{ fontWeight: 'bold', display: 'block', fontSize: '1rem' }}>{item.label}</span>
                        {item.isStacked ? (
                          <span style={{ fontSize: '0.75rem' }}>
                            <span style={{ color: '#10b981', fontWeight: 'bold' }}>Cobrado: ${item.value.toLocaleString()}</span>
                            <span style={{ margin: '0 8px', color: '#cbd5e1' }}>|</span>
                            <span style={{ color: '#0ea5e9', fontWeight: 'bold' }}>Emitido: ${item.secondaryValue.toLocaleString()}</span>
                          </span>
                        ) : (
                          <span style={{ fontSize: '0.75rem', color: 'var(--text-muted)' }}>{item.desc}</span>
                        )}
                      </div>
                      <span style={{ fontWeight: '900', color: item.isStacked ? 'var(--text-dark)' : item.color, fontSize: '1.1rem' }}>
                        ${totalValue.toLocaleString()}
                      </span>
                    </div>
                    <div style={{ width: '100%', height: '30px', backgroundColor: '#f1f5f9', borderRadius: '15px', overflow: 'hidden', boxShadow: 'inset 0 2px 4px rgba(0,0,0,0.05)', display: 'flex' }}>
                      <div style={{
                        width: `${widthMain}%`, height: '100%', backgroundColor: item.isStacked ? '#10b981' : item.color,
                        transition: 'width 1s cubic-bezier(0.4, 0, 0.2, 1)',
                        backgroundImage: 'linear-gradient(45deg, rgba(255,255,255,0.1) 25%, transparent 25%, transparent 50%, rgba(255,255,255,0.1) 50%, rgba(255,255,255,0.1) 75%, transparent 75%, transparent)',
                        backgroundSize: '30px 30px'
                      }}></div>
                      {item.isStacked && (
                        <div style={{
                          width: `${widthSecondary}%`, height: '100%', backgroundColor: '#0ea5e9',
                          transition: 'width 1s cubic-bezier(0.4, 0, 0.2, 1)',
                          backgroundImage: 'linear-gradient(45deg, rgba(255,255,255,0.05) 25%, transparent 25%, transparent 50%, rgba(255,255,255,0.05) 50%, rgba(255,255,255,0.05) 75%, transparent 75%, transparent)',
                          backgroundSize: '30px 30px',
                          borderLeft: '1px solid rgba(255,255,255,0.3)'
                        }}></div>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>



          {/* Nuevo Gráfico de Desviaciones */}
          <div style={{ display: 'grid', gridTemplateColumns: '1.5fr 1fr', gap: '1.5rem' }}>
            <div className="card" style={{ padding: '2rem' }}>
              <h3 style={{ marginBottom: '1.5rem' }}>📈 Análisis de Desviaciones Mensuales</h3>
              <div style={{ height: '350px' }}>
                {monthlyComparison.length > 0 ? (
                  <Bar 
                    data={comparisonChartData} 
                    options={{ 
                      maintainAspectRatio: false, 
                      plugins: { legend: { position: 'top' } },
                      scales: { y: { beginAtZero: true, grid: { color: '#f1f5f9' } }, x: { grid: { display: false } } }
                    }} 
                  />
                ) : (
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', height: '100%', color: 'var(--text-muted)' }}>
                    Cargue el presupuesto en el módulo correspondiente para ver la comparativa.
                  </div>
                )}
              </div>
            </div>

            <div className="card" style={{ padding: '2rem' }}>
              <h3 style={{ marginBottom: '1.5rem' }}>📊 Tabla de Cumplimiento de Ingresos</h3>
              <div className="table-container" style={{ maxHeight: '350px', overflowY: 'auto' }}>
                <table style={{ width: '100%', fontSize: '0.8rem' }}>
                  <thead style={{ backgroundColor: '#f8fafc', position: 'sticky', top: 0 }}>
                    <tr>
                      <th style={{ padding: '0.8rem', textAlign: 'left' }}>MES</th>
                      <th style={{ padding: '0.8rem', textAlign: 'right' }}>PLAN (META)</th>
                      <th style={{ padding: '0.8rem', textAlign: 'right' }}>FACTURADO</th>
                      <th style={{ padding: '0.8rem', textAlign: 'right' }}>COBRADO</th>
                      <th style={{ padding: '0.8rem', textAlign: 'right' }}>% CUMP.</th>
                    </tr>
                  </thead>
                  <tbody>
                    {monthlyComparison.map((m, i) => {
                      const compliancePerc = m.budgetIncome > 0 ? ((m.incomeReal / m.budgetIncome) * 100) : 0;
                      return (
                        <tr key={i} style={{ borderBottom: '1px solid #f1f5f9' }}>
                          <td style={{ padding: '0.8rem', fontWeight: 'bold' }}>{m.label}</td>
                          <td style={{ padding: '0.8rem', textAlign: 'right', color: '#64748b' }}>${m.budgetIncome.toLocaleString()}</td>
                          <td style={{ padding: '0.8rem', textAlign: 'right', color: '#0ea5e9' }}>${m.incomeIssued.toLocaleString()}</td>
                          <td style={{ padding: '0.8rem', textAlign: 'right', color: '#10b981', fontWeight: 'bold' }}>${m.incomeReal.toLocaleString()}</td>
                          <td style={{ padding: '0.8rem', textAlign: 'right' }}>
                            <span style={{ 
                              padding: '2px 8px', borderRadius: '12px', fontSize: '0.7rem', fontWeight: '900',
                              backgroundColor: compliancePerc >= 100 ? '#dcfce7' : (compliancePerc > 0 ? '#f0f9ff' : '#f1f5f9'),
                              color: compliancePerc >= 100 ? '#166534' : (compliancePerc > 0 ? '#0369a1' : '#64748b')
                            }}>
                              {compliancePerc.toFixed(1)}%
                            </span>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>

          {/* SECCIÓN DE ANÁLISIS DE INGRESOS */}
          <div className="card" style={{ padding: '2rem', marginTop: '1.5rem', borderTop: '6px solid #10b981', backgroundColor: '#fff' }}>
            <h3 style={{ marginBottom: '1.5rem', display: 'flex', alignItems: 'center', gap: '0.7rem', justifyContent: 'space-between' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '0.7rem' }}>
                🎯 Análisis de Ingresos (Comportamiento de Cobranza)
              </div>
              <button 
                className="btn" 
                style={{ 
                  fontSize: '0.8rem', 
                  padding: '10px 20px', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '8px',
                  backgroundColor: '#1e3a8a', 
                  color: '#ffffff',
                  fontWeight: 'bold',
                  borderRadius: '8px',
                  border: '2px solid #1e40af',
                  cursor: 'pointer',
                  boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.1)',
                  textTransform: 'uppercase',
                  letterSpacing: '0.5px'
                }}
                onClick={() => setEfficiencyModal(true)}
              >
                📊 ANÁLISIS DE EFICIENCIA
              </button>
            </h3>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '2rem' }}>
              <div>
                <div style={{ fontSize: '0.7rem', color: '#64748b', fontWeight: 'bold', marginBottom: '0.3rem' }}>PROYECCIÓN META</div>
                <div style={{ fontSize: '1.6rem', fontWeight: '900', color: '#1e293b' }}>${totalPresupuesto.toLocaleString()}</div>
              </div>
              <div>
                <div style={{ fontSize: '0.7rem', color: '#0ea5e9', fontWeight: 'bold', marginBottom: '0.3rem' }}>FACTURADO (AVANCE)</div>
                <div style={{ fontSize: '1.6rem', fontWeight: '900', color: '#0ea5e9' }}>${(totalIngresos + totalEmitidasGlobal).toLocaleString()}</div>
              </div>
              <div>
                <div style={{ fontSize: '0.7rem', color: '#10b981', fontWeight: 'bold', marginBottom: '0.3rem' }}>COBRADO (CAJA REAL)</div>
                <div style={{ fontSize: '1.6rem', fontWeight: '900', color: '#10b981' }}>${totalIngresos.toLocaleString()}</div>
              </div>
              <div style={{ backgroundColor: '#fff7ed', padding: '1rem', borderRadius: '12px' }}>
                <div style={{ fontSize: '0.7rem', color: '#c2410c', fontWeight: 'bold', marginBottom: '0.3rem' }}>BRECHA POR COBRAR</div>
                <div style={{ fontSize: '1.6rem', fontWeight: '900', color: '#ea580c' }}>${Math.max(0, totalPresupuesto - totalIngresos).toLocaleString()}</div>
              </div>
            </div>

            <div style={{ marginTop: '2rem', height: '300px' }}>
              <Line 
                data={incomeTrendData}
                options={{ 
                  maintainAspectRatio: false, 
                  plugins: { legend: { position: 'bottom' } },
                  scales: { y: { beginAtZero: true, ticks: { callback: v => '$' + v.toLocaleString() } } }
                }} 
              />
            </div>
          </div>

          {/* SECCIÓN DE ANÁLISIS DE COSTOS */}
          <div className="card" style={{ padding: '2rem', marginTop: '1.5rem', borderTop: '6px solid #ef4444', backgroundColor: '#fff' }}>
            <h3 style={{ marginBottom: '1.5rem', display: 'flex', alignItems: 'center', gap: '0.7rem', justifyContent: 'space-between' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '0.7rem' }}>
                📉 Análisis de Costos (Ejecución Presupuestaria)
              </div>
              <button 
                className="btn" 
                style={{ 
                  fontSize: '0.8rem', 
                  padding: '10px 20px', 
                  display: 'flex', 
                  alignItems: 'center', 
                  gap: '8px',
                  backgroundColor: '#ef4444', 
                  color: '#ffffff',
                  fontWeight: 'bold',
                  borderRadius: '8px',
                  border: '2px solid #dc2626',
                  cursor: 'pointer',
                  boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.1)',
                  textTransform: 'uppercase',
                  letterSpacing: '0.5px'
                }}
                onClick={() => setCostEfficiencyModal(true)}
              >
                📉 ANÁLISIS DE EJECUCIÓN
              </button>
            </h3>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '2rem' }}>
              <div>
                <div style={{ fontSize: '0.7rem', color: '#64748b', fontWeight: 'bold', marginBottom: '0.3rem' }}>PRESUPUESTO ASIGNADO</div>
                <div style={{ fontSize: '1.6rem', fontWeight: '900', color: '#1e293b' }}>${totalPresupuestoCostos.toLocaleString()}</div>
              </div>
              <div>
                <div style={{ fontSize: '0.7rem', color: '#ef4444', fontWeight: 'bold', marginBottom: '0.3rem', display: 'flex', justifyContent: 'space-between' }}>
                  COSTO REAL EJECUTADO
                  <span style={{ fontSize: '0.6rem', color: '#94a3b8' }}>({costosData.length} reg.)</span>
                </div>
                <div style={{ fontSize: '1.6rem', fontWeight: '900', color: '#ef4444' }}>${totalCostos.toLocaleString()}</div>
              </div>
              <div style={{ backgroundColor: (totalPresupuestoCostos - totalCostos) >= 0 ? '#f0fdf4' : '#fef2f2', padding: '1rem', borderRadius: '12px', gridColumn: 'span 2' }}>
                <div style={{ fontSize: '0.7rem', color: (totalPresupuestoCostos - totalCostos) >= 0 ? '#15803d' : '#991b1b', fontWeight: 'bold', marginBottom: '0.3rem' }}>
                  {(totalPresupuestoCostos - totalCostos) >= 0 ? 'DISPONIBILIDAD (AHORRO)' : 'SOBRECOSTO (DÉFICIT)'}
                </div>
                <div style={{ fontSize: '1.6rem', fontWeight: '900', color: (totalPresupuestoCostos - totalCostos) >= 0 ? '#166534' : '#dc2626' }}>
                  ${Math.abs(totalPresupuestoCostos - totalCostos).toLocaleString()}
                </div>
              </div>
            </div>

            <div style={{ marginTop: '2rem', height: '300px' }}>
              <Line 
                data={costTrendData}
                options={{ 
                  maintainAspectRatio: false, 
                  plugins: { legend: { position: 'bottom' } },
                  scales: { y: { beginAtZero: true, ticks: { callback: v => '$' + v.toLocaleString() } } }
                }} 
              />
            </div>
          </div>
        </div>
      )}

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
                  🚨 Detalle de Cobros Tardíos ({">"} 90 días)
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
                    <th style={{ padding: '1rem', textAlign: 'center' }}>Fechas (Ems {"->"} Pago)</th>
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
                        ${(parseFloat(String(f.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0).toLocaleString()}
                      </td>
                      <td style={{ padding: '1rem', textAlign: 'center' }}>
                        <span style={{ 
                          padding: '4px 12px', borderRadius: '20px', 
                          backgroundColor: '#fef2f2', color: '#ef4444', 
                          fontWeight: 'bold', fontSize: '0.85rem',
                          border: '1px solid #fee2e2'
                        }}>
                          {f._diasRetraso} días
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
                  ${(lateInvoicesModal.reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0).toLocaleString())}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Modal de Análisis de Ejecución de Costos */}
      {costEfficiencyModal && (() => {
        const eficienciaGasto = (totalCostos / (totalPresupuestoCostos || 1)) * 100;
        const ahorroReal = totalPresupuestoCostos - totalCostos;
        const isOverBudget = ahorroReal < 0;

        // Cálculo de Burn Rate (Promedio mensual de gasto)
        const mesesTranscurridos = monthlyComparison.filter(m => m.costReal > 0).length || 1;
        const burnRate = totalCostos / mesesTranscurridos;
        
        // Proyección al finalizar (si hay presupuesto)
        const mesesPresupuestados = monthlyComparison.length || 12;
        const proyeccionFinal = burnRate * mesesPresupuestados;

        return (
          <div style={{ position: 'fixed', top: 0, left: 0, width: '100%', height: '100%', backgroundColor: 'rgba(0,0,0,0.7)', zIndex: 4000, display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(8px)' }}>
            <div className="card" style={{ width: '90%', maxWidth: '800px', padding: '2.5rem', position: 'relative', animation: 'slideUp 0.4s ease', backgroundColor: '#fff', borderRadius: '16px' }}>
              <button onClick={() => setCostEfficiencyModal(false)} style={{ position: 'absolute', top: '1.5rem', right: '1.5rem', background: 'none', border: 'none', fontSize: '1.5rem', cursor: 'pointer', color: '#64748b' }}>✖</button>
              
              <h2 style={{ marginBottom: '2rem', color: '#1e293b', display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
                📉 Análisis de Ejecución Presupuestaria (Costos)
              </h2>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '2rem' }}>
                <div style={{ padding: '1.5rem', backgroundColor: '#fff1f2', borderRadius: '16px', border: '1px solid #fecdd3' }}>
                  <span style={{ fontSize: '0.8rem', color: '#9f1239', fontWeight: 'bold' }}>BURN RATE MENSUAL</span>
                  <div style={{ fontSize: '2.5rem', fontWeight: '900', color: '#881337', margin: '0.5rem 0' }}>${burnRate.toLocaleString(undefined, {maximumFractionDigits:0})}</div>
                  <p style={{ margin: 0, fontSize: '0.8rem', color: '#9f1239' }}>Promedio de dinero consumido por mes durante la ejecución del proyecto.</p>
                </div>

                <div style={{ padding: '1.5rem', backgroundColor: isOverBudget ? '#fef2f2' : '#f0fdf4', borderRadius: '16px', border: isOverBudget ? '1px solid #fee2e2' : '1px solid #bbf7d0' }}>
                  <span style={{ fontSize: '0.8rem', color: isOverBudget ? '#991b1b' : '#166534', fontWeight: 'bold' }}>ESTADO DE DISPONIBILIDAD</span>
                  <div style={{ fontSize: '2.5rem', fontWeight: '900', color: isOverBudget ? '#dc2626' : '#14532d', margin: '0.5rem 0' }}>{isOverBudget ? 'DÉFICIT' : 'AHORRO'}</div>
                  <p style={{ margin: 0, fontSize: '0.8rem', color: isOverBudget ? '#b91c1c' : '#15803d' }}>
                    {isOverBudget ? `Usted ha excedido el presupuesto en $${Math.abs(ahorroReal).toLocaleString()}` : `Usted tiene un margen disponible de $${ahorroReal.toLocaleString()}`}
                  </p>
                </div>
              </div>

              <div style={{ marginTop: '2rem', padding: '1.5rem', backgroundColor: '#f8fafc', borderRadius: '16px', border: '1px solid #e2e8f0' }}>
                <h4 style={{ margin: '0 0 1rem 0', color: '#475569' }}>🔍 Diagnóstico de Ejecución</h4>
                <ul style={{ margin: 0, paddingLeft: '1.2rem', color: '#64748b', fontSize: '0.9rem', lineHeight: '1.6' }}>
                  <li>Se ha consumido el <b>{eficienciaGasto.toFixed(1)}%</b> del presupuesto total asignado de ${totalPresupuestoCostos.toLocaleString()}.</li>
                  <li>Si el ritmo de gasto de <b>${burnRate.toLocaleString()} mensual</b> continúa, el costo final del proyecto será de aproximadamente <b>${proyeccionFinal.toLocaleString()}</b>.</li>
                  <li>Esto representaría un <b>{proyeccionFinal > totalPresupuestoCostos ? 'Sobrecosto' : 'Ahorro'} estimado de $${Math.abs(totalPresupuestoCostos - proyeccionFinal).toLocaleString()}</b> al cierre.</li>
                </ul>
              </div>

              <div style={{ marginTop: '2.5rem', textAlign: 'right' }}>
                <button className="btn btn-red" onClick={() => setCostEfficiencyModal(false)} style={{ padding: '0.8rem 2rem', backgroundColor: '#ef4444' }}>Entendido</button>
              </div>
            </div>
          </div>
        );
      })()}
      {/* Modal de Análisis de Eficiencia */}
      {efficiencyModal && (() => {
        const pagadasValidas = ingresosData.filter(f => {
          const st = String(f['Estado F.'] || '').toLowerCase();
          const hasPago = isRealDate(f['Fecha Pago']);
          return !st.includes('anulad') && !st.includes('revers') && hasPago;
        });

        const ciclos = pagadasValidas.map(f => {
          const dEmis = parseExcelDate(f['Emisión']);
          const dPago = parseExcelDate(f['Fecha Pago']);
          if (dEmis && dPago) return Math.ceil((dPago - dEmis) / (1000 * 60 * 60 * 24));
          return null;
        }).filter(v => v !== null && v >= 0);

        const avgCiclo = ciclos.length > 0 ? (ciclos.reduce((a,b) => a+b, 0) / ciclos.length).toFixed(1) : 'N/A';
        const eficienciaReal = (totalIngresos / (totalPresupuesto || 1)) * 100;
        const metaLograda = totalIngresos >= totalPresupuesto;

        return (
          <div style={{ position: 'fixed', top: 0, left: 0, width: '100%', height: '100%', backgroundColor: 'rgba(0,0,0,0.7)', zIndex: 4000, display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(8px)' }}>
            <div className="card" style={{ width: '90%', maxWidth: '800px', padding: '2.5rem', position: 'relative', animation: 'slideUp 0.4s ease', backgroundColor: '#fff', borderRadius: '16px' }}>
              <button onClick={() => setEfficiencyModal(false)} style={{ position: 'absolute', top: '1.5rem', right: '1.5rem', background: 'none', border: 'none', fontSize: '1.5rem', cursor: 'pointer', color: '#64748b' }}>✖</button>
              
              <h2 style={{ marginBottom: '2rem', color: '#1e293b', display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
                🔎 Análisis de Comportamiento Financiero
              </h2>

              <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '2rem' }}>
                <div style={{ padding: '1.5rem', backgroundColor: '#f0f9ff', borderRadius: '16px', border: '1px solid #bae6fd' }}>
                  <span style={{ fontSize: '0.8rem', color: '#0369a1', fontWeight: 'bold' }}>CICLO PROMEDIO DE COBRO</span>
                  <div style={{ fontSize: '2.5rem', fontWeight: '900', color: '#0c4a6e', margin: '0.5rem 0' }}>{avgCiclo} <span style={{ fontSize: '1rem' }}>días</span></div>
                  <p style={{ margin: 0, fontSize: '0.8rem', color: '#075985' }}>Tiempo promedio desde emisión de factura hasta ingreso efectivo a caja.</p>
                </div>

                <div style={{ padding: '1.5rem', backgroundColor: metaLograda ? '#f0fdf4' : '#fff7ed', borderRadius: '16px', border: metaLograda ? '1px solid #bbf7d0' : '1px solid #ffedd5' }}>
                  <span style={{ fontSize: '0.8rem', color: metaLograda ? '#166534' : '#9a3412', fontWeight: 'bold' }}>EFICIENCIA DE METAS</span>
                  <div style={{ fontSize: '2.5rem', fontWeight: '900', color: metaLograda ? '#14532d' : '#7c2d12', margin: '0.5rem 0' }}>{eficienciaReal.toFixed(1)}%</div>
                  <p style={{ margin: 0, fontSize: '0.8rem', color: metaLograda ? '#15803d' : '#9a3412' }}>Porcentaje de la meta financiera total alcanzado hasta hoy.</p>
                </div>
              </div>

              <div style={{ marginTop: '2rem', padding: '1.5rem', backgroundColor: '#f8fafc', borderRadius: '16px', border: '1px solid #e2e8f0' }}>
                <h4 style={{ margin: '0 0 1rem 0', color: '#475569' }}>💡 Conclusiones del Comportamiento</h4>
                <ul style={{ margin: 0, paddingLeft: '1.2rem', color: '#64748b', fontSize: '0.9rem', lineHeight: '1.6' }}>
                  <li>La cobranza actual representa el <b>{((totalIngresos / ((totalIngresos + totalEmitidasGlobal) || 1)) * 100).toFixed(1)}%</b> del valor facturado.</li>
                  <li>Usted tiene <b>${totalEmitidasGlobal.toLocaleString()}</b> pendientes de cobro (facturas emitidas).</li>
                  <li>Al ritmo actual de <b>{avgCiclo} días</b> por ciclo, se proyecta cerrar la brecha pendiente en aproximadamente <b>{Math.ceil((totalPresupuesto - totalIngresos) / ((totalIngresos / (monthlyComparison.length || 1)) || 1))}</b> meses.</li>
                </ul>
              </div>

              <div style={{ marginTop: '2.5rem', textAlign: 'right' }}>
                <button className="btn btn-blue" onClick={() => setEfficiencyModal(false)} style={{ padding: '0.8rem 2rem' }}>Entendido</button>
              </div>
            </div>
          </div>
        );
      })()}


    </div>
  );
};

// Eliminar el antiguo componente Informacion que causaba confusión
// const Informacion = () => { ... }

const VistaDetalleProyecto = ({ project, onBack, onUpdateProject, proyectosData }) => {
  const [activeModule, setActiveModule] = useState(null);
  const [showTechnicalSheet, setShowTechnicalSheet] = useState(false);
  const projectID = (project['Código Proyecto'] || project['CÓDIGO PROYECTO'] || '').trim();
  const [subView, setSubView] = useState(null); // 'presupuesto', 'costo', 'dashboard'

  if (subView === 'presupuesto') {
    return (
      <div style={{ animation: 'fadeIn 0.3s ease-in' }}>
        <button className="btn btn-slate" style={{ marginBottom: '1.5rem' }} onClick={() => setSubView(null)}>⬅ Volver al Proyecto</button>
        <div style={{ backgroundColor: '#fff', padding: '1rem 1.5rem', borderRadius: '12px', border: '1px solid var(--border-color)', marginBottom: '1.5rem' }}>
          <h2 style={{ margin: 0, fontSize: '1.2rem' }}>Presupuesto: <span style={{ color: '#8b5cf6' }}>{project['Nombre Proyecto']}</span></h2>
        </div>
        <PresupuestoDetalle project={project} />
      </div>
    );
  }

  if (subView === 'costo') {
    return (
      <div style={{ animation: 'fadeIn 0.3s ease-in' }}>
        <button className="btn btn-slate" style={{ marginBottom: '1.5rem' }} onClick={() => setSubView(null)}>⬅ Volver al Proyecto</button>
        <div style={{ backgroundColor: '#fff', padding: '1rem 1.5rem', borderRadius: '12px', border: '1px solid var(--border-color)', marginBottom: '1.5rem' }}>
          <h2 style={{ margin: 0, fontSize: '1.2rem' }}>Costo Financiero: <span style={{ color: '#8b5cf6' }}>{project['Nombre Proyecto']}</span></h2>
        </div>
        <CostoFinanciero project={project} />
      </div>
    );
  }

  return (
    <div style={{ animation: 'fadeIn 0.3s ease-in' }}>
      <button className="btn btn-slate" style={{ marginBottom: '1.5rem' }} onClick={onBack}>⬅ Volver a la Lista</button>

      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', backgroundColor: '#fff', padding: '1.5rem', borderRadius: '12px', border: '1px solid var(--border-color)', marginBottom: '1.5rem', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.1)' }}>
        <div>
          <h2 style={{ margin: 0, color: 'var(--text-dark)' }}>{project['Nombre Proyecto']}</h2>
          <p style={{ margin: '0.2rem 0 0 0', color: 'var(--text-muted)', fontWeight: '500' }}>ID: {project['Código Proyecto']} | Cliente: {project['Cliente']}</p>
        </div>
        <div style={{ display: 'flex', gap: '1rem' }}>
          <div style={{ textAlign: 'center', padding: '0.5rem 1rem', backgroundColor: '#f0fdf4', borderRadius: '8px', border: '1px solid #bbf7d0' }}>
            <span style={{ display: 'block', fontSize: '0.75rem', color: '#166534', fontWeight: 'bold' }}>ESTADO</span>
            <span style={{ fontSize: '1rem', fontWeight: 'bold', color: '#15803d' }}>{project['Estado'] || 'N/A'}</span>
          </div>
        </div>
      </div>

      {/* Botones de Módulos */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(250px, 1fr))', gap: '1.5rem', marginBottom: '2rem' }}>
        <button
          className="card clickable-card"
          onClick={() => setActiveModule('vinculacion')}
          style={{ 
            display: 'flex', 
            alignItems: 'center', 
            gap: '1.5rem', 
            border: activeModule === 'vinculacion' ? '2px solid #f59e0b' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'vinculacion' ? '#fffbeb' : '#fff',
            boxShadow: activeModule === 'vinculacion' ? '0 10px 20px -5px rgba(245, 158, 11, 0.2)' : 'none',
            transform: activeModule === 'vinculacion' ? 'translateY(-5px)' : 'none',
            transition: 'all 0.3s ease',
            position: 'relative',
            cursor: 'pointer'
          }}
          onMouseOver={e => { if (activeModule !== 'vinculacion') e.currentTarget.style.borderColor = '#f59e0b'; }}
          onMouseOut={e => { if (activeModule !== 'vinculacion') e.currentTarget.style.borderColor = 'var(--border-color)'; }}
        >
          {activeModule === 'vinculacion' && <div style={{ position: 'absolute', top: '-10px', right: '-10px', backgroundColor: '#f59e0b', color: 'white', borderRadius: '50%', width: '24px', height: '24px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '0.8rem', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.2)' }}>✓</div>}
          <div style={{ 
            fontSize: '2.5rem', 
            backgroundColor: activeModule === 'vinculacion' ? '#f59e0b' : '#fffbeb', 
            padding: '1rem', 
            borderRadius: '12px',
            transition: 'all 0.3s ease',
            filter: activeModule === 'vinculacion' ? 'none' : 'grayscale(0.5)'
          }}>🔗</div>
          <div style={{ textAlign: 'left' }}>
            <h3 style={{ margin: 0, fontSize: '1.2rem', color: activeModule === 'vinculacion' ? '#92400e' : 'inherit' }}>VINCULACIÓN</h3>
            <p style={{ margin: 0, color: 'var(--text-muted)', fontSize: '0.85rem' }}>Conectar con otros proyectos</p>
          </div>
        </button>
        <button
          className="card clickable-card"
          onClick={() => setActiveModule('presupuesto')}
          style={{ 
            display: 'flex', 
            alignItems: 'center', 
            gap: '1.5rem', 
            border: activeModule === 'presupuesto' ? '2px solid #8b5cf6' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'presupuesto' ? '#f5f3ff' : '#fff',
            boxShadow: activeModule === 'presupuesto' ? '0 10px 20px -5px rgba(139, 92, 246, 0.2)' : 'none',
            transform: activeModule === 'presupuesto' ? 'translateY(-5px)' : 'none',
            transition: 'all 0.3s ease',
            position: 'relative',
            cursor: 'pointer'
          }}
          onMouseOver={e => { if (activeModule !== 'presupuesto') e.currentTarget.style.borderColor = '#8b5cf6'; }}
          onMouseOut={e => { if (activeModule !== 'presupuesto') e.currentTarget.style.borderColor = 'var(--border-color)'; }}
        >
          {activeModule === 'presupuesto' && <div style={{ position: 'absolute', top: '-10px', right: '-10px', backgroundColor: '#8b5cf6', color: 'white', borderRadius: '50%', width: '24px', height: '24px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '0.8rem', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.2)' }}>✓</div>}
          <div style={{ 
            fontSize: '2.5rem', 
            backgroundColor: activeModule === 'presupuesto' ? '#8b5cf6' : '#f5f3ff', 
            padding: '1rem', 
            borderRadius: '12px',
            transition: 'all 0.3s ease',
            filter: activeModule === 'presupuesto' ? 'none' : 'grayscale(0.5)'
          }}>🧮</div>
          <div style={{ textAlign: 'left' }}>
            <h3 style={{ margin: 0, fontSize: '1.2rem', color: activeModule === 'presupuesto' ? '#5b21b6' : 'inherit' }}>Presupuesto</h3>
            <p style={{ margin: 0, color: 'var(--text-muted)', fontSize: '0.85rem' }}>Control de costos y partidas</p>
          </div>
        </button>
        <button
          className="card clickable-card"
          onClick={() => setActiveModule('costos')}
          style={{ 
            display: 'flex', 
            alignItems: 'center', 
            gap: '1.5rem', 
            border: activeModule === 'costos' ? '2px solid #ef4444' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'costos' ? '#fef2f2' : '#fff',
            boxShadow: activeModule === 'costos' ? '0 10px 20px -5px rgba(239, 68, 68, 0.2)' : 'none',
            transform: activeModule === 'costos' ? 'translateY(-5px)' : 'none',
            transition: 'all 0.3s ease',
            position: 'relative',
            cursor: 'pointer'
          }}
          onMouseOver={e => { if (activeModule !== 'costos') e.currentTarget.style.borderColor = '#ef4444'; }}
          onMouseOut={e => { if (activeModule !== 'costos') e.currentTarget.style.borderColor = 'var(--border-color)'; }}
        >
          {activeModule === 'costos' && <div style={{ position: 'absolute', top: '-10px', right: '-10px', backgroundColor: '#ef4444', color: 'white', borderRadius: '50%', width: '24px', height: '24px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '0.8rem', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.2)' }}>✓</div>}
          <div style={{ 
            fontSize: '2.5rem', 
            backgroundColor: activeModule === 'costos' ? '#ef4444' : '#fef2f2', 
            padding: '1rem', 
            borderRadius: '12px',
            transition: 'all 0.3s ease',
            filter: activeModule === 'costos' ? 'none' : 'grayscale(0.5)'
          }}>📉</div>
          <div style={{ textAlign: 'left' }}>
            <h3 style={{ margin: 0, fontSize: '1.2rem', color: activeModule === 'costos' ? '#991b1b' : 'inherit' }}>COSTOS</h3>
            <p style={{ margin: 0, color: 'var(--text-muted)', fontSize: '0.85rem' }}>Gastos operativos y egresos</p>
          </div>
        </button>
        <button
          className="card clickable-card"
          onClick={() => setActiveModule('ingresos')}
          style={{ 
            display: 'flex', 
            alignItems: 'center', 
            gap: '1.5rem', 
            border: activeModule === 'ingresos' ? '2px solid #10b981' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'ingresos' ? '#ecfdf5' : '#fff',
            boxShadow: activeModule === 'ingresos' ? '0 10px 20px -5px rgba(16, 185, 129, 0.2)' : 'none',
            transform: activeModule === 'ingresos' ? 'translateY(-5px)' : 'none',
            transition: 'all 0.3s ease',
            position: 'relative',
            cursor: 'pointer'
          }}
          onMouseOver={e => { if (activeModule !== 'ingresos') e.currentTarget.style.borderColor = '#10b981'; }}
          onMouseOut={e => { if (activeModule !== 'ingresos') e.currentTarget.style.borderColor = 'var(--border-color)'; }}
        >
          {activeModule === 'ingresos' && <div style={{ position: 'absolute', top: '-10px', right: '-10px', backgroundColor: '#10b981', color: 'white', borderRadius: '50%', width: '24px', height: '24px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '0.8rem', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.2)' }}>✓</div>}
          <div style={{ 
            fontSize: '2.5rem', 
            backgroundColor: activeModule === 'ingresos' ? '#10b981' : '#ecfdf5', 
            padding: '1rem', 
            borderRadius: '12px',
            transition: 'all 0.3s ease',
            filter: activeModule === 'ingresos' ? 'none' : 'grayscale(0.5)'
          }}>💰</div>
          <div style={{ textAlign: 'left' }}>
            <h3 style={{ margin: 0, fontSize: '1.2rem', color: activeModule === 'ingresos' ? '#065f46' : 'inherit' }}>INGRESOS</h3>
            <p style={{ margin: 0, color: 'var(--text-muted)', fontSize: '0.85rem' }}>Gestión de ingresos y facturación</p>
          </div>
        </button>
        <button
          className="card clickable-card"
          onClick={() => setActiveModule('panel')}
          style={{ 
            display: 'flex', 
            alignItems: 'center', 
            gap: '1.5rem', 
            border: activeModule === 'panel' ? '2px solid #6366f1' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'panel' ? '#eef2ff' : '#fff',
            boxShadow: activeModule === 'panel' ? '0 10px 20px -5px rgba(99, 102, 241, 0.2)' : 'none',
            transform: activeModule === 'panel' ? 'translateY(-5px)' : 'none',
            transition: 'all 0.3s ease',
            position: 'relative',
            cursor: 'pointer'
          }}
          onMouseOver={e => { if (activeModule !== 'panel') e.currentTarget.style.borderColor = '#6366f1'; }}
          onMouseOut={e => { if (activeModule !== 'panel') e.currentTarget.style.borderColor = 'var(--border-color)'; }}
        >
          {activeModule === 'panel' && <div style={{ position: 'absolute', top: '-10px', right: '-10px', backgroundColor: '#6366f1', color: 'white', borderRadius: '50%', width: '24px', height: '24px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '0.8rem', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.2)' }}>✓</div>}
          <div style={{ 
            fontSize: '2.5rem', 
            backgroundColor: activeModule === 'panel' ? '#6366f1' : '#eef2ff', 
            padding: '1rem', 
            borderRadius: '12px',
            transition: 'all 0.3s ease',
            filter: activeModule === 'panel' ? 'none' : 'grayscale(0.5)'
          }}>📊</div>
          <div style={{ textAlign: 'left' }}>
            <h3 style={{ margin: 0, fontSize: '1.2rem', color: activeModule === 'panel' ? '#3730a3' : 'inherit' }}>Dashboard General</h3>
            <p style={{ margin: 0, color: 'var(--text-muted)', fontSize: '0.85rem' }}>Indicadores clave</p>
          </div>
        </button>
      </div>

      <div style={{ marginTop: '2rem' }}>
        {activeModule === 'presupuesto' && <PresupuestoDetalle project={project} />}
        {activeModule === 'ingresos' && <CostoFinanciero project={project} />}
        {activeModule === 'costos' && <CostosDetalle projectID={projectID} />}
        {activeModule === 'panel' && <VistaGraficaGeneral projectID={projectID} />}
        {activeModule === 'vinculacion' && <ModuleVinculacion project={project} onUpdateProject={onUpdateProject} proyectosData={proyectosData} />}
      </div>

      <div className="card" style={{ padding: '0', marginTop: '2rem', overflow: 'hidden' }}>
        <div
          onClick={() => setShowTechnicalSheet(!showTechnicalSheet)}
          style={{
            padding: '1.5rem 2rem',
            backgroundColor: '#f8fafc',
            cursor: 'pointer',
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            borderBottom: showTechnicalSheet ? '1px solid var(--border-color)' : 'none',
            transition: 'all 0.3s ease'
          }}
        >
          <h3 style={{ margin: 0, color: 'var(--text-dark)', fontSize: '1.1rem', display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
            📄 Ficha Técnica del Proyecto
          </h3>
          <span style={{ fontSize: '1.2rem', color: 'var(--text-muted)' }}>{showTechnicalSheet ? '🔼' : '🔽'}</span>
        </div>

        {showTechnicalSheet && (
          <div style={{ padding: '2rem', animation: 'fadeIn 0.3s ease-in' }}>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '1.5rem' }}>
              {Object.entries(project).map(([key, value]) => {
                const isUrl = String(value).startsWith('http');

                return (
                  <div key={key} style={{ minWidth: 0 }}>
                    <span style={{ display: 'block', fontSize: '0.75rem', color: 'var(--text-muted)', fontWeight: 'bold', textTransform: 'uppercase', marginBottom: '0.2rem' }}>{key}</span>
                    {isUrl ? (
                      <a
                        href={String(value)}
                        target="_blank"
                        rel="noopener noreferrer"
                        className="btn btn-slate"
                        style={{
                          padding: '0.4rem 0.8rem',
                          fontSize: '0.8rem',
                          textDecoration: 'none',
                          display: 'inline-flex',
                          alignItems: 'center',
                          gap: '0.5rem',
                          width: 'fit-content'
                        }}
                      >
                        🔗 Abrir Enlace
                      </a>
                    ) : (
                      <span style={{
                        fontSize: '0.95rem',
                        color: 'var(--text-dark)',
                        fontWeight: '500',
                        wordBreak: 'break-word',
                        display: 'block'
                      }}>
                        {String(value) || '-'}
                      </span>
                    )}
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};

const ProyectoManualFormModal = ({ onClose, onSave, initialData }) => {
  const [formData, setFormData] = useState(initialData || {
    'Código Proyecto': '', 'Nombre Proyecto': '', 'Área': '', 'Cliente': '', 'Nombre Corto': '',
    'Observación Proyecto': '', 'País': '', 'Código País': '', 'Fecha Inicio Contractual': '',
    'Fecha Fin Contractual': '', 'Forma de Pago': '', 'Tiempo de Pago [Días]': '',
    'Monto del Contrato [USD]': '', 'Tiempo de Entrega [Días]': '', 'Código Contrato': '',
    'Coodinador': '', 'Coordinador Secundario': '', 'Proyecto Principal': '',
    'Margen Bruto Presupuestado [%]': '', 'IRA': '', 'Línea Negocio Costo': '',
    'Línea Negocio Ingreso': '', 'Suspensión de Dimensiones': '', 'Fecha Fin Proyectado': '',
    'Monto Proyectado [USD]': '', 'Margen Bruto Proyectado [%]': '', 'Estado': 'Activo',
    'Estado RDO': '', 'ETC': '', 'Time Line Planillaje': '', 'Hoja de Ruta': '',
    'Contratos': '', 'RDO Carpeta': '', 'Presupuesto': '', 'Histograma': ''
  });

  const handleChange = (e) => {
    const { name, value } = e.target;
    setFormData(prev => ({ ...prev, [name]: value }));
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    onSave(formData);
  };

  return (
    <div style={{
      position: 'fixed', top: 0, left: 0, width: '100%', height: '100%',
      backgroundColor: 'rgba(0,0,0,0.5)', zIndex: 1000,
      display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(4px)'
    }}>
      <div style={{
        backgroundColor: '#fff', borderRadius: '12px', width: '95%', maxWidth: '1200px',
        padding: '2rem', boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.25)',
        animation: 'slideUp 0.3s ease-out', maxHeight: '95vh', overflowY: 'auto'
      }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem', borderBottom: '1px solid var(--border-color)', paddingBottom: '1rem' }}>
          <h2 style={{ color: 'var(--text-dark)', margin: 0, fontSize: '1.4rem' }}>{initialData ? '📝 Editar Proyecto' : '✨ Carga Manual de Proyecto'}</h2>
          <button onClick={onClose} style={{ background: 'none', border: 'none', fontSize: '1.5rem', cursor: 'pointer', color: 'var(--text-muted)' }}>✖</button>
        </div>

        <form onSubmit={handleSubmit} style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(220px, 1fr))', gap: '1rem' }}>
          {Object.keys(formData).map((key) => {
            if (key === 'Observación Proyecto') {
              return (
                <div key={key} className="form-group" style={{ gridColumn: '1 / -1' }}>
                  <label style={{fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-dark)', marginBottom: '0.3rem', display: 'block'}}>{key}</label>
                  <textarea name={key} value={formData[key]} onChange={handleChange} className="modern-input" rows="2"></textarea>
                </div>
              );
            }
            if (key === 'Estado') {
              return (
                <div key={key} className="form-group">
                  <label style={{fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-dark)', marginBottom: '0.3rem', display: 'block'}}>{key}</label>
                  <select name={key} value={formData[key]} onChange={handleChange} className="modern-input">
                    <option value="Activo">Activo</option>
                    <option value="En Pausa">En Pausa</option>
                    <option value="Cerrado">Cerrado</option>
                  </select>
                </div>
              );
            }

            let type = "text";
            if (key.includes('Fecha')) type = "date";
            if (key.includes('Monto') || key.includes('Tiempo') || key.includes('%')) type = "number";

            return (
              <div key={key} className="form-group">
                <label style={{fontSize: '0.85rem', fontWeight: 'bold', color: 'var(--text-dark)', marginBottom: '0.3rem', display: 'block'}}>{key}</label>
                <input type={type} name={key} value={formData[key]} onChange={handleChange} className="modern-input" />
              </div>
            );
          })}

          <div style={{ gridColumn: '1 / -1', display: 'flex', justifyContent: 'flex-end', gap: '1rem', marginTop: '1rem', paddingTop: '1rem', borderTop: '1px solid var(--border-color)' }}>
            <button type="button" className="btn btn-slate" onClick={onClose} style={{ padding: '0.6rem 1.2rem', fontSize: '1rem' }}>Cancelar</button>
            <button type="submit" className="btn btn-green" style={{ padding: '0.6rem 1.2rem', fontSize: '1rem' }}>Guardar Proyecto</button>
          </div>
        </form>
      </div>
    </div>
  );
};

const COSTOS_ROWS = [
  { id: 'remun', label: 'REMUNERACIONES (SALARIOS Y JORNALES)', pago: 'MES' },
  { id: 'equip_propio', label: 'EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)', pago: 'MES' },
  { id: 'equip_alq', label: 'EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)', pago: '90D' },
  { id: 'subcontratos', label: 'SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)', pago: '90D' },
  { id: 'transporte', label: 'TRANSPORTE', pago: '30D' },
  { id: 'combustibles', label: 'COMBUSTIBLES Y LUBRICANTES', pago: 'MES' },
  { id: 'materiales', label: 'MATERIALES', pago: '90D' },
  { id: 'varios', label: 'VARIOS', pago: 'MES' }
];

const INGRESOS_ROWS = [
  { id: 'ingresos', label: 'INGRESOS', pago: '30D' }
];

const PresupuestoDetalle = ({ project, children, selectedEtapa, hideExtraDetails = false }) => {
  const [presupuestoData, setPresupuestoData] = useState([]);
  const projectID = project ? (project['Código Proyecto'] || project['CÓDIGO PROYECTO']) : 'TEMP';

  const [plazo, setPlazo] = useState(18);
  const [mesInicio, setMesInicio] = useState(9); // 0-indexed (9 = Octubre)
  const [anioInicio, setAnioInicio] = useState(2024);
  const [costoFin, setCostoFin] = useState(0.94);
  const [tRate, setTRate] = useState(10); // WACC in %

  const [localMatrix, setLocalMatrix] = useState({});
  const [isLoaded, setIsLoaded] = useState(false);
  const [isSaving, setIsSaving] = useState(false);
  const [showSavedToast, setShowSavedToast] = useState(false);
  const [tempValues, setTempValues] = useState({});
  const dataRef = useRef([]); // Critical for avoiding stale state in async calls
  const debounceTimer = useRef(null);

  useEffect(() => {
    const unsubData = onSnapshot(doc(db, "presupuesto_data", projectID), (snapshot) => {
      if (snapshot.exists()) {
        const data = snapshot.data().items || [];
        setPresupuestoData(data);
        dataRef.current = data; // Keep ref updated
        const initialMatrix = {};
        data.forEach(r => {
          if (r.Fecha) {
            // Using the string directly to avoid timezone shifts
            const parts = r.Fecha.split('-');
            if (parts.length >= 2) {
              const k = `${r.Partida}_${parts[0]}-${parseInt(parts[1]) - 1}`; // Year-MonthIndex
              initialMatrix[k] = (initialMatrix[k] || 0) + (parseFloat(r.Monto) || 0);
            }
          }
        });
        setLocalMatrix(initialMatrix);
      }
      setIsLoaded(true);
    });

    const unsubSettings = onSnapshot(doc(db, "presupuesto_settings", projectID), (snapshot) => {
      if (snapshot.exists()) {
        const settings = snapshot.data();
        if (settings.plazo !== undefined) setPlazo(settings.plazo);
        if (settings.mesInicio !== undefined) setMesInicio(settings.mesInicio);
        if (settings.anioInicio !== undefined) setAnioInicio(settings.anioInicio);
        if (settings.costoFin !== undefined) setCostoFin(settings.costoFin);
        if (settings.tRate !== undefined) setTRate(settings.tRate);
      }
    });

    return () => { unsubData(); unsubSettings(); };
  }, [projectID]);

  const saveSettings = async () => {
    if (projectID !== 'TEMP') {
      setIsSaving(true);
      const settings = { plazo, mesInicio, anioInicio, costoFin, tRate };
      await setDoc(doc(db, "presupuesto_settings", projectID), settings);
      setTimeout(() => {
        setIsSaving(false);
        setShowSavedToast(true);
        setTimeout(() => setShowSavedToast(false), 2000);
      }, 500);
    }
  };

  useEffect(() => {
    if (isLoaded && projectID !== 'TEMP') {
      saveSettings();
    }
  }, [plazo, mesInicio, anioInicio, costoFin, tRate]);

  if (!isLoaded) {
    return (
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', height: '400px', gap: '1rem' }}>
        <div className="spinner" style={{ width: '50px', height: '50px', border: '5px solid #f3f3f3', borderTop: '5px solid #8b5cf6', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
        <span style={{ color: '#64748b', fontWeight: '500', fontSize: '0.9rem' }}>Sincronizando Presupuesto...</span>
        <style>{`@keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }`}</style>
      </div>
    );
  }

  if (!project) return <div className="card">Cargando datos del proyecto...</div>;

  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary', codepage: 65001 });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rawData = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
        
        let headerRowIdx = -1;
        for (let i = 0; i < rawData.length; i++) {
          if (rawData[i] && typeof rawData[i][2] === 'string' && rawData[i][2].trim().toUpperCase().includes('ETAPA')) {
            headerRowIdx = i;
            break;
          }
        }

        if (headerRowIdx === -1) {
          alert('No se detectó el formato de la Matriz (Falta la columna ETAPA en la fila de cabecera).');
          return;
        }

        const dateHeaders = rawData[headerRowIdx];
        const newRecords = [];
        const newLocalMatrix = { ...localMatrix };

        for (let i = headerRowIdx + 1; i < rawData.length; i++) {
          const row = rawData[i];
          if (!row || !row[2]) continue;
          
          const etapa = String(row[2]).trim();
          const etapaUpper = etapa.toUpperCase();
          if (etapaUpper.includes('TOTAL') || etapaUpper.includes('SUBTOTAL') || etapaUpper.includes('RESUMEN') || etapaUpper === '') continue;

          for (let c = 3; c < dateHeaders.length; c++) {
            const rawDate = dateHeaders[c];
            if (!rawDate || String(rawDate).toUpperCase().includes('TOTAL') || String(rawDate).toUpperCase() === 'VALOR') continue;
            
            const monto = parseFloat(row[c]);
            if (!isNaN(monto) && monto !== 0) {
              let d;
              if (typeof rawDate === 'number') d = new Date(Math.round((rawDate - 25569) * 86400 * 1000));
              else d = new Date(rawDate);
              
              if (d && !isNaN(d.getTime())) {
                const dateStr = d.toISOString().split('T')[0];
                newRecords.push({ Partida: etapa, Monto: monto, Fecha: dateStr, Categoría: 'Matriz Masiva' });
                
                const mKey = `${d.getFullYear()}-${d.getMonth()}`;
                const k = `${etapa}_${mKey}`;
                newLocalMatrix[k] = (newLocalMatrix[k] || 0) + monto;
              }
            }
          }
        }

        // Para evitar duplicados en carga masiva, filtramos los que ya existen para estas partidas/fechas
        // O mejor: si es carga masiva, el usuario suele querer REEMPLAZAR o AÑADIR. 

        const updated = [...presupuestoData];
        newRecords.forEach(rec => {
          const idx = updated.findIndex(r => r.Partida === rec.Partida && r.Fecha === rec.Fecha);
          if (idx !== -1) updated[idx] = rec;
          else updated.push(rec);
        });

        await setDoc(doc(db, "presupuesto_data", projectID), { items: updated });
        alert(`¡Carga de Matriz exitosa! Se procesaron ${newRecords.length} registros.`);
      } catch (error) {
        alert("Error al procesar el archivo. Verifique el formato.");
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = null;
  };

  const handleCellChange = (etapaLabel, dObj, valStr) => {
    const mKey = `${dObj.getFullYear()}-${dObj.getMonth()}`;
    const k = `${etapaLabel}_${mKey}`;
    
    const targetDateStr = `${dObj.getFullYear()}-${String(dObj.getMonth() + 1).padStart(2, '0')}-01`;
    
    // 1. Update UI immediately
    setTempValues(prev => ({ ...prev, [k]: valStr }));
    const val = parseFloat(valStr.replace(',', '.')) || 0;
    setLocalMatrix(prev => ({ ...prev, [k]: val }));
    
    // 2. Prepare the update in the Ref to avoid stale closure issues
    const currentData = [...dataRef.current];
    // Filter by comparing strings exactly
    const filtered = currentData.filter(r => !(r.Partida === etapaLabel && r.Fecha === targetDateStr));
    
    if (val !== 0) {
      filtered.push({ Partida: etapaLabel, Monto: val, Fecha: targetDateStr, Categoría: 'Matriz Manual' });
    }
    
    dataRef.current = filtered;
    setPresupuestoData(filtered);

    // 3. Debounce the Firestore write
    if (debounceTimer.current) clearTimeout(debounceTimer.current);
    debounceTimer.current = setTimeout(async () => {
      try {
        setIsSaving(true);
        await setDoc(doc(db, "presupuesto_data", projectID), { items: dataRef.current });
        setIsSaving(false);
      } catch (e) {
        console.error("Error syncing cell:", e);
        setIsSaving(false);
      }
    }, 1000); // 1 second debounce
  };

  const getCellValue = (etapaLabel, dObj) => {
    const mKey = `${dObj.getFullYear()}-${dObj.getMonth()}`;
    const k = `${etapaLabel}_${mKey}`;
    
    // Priority 1: Temp value being typed
    if (tempValues[k] !== undefined) return tempValues[k];
    
    // Priority 2: Value from matrix
    const val = localMatrix[k];
    if (val === 0) return '0';
    return val || '';
  };

  const cols = Array.from({ length: plazo }).map((_, i) => {
    const d = new Date(anioInicio, mesInicio + i, 1);
    return {
      index: i + 1,
      monthStr: d.toLocaleString('es-ES', { month: 'short' }).toUpperCase(),
      yearStr: d.getFullYear(),
      dObj: d
    };
  });

  // Subtotales Limpios: Solo sumar las categorías oficiales definidas en COSTOS_ROWS e INGRESOS_ROWS
  const costosSubtotales = cols.map(c => {
    return COSTOS_ROWS.reduce((sum, row) => {
      const mKey = `${c.dObj.getFullYear()}-${c.dObj.getMonth()}`;
      const k = `${row.label}_${mKey}`;
      return sum + (localMatrix[k] || 0);
    }, 0);
  });

  const ingresosSubtotales = cols.map(c => {
    return INGRESOS_ROWS.reduce((sum, row) => {
      const mKey = `${c.dObj.getFullYear()}-${c.dObj.getMonth()}`;
      const k = `${row.label}_${mKey}`;
      return sum + (localMatrix[k] || 0);
    }, 0);
  });

  const getRowBase = (etapaLabel) => cols.reduce((sum, c) => sum + (parseFloat(getCellValue(etapaLabel, c.dObj)) || 0), 0);

  let egresoAcum = 0;
  let ingresoAcum = 0;
  let financiamientoAcum = 0;
  let flujoAcumulado = 0;
  
  let van = 0;
  const tRateVal = tRate / 100;

  const resultTable = cols.map((c, i) => {
    const egreso = costosSubtotales[i];
    const ingreso = ingresosSubtotales[i];
    egresoAcum += egreso;
    ingresoAcum += ingreso;
    
    const flujoMes = ingreso - egreso;
    flujoAcumulado += flujoMes;
    financiamientoAcum = flujoAcumulado < 0 ? flujoAcumulado : 0;
    
    const costoF = (financiamientoAcum * -1) * (costoFin / 100);
    van += flujoMes / Math.pow(1 + tRateVal, i + 1);

    return { egreso, ingreso, egresoAcum, ingresoAcum, financiamientoAcum, flujoMes, flujoAcumulado, costoF };
  });

  const getIRR = (values) => {
    if (values.every(v => v >= 0) || values.every(v => v <= 0)) return null;
    let guess = 0.1;
    for (let i = 0; i < 100; i++) {
      let f = 0, df = 0;
      for (let j = 0; j < values.length; j++) {
        const p = Math.pow(1 + guess, j);
        f += values[j] / p;
        df -= j * values[j] / (p * (1 + guess));
      }
      const nextGuess = guess - f / df;
      if (Math.abs(nextGuess - guess) < 1e-7) return nextGuess * 100;
      guess = nextGuess;
    }
    return null;
  };

  const tirValue = getIRR(resultTable.map(r => r.flujoMes));

  const sectionStyle = { backgroundColor: '#fff', borderRadius: '12px', border: '1px solid var(--border-color)', marginBottom: '2rem', overflow: 'hidden', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' };
  const thStyle = { backgroundColor: '#1e293b', color: '#fff', padding: '0.75rem', fontSize: '0.75rem', whiteSpace: 'nowrap', borderRight: '1px solid #334155' };
  const tdStyle = { padding: '0.5rem', borderBottom: '1px solid #e2e8f0', borderRight: '1px solid #e2e8f0', fontSize: '0.8rem' };
  const inputStyle = { width: '80px', border: 'none', background: 'transparent', textAlign: 'right', outline: 'none', color: '#334155', fontWeight: '500' };
  const headerInputStyle = { border: '1px solid var(--border-color)', borderRadius: '4px', padding: '0.3rem 0.5rem', fontSize: '0.85rem', outline: 'none', backgroundColor: '#fff' };

  return (
    <div className="fade-in" style={{ paddingBottom: '3rem' }}>
      <div style={{ ...sectionStyle, padding: '1.5rem', display: 'flex', flexDirection: 'column', gap: '1.5rem' }}>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1rem', width: '100%', alignItems: 'center' }}>
          <div style={{ display: 'flex', gap: '0.5rem', alignItems: 'center', backgroundColor: '#f8fafc', padding: '0.5rem 1rem', borderRadius: '8px' }}>
            <span style={{ fontWeight: 'bold', fontSize: '0.75rem', color: '#64748b' }}>CLIENTE</span>
            <span style={{ fontWeight: 'bold', fontSize: '0.85rem', color: '#0f172a' }}>{project.Cliente || project['Cliente'] || 'PETROECUADOR'}</span>
          </div>
          <div style={{ display: 'flex', gap: '0.5rem', alignItems: 'center', backgroundColor: '#f8fafc', padding: '0.5rem 1rem', borderRadius: '8px' }}>
            <span style={{ fontWeight: 'bold', fontSize: '0.75rem', color: '#64748b' }}>PROCESO</span>
            <span style={{ fontWeight: 'bold', fontSize: '0.85rem', color: '#0f172a' }}>-</span>
          </div>
          <div style={{ display: 'flex', gap: '0.5rem', alignItems: 'center', backgroundColor: '#f8fafc', padding: '0.5rem 1rem', borderRadius: '8px' }}>
            <span style={{ fontWeight: 'bold', fontSize: '0.75rem', color: '#64748b' }}>PROYECTO</span>
            <span style={{ fontWeight: 'bold', fontSize: '0.85rem', color: '#0f172a' }}>{project.Nombre || project['Nombre Proyecto'] || 'INTERCONEXIÓN DE EQUIPOS GUANTA'}</span>
          </div>
          {!hideExtraDetails && (
            <div style={{ display: 'flex', gap: '0.8rem', alignItems: 'center', justifyContent: 'flex-end' }}>
              <label className="btn btn-purple" style={{ cursor: 'pointer', padding: '0.5rem 1rem', fontSize: '0.8rem' }}>
                <span>📄</span> CARGA MASIVA MATRIZ EXCEL
                <input type="file" style={{ display: 'none' }} accept=".xlsx, .xls" onChange={handleFileUpload} />
              </label>
              <button className="btn" style={{ backgroundColor: '#10b981', color: 'white', padding: '0.5rem 1rem', fontSize: '0.8rem' }} onClick={() => {
                const wb = XLSX.utils.book_new();
                const wsData = [
                  ["FLUJO DE CAJA PROYECTADO - " + (project.Nombre || 'PROYECTO')],
                  ["PLAZO:", plazo + " MESES"],
                  [],
                  ["INDICADOR", "TOTAL", ...cols.map(c => c.monthStr + " " + c.yearStr)]
                ];
                
                // Add Costos
                COSTOS_ROWS.forEach(row => {
                  const vals = cols.map((_, i) => localMatrix[`${row.id}_${cols[i].index}`] || 0);
                  const sum = vals.reduce((a,b) => a+b, 0);
                  wsData.push([row.label, sum, ...vals]);
                });
                
                // Add Ingresos
                INGRESOS_ROWS.forEach(row => {
                  const vals = cols.map((_, i) => localMatrix[`${row.id}_${cols[i].index}`] || 0);
                  const sum = vals.reduce((a,b) => a+b, 0);
                  wsData.push([row.label, sum, ...vals]);
                });
                
                const ws = XLSX.utils.aoa_to_sheet(wsData);
                XLSX.utils.book_append_sheet(wb, ws, "Matriz");
                XLSX.writeFile(wb, `Matriz_Flujo_${projectID}.xlsx`);
              }}>📊 EXPORTAR</button>
              <button className="btn" style={{ backgroundColor: '#3b82f6', color: 'white', padding: '0.5rem 1rem', fontSize: '0.8rem' }} onClick={async () => {
                // Guardar Configuración de Cabecera
                const settings = { plazo, mesInicio, anioInicio, costoFin, tRate };
                await setDoc(doc(db, "presupuesto_settings", projectID), settings);
                await setDoc(doc(db, "presupuesto_data", projectID), { items: presupuestoData });
                
                alert("✅ ¡Toda la configuración y datos de la matriz han sido guardados permanentemente!");
              }}>💾 GUARDAR</button>
              <button className="btn" style={{ backgroundColor: '#ef4444', color: 'white', padding: '0.5rem 1rem', fontSize: '0.8rem' }} onClick={async () => {
                if (window.confirm("⚠️ ¿Estás seguro de borrar TODA la matriz de presupuesto? Esto reseteará los valores a cero.")) {
                  setIsLoaded(false);
                  await deleteDoc(doc(db, "presupuesto_data", projectID));
                  setPresupuestoData([]);
                  setLocalMatrix({});
                  setTimeout(() => setIsLoaded(true), 500);
                }
              }}>🗑️ LIMPIAR</button>
            </div>
          )}
        </div>
        
        {/* Indicador de Estado de Sincronización */}
        <div style={{ 
          position: 'fixed', bottom: '2rem', right: '2rem', zIndex: 1000,
          display: 'flex', alignItems: 'center', gap: '0.5rem',
          backgroundColor: isSaving ? '#f8fafc' : (showSavedToast ? '#ecfdf5' : 'transparent'),
          padding: '0.6rem 1.2rem', borderRadius: '30px',
          boxShadow: (isSaving || showSavedToast) ? '0 10px 15px -3px rgba(0,0,0,0.1)' : 'none',
          transition: 'all 0.3s ease',
          opacity: (isSaving || showSavedToast) ? 1 : 0,
          transform: (isSaving || showSavedToast) ? 'translateY(0)' : 'translateY(20px)',
          border: (isSaving || showSavedToast) ? '1px solid #e2e8f0' : 'none'
        }}>
          {isSaving ? (
            <>
              <div className="spinner-small" style={{ width: '16px', height: '16px', border: '2px solid #e2e8f0', borderTop: '2px solid #8b5cf6', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
              <span style={{ fontSize: '0.8rem', color: '#64748b', fontWeight: '600' }}>Guardando cambios...</span>
            </>
          ) : (
            <>
              <span style={{ color: '#10b981' }}>✅</span>
              <span style={{ fontSize: '0.8rem', color: '#065f46', fontWeight: '600' }}>Configuración Sincronizada</span>
            </>
          )}
        </div>

        <div style={{ width: '100%', height: '1px', backgroundColor: '#e2e8f0' }}></div>
        <div style={{ display: 'flex', gap: '2rem', flexWrap: 'wrap', width: '100%', alignItems: 'center' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
            <span style={{ fontSize: '0.8rem', fontWeight: 'bold', color: '#475569' }}>PLAZO DE EJECUCIÓN</span>
            <input type="number" style={{ ...headerInputStyle, width: '60px' }} value={plazo} onChange={e => setPlazo(parseInt(e.target.value) || 12)} />
            <span style={{ fontSize: '0.75rem', color: '#64748b', fontWeight: 'bold' }}>MESES</span>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
            <span style={{ fontSize: '0.8rem', fontWeight: 'bold', color: '#475569' }}>MES INICIO</span>
            <select style={headerInputStyle} value={mesInicio} onChange={e => setMesInicio(parseInt(e.target.value))}>
              {["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"].map((m, i) => <option key={i} value={i}>{m}</option>)}
            </select>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
            <span style={{ fontSize: '0.8rem', fontWeight: 'bold', color: '#475569' }}>AÑO</span>
            <select style={headerInputStyle} value={anioInicio} onChange={e => setAnioInicio(parseInt(e.target.value))}>
              {[2020, 2021, 2022, 2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030].map(y => <option key={y} value={y}>{y}</option>)}
            </select>
          </div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
            <span style={{ fontSize: '0.8rem', fontWeight: 'bold', color: '#475569' }}>WACC (DSCTO %)</span>
            <input type="number" style={{ ...headerInputStyle, width: '60px' }} value={tRate} onChange={e => setTRate(parseFloat(e.target.value) || 0)} step="0.5" />
          </div>
        </div>
      </div>

      {children && <div style={{ marginBottom: '1.5rem' }}>{children}</div>}

      {/* 1. CONTROL DE COSTOS PRESUPUESTADOS */}
      <div style={sectionStyle}>
        <div style={{ padding: '1rem 1.5rem', backgroundColor: '#fff', borderBottom: '1px solid #e2e8f0', display: 'flex', alignItems: 'center', gap: '1rem' }}>
          <div style={{ backgroundColor: '#4f46e5', color: 'white', width: '28px', height: '28px', display: 'flex', alignItems: 'center', justifyContent: 'center', borderRadius: '6px', fontWeight: 'bold', fontSize: '0.9rem' }}>1</div>
          <h2 style={{ margin: 0, fontSize: '1.1rem', color: '#1e293b' }}>CONTROL DE COSTOS PRESUPUESTADOS</h2>
        </div>
        <div style={{ overflowX: 'auto', padding: '1rem' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', border: '1px solid #e2e8f0' }}>
            <thead>
              <tr>
                <th style={{...thStyle, width: '60px', borderTopLeftRadius: '6px'}}>PAGO</th>
                <th style={{...thStyle, textAlign: 'left', minWidth: '300px'}}>ETAPA DE COSTO</th>
                <th style={{...thStyle, backgroundColor: '#334155'}}>BASE</th>
                {cols.map((c, i) => <th key={c.index} style={{...thStyle, borderTopRightRadius: i === cols.length - 1 ? '6px' : '0'}}>{c.monthStr} {c.yearStr}</th>)}
              </tr>
            </thead>
            <tbody>
              {(selectedEtapa ? COSTOS_ROWS.filter(r => r.label === selectedEtapa) : COSTOS_ROWS).map(row => {
                const base = getRowBase(row.label);
                return (
                  <tr key={row.id} style={{ transition: 'background-color 0.2s' }} onMouseOver={e => e.currentTarget.style.backgroundColor = '#f8fafc'} onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}>
                    <td style={{...tdStyle, textAlign: 'center', color: '#64748b', fontSize: '0.75rem', fontWeight: 'bold'}}>{row.pago}</td>
                    <td style={{...tdStyle, fontWeight: 'bold', color: '#334155', fontSize: '0.75rem'}}>{row.label}</td>
                    <td style={{...tdStyle, fontWeight: 'bold', color: '#3b82f6', textAlign: 'right', backgroundColor: '#f8fafc'}}>${base.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>
                    {cols.map(c => (
                      <td key={c.index} style={{...tdStyle, padding: '0.2rem'}}>
                        <input 
                          type="text" 
                          style={inputStyle} 
                          placeholder="0" 
                          value={getCellValue(row.label, c.dObj)} 
                          onChange={e => handleCellChange(row.label, c.dObj, e.target.value)} 
                          onBlur={() => setTempValues({})} // Clear temp values on blur to sync with reality
                        />
                      </td>
                    ))}
                  </tr>
                )
              })}
              <tr style={{ backgroundColor: '#f1f5f9', borderTop: '2px solid #cbd5e1' }}>
                <td colSpan="2" style={{...tdStyle, textAlign: 'right', color: '#334155', fontWeight: 'bold'}}>TOTAL COSTOS OPERATIVOS</td>
                <td style={{...tdStyle, textAlign: 'right', color: '#1d4ed8', fontWeight: 'bold'}}>${costosSubtotales.reduce((a,b)=>a+b,0).toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>
                {costosSubtotales.map((v, i) => <td key={i} style={{...tdStyle, textAlign: 'right', color: '#1e40af', fontWeight: 'bold'}}>{v.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>)}
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {!hideExtraDetails && (
        <>
      {/* 2. PROYECCIÓN DE INGRESOS */}
      <div style={sectionStyle}>
        <div style={{ padding: '1rem 1.5rem', backgroundColor: '#fff', borderBottom: '1px solid #e2e8f0', display: 'flex', alignItems: 'center', gap: '1rem' }}>
          <div style={{ backgroundColor: '#10b981', color: 'white', width: '28px', height: '28px', display: 'flex', alignItems: 'center', justifyContent: 'center', borderRadius: '6px', fontWeight: 'bold', fontSize: '0.9rem' }}>2</div>
          <h2 style={{ margin: 0, fontSize: '1.1rem', color: '#1e293b' }}>PROYECCIÓN DE INGRESOS</h2>
        </div>
        <div style={{ overflowX: 'auto', padding: '1rem' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', border: '1px solid #e2e8f0' }}>
            <thead>
              <tr>
                <th style={{...thStyle, width: '60px', borderTopLeftRadius: '6px'}}>COBRO</th>
                <th style={{...thStyle, textAlign: 'left', minWidth: '300px'}}>ETAPA DE INGRESO</th>
                <th style={{...thStyle, backgroundColor: '#334155'}}>BASE</th>
                {cols.map((c, i) => <th key={c.index} style={{...thStyle, borderTopRightRadius: i === cols.length - 1 ? '6px' : '0'}}>{c.monthStr} {c.yearStr}</th>)}
              </tr>
            </thead>
            <tbody>
              {INGRESOS_ROWS.map(row => {
                const base = getRowBase(row.label);
                return (
                  <tr key={row.id} onMouseOver={e => e.currentTarget.style.backgroundColor = '#f0fdf4'} onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}>
                    <td style={{...tdStyle, textAlign: 'center', color: '#64748b', fontSize: '0.75rem', fontWeight: 'bold'}}>{row.pago}</td>
                    <td style={{...tdStyle, fontWeight: 'bold', color: '#334155', fontSize: '0.75rem'}}>{row.label}</td>
                    <td style={{...tdStyle, fontWeight: 'bold', color: '#10b981', textAlign: 'right', backgroundColor: '#f0fdf4'}}>${base.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>
                    {cols.map(c => (
                      <td key={c.index} style={{...tdStyle, padding: '0.2rem'}}>
                        <input 
                          type="text" 
                          style={{...inputStyle, color: '#047857'}} 
                          placeholder="0" 
                          value={getCellValue(row.label, c.dObj)} 
                          onChange={e => handleCellChange(row.label, c.dObj, e.target.value)} 
                          onBlur={() => setTempValues({})}
                        />
                      </td>
                    ))}
                  </tr>
                )
              })}
              <tr style={{ backgroundColor: '#dcfce7', borderTop: '2px solid #86efac' }}>
                <td colSpan="2" style={{...tdStyle, textAlign: 'right', color: '#166534', fontWeight: 'bold'}}>TOTAL INGRESOS PROYECTADOS</td>
                <td style={{...tdStyle, textAlign: 'right', color: '#15803d', fontWeight: 'bold'}}>${ingresosSubtotales.reduce((a,b)=>a+b,0).toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>
                {ingresosSubtotales.map((v, i) => <td key={i} style={{...tdStyle, textAlign: 'right', color: '#16a34a', fontWeight: 'bold'}}>{v > 0 ? v.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>)}
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {/* 3. FLUJO DE CAJA RESULTANTE */}
      <div style={sectionStyle}>
        <div style={{ padding: '1rem 1.5rem', backgroundColor: '#fff', borderBottom: '1px solid #e2e8f0', display: 'flex', alignItems: 'center', gap: '1rem' }}>
          <div style={{ backgroundColor: '#f59e0b', color: 'white', width: '28px', height: '28px', display: 'flex', alignItems: 'center', justifyContent: 'center', borderRadius: '6px', fontWeight: 'bold', fontSize: '0.9rem' }}>3</div>
          <h2 style={{ margin: 0, fontSize: '1.1rem', color: '#1e293b' }}>FLUJO DE CAJA RESULTANTE</h2>
        </div>
        <div style={{ overflowX: 'auto', padding: '1rem' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', border: '1px solid #e2e8f0' }}>
            <thead>
              <tr>
                <th style={{...thStyle, textAlign: 'left', minWidth: '300px', borderTopLeftRadius: '6px'}}>RESUMEN FINANCIERO</th>
                <th style={{...thStyle, backgroundColor: '#334155'}}>VALOR</th>
                {cols.map((c, i) => <th key={c.index} style={{...thStyle, borderTopRightRadius: i === cols.length - 1 ? '6px' : '0'}}>{c.index}</th>)}
              </tr>
            </thead>
            <tbody>
              <tr>
                <td style={{...tdStyle, color: '#64748b', fontSize: '0.75rem', fontWeight: '600'}}>EGRESO MENSUAL</td>
                <td style={{...tdStyle, textAlign: 'right', fontWeight: 'bold'}}>{egresoAcum > 0 ? egresoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', fontSize: '0.8rem'}}>{r.egreso > 0 ? r.egreso.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>)}
              </tr>
              <tr>
                <td style={{...tdStyle, color: '#64748b', fontSize: '0.75rem', fontWeight: '600'}}>INGRESO MENSUAL</td>
                <td style={{...tdStyle, textAlign: 'right', fontWeight: 'bold'}}>{ingresoAcum > 0 ? ingresoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', fontSize: '0.8rem'}}>{r.ingreso > 0 ? r.ingreso.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>)}
              </tr>
              <tr>
                <td style={{...tdStyle, color: '#64748b', fontSize: '0.75rem', fontWeight: '600'}}>EGRESO ACUMULADO</td>
                <td style={{...tdStyle, textAlign: 'right', fontWeight: 'bold'}}>{egresoAcum > 0 ? egresoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', fontWeight: 'bold', fontSize: '0.8rem'}}>{r.egresoAcum > 0 ? r.egresoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>)}
              </tr>
              <tr>
                <td style={{...tdStyle, color: '#64748b', fontSize: '0.75rem', fontWeight: '600'}}>INGRESO ACUMULADO</td>
                <td style={{...tdStyle, textAlign: 'right', fontWeight: 'bold'}}>{ingresoAcum > 0 ? ingresoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', fontWeight: 'bold', fontSize: '0.8rem'}}>{r.ingresoAcum > 0 ? r.ingresoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>)}
              </tr>
              <tr>
                <td style={{...tdStyle, color: '#ef4444', fontSize: '0.75rem', fontWeight: '600'}}>FINANCIAMIENTO ACUMULADO</td>
                <td style={{...tdStyle, textAlign: 'right', color: '#ef4444', fontWeight: 'bold'}}>{financiamientoAcum < 0 ? financiamientoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', color: '#ef4444', fontWeight: 'bold', fontSize: '0.8rem'}}>{r.financiamientoAcum < 0 ? r.financiamientoAcum.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2}) : '-'}</td>)}
              </tr>
              <tr style={{ backgroundColor: '#fef2f2' }}>
                <td style={{...tdStyle, color: '#ef4444', fontSize: '0.75rem', fontWeight: '600'}}>FLUJO DE CAJA MENSUAL</td>
                <td style={{...tdStyle, textAlign: 'right', color: flujoAcumulado < 0 ? '#ef4444' : '#10b981', fontWeight: 'bold'}}>{flujoAcumulado.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', color: r.flujoMes < 0 ? '#ef4444' : '#10b981', fontWeight: 'bold', fontSize: '0.8rem'}}>{r.flujoMes.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>)}
              </tr>
              <tr style={{ backgroundColor: '#fee2e2', borderTop: '2px solid #fca5a5' }}>
                <td style={{...tdStyle, color: '#b91c1c', fontWeight: 'bold', fontSize: '0.8rem'}}>FLUJO DE CAJA ACUMULADO</td>
                <td style={{...tdStyle, textAlign: 'right', color: flujoAcumulado < 0 ? '#b91c1c' : '#15803d', fontWeight: 'bold'}}>{flujoAcumulado.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', color: r.flujoAcumulado < 0 ? '#b91c1c' : '#15803d', fontWeight: 'bold', fontSize: '0.8rem'}}>{r.flujoAcumulado.toLocaleString('en-US', {minimumFractionDigits:2, maximumFractionDigits:2})}</td>)}
              </tr>
              
              <tr><td colSpan={cols.length + 2} style={{ height: '20px', backgroundColor: '#f8fafc', borderBottom: '1px solid #e2e8f0' }}></td></tr>

              <tr>
                <td style={{...tdStyle, fontStyle: 'italic', color: '#0f172a', fontWeight: 'bold', fontSize: '0.75rem'}}>COSTO FINANCIAMIENTO (%)</td>
                <td style={{...tdStyle, backgroundColor: '#f8fafc'}}>
                  <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'flex-end', gap: '0.5rem' }}>
                    <div style={{ display: 'flex', alignItems: 'center', border: '1px solid #cbd5e1', borderRadius: '4px', padding: '2px 4px', backgroundColor: '#fff' }}>
                      <input type="number" style={{...headerInputStyle, width: '50px', textAlign: 'right', border: 'none', padding: 0}} value={costoFin} onChange={e => setCostoFin(parseFloat(e.target.value)||0)} step="0.01" />
                      <span style={{marginLeft: '2px', fontSize: '0.7rem', color: '#64748b'}}>%</span>
                    </div>
                    <div style={{ color: '#f43f5e', fontWeight: 'bold' }}>{resultTable.reduce((sum, r) => sum + r.costoF, 0) > 0 ? resultTable.reduce((sum, r) => sum + r.costoF, 0).toLocaleString('en-US', {minimumFractionDigits:3, maximumFractionDigits:3}) : '-'}</div>
                  </div>
                </td>
                {resultTable.map((r, i) => <td key={i} style={{...tdStyle, textAlign: 'right', color: '#f43f5e', fontSize: '0.8rem'}}>{r.costoF > 0 ? r.costoF.toLocaleString('en-US', {minimumFractionDigits:3, maximumFractionDigits:3}) : '-'}</td>)}
              </tr>

              <tr style={{ backgroundColor: '#eff6ff' }}>
                <td style={{...tdStyle, color: '#3b82f6', fontSize: '0.75rem', fontWeight: 'bold'}}>TIR PROYECTADA</td>
                <td colSpan={cols.length + 1} style={{...tdStyle, textAlign: 'center', color: '#3b82f6', fontStyle: 'italic', fontSize: '0.8rem'}}>- En desarrollo -</td>
              </tr>

              <tr style={{ backgroundColor: '#ecfdf5', borderTop: '2px solid #a7f3d0' }}>
                <td style={{...tdStyle, fontWeight: 'bold', color: '#047857', fontSize: '0.8rem'}}>VAN (NPV)</td>
                <td style={{...tdStyle, textAlign: 'right', fontWeight: 'bold', color: van < 0 ? '#b91c1c' : '#15803d', fontSize: '0.8rem'}}>${van.toLocaleString('en-US', {minimumFractionDigits:3, maximumFractionDigits:3})}</td>
                {resultTable.map((_, i) => <td key={i} style={{...tdStyle, backgroundColor: '#ecfdf5'}}></td>)}
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      {/* 4. REPRESENTACIÓN GRÁFICA DEL FLUJO */}
      <div style={{ ...sectionStyle, backgroundColor: '#f8fafc', padding: '2rem' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', flexWrap: 'wrap', gap: '1rem', marginBottom: '2rem' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '1rem' }}>
            <div style={{ backgroundColor: '#4f46e5', color: 'white', width: '48px', height: '48px', display: 'flex', alignItems: 'center', justifyContent: 'center', borderRadius: '12px', fontSize: '1.5rem' }}>📊</div>
            <div>
              <h2 style={{ margin: 0, fontSize: '1.4rem', color: '#0f172a', fontWeight: '800' }}>REPRESENTACIÓN GRÁFICA DEL FLUJO</h2>
              <p style={{ margin: 0, color: '#64748b', fontSize: '0.85rem', fontWeight: 'bold', letterSpacing: '0.05em' }}>COMPARATIVA MENSUAL VS. ACUMULADO</p>
            </div>
          </div>
          <div style={{ display: 'flex', gap: '1rem' }}>
            <div style={{ backgroundColor: '#0f172a', borderRadius: '12px', padding: '1rem 1.5rem', textAlign: 'center', minWidth: '150px', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)', border: tirValue > tRate ? '2px solid #10b981' : '2px solid #ef4444' }}>
              <div style={{ color: '#64748b', fontSize: '0.65rem', fontWeight: 'bold', letterSpacing: '0.1em', marginBottom: '0.5rem' }}>TIR PROYECTADA</div>
              <div style={{ color: tirValue > tRate ? '#10b981' : tirValue !== null ? '#ef4444' : '#3b82f6', fontSize: '1.5rem', fontWeight: '800' }}>{tirValue !== null ? tirValue.toFixed(2) + '%' : '-'}</div>
              <div style={{ fontSize: '0.6rem', color: tirValue > tRate ? '#10b981' : '#ef4444', fontWeight: 'bold', marginTop: '4px' }}>{tirValue > tRate ? 'EXCELENTE' : tirValue !== null ? 'RIESGOSO' : ''}</div>
            </div>
            <div style={{ backgroundColor: '#0f172a', borderRadius: '12px', padding: '1rem 1.5rem', textAlign: 'center', minWidth: '180px', boxShadow: '0 10px 15px -3px rgba(0, 0, 0, 0.1)', border: van < 0 ? '2px solid #ef4444' : '2px solid #10b981' }}>
              <div style={{ color: '#64748b', fontSize: '0.65rem', fontWeight: 'bold', letterSpacing: '0.1em', marginBottom: '0.5rem' }}>VAN (NPV) @ {tRate}%</div>
              <div style={{ color: van < 0 ? '#ef4444' : '#10b981', fontSize: '1.5rem', fontWeight: '800' }}>$ {van.toLocaleString('en-US', {minimumFractionDigits:0, maximumFractionDigits:0})}</div>
              <div style={{ fontSize: '0.6rem', color: van < 0 ? '#ef4444' : '#10b981', fontWeight: 'bold', marginTop: '4px' }}>{van < 0 ? 'PROYECTO DEFICITARIO' : 'PROYECTO RENTABLE'}</div>
            </div>
          </div>
        </div>

        <div style={{ backgroundColor: '#fff', borderRadius: '12px', padding: '1.5rem', border: '1px solid #e2e8f0', marginBottom: '2rem' }}>
          <div style={{ height: '400px' }}>
            <Bar 
              data={{
                labels: cols.map(c => `${c.monthStr.toLowerCase()}-${c.yearStr.toString().substring(2)}`),
                datasets: [
                  {
                    type: 'line',
                    label: 'EGRESO ACUMULADO',
                    data: resultTable.map(r => r.egresoAcum),
                    borderColor: '#10b981',
                    backgroundColor: '#10b981',
                    borderWidth: 3,
                    tension: 0.1,
                    pointRadius: 4,
                    yAxisID: 'y1'
                  },
                  {
                    type: 'line',
                    label: 'INGRESO ACUMULADO',
                    data: resultTable.map(r => r.ingresoAcum),
                    borderColor: '#a855f7',
                    backgroundColor: '#a855f7',
                    borderWidth: 3,
                    tension: 0.1,
                    pointRadius: 4,
                    yAxisID: 'y1'
                  },
                  {
                    type: 'bar',
                    label: 'EGRESO MENSUAL',
                    data: resultTable.map(r => r.egreso),
                    backgroundColor: '#3b82f6',
                    borderRadius: 4,
                    yAxisID: 'y'
                  },
                  {
                    type: 'bar',
                    label: 'INGRESO MENSUAL',
                    data: resultTable.map(r => r.ingreso),
                    backgroundColor: '#ef4444',
                    borderRadius: 4,
                    yAxisID: 'y'
                  }
                ]
              }} 
              options={{
                responsive: true,
                maintainAspectRatio: false,
                interaction: { mode: 'index', intersect: false },
                plugins: {
                  legend: { position: 'top', labels: { usePointStyle: true, boxWidth: 10, font: { size: 10, weight: 'bold' } } },
                  tooltip: {
                    callbacks: {
                      label: function(context) {
                        let label = context.dataset.label || '';
                        if (label) label += ': ';
                        if (context.parsed.y !== null) label += new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD', minimumFractionDigits: 0 }).format(context.parsed.y);
                        return label;
                      }
                    }
                  }
                },
                scales: {
                  x: { grid: { display: false } },
                  y: {
                    type: 'linear',
                    display: true,
                    position: 'left',
                    title: { display: true, text: 'Monto Mensual (USD)', font: { weight: 'bold' } },
                    ticks: { callback: (val) => new Intl.NumberFormat('en-US', { notation: "compact", compactDisplay: "short" }).format(val) }
                  },
                  y1: {
                    type: 'linear',
                    display: true,
                    position: 'right',
                    grid: { drawOnChartArea: false },
                    title: { display: true, text: 'Monto Acumulado (USD)', font: { weight: 'bold' } },
                    ticks: { callback: (val) => new Intl.NumberFormat('en-US', { notation: "compact", compactDisplay: "short" }).format(val) }
                  }
                }
              }} 
            />
          </div>
        </div>

        {/* Chart Data Table */}
        <div style={{ overflowX: 'auto', backgroundColor: '#fff', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '0.75rem' }}>
            <thead>
              <tr style={{ backgroundColor: '#f8fafc', borderBottom: '2px solid #e2e8f0' }}>
                <th style={{ padding: '0.75rem', textAlign: 'left', color: '#475569', minWidth: '150px' }}>INDICADOR</th>
                {cols.map(c => <th key={c.index} style={{ padding: '0.75rem', textAlign: 'right', color: '#475569' }}>{c.monthStr.toLowerCase()}-{c.yearStr.toString().substring(2)}</th>)}
              </tr>
            </thead>
            <tbody>
              <tr style={{ borderBottom: '1px solid #f1f5f9' }}>
                <td style={{ padding: '0.75rem', fontWeight: 'bold', color: '#334155' }}><span style={{display: 'inline-block', width: '4px', height: '12px', backgroundColor: '#3b82f6', marginRight: '6px', borderRadius: '2px'}}></span>EGRESO MENSUAL</td>
                {resultTable.map((r, i) => <td key={i} style={{ padding: '0.75rem', textAlign: 'right', color: '#64748b' }}>{r.egreso > 0 ? '$ ' + r.egreso.toLocaleString('en-US', {maximumFractionDigits:0}) : '-'}</td>)}
              </tr>
              <tr style={{ borderBottom: '1px solid #f1f5f9' }}>
                <td style={{ padding: '0.75rem', fontWeight: 'bold', color: '#334155' }}><span style={{display: 'inline-block', width: '4px', height: '12px', backgroundColor: '#ef4444', marginRight: '6px', borderRadius: '2px'}}></span>INGRESO MENSUAL</td>
                {resultTable.map((r, i) => <td key={i} style={{ padding: '0.75rem', textAlign: 'right', color: '#64748b' }}>{r.ingreso > 0 ? '$ ' + r.ingreso.toLocaleString('en-US', {maximumFractionDigits:0}) : '-'}</td>)}
              </tr>
              <tr style={{ borderBottom: '1px solid #f1f5f9' }}>
                <td style={{ padding: '0.75rem', fontWeight: 'bold', color: '#334155' }}><span style={{display: 'inline-block', width: '4px', height: '12px', backgroundColor: '#10b981', marginRight: '6px', borderRadius: '2px'}}></span>EGRESO ACUMULADO</td>
                {resultTable.map((r, i) => <td key={i} style={{ padding: '0.75rem', textAlign: 'right', color: '#64748b' }}>{r.egresoAcum > 0 ? '$ ' + r.egresoAcum.toLocaleString('en-US', {maximumFractionDigits:0}) : '-'}</td>)}
              </tr>
              <tr>
                <td style={{ padding: '0.75rem', fontWeight: 'bold', color: '#334155' }}><span style={{display: 'inline-block', width: '4px', height: '12px', backgroundColor: '#a855f7', marginRight: '6px', borderRadius: '2px'}}></span>INGRESO ACUMULADO</td>
                {resultTable.map((r, i) => <td key={i} style={{ padding: '0.75rem', textAlign: 'right', color: '#64748b' }}>{r.ingresoAcum > 0 ? '$ ' + r.ingresoAcum.toLocaleString('en-US', {maximumFractionDigits:0}) : '-'}</td>)}
              </tr>
            </tbody>
          </table>
        </div>
      </div>
        </>
      )}
    </div>
  );
};

const ETAPAS_MATRIZ = [
  "REMUNERACIONES (SALARIOS Y JORNALES)",
  "EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)",
  "EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)",
  "SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)",
  "TRANSPORTE",
  "COMBUSTIBLES Y LUBRICANTES",
  "MATERIALES",
  "VARIOS"
];

const ManualBudgetFormModal = ({ onClose, onSave }) => {
  const [fecha, setFecha] = useState('');
  const [valores, setValores] = useState(
    ETAPAS_MATRIZ.reduce((acc, curr) => ({ ...acc, [curr]: '' }), {})
  );

  const handleSave = () => {
    if (!fecha) {
      alert("Por favor, selecciona una fecha.");
      return;
    }

    const nuevosRegistros = [];
    Object.entries(valores).forEach(([etapa, monto]) => {
      const val = parseFloat(monto);
      if (!isNaN(val) && val > 0) {
        nuevosRegistros.push({
          Partida: etapa,
          Monto: val,
          Fecha: fecha,
          Categoría: 'Manual Matriz'
        });
      }
    });

    if (nuevosRegistros.length === 0) {
      alert("Debes ingresar al menos un valor mayor a 0.");
      return;
    }

    onSave(nuevosRegistros);
  };

  return (
    <div style={{ position: 'fixed', top: 0, left: 0, width: '100%', height: '100%', backgroundColor: 'rgba(0,0,0,0.5)', zIndex: 3000, display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(4px)' }}>
      <div className="card fade-in" style={{ width: '90%', maxWidth: '650px', padding: '2.5rem', maxHeight: '90vh', overflowY: 'auto' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: '1rem', marginBottom: '2rem' }}>
          <div style={{ padding: '1rem', backgroundColor: '#f5f3ff', borderRadius: '12px', color: '#8b5cf6', fontSize: '1.5rem' }}>🧮</div>
          <div>
            <h2 style={{ margin: 0, color: '#4c1d95', fontSize: '1.5rem' }}>Ingreso Manual (Matriz de Presupuesto)</h2>
            <p style={{ margin: 0, color: 'var(--text-muted)', fontSize: '0.9rem' }}>Ingresa los montos correspondientes a cada etapa para la fecha seleccionada.</p>
          </div>
        </div>
        
        <div style={{ marginBottom: '2rem', padding: '1.5rem', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px solid var(--border-color)' }}>
          <label style={{ display: 'block', fontWeight: 'bold', marginBottom: '0.5rem', color: 'var(--text-dark)', fontSize: '0.95rem' }}>📅 Fecha de Aplicación</label>
          <input type="date" className="modern-input" style={{ maxWidth: '200px' }} value={fecha} onChange={e => setFecha(e.target.value)} />
        </div>

        <h3 style={{ fontSize: '1.1rem', marginBottom: '1.5rem', borderBottom: '2px solid #f1f5f9', paddingBottom: '0.8rem', color: '#334155' }}>Valores por Etapa Operativa</h3>
        <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
          {ETAPAS_MATRIZ.map((etapa, idx) => (
            <div key={etapa} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: '1rem', padding: '0.8rem', backgroundColor: idx % 2 === 0 ? '#fff' : '#f8fafc', borderRadius: '8px' }}>
              <label style={{ flex: 1, fontSize: '0.85rem', color: 'var(--text-dark)', fontWeight: '500' }}>{etapa}</label>
              <div style={{ position: 'relative', width: '180px' }}>
                <span style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-muted)', fontWeight: 'bold' }}>$</span>
                <input 
                  type="number" 
                  className="modern-input" 
                  style={{ paddingLeft: '28px', marginBottom: 0, textAlign: 'right' }} 
                  placeholder="0.00"
                  value={valores[etapa]} 
                  onChange={e => setValores({...valores, [etapa]: e.target.value})} 
                />
              </div>
            </div>
          ))}
        </div>

        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '1rem', marginTop: '2.5rem', paddingTop: '1.5rem', borderTop: '1px solid var(--border-color)' }}>
          <button className="btn btn-slate" onClick={onClose} style={{ padding: '0.8rem 1.5rem' }}>Cancelar</button>
          <button className="btn btn-purple" onClick={handleSave} style={{ padding: '0.8rem 1.5rem', fontWeight: 'bold' }}>💾 Guardar Matriz</button>
        </div>
      </div>
    </div>
  );
};

const Presupuesto = ({ proyectosData = [] }) => {
  const [selectedProjectId, setSelectedProjectId] = useState('');
  const [selectedClientFilter, setSelectedClientFilter] = useState('');
  const [selectedEtapa, setSelectedEtapa] = useState('');
  const [costosPorEtapa, setCostosPorEtapa] = useState({});
  const [rawData, setRawData] = useState([]);

  useEffect(() => {
    if (!selectedProjectId) {
      setCostosPorEtapa({});
      setRawData([]);
      return;
    }

    if (selectedProjectId === 'CONSOLIDADO') {
      const fetchAll = async () => {
        try {
          const snapshot = await getDocs(collection(db, "presupuesto_data"));
          let totales = {};
          let allData = [];
          OFFICIAL_COST_LABELS.forEach(l => totales[l] = 0);
          
          snapshot.forEach(docSnap => {
            const items = docSnap.data().items || [];
            const pId = docSnap.id;
            const proj = proyectosData.find(p => p['Código Proyecto'] === pId);
            const cliente = proj ? (proj.Cliente || proj['Cliente'] || 'Desconocido') : 'Desconocido';
            
            if (selectedClientFilter && selectedClientFilter !== 'Todos' && cliente !== selectedClientFilter) {
               return; // Skip this project since it doesn't match the client filter
            }
            
            allData.push({ pId, cliente, items });

            items.forEach(m => {
              if (OFFICIAL_COST_LABELS.includes(m.Partida)) {
                totales[m.Partida] += parseFloat(String(m.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0;
              }
            });
          });
          setCostosPorEtapa(totales);
          setRawData(allData);
        } catch (e) {
          console.error(e);
        }
      };
      fetchAll();
    } else {
      const unsub = onSnapshot(doc(db, "presupuesto_data", selectedProjectId), (snapshot) => {
        if (snapshot.exists()) {
          const items = snapshot.data().items || [];
          let totales = {};
          OFFICIAL_COST_LABELS.forEach(l => totales[l] = 0);
          
          const proj = proyectosData.find(p => p['Código Proyecto'] === selectedProjectId);
          const cliente = proj ? (proj.Cliente || proj['Cliente'] || 'Desconocido') : 'Desconocido';

          items.forEach(m => {
            if (OFFICIAL_COST_LABELS.includes(m.Partida)) {
              totales[m.Partida] += parseFloat(String(m.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0;
            }
          });
          setCostosPorEtapa(totales);
          setRawData([{ pId: selectedProjectId, cliente, items }]);
        } else {
          setCostosPorEtapa({});
          setRawData([]);
        }
      });
      return () => unsub();
    }
  }, [selectedProjectId, selectedClientFilter, proyectosData]);

  const allClientsList = Array.from(new Set(proyectosData.map(p => p['Cliente'] || p['Cliente'] || 'Desconocido'))).filter(c => c && c !== 'Desconocido').sort();

  const costoBase = selectedEtapa ? (costosPorEtapa[selectedEtapa] || 0) : 0;
  const costoTotalBase = Object.values(costosPorEtapa).reduce((sum, val) => sum + val, 0);

  // --- NUEVA LÓGICA: Distribución por clientes ---
  const clientTotals = {};
  let numProyectos = 0;
  let clientSet = new Set();

  rawData.forEach(d => {
     let sum = 0;
     d.items.forEach(m => {
       if (OFFICIAL_COST_LABELS.includes(m.Partida)) {
         if (!selectedEtapa || m.Partida === selectedEtapa) {
            sum += parseFloat(String(m.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0;
         }
       }
     });
     if (sum > 0) {
        clientTotals[d.cliente] = (clientTotals[d.cliente] || 0) + sum;
        numProyectos++;
        clientSet.add(d.cliente);
     }
  });
  const numClientes = clientSet.size;

  const clientLabels = Object.keys(clientTotals).sort((a,b) => clientTotals[b] - clientTotals[a]);
  const totalClientBase = clientLabels.reduce((sum, l) => sum + clientTotals[l], 0);

  const clientChartData = {
    labels: clientLabels,
    datasets: [{
      data: clientLabels.map(l => clientTotals[l]),
      backgroundColor: [
        '#1e3a8a', '#1e40af', '#1d4ed8', '#2563eb', '#3b82f6', '#60a5fa', '#93c5fd', '#bfdbfe', '#0f172a', '#334155', '#475569', '#64748b'
      ],
      borderWidth: 0,
      hoverOffset: 10
    }]
  };
  // -----------------------------------------------

  const selectedProjectObj = proyectosData.find(p => p['Código Proyecto'] === selectedProjectId) || null;

  const chartData = {
    labels: OFFICIAL_COST_LABELS.filter(l => (costosPorEtapa[l] || 0) > 0),
    datasets: [{
      data: OFFICIAL_COST_LABELS.filter(l => (costosPorEtapa[l] || 0) > 0).map(l => costosPorEtapa[l]),
      backgroundColor: [
        '#0f172a', '#1e3a8a', '#1e40af', '#1d4ed8', '#2563eb', '#3b82f6', '#60a5fa', '#93c5fd', '#bfdbfe', '#e2e8f0'
      ],
      borderWidth: 0,
      hoverOffset: 10
    }]
  };

  const filtroCostosJSX = selectedProjectId ? (
    <div className="card" style={{ borderLeft: '4px solid #8b5cf6', margin: selectedProjectObj ? 0 : undefined }}>
      <h2 style={{ marginBottom: '1.5rem', color: 'var(--text-dark)', fontSize: '1.2rem' }}>💳 Filtro: Control de Costos Presupuestados</h2>
      <div style={{ display: 'grid', gridTemplateColumns: chartData.labels.length > 0 ? '1.2fr 1fr 1.5fr' : '1fr', gap: '2rem', alignItems: 'center' }}>
        
        {/* Lado izquierdo: Filtros */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem' }}>
          <div className="form-group">
            <label style={{ fontWeight: 'bold' }}>Etapa de Costo</label>
            <select
              className="input-field"
              value={selectedEtapa}
              onChange={(e) => setSelectedEtapa(e.target.value)}
              style={{ marginTop: '0.5rem' }}
            >
              <option value="">-- Selecciona la Etapa --</option>
              {OFFICIAL_COST_LABELS.map(etapa => (
                <option key={etapa} value={etapa}>{etapa}</option>
              ))}
            </select>
          </div>
          <div className="form-group">
            <label style={{ fontWeight: 'bold' }}>
              Columna Base ($) {selectedEtapa ? '' : <span style={{ color: '#10b981' }}>- SUMA TOTAL</span>}
            </label>
            <div style={{ position: 'relative', marginTop: '0.5rem' }}>
              <span style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: '#64748b', fontWeight: 'bold' }}>$</span>
              <input 
                type="text" 
                className="input-field" 
                value={(selectedEtapa ? costoBase : costoTotalBase).toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2})} 
                readOnly 
                style={{ backgroundColor: selectedEtapa ? '#f8fafc' : '#ecfdf5', fontWeight: 'bold', paddingLeft: '30px', color: selectedEtapa ? '#0f172a' : '#065f46', border: selectedEtapa ? '1px solid #cbd5e1' : '1px solid #10b981' }} 
              />
            </div>
          </div>
        </div>

        {/* Lado central: Gráfico Pastel */}
        {chartData.labels.length > 0 && (
          <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center' }}>
            <div style={{ width: '100%', maxWidth: '240px', height: '240px', position: 'relative' }}>
              <Doughnut 
                data={chartData}
                options={{
                  responsive: true,
                  maintainAspectRatio: false,
                  cutout: '65%',
                  plugins: {
                    legend: { display: false },
                    tooltip: {
                      callbacks: {
                        label: (context) => {
                          const value = context.raw || 0;
                          const percentage = ((value / costoTotalBase) * 100).toFixed(1);
                          return ` $${value.toLocaleString('en-US', {minimumFractionDigits:2})} (${percentage}%)`;
                        }
                      }
                    }
                  }
                }}
              />
              <div style={{ position: 'absolute', top: '50%', left: '50%', transform: 'translate(-50%, -50%)', textAlign: 'center' }}>
                <span style={{ display: 'block', fontSize: '0.75rem', color: '#64748b', fontWeight: 'bold' }}>TOTAL</span>
                <span style={{ display: 'block', fontSize: '1rem', color: '#0f172a', fontWeight: 'bold' }}>${(costoTotalBase / 1000).toFixed(0)}k</span>
              </div>
            </div>
            <p style={{ textAlign: 'center', fontSize: '0.8rem', color: '#64748b', marginTop: '1rem', fontWeight: 'bold' }}>Distribución de Bases ($)</p>
          </div>
        )}

        {/* Lado derecho: Leyenda Detallada */}
        {chartData.labels.length > 0 && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: '0.5rem', maxHeight: '280px', overflowY: 'auto', paddingRight: '10px' }}>
            {chartData.labels.map((label, i) => {
              const baseValue = chartData.datasets[0].data[i];
              const color = chartData.datasets[0].backgroundColor[i % chartData.datasets[0].backgroundColor.length];
              const isSelected = selectedEtapa === label;
              return (
                <div key={label} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '0.6rem 0.8rem', backgroundColor: isSelected ? '#f1f5f9' : '#fff', borderRadius: '6px', border: isSelected ? `1px solid ${color}` : '1px solid #e2e8f0', cursor: 'pointer', transition: 'all 0.2s ease' }} onClick={() => setSelectedEtapa(label)}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem', overflow: 'hidden' }}>
                    <div style={{ minWidth: '12px', height: '12px', borderRadius: '50%', backgroundColor: color }}></div>
                    <span style={{ fontSize: '0.75rem', color: '#334155', fontWeight: isSelected ? 'bold' : 'normal', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }} title={label}>
                      {label}
                    </span>
                  </div>
                  <span style={{ fontSize: '0.8rem', fontWeight: 'bold', color: '#0f172a', marginLeft: '1rem' }}>
                    ${baseValue.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2})}
                  </span>
                </div>
              );
            })}
          </div>
        )}

      </div>
    </div>
  ) : null;

  const clientDistributionJSX = (selectedProjectId && clientLabels.length > 0) ? (
    <div className="card" style={{ borderLeft: '4px solid #10b981', marginTop: '1.5rem', marginBottom: '1.5rem' }}>
      <h2 style={{ marginBottom: '1.5rem', color: 'var(--text-dark)', fontSize: '1.2rem' }}>
        📈 Distribución por Clientes {selectedEtapa ? `(${selectedEtapa})` : '(Todas las Etapas)'}
      </h2>
      
      {/* Stats row */}
      <div style={{ display: 'flex', gap: '2rem', marginBottom: '2rem' }}>
        <div style={{ backgroundColor: '#f8fafc', padding: '1rem 1.5rem', borderRadius: '8px', border: '1px solid #e2e8f0', flex: 1, display: 'flex', alignItems: 'center', gap: '1rem' }}>
          <div style={{ fontSize: '2rem' }}>🏢</div>
          <div>
            <div style={{ fontSize: '0.8rem', color: '#64748b', fontWeight: 'bold' }}>PROYECTOS INVOLUCRADOS</div>
            <div style={{ fontSize: '1.5rem', color: '#0f172a', fontWeight: 'bold' }}>{numProyectos}</div>
          </div>
        </div>
        <div style={{ backgroundColor: '#f8fafc', padding: '1rem 1.5rem', borderRadius: '8px', border: '1px solid #e2e8f0', flex: 1, display: 'flex', alignItems: 'center', gap: '1rem' }}>
          <div style={{ fontSize: '2rem' }}>🤝</div>
          <div>
            <div style={{ fontSize: '0.8rem', color: '#64748b', fontWeight: 'bold' }}>CLIENTES ACTIVOS</div>
            <div style={{ fontSize: '1.5rem', color: '#0f172a', fontWeight: 'bold' }}>{numClientes}</div>
          </div>
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1.5fr', gap: '2rem', alignItems: 'center' }}>
        
        {/* Lado izquierdo: Gráfico Pastel de Clientes */}
        <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center' }}>
          <div style={{ width: '100%', maxWidth: '240px', height: '240px', position: 'relative' }}>
            <Doughnut 
              data={clientChartData}
              options={{
                responsive: true,
                maintainAspectRatio: false,
                cutout: '65%',
                plugins: {
                  legend: { display: false },
                  tooltip: {
                    callbacks: {
                      label: (context) => {
                        const value = context.raw || 0;
                        const percentage = ((value / totalClientBase) * 100).toFixed(1);
                        return ` $${value.toLocaleString('en-US', {minimumFractionDigits:2})} (${percentage}%)`;
                      }
                    }
                  }
                }
              }}
            />
            <div style={{ position: 'absolute', top: '50%', left: '50%', transform: 'translate(-50%, -50%)', textAlign: 'center' }}>
              <span style={{ display: 'block', fontSize: '0.75rem', color: '#64748b', fontWeight: 'bold' }}>TOTAL</span>
              <span style={{ display: 'block', fontSize: '1rem', color: '#0f172a', fontWeight: 'bold' }}>${(totalClientBase / 1000).toFixed(0)}k</span>
            </div>
          </div>
          <p style={{ textAlign: 'center', fontSize: '0.8rem', color: '#64748b', marginTop: '1rem', fontWeight: 'bold' }}>Valores por Cliente ($)</p>
        </div>

        {/* Lado derecho: Leyenda de Clientes */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '0.5rem', maxHeight: '280px', overflowY: 'auto', paddingRight: '10px' }}>
          {clientLabels.map((label, i) => {
            const val = clientTotals[label];
            const color = clientChartData.datasets[0].backgroundColor[i % clientChartData.datasets[0].backgroundColor.length];
            return (
              <div key={label} style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '0.6rem 0.8rem', backgroundColor: '#fff', borderRadius: '6px', border: `1px solid #e2e8f0` }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem', overflow: 'hidden' }}>
                  <div style={{ minWidth: '12px', height: '12px', borderRadius: '50%', backgroundColor: color }}></div>
                  <span style={{ fontSize: '0.8rem', color: '#334155', fontWeight: 'bold', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }} title={label}>
                    {label}
                  </span>
                </div>
                <span style={{ fontSize: '0.85rem', fontWeight: 'bold', color: '#0f172a', marginLeft: '1rem' }}>
                  ${val.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2})}
                </span>
              </div>
            );
          })}
        </div>

      </div>
    </div>
  ) : null;

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem' }}>
      <div className="card">
        <h2 style={{ marginBottom: '1rem', color: 'var(--text-dark)', fontSize: '1.2rem' }}>📊 Filtro Principal de Presupuestos</h2>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(250px, 1fr))', gap: '2rem' }}>
          <div className="form-group">
            <label style={{ fontWeight: 'bold' }}>Filtrar por Proyecto</label>
            <input 
              list="proyectos-list"
              className="input-field"
              placeholder="Escribe o selecciona el ID del Proyecto..."
              value={selectedProjectId}
              onChange={(e) => {
                setSelectedProjectId(e.target.value);
                setSelectedEtapa(''); // Reset stage on project change
                if (e.target.value !== 'CONSOLIDADO') {
                  setSelectedClientFilter(''); // Reset client filter if a specific project is selected
                }
              }}
              style={{ marginTop: '0.5rem' }}
            />
            <datalist id="proyectos-list">
              <option value="CONSOLIDADO">🏢 CONSOLIDADO / GENERAL</option>
              {proyectosData
                .filter(p => !selectedClientFilter || selectedClientFilter === 'Todos' || (p['Cliente'] || p['Cliente'] || 'Desconocido') === selectedClientFilter)
                .map((p, i) => (
                <option key={i} value={p['Código Proyecto']}>{p['Nombre Proyecto']}</option>
              ))}
            </datalist>
          </div>

          <div className="form-group">
            <label style={{ fontWeight: 'bold' }}>Filtrar por Cliente (Aplica al Consolidado)</label>
            <select
              className="input-field"
              value={selectedClientFilter}
              onChange={(e) => {
                setSelectedClientFilter(e.target.value);
                setSelectedEtapa('');
                if (e.target.value && selectedProjectId !== 'CONSOLIDADO') {
                  setSelectedProjectId('CONSOLIDADO'); // Automatically switch to consolidado when filtering by client
                }
              }}
              style={{ marginTop: '0.5rem' }}
            >
              <option value="">-- Todos los Clientes --</option>
              {allClientsList.map((c, i) => (
                <option key={i} value={c}>{c}</option>
              ))}
            </select>
          </div>
        </div>
      </div>

      {selectedProjectObj && (
        <PresupuestoDetalle project={selectedProjectObj} selectedEtapa={selectedEtapa} hideExtraDetails={true}>
          {filtroCostosJSX}
          {clientDistributionJSX}
        </PresupuestoDetalle>
      )}
      
      {selectedProjectId === 'CONSOLIDADO' && (
        <>
          {filtroCostosJSX}
          {clientDistributionJSX}
          <div className="card" style={{ textAlign: 'center', padding: '3rem 1rem', backgroundColor: '#f8fafc' }}>
             <h3 style={{ color: '#334155' }}>🏢 Modo Consolidado General Activo</h3>
             <p style={{ color: '#64748b', fontSize: '0.95rem', marginTop: '0.5rem' }}>El filtro superior muestra la sumatoria global de la Etapa de Costo seleccionada a través de todos los proyectos.</p>
          </div>
        </>
      )}
    </div>
  );
};

const CalendarBoard = ({ selectedDate, onSelectDate, planillasData = [] }) => {
  const [currentDate, setCurrentDate] = useState(selectedDate || new Date());

  const year = currentDate.getFullYear();
  const month = currentDate.getMonth();

  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const firstDayOfMonth = new Date(year, month, 1).getDay(); // 0 is Sunday, 1 is Monday

  const handlePrevMonth = () => setCurrentDate(new Date(year, month - 1, 1));
  const handleNextMonth = () => setCurrentDate(new Date(year, month + 1, 1));

  // Simulación dinámica de días donde ya se cargó información y cálculo de montos
  const dayStats = planillasData.reduce((acc, p) => {
    const dateStr = p['Emisión'] || p['EMISIÓN'] || p['F. Inicio'] || p['F. INICIO'] || p['FECHA'] || p['Fecha'];
    if (!dateStr) return acc;
    let d;
    if (typeof dateStr === 'string') {
      const parts = dateStr.split(/[-/]/);
      if (parts.length === 3) {
        if (parts[0].length === 4) d = new Date(parts[0], parts[1]-1, parts[2]);
        else d = new Date(parts[2], parts[1]-1, parts[0]);
      } else {
        d = new Date(dateStr);
      }
    } else if (typeof dateStr === 'number') {
       d = new Date(Math.round((dateStr - 25569) * 86400 * 1000));
    } else {
       d = new Date(dateStr);
    }

    if (d && !isNaN(d.getTime())) {
      if (d.getFullYear() === year && d.getMonth() === month) {
        const day = d.getDate();
        const montoStr = String(p['Monto'] || p['Monto Planilla'] || p['Total Factura'] || '0');
        const monto = parseFloat(montoStr.replace(/[^0-9.-]+/g,"")) || 0;
        if (!acc[day]) acc[day] = 0;
        acc[day] += monto;
      }
    }
    return acc;
  }, {});

  const loadedDays = Object.keys(dayStats).map(Number);

  const daysArray = [];
  for (let i = 0; i < firstDayOfMonth; i++) daysArray.push(null);
  for (let i = 1; i <= daysInMonth; i++) daysArray.push(i);

  const months = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

  return (
    <div style={{ width: '100%', maxWidth: '450px' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1rem', backgroundColor: '#ffffff', padding: '0.8rem', borderRadius: '8px', border: '1px solid var(--border-color)' }}>
        <button onClick={handlePrevMonth} className="btn btn-slate" style={{padding: '0.4rem 0.8rem'}}>⬅️</button>
        <div style={{ display: 'flex', gap: '0.8rem', alignItems: 'center' }}>
          <select value={month} onChange={(e) => setCurrentDate(new Date(year, parseInt(e.target.value), 1))} style={{ padding: '0.4rem', borderRadius: '6px', border: '1px solid var(--border-color)', fontSize: '0.9rem', outline: 'none' }}>
            {months.map((m, i) => <option key={m} value={i}>{m}</option>)}
          </select>
          <input type="number" value={year} onChange={(e) => setCurrentDate(new Date(parseInt(e.target.value), month, 1))} style={{ padding: '0.4rem', borderRadius: '6px', border: '1px solid var(--border-color)', fontSize: '0.9rem', width: '70px', outline: 'none', textAlign: 'center' }} />
        </div>
        <button onClick={handleNextMonth} className="btn btn-slate" style={{padding: '0.4rem 0.8rem'}}>➡️</button>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(7, 1fr)', gap: '0.3rem' }}>
        {['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'].map(d => (
          <div key={d} style={{ textAlign: 'center', fontWeight: 'bold', fontSize: '0.85rem', color: 'var(--text-muted)', padding: '0.3rem 0' }}>{d}</div>
        ))}
        {daysArray.map((day, idx) => {
          if (!day) return <div key={idx} style={{ padding: '1rem', backgroundColor: 'transparent' }} />;

          const isLoaded = loadedDays.includes(day);
          const dateOfThisCell = new Date(year, month, day);

          const isSelected = selectedDate && selectedDate.getDate() === day && selectedDate.getMonth() === month && selectedDate.getFullYear() === year;

          return (
            <div key={idx}
            onClick={() => onSelectDate && onSelectDate(dateOfThisCell)}
            style={{
              padding: '0.5rem',
              textAlign: 'center',
              backgroundColor: isSelected ? 'rgba(181, 101, 167, 0.15)' : (isLoaded ? 'rgba(46, 184, 114, 0.15)' : '#ffffff'),
              border: `1.5px solid ${isSelected ? 'var(--btn-purple)' : (isLoaded ? 'var(--accent-green)' : 'var(--border-color)')}`,
              borderRadius: '6px',
              cursor: 'pointer',
              display: 'flex',
              flexDirection: 'column',
              alignItems: 'center',
              gap: '0.2rem',
              transition: 'transform 0.2s',
              minHeight: '60px',
              justifyContent: 'center'
            }}
            onMouseOver={e => e.currentTarget.style.transform = 'scale(1.05)'}
            onMouseOut={e => e.currentTarget.style.transform = 'scale(1)'}
            >
              <span style={{ fontSize: '1rem', fontWeight: 'bold', color: isSelected ? 'var(--btn-purple)' : (isLoaded ? 'var(--accent-green)' : 'var(--text-dark)') }}>{day}</span>
              {isLoaded ? (
                <span style={{ fontSize: '0.6rem', color: 'var(--accent-green)', fontWeight: '600' }}>
                  ${dayStats[day].toLocaleString()}
                </span>
              ) : (
                <span style={{ fontSize: '0.6rem', color: 'var(--text-muted)' }}>-</span>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
};

const TimelineChart = ({ dataList = [], valueKey = 'Monto Planilla', dateKey = 'F. Inicio', labelPrefix = 'Monto' }) => {

  if (!dataList || dataList.length === 0) {
    return (
      <div className="card" style={{ height: '300px', display: 'flex', alignItems: 'center', justifyContent: 'center', backgroundColor: '#f9fafb', border: '1px dashed var(--border-color)', flex: 2 }}>
        <p style={{ color: 'var(--text-muted)', fontSize: '0.9rem' }}>📊 No hay datos para visualizar en la gráfica</p>
      </div>
    );
  }

  // Agrupar por mes
  const monthsMap = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
  const monthlyTotals = dataList.reduce((acc, d) => {
    const rawDate = d[dateKey] || d[dateKey.toUpperCase()] || d['Fecha'] || d['FECHA'] || d['Emisión'] || d['EMISIÓN'];
    if (!rawDate) return acc;

    let dObj;
    if (typeof rawDate === 'number') {
      dObj = new Date(Math.round((rawDate - 25569) * 86400 * 1000));
    } else {
      dObj = new Date(rawDate);
    }

    if (dObj && !isNaN(dObj.getTime())) {
      const monthIdx = dObj.getMonth();
      const year = dObj.getFullYear();
      const key = `${monthsMap[monthIdx]} ${year}`;
      const montoStr = String(d[valueKey] || d[valueKey.toUpperCase()] || '0');
      const monto = parseFloat(montoStr.replace(/[^0-9.-]+/g,"")) || 0;

      if (!acc[key]) acc[key] = 0;
      acc[key] += monto;
    }
    return acc;
  }, {});

  // Ordenar cronológicamente
  const sortedKeys = Object.keys(monthlyTotals).sort((a, b) => {
    const [monthA, yearA] = a.split(' ');
    const [monthB, yearB] = b.split(' ');
    if (yearA !== yearB) return parseInt(yearA) - parseInt(yearB);
    return monthsMap.indexOf(monthA) - monthsMap.indexOf(monthB);
  });

  const labels = sortedKeys;
  const values = sortedKeys.map(key => monthlyTotals[key]);

  const data = {
    labels: labels,
    datasets: [
      {
        label: `${labelPrefix} ($)`,
        data: values,
        backgroundColor: 'rgba(46, 184, 114, 0.7)',
        borderColor: '#2eb872',
        borderWidth: 1,
        borderRadius: 4,
      },
    ],
  };

  const options = {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { display: false },
      tooltip: {
        callbacks: {
          label: (context) => `$${context.raw.toLocaleString()}`
        }
      }
    },
    scales: {
      y: { beginAtZero: true, grid: { color: 'rgba(0,0,0,0.05)' } },
      x: { grid: { display: false } }
    }
  };

  return (
    <div className="card" style={{ flex: 2, minWidth: '400px', height: '350px', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center' }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', width: '100%', alignItems: 'center', marginBottom: '1rem' }}>
        <h3 style={{ fontSize: '1rem', color: 'var(--text-dark)', margin: 0 }}>{labelPrefix} Mensual ($)</h3>
      </div>
      <div style={{ width: '100%', height: '220px' }}>
        <Bar data={data} options={options} />
      </div>
      <p style={{ textAlign: 'center', fontSize: '0.8rem', color: 'var(--text-muted)', marginTop: '0.8rem' }}>Distribución por meses.</p>
    </div>
  );
};

const DailySummaryChart = () => {
  const data = {
    labels: ['Cargado', 'Pendiente'],
    datasets: [
      {
        data: [75, 25],
        backgroundColor: ['#2563eb', '#e2e8f0'],
        borderWidth: 0,
      },
    ],
  };

  return (
    <div style={{ display: 'flex', flexDirection: 'column', padding: '1.5rem', backgroundColor: '#ffffff', borderRadius: '8px', minWidth: '220px', flex: 1, border: '1px solid var(--border-color)', alignItems: 'center' }}>
      <h3 style={{ fontSize: '0.95rem', color: 'var(--text-dark)', marginBottom: '1rem', width: '100%', textAlign: 'left' }}>Resumen del Día</h3>
      <div style={{ width: '120px', height: '120px', position: 'relative' }}>
        <Doughnut data={data} options={{ cutout: '75%', plugins: { legend: { display: false } } }} />
        <div style={{ position: 'absolute', top: '50%', left: '50%', transform: 'translate(-50%, -50%)', fontWeight: 'bold', fontSize: '1.2rem', color: 'var(--text-dark)' }}>75%</div>
      </div>
      <p style={{ marginTop: '1rem', fontSize: '0.8rem', color: 'var(--text-muted)' }}>Carga parcial completada.</p>
    </div>
  );
};

const ManualCostosFormModal = ({ onClose, onSave }) => {
  const [formData, setFormData] = useState({
    'Clasificación': '', 'Cuenta contable': '', 'Línea de Negocio': '', 'Centro de Costo': '',
    'Monto': '', 'Área': '', 'Fecha': '', 'Asiento': '', 'Descripción del Asiento Contable': '',
    'Nombre del producto': '', 'Categoría de proyecto': '', 'Documento': '',
    'Fecha de Documento': '', 'Tipo de Registro': '', 'Nombre de la Cuenta Principal': ''
  });

  const fields = [
    { label: 'Clasificación', key: 'Clasificación', type: 'text' },
    { label: 'Cuenta contable', key: 'Cuenta contable', type: 'text' },
    { label: 'Línea de Negocio', key: 'Línea de Negocio', type: 'text' },
    { label: 'Centro de Costo', key: 'Centro de Costo', type: 'text' },
    { label: 'Monto', key: 'Monto', type: 'number' },
    { label: 'Área', key: 'Área', type: 'text' },
    { label: 'Fecha', key: 'Fecha', type: 'date' },
    { label: 'Asiento', key: 'Asiento', type: 'text' },
    { label: 'Descripción del Asiento Contable', key: 'Descripción del Asiento Contable', type: 'text' },
    { label: 'Nombre del producto', key: 'Nombre del producto', type: 'text' },
    { label: 'Categoría de proyecto', key: 'Categoría de proyecto', type: 'text' },
    { label: 'Documento', key: 'Documento', type: 'text' },
    { label: 'Fecha de Documento', key: 'Fecha de Documento', type: 'date' },
    { label: 'Tipo de Registro', key: 'Tipo de Registro', type: 'text' },
    { label: 'Nombre de la Cuenta Principal', key: 'Nombre de la Cuenta Principal', type: 'text' }
  ];

  return (
    <div style={{ position: 'fixed', top: 0, left: 0, width: '100%', height: '100%', backgroundColor: 'rgba(0,0,0,0.5)', zIndex: 3000, display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(4px)' }}>
      <div className="card" style={{ width: '95%', maxWidth: '1000px', padding: '2.5rem', animation: 'slideUp 0.3s ease-out', maxHeight: '90vh', overflowY: 'auto' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '2rem', borderBottom: '2px solid #f1f5f9', paddingBottom: '1rem' }}>
          <h2 style={{ fontSize: '1.6rem', color: '#ef4444', margin: 0, display: 'flex', alignItems: 'center', gap: '0.8rem' }}>
            📉 Carga Manual de Costos
          </h2>
          <button onClick={onClose} style={{ background: '#f1f5f9', border: 'none', width: '40px', height: '40px', borderRadius: '50%', cursor: 'pointer', color: '#64748b', fontSize: '1.2rem' }}>&times;</button>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '1.5rem' }}>
          {fields.map(f => (
            <div key={f.key} className="form-group">
              <label style={{ display: 'block', marginBottom: '0.6rem', fontWeight: '700', color: '#334155', fontSize: '0.85rem', textTransform: 'uppercase', letterSpacing: '0.5px' }}>{f.label}</label>
              <input 
                type={f.type} 
                className="modern-input" 
                value={formData[f.key]} 
                onChange={e => setFormData({...formData, [f.key]: e.target.value})} 
                placeholder={`Ingresar ${f.label.toLowerCase()}...`}
                style={{ border: '1px solid #cbd5e1' }}
              />
            </div>
          ))}
        </div>

        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '1rem', marginTop: '3rem', paddingTop: '1.5rem', borderTop: '2px solid #f1f5f9' }}>
          <button className="btn btn-slate" onClick={onClose} style={{ padding: '0.8rem 2rem' }}>Cancelar</button>
          <button className="btn btn-green" onClick={() => onSave(formData)} style={{ padding: '0.8rem 2.5rem', backgroundColor: '#ef4444' }}>Guardar Registro</button>
        </div>
      </div>
    </div>
  );
};

const ManualFacturaFormModal = ({ onClose, onSave }) => {
  const [formData, setFormData] = useState({
    'Código': '',
    'Número Factura': '',
    'Emisión': '',
    'Vencimiento': '',
    'Monto': '',
    'Estado F.': 'Pendiente',
    'Dias Pago': '',
    'Fecha Pago': ''
  });

  const fields = [
    { label: 'Código', key: 'Código', type: 'text' },
    { label: 'Número Factura', key: 'Número Factura', type: 'text' },
    { label: 'Emisión', key: 'Emisión', type: 'date' },
    { label: 'Vencimiento', key: 'Vencimiento', type: 'date' },
    { label: 'Monto', key: 'Monto', type: 'number' },
    { label: 'Estado F.', key: 'Estado F.', type: 'select', options: ['Pendiente', 'Pagado', 'Vencido', 'Anulado'] },
    { label: 'Dias Pago', key: 'Dias Pago', type: 'number' },
    { label: 'Fecha Pago', key: 'Fecha Pago', type: 'date' }
  ];

  return (
    <div style={{ position: 'fixed', top: 0, left: 0, width: '100%', height: '100%', backgroundColor: 'rgba(0,0,0,0.5)', zIndex: 3000, display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(4px)' }}>
      <div className="card" style={{ width: '90%', maxWidth: '600px', padding: '2rem', animation: 'slideUp 0.3s ease-out' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '2rem' }}>
          <h2 style={{ fontSize: '1.4rem', color: 'var(--text-dark)' }}>🧾 Carga Manual de Factura</h2>
          <button onClick={onClose} style={{ background: 'none', border: 'none', fontSize: '1.5rem', cursor: 'pointer', color: 'var(--text-muted)' }}>&times;</button>
        </div>

        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '1.5rem' }}>
          {fields.map(f => (
            <div key={f.key} className="form-group">
              <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.85rem' }}>{f.label}</label>
              {f.type === 'select' ? (
                <select className="modern-input" value={formData[f.key]} onChange={e => setFormData({...formData, [f.key]: e.target.value})}>
                  {f.options.map(opt => <option key={opt}>{opt}</option>)}
                </select>
              ) : (
                <input type={f.type} className="modern-input" value={formData[f.key]} onChange={e => setFormData({...formData, [f.key]: e.target.value})} placeholder={f.label} />
              )}
            </div>
          ))}
        </div>

        <div style={{ display: 'flex', justifyContent: 'flex-end', gap: '1rem', marginTop: '2.5rem', paddingTop: '1.5rem', borderTop: '1px solid var(--border-color)' }}>
          <button className="btn btn-slate" onClick={onClose}>Cancelar</button>
          <button className="btn btn-green" onClick={() => onSave(formData)}>Guardar Factura</button>
        </div>
      </div>
    </div>
  );
};

const ManualFormModal = ({ onClose, onSave }) => {
  const [formData, setFormData] = useState({
    'Código': '',
    'Número Planilla': '',
    'F. Inicio': '',
    'F. Fin': '',
    'Monto Planilla': '',
    'Estado': 'Pendiente',
    'Observación': '',
    'F. Envio': '',
    'F. Aprobacion': ''
  });

  const handleChange = (e) => {
    const { name, value } = e.target;
    setFormData(prev => ({ ...prev, [name]: value }));
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    onSave(formData);
  };

  return (
    <div style={{
      position: 'fixed', top: 0, left: 0, width: '100%', height: '100%',
      backgroundColor: 'rgba(0,0,0,0.5)', zIndex: 1000,
      display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(4px)'
    }}>
      <div style={{
        backgroundColor: '#fff', borderRadius: '12px', width: '90%', maxWidth: '800px',
        padding: '2rem', boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.25)',
        animation: 'slideUp 0.3s ease-out', maxHeight: '90vh', overflowY: 'auto'
      }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem', borderBottom: '1px solid var(--border-color)', paddingBottom: '1rem' }}>
          <h2 style={{ color: 'var(--text-dark)', margin: 0, fontSize: '1.4rem' }}>✨ Ingreso Manual de Planillaje</h2>
          <button onClick={onClose} style={{ background: 'none', border: 'none', fontSize: '1.5rem', cursor: 'pointer', color: 'var(--text-muted)' }}>✖</button>
        </div>

        <form onSubmit={handleSubmit} style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '1.5rem' }}>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>Código</label>
            <input type="text" name="Código" className="modern-input" placeholder="Ej. PL-001" value={formData['Código']} onChange={handleChange} />
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>Número Planilla</label>
            <input type="text" name="Número Planilla" className="modern-input" placeholder="Ej. 10452" value={formData['Número Planilla']} onChange={handleChange} />
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>F. Inicio</label>
            <input type="date" name="F. Inicio" className="modern-input" value={formData['F. Inicio']} onChange={handleChange} />
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>F. Fin</label>
            <input type="date" name="F. Fin" className="modern-input" value={formData['F. Fin']} onChange={handleChange} />
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>Monto Planilla</label>
            <input type="number" name="Monto Planilla" className="modern-input" placeholder="$0.00" value={formData['Monto Planilla']} onChange={handleChange} />
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>Estado</label>
            <select name="Estado" className="modern-input" value={formData['Estado']} onChange={handleChange}>
              <option value="Pendiente">Pendiente</option>
              <option value="Enviado">Enviado</option>
              <option value="Aprobado">Aprobado</option>
              <option value="Rechazado">Rechazado</option>
            </select>
          </div>
          <div className="form-group" style={{ gridColumn: '1 / -1' }}>
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>Observación</label>
            <textarea name="Observación" className="modern-input" rows="3" placeholder="Detalles adicionales..." value={formData['Observación']} onChange={handleChange}></textarea>
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>F. Envio</label>
            <input type="date" name="F. Envio" className="modern-input" value={formData['F. Envio']} onChange={handleChange} />
          </div>
          <div className="form-group">
            <label style={{ display: 'block', marginBottom: '0.5rem', fontWeight: 'bold', color: 'var(--text-dark)', fontSize: '0.9rem' }}>F. Aprobacion</label>
            <input type="date" name="F. Aprobacion" className="modern-input" value={formData['F. Aprobacion']} onChange={handleChange} />
          </div>
          
          <div style={{ gridColumn: '1 / -1', display: 'flex', justifyContent: 'flex-end', gap: '1rem', marginTop: '2rem', paddingTop: '1rem', borderTop: '1px solid var(--border-color)' }}>
            <button type="button" className="btn btn-slate" onClick={onClose} style={{ padding: '0.6rem 1.2rem', fontSize: '1rem' }}>Cancelar</button>
            <button type="submit" className="btn btn-green" style={{ padding: '0.6rem 1.2rem', fontSize: '1rem' }}>Guardar Planilla</button>
          </div>
        </form>
      </div>
    </div>
  );
};

const CostoFinanciero = ({ project }) => {
  const [activeModule, setActiveModule] = useState(null);
  const [showManualForm, setShowManualForm] = useState(false);
  const [planillasData, setPlanillasData] = useState([]);
  const [facturasData, setFacturasData] = useState([]);
  const [selectedDate, setSelectedDate] = useState(null);

  const projectID = project ? (project['Código Proyecto'] || project['CÓDIGO PROYECTO']) : null;

  useEffect(() => {
    if (!projectID) return;
    
    const unsubPlan = onSnapshot(doc(db, "planillaje_proyectos", projectID), (snapshot) => {
      if (snapshot.exists()) setPlanillasData(snapshot.data().items || []);
    });
    
    const unsubFacts = onSnapshot(doc(db, "facturas_proyectos", projectID), (snapshot) => {
      if (snapshot.exists()) setFacturasData(snapshot.data().items || []);
    });

    return () => { unsubPlan(); unsubFacts(); };
  }, [projectID]);

  if (!project) return <div className="card">Cargando datos del proyecto...</div>;

  const handleFileUpload = async (e, moduleName) => {
    if (!selectedDate) {
      alert("⚠️ Por favor, selecciona una fecha en el calendario antes de cargar la información.");
      e.target.value = null;
      return;
    }
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const data = XLSX.utils.sheet_to_json(ws);

        const expectedCols = moduleName === 'planillaje' ? PLANILLAJE_COLUMNS : INVOICE_COLUMNS;
        if (!validateColumns(data, expectedCols, moduleName.toUpperCase())) return;

        const remappedData = remapKeys(data, expectedCols);
        const collectionName = moduleName === 'planillaje' ? "planillaje_proyectos" : "facturas_proyectos";
        
        // Evitar duplicados basados en un ID único (No. Planilla o Número Factura)
        const currentData = moduleName === 'planillaje' ? planillasData : facturasData;
        const idKey = moduleName === 'planillaje' ? 'Número Planilla' : 'Número Factura';
        
        const filteredNewData = remappedData.filter(newItem => {
          const newID = String(newItem[idKey] || '').trim();
          return !currentData.some(oldItem => String(oldItem[idKey] || '').trim() === newID);
        });

        if (filteredNewData.length === 0) {
          alert('⚠️ Todos los registros ya existen en el sistema. No se agregaron duplicados.');
          return;
        }

        const updatedData = [...currentData, ...filteredNewData];
        await setDoc(doc(db, collectionName, projectID), cleanUndefined({ items: updatedData }));

        alert(`¡Éxito! Se sincronizaron ${filteredNewData.length} registros nuevos en la nube.`);

      } catch (error) {
        alert('Hubo un error procesando el archivo: ' + error.message);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = null;
  };

  const handleClearAll = async (moduleName) => {
    if (!window.confirm(`⚠️ ¿Estás seguro de que deseas eliminar TODOS los registros de ${moduleName.toUpperCase()} para este proyecto? Esta acción no se puede deshacer.`)) return;
    try {
      const collectionName = moduleName === 'planillaje' ? "planillaje_proyectos" : "facturas_proyectos";
      await deleteDoc(doc(db, collectionName, projectID));
      alert(`✅ Registros de ${moduleName} eliminados de la nube.`);
    } catch (e) {
      console.error(e);
      alert('❌ Error al intentar limpiar los datos.');
    }
  };

  if (activeModule === 'planillaje') {
    return (
      <div className="card" style={{ position: 'relative' }}>
        <button className="btn btn-slate" style={{marginBottom: '2rem'}} onClick={() => setActiveModule(null)}>← Volver</button>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem', flexWrap: 'wrap', gap: '1rem' }}>
          <h2>Módulo de Planillaje</h2>
        </div>

        <div style={{ display: 'flex', gap: '2rem', alignItems: 'flex-start', flexWrap: 'wrap' }}>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '0.8rem', padding: '1.5rem', backgroundColor: '#f4f6f8', borderRadius: '8px', minWidth: '220px', flex: 1 }}>
            <h3 style={{ fontSize: '0.95rem', color: 'var(--text-dark)', marginBottom: '0.5rem' }}>Opciones de carga:</h3>
            <button className="btn btn-green" style={{ justifyContent: 'center' }} onClick={() => {
              if (!selectedDate) {
                alert("⚠️ Por favor, selecciona una fecha en el calendario antes de cargar la información.");
                return;
              }
              setShowManualForm(true);
            }}>✍️ CARGA MANUAL</button>
            <label className="btn btn-slate" style={{ justifyContent: 'center', cursor: 'pointer' }}>
              📄 CARGA MASIVA
              <input type="file" style={{ display: 'none' }} accept=".xlsx, .xls, .csv" onChange={(e) => handleFileUpload(e, 'planillaje')} />
            </label>
            <button className="btn btn-yellow" style={{ justifyContent: 'center' }}>✏️ MODIFICAR</button>
            <button className="btn" style={{backgroundColor: '#ef4444', color: 'white', justifyContent: 'center'}} onClick={() => handleClearAll('planillaje')}>🗑️ LIMPIAR TODO</button>
          </div>

          <CalendarBoard selectedDate={selectedDate} onSelectDate={setSelectedDate} planillasData={planillasData} />

          <TimelineChart dataList={planillasData} valueKey="Monto Planilla" dateKey="F. Inicio" labelPrefix="Monto de Planillaje" />
        </div>

        {planillasData.length > 0 && (
          <div style={{ marginTop: '2.5rem' }} className="table-container">
            <h3 style={{ marginBottom: '1rem', color: 'var(--text-dark)', fontSize: '1.2rem' }}>📊 Registros de Planillaje ({planillasData.length})</h3>
            <div style={{ backgroundColor: '#fff', borderRadius: '8px', border: '1px solid var(--border-color)', overflowX: 'auto', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <table style={{ minWidth: '1000px', width: '100%' }}>
                <thead style={{ backgroundColor: '#f4f6f8' }}>
                  <tr>
                    <th>Código</th>
                    <th>No. Planilla</th>
                    <th>F. Inicio</th>
                    <th>F. Fin</th>
                    <th>Monto</th>
                    <th>Estado</th>
                  </tr>
                </thead>
                <tbody>
                  {planillasData.map((row, idx) => (
                    <tr key={idx}>
                      <td>{row['Código'] || row['Codigo'] || row['CODIGO'] || '-'}</td>
                      <td>{row['Número Planilla'] || row['Numero Planilla'] || row['NUMERO PLANILLA'] || '-'}</td>
                      <td>{formatDateValue(row['F. Inicio'])}</td>
                      <td>{formatDateValue(row['F. Fin'])}</td>
                      <td style={{ fontWeight: 'bold' }}>${(parseFloat(String(row['Monto Planilla'] || row['MONTO PLANILLA'] || '0').replace(/[^0-9.-]+/g,"")) || 0).toLocaleString()}</td>
                      <td>
                        <span style={{
                          padding: '4px 8px', borderRadius: '4px', fontSize: '0.8rem', fontWeight: 'bold',
                          backgroundColor: String(row['Estado'] || row['ESTADO']).toLowerCase() === 'aprobado' ? '#dcfce7' : '#fef9c3',
                          color: String(row['Estado'] || row['ESTADO']).toLowerCase() === 'aprobado' ? '#166534' : '#854d0e'
                        }}>
                          {row['Estado'] || row['ESTADO'] || '-'}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {planillasData.length > 10 && <p style={{ textAlign: 'center', marginTop: '1rem', color: 'var(--text-muted)', fontSize: '0.85rem' }}>Mostrando {planillasData.length} registros en total.</p>}
          </div>
        )}

        {showManualForm && <ManualFormModal onClose={() => setShowManualForm(false)} onSave={async (newData) => {
           const updated = [...planillasData, newData];
           await setDoc(doc(db, "planillaje_proyectos", projectID), cleanUndefined({ items: updated }));
           setShowManualForm(false);
           alert('Planilla sincronizada');
        }} />}
      </div>
    );
  }

  if (activeModule === 'facturas') {
    return (
      <div className="card" style={{ position: 'relative' }}>
        <button className="btn btn-slate" style={{marginBottom: '2rem'}} onClick={() => setActiveModule(null)}>← Volver</button>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem', flexWrap: 'wrap', gap: '1rem' }}>
          <h2>Módulo de Facturas</h2>
        </div>

        <div style={{ display: 'flex', gap: '2rem', alignItems: 'flex-start', flexWrap: 'wrap' }}>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '0.8rem', padding: '1.5rem', backgroundColor: '#f4f6f8', borderRadius: '8px', minWidth: '220px', flex: 1 }}>
            <h3 style={{ fontSize: '0.95rem', color: 'var(--text-dark)', marginBottom: '0.5rem' }}>Opciones de carga:</h3>
            <button className="btn btn-green" style={{ justifyContent: 'center' }} onClick={() => {
              if (!selectedDate) {
                alert("⚠️ Por favor, selecciona una fecha en el calendario antes de cargar la información.");
                return;
              }
              setShowManualForm(true);
            }}>✍️ CARGA MANUAL</button>
            <label className="btn btn-slate" style={{ justifyContent: 'center', cursor: 'pointer' }}>
              📄 CARGA MASIVA
              <input type="file" style={{ display: 'none' }} accept=".xlsx, .xls, .csv" onChange={(e) => handleFileUpload(e, 'facturas')} />
            </label>
            <button className="btn btn-yellow" style={{ justifyContent: 'center' }}>✏️ MODIFICAR</button>
            <button className="btn" style={{backgroundColor: '#ef4444', color: 'white', justifyContent: 'center'}} onClick={() => handleClearAll('facturas')}>🗑️ LIMPIAR TODO</button>
          </div>

          <CalendarBoard selectedDate={selectedDate} onSelectDate={setSelectedDate} planillasData={facturasData} />

          <TimelineChart dataList={facturasData} valueKey="Monto" dateKey="Emisión" labelPrefix="Monto Facturado" />
        </div>

        {facturasData.length > 0 && (
          <div style={{ marginTop: '2.5rem' }} className="table-container">
            <h3 style={{ marginBottom: '1rem', color: 'var(--text-dark)', fontSize: '1.2rem' }}>📊 Registros de Facturas ({facturasData.length})</h3>
            <div style={{ backgroundColor: '#fff', borderRadius: '8px', border: '1px solid var(--border-color)', overflowX: 'auto', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
              <table style={{ minWidth: '1200px', width: '100%' }}>
                <thead style={{ backgroundColor: '#f4f6f8' }}>
                  <tr>
                    <th>Código</th>
                    <th>Número Factura</th>
                    <th>Emisión</th>
                    <th>Vencimiento</th>
                    <th>Monto</th>
                    <th>Estado F.</th>
                    <th>Dias Pago</th>
                    <th>Fecha Pago</th>
                  </tr>
                </thead>
                <tbody>
                  {facturasData.map((row, idx) => (
                    <tr key={idx}>
                      <td>{row['Código'] || '-'}</td>
                      <td>{row['Número Factura'] || '-'}</td>
                      <td>{formatDateValue(row['Emisión'])}</td>
                      <td>{formatDateValue(row['Vencimiento'])}</td>
                      <td style={{ fontWeight: 'bold' }}>${(parseFloat(String(row['Monto'] || '0').replace(/[^0-9.-]+/g,"")) || 0).toLocaleString()}</td>
                      <td>
                        <span style={{
                          padding: '4px 8px', borderRadius: '4px', fontSize: '0.8rem', fontWeight: 'bold',
                          backgroundColor: String(row['Estado F.']).toLowerCase() === 'pagado' ? '#dcfce7' : '#fef9c3',
                          color: String(row['Estado F.']).toLowerCase() === 'pagado' ? '#166534' : '#854d0e'
                        }}>
                          {row['Estado F.'] || '-'}
                        </span>
                      </td>
                      <td>{row['Dias Pago'] || '-'}</td>
                      <td>{formatDateValue(row['Fecha Pago'])}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {showManualForm && <ManualFacturaFormModal onClose={() => setShowManualForm(false)} onSave={async (newData) => {
           const updated = [...facturasData, newData];
           await setDoc(doc(db, "facturas_proyectos", projectID), cleanUndefined({ items: updated }));
           setShowManualForm(false);
           alert('Factura sincronizada');
        }} />}
      </div>
    );
  }

  return (
    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '2rem' }}>
      <div className="card" style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', padding: '3rem 2rem' }}>
        <button className="btn btn-slate" style={{ fontSize: '1.2rem', padding: '1rem 2rem', width: '100%', justifyContent: 'center' }} onClick={() => setActiveModule('planillaje')}>📄 PLANILLAJE</button>
        <p style={{ marginTop: '1.5rem', color: 'var(--text-muted)', textAlign: 'center' }}>Gestión y carga de planillas de cobro.</p>
      </div>
      <div className="card" style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', padding: '3rem 2rem' }}>
        <button className="btn btn-purple" style={{ fontSize: '1.2rem', padding: '1rem 2rem', width: '100%', justifyContent: 'center' }} onClick={() => setActiveModule('facturas')}>🧾 FACTURAS</button>
        <p style={{ marginTop: '1.5rem', color: 'var(--text-muted)', textAlign: 'center' }}>Control y registro de facturación.</p>
      </div>
    </div>
  );
};

const CostosDetalle = ({ projectID }) => {
  const [costosData, setCostosData] = useState([]);
  const [showManualForm, setShowManualForm] = useState(false);
  const [selectedDate, setSelectedDate] = useState(null); // Empezar sin fecha seleccionada
  const [filterClasificacion, setFilterClasificacion] = useState('');
  const [filterCuenta, setFilterCuenta] = useState('');
  const [filterLinea, setFilterLinea] = useState('');
  const [filterCentro, setFilterCentro] = useState('');
  const [filterMes, setFilterMes] = useState('');
  const [filterAnio, setFilterAnio] = useState('');

  useEffect(() => {
    if (!projectID) return;
    const costsCol = collection(db, "costos_proyectos", projectID, "items");
    const unsub = onSnapshot(costsCol, (snapshot) => {
      let allItems = [];
      snapshot.docs.forEach(d => {
        const data = d.data();
        if (data && data.items) allItems = allItems.concat(data.items);
      });
      setCostosData(allItems);
    });
    return () => unsub();
  }, [projectID]);

  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (evt) => {
      const bstr = evt.target.result;
      const wb = XLSX.read(bstr, { type: 'binary', codepage: 65001 });
      const wsname = wb.SheetNames[0];
      const ws = wb.Sheets[wsname];
      const data = XLSX.utils.sheet_to_json(ws, { defval: '' });

      if (!data || data.length === 0) {
        alert('El archivo no contiene datos o está vacío.');
        return;
      }

      if (!validateColumns(data, COST_COLUMNS, 'Costos')) return;

      const remappedData = remapKeys(data, COST_COLUMNS);

      // Limpiar filas basura (ej. "Filtros aplicados" o "Total") que vienen del reporte de Excel
      // Estas filas no tienen una fecha válida de transacción.
      const cleanData = remappedData.filter(row => 
        row['Fecha'] && 
        String(row['Fecha']).trim() !== '' && 
        String(row['Fecha']).trim() !== '-'
      );

      try {
        if (!projectID) throw new Error("ID de proyecto no encontrado");
        
        const parentDoc = doc(db, "costos_proyectos", projectID);
        const itemsCol = collection(parentDoc, "items");

        // 1. Limpiar chunks anteriores
        const oldSnap = await getDocs(itemsCol);
        const deletePromises = oldSnap.docs.map(d => deleteDoc(d.ref));
        await Promise.all(deletePromises);

        // 2. Guardar en chunks de 500 filas (aprox 100-200KB cada uno, seguro para el límite de 1MB)
        const chunkSize = 500;
        const totalChunks = Math.ceil(cleanData.length / chunkSize);
        
        for (let i = 0; i < totalChunks; i++) {
          const chunk = cleanData.slice(i * chunkSize, (i + 1) * chunkSize);
          await setDoc(doc(itemsCol, `chunk_${i}`), { items: chunk });
        }

        alert(`✅ ¡Éxito! ${cleanData.length} registros de costos guardados en ${totalChunks} bloques en la nube.`);
      } catch (err) {
        console.error("Error al guardar costos:", err);
        alert(`❌ Error crítico al guardar en la nube: ${err.message}`);
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleClearAll = async () => {
    if (!window.confirm("⚠️ ¿Estás seguro de que deseas eliminar TODOS los registros de COSTOS para este proyecto?")) return;
    
    try {
      const itemsCol = collection(db, "costos_proyectos", projectID, "items");
      const snap = await getDocs(itemsCol);
      const deletePromises = snap.docs.map(d => deleteDoc(d.ref));
      await Promise.all(deletePromises);
      
      // También borrar el documento padre por si acaso
      await deleteDoc(doc(db, "costos_proyectos", projectID));

      setFilterClasificacion('');
      setFilterCuenta('');
      setFilterLinea('');
      setFilterCentro('');
      setFilterMes('');
      setFilterAnio('');
      alert("✅ Datos de costos eliminados por completo.");
    } catch (err) {
      alert("Error al limpiar datos: " + err.message);
    }
  };

  // Extraer valores únicos para los filtros
  const uniqueClasificacion = Array.from(new Set(costosData.map(d => String(d['Clasificación'] || '')).filter(v => v.trim() !== '' && v !== '-'))).sort();
  const uniqueCuenta = Array.from(new Set(costosData.map(d => String(d['Cuenta contable'] || '')).filter(v => v.trim() !== '' && v !== '-'))).sort();
  const uniqueLinea = Array.from(new Set(costosData.map(d => String(d['Línea de Negocio'] || '')).filter(v => v.trim() !== '' && v !== '-'))).sort();
  const uniqueCentro = Array.from(new Set(costosData.map(d => String(d['Centro de Costo'] || '')).filter(v => v.trim() !== '' && v !== '-'))).sort();

  // Filtrar costos por fecha seleccionada y filtros de columnas
  const isSameDay = (d1, d2) => {
    if (!d1 || !d2) return false;
    return d1.getDate() === d2.getDate() && d1.getMonth() === d2.getMonth() && d1.getFullYear() === d2.getFullYear();
  };

  const getValidDate = (rawDate) => {
    if (!rawDate) return null;
    let d;
    if (typeof rawDate === 'number') {
      d = new Date(Math.round((rawDate - 25569) * 86400 * 1000));
    } else {
      d = new Date(rawDate);
    }
    return (d && !isNaN(d.getTime())) ? d : null;
  };

  // Extraer valores únicos de meses y años
  const uniqueMeses = new Set();
  const uniqueAnios = new Set();
  costosData.forEach(row => {
    const d = getValidDate(row['Fecha']);
    if (d) {
      uniqueMeses.add(d.getMonth() + 1);
      uniqueAnios.add(d.getFullYear());
    }
  });
  const uniqueMesesArr = Array.from(uniqueMeses).sort((a, b) => a - b);
  const uniqueAniosArr = Array.from(uniqueAnios).sort((a, b) => b - a);
  const monthNames = ["", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];

  let baseCostos = costosData;

  // Filtrar por fecha exacta (calendario)
  if (selectedDate) {
    baseCostos = baseCostos.filter(row => {
      const d = getValidDate(row['Fecha']);
      return d && isSameDay(d, selectedDate);
    });
  }

  // Filtrar por mes / año (dropdowns)
  if (filterMes || filterAnio) {
    baseCostos = baseCostos.filter(row => {
      const d = getValidDate(row['Fecha']);
      if (!d) return false;
      if (filterMes && String(d.getMonth() + 1) !== filterMes) return false;
      if (filterAnio && String(d.getFullYear()) !== filterAnio) return false;
      return true;
    });
  }

  // Filtrar por columnas (dropdowns)
  if (filterClasificacion) baseCostos = baseCostos.filter(d => String(d['Clasificación'] || '') === filterClasificacion);
  if (filterCuenta) baseCostos = baseCostos.filter(d => String(d['Cuenta contable'] || '') === filterCuenta);
  if (filterLinea) baseCostos = baseCostos.filter(d => String(d['Línea de Negocio'] || '') === filterLinea);
  if (filterCentro) baseCostos = baseCostos.filter(d => String(d['Centro de Costo'] || '') === filterCentro);

  // Si no hay ningún filtro de fecha, mostramos un resumen (o todos si se filtró por algo más)
  const isAnyFilterActive = selectedDate || filterMes || filterAnio || filterClasificacion || filterCuenta || filterLinea || filterCentro;
  const filteredCostos = isAnyFilterActive ? baseCostos : baseCostos.slice(-20).reverse();

  // Calcular montos y filas reales (no solo los 20 renderizados)
  const queryRowsCount = isAnyFilterActive ? baseCostos.length : costosData.length;
  const queryTotalMonto = (isAnyFilterActive ? baseCostos : costosData).reduce((sum, row) => sum + (parseFloat(String(row['Monto']).replace(/[^0-9.-]+/g,"")) || 0), 0);

  return (
    <div className="fade-in">
      <div style={{ display: 'grid', gridTemplateColumns: '280px 1fr', gap: '2rem' }}>
        <div className="card" style={{ padding: '1.5rem', alignSelf: 'start' }}>
          <h3 style={{ marginBottom: '1.5rem', borderBottom: '1px solid var(--border-color)', paddingBottom: '0.5rem' }}>Opciones de Carga</h3>
          <div style={{ display: 'flex', flexDirection: 'column', gap: '1rem' }}>
             <button className="btn btn-red" style={{ width: '100%', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '0.5rem', backgroundColor: '#ef4444' }} onClick={() => setShowManualForm(true)}>
               <span>➕</span> Carga Manual
             </button>
             <label className="btn btn-slate" style={{ width: '100%', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '0.5rem', cursor: 'pointer' }}>
               <span>📁</span> Cargar Excel
               <input type="file" hidden onChange={(e) => handleFileUpload(e, 'costos')} accept=".xlsx, .xls" />
             </label>
             <button className="btn" style={{ width: '100%', backgroundColor: '#ef4444', color: 'white', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '0.5rem' }} onClick={handleClearAll}>
               <span>🗑️</span> Limpiar Todo
             </button>
             <div style={{ marginTop: '1rem', padding: '1rem', backgroundColor: '#fef2f2', borderRadius: '8px', border: '1px dashed #fecaca' }}>
               <p style={{ margin: 0, fontSize: '0.8rem', color: '#991b1b' }}>💡 Tip: Sube tus gastos operativos para compararlos con el presupuesto.</p>
             </div>
          </div>
        </div>

        <div style={{ display: 'flex', flexDirection: 'column', gap: '2rem' }}>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1.5fr', gap: '1.5rem' }}>
            <CalendarBoard 
              selectedDate={selectedDate} 
              onSelectDate={(date) => {
                if (selectedDate && date && isSameDay(selectedDate, date)) {
                  setSelectedDate(null); // Deseleccionar si hace clic de nuevo
                } else {
                  setSelectedDate(date);
                }
              }} 
              planillasData={costosData} 
            />
            <TimelineChart dataList={costosData} valueKey="Monto" dateKey="Fecha" labelPrefix="Gasto Acumulado" />
          </div>
        </div>
      </div>

      <div className="table-container" style={{ marginTop: '2rem' }}>
         <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem', marginBottom: '1.5rem' }}>
           <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
             <div>
               <h3 style={{ color: 'var(--text-dark)', fontSize: '1.2rem', margin: 0 }}>
                 📑 Detalle de Gastos y Costos
               </h3>
               <p style={{ margin: '0.3rem 0 0 0', fontSize: '0.9rem', color: 'var(--text-muted)' }}>
                 {isAnyFilterActive ? `Resultados de la consulta: ${queryRowsCount} filas` : `Total de registros en sistema: ${queryRowsCount} filas (Mostrando los 20 más recientes para agilidad)`}
               </p>
             </div>
             
             <div style={{ display: 'flex', alignItems: 'center', gap: '1rem' }}>
               <div style={{ fontSize: '1.1rem', fontWeight: 'bold', color: '#ef4444', backgroundColor: '#fef2f2', padding: '0.5rem 1rem', borderRadius: '8px', border: '1px solid #fecaca', display: 'flex', flexDirection: 'column', alignItems: 'flex-end' }}>
                 <span style={{ fontSize: '0.75rem', color: '#991b1b', fontWeight: 'normal', textTransform: 'uppercase', letterSpacing: '0.5px' }}>{isAnyFilterActive ? 'Suma de Consulta' : 'Suma Total Global'}</span>
                 <span>${queryTotalMonto.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>
               </div>
               
               {isAnyFilterActive && (
                 <button className="btn btn-slate" onClick={() => {
                   setSelectedDate(null);
                   setFilterClasificacion('');
                   setFilterCuenta('');
                   setFilterLinea('');
                   setFilterCentro('');
                   setFilterMes('');
                   setFilterAnio('');
                 }}>Limpiar Filtros</button>
               )}
             </div>
           </div>

           {/* Filtros de Columnas */}
           {costosData.length > 0 && (
             <div style={{ display: 'flex', gap: '1rem', flexWrap: 'wrap', backgroundColor: '#f8fafc', padding: '1rem', borderRadius: '8px', border: '1px solid var(--border-color)' }}>
               
               <div style={{ flex: 1, minWidth: '150px' }}>
                 <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 'bold', color: 'var(--text-muted)', marginBottom: '0.3rem' }}>Mes</label>
                 <select className="modern-input" value={filterMes} onChange={e => { setFilterMes(e.target.value); setSelectedDate(null); }}>
                   <option value="">Todos los meses</option>
                   {uniqueMesesArr.map(m => <option key={m} value={String(m)}>{monthNames[m]}</option>)}
                 </select>
               </div>
               
               <div style={{ flex: 1, minWidth: '150px' }}>
                 <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 'bold', color: 'var(--text-muted)', marginBottom: '0.3rem' }}>Año</label>
                 <select className="modern-input" value={filterAnio} onChange={e => { setFilterAnio(e.target.value); setSelectedDate(null); }}>
                   <option value="">Todos los años</option>
                   {uniqueAniosArr.map(y => <option key={y} value={String(y)}>{y}</option>)}
                 </select>
               </div>

               <div style={{ flex: 1, minWidth: '150px' }}>
                 <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 'bold', color: 'var(--text-muted)', marginBottom: '0.3rem' }}>Clasificación</label>
                 <select className="modern-input" value={filterClasificacion} onChange={e => setFilterClasificacion(e.target.value)}>
                   <option value="">Todas</option>
                   {uniqueClasificacion.map(v => <option key={v} value={v}>{v}</option>)}
                 </select>
               </div>
               <div style={{ flex: 1, minWidth: '150px' }}>
                 <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 'bold', color: 'var(--text-muted)', marginBottom: '0.3rem' }}>Cuenta Contable</label>
                 <select className="modern-input" value={filterCuenta} onChange={e => setFilterCuenta(e.target.value)}>
                   <option value="">Todas</option>
                   {uniqueCuenta.map(v => <option key={v} value={v}>{v}</option>)}
                 </select>
               </div>
               <div style={{ flex: 1, minWidth: '150px' }}>
                 <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 'bold', color: 'var(--text-muted)', marginBottom: '0.3rem' }}>Línea de Negocio</label>
                 <select className="modern-input" value={filterLinea} onChange={e => setFilterLinea(e.target.value)}>
                   <option value="">Todas</option>
                   {uniqueLinea.map(v => <option key={v} value={v}>{v}</option>)}
                 </select>
               </div>
               <div style={{ flex: 1, minWidth: '150px' }}>
                 <label style={{ display: 'block', fontSize: '0.8rem', fontWeight: 'bold', color: 'var(--text-muted)', marginBottom: '0.3rem' }}>Centro de Costo</label>
                 <select className="modern-input" value={filterCentro} onChange={e => setFilterCentro(e.target.value)}>
                   <option value="">Todos</option>
                   {uniqueCentro.map(v => <option key={v} value={v}>{v}</option>)}
                 </select>
               </div>
             </div>
           )}
         </div>

         <div style={{ backgroundColor: '#fff', borderRadius: '8px', border: '1px solid var(--border-color)', overflowX: 'auto' }}>
            <table style={{ minWidth: '1200px', width: '100%' }}>
              <thead style={{ backgroundColor: '#fef2f2' }}>
                <tr>
                  <th>Clasificación</th>
                  <th>Cuenta contable</th>
                  <th>Línea de Negocio</th>
                  <th>Centro de Costo</th>
                  <th>Monto</th>
                  <th>Área</th>
                  <th>Fecha</th>
                  <th>Asiento</th>
                  <th>Descripción del Asiento Contable</th>
                  <th>Nombre del producto</th>
                  <th>Categoría de proyecto</th>
                  <th>Documento</th>
                  <th>Fecha de Documento</th>
                  <th>Tipo de Registro</th>
                  <th>Nombre de la Cuenta Principal</th>
                </tr>
              </thead>
              <tbody>
                {filteredCostos.length === 0 ? (
                  <tr>
                    <td colSpan="15" style={{ textAlign: 'center', padding: '2rem', color: 'var(--text-muted)' }}>No hay datos de costos para mostrar.</td>
                  </tr>
                ) : (
                  filteredCostos.map((row, idx) => (
                    <tr key={idx}>
                      <td>{row['Clasificación'] || '-'}</td>
                      <td>{row['Cuenta contable'] || '-'}</td>
                      <td>{row['Línea de Negocio'] || '-'}</td>
                      <td>{row['Centro de Costo'] || '-'}</td>
                      <td style={{ fontWeight: 'bold', color: '#ef4444' }}>${(parseFloat(String(row['Monto']).replace(/[^0-9.-]+/g,"")) || 0).toLocaleString()}</td>
                      <td>{row['Área'] || '-'}</td>
                      <td>{formatDateValue(row['Fecha'])}</td>
                      <td>{row['Asiento'] || '-'}</td>
                      <td>{row['Descripción del Asiento Contable'] || '-'}</td>
                      <td>{row['Nombre del producto'] || '-'}</td>
                      <td>{row['Categoría de proyecto'] || '-'}</td>
                      <td>{row['Documento'] || '-'}</td>
                      <td>{formatDateValue(row['Fecha de Documento'])}</td>
                      <td>{row['Tipo de Registro'] || '-'}</td>
                      <td>{row['Nombre de la Cuenta Principal'] || '-'}</td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
         </div>
      </div>

      {showManualForm && <ManualCostosFormModal onClose={() => setShowManualForm(false)} onSave={async (newData) => {
         try {
           const itemsCol = collection(db, "costos_proyectos", projectID, "items");
           // Guardar el registro manual como un nuevo chunk único con timestamp para evitar colisiones
           await setDoc(doc(itemsCol, `manual_${Date.now()}`), { items: [newData] });
           setShowManualForm(false);
           alert('✅ Costo manual sincronizado exitosamente');
         } catch (err) {
           alert('Error al guardar costo manual: ' + err.message);
         }
      }} />}
    </div>
  );
};

const Dashboard = ({ proyectosData, selectedProject, setSelectedProject }) => {
  const [selectedClient, setSelectedClient] = useState('Todos');
  const [searchTerm, setSearchTerm] = useState('');
  const [showDropdown, setShowDropdown] = useState(false);
  const [clientProjectsModal, setClientProjectsModal] = useState(null); // Cliente seleccionado para ver detalle de proyectos
  const [projectSearchTerm, setProjectSearchTerm] = useState(''); // Buscador dentro del modal

  if (selectedProject) {
    const currentID = (selectedProject['Código Proyecto'] || selectedProject['CÓDIGO PROYECTO'] || '').trim();
    const currentPrincipal = selectedProject['Proyecto Principal'] || selectedProject['PROYECTO PRINCIPAL'];

    const linkedProjects = proyectosData.filter(p => {
      const pID = p['Código Proyecto'] || p['CÓDIGO PROYECTO'];
      const pPrincipal = p['Proyecto Principal'] || p['PROYECTO PRINCIPAL'];
      if (pID === currentID) return false;
      return (pPrincipal === currentID) || (currentPrincipal === pID) || (pPrincipal && currentPrincipal && pPrincipal === currentPrincipal);
    });

    return (
      <div className="fade-in">
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem' }}>
          <button 
            className="btn btn-slate" 
            style={{ display: 'flex', alignItems: 'center', gap: '0.5rem' }} 
            onClick={() => setSelectedProject(null)}
          >
            ⬅️ Volver al Dashboard General
          </button>

          {linkedProjects.length > 0 && (
            <div style={{ display: 'flex', alignItems: 'center', gap: '0.8rem', backgroundColor: '#f0fdf4', padding: '0.5rem 1rem', borderRadius: '30px', border: '1px solid #bbf7d0' }}>
              <span style={{ fontSize: '0.8rem', fontWeight: 'bold', color: '#166534' }}>🔗 PROYECTOS VINCULADOS:</span>
              <div style={{ display: 'flex', gap: '0.5rem' }}>
                {linkedProjects.map((lp, idx) => (
                  <button 
                    key={idx}
                    onClick={() => setSelectedProject(lp)}
                    style={{ 
                      padding: '4px 12px', 
                      backgroundColor: '#fff', 
                      border: '1px solid #16a34a', 
                      borderRadius: '15px', 
                      fontSize: '0.75rem', 
                      color: '#16a34a', 
                      fontWeight: 'bold', 
                      cursor: 'pointer',
                      transition: 'all 0.2s'
                    }}
                    onMouseOver={e => { e.currentTarget.style.backgroundColor = '#16a34a'; e.currentTarget.style.color = '#fff'; }}
                    onMouseOut={e => { e.currentTarget.style.backgroundColor = '#fff'; e.currentTarget.style.color = '#16a34a'; }}
                  >
                    {lp['Código Proyecto'] || lp['CÓDIGO PROYECTO']}
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>

        <div className="card" style={{ padding: '2rem' }}>
          <div style={{ marginBottom: '2rem', borderBottom: '1px solid #e2e8f0', paddingBottom: '1rem' }}>
            <h2 style={{ color: '#1e293b', margin: 0 }}>📊 Visor de Proyecto: <span style={{ color: '#6366f1' }}>{selectedProject['Nombre Proyecto'] || selectedProject['NOMBRE PROYECTO']}</span></h2>
            <p style={{ color: '#64748b', margin: '0.5rem 0 0 0' }}>Código: {currentID} | Cliente: {selectedProject['Cliente'] || selectedProject['CLIENTE']}</p>
          </div>
          <VistaGraficaGeneral projectID={currentID} />
        </div>
      </div>
    );
  }

  if (!proyectosData || proyectosData.length === 0) {
    return (
      <div className="card" style={{ textAlign: 'center', padding: '3rem' }}>
        <p style={{ color: 'var(--text-muted)' }}>No hay datos suficientes para generar el balance. Por favor carga proyectos en el módulo de Información.</p>
      </div>
    );
  }

  // Obtener lista única de clientes
  const allClients = Array.from(new Set(proyectosData.map(p => p['Cliente'] || p['CLIENTE'] || 'Sin Cliente'))).sort();

  // Clientes filtrados para la lista de búsqueda
  const filteredClients = allClients.filter(c => c.toLowerCase().includes(searchTerm.toLowerCase()));

  // Filtrar datos según el cliente seleccionado para los KPIs y gráficas
  const filteredData = selectedClient === 'Todos'
    ? proyectosData
    : proyectosData.filter(p => (p['Cliente'] || p['CLIENTE'] || 'Sin Cliente') === selectedClient);

  // Procesar datos para la tabla y gráfico
  const clientStats = filteredData.reduce((acc, p) => {
    const client = p['Cliente'] || p['CLIENTE'] || 'Sin Cliente';
    const montoStr = String(p['Monto del Contrato [USD]'] || p['MONTO DEL CONTRATO [USD]'] || '0');
    const monto = parseFloat(montoStr.replace(/[^0-9.-]+/g,"")) || 0;

    if (!acc[client]) acc[client] = { count: 0, totalMonto: 0 };
    acc[client].count += 1;
    acc[client].totalMonto += monto;
    return acc;
  }, {});

  const clients = Object.keys(clientStats);
  const projectCounts = clients.map(c => clientStats[c].count);
  const colors = ['#1e3a8a', '#1e40af', '#1d4ed8', '#2563eb', '#3b82f6', '#60a5fa', '#93c5fd', '#bfdbfe'];

  const doughnutData = {
    labels: clients,
    datasets: [{
      data: projectCounts,
      backgroundColor: colors.slice(0, Math.max(clients.length, colors.length)),
      borderWidth: 0,
      hoverOffset: 10
    }]
  };

  const totalMontoGlobal = filteredData.reduce((acc, p) => acc + (parseFloat(String(p['Monto del Contrato [USD]']).replace(/[^0-9.-]+/g,"")) || 0), 0);

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: '2rem', animation: 'fadeIn 0.3s ease-in' }}>

      {/* Buscador Dinámico de Clientes */}
      <div className="card" style={{ display: 'flex', flexDirection: 'column', gap: '1rem', padding: '1.5rem', backgroundColor: '#fff', position: 'relative', zIndex: 100 }}>
        <h3 style={{ margin: 0, fontSize: '1rem', color: 'var(--text-dark)' }}>🔍 Buscar y Filtrar Cliente:</h3>
        <div style={{ position: 'relative', width: '100%', maxWidth: '500px' }}>
          <input
            type="text"
            placeholder="Escribe el nombre del cliente..."
            value={searchTerm || (selectedClient === 'Todos' ? '' : selectedClient)}
            onChange={(e) => {
              setSearchTerm(e.target.value);
              setShowDropdown(true);
              if (e.target.value === '') setSelectedClient('Todos');
            }}
            onFocus={() => setShowDropdown(true)}
            style={{
              width: '100%',
              padding: '0.8rem 1rem 0.8rem 2.5rem',
              borderRadius: '8px',
              border: '1px solid var(--border-color)',
              outline: 'none',
              fontSize: '1rem',
              backgroundColor: '#f8fafc',
              fontWeight: '500'
            }}
          />
          <span style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)' }}>🏢</span>

          {selectedClient !== 'Todos' && (
            <button
              onClick={() => { setSelectedClient('Todos'); setSearchTerm(''); }}
              style={{ position: 'absolute', right: '12px', top: '50%', transform: 'translateY(-50%)', border: 'none', background: '#e2e8f0', borderRadius: '50%', width: '24px', height: '24px', cursor: 'pointer', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}
            >✖</button>
          )}

          {showDropdown && (
            <div style={{
              position: 'absolute', top: '100%', left: 0, right: 0,
              backgroundColor: '#fff', border: '1px solid #e2e8f0', borderRadius: '8px',
              marginTop: '0.5rem', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)',
              maxHeight: '250px', overflowY: 'auto', zIndex: 110
            }}>
              <div
                style={{ padding: '0.8rem 1rem', cursor: 'pointer', borderBottom: '1px solid #f1f5f9', fontWeight: 'bold', color: '#0ea5e9' }}
                onClick={() => { setSelectedClient('Todos'); setSearchTerm(''); setShowDropdown(false); }}
              >🌎 Todos los Clientes</div>
              {filteredClients.length > 0 ? (
                filteredClients.map((c, i) => (
                  <div
                    key={i}
                    style={{ padding: '0.8rem 1rem', cursor: 'pointer', borderBottom: i === filteredClients.length - 1 ? 'none' : '1px solid #f1f5f9' }}
                    onMouseOver={e => e.currentTarget.style.backgroundColor = '#f8fafc'}
                    onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}
                    onClick={() => { setSelectedClient(c); setSearchTerm(c); setShowDropdown(false); }}
                  >
                    {c}
                  </div>
                ))
              ) : (
                <div style={{ padding: '0.8rem 1rem', color: 'var(--text-muted)' }}>No se encontraron coincidencias</div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Cards Superiores */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1.5rem' }}>
        <div className="card" style={{ textAlign: 'center', padding: '1.5rem', borderLeft: '4px solid #0ea5e9' }}>
          <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>PROYECTOS TOTALES</span>
          <h2 style={{ fontSize: '2rem', margin: '0.5rem 0' }}>{filteredData.length}</h2>
        </div>
        <div className="card" style={{ textAlign: 'center', padding: '1.5rem', borderLeft: '4px solid #10b981' }}>
          <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>MONTO GLOBAL</span>
          <h2 style={{ fontSize: '2rem', margin: '0.5rem 0' }}>${totalMontoGlobal.toLocaleString()}</h2>
        </div>
        <div className="card" style={{ textAlign: 'center', padding: '1.5rem', borderLeft: '4px solid #f59e0b' }}>
          <span style={{ fontSize: '0.85rem', color: 'var(--text-muted)', fontWeight: 'bold' }}>CLIENTES ACTIVOS</span>
          <h2 style={{ fontSize: '2rem', margin: '0.5rem 0' }}>{clients.length}</h2>
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(400px, 1fr))', gap: '2rem' }}>
        {/* Distribución por Cliente */}
        <div className="card" style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', padding: '2rem' }}>
          <h3 style={{ marginBottom: '1.5rem', alignSelf: 'flex-start' }}>Proyectos por Cliente</h3>
          <div style={{ width: '100%', height: '300px' }}>
            <Doughnut data={doughnutData} options={{ maintainAspectRatio: false, plugins: { legend: { position: 'bottom' } } }} />
          </div>
        </div>

        {/* Balance Financiero por Cliente */}
        <div className="card" style={{ padding: '2rem' }}>
          <h3 style={{ marginBottom: '1.5rem' }}>Saldo Financiero [USD]</h3>
          <p style={{ fontSize: '0.85rem', color: 'var(--text-muted)', marginBottom: '1rem' }}>💡 Haz clic en un cliente para ver sus proyectos.</p>
          <div className="table-container" style={{ maxHeight: '400px', overflowY: 'auto' }}>
            <table style={{ width: '100%' }}>
              <thead style={{ position: 'sticky', top: 0, backgroundColor: '#fff', zIndex: 10 }}>
                <tr>
                  <th style={{ textAlign: 'left' }}>Cliente</th>
                  <th style={{ textAlign: 'center' }}>Proyectos</th>
                  <th style={{ textAlign: 'right' }}>Total USD</th>
                </tr>
              </thead>
              <tbody>
                {clients.map(client => (
                  <tr
                    key={client}
                    onClick={() => setClientProjectsModal(client)}
                    style={{ cursor: 'pointer', transition: 'background 0.2s' }}
                    onMouseOver={e => e.currentTarget.style.backgroundColor = '#f1f5f9'}
                    onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}
                  >
                    <td>{client}</td>
                    <td style={{ textAlign: 'center' }}>{clientStats[client].count}</td>
                    <td style={{ textAlign: 'right', fontWeight: 'bold' }}>${clientStats[client].totalMonto.toLocaleString()}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>

      {/* Modal de Detalle de Proyectos por Cliente */}
      {clientProjectsModal && (
        <div style={{
          position: 'fixed', top: 0, left: 0, width: '100%', height: '100%',
          backgroundColor: 'rgba(0,0,0,0.5)', zIndex: 2000,
          display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(4px)'
        }}>
          <div style={{
            backgroundColor: '#fff', borderRadius: '12px', width: '90%', maxWidth: '800px',
            padding: '2rem', boxShadow: '0 25px 50px -12px rgba(0, 0, 0, 0.25)',
            animation: 'slideUp 0.3s ease-out', maxHeight: '80vh', display: 'flex', flexDirection: 'column'
          }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem', borderBottom: '1px solid var(--border-color)', paddingBottom: '1rem' }}>
              <h2 style={{ color: 'var(--text-dark)', margin: 0, fontSize: '1.4rem' }}>📁 Proyectos de: <span style={{ color: '#0ea5e9' }}>{clientProjectsModal}</span></h2>
              <button onClick={() => { setClientProjectsModal(null); setProjectSearchTerm(''); }} style={{ background: 'none', border: 'none', fontSize: '1.5rem', cursor: 'pointer', color: 'var(--text-muted)' }}>✖</button>
            </div>

            {/* Buscador interno del modal */}
            <div style={{ marginBottom: '1.5rem', position: 'relative' }}>
              <input 
                type="text" 
                placeholder="🔍 Buscar proyecto por código o nombre..."
                value={projectSearchTerm}
                onChange={(e) => setProjectSearchTerm(e.target.value)}
                style={{
                  width: '100%',
                  padding: '0.8rem 1rem 0.8rem 2.5rem',
                  borderRadius: '8px',
                  border: '1px solid #e2e8f0',
                  outline: 'none',
                  fontSize: '0.95rem',
                  backgroundColor: '#f8fafc'
                }}
              />
              <span style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)', color: '#94a3b8' }}>🔎</span>
            </div>

            <div className="table-container" style={{ overflowY: 'auto', flex: 1 }}>
              <table style={{ width: '100%' }}>
                <thead style={{ backgroundColor: '#f8fafc', position: 'sticky', top: 0 }}>
                  <tr>
                    <th>Código</th>
                    <th>Nombre del Proyecto</th>
                    <th style={{ textAlign: 'center' }}>Estado</th>
                  </tr>
                </thead>
                <tbody>
                  {proyectosData
                    .filter(p => (p['Cliente'] || p['CLIENTE'] || 'Sin Cliente') === clientProjectsModal)
                    .filter(p => {
                      if (!projectSearchTerm) return true;
                      const term = projectSearchTerm.toLowerCase();
                      const code = String(p['Código Proyecto'] || p['CÓDIGO PROYECTO'] || '').toLowerCase();
                      const name = String(p['Nombre Proyecto'] || p['NOMBRE PROYECTO'] || '').toLowerCase();
                      return code.includes(term) || name.includes(term);
                    })
                    .map((p, idx) => (
                      <tr 
                        key={idx} 
                        onClick={() => {
                          setSelectedProject(p);
                          setClientProjectsModal(null);
                          setProjectSearchTerm('');
                        }}
                        style={{ cursor: 'pointer', transition: 'background 0.2s' }}
                        onMouseOver={e => e.currentTarget.style.backgroundColor = '#f1f5f9'}
                        onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}
                      >
                        <td style={{ fontWeight: 'bold', color: '#6366f1' }}>{p['Código Proyecto'] || p['CÓDIGO PROYECTO']}</td>
                        <td>{p['Nombre Proyecto'] || p['NOMBRE PROYECTO']}</td>
                        <td style={{ textAlign: 'center' }}>
                          <span style={{ padding: '2px 8px', borderRadius: '4px', backgroundColor: '#dcfce7', color: '#166534', fontWeight: 'bold', fontSize: '0.75rem' }}>
                            {p['Estado'] || 'N/A'}
                          </span>
                        </td>
                      </tr>
                    ))
                  }
                </tbody>
              </table>
            </div>

            <div style={{ marginTop: '1.5rem', textAlign: 'right' }}>
              <button className="btn btn-slate" onClick={() => { setClientProjectsModal(null); setProjectSearchTerm(''); }}>Cerrar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};



const ModuleVinculacion = ({ project, onUpdateProject, proyectosData }) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [suggestions, setSuggestions] = useState([]);
  
  const currentID = project['Código Proyecto'] || project['CÓDIGO PROYECTO'];
  const currentPrincipal = project['Proyecto Principal'] || project['PROYECTO PRINCIPAL'];

  const handleSearch = (val) => {
    setSearchTerm(val);
    if (!val.trim()) {
      setSuggestions([]);
      return;
    }
    const matches = proyectosData.filter(p => {
      const pID = p['Código Proyecto'] || p['CÓDIGO PROYECTO'];
      const pName = p['Nombre Proyecto'] || p['NOMBRE PROYECTO'];
      return pID !== currentID && (String(pID).toLowerCase().includes(val.toLowerCase()) || String(pName).toLowerCase().includes(val.toLowerCase()));
    }).slice(0, 5);
    setSuggestions(matches);
  };

  const linkProject = (targetProject) => {
    const targetID = targetProject['Código Proyecto'] || targetProject['CÓDIGO PROYECTO'];
    // IMPORTANTE: Ahora el proyecto ACTUAL es el que se convierte en Principal del SELECCIONADO
    const updatedTarget = { ...targetProject, 'Proyecto Principal': currentID };
    onUpdateProject(updatedTarget);
    setSearchTerm('');
    setSuggestions([]);
    alert(`¡Vínculo establecido! El proyecto ${targetID} ahora es dependiente de este proyecto principal.`);
  };

  const unlinkChild = (childProject) => {
    if (window.confirm(`¿Deseas desvincular el proyecto ${childProject['Código Proyecto'] || childProject['CÓDIGO PROYECTO']}?`)) {
      const updatedChild = { ...childProject, 'Proyecto Principal': '' };
      onUpdateProject(updatedChild);
      alert("Proyecto desvinculado.");
    }
  };

  const unlinkSelf = () => {
    if (window.confirm("¿Deseas que este proyecto deje de depender de su principal?")) {
      const updated = { ...project, 'Proyecto Principal': '' };
      onUpdateProject(updated);
      alert("Este proyecto ya no tiene un principal.");
    }
  };

  const linkedAsChildren = proyectosData.filter(p => {
    const pPrincipal = p['Proyecto Principal'] || p['PROYECTO PRINCIPAL'];
    const pID = p['Código Proyecto'] || p['CÓDIGO PROYECTO'];
    return pPrincipal === currentID && pID !== currentID;
  });

  return (
    <div className="card" style={{ padding: '2rem', animation: 'fadeIn 0.3s ease-in' }}>
      <div style={{ marginBottom: '2rem' }}>
        <h3 style={{ margin: 0, display: 'flex', alignItems: 'center', gap: '0.5rem', fontSize: '1.4rem', color: '#1e293b' }}>
          🔗 Gestión de Jerarquía de Proyectos
        </h3>
        <p style={{ color: '#64748b', margin: '0.5rem 0 0 0' }}>Define este proyecto como Principal (Padre) y añade otros como Dependientes (Hijos).</p>
      </div>
      
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(350px, 1fr))', gap: '2rem' }}>
        {/* Lado Izquierdo: Proyectos que dependen de ESTE */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '1.5rem' }}>
          
          <div style={{ padding: '1.5rem', backgroundColor: '#f0fdf4', borderRadius: '12px', border: '1px solid #bbf7d0', boxShadow: '0 1px 3px rgba(0,0,0,0.05)' }}>
            <h4 style={{ fontSize: '0.85rem', color: '#166534', marginBottom: '1.2rem', textTransform: 'uppercase', fontWeight: 'bold', letterSpacing: '0.05em', display: 'flex', alignItems: 'center', gap: '0.5rem' }}>
              <span style={{ fontSize: '1.2rem' }}>⬇️</span> Proyectos que dependen de este ({linkedAsChildren.length})
            </h4>
            {linkedAsChildren.length > 0 ? (
              <div style={{ display: 'flex', flexDirection: 'column', gap: '0.8rem' }}>
                {linkedAsChildren.map((lp, idx) => (
                  <div key={idx} style={{ backgroundColor: '#fff', padding: '0.8rem 1rem', borderRadius: '8px', border: '1px solid #86efac', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '1rem', overflow: 'hidden' }}>
                      <div style={{ fontSize: '1.2rem' }}>📄</div>
                      <div style={{ overflow: 'hidden' }}>
                        <div style={{ fontWeight: 'bold', color: '#166534', fontSize: '0.9rem' }}>{lp['Código Proyecto'] || lp['CÓDIGO PROYECTO']}</div>
                        <div style={{ fontSize: '0.75rem', color: '#15803d', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{lp['Nombre Proyecto'] || lp['NOMBRE PROYECTO']}</div>
                      </div>
                    </div>
                    <button onClick={() => unlinkChild(lp)} style={{ background: 'none', border: 'none', color: '#ef4444', cursor: 'pointer', fontSize: '1.1rem' }} title="Desvincular">✖</button>
                  </div>
                ))}
              </div>
            ) : (
              <div style={{ textAlign: 'center', padding: '1.5rem', color: '#166534', opacity: 0.6, border: '2px dashed #bbf7d0', borderRadius: '8px' }}>
                Aún no has añadido proyectos dependientes.
              </div>
            )}
          </div>

          {/* Si este proyecto también depende de otro */}
          {currentPrincipal && (
            <div style={{ padding: '1rem 1.5rem', backgroundColor: '#f8fafc', borderRadius: '12px', border: '1px solid #e2e8f0' }}>
               <h4 style={{ fontSize: '0.75rem', color: '#64748b', marginBottom: '0.5rem', textTransform: 'uppercase' }}>Este proyecto depende de:</h4>
               <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                 <span style={{ fontWeight: 'bold' }}>ID: {currentPrincipal}</span>
                 <button className="btn" style={{ padding: '2px 8px', fontSize: '0.7rem', backgroundColor: '#94a3b8' }} onClick={unlinkSelf}>X</button>
               </div>
            </div>
          )}
        </div>

        {/* Lado Derecho: Buscador para añadir HIJOS */}
        <div style={{ padding: '2rem', backgroundColor: '#fff', borderRadius: '12px', border: '1px solid #e2e8f0', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.1)' }}>
          <h4 style={{ fontSize: '1rem', color: '#1e293b', marginBottom: '1.5rem', fontWeight: 'bold', display: 'flex', alignItems: 'center', gap: '0.5rem' }}>
            <span style={{ fontSize: '1.2rem' }}>➕</span> Añadir Proyectos Dependientes
          </h4>
          <p style={{ fontSize: '0.85rem', color: '#64748b', marginBottom: '1.2rem' }}>Busca y selecciona los proyectos que deseas que reporten a este proyecto principal:</p>
          <div style={{ position: 'relative' }}>
            <input 
              type="text" 
              placeholder="Escribe ID o Nombre del proyecto hijo..."
              className="modern-input"
              value={searchTerm}
              onChange={(e) => handleSearch(e.target.value)}
              style={{ paddingLeft: '2.5rem' }}
            />
            <span style={{ position: 'absolute', left: '12px', top: '50%', transform: 'translateY(-50%)' }}>🔍</span>
            {suggestions.length > 0 && (
              <div style={{ position: 'absolute', top: '100%', left: 0, right: 0, backgroundColor: '#fff', border: '1px solid #e2e8f0', borderRadius: '8px', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)', zIndex: 10, marginTop: '5px' }}>
                {suggestions.map((p, idx) => (
                  <div 
                    key={idx} 
                    onClick={() => linkProject(p)}
                    style={{ padding: '0.8rem 1rem', cursor: 'pointer', borderBottom: '1px solid #f1f5f9' }}
                    onMouseOver={e => e.currentTarget.style.backgroundColor = '#f8fafc'}
                    onMouseOut={e => e.currentTarget.style.backgroundColor = 'transparent'}
                  >
                    <div style={{ fontWeight: 'bold', fontSize: '0.95rem', color: '#6366f1' }}>{p['Código Proyecto'] || p['CÓDIGO PROYECTO']}</div>
                    <div style={{ fontSize: '0.8rem', color: '#64748b', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{p['Nombre Proyecto'] || p['NOMBRE PROYECTO']}</div>
                  </div>
                ))}
              </div>
            )}
          </div>
          <div style={{ marginTop: '2rem', padding: '1rem', backgroundColor: '#e0f2fe', borderRadius: '8px', border: '1px solid #bae6fd' }}>
            <p style={{ margin: 0, fontSize: '0.8rem', color: '#0369a1', lineHeight: '1.4' }}>
              <b>📊 Consolidación Automática:</b> Al añadir proyectos dependientes, podrás ver el balance financiero sumado de todo el grupo desde este dashboard.
            </p>
          </div>
        </div>
      </div>
    </div>
  );
};

export default App;