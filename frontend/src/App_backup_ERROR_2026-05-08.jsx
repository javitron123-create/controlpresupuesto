import React, { useState, useEffect } from 'react';
import { BrowserRouter, Routes, Route, NavLink } from 'react-router-dom';
import { Chart as ChartJS, ArcElement, Tooltip, Legend, CategoryScale, LinearScale, PointElement, LineElement, BarElement, Filler } from 'chart.js';
import { Doughnut, Line, Bar } from 'react-chartjs-2';
import * as XLSX from 'xlsx';
import localforage from 'localforage';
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

ChartJS.register(ArcElement, Tooltip, Legend, CategoryScale, LinearScale, PointElement, LineElement, BarElement, Filler);

const PROJECT_COLUMNS = [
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
];

const REQUIRED_PROJECT_COLUMNS = ['Código Proyecto', 'Nombre Proyecto', 'Cliente'];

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

const normalizeStr = (str) =>
  String(str || '').trim().toLowerCase()
    .normalize('NFD')
    .replace(/[^a-z0-9]/g, '');

const normalizeProjectID = (id) => String(id || '').trim().toUpperCase();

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

// --- COMPONENTE DE LOGIN ---
const Login = ({ onLogin, setUser }) => {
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

      // 2. BYPASS DE EMERGENCIA (Mientras se sincronizan permisos)
      if (cleanEmail === 'javitron123@gmail.com' || cleanEmail === 'javitobb123@hotmail.com') {
        if (password.trim() === '12345') {
          setUser({ email: cleanEmail, uid: 'bypass_' + cleanEmail, rol: 'Administrador', nombre: 'Usuario Registrado' });
          return;
        }
      }

      // 3. BUSCAR EN COLECCIÓN DE USUARIOS (FIRESTORE)
      const q = query(collection(db, "usuarios"), where("email", "==", cleanEmail));
      const querySnapshot = await getDocs(q);
      
      if (!querySnapshot.empty) {
        const userData = querySnapshot.docs[0].data();
        if (userData.password.trim() === password.trim()) {
          setUser({ ...userData, id: querySnapshot.docs[0].id });
          return;
        }
      }

      // 4. INTENTAR CON FIREBASE AUTH
      await signInWithEmailAndPassword(auth, cleanEmail, password);
    } catch (err) {
      console.error("Login Error Details:", err);
      setError(`Fallo de entrada: ${err.message} [Código: ${err.code || 'Desconocido'}]`);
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

          <button 
            type="submit" 
            className="btn" 
            disabled={loading}
            style={{ 
              padding: '1rem', 
              fontWeight: 'bold', 
              fontSize: '1.1rem', 
              marginTop: '1.5rem',
              backgroundColor: loading ? '#94a3b8' : '#2563eb',
              color: 'white',
              width: '100%',
              borderRadius: '10px',
              cursor: loading ? 'not-allowed' : 'pointer',
              boxShadow: '0 4px 6px -1px rgba(37, 99, 235, 0.2)',
              border: 'none',
              transition: 'all 0.2s ease'
            }}
            onMouseOver={e => { if(!loading) e.currentTarget.style.backgroundColor = '#1d4ed8'; }}
            onMouseOut={e => { if(!loading) e.currentTarget.style.backgroundColor = '#2563eb'; }}
          >
            {loading ? 'Iniciando sesión...' : 'Entrar al Sistema'}
          </button>
        </form>

        <div style={{ marginTop: '2rem', textAlign: 'center', fontSize: '0.75rem', color: 'var(--text-muted)' }}>
          &copy; 2026 Sistema de Control de Proyectos - Acceso Restringido
        </div>
      </div>
    </div>
  );
};

function App() {
  const [user, setUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [proyectosData, setProyectosData] = useState([]);
  const [selectedProject, setSelectedProject] = useState(null);

  useEffect(() => {
    // Si ya tenemos un usuario manual o de bypass, no dejamos que Firebase lo limpie
    if (user?.uid === 'temp_admin' || user?.uid === 'javitron_bypass' || (user && !user.auth)) return;

    const unsubscribe = onAuthStateChanged(auth, (u) => {
      // Solo actualizamos si no hay un usuario manual ya puesto
      setUser(u);
      setAuthLoading(false);
    });
    return () => unsubscribe();
  }, [user]);

  const loadProyectos = async () => {
    try {
      const data = await localforage.getItem('proyectos_data') || [];
      setProyectosData(data);
    } catch (e) {
      console.error("Error cargando proyectos:", e);
    }
  };

  const handleManualSave = async (newProyecto) => {
    try {
      // Guardar en Firestore (Colección "proyectos")
      await addDoc(collection(db, "proyectos"), newProyecto);
      alert('Proyecto guardado exitosamente en la nube');
    } catch (e) {
      console.error(e);
      alert('Error al guardar proyecto en Firestore: ' + e.message);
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
        
        // Validación flexible: Solo requerimos las columnas esenciales
        if (!validateColumns(data, REQUIRED_PROJECT_COLUMNS, 'Proyectos')) return;

        // Carga masiva a Firestore
        const promises = data.map(item => addDoc(collection(db, "proyectos"), item));
        await Promise.all(promises);
        
        alert(`¡Éxito! Se han cargado ${data.length} proyectos a la base de datos compartida.`);
      } catch (error) {
        alert('Error: ' + error.message);
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = null;
  };

  const handleClearAll = async () => {
    if (window.confirm("¿Eliminar TODOS los proyectos de la base de datos compartida? Esta acción no se puede deshacer.")) {
      try {
        const querySnapshot = await getDocs(collection(db, "proyectos"));
        const deletePromises = querySnapshot.docs.map(d => deleteDoc(doc(db, "proyectos", d.id)));
        await Promise.all(deletePromises);
        alert("Todos los proyectos han sido eliminados de la nube.");
      } catch (e) {
        alert("Error al eliminar datos.");
      }
    }
  };

  const handleUpdateProject = async (updatedProject) => {
    try {
      const { id, ...dataToSave } = updatedProject;
      if (!id) {
        console.error("No se encontró el ID del documento para actualizar.");
        return;
      }
      await setDoc(doc(db, "proyectos", id), dataToSave);
      
      // El onSnapshot se encargará de actualizar el estado local automáticamente
      if (selectedProject && selectedProject.id === id) {
        setSelectedProject(updatedProject);
      }
    } catch (e) {
      console.error("Error al actualizar proyecto en Firestore:", e);
    }
  };

  const handleLogout = async () => {
    try {
      await signOut(auth);
      setUser(null);
    } catch (e) {
      console.error("Error al cerrar sesión:", e);
      setUser(null);
    }
  };

  const [dbStatus, setDbStatus] = useState('conectando');

  useEffect(() => {
    if (!user) return;
    
    try {
      const q = query(collection(db, "proyectos"));
      const unsubscribe = onSnapshot(q, (querySnapshot) => {
        const projects = [];
        querySnapshot.forEach((doc) => {
          projects.push({ ...doc.data(), id: doc.id });
        });
        setProyectosData(projects);
        setDbStatus('conectado');
      }, (err) => {
        console.error("Error en Firestore (Proyectos):", err);
        setDbStatus('error: ' + err.code);
        if (err.code === 'permission-denied') {
          alert("⚠️ Error de permisos en Firebase. Asegúrate de estar autenticado correctamente para ver los datos compartidos.");
        }
      });
      
      return () => unsubscribe();
    } catch (e) {
      console.error("Fallo crítico:", e);
      setDbStatus('fallo');
    }
  }, [user]);


  if (authLoading) return <div style={{ height: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', backgroundColor: '#0f172a', color: '#fff' }}>Cargando sistema...</div>;
  if (!user) return <Login setUser={setUser} />;

  return (
    <BrowserRouter>
      <div className="app-container">
        <aside className="sidebar">
          <div className="sidebar-logo">💰 CUMPLIMIENTO PRESUPUESTARIO</div>
          <nav className="nav-menu">
            <NavLink to="/informacion" className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`} onClick={() => setSelectedProject(null)}>
              <div className="icon-box" style={{backgroundColor: '#e0f2fe'}}>📋</div> Información
            </NavLink>
            <NavLink to="/proyectos" className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`} onClick={() => setSelectedProject(null)}>
              <div className="icon-box" style={{backgroundColor: '#ffedd5'}}>📂</div> Proyectos
            </NavLink>
            <NavLink to="/dashboard" className={({ isActive }) => `nav-item ${isActive ? 'active' : ''}`}><div className="icon-box" style={{backgroundColor: '#fef08a'}}>📊</div> Dashboard General</NavLink>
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
          </div>
        </aside>

        <main className="main-content">
          <h1 className="page-title" style={{ marginBottom: '1.5rem' }}>CUMPLIMIENTO PRESUPUESTARIO</h1>
          <Routes>
            <Route path="/" element={<ProyectosModule proyectosData={proyectosData} selectedProject={selectedProject} setSelectedProject={setSelectedProject} />} />
            <Route path="/informacion" element={<InformacionModule proyectosData={proyectosData} onSaveManual={handleManualSave} onUpload={handleProyectoFileUpload} onClear={handleClearAll} />} />
            <Route path="/proyectos" element={<ProyectosModule proyectosData={proyectosData} selectedProject={selectedProject} setSelectedProject={setSelectedProject} onUpdateProject={handleUpdateProject} />} />
            <Route path="/presupuesto" element={<Presupuesto />} />
            <Route path="/costo" element={<CostoFinanciero />} />
            <Route path="/dashboard" element={<Dashboard proyectosData={proyectosData} selectedProject={selectedProject} setSelectedProject={setSelectedProject} />} />
          </Routes>
        </main>
      </div>
    </BrowserRouter>
  );
}

const InformacionModule = ({ proyectosData, onSaveManual, onUpload, onClear }) => {
  const [activeTab, setActiveTab] = useState('proyectos');
  const [showProyectoForm, setShowProyectoForm] = useState(false);
  const [showUserForm, setShowUserForm] = useState(false);
  const [usuariosData, setUsuariosData] = useState([]);
  const [editingUser, setEditingUser] = useState(null);

  // Cargar lista de usuarios desde Firestore
  useEffect(() => {
    if (activeTab === 'usuarios') {
      const q = query(collection(db, "usuarios"));
      const unsubscribe = onSnapshot(q, (querySnapshot) => {
        const users = [];
        querySnapshot.forEach((doc) => {
          users.push({ ...doc.data(), id: doc.id });
        });
        setUsuariosData(users);
      });
      return () => unsubscribe();
    }
  }, [activeTab]);

  const handleDeleteUser = async (userId) => {
    if (window.confirm("¿Estás seguro de eliminar el acceso a este usuario?")) {
      try {
        await deleteDoc(doc(db, "usuarios", userId));
        alert("Perfil de usuario eliminado.");
      } catch (err) {
        alert("Error al eliminar: " + err.message);
      }
    }
  };

  return (
    <div className="card">
      <div style={{ display: 'flex', gap: '1rem', marginBottom: '2rem', flexWrap: 'wrap', borderBottom: '1px solid var(--border-color)', paddingBottom: '1rem' }}>
        <button className="btn" style={{ backgroundColor: activeTab === 'parametrizacion' ? '#0ea5e9' : '#94a3b8', color: 'white', fontWeight: 'bold' }} onClick={() => setActiveTab('parametrizacion')}>⚙️ PARAMETRIZACIÓN</button>
        <button className="btn" style={{ backgroundColor: activeTab === 'proyectos' ? '#f97316' : '#94a3b8', color: 'white', fontWeight: 'bold' }} onClick={() => setActiveTab('proyectos')}>📁 PROYECTOS</button>
        <button className="btn" style={{ backgroundColor: activeTab === 'usuarios' ? '#8b5cf6' : '#94a3b8', color: 'white', fontWeight: 'bold' }} onClick={() => setActiveTab('usuarios')}>👥 USUARIOS</button>
      </div>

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
                <thead style={{ backgroundColor: '#f4f6f8', position: 'sticky', top: 0 }}>
                  <tr>
                    <th>Código</th><th>Nombre</th><th>Cliente</th><th>Estado</th>
                  </tr>
                </thead>
                <tbody>
                  {proyectosData.map((p, idx) => (
                    <tr key={idx} style={{ borderBottom: '1px solid #eee' }}>
                      <td style={{ padding: '0.5rem' }}>{p['Código Proyecto'] || p['CÓDIGO PROYECTO'] || '-'}</td>
                      <td style={{ padding: '0.5rem' }}>{p['Nombre Proyecto'] || p['NOMBRE PROYECTO'] || '-'}</td>
                      <td style={{ padding: '0.5rem' }}>{p['Cliente'] || p['CLIENTE'] || '-'}</td>
                      <td style={{ padding: '0.5rem' }}><span style={{ padding: '2px 6px', borderRadius: '4px', backgroundColor: '#dcfce7', color: '#166534', fontWeight: 'bold', fontSize: '0.75rem' }}>{p['Estado'] || 'N/A'}</span></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {showProyectoForm && <ProyectoManualFormModal onClose={() => setShowProyectoForm(false)} onSave={onSaveManual} />}
      {activeTab === 'parametrizacion' && <h3>Módulo de Parametrización</h3>}
      {activeTab === 'usuarios' && (
        <div style={{ animation: 'fadeIn 0.3s ease-in' }}>
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem' }}>
            <h3 style={{ margin: 0, fontSize: '1.2rem', color: 'var(--text-dark)' }}>👥 Gestión de Colaboradores</h3>
            <button 
              className="btn" 
              onClick={() => setShowUserForm(true)}
              style={{ 
                backgroundColor: '#7c3aed', color: 'white', fontWeight: 'bold', 
                padding: '0.8rem 1.5rem', borderRadius: '8px', boxShadow: '0 4px 6px -1px rgba(124, 58, 237, 0.3)',
                transition: 'all 0.2s ease'
              }}
              onMouseOver={e => e.currentTarget.style.backgroundColor = '#6d28d9'}
              onMouseOut={e => e.currentTarget.style.backgroundColor = '#7c3aed'}
            >
              + NUEVO USUARIO
            </button>
          </div>

          <div className="table-container" style={{ border: '1px solid var(--border-color)', borderRadius: '8px' }}>
            <table style={{ width: '100%', fontSize: '0.85rem' }}>
              <thead style={{ backgroundColor: '#f4f6f8' }}>
                <tr>
                  <th style={{ textAlign: 'left' }}>Nombre / Email</th>
                  <th style={{ textAlign: 'center' }}>Rol</th>
                  <th style={{ textAlign: 'center' }}>Estado</th>
                  <th style={{ textAlign: 'right' }}>Acciones</th>
                </tr>
              </thead>
              <tbody>
                {usuariosData.length > 0 ? usuariosData.map((u, idx) => (
                  <tr key={idx} style={{ borderBottom: '1px solid #eee' }}>
                    <td style={{ padding: '1rem' }}>
                      <div style={{ fontWeight: 'bold', color: 'var(--text-dark)' }}>{u.nombre || 'Sin Nombre'}</div>
                      <div style={{ fontSize: '0.85rem', color: '#64748b' }}>{u.email}</div>
                      <div style={{ fontSize: '0.7rem', color: 'var(--text-muted)', marginTop: '4px' }}>UID: {u.uid || u.id}</div>
                    </td>
                    <td style={{ padding: '1rem', textAlign: 'center' }}>
                      <span style={{ 
                        padding: '4px 10px', borderRadius: '20px', fontSize: '0.75rem', fontWeight: 'bold',
                        backgroundColor: u.rol === 'Administrador' ? '#e0e7ff' : '#f3f4f6',
                        color: u.rol === 'Administrador' ? '#4338ca' : '#4b5563'
                      }}>
                        {u.rol || 'Consultor'}
                      </span>
                    </td>
                    <td style={{ padding: '1rem', textAlign: 'center' }}>
                      <span style={{ display: 'inline-flex', alignItems: 'center', gap: '5px', color: '#10b981', fontWeight: 'bold', fontSize: '0.75rem' }}>
                        <span style={{ width: '8px', height: '8px', backgroundColor: '#10b981', borderRadius: '50%' }}></span> Activo
                      </span>
                    </td>
                    <td style={{ padding: '1rem', textAlign: 'right', display: 'flex', gap: '0.5rem', justifyContent: 'flex-end', alignItems: 'center' }}>
                      <button 
                        onClick={() => { setEditingUser(u); setShowUserForm(true); }}
                        style={{ background: 'none', border: 'none', color: '#6366f1', cursor: 'pointer', fontSize: '1.1rem' }}
                        title="Editar Datos"
                      >
                        ✏️
                      </button>
                      <button 
                        onClick={() => handleDeleteUser(u.id)}
                        style={{ background: 'none', border: 'none', color: '#ef4444', cursor: 'pointer', fontSize: '1.1rem' }}
                        title="Eliminar Acceso"
                      >
                        🗑️
                      </button>
                    </td>
                  </tr>
                )) : (
                  <tr>
                    <td colSpan="4" style={{ padding: '2rem', textAlign: 'center', color: 'var(--text-muted)' }}>No hay usuarios registrados aparte de tu sesión actual.</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>

          {showUserForm && (
            <div className="modal-overlay" style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, backgroundColor: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
              <div className="card" style={{ maxWidth: '450px', width: '90%', padding: '2rem' }}>
                <h3 style={{ marginBottom: '1.5rem' }}>{editingUser ? '✏️ Modificar Colaborador' : '➕ Registrar Nuevo Colaborador'}</h3>
                <form onSubmit={async (e) => {
                  e.preventDefault();
                  const nombre = e.target.nombre.value.trim();
                  const email = e.target.email.value.trim().toLowerCase();
                  const password = e.target.password.value;
                  const rol = e.target.rol.value;
                  try {
                    // MIGRACIÓN/CREACIÓN AUTOMÁTICA EN GOOGLE (FIREBASE AUTH)
                    // Usamos una app secundaria para no cerrar la sesión del admin actual
                    try {
                      const secondaryApp = initializeSecondaryApp(firebaseConfig, "SecondaryRegistration");
                      const secondaryAuth = getSecondaryAuth(secondaryApp);
                      await createUserWithEmailAndPassword(secondaryAuth, email, password);
                      await signSecondaryOut(secondaryAuth);
                      // Nota: El deleteApp no es estrictamente necesario aquí pero limpia recursos
                    } catch (authErr) {
                      // Si el usuario ya existe en Auth, lo ignoramos y seguimos con Firestore
                      console.log("Aviso: Usuario ya existía en Auth o error secundario:", authErr.message);
                    }

                    if (editingUser) {
                      await updateDoc(doc(db, "usuarios", editingUser.id), { nombre, email, password, rol, updatedAt: new Date() });
                      alert("Usuario actualizado con éxito en todo el sistema.");
                    } else {
                      await addDoc(collection(db, "usuarios"), { nombre, email, password, rol, createdAt: new Date() });
                      alert("Usuario registrado con éxito. ¡Ya puede ingresar!");
                    }
                    setShowUserForm(false);
                    setEditingUser(null);
                  } catch (err) {
                    alert("Error: " + err.message);
                  }
                }}>
                  <div style={{ marginBottom: '1rem' }}>
                    <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 'bold', marginBottom: '0.5rem' }}>Nombre Completo</label>
                    <input name="nombre" type="text" className="form-control" required defaultValue={editingUser?.nombre || ''} placeholder="Nombre del colaborador" style={{ width: '100%', padding: '0.6rem', borderRadius: '6px', border: '1px solid #d1d5db' }} />
                  </div>
                  <div style={{ marginBottom: '1rem' }}>
                    <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 'bold', marginBottom: '0.5rem' }}>Correo Electrónico</label>
                    <input name="email" type="email" className="form-control" required defaultValue={editingUser?.email || ''} placeholder="ejemplo@empresa.com" style={{ width: '100%', padding: '0.6rem', borderRadius: '6px', border: '1px solid #d1d5db' }} />
                  </div>
                  <div style={{ marginBottom: '1rem' }}>
                    <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 'bold', marginBottom: '0.5rem' }}>Contraseña</label>
                    <input name="password" type="password" className="form-control" required defaultValue={editingUser?.password || ''} placeholder="••••••••" style={{ width: '100%', padding: '0.6rem', borderRadius: '6px', border: '1px solid #d1d5db' }} />
                  </div>
                  <div style={{ marginBottom: '1.5rem' }}>
                    <label style={{ display: 'block', fontSize: '0.85rem', fontWeight: 'bold', marginBottom: '0.5rem' }}>Rol del Sistema</label>
                    <select name="rol" className="form-control" defaultValue={editingUser?.rol || 'Consultor'} style={{ width: '100%', padding: '0.6rem', borderRadius: '6px', border: '1px solid #d1d5db' }}>
                      <option value="Consultor">Consultor (Solo Lectura)</option>
                      <option value="Administrador">Administrador (Control Total)</option>
                    </select>
                  </div>
                  <div style={{ display: 'flex', gap: '1rem', justifyContent: 'flex-end' }}>
                    <button type="button" className="btn btn-slate" onClick={() => { setShowUserForm(false); setEditingUser(null); }}>Cancelar</button>
                    <button type="submit" className="btn" style={{ backgroundColor: '#2563eb', color: 'white', padding: '0.6rem 1.5rem', fontWeight: 'bold', borderRadius: '6px', border: 'none', cursor: 'pointer' }}>
                      {editingUser ? 'Guardar Cambios' : 'Registrar Usuario'}
                    </button>
                  </div>
                </form>
              </div>
            </div>
          )}
        </div>
      )}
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
  const [lateInvoicesModal, setLateInvoicesModal] = useState(null);

  const parseExcelDate = (val) => {
    if (!val) return null;
    if (val instanceof Date) return val;
    if (typeof val === 'number') {
      // Conversión UTC pura
      const date = new Date(Math.round((val - 25569) * 86400 * 1000));
      return new Date(date.getUTCFullYear(), date.getUTCMonth(), 1);
    }
    const d = new Date(val);
    if (isNaN(d.getTime())) return null;
    // Si es un string ISO (YYYY-MM-DD), d.getUTCMonth() nos dará el mes real
    return d;
  };

  const isRealDate = (val) => {
    if (!val || val === '-' || String(val).trim() === '') return false;
    const d = parseExcelDate(val);
    return d && !isNaN(d.getTime()) && d.getFullYear() > 1900;
  };

  useEffect(() => {
    const id = normalizeProjectID(projectID);
    if (!id) return;

    const unsubPres = onSnapshot(doc(db, "presupuesto_data", id), (s) => setPresupuestoData(s.exists() ? s.data().items : []), (err) => console.error(err));
    const unsubCosts = onSnapshot(doc(db, "costos_proyectos", id), (s) => setCostsData(s.exists() ? s.data().items : []), (err) => console.error(err));
    const unsubFact = onSnapshot(doc(db, "facturas", id), (s) => setIngresosData(s.exists() ? s.data().items : []), (err) => console.error(err));
    const unsubPlan = onSnapshot(doc(db, "planillaje", id), (s) => setPlanillajeData(s.exists() ? s.data().items : []), (err) => console.error(err));
    const unsubSettings = onSnapshot(doc(db, "presupuesto_settings", id), (s) => setPresupuestoSettings(s.exists() ? s.data() : null), (err) => console.error(err));

    return () => {
      unsubPres(); unsubCosts(); unsubFact(); unsubPlan(); unsubSettings();
    };
  }, [projectID]);

  // Cálculos Globales para Análisis
  const totalPresupuesto = presupuestoData.filter(r => r.Partida === 'INGRESOS').reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);
  const totalCostos = costosData.reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);
  const totalIngresos = ingresosData.filter(f => {
    const st = String(f['Estado F.'] || '').toLowerCase();
    const hasPago = isRealDate(f['Fecha Pago']);
    return !st.includes('anulad') && !st.includes('revers') && (hasPago || st.includes('cobrad') || st.includes('pagad'));
  }).reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);


  const totalEmitidasGlobal = ingresosData.filter(f => {
    const st = String(f['Estado F.'] || '').toLowerCase();
    const hasPago = isRealDate(f['Fecha Pago']);
    return !st.includes('anulad') && !st.includes('revers') && !hasPago && st.includes('emitid');
  }).reduce((acc, curr) => acc + (parseFloat(String(curr.Monto || 0).replace(/[^0-9.-]+/g,"")) || 0), 0);

  const margen = totalIngresos - totalCostos;
  const rentabilidad = totalIngresos > 0 ? (margen / totalIngresos) * 100 : 0;

  // --- LÓGICA DE COMPARACIÓN MENSUAL (BUDGET VS ACTUAL) ---
  const monthlyComparison = [];
  if (presupuestoSettings) {
    const { plazo, mesInicio, anioInicio } = presupuestoSettings;
    
    // Calculamos el rango real necesario (presupuesto + datos reales)
    const allDates = [
      ...presupuestoData.map(r => parseExcelDate(r.Fecha)),
      ...costosData.map(r => parseExcelDate(r.Fecha || r['Fecha'])),
      ...ingresosData.map(f => isRealDate(f['Fecha Pago']) ? parseExcelDate(f['Fecha Pago']) : null)
    ].filter(d => d instanceof Date && !isNaN(d.getTime()));

    let maxDate = new Date(anioInicio, mesInicio + plazo - 1, 1);
    if (allDates.length > 0) {
      const dataMax = new Date(Math.max(...allDates.map(d => d.getTime())));
      if (dataMax > maxDate) maxDate = dataMax;
    }

    const startMonth = mesInicio;
    const startYear = anioInicio;
    
    // Calculamos cuántos meses hay desde el inicio hasta la fecha máxima detectada
    const totalMonths = (maxDate.getFullYear() - startYear) * 12 + (maxDate.getMonth() - startMonth) + 1;

    for (let i = 0; i < totalMonths; i++) {
      const d = new Date(startYear, startMonth + i, 1);
      const mLabel = d.toLocaleString('es-ES', { month: 'short', year: 'numeric' });

      // Categorías oficiales de costos para filtrar filas fantasma
      const officialCostLabels = [
        'REMUNERACIONES (SALARIOS Y JORNALES)',
        'EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)',
        'EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)',
        'SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)',
        'TRANSPORTE',
        'COMBUSTIBLES Y LUBRICANTES',
        'MATERIALES',
        'VARIOS'
      ];

      // Función auxiliar para obtener valor del presupuesto (soporta Fecha plana o Matriz de meses)
      const getBudgetVal = (row, targetDate) => {
        // 1. Caso Fecha Plana (columna 'Fecha')
        const rd = parseExcelDate(row.Fecha);
        if (rd && rd.getMonth() === targetDate.getMonth() && rd.getFullYear() === targetDate.getFullYear()) {
          return parseFloat(String(row.Monto).replace(/[^0-9.-]+/g,"")) || 0;
        }
        // 2. Caso Matriz (meses como columnas: "AGO 2025", "SEPT 2025")
        const mNames = ['ENE','FEB','MAR','ABR','MAY','JUN','JUL','AGO','SEPT','OCT','NOV','DIC'];
        const mShort = mNames[targetDate.getMonth()];
        const year = targetDate.getFullYear().toString();
        
        const colKey = Object.keys(row).find(k => {
          const uk = String(k).toUpperCase();
          // Buscamos que incluya el mes (ej: AGO) y el año (ej: 2025)
          return (uk.includes(mShort) || (mShort === 'SEPT' && uk.includes('SEP'))) && uk.includes(year);
        });
        
        return colKey ? (parseFloat(String(row[colKey]).replace(/[^0-9.-]+/g,"")) || 0) : 0;
      };

      // --- CÁLCULO DE VALORES MENSUALES ---
      const budgetCostForMonth = presupuestoData
        .filter(r => officialCostLabels.includes(r.Partida))
        .reduce((sum, r) => {
          const rd = parseExcelDate(r.Fecha);
          if (rd && rd.getUTCMonth() === d.getMonth() && rd.getUTCFullYear() === d.getFullYear()) {
            return sum + (parseFloat(String(r.Monto).replace(/[^0-9.-]+/g,"")) || 0);
          }
          return sum;
        }, 0);

      const budgetIncomeForMonth = presupuestoData
        .filter(r => r.Partida === 'INGRESOS')
        .reduce((sum, r) => {
          const rd = parseExcelDate(r.Fecha);
          if (rd && rd.getUTCMonth() === d.getMonth() && rd.getUTCFullYear() === d.getFullYear()) {
            return sum + (parseFloat(String(r.Monto).replace(/[^0-9.-]+/g,"")) || 0);
          }
          return sum;
        }, 0);

      // Costo Real: Usamos una comparación más robusta de Mes/Año
      const costRealForMonth = costosData.reduce((sum, r) => {
        const rd = parseExcelDate(r.Fecha || r['Fecha']);
        if (rd && (rd.getUTCMonth() === d.getMonth() || rd.getMonth() === d.getMonth()) && (rd.getUTCFullYear() === d.getFullYear() || rd.getFullYear() === d.getFullYear())) {
          return sum + (parseFloat(r.Monto || r['Monto']) || 0);
        }
        return sum;
      }, 0);

      // Ingreso Real
      const incomeRealForMonth = ingresosData.reduce((sum, f) => {
        const hasPago = isRealDate(f['Fecha Pago']);
        const rd = hasPago ? parseExcelDate(f['Fecha Pago']) : null;
        const st = String(f['Estado F.'] || '').toLowerCase();
        const isValid = !st.includes('anulad') && !st.includes('revers') && (hasPago || st.includes('cobrad') || st.includes('pagad'));
        
        if (rd && isValid && (rd.getUTCMonth() === d.getMonth() || rd.getMonth() === d.getMonth()) && (rd.getUTCFullYear() === d.getFullYear() || rd.getFullYear() === d.getFullYear())) {
          return sum + (parseFloat(String(f.Monto).replace(/[^0-9.-]+/g,"")) || 0);
        }
        return sum;
      }, 0);

      // Ingreso Emitido
      const incomeIssuedForMonth = ingresosData.reduce((sum, f) => {
        const rd = parseExcelDate(f['Emisión']);
        const st = String(f['Estado F.'] || '').toLowerCase();
        const hasPago = isRealDate(f['Fecha Pago']);
        const isPendingIssued = !st.includes('anulad') && !st.includes('revers') && !hasPago && st.includes('emitid');
        
        if (rd && isPendingIssued && (rd.getUTCMonth() === d.getMonth() || rd.getMonth() === d.getMonth()) && (rd.getUTCFullYear() === d.getFullYear() || rd.getFullYear() === d.getFullYear())) {
          return sum + (parseFloat(String(f.Monto).replace(/[^0-9.-]+/g,"")) || 0);
        }
        return sum;
      }, 0);

      monthlyComparison.push({ 
        label: mLabel, 
        budgetCost: budgetCostForMonth, 
        costReal: costRealForMonth, 
        budgetIncome: budgetIncomeForMonth, 
        incomeReal: incomeRealForMonth,
        incomeIssued: incomeIssuedForMonth
      });
    }
  }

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
        // Categorías oficiales de costos
        const officialCostLabels = [
          'REMUNERACIONES (SALARIOS Y JORNALES)',
          'EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)',
          'EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)',
          'SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)',
          'TRANSPORTE',
          'COMBUSTIBLES Y LUBRICANTES',
          'MATERIALES',
          'VARIOS'
        ];

        const totalBudgetIncome = presupuestoData.filter(r => r.Partida === 'INGRESOS').reduce((acc, curr) => acc + (parseFloat(String(curr.Monto).replace(/[^0-9.-]+/g,"")) || 0), 0);
        const totalBudgetCost = presupuestoData.filter(r => officialCostLabels.includes(r.Partida)).reduce((acc, curr) => acc + (parseFloat(String(curr.Monto).replace(/[^0-9.-]+/g,"")) || 0), 0);
        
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
              <h3 style={{ marginBottom: '1.5rem' }}>📊 Tabla de Cumplimiento</h3>
              <div className="table-container" style={{ maxHeight: '350px', overflowY: 'auto' }}>
                <table style={{ width: '100%', fontSize: '0.8rem' }}>
                  <thead style={{ backgroundColor: '#f8fafc', position: 'sticky', top: 0 }}>
                    <tr>
                      <th style={{ padding: '0.8rem' }}>MES</th>
                      <th style={{ padding: '0.8rem', textAlign: 'right' }}>PLAN</th>
                      <th style={{ padding: '0.8rem', textAlign: 'right' }}>REAL</th>
                      <th style={{ padding: '0.8rem', textAlign: 'right' }}>VAR.</th>
                    </tr>
                  </thead>
                  <tbody>
                    {monthlyComparison.map((m, i) => {
                      const varPerc = m.budgetCost > 0 ? ((m.costReal / m.budgetCost) * 100) : 0;
                      const diff = m.budgetCost - m.costReal;
                      return (
                        <tr key={i} style={{ borderBottom: '1px solid #f1f5f9' }}>
                          <td style={{ padding: '0.8rem', fontWeight: 'bold' }}>{m.label}</td>
                          <td style={{ padding: '0.8rem', textAlign: 'right' }}>${m.budgetCost.toLocaleString()}</td>
                          <td style={{ padding: '0.8rem', textAlign: 'right' }}>${m.costReal.toLocaleString()}</td>
                          <td style={{ padding: '0.8rem', textAlign: 'right', color: diff < 0 ? '#ef4444' : '#10b981', fontWeight: 'bold' }}>
                            {varPerc.toFixed(0)}%
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>



          {/* SECCIÓN DE COMPARATIVA INTEGRAL (CURVAS S) */}
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(500px, 1fr))', gap: '1.5rem' }}>
            
            {/* GRÁFICA 1: COMPARATIVA DE INGRESOS */}
            <div className="card" style={{ padding: '2rem', display: 'flex', flexDirection: 'column' }}>
              <h3 style={{ marginBottom: '1rem', display: 'flex', alignItems: 'center', gap: '0.75rem' }}>
                📈 Comparativa de Ingresos (Acumulado)
                <span style={{ fontSize: '0.7rem', fontWeight: 'normal', color: '#10b981', marginLeft: 'auto', backgroundColor: '#dcfce7', padding: '2px 10px', borderRadius: '10px' }}>
                  Ingresos Imagen 1 vs 2
                </span>
              </h3>
              <p style={{ fontSize: '0.8rem', color: 'var(--text-muted)', marginBottom: '1.5rem' }}>
                Proyección de Ingresos (Imagen 1) vs. Facturación Real (Imagen 2).
              </p>
              <div style={{ height: '350px', marginBottom: '1.5rem' }}>
                {(() => {
                  let accBudget = 0;
                  let accReal = 0;
                  const cumulativeData = monthlyComparison.map(m => {
                    accBudget += m.budgetIncome;
                    accReal += m.incomeReal;
                    return { label: m.label, budget: accBudget, real: accReal };
                  });

                  return (
                    <Line 
                      data={{
                        labels: cumulativeData.map(d => d.label),
                        datasets: [
                          {
                            label: 'Proyectado (Imagen 1)',
                            data: cumulativeData.map(d => d.budget),
                            borderColor: '#8b5cf6',
                            backgroundColor: 'rgba(139, 92, 246, 0.05)',
                            borderWidth: 3,
                            pointRadius: 3,
                            tension: 0.4,
                            fill: true
                          },
                          {
                            label: 'Real Facturado (Imagen 2)',
                            data: cumulativeData.map(d => d.real),
                            borderColor: '#10b981',
                            backgroundColor: 'rgba(16, 185, 129, 0.05)',
                            borderWidth: 3,
                            pointRadius: 3,
                            tension: 0.4,
                            fill: true
                          }
                        ]
                      }}
                      options={{
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                          legend: { position: 'top', labels: { boxWidth: 12, font: { size: 10 } } },
                          tooltip: { callbacks: { label: (ctx) => `${ctx.dataset.label}: $${ctx.raw.toLocaleString()}` } }
                        },
                        scales: {
                          y: { beginAtZero: true, ticks: { font: { size: 10 }, callback: (v) => '$' + v.toLocaleString() } },
                          x: { ticks: { font: { size: 10 } }, grid: { display: false } }
                        }
                      }}
                    />
                  );
                })()}
              </div>

              {/* Caja de Diagnóstico Predictivo de Ingresos */}
              <div style={{ 
                padding: '1.5rem', borderLeft: '5px solid #10b981', backgroundColor: '#f0fdf4', 
                borderRadius: '12px', marginTop: 'auto', boxShadow: '0 2px 4px rgba(0,0,0,0.02)' 
              }}>
                <h4 style={{ color: '#166534', fontSize: '1rem', marginBottom: '1rem', display: 'flex', alignItems: 'center', gap: '0.6rem' }}>
                  🎯 Análisis de Anticipación: Flujo de Caja al Cierre
                </h4>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '0.8rem' }}>
                  {(() => {
                    let totalPlan = 0, totalReal = 0, firstDelay = null, majorGap = 0, majorGapMonth = "";
                    monthlyComparison.forEach(m => {
                      totalPlan += m.budgetIncome; totalReal += m.incomeReal;
                      if (m.budgetIncome > 0 && m.incomeReal === 0 && !firstDelay) firstDelay = m.label;
                      const gap = m.budgetIncome - m.incomeReal;
                      if (gap > majorGap) { majorGap = gap; majorGapMonth = m.label; }
                    });

                    const executionRate = totalPlan > 0 ? (totalReal / totalPlan) : 1;
                    const isAtRisk = executionRate < 0.85;

                    return (
                      <>
                        <div style={{ display: 'flex', gap: '0.5rem', fontSize: '0.85rem', color: '#15803d' }}>
                          <span style={{ fontWeight: 'bold', minWidth: '110px' }}>📍 Observación:</span>
                          <span>{firstDelay ? `Desfase temporal detectado desde **${firstDelay}**. Se está acumulando un retraso en la materialización de los hitos de cobro.` : "El cronograma de ingresos se mantiene alineado con la planificación inicial."}</span>
                        </div>
                        <div style={{ display: 'flex', gap: '0.5rem', fontSize: '0.85rem', color: isAtRisk ? '#ef4444' : '#15803d' }}>
                          <span style={{ fontWeight: 'bold', minWidth: '110px' }}>⚠️ Riesgo Cierre:</span>
                          <span>{isAtRisk ? `Al ritmo actual (${(executionRate * 100).toFixed(0)}%), el proyecto cerrará con una tensión de liquidez significativa, dificultando la liberación de garantías y pagos finales.` : "La tendencia indica un cierre con flujo de caja saludable y suficiente para la liquidación final."}</span>
                        </div>
                        <div style={{ display: 'flex', gap: '0.5rem', fontSize: '0.85rem', color: '#166534', backgroundColor: 'rgba(255,255,255,0.5)', padding: '0.5rem', borderRadius: '6px', marginTop: '0.2rem' }}>
                          <span style={{ fontWeight: 'bold', minWidth: '110px' }}>💡 Acción Sugerida:</span>
                          <span>{isAtRisk ? `Priorizar la gestión de cobro en **${majorGapMonth}** para recuperar el gap de **$${majorGap.toLocaleString()}** antes de la fase de entrega final.` : "Mantener el monitoreo de los próximos hitos para asegurar que no se pierda la inercia de cobro positiva."}</span>
                        </div>
                      </>
                    );
                  })()}
                </div>
              </div>
            </div>

            {/* GRÁFICA 2: COMPARATIVA DE COSTOS */}
            <div className="card" style={{ padding: '2rem', display: 'flex', flexDirection: 'column' }}>
              <h3 style={{ marginBottom: '1rem', display: 'flex', alignItems: 'center', gap: '0.75rem' }}>
                📉 Comparativa de Costos (Acumulado)
                <span style={{ fontSize: '0.7rem', fontWeight: 'normal', color: '#ef4444', marginLeft: 'auto', backgroundColor: '#fef2f2', padding: '2px 10px', borderRadius: '10px' }}>
                  Costos Imagen 1 vs 2
                </span>
              </h3>
              <p style={{ fontSize: '0.8rem', color: 'var(--text-muted)', marginBottom: '1.5rem' }}>
                Control de Costos Proyectados (Imagen 1) vs. Detalle de Gastos Reales (Imagen 2).
              </p>
              <div style={{ height: '350px', marginBottom: '1.5rem' }}>
                {(() => {
                  let accBudget = 0;
                  let accReal = 0;
                  const cumulativeData = monthlyComparison.map(m => {
                    accBudget += m.budgetCost;
                    accReal += m.costReal;
                    return { label: m.label, budget: accBudget, real: accReal };
                  });

                  return (
                    <Line 
                      data={{
                        labels: cumulativeData.map(d => d.label),
                        datasets: [
                          {
                            label: 'Proyectado (Imagen 1)',
                            data: cumulativeData.map(d => d.budget),
                            borderColor: '#3b82f6',
                            backgroundColor: 'rgba(59, 130, 246, 0.05)',
                            borderWidth: 3,
                            pointRadius: 3,
                            tension: 0.4,
                            fill: true
                          },
                          {
                            label: 'Real Ejecutado (Imagen 2)',
                            data: cumulativeData.map(d => d.real),
                            borderColor: '#ef4444',
                            backgroundColor: 'rgba(239, 68, 68, 0.05)',
                            borderWidth: 3,
                            pointRadius: 3,
                            tension: 0.4,
                            fill: true
                          }
                        ]
                      }}
                      options={{
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                          legend: { position: 'top', labels: { boxWidth: 12, font: { size: 10 } } },
                          tooltip: { callbacks: { label: (ctx) => `${ctx.dataset.label}: $${ctx.raw.toLocaleString()}` } }
                        },
                        scales: {
                          y: { beginAtZero: true, ticks: { font: { size: 10 }, callback: (v) => '$' + v.toLocaleString() } },
                          x: { ticks: { font: { size: 10 } }, grid: { display: false } }
                        }
                      }}
                    />
                  );
                })()}
              </div>

              {/* Caja de Diagnóstico Predictivo de Costos */}
              <div style={{ 
                padding: '1.5rem', borderLeft: '5px solid #ef4444', backgroundColor: '#fef2f2', 
                borderRadius: '12px', marginTop: 'auto', boxShadow: '0 2px 4px rgba(0,0,0,0.02)' 
              }}>
                <h4 style={{ color: '#991b1b', fontSize: '1rem', marginBottom: '1rem', display: 'flex', alignItems: 'center', gap: '0.6rem' }}>
                  🔍 Análisis de Anticipación: Eficiencia al Cierre
                </h4>
                <div style={{ display: 'flex', flexDirection: 'column', gap: '0.8rem' }}>
                  {(() => {
                    let totalPlan = 0, totalReal = 0, overMonth = null;
                    monthlyComparison.forEach(m => {
                      totalPlan += m.budgetCost; totalReal += m.costReal;
                      if (m.costReal > m.budgetCost && !overMonth) overMonth = m.label;
                    });

                    const costVariation = totalPlan > 0 ? (totalReal / totalPlan) : 1;
                    const isErodingMargin = costVariation > 1.05;

                    return (
                      <>
                        <div style={{ display: 'flex', gap: '0.5rem', fontSize: '0.85rem', color: '#b91c1c' }}>
                          <span style={{ fontWeight: 'bold', minWidth: '110px' }}>📍 Observación:</span>
                          <span>{totalReal > totalPlan ? `Se detecta una desviación acumulada de **$${(totalReal - totalPlan).toLocaleString()}** sobre el presupuesto base.` : "La ejecución de costos se mantiene dentro de los límites de tolerancia presupuestaria."}</span>
                        </div>
                        <div style={{ display: 'flex', gap: '0.5rem', fontSize: '0.85rem', color: isErodingMargin ? '#ef4444' : '#b91c1c' }}>
                          <span style={{ fontWeight: 'bold', minWidth: '110px' }}>⚠️ Riesgo Cierre:</span>
                          <span>{isErodingMargin ? `El margen de utilidad neta está siendo erosionado. Si no se corrigen los sobrecostos detectados en **${overMonth || 'meses previos'}**, el proyecto cerrará por debajo de la rentabilidad mínima.` : "La eficiencia operativa actual asegura un cierre alineado con el margen de beneficio esperado."}</span>
                        </div>
                        <div style={{ display: 'flex', gap: '0.5rem', fontSize: '0.85rem', color: '#991b1b', backgroundColor: 'rgba(255,255,255,0.5)', padding: '0.5rem', borderRadius: '6px', marginTop: '0.2rem' }}>
                          <span style={{ fontWeight: 'bold', minWidth: '110px' }}>💡 Acción Sugerida:</span>
                          <span>{isErodingMargin ? "Auditar las partidas con mayor desviación y renegociar con proveedores antes de la etapa de cierre definitivo." : "Continuar con el control estricto de egresos para proteger el ahorro generado hasta la fecha."}</span>
                        </div>
                      </>
                    );
                  })()}
                </div>
              </div>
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

    </div>
  );
};


const ProyectoManualFormModal = ({ onClose, onSave }) => {
  const [formData, setFormData] = useState({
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
          <h2 style={{ color: 'var(--text-dark)', margin: 0, fontSize: '1.4rem' }}>✨ Carga Manual de Proyecto</h2>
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
  { id: 'remuneraciones', label: 'REMUNERACIONES (SALARIOS Y JORNALES)', pago: 'MES' },
  { id: 'equipo_propio', label: 'EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)', pago: 'MES' },
  { id: 'equipo_alquilado', label: 'EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)', pago: '90D' },
  { id: 'subcontratos', label: 'SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)', pago: '90D' },
  { id: 'transporte', label: 'TRANSPORTE', pago: '30D' },
  { id: 'combustibles', label: 'COMBUSTIBLES Y LUBRICANTES', pago: 'MES' },
  { id: 'materiales', label: 'MATERIALES', pago: '90D' },
  { id: 'varios', label: 'VARIOS', pago: 'MES' }
];

const INGRESOS_ROWS = [
  { id: 'ingresos', label: 'INGRESOS', pago: '30D' }
];

const Presupuesto = () => (
  <div className="card">
    <p>Por favor, selecciona un proyecto para ver su presupuesto específico.</p>
  </div>
);

const CalendarBoard = ({ selectedDate, onSelectDate, planillasData = [] }) => {
  const [currentDate, setCurrentDate] = useState(selectedDate || new Date());
  const year = currentDate.getFullYear();
  const month = currentDate.getMonth();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const firstDayOfMonth = new Date(year, month, 1).getDay();

  const dayStats = planillasData.reduce((acc, p) => {
    const dateStr = p['Fecha'] || p['F. Inicio'] || p['Emisión'] || p['EMISIÓN'];
    if (!dateStr) return acc;
    const d = new Date(dateStr);
    if (d && !isNaN(d.getTime()) && d.getFullYear() === year && d.getMonth() === month) {
      const day = d.getDate();
      const monto = parseFloat(String(p['Monto'] || p['Monto Planilla'] || '0').replace(/[^0-9.-]+/g,"")) || 0;
      acc[day] = (acc[day] || 0) + monto;
    }
    return acc;
  }, {});

  const daysArray = Array.from({ length: firstDayOfMonth }, () => null).concat(Array.from({ length: daysInMonth }, (_, i) => i + 1));
  const months = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

  return (
    <div style={{ width: '100%', maxWidth: '450px' }} className="card">
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1rem' }}>
        <button onClick={() => setCurrentDate(new Date(year, month - 1, 1))} className="btn btn-slate">⬅️</button>
        <span style={{ fontWeight: 'bold' }}>{months[month]} {year}</span>
        <button onClick={() => setCurrentDate(new Date(year, month + 1, 1))} className="btn btn-slate">➡️</button>
      </div>
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(7, 1fr)', gap: '0.3rem' }}>
        {['D', 'L', 'M', 'M', 'J', 'V', 'S'].map(d => <div key={d} style={{ textAlign: 'center', fontSize: '0.8rem', fontWeight: 'bold', color: '#64748b' }}>{d}</div>)}
        {daysArray.map((day, idx) => day ? (
          <div key={idx} onClick={() => onSelectDate && onSelectDate(new Date(year, month, day))} style={{ 
            padding: '0.5rem', border: '1px solid #e2e8f0', borderRadius: '6px', textAlign: 'center', cursor: 'pointer',
            backgroundColor: dayStats[day] ? '#f0fdf4' : '#fff',
            borderColor: dayStats[day] ? '#10b981' : '#e2e8f0'
          }}>
            <div style={{ fontSize: '0.9rem', fontWeight: 'bold' }}>{day}</div>
            {dayStats[day] > 0 && <div style={{ fontSize: '0.6rem', color: '#10b981' }}>${dayStats[day].toLocaleString()}</div>}
          </div>
        ) : <div key={idx} />)}
      </div>
    </div>
  );
};

const TimelineChart = ({ dataList = [], valueKey = 'Monto', dateKey = 'Fecha', labelPrefix = 'Monto' }) => {
  if (!dataList || dataList.length === 0) return <div className="card" style={{ height: '350px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>📊 Sin datos para graficar</div>;
  
  // Agrupar por mes/año
  const groups = dataList.reduce((acc, d) => {
    const date = new Date(d[dateKey] || d['Fecha'] || d['F. Inicio'] || d['Emisión']);
    if (isNaN(date.getTime())) return acc;
    const key = `${date.getMonth() + 1}/${date.getFullYear()}`;
    acc[key] = (acc[key] || 0) + (parseFloat(String(d[valueKey] || d['Monto Planilla'] || '0').replace(/[^0-9.-]+/g,"")) || 0);
    return acc;
  }, {});

  const labels = Object.keys(groups);
  const values = Object.values(groups);

  return (
    <div className="card" style={{ height: '350px', flex: 1 }}>
      <Bar 
        data={{ 
          labels, 
          datasets: [{ 
            label: labelPrefix, 
            data: values, 
            backgroundColor: '#3b82f6',
            borderRadius: 6
          }] 
        }} 
        options={{ 
          responsive: true, 
          maintainAspectRatio: false,
          plugins: { legend: { display: false } }
        }} 
      />
    </div>
  );
};


const CostosDetalle = ({ projectID }) => {
  const [costosData, setCostosData] = useState([]);
  const [showManualForm, setShowManualForm] = useState(false);
  const [filterClasificacion, setFilterClasificacion] = useState('');
  const [filterCuenta, setFilterCuenta] = useState('');
  const [filterLinea, setFilterLinea] = useState('');
  const [filterCentro, setFilterCentro] = useState('');
  const [filterMes, setFilterMes] = useState('');
  const [filterAnio, setFilterAnio] = useState('');
  const [selectedDate, setSelectedDate] = useState(null);

  useEffect(() => {
    if (!projectID) return;
    const unsub = onSnapshot(doc(db, "costos_proyectos", projectID), (s) => setCostosData(s.exists() ? s.data().items : []));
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

      // Limpiar filas basura (ej. "Filtros aplicados" o "Total") que vienen del reporte de Excel
      // Estas filas no tienen una fecha válida de transacción.
      const cleanData = data.filter(row => 
        row['Fecha'] && 
        String(row['Fecha']).trim() !== '' && 
        String(row['Fecha']).trim() !== '-'
      );

      try {
        await setDoc(doc(db, "costos_proyectos", projectID), { items: cleanData });
        alert(`✅ ${cleanData.length} registros de costos sincronizados en la nube.`);
      } catch (e) {
        console.error(e);
        alert("Error al sincronizar con Firebase.");
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleClearAll = async () => {
    if (!window.confirm("⚠️ ¿Estás seguro de que deseas eliminar TODOS los registros de COSTOS?")) return;
    try {
      await deleteDoc(doc(db, "costos_proyectos", projectID));
      setCostosData([]);
      alert("✅ Datos de costos eliminados de la nube.");
    } catch (e) {
      console.error(e);
      alert("Error al eliminar de Firebase.");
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
         const storageKey = projectID ? `costos_data_${projectID}` : `costos_data`;
         const updated = [...costosData, newData];
         await localforage.setItem(storageKey, updated);
         setCostosData(updated);
         setShowManualForm(false);
         alert('Costo registrado exitosamente');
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
    const currentID = selectedProject['Código Proyecto'] || selectedProject['CÓDIGO PROYECTO'];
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
  const colors = ['#0ea5e9', '#8b5cf6', '#f59e0b', '#10b981', '#ef4444', '#6366f1', '#ec4899', '#f97316'];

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

const EditableCell = ({ initialValue, onSave }) => {
  const [tempValue, setTempValue] = useState(initialValue);
  useEffect(() => { setTempValue(initialValue); }, [initialValue]);
  return (
    <input 
      type="text" 
      inputMode="decimal"
      className="modern-input" 
      style={{ textAlign: 'right', marginBottom: 0, fontSize: '0.85rem' }} 
      value={tempValue}
      onFocus={e => e.target.select()}
      onChange={e => setTempValue(e.target.value.replace(/[^0-9.,-]/g, ''))}
      onBlur={() => { if (tempValue !== initialValue) onSave(tempValue); }}
      onKeyDown={e => { if (e.key === 'Enter') e.target.blur(); }}
    />
  );
};

const PresupuestoDetalle = ({ projectID }) => {
  const [presupuestoData, setPresupuestoData] = useState([]);
  const [isLoaded, setIsLoaded] = useState(false);
  const [plazo, setPlazo] = useState(12);
  const [mesInicio, setMesInicio] = useState(new Date().getMonth());
  const [anioInicio, setAnioInicio] = useState(new Date().getFullYear());
  const [costoFin, setCostoFin] = useState(1.5);
  const [tRate, setTRate] = useState(10);
  const [localMatrix, setLocalMatrix] = useState({});

  const COSTOS_ROWS = [
    { id: 'remuneraciones', label: 'REMUNERACIONES (SALARIOS Y JORNALES)', pago: 'MES' },
    { id: 'equipo_propio', label: 'EQUIPO PROPIO (PROVISIÓN DE COSTOS + REPUESTOS)', pago: 'MES' },
    { id: 'equipo_alquilado', label: 'EQUIPOS ALQUILADOS (INCLUYE REPUESTOS)', pago: '90D' },
    { id: 'subcontratos', label: 'SUBCONTRATOS (EXCEPTO EQUIPOS Y TRANSPORTE)', pago: '90D' },
    { id: 'transporte', label: 'TRANSPORTE', pago: '30D' },
    { id: 'combustibles', label: 'COMBUSTIBLES Y LUBRICANTES', pago: 'MES' },
    { id: 'materiales', label: 'MATERIALES', pago: '90D' },
    { id: 'varios', label: 'VARIOS', pago: 'MES' }
  ];

  useEffect(() => {
    const id = normalizeProjectID(projectID);
    if (!id || id === 'TEMP') return;

    const unsubData = onSnapshot(doc(db, "presupuesto_data", id), (docSnap) => {
      if (docSnap.exists()) {
        const data = docSnap.data().items || [];
        setPresupuestoData(data);
        const matrix = {};
        data.forEach(row => {
          if (row.Fecha) {
            const [y, m] = row.Fecha.split('-').map(Number);
            const k = `${normalizeProjectID(row.Partida)}_${y}_${m-1}`;
            matrix[k] = (matrix[k] || 0) + (parseFloat(row.Monto) || 0);
          }
        });
        setLocalMatrix(matrix);
      } else {
        setPresupuestoData([]);
        setLocalMatrix({});
      }
      setIsLoaded(true);
    }, (err) => {
      console.error("Error PresupuestoData:", err);
      setIsLoaded(true);
    });

    const unsubSettings = onSnapshot(doc(db, "presupuesto_settings", id), (docSnap) => {
      if (docSnap.exists()) {
        const s = docSnap.data();
        if (s.plazo) setPlazo(s.plazo);
        if (s.mesInicio !== undefined) setMesInicio(s.mesInicio);
        if (s.anioInicio) setAnioInicio(s.anioInicio);
        if (s.costoFin) setCostoFin(s.costoFin);
        if (s.tRate) setTRate(s.tRate);
      }
    }, (err) => console.error("Error PresupuestoSettings:", err));

    return () => { unsubData(); unsubSettings(); };
  }, [projectID]);

  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rawData = XLSX.utils.sheet_to_json(ws, { header: 1 });
        const headerRowIdx = rawData.findIndex(row => row && row.some(cell => String(cell).toUpperCase().includes('ETAPA')));
        if (headerRowIdx === -1) { alert("No se encontró la cabecera 'ETAPA'."); return; }
        
        const dateHeaders = rawData[headerRowIdx];
        const newRecords = [];
        
        // Detección automática de configuración desde el Excel
        let detectPlazo = 0;
        let detectMes = mesInicio;
        let detectAnio = anioInicio;

        // Intentar leer Plazo de fila 6 (index 6) o similar
        const plazoRow = rawData.find(r => String(r[0]).toUpperCase().includes('PLAZO'));
        if (plazoRow) detectPlazo = parseInt(plazoRow[3]) || 0;

        const parseHeaderDate = (val) => {
          if (typeof val === 'number') {
            const date = new Date(Math.round((val - 25569) * 86400 * 1000));
            return new Date(date.getUTCFullYear(), date.getUTCMonth(), 1);
          }
          const d = new Date(val);
          return isNaN(d.getTime()) ? null : new Date(d.getFullYear(), d.getMonth(), 1);
        };

        // Identificar primera fecha para el inicio
        const firstDateCell = dateHeaders.find((c, idx) => idx >= 4 && typeof c === 'number');
        if (firstDateCell) {
           const d = parseHeaderDate(firstDateCell);
           if (d) {
             detectMes = d.getMonth();
             detectAnio = d.getFullYear();
           }
        }

        for (let i = headerRowIdx + 1; i < rawData.length; i++) {
          const row = rawData[i];
          if (!row || !row[2]) continue; // Etapa está en columna C (index 2)
          const etapa = String(row[2]).trim();
          
          // Solo procesar si coincide con nuestras filas o es INGRESO
          for (let c = 4; c < dateHeaders.length; c++) { // Montos empiezan en col 4
            const monto = parseFloat(row[c]);
            if (!isNaN(monto) && monto !== 0) {
              const d = parseHeaderDate(dateHeaders[c]);
              if (d) {
                const dateStr = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-01`;
                newRecords.push({ Partida: normalizeProjectID(etapa), Monto: monto, Fecha: dateStr, Categoría: 'Excel' });
              }
            }
          }
        }

        if (detectPlazo > 0) setPlazo(detectPlazo);
        setMesInicio(detectMes);
        setAnioInicio(detectAnio);

        await setDoc(doc(db, "presupuesto_data", projectID), { items: newRecords });
        await setDoc(doc(db, "presupuesto_settings", projectID), { 
          plazo: detectPlazo || plazo, 
          mesInicio: detectMes, 
          anioInicio: detectAnio, 
          costoFin, 
          tRate 
        });

        alert(`¡Carga masiva exitosa! ${newRecords.length} registros cargados.`);
      } catch (err) { alert("Error al procesar Excel: " + err.message); }
    };
    reader.readAsBinaryString(file);
  };

  const handleCellChange = async (etapaLabel, dObj, valStr) => {
    const normLabel = normalizeProjectID(etapaLabel);
    const normalizedVal = String(valStr).replace(',', '.');
    const val = parseFloat(normalizedVal) || 0;
    const dateStr = `${dObj.getFullYear()}-${String(dObj.getMonth() + 1).padStart(2, '0')}-01`;
    const updated = presupuestoData.filter(r => !(normalizeProjectID(r.Partida) === normLabel && r.Fecha === dateStr));
    if (val !== 0) updated.push({ Partida: normLabel, Monto: val, Fecha: dateStr, Categoría: 'Manual' });
    await setDoc(doc(db, "presupuesto_data", projectID), { items: updated });
  };

  const getCellValue = (etapaLabel, dObj) => {
    const k = `${normalizeProjectID(etapaLabel)}_${dObj.getFullYear()}_${dObj.getMonth()}`;
    return localMatrix[k] || '';
  };

  const cols = Array.from({ length: plazo }).map((_, i) => {
    const dObj = new Date(anioInicio, mesInicio + i, 1);
    return { index: i + 1, monthStr: dObj.toLocaleString('es-ES', { month: 'short' }).toUpperCase(), yearStr: dObj.getFullYear(), dObj };
  });

  const costosSubtotales = cols.map(c => COSTOS_ROWS.reduce((sum, row) => sum + (parseFloat(getCellValue(row.label, c.dObj)) || 0), 0));

  if (!isLoaded) return <div>Cargando...</div>;

  return (
    <div className="presupuesto-detalle fade-in">
      <div className="card" style={{ marginBottom: '2rem', padding: '1.5rem' }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <div style={{ display: 'flex', gap: '1rem' }}>
            <label className="btn btn-purple" style={{ cursor: 'pointer' }}>
              📊 CARGA MASIVA <input type="file" hidden onChange={handleFileUpload} accept=".xlsx, .xls" />
            </label>
            <button className="btn btn-slate" onClick={async () => {
              await setDoc(doc(db, "presupuesto_settings", normalizeProjectID(projectID)), { plazo, mesInicio, anioInicio, costoFin, tRate });
              alert("Configuración Guardada.");
            }}>💾 GUARDAR CONFIG.</button>
            <button className="btn btn-red" style={{ backgroundColor: '#ef4444' }} onClick={async () => {
              if (window.confirm("⚠️ ¿Estás seguro de borrar TODA la matriz de presupuesto?")) {
                await deleteDoc(doc(db, "presupuesto_data", normalizeProjectID(projectID)));
                alert("Matriz eliminada.");
              }
            }}>🗑️ LIMPIAR MATRIZ</button>
          </div>
          <div style={{ display: 'flex', gap: '1rem', alignItems: 'center' }}>
             <div><span>PLAZO:</span> <input type="number" className="modern-input" style={{ width: '60px', marginBottom: 0 }} value={plazo} onChange={e => setPlazo(e.target.value)} /></div>
             <div><span>INICIO:</span> <select className="modern-input" style={{ marginBottom: 0 }} value={mesInicio} onChange={e => setMesInicio(parseInt(e.target.value))}>
                {['ENE','FEB','MAR','ABR','MAY','JUN','JUL','AGO','SEP','OCT','NOV','DIC'].map((m, i) => <option key={m} value={i}>{m}</option>)}
             </select></div>
             <div><span>AÑO:</span> <input type="number" className="modern-input" style={{ width: '80px', marginBottom: 0 }} value={anioInicio} onChange={e => setAnioInicio(e.target.value)} /></div>
             <div><span>COSTO FIN %:</span> <input type="number" className="modern-input" style={{ width: '60px', marginBottom: 0 }} value={costoFin} onChange={e => setCostoFin(e.target.value)} /></div>
             <div><span>IMPUESTOS %:</span> <input type="number" className="modern-input" style={{ width: '60px', marginBottom: 0 }} value={tRate} onChange={e => setTRate(e.target.value)} /></div>
          </div>
        </div>
      </div>

      <div className="card" style={{ overflow: 'hidden', padding: 0 }}>
        <div style={{ padding: '1rem', backgroundColor: '#1e293b', color: 'white', fontWeight: 'bold' }}>1. CONTROL DE COSTOS PROYECTADOS</div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ backgroundColor: '#334155', color: 'white' }}>
                <th style={{ padding: '0.8rem', textAlign: 'left' }}>PAGO</th>
                <th style={{ padding: '0.8rem', textAlign: 'left', minWidth: '250px' }}>ETAPA DE COSTO</th>
                <th style={{ padding: '0.8rem', textAlign: 'right' }}>BASE</th>
                {cols.map(c => <th key={c.index} style={{ padding: '0.8rem', textAlign: 'right', minWidth: '100px' }}>{c.monthStr} {c.yearStr}</th>)}
              </tr>
            </thead>
            <tbody>
              {COSTOS_ROWS.map(row => {
                const normLabel = normalizeProjectID(row.label);
                const total = presupuestoData
                  .filter(r => normalizeProjectID(r.Partida) === normLabel)
                  .reduce((sum, r) => sum + (parseFloat(r.Monto) || 0), 0);
                
                return (
                  <tr key={row.id}>
                    <td style={{ padding: '0.6rem 0.8rem', fontSize: '0.75rem', borderBottom: '1px solid #e2e8f0', color: '#64748b' }}>{row.pago}</td>
                    <td style={{ padding: '0.6rem 0.8rem', fontSize: '0.85rem', borderBottom: '1px solid #e2e8f0', fontWeight: '600' }}>{row.label}</td>
                    <td style={{ padding: '0.6rem 0.8rem', fontSize: '0.85rem', borderBottom: '1px solid #e2e8f0', textAlign: 'right', fontWeight: 'bold', color: '#3b82f6' }}>${total.toLocaleString(undefined, { minimumFractionDigits: 2 })}</td>
                    {cols.map(c => (
                      <td key={c.index} style={{ padding: '0.3rem', borderBottom: '1px solid #e2e8f0' }}>
                        <EditableCell 
                          initialValue={getCellValue(row.label, c.dObj)} 
                          onSave={(val) => handleCellChange(row.label, c.dObj, val)} 
                        />
                      </td>
                    ))}
                  </tr>
                );
              })}
              <tr style={{ backgroundColor: '#f8fafc', fontWeight: 'bold' }}>
                <td colSpan="2" style={{ padding: '0.8rem', textAlign: 'right' }}>TOTAL COSTOS OPERATIVOS</td>
                <td style={{ padding: '0.8rem', textAlign: 'right', color: '#1d4ed8' }}>${costosSubtotales.reduce((a,b)=>a+b,0).toLocaleString(undefined, { minimumFractionDigits: 2 })}</td>
                {costosSubtotales.map((v, i) => <td key={i} style={{ padding: '0.8rem', textAlign: 'right', color: '#1e40af' }}>{v.toLocaleString(undefined, { minimumFractionDigits: 2 })}</td>)}
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <div className="card" style={{ overflow: 'hidden', padding: 0, marginTop: '2rem' }}>
        <div style={{ padding: '1rem', backgroundColor: '#334155', color: 'white', fontWeight: 'bold' }}>2. COSTOS FINANCIEROS Y TRIBUTARIOS</div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse' }}>
            <tbody>
              <tr>
                <td style={{ padding: '0.8rem', width: '300px' }}>COSTO FINANCIERO ({costoFin}%)</td>
                <td style={{ padding: '0.8rem', textAlign: 'right', fontWeight: 'bold' }}>
                  ${(costosSubtotales.reduce((a,b)=>a+b,0) * (costoFin/100)).toLocaleString(undefined, { minimumFractionDigits: 2 })}
                </td>
                {costosSubtotales.map((v, i) => <td key={i} style={{ padding: '0.8rem', textAlign: 'right' }}>{(v * (costoFin/100)).toLocaleString(undefined, { minimumFractionDigits: 2 })}</td>)}
              </tr>
              <tr>
                <td style={{ padding: '0.8rem' }}>IMPUESTOS ({tRate}%)</td>
                <td style={{ padding: '0.8rem', textAlign: 'right', fontWeight: 'bold' }}>
                  ${(costosSubtotales.reduce((a,b)=>a+b,0) * (tRate/100)).toLocaleString(undefined, { minimumFractionDigits: 2 })}
                </td>
                {costosSubtotales.map((v, i) => <td key={i} style={{ padding: '0.8rem', textAlign: 'right' }}>{(v * (tRate/100)).toLocaleString(undefined, { minimumFractionDigits: 2 })}</td>)}
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <div className="card" style={{ overflow: 'hidden', padding: 0, marginTop: '2rem', backgroundColor: '#f0fdf4', border: '2px solid #bbf7d0' }}>
        <div style={{ padding: '1rem', backgroundColor: '#166534', color: 'white', fontWeight: 'bold' }}>3. VALOR DE VENTA PROYECTADO</div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse' }}>
            <tbody>
              <tr style={{ fontSize: '1.1rem', fontWeight: 'bold' }}>
                <td style={{ padding: '1rem', width: '300px' }}>VALOR TOTAL</td>
                <td style={{ padding: '1rem', textAlign: 'right', color: '#15803d' }}>
                  ${(costosSubtotales.reduce((a,b)=>a+b,0) * (1 + (costoFin/100) + (tRate/100))).toLocaleString(undefined, { minimumFractionDigits: 2 })}
                </td>
                {costosSubtotales.map((v, i) => (
                  <td key={i} style={{ padding: '1rem', textAlign: 'right', color: '#166534' }}>
                    {(v * (1 + (costoFin/100) + (tRate/100))).toLocaleString(undefined, { minimumFractionDigits: 2 })}
                  </td>
                ))}
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <div className="card" style={{ overflow: 'hidden', padding: 0, marginTop: '2rem', backgroundColor: '#f0f9ff', border: '2px solid #bae6fd' }}>
        <div style={{ padding: '1rem', backgroundColor: '#0369a1', color: 'white', fontWeight: 'bold' }}>4. PROYECCIÓN DE INGRESOS</div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse' }}>
            <thead>
              <tr style={{ backgroundColor: '#0c4a6e', color: 'white' }}>
                <th style={{ padding: '0.8rem', textAlign: 'left', width: '300px' }}>ETAPA DE INGRESO</th>
                <th style={{ padding: '0.8rem', textAlign: 'right' }}>BASE</th>
                {cols.map(c => <th key={c.index} style={{ padding: '0.8rem', textAlign: 'right', minWidth: '100px' }}>{c.monthStr} {c.yearStr}</th>)}
              </tr>
            </thead>
            <tbody>
              {INGRESOS_ROWS.map(row => {
                const normLabel = normalizeProjectID(row.label);
                const total = presupuestoData
                  .filter(r => normalizeProjectID(r.Partida) === normLabel)
                  .reduce((sum, r) => sum + (parseFloat(r.Monto) || 0), 0);
                
                return (
                  <tr key={row.id}>
                    <td style={{ padding: '1rem', fontWeight: 'bold' }}>{row.label}</td>
                    <td style={{ padding: '1rem', textAlign: 'right', fontWeight: 'bold', color: '#0369a1' }}>${total.toLocaleString(undefined, { minimumFractionDigits: 2 })}</td>
                    {cols.map(c => (
                      <td key={c.index} style={{ padding: '0.3rem' }}>
                        <EditableCell 
                          initialValue={getCellValue(row.label, c.dObj)} 
                          onSave={(val) => handleCellChange(row.label, c.dObj, val)} 
                        />
                      </td>
                    ))}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      <div className="card" style={{ overflow: 'hidden', padding: 0, marginTop: '2rem', backgroundColor: '#fff7ed', border: '2px solid #fed7aa' }}>
        <div style={{ padding: '1rem', backgroundColor: '#9a3412', color: 'white', fontWeight: 'bold' }}>5. BALANCE DE FLUJO (UTILIDAD)</div>
        <div style={{ overflowX: 'auto' }}>
          <table style={{ width: '100%', borderCollapse: 'collapse' }}>
            <tbody>
              <tr style={{ fontSize: '1.2rem', fontWeight: 'bold' }}>
                <td style={{ padding: '1.5rem', width: '300px' }}>UTILIDAD NETA (USD)</td>
                <td style={{ padding: '1.5rem', textAlign: 'right', color: '#c2410c' }}>
                  {(() => {
                    const totalIngresos = presupuestoData.filter(r => normalizeProjectID(r.Partida) === normalizeProjectID('INGRESOS')).reduce((sum, r) => sum + (parseFloat(r.Monto) || 0), 0);
                    const totalCostos = costosSubtotales.reduce((a,b)=>a+b,0) * (1 + (costoFin/100) + (tRate/100));
                    return `$${(totalIngresos - totalCostos).toLocaleString(undefined, { minimumFractionDigits: 2 })}`;
                  })()}
                </td>
                {cols.map((c, i) => {
                  const ing = parseFloat(getCellValue('INGRESOS', c.dObj)) || 0;
                  const cst = costosSubtotales[i] * (1 + (costoFin/100) + (tRate/100));
                  const diff = ing - cst;
                  return (
                    <td key={i} style={{ padding: '1.5rem', textAlign: 'right', color: diff >= 0 ? '#15803d' : '#ef4444' }}>
                      {diff.toLocaleString(undefined, { minimumFractionDigits: 2 })}
                    </td>
                  );
                })}
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};

const ManualBudgetFormModal = ({ onClose, onSave }) => {
  const [formData, setFormData] = useState({ Partida: ETAPAS_MATRIZ[0], Monto: '', Fecha: '' });
  return (
    <div className="modal-overlay">
      <div className="modal-content card" style={{ maxWidth: '400px' }}>
        <h3>➕ Registro Manual de Presupuesto</h3>
        <select className="modern-input" value={formData.Partida} onChange={e => setFormData({...formData, Partida: e.target.value})}>
          {ETAPAS_MATRIZ.map(m => <option key={m} value={m}>{m}</option>)}
        </select>
        <input type="number" placeholder="Monto USD" className="modern-input" onChange={e => setFormData({...formData, Monto: e.target.value})} />
        <input type="date" className="modern-input" onChange={e => setFormData({...formData, Fecha: e.target.value})} />
        <div style={{ display: 'flex', gap: '1rem', marginTop: '1rem' }}>
          <button className="btn btn-purple" onClick={() => onSave(formData)}>Guardar</button>
          <button className="btn btn-slate" onClick={onClose}>Cancelar</button>
        </div>
      </div>
    </div>
  );
};

const ManualFormModal = ({ onClose, onSave }) => {
  const [formData, setFormData] = useState({ 'Número Planilla': '', 'Monto Planilla': '', 'F. Inicio': '', 'F. Fin': '', 'Estado': 'Pendiente' });
  return (
    <div className="modal-overlay">
      <div className="modal-content card" style={{ maxWidth: '400px' }}>
        <h3>➕ Registro de Planilla</h3>
        <input type="text" placeholder="N° Planilla" className="modern-input" onChange={e => setFormData({...formData, 'Número Planilla': e.target.value})} />
        <input type="number" placeholder="Monto" className="modern-input" onChange={e => setFormData({...formData, 'Monto Planilla': e.target.value})} />
        <label>Fecha Inicio</label>
        <input type="date" className="modern-input" onChange={e => setFormData({...formData, 'F. Inicio': e.target.value})} />
        <div style={{ display: 'flex', gap: '1rem', marginTop: '1rem' }}>
          <button className="btn btn-purple" onClick={() => onSave(formData)}>Guardar</button>
          <button className="btn btn-slate" onClick={onClose}>Cancelar</button>
        </div>
      </div>
    </div>
  );
};

const ManualFacturaFormModal = ({ onClose, onSave }) => {
  const [formData, setFormData] = useState({ 'Número Factura': '', 'Monto': '', 'Emisión': '', 'Estado': 'Pendiente' });
  return (
    <div className="modal-overlay">
      <div className="modal-content card" style={{ maxWidth: '400px' }}>
        <h3>➕ Registro de Factura</h3>
        <input type="text" placeholder="N° Factura" className="modern-input" onChange={e => setFormData({...formData, 'Número Factura': e.target.value})} />
        <input type="number" placeholder="Monto" className="modern-input" onChange={e => setFormData({...formData, 'Monto': e.target.value})} />
        <label>Fecha Emisión</label>
        <input type="date" className="modern-input" onChange={e => setFormData({...formData, 'Emisión': e.target.value})} />
        <div style={{ display: 'flex', gap: '1rem', marginTop: '1rem' }}>
          <button className="btn btn-purple" onClick={() => onSave(formData)}>Guardar</button>
          <button className="btn btn-slate" onClick={onClose}>Cancelar</button>
        </div>
      </div>
    </div>
  );
};

const CostoFinanciero = ({ project }) => {
  const [activeModule, setActiveModule] = useState(null);
  const [planillasData, setPlanillasData] = useState([]);
  const [facturasData, setFacturasData] = useState([]);
  const [showModal, setShowModal] = useState(false);
  const projectID = normalizeProjectID(project['Código Proyecto'] || project['CÓDIGO PROYECTO']);

  useEffect(() => {
    if (!projectID) return;
    const unsubP = onSnapshot(doc(db, "planillaje", projectID), (s) => setPlanillasData(s.exists() ? s.data().items : []), (err) => console.error(err));
    const unsubF = onSnapshot(doc(db, "facturas", projectID), (s) => setFacturasData(s.exists() ? s.data().items : []), (err) => console.error(err));
    return () => { unsubP(); unsubF(); };
  }, [projectID]);

  const handleManualSave = async (newData) => {
    const col = activeModule === 'planillaje' ? 'planillaje' : 'facturas';
    const current = activeModule === 'planillaje' ? planillasData : facturasData;
    await setDoc(doc(db, col, projectID), { items: [...current, newData] });
    setShowModal(false);
    alert("Sincronizado con la nube.");
  };

  if (activeModule) {
    const isPlanilla = activeModule === 'planillaje';
    const data = isPlanilla ? planillasData : facturasData;
    
    return (
      <div className="fade-in">
        <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '1.5rem' }}>
          <button className="btn btn-slate" onClick={() => setActiveModule(null)}>← Volver</button>
          <button className="btn btn-purple" onClick={() => setShowModal(true)}>➕ Nuevo Registro</button>
        </div>
        
        <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '2rem', marginBottom: '2rem' }}>
          <CalendarBoard planillasData={data} onSelectDate={() => {}} />
          <TimelineChart dataList={data} valueKey={isPlanilla ? 'Monto Planilla' : 'Monto'} dateKey={isPlanilla ? 'F. Inicio' : 'Emisión'} />
        </div>

        <div className="table-container card">
          <table style={{ width: '100%' }}>
            <thead>
              <tr style={{ backgroundColor: '#f1f5f9' }}>
                <th>{isPlanilla ? 'N° Planilla' : 'N° Factura'}</th>
                <th>Monto</th>
                <th>Fecha</th>
                <th>Estado</th>
              </tr>
            </thead>
            <tbody>
              {data.map((item, idx) => (
                <tr key={idx}>
                  <td>{item['Número Planilla'] || item['Número Factura']}</td>
                  <td style={{ fontWeight: 'bold' }}>${(parseFloat(item['Monto Planilla'] || item['Monto']) || 0).toLocaleString()}</td>
                  <td>{item['F. Inicio'] || item['Emisión']}</td>
                  <td><span className="badge">{item['Estado']}</span></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {showModal && (
          isPlanilla 
            ? <ManualFormModal onClose={() => setShowModal(false)} onSave={handleManualSave} />
            : <ManualFacturaFormModal onClose={() => setShowModal(false)} onSave={handleManualSave} />
        )}
      </div>
    );
  }

  return (
    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '2rem' }}>
      <div className="card" style={{ textAlign: 'center', padding: '3rem' }}>
        <button className="btn btn-slate" style={{ width: '100%', fontSize: '1.2rem' }} onClick={() => setActiveModule('planillaje')}>📄 PLANILLAJE</button>
      </div>
      <div className="card" style={{ textAlign: 'center', padding: '3rem' }}>
        <button className="btn btn-purple" style={{ width: '100%', fontSize: '1.2rem' }} onClick={() => setActiveModule('facturas')}>🧾 FACTURAS</button>
      </div>
    </div>
  );
};

const VistaDetalleProyecto = ({ project, onBack, onUpdateProject, proyectosData }) => {
  const [activeModule, setActiveModule] = useState(null);
  const [showTechnicalSheet, setShowTechnicalSheet] = useState(false);
  const projectID = normalizeProjectID(project['Código Proyecto'] || project['CÓDIGO PROYECTO']);

  return (
    <div className="fade-in">
      <button className="btn btn-slate" style={{ marginBottom: '1.5rem' }} onClick={onBack}>⬅ Volver a la Lista</button>

      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', backgroundColor: '#fff', padding: '1.5rem', borderRadius: '12px', border: '1px solid var(--border-color)', marginBottom: '1.5rem', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.1)' }}>
        <div>
          <h2 style={{ margin: 0, color: 'var(--text-dark)' }}>{project['Nombre Proyecto'] || project['NOMBRE PROYECTO']}</h2>
          <p style={{ margin: '0.2rem 0 0 0', color: 'var(--text-muted)', fontWeight: '500' }}>ID: {projectID} | Cliente: {project['Cliente'] || project['CLIENTE']}</p>
        </div>
        <div style={{ display: 'flex', gap: '1rem' }}>
          <div style={{ textAlign: 'center', padding: '0.5rem 1rem', backgroundColor: '#f0fdf4', borderRadius: '8px', border: '1px solid #bbf7d0' }}>
            <span style={{ display: 'block', fontSize: '0.75rem', color: '#166534', fontWeight: 'bold' }}>ESTADO</span>
            <span style={{ fontSize: '1rem', fontWeight: 'bold', color: '#15803d' }}>{project['Estado'] || 'ACTIVO'}</span>
          </div>
        </div>
      </div>

      {/* Botones de Módulos (Estilo Original) */}
      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '1rem', marginBottom: '2rem' }}>
        <button
          className="card clickable-card"
          onClick={() => setActiveModule('presupuesto')}
          style={{ 
            display: 'flex', alignItems: 'center', gap: '0.8rem', 
            border: activeModule === 'presupuesto' ? '2px solid #8b5cf6' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'presupuesto' ? '#f5f3ff' : '#fff',
            transition: 'all 0.3s ease', cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '1.8rem', backgroundColor: '#f5f3ff', padding: '0.6rem', borderRadius: '12px' }}>💰</div>
          <div style={{ textAlign: 'left' }}>
            <div style={{ fontWeight: 'bold', fontSize: '0.9rem' }}>PRESUPUESTO</div>
            <div style={{ fontSize: '0.7rem', color: '#64748b' }}>Matriz de Flujo</div>
          </div>
        </button>

        <button
          className="card clickable-card"
          onClick={() => setActiveModule('costos')}
          style={{ 
            display: 'flex', alignItems: 'center', gap: '0.8rem', 
            border: activeModule === 'costos' ? '2px solid #ef4444' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'costos' ? '#fef2f2' : '#fff',
            transition: 'all 0.3s ease', cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '1.8rem', backgroundColor: '#fef2f2', padding: '0.6rem', borderRadius: '12px' }}>📉</div>
          <div style={{ textAlign: 'left' }}>
            <div style={{ fontWeight: 'bold', fontSize: '0.9rem' }}>COSTOS REAL</div>
            <div style={{ fontSize: '0.7rem', color: '#64748b' }}>Control de Egresos</div>
          </div>
        </button>

        <button
          className="card clickable-card"
          onClick={() => setActiveModule('ingresos')}
          style={{ 
            display: 'flex', alignItems: 'center', gap: '0.8rem', 
            border: activeModule === 'ingresos' ? '2px solid #10b981' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'ingresos' ? '#ecfdf5' : '#fff',
            transition: 'all 0.3s ease', cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '1.8rem', backgroundColor: '#ecfdf5', padding: '0.6rem', borderRadius: '12px' }}>💵</div>
          <div style={{ textAlign: 'left' }}>
            <div style={{ fontWeight: 'bold', fontSize: '0.9rem' }}>INGRESOS</div>
            <div style={{ fontSize: '0.7rem', color: '#64748b' }}>Cobranzas</div>
          </div>
        </button>

        <button
          className="card clickable-card"
          onClick={() => setActiveModule('vinculacion')}
          style={{ 
            display: 'flex', alignItems: 'center', gap: '0.8rem', 
            border: activeModule === 'vinculacion' ? '2px solid #f59e0b' : '1px solid var(--border-color)', 
            backgroundColor: activeModule === 'vinculacion' ? '#fffbeb' : '#fff',
            transition: 'all 0.3s ease', cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '1.8rem', backgroundColor: '#fffbeb', padding: '0.6rem', borderRadius: '12px' }}>🔗</div>
          <div style={{ textAlign: 'left' }}>
            <div style={{ fontWeight: 'bold', fontSize: '0.9rem' }}>VINCULAR</div>
            <div style={{ fontSize: '0.7rem', color: '#64748b' }}>Jerarquía</div>
          </div>
        </button>

        <button
          className="card clickable-card"
          onClick={() => setShowTechnicalSheet(true)}
          style={{ 
            display: 'flex', alignItems: 'center', gap: '0.8rem', 
            border: '1px solid var(--border-color)', backgroundColor: '#fff',
            transition: 'all 0.3s ease', cursor: 'pointer'
          }}
        >
          <div style={{ fontSize: '1.8rem', backgroundColor: '#eef2ff', padding: '0.6rem', borderRadius: '12px' }}>📋</div>
          <div style={{ textAlign: 'left' }}>
            <div style={{ fontWeight: 'bold', fontSize: '0.9rem' }}>FICHA TÉCNICA</div>
            <div style={{ fontSize: '0.7rem', color: '#64748b' }}>Contrato</div>
          </div>
        </button>
      </div>

      <div style={{ minHeight: '400px' }}>
        {!activeModule && <VistaGraficaGeneral projectID={projectID} />}
        {activeModule === 'presupuesto' && <PresupuestoDetalle projectID={projectID} />}
        {activeModule === 'costos' && <CostosDetalle projectID={projectID} />}
        {activeModule === 'ingresos' && <CostoFinanciero project={project} />}
        {activeModule === 'vinculacion' && <ModuleVinculacion project={project} onUpdateProject={onUpdateProject} proyectosData={proyectosData} />}
      </div>

      {showTechnicalSheet && (
        <div style={{ position: 'fixed', top: 0, left: 0, width: '100%', height: '100%', backgroundColor: 'rgba(0,0,0,0.5)', zIndex: 1000, display: 'flex', justifyContent: 'center', alignItems: 'center', backdropFilter: 'blur(4px)' }}>
          <div className="card" style={{ width: '90%', maxWidth: '900px', padding: '2.5rem', maxHeight: '90vh', overflowY: 'auto' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '2rem', borderBottom: '1px solid var(--border-color)', paddingBottom: '1rem' }}>
              <h2 style={{ margin: 0 }}>Ficha Técnica</h2>
              <button className="btn btn-slate" onClick={() => setShowTechnicalSheet(false)}>Cerrar</button>
            </div>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(250px, 1fr))', gap: '1.5rem' }}>
              {Object.entries(project).map(([key, value]) => (
                <div key={key} style={{ padding: '0.8rem', backgroundColor: '#f8fafc', borderRadius: '8px', border: '1px solid #e2e8f0' }}>
                  <span style={{ display: 'block', fontSize: '0.7rem', color: '#64748b', fontWeight: 'bold', textTransform: 'uppercase' }}>{key}</span>
                  <span style={{ fontSize: '0.95rem', fontWeight: '600' }}>{String(value) || '-'}</span>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;
