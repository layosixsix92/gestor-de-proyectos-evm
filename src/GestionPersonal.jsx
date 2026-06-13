import React, { useState, useEffect, useMemo } from 'react';
import { UserPlus, Trash2, HardHat, BarChart2, Award, AlertTriangle, Edit } from 'lucide-react';
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from 'recharts';

export default function GestionPersonal({ items = [] }) {
  const [subTab, setSubTab] = useState('asistencia'); 
  const diasMes = Array.from({ length: 31 }, (_, i) => i + 1);

  const [tareoMeta, setTareoMeta] = useState(() => {
    const saved = localStorage.getItem('lean_tareo_meta');
    return saved ? JSON.parse(saved) : {
      obra: 'Proyecto Miravalle',
      hoja: '01',
      anio: new Date().getFullYear().toString(),
      mes: (new Date().getMonth() + 1).toString().padStart(2, '0'),
      fechaInicio: '',
      fechaFin: ''
    };
  });

  useEffect(() => localStorage.setItem('lean_tareo_meta', JSON.stringify(tareoMeta)), [tareoMeta]);

  const getDiaLetra = (diaNum) => {
    if (!tareoMeta.anio || !tareoMeta.mes) return '';
    const d = new Date(parseInt(tareoMeta.anio), parseInt(tareoMeta.mes) - 1, diaNum);
    if (d.getMonth() !== parseInt(tareoMeta.mes) - 1) return ''; 
    const letras = ['D', 'L', 'M', 'M', 'J', 'V', 'S'];
    return letras[d.getDay()];
  };

  const partidas = items.filter(p => p.isIncluded !== false).filter(p => p.price || p.pu || p.precio).map((p, idx) => ({
    id: p.item || `partida-${idx}`, codigo: p.item, name: p.desc || p.description || p.name
  }));

  const [workers, setWorkers] = useState(() => {
    const saved = localStorage.getItem('lean_workers_db');
    return saved ? JSON.parse(saved) : [];
  });
  useEffect(() => localStorage.setItem('lean_workers_db', JSON.stringify(workers)), [workers]);

  const [attendance, setAttendance] = useState(() => {
    const saved = localStorage.getItem('lean_attendance_db');
    return saved ? JSON.parse(saved) : {};
  });
  useEffect(() => localStorage.setItem('lean_attendance_db', JSON.stringify(attendance)), [attendance]);

  const [newWorker, setNewWorker] = useState({
    dni: '', name: '', role: 'Operario', partidaId: '', jornal: 100
  });
  const [editingId, setEditingId] = useState(null); 
  // Función nativa INTELIGENTE para exportar cualquier tabla a Excel
  const exportarAExcel = (tablaId, nombreArchivo) => {
    const table = document.getElementById(tablaId);
    if (!table) { alert("No se encontró la tabla para exportar."); return; }

    const tableClone = table.cloneNode(true);
    const originalInputs = table.querySelectorAll('input, select, textarea');
    const clonedInputs = tableClone.querySelectorAll('input, select, textarea');

    originalInputs.forEach((input, index) => {
      let valor = '';
      if (input.tagName === 'SELECT') {
        valor = input.options[input.selectedIndex]?.text || '';
      } else {
        valor = input.value || '';
      }
      const textNode = document.createTextNode(valor);
      if (clonedInputs[index] && clonedInputs[index].parentNode) {
         clonedInputs[index].parentNode.replaceChild(textNode, clonedInputs[index]);
      }
    });

    const html = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
      <head><meta charset="utf-8"><style>th, td { border: 1px solid #ccc; padding: 6px; text-align: center; font-family: Arial; font-size: 10px; }</style></head><body>
        ${tableClone.outerHTML}
      </body></html>
    `;
    const blob = new Blob([html], { type: 'application/vnd.ms-excel' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${nombreArchivo}.xls`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleSaveWorker = (e) => {
    e.preventDefault();
    if (!newWorker.name) return alert('El nombre es obligatorio');
    if (!newWorker.partidaId) return alert('Debe asignar una partida (Cuadrilla) al trabajador');
    
    if (editingId) {
      setWorkers(workers.map(w => w.id === editingId ? { ...newWorker, id: editingId } : w));
      setEditingId(null);
    } else {
      setWorkers([...workers, { ...newWorker, id: Date.now().toString() }]);
    }
    setNewWorker({ dni: '', name: '', role: 'Operario', partidaId: '', jornal: 100 });
  };

  const handleEditWorker = (worker) => {
    setNewWorker(worker);
    setEditingId(worker.id);
  };

  const handleRemoveWorker = (id) => {
    if (confirm('¿Eliminar este trabajador del padrón?')) {
  setWorkers(workers.filter(w => w.id !== id));
}
  };

  const toggleAttendance = (workerId, dia) => {
    if (getDiaLetra(dia) === '') return; 
    const key = `${workerId}-${dia}`;
    const estados = [undefined, 'A', 'T', 'F']; 
    const actual = attendance[key];
    const siguienteEstado = estados[(estados.indexOf(actual) + 1) % estados.length];

    setAttendance(prev => {
      const nuevo = { ...prev };
      if (!siguienteEstado) delete nuevo[key];
      else nuevo[key] = siguienteEstado;
      return nuevo;
    });
  };

  const workersByPartida = useMemo(() => {
    const agrupado = {};
    agrupado['sin-asignar'] = { nombrePartida: 'Trabajadores sin cuadrilla asignada', workers: [] };
    
    partidas.forEach(p => {
      agrupado[p.id] = { nombrePartida: `${p.codigo} - ${p.name}`, workers: [] };
    });

    workers.forEach(w => {
      if (w.partidaId && agrupado[w.partidaId]) {
        agrupado[w.partidaId].workers.push(w);
      } else {
        agrupado['sin-asignar'].workers.push(w);
      }
    });

    return Object.values(agrupado).filter(grupo => grupo.workers.length > 0);
  }, [workers, partidas]);

  const analisisPersonal = useMemo(() => {
    let mejores = [];
    let peores = [];
    
    const stats = workers.map(w => {
      let asistencias = 0, tardanzas = 0, faltas = 0;
      diasMes.forEach(dia => {
        if (getDiaLetra(dia) !== '') { 
          const estado = attendance[`${w.id}-${dia}`];
          if (estado === 'A') asistencias++;
          if (estado === 'T') tardanzas++;
          if (estado === 'F') faltas++;
        }
      });
      
      const diasTrabajados = asistencias + (tardanzas * 0.75);
      const totalPagar = diasTrabajados * (parseFloat(w.jornal) || 0);
      const puntajeConfiabilidad = asistencias - faltas - (tardanzas * 0.5);

      return { ...w, asistencias, tardanzas, faltas, diasTrabajados, totalPagar, puntajeConfiabilidad };
    });

    const ordenados = [...stats].sort((a, b) => b.puntajeConfiabilidad - a.puntajeConfiabilidad);
    mejores = ordenados.filter(w => w.asistencias > 0).slice(0, 3);
    peores = [...stats].filter(w => w.faltas > 0 || w.tardanzas > 0).sort((a, b) => a.puntajeConfiabilidad - b.puntajeConfiabilidad).slice(0, 3);

    return { stats, mejores, peores };
  }, [workers, attendance, tareoMeta.mes, tareoMeta.anio]); 

  const chartData = useMemo(() => {
    return diasMes.filter(dia => getDiaLetra(dia) !== '').map(dia => {
      let a = 0, t = 0, f = 0;
      workers.forEach(w => {
        if (attendance[`${w.id}-${dia}`] === 'A') a++;
        if (attendance[`${w.id}-${dia}`] === 'T') t++;
        if (attendance[`${w.id}-${dia}`] === 'F') f++;
      });
      return { name: dia.toString(), Asistencias: a, Tardanzas: t, Faltas: f };
    });
  }, [workers, attendance, tareoMeta.mes, tareoMeta.anio]);

  const diasCriticos = useMemo(() => {
    const diasConProblemas = chartData
      .filter(d => d.Faltas > 0 || d.Tardanzas > 0)
      .map(d => ({
        dia: d.name,
        letra: getDiaLetra(parseInt(d.name)),
        faltas: d.Faltas,
        tardanzas: d.Tardanzas,
        gravedad: (d.Faltas * 2) + d.Tardanzas 
      }))
      .sort((a, b) => b.gravedad - a.gravedad)
      .slice(0, 3); 

    return diasConProblemas;
  }, [chartData, tareoMeta.anio, tareoMeta.mes]);

  return (
    <div className="animate-in fade-in duration-300 flex flex-col h-full w-full bg-slate-50 p-4 gap-4">
      
      <div className="bg-white rounded-md border border-slate-300 p-4 shadow-sm flex justify-between items-center shrink-0">
        <div>
          <h2 className="text-sm font-black text-slate-800 uppercase tracking-tight flex items-center">
            <HardHat size={16} className="mr-2 text-orange-600" /> TAREO MENSUAL DE 31 DÍAS
          </h2>
          <p className="text-[10px] text-slate-500 mt-0.5 uppercase tracking-wider">Sistema de control de asistencia mensual y rendimiento</p>
        </div>
        
        <div className="flex bg-slate-100 p-1 rounded border border-slate-200">
          <button onClick={() => setSubTab('asistencia')} className={`px-3 py-1 text-xs font-bold rounded transition-all ${subTab === 'asistencia' ? 'bg-white shadow-sm text-slate-800' : 'text-slate-500 hover:text-slate-800'}`}>
            ⏱️ Hoja de Tareo Mensual
          </button>
          <button onClick={() => setSubTab('lista')} className={`px-3 py-1 text-xs font-bold rounded transition-all ${subTab === 'lista' ? 'bg-white shadow-sm text-slate-800' : 'text-slate-500 hover:text-slate-800'}`}>
            📋 Ingreso de Personal
          </button>
        </div>
      </div>

      {subTab === 'lista' && (
        <div className="flex gap-4 flex-1 min-h-0 animate-in fade-in">
          <div className="w-80 bg-white border border-slate-300 rounded-md shadow-sm p-4 flex flex-col shrink-0">
            <h3 className="text-xs font-bold text-slate-700 uppercase mb-4 flex items-center border-b border-slate-100 pb-2">
              <UserPlus size={14} className="mr-1.5 text-blue-600" /> {editingId ? 'Editar Trabajador' : 'Matricular Trabajador'}
            </h3>
            <form onSubmit={handleSaveWorker} className="flex flex-col gap-3">
              <div><label className="text-[10px] font-bold text-slate-500 uppercase">DNI</label><input type="text" required value={newWorker.dni} onChange={e => setNewWorker({...newWorker, dni: e.target.value})} className="w-full border border-slate-300 rounded p-1.5 text-xs outline-none focus:border-blue-500" /></div>
              <div><label className="text-[10px] font-bold text-slate-500 uppercase">Apellidos y Nombres</label><input type="text" required value={newWorker.name} onChange={e => setNewWorker({...newWorker, name: e.target.value})} className="w-full border border-slate-300 rounded p-1.5 text-xs outline-none focus:border-blue-500" /></div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="text-[10px] font-bold text-slate-500 uppercase">Categoría</label>
                  <select value={newWorker.role} onChange={e => setNewWorker({...newWorker, role: e.target.value, jornal: e.target.value==='Capataz'?120:e.target.value==='Operario'?100:e.target.value==='Oficial'?80:60})} className="w-full border border-slate-300 rounded p-1.5 text-xs outline-none focus:border-blue-500">
                    <option value="Capataz">Capataz</option><option value="Operario">Operario</option><option value="Oficial">Oficial</option><option value="Peón">Peón</option>
                  </select>
                </div>
                <div>
                  <label className="text-[10px] font-bold text-slate-500 uppercase">Jornal (S/)</label>
                  <input type="number" required value={newWorker.jornal} onChange={e => setNewWorker({...newWorker, jornal: e.target.value})} className="w-full border border-slate-300 rounded p-1.5 text-xs outline-none font-bold text-blue-700 bg-blue-50" />
                </div>
              </div>
              
              <div className="bg-blue-50 p-2 rounded border border-blue-100 mt-1">
                <label className="text-[10px] font-bold text-blue-800 uppercase flex items-center">
                  📍 Frente de Trabajo (Partida PV)
                </label>
                <select required value={newWorker.partidaId} onChange={e => setNewWorker({...newWorker, partidaId: e.target.value})} className="w-full border border-blue-300 rounded p-1.5 text-xs outline-none focus:border-blue-500 mt-1">
                  <option value="">-- Seleccionar Partida --</option>
                  {partidas.map(p => (
                    <option key={p.id} value={p.id}>{p.codigo} - {p.name}</option>
                  ))}
                </select>
              </div>

              <div className="flex gap-2 mt-2">
                {editingId && (
                  <button type="button" onClick={() => { setEditingId(null); setNewWorker({dni:'', name:'', role:'Operario', partidaId:'', jornal:100}); }} className="w-1/3 bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold text-xs py-2 rounded">Cancelar</button>
                )}
                <button type="submit" className={`flex-1 text-white font-bold text-xs py-2 rounded transition-colors ${editingId ? 'bg-orange-500 hover:bg-orange-600' : 'bg-slate-800 hover:bg-slate-700'}`}>
                  {editingId ? 'Actualizar' : 'Guardar'}
                </button>
              </div>
            </form>
          </div>
          
          <div className="flex-1 bg-white border border-slate-300 rounded-md shadow-sm overflow-hidden flex flex-col">
            <div className="bg-slate-50 p-3 border-b border-slate-200 text-xs font-bold flex justify-between items-center no-print">
              <div className="text-slate-600">
                <span>Personal Registrado ({workers.length})</span>
                <span className="text-[10px] font-normal italic ml-2">Agrupado por Frentes de Trabajo</span>
              </div>
              <button 
                onClick={() => exportarAExcel('tabla-personal', 'Padron_Personal_Registrado')} 
                className="flex items-center space-x-1.5 px-3 py-1.5 bg-[#137333] border border-[#137333] rounded text-xs font-bold text-white hover:bg-[#0d5224] transition-colors shadow-sm"
              >
                <span>📊 Exportar Padrón</span>
              </button>
            </div>
            <div className="flex-1 overflow-auto custom-scrollbar">
              <table id="tabla-personal" className="w-full border-collapse text-left whitespace-nowrap">
                <thead className="sticky top-0 z-10">
                  <tr className="bg-slate-800 text-white text-[10px] uppercase font-bold tracking-wider">
                    <th className="p-2 border-r border-slate-600">DNI</th>
                    <th className="p-2 border-r border-slate-600">Nombres</th>
                    <th className="p-2 border-r border-slate-600">Categoría</th>
                    <th className="p-2 border-r border-slate-600">Jornal (S/)</th>
                    <th className="p-2 text-center">Acciones</th>
                  </tr>
                </thead>
                <tbody className="text-[11px] text-slate-700">
                  {workersByPartida.length === 0 ? (
                    <tr><td colSpan="5" className="p-8 text-center text-slate-400 italic">No hay trabajadores registrados.</td></tr>
                  ) : (
                    workersByPartida.map((grupo, gIdx) => (
                      <React.Fragment key={gIdx}>
                        <tr className="bg-indigo-50 border-y border-indigo-100">
                          <td colSpan="5" className="p-2 font-bold text-indigo-800 text-[10px] uppercase tracking-wide">
                            <span className="flex items-center">📍 {grupo.nombrePartida} ({grupo.workers.length} trabajadores)</span>
                          </td>
                        </tr>
                        {grupo.workers.map(w => (
                          <tr key={w.id} className="border-b border-slate-200 hover:bg-slate-50">
                            <td className="p-2 border-r border-slate-200 font-mono text-slate-500 pl-4">{w.dni}</td>
                            <td className="p-2 border-r border-slate-200 font-bold">{w.name}</td>
                            <td className="p-2 border-r border-slate-200"><span className="px-1.5 py-0.5 bg-slate-200 rounded text-[9px] font-bold">{w.role}</span></td>
                            <td className="p-2 border-r border-slate-200 font-bold text-emerald-700">S/ {w.jornal}</td>
                            <td className="p-2 text-center flex justify-center gap-2">
                              <button onClick={() => handleEditWorker(w)} className="text-blue-500 hover:text-blue-700 p-1 bg-blue-50 hover:bg-blue-100 rounded border border-blue-200" title="Editar"><Edit size={14}/></button>
                              <button onClick={() => handleRemoveWorker(w.id)} className="text-red-500 hover:text-red-700 p-1 bg-red-50 hover:bg-red-100 rounded border border-red-200" title="Eliminar"><Trash2 size={14}/></button>
                            </td>
                          </tr>
                        ))}
                      </React.Fragment>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {subTab === 'asistencia' && (
        <div className="flex flex-col gap-4 flex-1 min-h-0 animate-in fade-in pb-4">
          
          <div className="bg-white p-3 rounded-md border border-slate-300 shadow-sm shrink-0 flex flex-wrap gap-x-6 gap-y-3 items-end">
            <div className="flex flex-col gap-1 w-64">
              <label className="text-[9px] font-black text-slate-500 uppercase">Proyecto / Obra</label>
              <input type="text" value={tareoMeta.obra} onChange={e => setTareoMeta({...tareoMeta, obra: e.target.value})} className="border border-slate-300 p-1.5 rounded text-xs font-bold text-slate-800 outline-none focus:border-blue-500" />
            </div>
            <div className="flex flex-col gap-1 w-20">
              <label className="text-[9px] font-black text-slate-500 uppercase">Nº Hoja</label>
              <input type="text" value={tareoMeta.hoja} onChange={e => setTareoMeta({...tareoMeta, hoja: e.target.value})} className="border border-slate-300 p-1.5 rounded text-xs font-bold text-center text-slate-800 outline-none focus:border-blue-500" />
            </div>
            <div className="flex flex-col gap-1 w-32">
              <label className="text-[9px] font-black text-slate-500 uppercase">Mes</label>
              <select value={tareoMeta.mes} onChange={e => setTareoMeta({...tareoMeta, mes: e.target.value})} className="border border-slate-300 p-1.5 rounded text-xs font-bold text-slate-800 outline-none focus:border-blue-500">
                <option value="01">Enero</option><option value="02">Febrero</option><option value="03">Marzo</option>
                <option value="04">Abril</option><option value="05">Mayo</option><option value="06">Junio</option>
                <option value="07">Julio</option><option value="08">Agosto</option><option value="09">Septiembre</option>
                <option value="10">Octubre</option><option value="11">Noviembre</option><option value="12">Diciembre</option>
              </select>
            </div>
            <div className="flex flex-col gap-1 w-24">
              <label className="text-[9px] font-black text-slate-500 uppercase">Año</label>
              <input type="number" value={tareoMeta.anio} onChange={e => setTareoMeta({...tareoMeta, anio: e.target.value})} className="border border-slate-300 p-1.5 rounded text-xs font-bold text-center text-slate-800 outline-none focus:border-blue-500" />
            </div>
            <div className="flex flex-col gap-1 w-32">
              <label className="text-[9px] font-black text-slate-500 uppercase">Fecha Inicio</label>
              <input type="date" value={tareoMeta.fechaInicio} onChange={e => setTareoMeta({...tareoMeta, fechaInicio: e.target.value})} className="border border-slate-300 p-1.5 rounded text-[10px] font-bold text-slate-800 outline-none focus:border-blue-500" />
            </div>
            <div className="flex flex-col gap-1 w-32">
              <label className="text-[9px] font-black text-slate-500 uppercase">Fecha Fin</label>
              <input type="date" value={tareoMeta.fechaFin} onChange={e => setTareoMeta({...tareoMeta, fechaFin: e.target.value})} className="border border-slate-300 p-1.5 rounded text-[10px] font-bold text-slate-800 outline-none focus:border-blue-500" />
            </div>
          </div>

          {/* BOTÓN DE EXPORTAR A EXCEL */}
      <div className="flex justify-end mb-2 no-print">
        <button 
          onClick={() => exportarAExcel('tabla-tareo', 'Tareo_Mensual_Obreros')} 
          className="flex items-center space-x-1.5 px-3 py-1.5 bg-[#137333] border border-[#137333] rounded text-xs font-bold text-white hover:bg-[#0d5224] transition-colors shadow-sm"
        >
          <span>📊 Exportar Tareo a Excel</span>
        </button>
      </div>

      <div className="bg-white border border-slate-400 shadow-sm overflow-x-auto shrink-0 relative custom-scrollbar">
        <table id="tabla-tareo" className="w-full border-collapse text-center whitespace-nowrap min-w-[1400px] select-none">
              <thead>
                <tr className="bg-[#e2e8f0] text-slate-700 text-[9px] font-black uppercase border-b border-slate-300">
                  <th rowSpan="2" className="p-1 border-r border-slate-300 sticky left-0 bg-[#e2e8f0] z-10 w-8">Nº</th>
                  <th rowSpan="2" className="p-1 border-r border-slate-300 sticky left-8 bg-[#e2e8f0] z-10 w-48">Nombres y Apellidos</th>
                  <th rowSpan="2" className="p-1 border-r border-slate-300">Categoría</th>
                  <th rowSpan="2" className="p-1 border-r border-slate-400">DNI</th>
                  <th colSpan="31" className="p-1 border-r border-slate-400 bg-[#cbd5e1] text-[10px] tracking-widest">Días Trabajados</th>
                  <th rowSpan="2" className="p-1 border-r border-slate-300 bg-slate-200">Total<br/>Días</th>
                  <th rowSpan="2" className="p-1 border-r border-slate-300 bg-slate-200">C/U<br/>(S/)</th>
                  <th rowSpan="2" className="p-1 border-slate-400 bg-[#cbd5e1]">PAGO TOTAL</th>
                </tr>
                <tr className="bg-[#f1f5f9] text-slate-800 text-[9px] font-black border-b-2 border-slate-400">
                  {diasMes.map(d => {
                    const letra = getDiaLetra(d);
                    const isWeekend = letra === 'D';
                    return (
                      <th key={d} className={`p-0.5 border-r border-slate-300 w-6 text-[8px] ${isWeekend ? 'text-red-600' : ''}`}>
                        <div className="flex flex-col">
                          <span className="mb-0.5">{letra}</span>
                          <span className="border-t border-slate-300 pt-0.5">{d}</span>
                        </div>
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody className="text-[10px] text-slate-800 font-medium">
                {workersByPartida.length === 0 ? (
                  <tr><td colSpan="39" className="p-8 text-center text-slate-400 italic">No hay trabajadores registrados en el tareo.</td></tr>
                ) : (
                  workersByPartida.map((grupo, gIdx) => (
                    <React.Fragment key={gIdx}>
                      <tr className="bg-indigo-50/50 border-y-2 border-indigo-200">
                        <td className="p-1 border-r border-slate-300 sticky left-0 bg-indigo-50/90 z-10"></td>
                        <td colSpan="38" className="p-1.5 text-left font-black text-indigo-900 text-[10px] uppercase tracking-wide sticky left-8 bg-indigo-50/90 z-10 shadow-[2px_0_5px_rgba(0,0,0,0.05)]">
                          {grupo.nombrePartida}
                        </td>
                      </tr>
                      
                      {grupo.workers.map((w, index) => {
                        const stat = analisisPersonal.stats.find(s => s.id === w.id);
                        return (
                          <tr key={w.id} className="border-b border-slate-300 hover:bg-yellow-50 transition-colors">
                            <td className="p-1 border-r border-slate-300 sticky left-0 bg-white z-10 text-slate-400 font-bold">{String(index + 1).padStart(2, '0')}</td>
                            <td className="p-1 border-r border-slate-300 sticky left-8 bg-white z-10 text-left font-bold truncate max-w-[200px]" title={w.name}>{w.name}</td>
                            <td className="p-1 border-r border-slate-300 text-[9px] truncate max-w-[60px]">{w.role}</td>
                            <td className="p-1 border-r border-slate-400 font-mono text-slate-500">{w.dni}</td>
                            
                            {diasMes.map(dia => {
                              const letra = getDiaLetra(dia);
                              if (letra === '') return <td key={dia} className="p-0 border-r border-slate-300 w-6 bg-slate-300"></td>;

                              const estado = attendance[`${w.id}-${dia}`];
                              let estilo = "bg-white text-slate-200 hover:bg-slate-100 cursor-pointer";
                              if(estado==='A') estilo = "bg-emerald-100 text-emerald-800 font-black cursor-pointer";
                              if(estado==='T') estilo = "bg-amber-100 text-amber-800 font-black cursor-pointer";
                              if(estado==='F') estilo = "bg-red-100 text-red-800 font-black cursor-pointer";
                              
                              return (
                                <td key={dia} onClick={() => toggleAttendance(w.id, dia)} className={`p-0.5 border-r border-slate-300 w-6 text-center ${estilo}`}>
                                  {estado || '·'}
                                </td>
                              );
                            })}

                            <td className="p-1 border-r border-slate-300 bg-slate-50 font-bold text-slate-700">{stat?.diasTrabajados}</td>
                            <td className="p-1 border-r border-slate-300 bg-slate-50">{w.jornal}</td>
                            <td className="p-1 border-r border-slate-400 bg-blue-50 font-black text-blue-800">
                              {stat?.totalPagar.toLocaleString('en-US', {minimumFractionDigits: 2})}
                            </td>
                          </tr>
                        );
                      })}
                    </React.Fragment>
                  ))
                )}
              </tbody>
            </table>
          </div>

          <div className="flex gap-4 h-64 shrink-0">
            <div className="flex-[4] bg-white p-3 rounded-md border border-slate-300 shadow-sm flex flex-col">
              <h3 className="text-[11px] font-bold text-slate-700 uppercase mb-2 flex items-center">
                <BarChart2 size={14} className="mr-1.5 text-indigo-600" /> Tendencia de Asistencia Mensual
              </h3>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={chartData} margin={{ top: 5, right: 0, left: -25, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" vertical={false} />
                  <XAxis dataKey="name" tick={{ fontSize: 9 }} interval={0} />
                  <YAxis tick={{ fontSize: 9 }} allowDecimals={false} />
                  <Tooltip cursor={{ fill: '#f1f5f9' }} contentStyle={{fontSize:'10px', borderRadius:'4px'}} />
                  <Bar dataKey="Asistencias" fill="#10b981" radius={[2, 2, 0, 0]} barSize={8} />
                  <Bar dataKey="Tardanzas" fill="#f59e0b" radius={[2, 2, 0, 0]} barSize={8} />
                  <Bar dataKey="Faltas" fill="#ef4444" radius={[2, 2, 0, 0]} barSize={8} />
                </BarChart>
              </ResponsiveContainer>
            </div>

            <div className="flex-[1] flex flex-col gap-2 min-w-[220px] max-w-[250px]">
              
              <div className="flex-1 bg-emerald-50 rounded-md border border-emerald-200 p-2 flex flex-col overflow-hidden">
                <h3 className="text-[9px] font-black text-emerald-800 uppercase mb-1.5 flex items-center border-b border-emerald-200 pb-1">
                  <Award size={12} className="mr-1" /> Top Rendimiento
                </h3>
                <div className="flex flex-col gap-1 overflow-y-auto custom-scrollbar">
                  {analisisPersonal.mejores.length > 0 ? analisisPersonal.mejores.map((w, i) => (
                    <div key={w.id} className="flex justify-between items-center text-[9px] bg-white p-1 rounded shadow-sm border border-emerald-100">
                      <span className="font-bold text-slate-700 truncate max-w-[120px]">{i+1}. {w.name}</span>
                      <span className="text-emerald-600 font-black">{w.asistencias} A</span>
                    </div>
                  )) : <span className="text-[9px] text-emerald-600/70 italic">Sin datos...</span>}
                </div>
              </div>

              <div className="flex-1 bg-red-50 rounded-md border border-red-200 p-2 flex flex-col overflow-hidden">
                <h3 className="text-[9px] font-black text-red-800 uppercase mb-1.5 flex items-center border-b border-red-200 pb-1">
                  <AlertTriangle size={12} className="mr-1" /> Alertas Personal
                </h3>
                <div className="flex flex-col gap-1 overflow-y-auto custom-scrollbar">
                  {analisisPersonal.peores.length > 0 ? analisisPersonal.peores.map((w, i) => (
                    <div key={w.id} className="flex justify-between items-center text-[9px] bg-white p-1 rounded shadow-sm border border-red-100">
                      <span className="font-bold text-slate-700 truncate max-w-[120px]">{i+1}. {w.name}</span>
                      <div className="flex gap-1">
                        {w.faltas > 0 && <span className="text-red-600 font-black">{w.faltas} F</span>}
                        {w.tardanzas > 0 && <span className="text-amber-600 font-black">{w.tardanzas} T</span>}
                      </div>
                    </div>
                  )) : <span className="text-[9px] text-red-600/70 italic">Sin alertas.</span>}
                </div>
              </div>

              <div className="flex-1 bg-orange-50 rounded-md border border-orange-200 p-2 flex flex-col overflow-hidden">
                <h3 className="text-[9px] font-black text-orange-800 uppercase mb-1.5 flex items-center border-b border-orange-200 pb-1">
                  <AlertTriangle size={12} className="mr-1" /> Días Mayor Ausentismo
                </h3>
                <div className="flex flex-col gap-1 overflow-y-auto custom-scrollbar">
                  {diasCriticos.length > 0 ? diasCriticos.map((d, i) => (
                    <div key={i} className="flex justify-between items-center text-[9px] bg-white p-1 rounded shadow-sm border border-orange-100">
                      <span className="font-bold text-slate-700">Día {d.dia} ({d.letra})</span>
                      <div className="flex gap-1">
                        {d.faltas > 0 && <span className="text-red-600 font-black">{d.faltas} F</span>}
                        {d.tardanzas > 0 && <span className="text-amber-600 font-black">{d.tardanzas} T</span>}
                      </div>
                    </div>
                  )) : <span className="text-[9px] text-orange-600/70 italic">Asistencia perfecta.</span>}
                </div>
              </div>

            </div>
          </div>

        </div>
      )}
    </div>
  );
}