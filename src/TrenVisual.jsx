import React, { useState, useEffect, useMemo } from 'react';
import { 
  Target, AlertOctagon, Wrench, CheckCircle2, 
  Clock, ArrowRight, Activity, FileWarning 
} from 'lucide-react';

export default function TrenVisual({ leanData = [] }) {
  // Estado local para manejar las acciones correctivas
  const [pdcaList, setPdcaList] = useState([]);

  // --- MAGIA MATEMÁTICA: Detectar Fallos Automáticamente ---
  useEffect(() => {
    // Filtramos las tareas donde el metrado real NO alcanzó al planificado
    const failedTasks = leanData.filter(row => {
      if (!row) return false;
      const plan = Number(row.metradoPlan) || 0;
      const real = Number(row.metradoReal) || 0;
      
      // También verificamos si el usuario forzó un "NO" en la columna cumplió
      const valCumplio = row.cumplio ?? row.estado ?? '';
      const esNo = typeof valCumplio === 'string' && valCumplio.toUpperCase().includes('N');

      return (plan > 0 && real < plan) || esNo;
    });

    // Transformamos los fallos en tarjetas de acción (PDCA)
    const initializedPDCA = failedTasks.map(t => ({
      idUnico: `${t.id || t.codigo}-${t.dia}`,
      dia: t.dia || t.day,
      tarea: t.tarea || t.desc || 'Tarea sin especificar',
      causaInicial: t.motivo || t.tipoCausa || t.comentarioCausa || 'Sin causa reportada',
      // Campos interactivos para el usuario:
      causaRaiz: t.causaRaiz || '',
      accion: t.medidaCorrectiva || '',
      responsable: t.responsable || '',
      resuelto: t.resuelto || false
    }));

    setPdcaList(initializedPDCA);
  }, [leanData]);

  // Funciones para manejar la edición en pantalla
  const handleInputChange = (idUnico, field, value) => {
    setPdcaList(prev => prev.map(item => 
      item.idUnico === idUnico ? { ...item, [field]: value } : item
    ));
  };

  const toggleStatus = (idUnico) => {
    setPdcaList(prev => prev.map(item => 
      item.idUnico === idUnico ? { ...item, resuelto: !item.resuelto } : item
    ));
  };

  // --- KPIs DEL CICLO PDCA ---
  const kpis = useMemo(() => {
    const total = pdcaList.length;
    const resueltos = pdcaList.filter(item => item.resuelto).length;
    const pendientes = total - resueltos;
    
    // Calcular la causa más frecuente
    const causasCount = {};
    pdcaList.forEach(item => {
      const causa = item.causaInicial !== 'Sin causa reportada' ? item.causaInicial : null;
      if (causa) causasCount[causa] = (causasCount[causa] || 0) + 1;
    });
    
    let causaTop = 'N/A';
    let maxCount = 0;
    Object.entries(causasCount).forEach(([causa, count]) => {
      if (count > maxCount) { maxCount = count; causaTop = causa; }
    });

    return { total, resueltos, pendientes, causaTop };
  }, [pdcaList]);

  // --- RENDERIZADO DEL DASHBOARD ---
  return (
    <div className="flex flex-col gap-6 h-full p-4 lg:p-6 bg-[#f4f7f6] overflow-y-auto custom-scrollbar">
      
      {/* 1. ZONA DE KPIs GERENCIALES */}
      <div className="grid grid-cols-1 lg:grid-cols-4 gap-4 shrink-0">
        <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-sm flex items-center justify-between">
          <div>
            <p className="text-[11px] font-bold text-slate-500 uppercase tracking-wide">Incumplimientos Reales</p>
            <p className="text-2xl font-black text-red-600">{kpis.total}</p>
          </div>
          <AlertOctagon size={32} className="text-red-100" />
        </div>
        
        <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-sm flex items-center justify-between">
          <div>
            <p className="text-[11px] font-bold text-slate-500 uppercase tracking-wide">Principal Cuello de Botella</p>
            <p className="text-lg font-black text-slate-700 truncate max-w-[120px]" title={kpis.causaTop}>{kpis.causaTop}</p>
          </div>
          <FileWarning size={32} className="text-amber-100" />
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-4 shadow-sm flex items-center justify-between">
          <div>
            <p className="text-[11px] font-bold text-amber-600 uppercase tracking-wide">Acciones Pendientes</p>
            <p className="text-2xl font-black text-amber-600">{kpis.pendientes}</p>
          </div>
          <Clock size={32} className="text-amber-100" />
        </div>

        <div className="bg-emerald-50 border border-emerald-200 rounded-lg p-4 shadow-sm flex items-center justify-between">
          <div>
            <p className="text-[11px] font-bold text-emerald-700 uppercase tracking-wide">Acciones Resueltas</p>
            <p className="text-2xl font-black text-emerald-700">{kpis.resueltos}</p>
          </div>
          <CheckCircle2 size={32} className="text-emerald-200" />
        </div>
      </div>

      {/* 2. MATRIZ DE MEJORA CONTINUA (PDCA) */}
      <div className="bg-white rounded-lg shadow-sm border border-slate-200 flex-1 flex flex-col min-h-[400px]">
        <div className="p-4 border-b border-slate-200 bg-slate-50 rounded-t-lg flex justify-between items-center">
          <h3 className="text-sm font-bold text-slate-800 uppercase tracking-wide flex items-center">
            <Target className="mr-2 text-red-600" size={18}/> Matriz de Acciones Correctivas (PDCA)
          </h3>
          <span className="text-xs text-slate-500 font-medium">Define la causa raíz y asigna responsables para cada falla de tu PPC.</span>
        </div>

        <div className="overflow-x-auto flex-1">
          <table className="w-full text-left border-collapse">
            <thead className="bg-white sticky top-0 z-10 shadow-sm">
              <tr className="text-[10px] uppercase tracking-wider text-slate-500 font-bold border-b border-slate-200">
                <th className="px-4 py-3 text-center w-16">Día</th>
                <th className="px-4 py-3 min-w-[200px]">Partida Incumplida</th>
                <th className="px-4 py-3 text-center bg-red-50 text-red-600 border-l border-white" title="Motivo registrado en la auditoría">Falla Inicial</th>
                <th className="px-4 py-3 min-w-[200px] border-l border-slate-100">Análisis Causa Raíz (5 Porqués)</th>
                <th className="px-4 py-3 min-w-[200px]">Medida Correctiva</th>
                <th className="px-4 py-3 w-32">Responsable</th>
                <th className="px-4 py-3 text-center border-l border-slate-100">Estado</th>
              </tr>
            </thead>
            <tbody>
              {pdcaList.length > 0 ? pdcaList.map((item) => (
                <tr key={item.idUnico} className={`border-b border-slate-100 transition-colors group ${item.resuelto ? 'bg-emerald-50/30' : 'hover:bg-slate-50'}`}>
                  <td className="px-4 py-3 text-center font-bold text-slate-600">Día {item.dia}</td>
                  <td className="px-4 py-3">
                    <p className="text-xs font-semibold text-slate-800 leading-tight">{item.tarea}</p>
                  </td>

                  {/* CAUSA EXTRAÍDA DE LA BASE DE DATOS */}
                  <td className="px-4 py-3 text-center bg-red-50/50 border-l border-white">
                    <span className="inline-flex px-2 py-1 bg-red-100 text-red-700 text-[10px] font-bold rounded-sm uppercase">
                      {item.causaInicial}
                    </span>
                  </td>

                  {/* INPUTS INTERACTIVOS DE INGENIERÍA */}
                  <td className="px-4 py-3 border-l border-slate-100">
                    <input 
                      type="text" 
                      value={item.causaRaiz} 
                      onChange={(e) => handleInputChange(item.idUnico, 'causaRaiz', e.target.value)}
                      placeholder="Ej. Proveedor se retrasó..."
                      className="w-full text-xs p-1.5 border border-transparent hover:border-slate-300 focus:border-[#005a9e] focus:bg-blue-50 outline-none rounded bg-transparent transition-all"
                      disabled={item.resuelto}
                    />
                  </td>
                  <td className="px-4 py-3">
                    <div className="flex items-center">
                      <ArrowRight size={14} className="text-slate-300 mr-2 shrink-0"/>
                      <input 
                        type="text" 
                        value={item.action} 
                        onChange={(e) => handleInputChange(item.idUnico, 'accion', e.target.value)}
                        placeholder="Ej. Cambiar de proveedor"
                        className="w-full text-xs p-1.5 border border-transparent hover:border-slate-300 focus:border-[#005a9e] focus:bg-blue-50 outline-none rounded bg-transparent transition-all font-medium text-[#005a9e]"
                        disabled={item.resuelto}
                      />
                    </div>
                  </td>
                  <td className="px-4 py-3">
                    <input 
                      type="text" 
                      value={item.responsable} 
                      onChange={(e) => handleInputChange(item.idUnico, 'responsable', e.target.value)}
                      placeholder="Nombre..."
                      className="w-full text-[11px] p-1.5 border border-transparent hover:border-slate-300 focus:border-amber-400 focus:bg-amber-50 outline-none rounded bg-transparent transition-all text-slate-600 font-semibold uppercase"
                      disabled={item.resuelto}
                    />
                  </td>

                  {/* ESTADO GLOBAL DE LA ACCIÓN */}
                  <td className="px-4 py-3 text-center border-l border-slate-100">
                    <button 
                      onClick={() => toggleStatus(item.idUnico)}
                      className={`flex items-center justify-center w-full px-2 py-1.5 rounded-sm text-[10px] font-bold uppercase tracking-wider transition-colors ${item.resuelto ? 'bg-emerald-500 text-white hover:bg-emerald-600' : 'bg-amber-100 text-amber-700 hover:bg-amber-200'}`}
                    >
                      {item.resuelto ? ( <><CheckCircle2 size={12} className="mr-1"/> Resuelto</> ) : ( <><Wrench size={12} className="mr-1"/> Pendiente</> )}
                    </button>
                  </td>
                </tr>
              )) : (
                <tr>
                  <td colSpan="7" className="py-12 text-center text-slate-400">
                    <Activity size={48} className="mx-auto mb-3 opacity-20 text-emerald-500" />
                    <p className="text-sm font-semibold text-emerald-600">¡PPC Perfecto!</p>
                    <p className="text-xs">No se registraron incumplimientos en esta semana.</p>
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}