import React, { useMemo } from 'react';
import { 
  BarChart, Bar, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, 
  ResponsiveContainer, ComposedChart, Cell, ReferenceLine 
} from 'recharts';
import { Activity, AlertTriangle, Target, CheckCircle2, FileDown, Printer, ListTodo } from 'lucide-react';

export default function LeanDashboard({ leanData = [] }) {
  // --- MOTOR ANALÍTICO LEAN ---
  const { kpis, chartData, cncData, tableData } = useMemo(() => {
    // Solo analizamos tareas que fueron programadas
    const validTasks = leanData.filter(t => t.metradoPlan > 0);

    let totalPlan = validTasks.length;
    let totalComp = validTasks.filter(t => t.metradoReal >= t.metradoPlan).length;
    let globalPPC = totalPlan > 0 ? (totalComp / totalPlan) * 100 : 0;

    // 1. Procesamiento de PPC Diario
    const daysMap = {};
    validTasks.forEach(t => {
      const diaNum = String(t.dia).replace(/\D/g, ''); 
      if (!daysMap[diaNum]) daysMap[diaNum] = { diaLabel: `Día ${diaNum}`, diaNum: parseInt(diaNum), planificadas: 0, ejecutadas: 0, causas: [] };
      
      daysMap[diaNum].planificadas++;
      if (t.metradoReal >= t.metradoPlan) {
        daysMap[diaNum].ejecutadas++;
      } else {
        daysMap[diaNum].causas.push(t.tipoCausa || 'S/J');
      }
    });

    const chartData = Object.values(daysMap)
      .sort((a, b) => a.diaNum - b.diaNum)
      .map(d => ({
        mes: d.diaLabel,
        Planificadas: d.planificadas,
        Ejecutadas: d.ejecutadas,
        PPC: d.planificadas > 0 ? parseFloat(((d.ejecutadas / d.planificadas) * 100).toFixed(1)) : 0,
        FallasStr: d.causas.length > 0 ? d.causas.join(', ') : 'Ninguna'
      }));

    // 2. Procesamiento de CNC
    const cncMap = {};
    validTasks.filter(t => t.metradoReal < t.metradoPlan).forEach(t => {
      const causa = t.tipoCausa || 'SIN JUSTIFICAR';
      cncMap[causa] = (cncMap[causa] || 0) + 1;
    });

    const cncData = Object.keys(cncMap).map(key => ({
      name: key,
      Frecuencia: cncMap[key]
    })).sort((a, b) => b.Frecuencia - a.Frecuencia); 

    return {
      kpis: { totalPlan, totalComp, globalPPC },
      chartData,
      cncData,
      tableData: chartData
    };
  }, [leanData]);

  // --- EXPORTACIÓN NATIVA A EXCEL ---
  const handleExportExcel = () => {
    const table = document.getElementById('tabla-reporte-lean');
    if (!table) {
      alert("No se encontró la tabla para exportar.");
      return;
    }
    const html = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
      <head><meta charset="utf-8"><style>th, td { border: 1px solid #ccc; padding: 6px; text-align: center; font-family: Arial; font-size: 12px; }</style></head><body>
        ${table.outerHTML}
      </body></html>
    `;
    const blob = new Blob([html], { type: 'application/vnd.ms-excel' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Reporte_Semanal_PPC.xls`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const CustomTooltip = ({ active, payload, label }) => {
    if (active && payload && payload.length) {
      return (
        <div className="bg-white p-3 rounded shadow-[0_4px_10px_rgba(0,0,0,0.15)] border border-slate-200">
          <p className="font-black text-slate-800 border-b border-slate-200 pb-1 mb-2 uppercase text-[11px] tracking-wider">{label}</p>
          {payload.map((entry, index) => (
            <div key={index} className="flex justify-between items-center text-[11px] mb-1 gap-4 font-medium">
              <span style={{ color: entry.color }}>{entry.name}:</span>
              <span className="font-bold text-slate-700">
                {entry.name === 'PPC' ? `${entry.value}%` : entry.value}
              </span>
            </div>
          ))}
        </div>
      );
    }
    return null;
  };

  if (leanData.length === 0) {
    return (
      <div className="flex-1 flex flex-col items-center justify-center h-full bg-slate-50 text-slate-400">
        <Activity size={48} className="mb-4 opacity-20" />
        <p className="font-bold uppercase tracking-wider text-xs">No hay datos suficientes para generar el Dashboard.</p>
        <p className="text-[10px]">Asigna Metrados Planificados en el Reporte PPC.</p>
      </div>
    );
  }

  return (
    <div className="flex flex-col p-4 lg:p-6 space-y-6 h-full bg-[#f4f7f6] overflow-y-auto custom-scrollbar">
      
      {/* CABECERA CON BOTONES DE EXPORTACIÓN */}
      <div className="flex flex-col sm:flex-row justify-between items-center bg-white p-4 rounded-lg shadow-sm border border-slate-200 no-print shrink-0">
        <div>
          <h2 className="text-sm font-black text-slate-800 uppercase tracking-tight">Dashboard y Reporte de Producción (PPC)</h2>
          <p className="text-[10px] text-slate-500 font-medium mt-0.5">Métricas de confiabilidad y exportación semanal.</p>
        </div>
        <div className="flex space-x-2 mt-3 sm:mt-0">
          <button onClick={() => window.print()} className="flex items-center justify-center space-x-1.5 px-4 py-2 border border-slate-400 rounded bg-white text-xs font-bold text-slate-700 hover:bg-slate-50 transition-colors shadow-sm">
            <Printer size={14} className="text-slate-600"/> <span>PDF</span>
          </button>
          <button onClick={handleExportExcel} className="flex items-center justify-center space-x-1.5 px-4 py-2 bg-[#137333] border border-[#137333] rounded text-xs font-bold text-white hover:bg-[#0d5224] transition-colors shadow-sm">
            <FileDown size={14}/> <span>Excel</span>
          </button>
        </div>
      </div>

      {/* TARJETAS DE KPIs */}
      <div className="grid grid-cols-1 md:grid-cols-4 gap-4 shrink-0">
        <div className="bg-white p-4 rounded-lg shadow-sm border border-slate-200 border-l-4 border-l-blue-500">
          <div className="flex justify-between items-start">
            <div>
              <p className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Promesas (Plan)</p>
              <h3 className="text-2xl font-black text-slate-800 mt-1">{kpis.totalPlan}</h3>
            </div>
            <div className="p-2 bg-blue-50 rounded"><Target size={18} className="text-blue-600" /></div>
          </div>
        </div>
        
        <div className="bg-white p-4 rounded-lg shadow-sm border border-slate-200 border-l-4 border-l-emerald-500">
          <div className="flex justify-between items-start">
            <div>
              <p className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Promesas Cumplidas</p>
              <h3 className="text-2xl font-black text-emerald-700 mt-1">{kpis.totalComp}</h3>
            </div>
            <div className="p-2 bg-emerald-50 rounded"><CheckCircle2 size={18} className="text-emerald-600" /></div>
          </div>
        </div>

        <div className="bg-white p-4 rounded-lg shadow-sm border border-slate-200 border-l-4 border-l-indigo-600">
          <div className="flex justify-between items-start">
            <div>
              <p className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">PPC Acumulado</p>
              <h3 className="text-2xl font-black text-indigo-700 mt-1">{kpis.globalPPC.toFixed(1)}%</h3>
            </div>
            <div className="p-2 bg-indigo-50 rounded"><Activity size={18} className="text-indigo-600" /></div>
          </div>
        </div>

        <div className={`p-4 rounded-lg shadow-sm border border-slate-200 border-l-4 ${kpis.globalPPC >= 80 ? 'bg-emerald-50 border-l-emerald-500' : kpis.globalPPC >= 60 ? 'bg-amber-50 border-l-amber-500' : 'bg-red-50 border-l-red-500'}`}>
          <div className="flex justify-between items-start">
            <div>
              <p className={`text-[10px] font-bold uppercase tracking-wider ${kpis.globalPPC >= 80 ? 'text-emerald-700' : kpis.globalPPC >= 60 ? 'text-amber-700' : 'text-red-700'}`}>
                Estado del Flujo
              </p>
              <h3 className={`text-lg font-black mt-1 ${kpis.globalPPC >= 80 ? 'text-emerald-800' : kpis.globalPPC >= 60 ? 'text-amber-800' : 'text-red-800'}`}>
                {kpis.globalPPC >= 80 ? 'SALUDABLE' : kpis.globalPPC >= 60 ? 'INESTABLE' : 'CRÍTICO'}
              </h3>
            </div>
            <div className="p-2 bg-white rounded shadow-sm"><AlertTriangle size={18} className={kpis.globalPPC >= 80 ? 'text-emerald-500' : kpis.globalPPC >= 60 ? 'text-amber-500' : 'text-red-500'} /></div>
          </div>
        </div>
      </div>

      {/* ZONA DE GRÁFICOS */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 shrink-0 min-h-[350px]">
        
        {/* Curva PPC */}
        <div className="bg-white rounded-lg shadow-sm border border-slate-200 flex flex-col lg:col-span-2">
          <div className="p-4 border-b border-slate-100 flex justify-between items-center">
             <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider">Curva de Confiabilidad Semanal (PPC)</h3>
             <span className="text-[9px] font-bold bg-slate-100 text-slate-500 px-2 py-1 rounded">Plan vs Real</span>
          </div>
          <div className="flex-1 p-4 w-full h-[300px]">
            <ResponsiveContainer width="100%" height="100%">
              <ComposedChart data={chartData} margin={{ top: 10, right: 10, left: -20, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                <XAxis dataKey="mes" tick={{fontSize: 10, fill: '#64748b', fontWeight: 'bold'}} axisLine={false} tickLine={false} />
                <YAxis yAxisId="left" tick={{fontSize: 10, fill: '#64748b'}} axisLine={false} tickLine={false} />
                <YAxis yAxisId="right" orientation="right" tickFormatter={(val) => `${val}%`} tick={{fontSize: 10, fill: '#4338ca', fontWeight: 'bold'}} domain={[0, 110]} axisLine={false} tickLine={false} />
                <Tooltip content={<CustomTooltip />} />
                <Legend wrapperStyle={{ fontSize: '10px', paddingTop: '10px' }} />
                <ReferenceLine y={80} yAxisId="right" stroke="#10b981" strokeDasharray="3 3" label={{ position: 'top', value: 'Meta Mínima (80%)', fill: '#10b981', fontSize: 9, fontWeight: 'bold' }} />

                <Bar yAxisId="left" dataKey="Planificadas" fill="#cbd5e1" radius={[2, 2, 0, 0]} maxBarSize={40} />
                <Bar yAxisId="left" dataKey="Ejecutadas" fill="#3b82f6" radius={[2, 2, 0, 0]} maxBarSize={40} />
                <Line yAxisId="right" type="monotone" dataKey="PPC" stroke="#4338ca" strokeWidth={3} dot={{r: 4, fill: '#4338ca', strokeWidth: 2, stroke: '#fff'}} activeDot={{r: 6}} />
              </ComposedChart>
            </ResponsiveContainer>
          </div>
        </div>

        {/* CNC */}
        <div className="bg-white rounded-lg shadow-sm border border-slate-200 flex flex-col">
          <div className="p-4 border-b border-slate-100 flex justify-between items-center">
             <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider">Causas de Incumplimiento</h3>
             <span className="text-[9px] font-bold bg-red-50 text-red-600 border border-red-100 px-2 py-1 rounded">Frecuencia</span>
          </div>
          <div className="flex-1 p-4 w-full h-[300px]">
            {cncData.length > 0 ? (
              <ResponsiveContainer width="100%" height="100%">
                <BarChart layout="vertical" data={cncData} margin={{ top: 0, right: 20, left: 10, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" horizontal={true} vertical={false} stroke="#f1f5f9" />
                  <XAxis type="number" hide />
                  <YAxis dataKey="name" type="category" tick={{fontSize: 9, fontWeight: 'bold', fill: '#475569'}} width={80} axisLine={false} tickLine={false} />
                  <Tooltip cursor={{fill: '#f8fafc'}} contentStyle={{ fontSize: '11px', borderRadius: '4px', border: '1px solid #e2e8f0' }} />
                  <Bar dataKey="Frecuencia" fill="#ef4444" radius={[0, 4, 4, 0]} barSize={25}>
                    {cncData.map((entry, index) => (
                      <Cell key={`cell-${index}`} fill={index === 0 ? '#dc2626' : index === 1 ? '#ef4444' : '#f87171'} />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            ) : (
              <div className="h-full w-full flex flex-col items-center justify-center text-slate-400">
                <CheckCircle2 size={32} className="mb-2 text-emerald-400 opacity-50" />
                <p className="text-[10px] uppercase font-bold text-center">Sin incumplimientos registrados</p>
              </div>
            )}
          </div>
        </div>

      </div>

      {/* NUEVO: TABLA REPORTE PARA EXPORTAR */}
      <div className="bg-white rounded-lg shadow-sm border border-slate-200 overflow-hidden shrink-0 mt-4">
        <div className="p-4 border-b border-slate-100 flex items-center">
           <ListTodo size={16} className="text-[#005a9e] mr-2"/>
           <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider">Reporte Tabular Semanal (Consolidado)</h3>
        </div>
        <div className="overflow-x-auto">
          <table id="tabla-reporte-lean" className="w-full text-left border-collapse">
            <thead className="bg-[#f8fafc] border-b border-slate-200 text-[10px] uppercase text-slate-600 font-bold">
              <tr>
                <th className="p-3 text-center border-r border-slate-200">Día / Fecha</th>
                <th className="p-3 text-center border-r border-slate-200 bg-blue-50/50">Tareas Planificadas</th>
                <th className="p-3 text-center border-r border-slate-200 bg-blue-50/50">Tareas Ejecutadas</th>
                <th className="p-3 text-center border-r border-slate-200 bg-indigo-50 text-indigo-800">% PPC Diario</th>
                <th className="p-3 text-left">Resumen de Fallas (CNC)</th>
              </tr>
            </thead>
            <tbody className="text-[11px] text-slate-800 font-medium">
              {tableData.length === 0 ? (
                <tr><td colSpan="5" className="p-4 text-center text-slate-400">No hay data para tabular.</td></tr>
              ) : (
                tableData.map((row, index) => (
                  <tr key={index} className="border-b border-slate-100 hover:bg-slate-50 transition-colors">
                    <td className="p-3 text-center font-bold text-slate-600 border-r border-slate-100">{row.mes}</td>
                    <td className="p-3 text-center border-r border-slate-100">{row.Planificadas}</td>
                    <td className="p-3 text-center border-r border-slate-100 text-blue-700 font-bold">{row.Ejecutadas}</td>
                    <td className="p-3 text-center border-r border-slate-100">
                      <span className={`px-2 py-1 rounded-sm text-[10px] font-bold ${row.PPC >= 80 ? 'bg-emerald-100 text-emerald-800' : 'bg-red-100 text-red-800'}`}>
                        {row.PPC}%
                      </span>
                    </td>
                    <td className="p-3 text-left text-red-600 text-[10px] uppercase">{row.FallasStr}</td>
                  </tr>
                ))
              )}
            </tbody>
            {/* Pie de tabla con totales */}
            {tableData.length > 0 && (
              <tfoot className="bg-slate-800 text-white text-[10px] uppercase font-bold">
                <tr>
                  <td className="p-3 text-center border-r border-slate-700">Total Acumulado</td>
                  <td className="p-3 text-center border-r border-slate-700">{kpis.totalPlan}</td>
                  <td className="p-3 text-center border-r border-slate-700">{kpis.totalComp}</td>
                  <td className="p-3 text-center border-r border-slate-700 text-emerald-400 text-xs">{kpis.globalPPC.toFixed(1)}%</td>
                  <td className="p-3 text-center">-</td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      </div>

    </div>
  );
}