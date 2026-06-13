import React, { useState, useMemo, useRef, useEffect, startTransition } from 'react';
import { useReactToPrint } from 'react-to-print';
import ExcelJS from 'exceljs';
import { 
  LayoutDashboard, ListChecks, ListTodo, TrendingUp, FileDown, AlertTriangle, ShieldAlert,
  Briefcase, Plus, Activity, ArrowUpRight, ArrowDownRight, BookOpen,
  ShieldCheck, Bell, Cloud, ChevronDown, PieChart, 
  BarChart2, FileText, Settings, Calendar, GitCommit, Trash2, CalendarDays, 
  X, PlusCircle, MinusCircle, CheckSquare, Wallet, Upload, Printer, Calculator, Layers, Search, Save, FolderOpen, Lock, Unlock, GitCompare, UploadCloud, FileSpreadsheet
} from 'lucide-react';
import { 
  LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, ReferenceLine, Cell, LabelList, ComposedChart, Area, PieChart as GraficoTorta, Pie 
} from 'recharts';
import LeanDashboard from './LeanDashboard';
import TrenVisual from './TrenVisual';
import GestionPersonal from './GestionPersonal';
import localforage from 'localforage';
// =================================================================
// FASE 1: ACELERADOR GRÁFICO (React.memo) PARA LA PIZARRA LEAN
// Aísla el procesamiento del DOM para que el .exe no tenga lag.
// =================================================================
const CeldaLean = React.memo(({ 
  sector, dia, tareasHoy, isWeekend,
  onDragOver, onDrop, onDragStartBoard, onAbrirRestricciones, onToggleCompleteTask, onRemoveTask 
}) => {
  return (
    <td className={`p-1 border-r border-slate-200 h-20 align-top w-[100px] min-w-[100px] ${isWeekend ? 'bg-red-50/30' : ''}`}>
      <div 
        className="w-full h-full min-h-[4rem] bg-slate-50/30 rounded border border-dashed border-slate-300 p-0.5 flex flex-col gap-1 transition-colors hover:bg-blue-50/50" 
        onDragOver={onDragOver} 
        onDrop={(e) => onDrop(e, sector, dia)}
      >
        {tareasHoy.map(tarea => {
          const isSelfLiberada = tarea.isLiberada !== false;
          const isLiberadaEfectiva = isSelfLiberada && !tarea.isPredecesoraBloqueada;
          const motivoMostrar = tarea.isPredecesoraBloqueada ? `Esperando a: ${tarea.predecesora}` : tarea.motivo;
          
          const bgColors = ['bg-[#005a9e] border-[#004070]', 'bg-[#f97316] border-[#c25a12]', 'bg-[#10b981] border-[#0d9467]', 'bg-[#ef4444] border-[#b93333]', 'bg-[#8b5cf6] border-[#6b45c2]', 'bg-[#f59e0b] border-[#c07c08]'];
          const cIdx = tarea.codigo ? parseInt(tarea.codigo.replace(/\D/g, '') || '0') % bgColors.length : 0;
          const isDone = tarea.isCompleted;

          return (
            <div key={tarea.id} draggable={!isDone} onDragStart={(e) => !isDone && onDragStartBoard(e, tarea.id)} className={`group relative ${bgColors[cIdx]} text-white border-b-2 p-1 rounded shadow-sm transition-all flex flex-col gap-0.5 ${isDone ? 'opacity-60 grayscale cursor-default' : 'cursor-grab active:cursor-grabbing hover:brightness-115'}`}>
              
              {tarea.predecesora && !isDone && (
                <div className="absolute -left-1 -top-1.5 bg-slate-800 text-amber-400 font-black text-[7px] px-1 py-0.5 rounded shadow-md border border-slate-600 z-30" title={`Depende de la partida: ${tarea.predecesora}`}>
                  🔗 {tarea.predecesora}
                </div>
              )}

              {isDone && (
                <div className="absolute inset-0 bg-white/20 backdrop-blur-[1px] flex items-center justify-center z-10 rounded pointer-events-none">
                  <span className="bg-emerald-600 text-white font-black text-[8px] px-1.5 py-0.5 rounded-sm shadow-md transform -rotate-12 uppercase">
                    Ejecutado ✓
                  </span>
                </div>
              )}

              <div className="flex justify-between items-center relative z-20">
                <div className="flex items-center gap-1">
                  <div onClick={(e) => { e.stopPropagation(); if(!isDone) onAbrirRestricciones(tarea.id); }} className={`w-2 h-2 rounded-full border border-white/40 cursor-pointer shadow-sm ${isDone ? 'bg-slate-400' : (isLiberadaEfectiva ? 'bg-green-400 hover:scale-125' : (tarea.isPredecesoraBloqueada ? 'bg-amber-400' : 'bg-red-500 animate-pulse'))}`} title={isDone ? "Tarea finalizada" : "Clic para auditar"}/>
                  <span className={`text-[8px] font-black px-1 rounded ${isDone ? 'bg-slate-800/50' : 'bg-black/20'}`}>{tarea.codigo || '-'}</span>
                </div>
                <div className="flex gap-0.5">
                  <button onClick={(e) => { e.stopPropagation(); onToggleCompleteTask(tarea.id); }} className={`opacity-0 group-hover:opacity-100 text-white hover:bg-emerald-600 rounded-full w-3 h-3 flex items-center justify-center text-[8px] font-bold transition-all shadow-md ${isDone ? 'bg-slate-600' : 'bg-emerald-500'}`} title={isDone ? "Desmarcar completada" : "Marcar como Ejecutada"}>✓</button>
                  <button onClick={(e) => { e.stopPropagation(); onRemoveTask(tarea.id); }} className="opacity-0 group-hover:opacity-100 text-white bg-red-500 hover:bg-red-600 rounded-full w-3 h-3 flex items-center justify-center text-[8px] font-bold shadow-md transition-all">✕</button>
                </div>
              </div>
              <span className={`text-[8px] font-bold leading-tight line-clamp-2 pr-1 relative z-20 ${isDone ? 'line-through opacity-80' : ''}`}>{tarea.nombre}</span>
              {!isLiberadaEfectiva && !isDone && (
                <span className="text-[6px] font-black bg-black/40 text-red-100 px-1 py-0.5 rounded uppercase tracking-wider truncate relative z-20">
                  {tarea.isPredecesoraBloqueada ? '🔒 ' : '⚠️ '}{motivoMostrar}
                </span>
              )}
            </div>
          );
        })}
      </div>
    </td>
  );
}, (prevProps, nextProps) => {
  // EL SECRETO DE LA VELOCIDAD: Compara matemáticamente si la celda cambió. Si no, anula el redibujo (render).
  return (
    prevProps.sector === nextProps.sector &&
    prevProps.dia === nextProps.dia &&
    prevProps.isWeekend === nextProps.isWeekend &&
    JSON.stringify(prevProps.tareasHoy) === JSON.stringify(nextProps.tareasHoy)
  );
});
// --- SISTEMA MULTI-PROYECTO (MOCK) ---
const projectsDB = [
  { id: 'P001', name: 'Cisterna Subterránea', durationMonths: 4, status: 'En Ejecución' },
  { id: 'P002', name: 'Muro de Contención', durationMonths: 3, status: 'Planificación' }
];

// --- ESTRUCTURA BASE DE COSTOS (AC) ---
const baseAC = { mo: 0, mat: 0, eq: 0, sub: 0, ot: 0 };
const initialWBS = [];

const formatCurrency = (val) => `${val.toLocaleString('es-PE', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
const formatNumber = (val) => val.toLocaleString('es-PE', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export default function App() {
const saveTimerRef = useRef(null);

  
  // ========================================================
  // MOTOR DE EXPORTACIÓN A PDF (Configuración A4 Segura)
  // ========================================================
  const reporteRef = useRef();

  const generarPDF = useReactToPrint({
    contentRef: reporteRef,
    documentTitle: 'Reporte_Valorizacion_EVM',
    pageStyle: `
      @page { size: A4 landscape; margin: 15mm; }
      @media print { 
        body { -webkit-print-color-adjust: exact; }
        .overflow-y-auto, .overflow-x-auto, .overflow-x-hidden, .overflow-hidden { overflow: visible !important; height: auto !important; }
        .recharts-wrapper { position: relative !important; min-height: 250px !important; }
        table, tr, .grid > div, section { page-break-inside: avoid; }
      }
    `,
  });

 // ========================================================
  // MOTOR DE EXCEL AVANZADO (Estructura Matricial y Acabados)
  // ========================================================
  const exportarExcel = async () => {
    const tabla = document.getElementById('tabla-valorizacion');
    if (!tabla) {
      setErrorMessage("⚠️ No se encontró la tabla. Asegúrate de estar en la pestaña 'Hoja de Valorización'.");
setTimeout(() => setErrorMessage(null), 3000);
      return;
    }

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Valorización Mensual', {
      views: [{ showGridLines: true }]
    });

    // 1. REPARACIÓN ESTRUCTURAL: Construir una matriz perfecta que respete los ColSpans
    const filasHTML = tabla.querySelectorAll('tr');
    const matriz = [];
    for (let i = 0; i < filasHTML.length; i++) matriz.push([]);

    filasHTML.forEach((fila, rowIndex) => {
      const celdas = fila.querySelectorAll('th, td');
      let colIndex = 0;
      
      celdas.forEach(celda => {
        // Encontrar la siguiente columna vacía (para evitar sobreescribir por colSpans previos)
        while (matriz[rowIndex][colIndex] !== undefined) colIndex++;
        
        // Limpiamos los "badges" de la UI web
        let texto = celda.innerText.replace(/En Ejecución|Pendiente/g, '').trim();
        let numero = parseFloat(texto.replace(/S\/\s?|,/g, ''));
        
        // CORRECCIÓN DE PORCENTAJES: Si tiene el símbolo %, lo dividimos entre 100 para Excel
        if (texto.includes('%') && !isNaN(numero)) {
           numero = numero / 100;
        }

        const valor = (!isNaN(numero) && texto !== '') ? numero : texto;

        const rowSpan = parseInt(celda.getAttribute('rowspan')) || 1;
        const colSpan = parseInt(celda.getAttribute('colspan')) || 1;

        // Rellenar la matriz simulando el espacio que ocupa la celda combinada
        for (let r = 0; r < rowSpan; r++) {
          for (let c = 0; c < colSpan; c++) {
             matriz[rowIndex + r][colIndex + c] = (r === 0 && c === 0) ? valor : null;
          }
        }
      });
    });

    // 2. PALETA DE ACABADOS CORPORATIVOS
    const colorCabeceraPrincipal = '1A2233'; 
    const colorCabeceraSecundaria = '2C3E50'; 
    const colorFilasTitulo = 'E2E8F0'; // Gris elegante para partidas principales       
    const colorTotales = 'F1F5F9';     // Azul clarito para sumatorias

    const bordeDelgado = {
      top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
      left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
      bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
      right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
    };

    // 3. VACIADO DE DATOS A EXCEL Y PINTADO CELDA POR CELDA
    matriz.forEach((filaDatos, indexFila) => {
      const excelRow = worksheet.addRow(filaDatos.map(v => v === null ? '' : v));

      // Detectamos qué tipo de fila es para darle su color
      const val0 = filaDatos[0] ? filaDatos[0].toString().toUpperCase() : '';
      const esFilaTotales = val0.includes('COSTO') || val0.includes('TOTAL') || val0.includes('IGV') || val0.includes('UTILIDAD') || val0.includes('GASTOS');
      const esFilaTituloPartida = val0 === '1' || val0 === '2' || val0 === '3' || val0 === '4' || val0 === '5';

      excelRow.eachCell((currentCell, colNumber) => {
        const indexCelda = colNumber - 1; 
        currentCell.border = bordeDelgado;
        currentCell.font = { name: 'Calibri', size: 10 };
        currentCell.alignment = { vertical: 'middle' };

        // Cabeceras (Filas 1 y 2 de Excel)
        if (indexFila === 0) {
          currentCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: colorCabeceraPrincipal } };
          currentCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFF' } };
          currentCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } 
        else if (indexFila === 1) {
          currentCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: colorCabeceraSecundaria } };
          currentCell.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FFFFFF' } };
          currentCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        } 
        // Cuerpo de la tabla
        else {
          if (esFilaTituloPartida) {
            currentCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: colorFilasTitulo } };
            currentCell.font = { name: 'Calibri', size: 10, bold: true };
          } 
          else if (esFilaTotales) {
            currentCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: colorTotales } };
            currentCell.font = { name: 'Calibri', size: 10, bold: true };
          }

          // Alineaciones específicas
          if (indexCelda === 0 || indexCelda === 2) {
            currentCell.alignment = { horizontal: 'center', vertical: 'middle' }; // Item y Und
          } else if (indexCelda === 1) {
            currentCell.alignment = { horizontal: 'left', vertical: 'middle' }; // Descripciones
          } else {
            currentCell.alignment = { horizontal: 'right', vertical: 'middle' }; // Números
            
            // CONFIGURACIÓN MATEMÁTICA DE EXCEL (Soles y Porcentajes)
            if (typeof currentCell.value === 'number') {
              if ([4, 5, 7, 10, 13, 16].includes(indexCelda)) {
                currentCell.numFmt = '"S/"#,##0.00'; // Columnas de Dinero
              } else if ([8, 11, 14, 17].includes(indexCelda)) {
                currentCell.numFmt = '0.00%'; // Columnas de Porcentaje
              } else if ([3, 6, 9, 12, 15].includes(indexCelda)) {
                currentCell.numFmt = '#,##0.00'; // Columnas de Metrados puros
              }
            }
          }
        }
      });

      // Combinar las columnas A, B y C solo en las filas de Subtotales y Totales
      if (esFilaTotales) {
        worksheet.mergeCells(`A${indexFila + 1}:C${indexFila + 1}`);
      }
    });

    // 4. COMBINACIÓN DE LAS CABECERAS SUPERIORES
    worksheet.mergeCells('A1:A2'); // ITEM
    worksheet.mergeCells('B1:B2'); // DESCRIPCIÓN
    worksheet.mergeCells('C1:C2'); // UND
    worksheet.mergeCells('D1:F1'); // PRESUPUESTO CONTRATADO
    worksheet.mergeCells('G1:I1'); // AVANCE ANTERIOR
    worksheet.mergeCells('J1:L1'); // AVANCE ACTUAL
    worksheet.mergeCells('M1:O1'); // AVANCE ACUMULADO
    worksheet.mergeCells('P1:R1'); // SALDO POR VALORIZAR

    // 5. ANCHOS TOPOGRÁFICOS DE LAS COLUMNAS
    worksheet.getColumn(1).width = 8;   // Item
    worksheet.getColumn(2).width = 50;  // Partida
    worksheet.getColumn(3).width = 8;   // Und
    for (let col = 4; col <= 18; col++) {
      worksheet.getColumn(col).width = 14; // Columnas numéricas uniformes
    }

    // Inmovilizar las 2 primeras filas y las 2 primeras columnas para navegar fácil
    worksheet.views = [{ state: 'frozen', xSplit: 2, ySplit: 2 }];

    // 6. DESCARGA
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const ancla = document.createElement('a');
    ancla.href = url;
    ancla.download = `Valorizacion_EVM_Profesional.xlsx`;
    ancla.click();
    window.URL.revokeObjectURL(url);
  };
  // --- SISTEMA DE LICENCIAS (ANTI-PIRATERÍA) ---
  const [machineCode, setMachineCode] = useState('');
  const [errorMessage, setErrorMessage] = useState(null);
  const [confirmDialog, setConfirmDialog] = useState({ isOpen: false, message: '', onConfirm: null });
  const [isActivated, setIsActivated] = useState(false);
  const [activationInput, setActivationInput] = useState('');
  const [activeTab, setActiveTab] = useState('plan');
  const [qcItems, setQcItems] = useState([]);
  const [activeProject, setActiveProject] = useState(projectsDB[0]);
  const [items, setItems] = useState(initialWBS);
  const [globalLock, setGlobalLock] = useState(true);
  const [globalPwd, setGlobalPwd] = useState('');
  const [globalError, setGlobalError] = useState('');
  const [dashMonth, setDashMonth] = useState(1);
  const [execMonth, setExecMonth] = useState(1);
  // --- NUEVO ESTADO: FACTOR K (FÓRMULA POLINÓMICA) ---
  const [kFactors, setKFactors] = useState({});
  const getKFactor = (m) => kFactors[m] !== undefined ? kFactors[m] : 1.000;
  const [planMode, setPlanMode] = useState('percent'); 
  const [editingItem, setEditingItem] = useState(null); 
  const [modalData, setModalData] = useState({ start: '', end: '', qty: 0, price: 0 });
  // --- ESTADOS PARA COMPARADOR DE OBRAS ---
  const [compareA, setCompareA] = useState('current'); // 'current' usa la obra actual
  const [compareB, setCompareB] = useState(null); // Aquí se guardará el JSON importado

  const handleLoadCompare = (e, setCompareState) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const json = JSON.parse(event.target.result);
        
        // Verificamos si el JSON tiene la estructura correcta de tu sistema (items + projectConfig)
        if (json.items && json.projectConfig) {
           setCompareState(json);
        } else {
           alert("⚠️ El archivo cargado no contiene una estructura de proyecto válida (.evm o .json).");
        }
      } catch (error) {
        alert("❌ Error: El archivo no es un formato válido o está corrupto.");
      }
    };
    reader.readAsText(file);
    e.target.value = ''; 
  };
  const [projectConfig, setProjectConfig] = useState({
    name: 'Cisterna Subterránea',
    client: 'FREMIOT STUDIO 3D',
    location: 'Lima, Perú',
    startDate: '2026-05-01',
    endDate: '2026-08-31',
    
    // --- NUEVOS DATOS DEL CAJETÍN SAAS ---
    companyName: 'FREMIOT STUDIO 3D',
    companySubtitle: 'Diseño y Visualización Arquitectónica',
    specialty: 'ESTRUCTURAS',
    responsible: 'F. HERRERA',
    
    // --- VARIABLES: PIE DE PRESUPUESTO ---
    retPercent: 10,
    ggPercent: 10,
    utilPercent: 8,
    igvPercent: 18,
    retencionPercent: 10,
    
    // --- NUEVO: PORCENTAJES DE ADELANTOS (AMORTIZACIONES) ---
    adelantoDirectoPercent: 0,
    adelantoMaterialesPercent: 0
  });
  const [isConfigOpen, setIsConfigOpen] = useState(false);
// --- SISTEMA DE SEGURIDAD (MODO CANDADO) ---
  const [isLocked, setIsLocked] = useState(true); // Empieza bloqueado por defecto
  // Estados para el modal de auditoría (reemplaza los window.confirm)
const [auditModal, setAuditModal] = useState({
  isOpen: false,
  partida: null,
  step: 0,
  answers: { planos: false, materiales: false, permisos: false, operarios: false },
  predecesora: '',
  targetSector: null,
  targetDia: null,
  isEditing: false,        // <-- NUEVO
  editingTaskId: null      // <-- NUEVO
});

// Estados para el modal de causa raíz
const [reasonModal, setReasonModal] = useState({
  isOpen: false,
  motivo: '',
  fechaSolucion: '',
  onComplete: null
});
  const [isPasswordModalOpen, setIsPasswordModalOpen] = useState(false);  // <--- NUEVA
const [passwordInput, setPasswordInput] = useState('');                  // <--- NUEVA
const [passwordError, setPasswordError] = useState('');                  // <--- NUEVA


 const handleToggleLock = () => {
    // --- VERSIÓN WEB BETA: Desbloqueo directo con 1 clic (sin clave) ---
    setIsLocked(!isLocked);
    if (isLocked) {
      setErrorMessage("🔓 Modo Edición Desbloqueado.");
      setTimeout(() => setErrorMessage(null), 2500);
    }

    /* --- CÓDIGO ORIGINAL PARA TU .EXE FINAL (Guárdalo aquí) ---
    if (isLocked) {
      setPasswordInput('');
      setPasswordError('');
      setIsPasswordModalOpen(true);
    } else {
      setIsLocked(true);
    }
    --------------------------------------------------------- */
  };
const handlePasswordSubmit = () => {
  if (passwordInput === "Fremiot2026") {
    setIsLocked(false);
    setIsPasswordModalOpen(false);
    setPasswordInput('');
    setPasswordError('');
    setErrorMessage("🔓 Modo Edición Desbloqueado.");
    setTimeout(() => setErrorMessage(null), 2500);
  } else {
    setPasswordError("❌ Clave incorrecta");
    setPasswordInput('');
  }
};
  const [pausingItem, setPausingItem] = useState(null);
  const [pauseData, setPauseData] = useState({ reason: '', start: '', end: '', cost: 0, qty: 0 });
  
  const [isCalcOpen, setIsCalcOpen] = useState(false);
  const [calcState, setCalcState] = useState({ display: '0', equation: '', hasResult: false });
  const [searchAnalisis, setSearchAnalisis] = useState('');
// --- ESTADOS PARA TRENES DE TRABAJO (LEAN) ---
  const [leanSectors, setLeanSectors] = useState(['Sector 1 (Ejes A-B)', 'Sector 2 (Ejes B-C)', 'Sector 3 (Ejes C-D)']);
  // --- 🗓️ CALENDARIO INTELIGENTE PARA PIZARRA ---
  const [pizarraMeta, setPizarraMeta] = useState(() => {
    const saved = localStorage.getItem('lean_pizarra_meta');
    return saved ? JSON.parse(saved) : {
      mes: (new Date().getMonth() + 1).toString().padStart(2, '0'),
      anio: new Date().getFullYear().toString(),
      diaInicio: 1 // <-- NUEVO: Memoria para guardar tu día de arranque
    };
  });
  useEffect(() => localStorage.setItem('lean_pizarra_meta', JSON.stringify(pizarraMeta)), [pizarraMeta]);

  const getDiaLetraPizarra = (diaNum) => {
    if (!pizarraMeta.anio || !pizarraMeta.mes) return '';
    const d = new Date(parseInt(pizarraMeta.anio), parseInt(pizarraMeta.mes) - 1, diaNum);
    if (d.getMonth() !== parseInt(pizarraMeta.mes) - 1) return '';
    const letras = ['D', 'L', 'M', 'M', 'J', 'V', 'S'];
    return letras[d.getDay()];
  };

  // MAGIA LEAN: Calculamos cuántos días tiene el mes y arrancamos desde el día que elijas
  const diasEnElMes = new Date(parseInt(pizarraMeta.anio), parseInt(pizarraMeta.mes), 0).getDate();
  const inicioNum = parseInt(pizarraMeta.diaInicio) || 1;
  const startDay = Math.min(Math.max(1, inicioNum), diasEnElMes); // Evita errores si pones día 35
  const leanDays = Array.from({ length: diasEnElMes - startDay + 1 }, (_, i) => startDay + i);
  const [leanData, setLeanData] = useState([]);
  const [leanView, setLeanView] = useState('board'); 
  // --- AUTO-GUARDADO SILENCIOSO DE DATOS CRÍTICOS (SIN LÍMITE DE TAMAÑO) ---

/*
useEffect(() => {

   if (saveTimerRef.current) clearTimeout(saveTimerRef.current);



   saveTimerRef.current = setTimeout(() => {

     if (items && items.length > 0) localforage.setItem('evm_items', items);

     if (kFactors && Object.keys(kFactors).length > 0) localforage.setItem('evm_kFactors', kFactors);

     if (projectConfig) localforage.setItem('evm_projectConfig', projectConfig);

     if (leanData) localforage.setItem('miObraLeanData', leanData);

     if (leanSectors) localforage.setItem('miObraLeanSectors', leanSectors);

   }, 1500); 



   return () => clearTimeout(saveTimerRef.current);

}, [items, kFactors, projectConfig, leanData, leanSectors]);
*/
  // --- MEMORIA AUTOMÁTICA Y VERIFICACIÓN DE LICENCIA ---
  useEffect(() => {
    // 1. Generar o leer el Código de Equipo único de esta PC
    let storedCode = localStorage.getItem('evm_machine_code');
    if (!storedCode) {
      // Si es la primera vez que abre el .exe, crea un código aleatorio de 6 letras/números
      storedCode = Math.random().toString(36).substring(2, 8).toUpperCase();
      localStorage.setItem('evm_machine_code', storedCode);
    }
    setMachineCode(storedCode);

    // 2. LA FÓRMULA SECRETA (Tu algoritmo generador de claves)
    const secretKey = storedCode.split('').reverse().join('') + "-FRM";

    // 3. Verificar si ya está activado
    const storedLicense = localStorage.getItem('evm_license_key');
    if (storedLicense === secretKey) {
      setIsActivated(true);
      
      // 4. NUEVO MOTOR DE CARGA ASÍNCRONA (LOCALFORAGE - SIN LÍMITE DE MB)
      const cargarDatosGuardados = async () => {
        try {
          // Pedimos los datos a la base de datos local y ESPERAMOS (await)
          const savedItems = await localforage.getItem('evm_items');
          const savedConfig = await localforage.getItem('evm_projectConfig');
          const savedKFactors = await localforage.getItem('evm_kFactors');
          const savedLeanData = await localforage.getItem('miObraLeanData');
          const savedLeanSectors = await localforage.getItem('miObraLeanSectors');

          // Inyectamos los datos en el sistema solo si existen
          if (savedItems && savedItems.length > 0) setItems(savedItems);
          if (savedConfig) setProjectConfig(savedConfig);
          if (savedKFactors) setKFactors(savedKFactors);
          if (savedLeanData) setLeanData(savedLeanData);
          if (savedLeanSectors) setLeanSectors(savedLeanSectors);

        } catch (error) {
          console.error("⚠️ Error crítico al cargar la base de datos local:", error);
        }
      };

      // Ejecutamos la carga
      cargarDatosGuardados();
    }
  }, []);
  const handleActivateApp = () => {
    const expectedKey = machineCode.split('').reverse().join('') + "-FRM";
    if (activationInput.trim().toUpperCase() === expectedKey) {
      localStorage.setItem('evm_license_key', expectedKey);
      setIsActivated(true);
      setErrorMessage("✅ ¡Licencia validada! Software activado con éxito.");
      setTimeout(() => setErrorMessage(null), 3000);
    } else {
      setErrorMessage("❌ Clave de activación incorrecta. Contacta a soporte.");
      setTimeout(() => setErrorMessage(null), 3000);
    }
  };

  // --- LÓGICA DE MOVIMIENTO (DRAG & DROP) ---
  const handleDragStartTray = (e, partida) => {
    e.dataTransfer.setData('source', 'tray');
    e.dataTransfer.setData('partida', JSON.stringify(partida));
  };

  const handleDragStartBoard = (e, id) => {
    e.dataTransfer.setData('source', 'board');
    e.dataTransfer.setData('tareaId', id.toString());
  };
  
// =====================================================================
  // --- SÚPER BLOQUE DE FUNCIONES: LEAN, COSTOS (AC) Y METRADOS (EV) ---
  // =====================================================================
const handleSyncLeanToAC = () => {
    const mesSincronizacion = typeof execMonth !== 'undefined' ? execMonth : 1;
    
    setConfirmDialog({
      isOpen: true,
      message: `¿Importar y ACUMULAR los datos de Lean al Mes ${mesSincronizacion}?`,
      onConfirm: () => {
        let totalImportadoSemana = 0;
        const updatedItems = items.map(item => {
          const isWbs = !item.price && !item.pu && !item.precio;
          if (isWbs) return item;

          const tarjetasDePartida = leanData.filter(t => 
            String(t.codigo) === String(item.id) || 
            (t.tarea && item.desc && String(t.tarea).trim().toLowerCase() === String(item.desc).trim().toLowerCase())
          );

          const sumaMONueva = tarjetasDePartida.reduce((acc, t) => acc + (Number(t.costoMO) || 0), 0);
          const sumaEQNueva = tarjetasDePartida.reduce((acc, t) => acc + (Number(t.costoEQ) || 0), 0);

          if (sumaMONueva > 0 || sumaEQNueva > 0) totalImportadoSemana += (sumaMONueva + sumaEQNueva);

          const currentAC = item[`acM${mesSincronizacion}`] || { mo: 0, mat: 0, eq: 0, sub: 0, ot: 0 };
          return {
            ...item,
            [`acM${mesSincronizacion}`]: {
              ...currentAC,
              mo: Number(currentAC.mo || 0) + sumaMONueva,
              eq: Number(currentAC.eq || 0) + sumaEQNueva
            }
          };
        });

        setItems(updatedItems);
        if (totalImportadoSemana > 0) {
          setErrorMessage(`¡Éxito! Se sumaron S/ ${totalImportadoSemana.toFixed(2)} al Mes ${mesSincronizacion}.`);
          setTimeout(() => setErrorMessage(null), 4000);
        }
      }
    });
  };
  
  const handleSyncLeanToEV = () => {
    const mesSincronizacion = typeof execMonth !== 'undefined' ? execMonth : 1;
    
    setConfirmDialog({
      isOpen: true,
      message: `¿Importar metrados reales al Mes ${mesSincronizacion}?`,
      onConfirm: () => {
        let itemsAfectados = 0;
        const updatedItems = items.map(item => {
          const isWbs = !item.price && !item.pu && !item.precio;
          if (isWbs) return item;

          const tarjetasDePartida = leanData.filter(t => 
            String(t.codigo) === String(item.id) || 
            (t.tarea && item.desc && String(t.tarea).trim().toLowerCase() === String(item.desc).trim().toLowerCase())
          );

          const sumaMetradoNuevo = tarjetasDePartida.reduce((acc, t) => acc + (Number(t.metradoReal) || 0), 0);

          if (sumaMetradoNuevo > 0) itemsAfectados++;

          // Inyectamos el metrado real de Lean directamente
        return {
          ...item,
          [`execM${mesSincronizacion}`]: sumaMetradoNuevo
        };
        });

        setItems(updatedItems);
        if (itemsAfectados > 0) {
          setErrorMessage(`¡Éxito! Se actualizaron ${itemsAfectados} partidas en el Mes ${mesSincronizacion}.`);
          setTimeout(() => setErrorMessage(null), 4000);
        } else {
          setErrorMessage("Sincronización EV sumó CERO.");
          setTimeout(() => setErrorMessage(null), 3000);
        }
      }
    });
  };

  const handleClearLeanBoard = () => {
    setConfirmDialog({
      isOpen: true,
      message: "¿Estás seguro de limpiar toda la pizarra Lean? Se perderán las tareas actuales.",
      onConfirm: () => {
        setLeanData([]);
        setLeanSectors([]);
      }
    });
  };
  const handleEditSectorName = (oldName, newName, index) => {
    const newSectors = [...leanSectors];
    newSectors[index] = newName;
    setLeanSectors(newSectors);
    setLeanData(prev => prev.map(tarea => tarea.sector === oldName ? { ...tarea, sector: newName } : tarea));
  };
 

  const handleDragOver = (e) => e.preventDefault();

  // --- LÓGICA BOTONES Y ACTUALIZACIÓN ---
  const handleAddSector = () => {
    const nextNum = leanSectors.length + 1;
    setLeanSectors([...leanSectors, `Sector ${nextNum}`]);
  };

  // Control de Restricciones Avanzado (Checklist Lean)
const handleDrop = (e, targetSector, targetDia) => {
  e.preventDefault();

  // Intentar obtener datos de la partida
  let partidaStr = '';
  try {
    partidaStr = e.dataTransfer.getData('partida');
  } catch(err) {
    console.log('Error al obtener datos:', err);
  }
  
  if (partidaStr && partidaStr !== '') {
    // Caso 1: Viene del banco de partidas (crear nueva tarjeta)
    const partida = JSON.parse(partidaStr);
    
    // Abrir modal en lugar de confirm/prompt
    setAuditModal({
      isOpen: true,
      partida: partida,
      step: 0,
      answers: { planos: false, materiales: false, permisos: false, operarios: false },
      predecesora: '',
      targetSector: targetSector,
      targetDia: targetDia
    });
    return;
  }
  
  // Caso 2: Movimiento interno de tarjeta
  let tareaId = '';
  try {
    tareaId = e.dataTransfer.getData('tareaId');
  } catch(err) {
    console.log('Error al obtener tareaId:', err);
  }
  
  if (tareaId && tareaId !== '') {
    setLeanData(prev => prev.map(t =>
      t.id.toString() === tareaId ? { ...t, sector: targetSector, dia: targetDia } : t
    ));
  }
};
// Función para guardar cambios en restricciones (edición)
// 1. REEMPLAZAR handleAuditAnswer POR ESTO:
const handleAuditAnswer = (questionIndex, answer) => {
  setAuditModal(prev => {
    const newAnswers = { ...prev.answers };
    const questions = ['planos', 'materiales', 'permisos', 'operarios'];
    
    if (questionIndex < 4) {
      newAnswers[questions[questionIndex]] = answer;
    }
    
    // Avanza al siguiente paso de tu modal (Paso 4 será la Predecesora)
    return { ...prev, step: questionIndex + 1, answers: newAnswers };
  });
};

// 2. AGREGAR ESTA NUEVA FUNCIÓN JUSTO DEBAJO:
const handleFinishAudit = (predecesoraValue) => {
  // 1. Evaluamos toda la lógica FUERA del actualizador de estado para engañar al Strict Mode
  const todoOk = auditModal.answers.planos && auditModal.answers.materiales && 
                 auditModal.answers.permisos && auditModal.answers.operarios;
  
  // 2. Si estamos editando una tarjeta que ya existe
  if (auditModal.isEditing && auditModal.editingTaskId) {
    setLeanData(prevData => prevData.map(t => 
      t.id === auditModal.editingTaskId ? { 
        ...t, 
        isLiberada: todoOk,
        planosOk: auditModal.answers.planos,
        materialesOk: auditModal.answers.materiales,
        permisosOk: auditModal.answers.permisos,
        operariosOk: auditModal.answers.operarios,
        predecesora: predecesoraValue || "",
        motivo: todoOk ? "" : (t.motivo || "Restricción no especificada"),
        fechaSolucion: todoOk ? "" : (t.fechaSolucion || "Pendiente")
      } : t
    ));
  } 
  // 3. Si es una tarjeta completamente nueva
  else {
    if (!todoOk) {
      setReasonModal({
        isOpen: true,
        motivo: '',
        fechaSolucion: '',
        onComplete: (motivo, fecha) => {
          crearTarjeta(auditModal.partida, auditModal.answers, predecesoraValue || '', motivo, fecha, auditModal.targetSector, auditModal.targetDia);
        }
      });
    } else {
      crearTarjeta(auditModal.partida, auditModal.answers, predecesoraValue || '', '', '', auditModal.targetSector, auditModal.targetDia);
    }
  }
  
  // 4. Finalmente, solo cerramos el modal de forma limpia
  setAuditModal(prev => ({ ...prev, isOpen: false }));
};
const crearTarjeta = (partida, answers, predecesora, motivo, fechaSolucion, targetSector, targetDia) => {
  const todoOk = answers.planos && answers.materiales && answers.permisos && answers.operarios;
  
  const newTask = {
    id: Date.now().toString(),
    codigo: partida.item || partida.id,
    tarea: partida.desc || partida.description || partida.name || 'Partida',
    unidad: partida.unit || 'und',
    metradoTotal: partida.qty || 0,
    sector: targetSector,
    dia: targetDia,
    isLiberada: todoOk,
    planosOk: answers.planos,
    materialesOk: answers.materiales,
    permisosOk: answers.permisos,
    operariosOk: answers.operarios,
    predecesora: predecesora || "",
    motivo: todoOk ? "" : (motivo || "Causa no especificada"),
    fechaSolucion: todoOk ? "" : (fechaSolucion || "Pendiente")
  };
  
  setLeanData(prev => [...prev, newTask]);
};  
  const handleRemoveTask = (taskId) => {
    setLeanData(prev => prev.filter(t => t.id !== taskId));
  };
  // Marcar/Desmarcar tarea como Completada (Ejecutada)
  const handleToggleCompleteTask = (taskId) => {
    setLeanData(prev => prev.map(t => 
      t.id === taskId ? { ...t, isCompleted: !t.isCompleted } : t
    ));
  };

  // Control de Restricciones Avanzado (Checklist Lean)
  const handleAbrirRestricciones = (taskId) => {
  const tarea = leanData.find(t => t.id === taskId);
  if (!tarea) return;

  // Usar nuestros modales en lugar de confirm
  // Abrimos el modal de auditoría en modo edición
  setAuditModal({
    isOpen: true,
    partida: { 
      item: tarea.codigo, 
      desc: tarea.tarea,
      unit: tarea.unidad
    },
    step: 0,
    answers: { 
      planos: tarea.planosOk !== false, 
      materiales: tarea.materialesOk !== false, 
      permisos: tarea.permisosOk !== false, 
      operarios: tarea.operariosOk !== false 
    },
    predecesora: tarea.predecesora || '',
    targetSector: tarea.sector,
    targetDia: tarea.dia,
    isEditing: true,  // Marcar que estamos editando
    editingTaskId: taskId
  });
};
  

  const handleRemoveSector = (indexToRemove, sectorName) => {
    setLeanSectors(prev => prev.filter((_, idx) => idx !== indexToRemove));
    setLeanData(prev => prev.filter(t => t.sector !== sectorName));
  };

  const handleUpdatePpcField = (id, field, value) => {
    setLeanData(prev => prev.map(t => 
      t.id === id ? { ...t, [field]: value } : t
    ));
  };

  const [periodLabels, setPeriodLabels] = useState({});
  const getPeriodLabel = (m) => {
    if (m === 0) return periodLabels[0] !== undefined ? periodLabels[0] : 'Inicio';
    return periodLabels[m] !== undefined ? periodLabels[m] : `S${m}`;
  };

  const projectDays = useMemo(() => {
    const start = new Date(projectConfig.startDate);
    const end = new Date(projectConfig.endDate);
    if (!isNaN(start) && !isNaN(end) && end >= start) {
        return Math.floor((end - start) / (1000 * 60 * 60 * 24)) + 1;
    }
    return 0;
  }, [projectConfig.startDate, projectConfig.endDate]);

  const [durationMonths, setDurationMonths] = useState(activeProject.durationMonths || 4);
  const fileInputRef = useRef(null);
  const backupInputRef = useRef(null);

  // --- LÓGICA DE EXPORTACIÓN A EXCEL NATIVA ---
  const handleExportExcel = (tableId, filename) => {
    const table = document.getElementById(tableId);
    if (!table) {
      setErrorMessage("⚠️ No se encontró la tabla para exportar.");
setTimeout(() => setErrorMessage(null), 3000);
      return;
    }
    const style = '<style>th, td { border: 1px solid #ccc; padding: 4px; text-align: center; font-family: Arial, sans-serif; font-size: 11px; }</style>';
    const html = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
      <head><meta charset="utf-8">${style}</head><body>
        ${table.outerHTML}
      </body></html>
    `;
    const blob = new Blob([html], { type: 'application/vnd.ms-excel' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${filename}.xls`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  // --- MÉTODOS DE DATOS ---
  const handlePlanChange = (id, field, value) => {
    setItems(items.map(item => {
      if (item.id === id) {
        if (field === 'desc' || field === 'unit' || field === 'status' || field === 'isIncluded') return { ...item, [field]: value };
        return { ...item, [field]: parseFloat(value) || 0 };
      }
      return item;
    }));
  };

  const handleToggleInclude = (id, checked, type) => {
    if (type === 'item') {
      handlePlanChange(id, 'isIncluded', checked);
    } else {
      setItems(prevItems => prevItems.map(i => {
        if (i.id === id || i.id.startsWith(id + '.')) {
          return { ...i, isIncluded: checked };
        }
        return i;
      }));
    }
  };

  const handleStatusChange = (item, newStatus) => {
    if (newStatus === 'En Pausa') {
      setPausingItem(item);
      setPauseData({ 
        reason: item.pauseDetails?.reason || '', 
        start: item.pauseDetails?.start || projectConfig.startDate, 
        end: item.pauseDetails?.end || projectConfig.endDate, 
        cost: item.pauseDetails?.cost || 0, 
        qty: item.pauseDetails?.qty || 0 
      });
    } else {
      handlePlanChange(item.id, 'status', newStatus);
    }
  };

  const handleSavePause = () => {
    setItems(prevItems => prevItems.map(item => {
      if (item.id === pausingItem.id) {
        return {
          ...item,
          status: 'En Pausa',
          pauseDetails: { ...pauseData }
        };
      }
      return item;
    }));
    setPausingItem(null);
  };

  const handleAddWBS = () => {
    const wbsItems = items.filter(i => i.type === 'wbs');
    const nextId = wbsItems.length > 0 ? Math.max(...wbsItems.map(i => parseInt(i.id))) + 1 : 1;
    setItems([...items, { id: String(nextId), type: 'wbs', desc: 'NUEVA PARTIDA PRINCIPAL', unit: '', isIncluded: true }]);
  };

  const handleAddSubWbs = (parentId) => {
    const children = items.filter(i => i.id.startsWith(parentId + '.'));
    const immediateChildrenIds = children.map(i => i.id).filter(id => id.split('.').length === parentId.split('.').length + 1);
    let nextSub = 1;
    if (immediateChildrenIds.length > 0) {
        const subIds = immediateChildrenIds.map(id => parseInt(id.split('.').pop()));
        nextSub = Math.max(...subIds) + 1;
    }
    const nextId = `${parentId}.${nextSub}`;
    const newItem = { id: nextId, type: 'wbs', desc: 'NUEVO TÍTULO', unit: '', isIncluded: true };
    const insertIndex = items.findLastIndex(i => i.id.startsWith(parentId));
    const newItems = [...items];
    newItems.splice(insertIndex >= 0 ? insertIndex + 1 : items.length, 0, newItem);
    setItems(newItems);
  };

  const handleAddSubItem = (parentId) => {
    const children = items.filter(i => i.type === 'item' && i.id.startsWith(parentId + '.'));
    let nextSub = 1;
    if (children.length > 0) {
      const subIds = children.map(i => parseInt(i.id.split('.')[1]));
      nextSub = Math.max(...subIds) + 1;
    }
    const nextId = `${parentId}.${nextSub}`;
    const newItem = {
      id: nextId, type: 'item', desc: 'Nueva Subpartida', unit: 'und', qty: 0, price: 0,
      startDate: projectConfig.startDate, endDate: projectConfig.endDate,
      isCPM: false, risk: 'Low', status: 'Pendiente', isIncluded: true
    };
    const insertIndex = items.findLastIndex(i => i.id.startsWith(parentId));
    const newItems = [...items];
    newItems.splice(insertIndex + 1, 0, newItem);
    setItems(newItems);
  };

  const handleDeleteItem = (id) => {
    setItems(items.filter(i => i.id !== id && !i.id.startsWith(id + '.')));
  };

  const toggleCPM = (id) => setItems(items.map(i => i.id === id ? {...i, isCPM: !i.isCPM} : i));

  const handleExecChange = (id, month, value) => {
    const numVal = parseFloat(value) || 0;
    setItems(prev => prev.map(item => {
      if (item.id === id && item.type === 'item') {
        let cumPrev = 0;
        for (let i = 1; i < month; i++) cumPrev += (item[`execM${i}`] || 0);
        if (cumPrev + numVal > item.qty + 0.001) {
          // ✅ Sin alert() — usa el toast visual que ya tienes
          setErrorMessage(
            `⚠️ Partida ${id}: El acumulado (${(cumPrev + numVal).toFixed(2)}) supera el metrado total (${item.qty}).`
          );
          setTimeout(() => setErrorMessage(null), 4000);
          return item;
        }
        return { ...item, [`execM${month}`]: numVal };
      }
      return item;
    }));
  };

  const handleAcChange = (id, month, category, value) => {
    const numVal = parseFloat(value) || 0;
    setItems(items.map(item => {
      if (item.id === id && item.type === 'item') {
        const currentAC = item[`acM${month}`] || {...baseAC};
        return { ...item, [`acM${month}`]: { ...currentAC, [category]: numVal } };
      }
      return item;
    }));
  };

  const handleFileUpload = (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      const text = e.target.result;
      const lines = text.split('\n');
      const newItems = [];
      let startParsing = false;

      for (let i = 0; i < lines.length; i++) {
        const row = lines[i].split(/,(?=(?:(?:[^"]*"){2})*[^"]*$)/).map(s => s.replace(/(^"|"$)/g, '').replace(/""/g, '"').trim());
        if (row.length < 2) continue;
        if (row[0] === 'Ítem' || row[0] === 'Item') { startParsing = true; continue; }
        if (row[0] === 'PRESUPUESTO BASE') continue; 

        if (startParsing) {
          const id = row[0];
          const desc = row[1];
          const unit = row[2];
          const qty = parseFloat(row[3]) || 0;
          const price = parseFloat(row[4]) || 0;

          if (!id || !desc) continue;

          if (/^\d+(\.\d+)*$/.test(id)) {
            const isWbs = qty === 0 && price === 0;
            if (isWbs) {
              newItems.push({ id, type: 'wbs', desc, unit: unit || '', isIncluded: true });
            } else {
              newItems.push({
                id, type: 'item', desc, unit: unit || 'und', qty, price,
                startDate: projectConfig.startDate, endDate: projectConfig.endDate,
                isCPM: false, risk: 'Low', status: 'Pendiente', isIncluded: true
              });
            }
          }
        }
      }
      if (newItems.length > 0) {
        setItems(newItems);
        setErrorMessage("✅ Presupuesto importado: " + newItems.length + " partidas.");
        setTimeout(() => setErrorMessage(null), 3000);
      } else {
        setErrorMessage("⚠️ No se encontraron partidas válidas en el CSV.");
        setTimeout(() => setErrorMessage(null), 3000);
      }
    };
    reader.readAsText(file);
    event.target.value = null; 
  };

  const handleExportBackup = () => {
    const backupData = { projectConfig, durationMonths, items, periodLabels, leanData, leanSectors };
    // Cambiamos el tipo MIME a un archivo genérico para que Windows no lo detecte como simple texto
    const blob = new Blob([JSON.stringify(backupData)], { type: "application/octet-stream" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    // AQUÍ ESTÁ LA MAGIA: Tu propia extensión de archivo
    a.download = `${projectConfig.name.replace(/\s+/g, '_')}.evm`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleImportBackup = (event) => {
    const file = event.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = JSON.parse(e.target.result);
        if (data.items && data.projectConfig) {
          // startTransition agrupa todos los setEstado en una sola actualización de baja prioridad
          startTransition(() => {
            setProjectConfig(data.projectConfig);
            if (data.durationMonths) setDurationMonths(data.durationMonths);
            if (data.periodLabels) setPeriodLabels(data.periodLabels);
            if (data.leanSectors) setLeanSectors(data.leanSectors);
          });
          // items y leanData son los más pesados, los cargamos un instante después
          setTimeout(() => {
            startTransition(() => {
              setItems(data.items);
              if (data.leanData) setLeanData(data.leanData);
            });
          }, 50);
          setErrorMessage('✅ Proyecto restaurado correctamente.');
          setTimeout(() => setErrorMessage(null), 3000);
        } else {
          setErrorMessage('⚠️ Formato de archivo no válido.');
          setTimeout(() => setErrorMessage(null), 3000);
        }
      } catch (err) {
        setErrorMessage('❌ Error al leer la copia de seguridad.');
        setTimeout(() => setErrorMessage(null), 3000);
      }
    };
    reader.readAsText(file);
    event.target.value = null;
  };

  const getOverlap = (startStr, endStr, mStartStr, mEndStr) => {
      const s1 = new Date(startStr + 'T00:00:00').getTime();
      const e1 = new Date(endStr + 'T00:00:00').getTime();
      const s2 = new Date(mStartStr + 'T00:00:00').getTime();
      const e2 = new Date(mEndStr + 'T00:00:00').getTime();
      const overlapStart = Math.max(s1, s2);
      const overlapEnd = Math.min(e1, e2);
      if (overlapStart <= overlapEnd) return Math.floor((overlapEnd - overlapStart) / (1000 * 60 * 60 * 24)) + 1;
      return 0;
  };

  const handleSaveAdvanced = () => {
      if (modalDur <= 0) {
      setErrorMessage("⚠️ La duración debe ser al menos 1 día.");
      setTimeout(() => setErrorMessage(null), 3000);
      return;
    }
    if (modalData.qty < 0 || modalData.price < 0) {
      setErrorMessage("⚠️ No se permiten valores negativos.");
      setTimeout(() => setErrorMessage(null), 3000);
      return;
    }
      setItems(prevItems => prevItems.map(item => {
          if (item.id === editingItem.id) {
              const updatedItem = {
                  ...item, startDate: modalData.start, endDate: modalData.end, qty: modalData.qty, price: modalData.price
              };
              for (let i = 1; i <= durationMonths; i++) {
                 const anioActual = new Date().getFullYear();
  const mesCalculado = (4 + i) % 12 || 12; 
  const anioCalculado = anioActual + Math.floor((4 + i - 1) / 12);
  
  const mStart = `${anioCalculado}-${String(mesCalculado).padStart(2, '0')}-01`;
  const mEnd = new Date(anioCalculado, mesCalculado, 0).toISOString().split('T')[0]; // Esto averigua automáticamente si el mes tiene 28, 30 o 31 días
                 updatedItem[`planM${i}`] = getOverlap(modalData.start, modalData.end, mStart, mEnd) * modalDailyQty;
              }
              return updatedItem;
          }
          return item;
      }));
      setEditingItem(null);
  };

  let modalDur = 0, modalDailyQty = 0, modalDailyCost = 0;
  if (editingItem && modalData.start && modalData.end) {
      const sD = new Date(modalData.start + 'T00:00:00');
      const eD = new Date(modalData.end + 'T00:00:00');
      if (eD >= sD) {
          modalDur = Math.floor((eD - sD) / (1000 * 60 * 60 * 24)) + 1;
          modalDailyQty = modalData.qty / modalDur;
          modalDailyCost = modalDailyQty * modalData.price;
      }
  }

  const getWBSPartial = (wbsId, field = 'total', reportMonth = dashMonth) => {
    const children = items.filter(i => i.type === 'item' && i.id.startsWith(wbsId + '.') && i.isIncluded !== false);
    if (field === 'total') return children.reduce((acc, i) => acc + (i.qty * i.price), 0);
    if (field === 'qty') return children.reduce((acc, i) => acc + i.qty, 0);
    if (field === 'ev') return children.reduce((acc, i) => {
      let sum = 0; for(let m=1; m<=reportMonth; m++) sum += (i[`execM${m}`] || 0) * i.price; return acc + sum;
    }, 0);
    if (field === 'evMes') return children.reduce((acc, i) => acc + ((i[`execM${reportMonth}`] || 0) * i.price), 0);
    if (field === 'evPrev') return children.reduce((acc, i) => {
      let sum = 0; for(let m=1; m<reportMonth; m++) sum += (i[`execM${m}`] || 0) * i.price; return acc + sum;
    }, 0);
    if (field === 'ac') return children.reduce((acc, i) => {
      let sum = 0; 
      for(let m=1; m<=reportMonth; m++) {
        const ac = i[`acM${m}`] || {...baseAC};
        sum += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
      }
      return acc + sum;
    }, 0);
    return 0;
  };

  const evmData = useMemo(() => {
    const activeItems = items.filter(i => i.type === 'item' && i.isIncluded !== false);
    
    // --- CÁLCULO DEL PIE DE PRESUPUESTO ---
    let CostoDirecto = activeItems.reduce((acc, item) => acc + (item.qty * item.price), 0);
    
    let gg = projectConfig.ggPercent || 0; 
    let util = projectConfig.utilPercent || 0;
    let igvValor = projectConfig.igvPercent || 0;

    let GastosGenerales = CostoDirecto * (gg / 100);
    let Utilidad = CostoDirecto * (util / 100);
    let Subtotal = CostoDirecto + GastosGenerales + Utilidad;
    let IGV = Subtotal * (igvValor / 100);
    let PresupuestoTotal = Subtotal + IGV;

    let BAC = CostoDirecto;
    let chartData = [];
    
    chartData.push({
      mes: getPeriodLabel(0), PV: 0, EV: 0, AC: 0, SV: 0, CV: 0,
      pvPercent: 0, evPercent: 0, acPercent: 0, mesPV: 0, mesEV: 0, mesAC: 0
    });

    let cumPV = 0, cumEV = 0, cumAC = 0, totalReajusteAcumulado = 0;

    for(let m=1; m<=durationMonths; m++) {
      let mPV = 0, mEV = 0, mAC = 0;
      activeItems.forEach(item => {
        mPV += (item[`planM${m}`] || 0) * item.price;
        mEV += (item[`execM${m}`] || 0) * item.price;
        const ac = item[`acM${m}`] || {...baseAC};
        mAC += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
      });

      let mK = getKFactor(m);
      let mReajuste = mEV * (mK - 1); 
      totalReajusteAcumulado += mReajuste;

      // ¡AQUÍ ESTABA EL ERROR! Ahora suma una sola vez correctamente.
      cumPV += mPV; 
      if (m <= dashMonth) {
        cumEV += mEV; 
        cumAC += mAC;
      }

      chartData.push({
        mes: getPeriodLabel(m),
        PV: cumPV, 
        EV: m <= dashMonth ? cumEV : null, 
        AC: m <= dashMonth ? cumAC : null,
        SV: m <= dashMonth ? (cumEV - cumPV) : null, 
        CV: m <= dashMonth ? (cumEV - cumAC) : null,
        pvPercent: BAC > 0 ? (cumPV / BAC) * 100 : 0,
        evPercent: m <= dashMonth ? (BAC > 0 ? (cumEV / BAC) * 100 : 0) : null,
        acPercent: m <= dashMonth ? (BAC > 0 ? (cumAC / BAC) * 100 : 0) : null,
        mesPV: mPV,
        mesEV: m <= dashMonth ? mEV : null,
        mesAC: m <= dashMonth ? mAC : null
      });
    }

    const current = chartData[dashMonth] || chartData[0];
    const SPI = current.PV > 0 ? (current.EV / current.PV) : 1;
    const CPI = current.AC > 0 ? (current.EV / current.AC) : 1;
    const elapsedDays = dashMonth * 30;
    const earnedDays = elapsedDays * SPI;
    const delayDays = elapsedDays - earnedDays;

    return { 
      BAC, PV: current?.PV || 0, EV: current?.EV || 0, AC: current?.AC || 0, 
      SV: current?.SV || 0, CV: current?.CV || 0, SPI, CPI, delayDays, 
      execPercent: BAC>0 ? ((current?.EV||0)/BAC)*100 : 0, chartData, 
      EAC: CPI > 0 ? (BAC / CPI) : BAC,
      CostoDirecto, GastosGenerales, Utilidad, Subtotal, IGV, PresupuestoTotal, totalReajusteAcumulado
    };
  }, [items, dashMonth, durationMonths, periodLabels, projectConfig, kFactors]);
// --- MATEMÁTICA DE FACTURACIÓN (CASCADA PERUANA) ---
  // --- MATEMÁTICA DE FACTURACIÓN (CASCADA PERUANA OSCE) ---
const valBruta = evmData.EV || 0;
const reajustes = evmData.totalReajusteAcumulado || 0;

// 1. Amortizaciones: Se descuenta el % exacto de lo que avanzaste este mes
const amortizacionDirecto = valBruta * ((projectConfig.adelantoDirectoPercent || 0) / 100);
const amortizacionMateriales = valBruta * ((projectConfig.adelantoMaterialesPercent || 0) / 100);

// 2. Valorización Neta: Bruta + Reajustes - Lo que ya te pagaron por adelantado
const valNeta = valBruta + reajustes - amortizacionDirecto - amortizacionMateriales;

// 3. Retención de Fiel Cumplimiento: La ley exige que sea sobre la Bruta, no sobre la Neta
const porcentajeRetencion = projectConfig.retPercent !== undefined && projectConfig.retPercent !== '' ? Number(projectConfig.retPercent) : 10;
const retencion = valBruta * (porcentajeRetencion / 100);

// 4. Impuestos y Facturación Final
        const subtotalFacturar = valNeta - retencion;
        
        // BLINDAJE: Si está vacío asume 18, si tiene cualquier número (incluso 0) lo respeta.
        const valorIgv = projectConfig.igvPercent;
        const porcentajeIgv = (valorIgv === undefined || valorIgv === '') ? 18 : Number(valorIgv);
        
        const igvFacturar = subtotalFacturar * (porcentajeIgv / 100);
        const totalPagar = subtotalFacturar + igvFacturar;
  const displayAnalisisItems = useMemo(() => {
    return items.filter(item => {
      if (item.isIncluded === false) return false;
      if (!searchAnalisis) return true;
      const searchLower = searchAnalisis.toLowerCase();
      return item.desc.toLowerCase().includes(searchLower) || item.id.toLowerCase().includes(searchLower);
    });
  }, [items, searchAnalisis]);

  const alertItems = useMemo(() => {
    return items.filter(item => {
      if (item.type !== 'item' || item.isIncluded === false) return false;
      let qtyPlan = 0, qtyExec = 0, itemEV = 0, itemAC = 0;
      for(let m=1; m<=dashMonth; m++) {
         qtyPlan += (item[`planM${m}`] || 0);
         qtyExec += (item[`execM${m}`] || 0);
         itemEV += (item[`execM${m}`] || 0) * item.price;
         const ac = item[`acM${m}`] || {...baseAC};
         itemAC += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
      }
      const isPaused = item.status === 'En Pausa';
      const isDelayed = (qtyPlan - qtyExec) > 0.001; 
      const isLosingMoney = (itemAC - itemEV) > 0.001;
      const isCPM = item.isCPM;
      return isCPM || isPaused || isDelayed || isLosingMoney;
    });
  }, [items, dashMonth]);

  const analisisKPIs = useMemo(() => {
    let cNormal = 0, cAtraso = 0, cSobrecosto = 0, cExcelentes = 0, cPausas = 0;
    items.filter(i => i.type === 'item' && i.isIncluded !== false).forEach(item => {
       if (item.status === 'En Pausa') { cPausas++; return; }
       let itemPV=0, itemEV=0, itemAC=0;
       for(let m=1; m<=dashMonth; m++){
         itemPV += (item[`planM${m}`] || 0) * item.price;
         itemEV += (item[`execM${m}`] || 0) * item.price;
         const ac = item[`acM${m}`] || {...baseAC};
         itemAC += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
       }
       const cv = itemEV - itemAC;
       const sv = itemEV - itemPV;

       if (cv > 1 && sv > 1) cExcelentes++;
       else if (cv < -1) cSobrecosto++;
       else if (sv < -1) cAtraso++;
       else cNormal++;
    });
    return { cNormal, cAtraso, cSobrecosto, cExcelentes, cPausas };
  }, [items, dashMonth]);

  const pausedItemsList = useMemo(() => {
    return items.filter(i => i.status === 'En Pausa' && i.pauseDetails && i.isIncluded !== false);
  }, [items]);

  // --- TOOLTIPS ---
  const CustomTooltipCurvaS = ({ active, payload, label }) => {
    if (active && payload && payload.length) {
      const pv = payload.find(p => p.dataKey === 'pvPercent')?.payload?.PV || 0;
      const ev = payload.find(p => p.dataKey === 'evPercent')?.payload?.EV || 0;
      const ac = payload.find(p => p.dataKey === 'acPercent')?.payload?.AC || 0;
      const cv = ev - ac; 
      const sv = ev - pv; 

      return (
        <div className="bg-white p-3 rounded-sm border border-slate-300 min-w-[250px] print:hidden shadow-[0_2px_5px_rgba(0,0,0,0.1)]">
          <p className="font-bold text-slate-800 mb-2 border-b border-slate-200 pb-1 text-xs uppercase">{label}</p>
          <div className="space-y-1 text-[11px] font-medium mt-2">
            <div className="flex justify-between items-center"><span className="text-slate-500">Planificado (PV):</span> <span className="font-bold text-slate-700">S/ {formatCurrency(pv)}</span></div>
            <div className="flex justify-between items-center"><span className="text-[#005a9e]">Avance Real (EV):</span> <span className="font-bold text-[#005a9e]">S/ {formatCurrency(ev)}</span></div>
            <div className="flex justify-between items-center"><span className="text-slate-500">Gasto Contable (AC):</span> <span className="font-bold text-slate-600">S/ {formatCurrency(ac)}</span></div>
          </div>
          <div className="mt-3 pt-2 border-t border-slate-200 space-y-1.5 text-[10px]">
            <div className={`p-1.5 rounded-sm font-bold flex justify-between items-center ${cv >= 0 ? "bg-green-50 text-[#137333] border border-green-200" : "bg-red-50 text-[#d32f2f] border border-red-200"}`}>
              <span>{cv >= 0 ? '▲ AHORRO / GANANCIA' : '▼ PÉRDIDA / SOBRECOSTO'}</span>
              <span>S/ {formatCurrency(Math.abs(cv))}</span>
            </div>
            <div className={`p-1.5 rounded-sm font-bold flex justify-between items-center ${sv >= 0 ? "bg-blue-50 text-[#005a9e] border border-blue-200" : "bg-orange-50 text-[#e65100] border border-orange-200"}`}>
              <span>{sv >= 0 ? '▲ ADELANTO' : '▼ ATRASO'}</span>
              <span>S/ {formatCurrency(Math.abs(sv))}</span>
            </div>
          </div>
        </div>
      );
    }
    return null;
  };

  const CustomTooltipComparativa = ({ active, payload, label }) => {
    if (active && payload && payload.length) {
      const pv = payload.find(p => p.dataKey === 'PV')?.value || 0;
      const ev = payload.find(p => p.dataKey === 'EV')?.value || 0;
      const dif = ev - pv;
      return (
        <div className="bg-white p-3 rounded-sm border border-slate-300 min-w-[220px] print:hidden shadow-[0_2px_5px_rgba(0,0,0,0.1)]">
          <p className="font-bold text-slate-800 mb-2 border-b border-slate-200 pb-1 text-xs uppercase">{label}</p>
          <div className="space-y-1 text-[11px] font-medium mt-2">
            <div className="flex justify-between items-center"><span className="text-slate-500">Planificado (PV):</span> <span className="font-bold text-slate-700">S/ {formatCurrency(pv)}</span></div>
            <div className="flex justify-between items-center"><span className="text-[#005a9e]">Ejecutado (EV):</span> <span className="font-bold text-[#005a9e]">S/ {formatCurrency(ev)}</span></div>
          </div>
          <div className={`mt-2 p-1.5 rounded-sm font-bold flex justify-between items-center text-[10px] ${dif >= 0 ? "bg-blue-50 text-[#005a9e] border border-blue-200" : "bg-orange-50 text-[#e65100] border border-orange-200"}`}>
            <span>{dif >= 0 ? '▲ ADELANTO' : '▼ ATRASO'}</span>
            <span>S/ {formatCurrency(Math.abs(dif))}</span>
          </div>
        </div>
      );
    }
    return null;
  };

  const CustomTooltipDesviacion = ({ active, payload, label }) => {
    if (active && payload && payload.length) {
      const sv = payload.find(p => p.dataKey === 'SV')?.value || 0;
      const cv = payload.find(p => p.dataKey === 'CV')?.value || 0;

      return (
        <div className="bg-white p-3 rounded-sm border border-slate-300 print:hidden shadow-[0_2px_5px_rgba(0,0,0,0.1)] w-[240px]">
          <p className="font-bold text-slate-800 mb-2 border-b border-slate-200 pb-1 text-xs uppercase">{label}</p>
          <div className="space-y-3 text-[11px] mt-2">
             <div>
                <p className="text-[10px] text-slate-500 font-bold uppercase">Impacto Costo:</p>
                <p className={`font-bold text-sm ${cv >= 0 ? "text-green-700" : "text-red-700"}`}>
                  {cv >= 0 ? `+ S/ ${formatCurrency(cv)}` : `- S/ ${formatCurrency(Math.abs(cv))}`}
                </p>
             </div>
             <div>
                <p className="text-[10px] text-slate-500 font-bold uppercase">Impacto Tiempo:</p>
                <p className={`font-bold text-sm ${sv >= 0 ? "text-[#005a9e]" : "text-[#e65100]"}`}>
                  {sv >= 0 ? `+ S/ ${formatCurrency(sv)}` : `- S/ ${formatCurrency(Math.abs(sv))}`}
                </p>
             </div>
          </div>
        </div>
      );
    }
    return null;
  };

  // Reemplazamos el componente por un bloque memorizado
  const renderKpiCards = useMemo(() => (
    <div className="flex gap-6 items-center border-l border-slate-300 pl-6">
  <span className="text-slate-700 font-bold">
    SPI: <span className={evmData.SPI < 1 ? 'text-red-600' : 'text-emerald-600'}>{evmData.SPI?.toFixed(2) || '1.00'}</span>
  </span>
  <span className="text-slate-700 font-bold">
    CPI: <span className={evmData.CPI < 1 ? 'text-red-600' : 'text-emerald-600'}>{evmData.CPI?.toFixed(2) || '1.00'}</span>
  </span>
  <span className="text-slate-700 font-bold">
    DESV: <span className={evmData.delayDays <= 0 ? 'text-blue-600' : 'text-red-600'}>
      {evmData.delayDays > 0 ? '-' : '+'}{Math.abs(evmData.delayDays || 0).toFixed(0)}d
    </span>
  </span>
  <span className="text-slate-700 font-bold">CV: <span className="text-slate-600 font-semibold">S/ {formatCurrency(evmData.CV || 0)}</span></span>
  <span className="text-slate-700 font-bold">AC: <span className="text-slate-600 font-semibold">S/ {formatCurrency(evmData.AC || 0)}</span></span>
</div>
  ), [evmData]); // <--- El secreto está aquí: solo se recalcula si evmData cambia
  return (
    <div ref={reporteRef} className="flex flex-col h-screen bg-[#f0f2f5] text-slate-800 font-sans text-xs antialiased overflow-hidden selection:bg-[#005a9e] selection:text-white print:h-auto print:overflow-visible print:bg-white">
      {/* --- BARRERA DE SEGURIDAD GLOBAL (VERSIÓN BETA) --- */}
      {globalLock && (
        <div className="fixed inset-0 z-[999999] bg-[#0f172a] flex flex-col items-center justify-center p-4">
          <div className="bg-[#1e293b] p-8 rounded-lg shadow-2xl border border-slate-700 w-full max-w-sm text-center">
            <h1 className="text-2xl font-black text-white mb-2 tracking-tight">Constructor EVM <span className="text-blue-500">BETA</span></h1>
            <p className="text-xs text-slate-400 mb-6 uppercase tracking-wider">Acceso Restringido - Fremiot Studio 3D</p>

            <input 
              type="password" 
              autoFocus
              value={globalPwd}
              onChange={(e) => setGlobalPwd(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  // AQUÍ ESTÁ TU CONTRASEÑA. CÁMBIALA CUANDO QUIERAS.
                  if (globalPwd === "tesis2026") {
                    setGlobalLock(false);
                  } else {
                    setGlobalError("Clave incorrecta. Acceso denegado.");
                    setGlobalPwd('');
                  }
                }
              }}
              placeholder="Ingrese la contraseña..." 
              className="w-full bg-slate-900 border border-slate-600 text-white px-4 py-3 rounded text-center mb-2 focus:border-blue-500 outline-none"
            />
            {globalError && <p className="text-red-500 text-[11px] font-bold mb-4">{globalError}</p>}

            <button 
              onClick={() => {
                if (globalPwd === "tesis2026") setGlobalLock(false);
                else { setGlobalError("Clave incorrecta."); setGlobalPwd(''); }
              }}
              className="w-full bg-blue-600 hover:bg-blue-700 text-white font-bold py-3 rounded transition-colors"
            >
              Ingresar a la Plataforma
            </button>
          </div>
        </div>
      )}
      {/* --- INICIO DE MODALES FLOTANTES --- */}
        
        {/* 1. Cajetín de Error Visual */}
        {errorMessage && (
          <div className="fixed top-4 right-4 z-[999] bg-red-600 text-white px-5 py-3 rounded shadow-xl animate-in fade-in slide-in-from-top-2 flex items-center gap-3">
            <span className="font-bold">⚠️ {errorMessage}</span>
            <button onClick={() => setErrorMessage(null)} className="font-black hover:text-red-200">✕</button>
          </div>
        )}

        {/* 2. Modal de Confirmación Propio */}
        {confirmDialog.isOpen && (
          <div className="fixed inset-0 z-[9999] bg-slate-900/60 backdrop-blur-sm flex items-center justify-center p-4">
            <div className="bg-white rounded-md shadow-2xl p-6 max-w-sm w-full border border-slate-200 animate-in zoom-in-95">
              <h3 className="text-base font-black text-slate-800 mb-2 flex items-center gap-2">
                <span className="text-blue-600">⚠️</span> Confirmación Requerida
              </h3>
              <p className="text-[12px] text-slate-600 mb-6 font-medium leading-relaxed">{confirmDialog.message}</p>
              <div className="flex justify-end gap-2">
                <button 
                  onClick={() => setConfirmDialog({ isOpen: false, message: '', onConfirm: null })} 
                  className="px-4 py-1.5 text-[11px] font-bold text-slate-600 bg-slate-100 hover:bg-slate-200 rounded transition-colors">
                  Cancelar
                </button>
                <button 
                  onClick={() => { 
                    confirmDialog.onConfirm(); 
                    setConfirmDialog({ isOpen: false, message: '', onConfirm: null }); 
                  }} 
                  className="px-4 py-1.5 text-[11px] font-bold text-white bg-blue-600 hover:bg-blue-700 rounded shadow-sm transition-colors">
                  Confirmar
                </button>
              </div>
            </div>
          </div>
        )}
        
        {/* --- FIN DE MODALES FLOTANTES --- */}
      {/* --- TOP NAVIGATION BAR --- */}
      <header className="bg-[#1a2233] text-white flex flex-col shrink-0 z-30 no-print border-b border-slate-400">
        <div className="h-10 flex items-center justify-between px-4">
          <div className="flex items-center space-x-4">
            <a 
  href="#"
  onClick={(e) => {
    e.preventDefault();
    // Electron usa 'shell' para abrir el navegador predeterminado de Windows
    if (window.require) {
      const { shell } = window.require('electron');
      shell.openExternal("https://wa.me/51946780938?text=Hola%20equipo%20de%20Fremiot%20Studio,%20necesito%20soporte%20t%C3%A9cnico%20con%20el%20software%20Constructor%20EVM.");
    } else {
      window.open("https://wa.me/51946780938?text=Hola%20equipo%20de%20Fremiot%20Studio,%20necesito%20soporte%20t%C3%A9cnico%20con%20el%20software%20Constructor%20EVM.", "_blank");
    }
  }}
  className="bg-emerald-500 hover:bg-emerald-600 text-white flex items-center gap-1.5 px-4 h-10 transition-colors cursor-pointer"
>
            <svg viewBox="0 0 24 24" width="14" height="14" stroke="currentColor" strokeWidth="2" fill="none" strokeLinecap="round" strokeLinejoin="round"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7A2 2 0 0 1 22 16.92z"></path></svg>
            <span className="text-[10px] font-bold uppercase tracking-wider">Soporte Técnico</span>
          </a>
            <div className="hidden lg:block h-4 w-px bg-slate-600"></div>
            
            <div className="hidden lg:flex items-center space-x-2">
              <span className="text-[10px] font-semibold text-slate-400 uppercase tracking-wider">Proyecto:</span>
              <button 
                onClick={() => setIsConfigOpen(true)}
                className="flex items-center space-x-1.5 bg-[#2c3e50] border border-[#34495e] text-white font-medium text-[11px] rounded-sm px-2 py-0.5 hover:bg-[#34495e] transition-colors"
              >
                <span>{projectConfig.name}</span>
                <Settings size={12} className="text-slate-400"/>
              </button>
            </div>

            <div className="hidden lg:flex items-center space-x-2 ml-4">
              <span className="text-[10px] font-semibold text-slate-400 uppercase tracking-wider">Corte EVM:</span>
              <div className="relative">
                <select value={dashMonth} onChange={(e) => setDashMonth(Number(e.target.value))} className="appearance-none bg-[#2c3e50] border border-[#34495e] text-white font-bold text-[11px] rounded-sm pl-2 pr-6 py-0.5 focus:outline-none cursor-pointer hover:bg-[#34495e]">
                  {Array.from({length: durationMonths}, (_, i) => i + 1).map(m => <option key={m} value={m}>{getPeriodLabel(m)}</option>)}
                </select>
                <ChevronDown size={12} className="absolute right-1.5 top-1/2 -translate-y-1/2 text-slate-400 pointer-events-none"/>
              </div>
              {/* --- NUEVO BOTÓN DE PDF (CON DETECTOR) --- */}
              <button 
                onClick={() => {
                  if (!reporteRef.current) {
                    setErrorMessage("🚧 Error de impresión: Motor PDF no conectado.");
setTimeout(() => setErrorMessage(null), 3000);
                  } else {
                    generarPDF();
                  }
                }}
                className="flex items-center px-3 py-1 bg-[#005a9e] hover:bg-blue-500 text-white text-[11px] font-bold rounded-sm transition-colors ml-4"
              >
                <FileText size={14} className="mr-1.5" />
                Exportar PDF
              </button>
            </div>
          </div>
          
          <div className="flex items-center space-x-4">
            {/* --- INICIO: PIE DE PRESUPUESTO A LA VISTA --- */}
        <div className="flex items-center space-x-4 mr-2 bg-[#2c3e50] px-3 py-1.5 rounded-sm border border-slate-600">
  <div className="flex items-center space-x-1.5">
  <span className="text-[10px] font-bold text-slate-300 uppercase">G.G.(%):</span>
  <input type="number" step="any" disabled={isLocked} className="w-14 px-1 py-0.5 text-right text-[11px] font-bold outline-none border border-slate-500 bg-slate-700 text-white"
    defaultValue={projectConfig.ggPercent}
    onBlur={(e) => setProjectConfig({...projectConfig, ggPercent: parseFloat(e.target.value) || 0})}
  />
</div>
<div className="flex items-center space-x-1.5">
  <span className="text-[10px] font-bold text-slate-300 uppercase">Util.(%):</span>
  <input type="number" step="any" disabled={isLocked} className="w-14 px-1 py-0.5 text-right text-[11px] font-bold outline-none border border-slate-500 bg-slate-700 text-white"
    defaultValue={projectConfig.utilPercent}
    onBlur={(e) => setProjectConfig({...projectConfig, utilPercent: parseFloat(e.target.value) || 0})}
  />
</div>
<div className="flex items-center space-x-1.5">
  <span className="text-[10px] font-bold text-slate-300 uppercase">IGV(%):</span>
  <input type="number" step="any" disabled={isLocked} className="w-14 px-1 py-0.5 text-right text-[11px] font-bold outline-none border border-slate-500 bg-slate-700 text-white"
    defaultValue={projectConfig.igvPercent}
    onBlur={(e) => setProjectConfig({...projectConfig, igvPercent: parseFloat(e.target.value) || 0})}
  />
</div>
<div className="flex items-center space-x-1.5">
  <span className="text-[10px] font-bold text-slate-300 uppercase">Ret. F.G.(%):</span>
  <input type="number" step="any" disabled={isLocked} className="w-14 px-1 py-0.5 text-right text-[11px] font-bold outline-none border border-slate-500 bg-slate-700 text-white"
    defaultValue={projectConfig.retPercent}
    onBlur={(e) => setProjectConfig({...projectConfig, retPercent: parseFloat(e.target.value) || 0})}
  />
</div>
</div>
        {/* --- FIN: PIE DE PRESUPUESTO A LA VISTA --- */}
            {/* --- INICIO DEL BLOQUEO DE BOTONES --- */}
        {!isLocked && (
          <>
            <input type="file" accept=".evm, .json" ref={backupInputRef} onChange={handleImportBackup} className="hidden" />
            <button onClick={handleExportBackup} className="text-slate-300 hover:text-white transition-colors flex items-center space-x-1.5 border border-slate-600 px-2 py-0.5 rounded-sm bg-[#2c3e50]" title="Guardar Copia de Seguridad">
              <Save size={12}/> <span className="hidden sm:inline text-[10px] font-bold uppercase tracking-wider">Guardar</span>
            </button>
            <button onClick={() => backupInputRef.current?.click()} className="text-slate-300 hover:text-white transition-colors flex items-center space-x-1.5 border border-slate-600 px-2 py-0.5 rounded-sm bg-[#2c3e50]" title="Cargar Copia de Seguridad">
              <FolderOpen size={12}/> <span className="hidden sm:inline text-[10px] font-bold uppercase tracking-wider">Cargar</span>
            </button>
            
            <button onClick={() => setIsConfigOpen(true)} className="text-slate-300 hover:text-white transition-colors flex items-center space-x-1.5 border border-slate-600 px-2 py-0.5 rounded-sm bg-[#2c3e50]">
              <Settings size={12}/> <span className="hidden sm:inline text-[10px] font-bold uppercase tracking-wider">Configurar</span>
            </button>
            </>
        )}
        {/* --- FIN DEL BLOQUEO DE BOTONES --- */}
          </div>
        </div>

        {/* Ribbon Menu Técnico */}
        <nav className="flex items-end px-2 pt-2 space-x-0.5 overflow-x-auto custom-scrollbar bg-[#e2e8f0]">
          {[
             { id: 'dashboard', icon: LayoutDashboard, label: 'Dashboard EVM' },
            { id: 'plan', icon: ListTodo, label: '1. Valorizado Base (PV)' },
            { id: 'avance', icon: CheckSquare, label: '2. Avance Físico (EV)' },
            { id: 'gastos', icon: Wallet, label: '3. Costo Directo Real (AC)' },
            { id: 'curve', icon: LayoutDashboard, label: 'Dashboard Principal (Curva S)' },
            { id: 'msproject', icon: Calendar, label: 'Control Total (EVM)' },
            // { id: 'analisis', icon: Search, label: 'Análisis de Partidas' },
            { id: 'cpm', icon: GitCommit, label: 'Alertas y Control' },
            { id: 'reports', icon: Layers, label: 'Reporte de Valorización' },
            { id: 'valuation_matrix', icon: ListChecks, label: 'Hoja de Valorización' },
            { id: 'lean', icon: LayoutDashboard, label: 'Trenes de Trabajo (Lean)' },
            { id: 'compare', icon: GitCompare, label: 'Comparar Obras' },
            { id: 'quality', icon: ShieldCheck, label: 'Control de Calidad' },
            { id: 'guia', icon: BookOpen, label: 'Guía y Fórmulas' }
            
          ].map(tab => (
            <button 
              key={tab.id} onClick={() => setActiveTab(tab.id)}
              className={`flex items-center space-x-1.5 px-3 py-1.5 transition-all text-[11px] font-semibold whitespace-nowrap border-t border-r border-l ${activeTab === tab.id ? 'bg-white text-[#005a9e] border-slate-300 border-t-[#005a9e] border-t-2 z-10 rounded-t-sm' : 'bg-transparent text-slate-600 border-transparent hover:bg-slate-300 rounded-t-sm'}`}
            >
              <tab.icon size={12} className={activeTab === tab.id ? 'text-[#005a9e]' : 'text-slate-500'}/> <span>{tab.label}</span>
            </button>
          ))}
        </nav>
      </header>

      {/* --- CONTENIDO PRINCIPAL (WORKSPACE) --- */}
      <main className={`flex-1 overflow-hidden flex flex-col print:block print:max-w-none print:w-[100%] print:p-0 ${activeTab === 'reports' ? 'bg-[#e2e8f0]' : 'p-2 lg:p-3 bg-[#eef0f3]'}`}>
        <div className="w-full h-full flex flex-col relative print:block">

          {activeTab !== 'reports' && activeTab !== 'analisis' && activeTab !== 'cpm' && activeTab !== 'msproject' && activeTab !== 'dashboard' && renderKpiCards}


          {/* === MÓDULO 1: VALORIZADO BASE === */}
          {activeTab === 'plan' && (
          <div className="bg-white border border-slate-300 rounded-sm overflow-hidden flex flex-col flex-1 animate-in fade-in duration-200">
            <div className="p-2 border-b border-slate-300 bg-slate-50 flex flex-col lg:flex-row lg:items-center justify-between gap-2 shrink-0">
              <div className="flex items-center space-x-4">
                <div className="flex items-center space-x-1.5">
                  <ListTodo size={14} className="text-[#005a9e]"/>
                  <h2 className="text-xs font-bold text-slate-800 uppercase tracking-wide">Valorizado Base (Línea Base)</h2>
                </div>
                <div className="h-4 w-px bg-slate-300 hidden sm:block"></div>
                <button onClick={() => setIsConfigOpen(true)} className="flex items-center space-x-3 bg-white border border-slate-300 rounded-sm px-3 py-1 text-[10px] text-slate-700 hover:bg-[#e8f0fe] hover:border-[#005a9e] hover:text-[#005a9e] transition-colors shadow-sm group">
                  <div className="flex items-center">
                     <span className="font-bold mr-1 text-slate-500 group-hover:text-[#005a9e]">Inicio:</span> 
                     {/* Se añade T12:00:00 para forzar el mediodía y evitar el salto de zona horaria */}
                     <span className="font-semibold">{new Date(projectConfig.startDate + 'T12:00:00').toLocaleDateString('es-PE')}</span>
                  </div>
                  <div className="w-px h-3 bg-slate-300"></div>
                  <div className="flex items-center">
                     <span className="font-bold mr-1 text-slate-500 group-hover:text-[#005a9e]">Fin:</span> 
                     <span className="font-semibold">{new Date(projectConfig.endDate + 'T12:00:00').toLocaleDateString('es-PE')}</span>
                  </div>
                </button>
              </div>

              <div className="flex items-center justify-end space-x-2">
                  <div className="flex items-center border border-slate-300 bg-white rounded-sm h-6">
                    <span className="text-[10px] font-semibold text-slate-600 px-2 border-r border-slate-300 bg-slate-100 h-full flex items-center">Periodos:</span>
                    <button onClick={() => setDurationMonths(Math.max(1, durationMonths - 1))} className="px-1.5 text-slate-500 hover:text-slate-800 hover:bg-slate-100 h-full flex items-center transition-colors"><MinusCircle size={10}/></button>
                    <span className="text-[11px] font-bold text-slate-800 w-4 text-center">{durationMonths}</span>
                    <button onClick={() => setDurationMonths(durationMonths + 1)} className="px-1.5 text-slate-500 hover:text-slate-800 hover:bg-slate-100 h-full flex items-center transition-colors border-r border-slate-300"><PlusCircle size={10}/></button>
                  </div>
                  
                  <div className="flex items-center border border-slate-300 bg-white rounded-sm h-6">
                    <button onClick={() => setPlanMode('percent')} className={`px-2 h-full text-[9px] font-bold uppercase transition-colors flex items-center ${planMode === 'percent' ? 'bg-[#e8f0fe] text-[#005a9e]' : 'text-slate-500 hover:bg-slate-100'}`}>% Avance</button>
                    <div className="w-px h-full bg-slate-300"></div>
                    <button onClick={() => setPlanMode('qty')} className={`px-2 h-full text-[9px] font-bold uppercase transition-colors flex items-center ${planMode === 'qty' ? 'bg-[#e8f0fe] text-[#005a9e]' : 'text-slate-500 hover:bg-slate-100'}`}>Metrado</button>
                  </div>
                  {/* --- BOTÓN DE CANDADO --- */}
        <button 
          onClick={handleToggleLock}
          className={`flex items-center justify-center space-x-1.5 px-2 py-1 border rounded-sm text-[10px] font-semibold transition-colors mr-2 ${isLocked ? 'bg-slate-100 text-slate-500 border-slate-300 hover:bg-slate-200' : 'bg-red-50 text-red-600 border-red-300 hover:bg-red-100'}`}
        >
          
          
          {isLocked ? <Lock size={12} /> : <Unlock size={12} />}
          <span className="hidden lg:inline">{isLocked ? 'MODO LECTURA' : 'BLOQUEAR EDICIÓN'}</span>
        </button>

        {/* Ocultamos el botón Añadir si está bloqueado */}
        {!isLocked && (
                  
                  <button onClick={handleAddWBS} className="flex items-center space-x-1.5 px-2 py-1 border border-[#005a9e] rounded-sm text-[10px] font-semibold text-white bg-[#005a9e] hover:bg-[#004a82] transition-colors">
                    <Plus size={12}/> <span className="hidden lg:inline">Añadir WBS</span>
                  </button>
                  )}
              </div>
            </div>

            <div className="overflow-auto flex-1 bg-slate-50 custom-scrollbar relative">
              <table className="w-full text-left border-collapse min-w-[1200px]">
                <thead className="sticky top-0 z-20">
                  <tr className="bg-[#f0f0f0] text-[10px] font-semibold text-slate-700">
                    <th colSpan="5" className="border border-slate-300 px-2 py-1 text-center bg-[#e1e5eb]">Estructura de Desglose (WBS)</th>
                    <th colSpan="3" className="border border-slate-300 px-2 py-1 text-center bg-[#e1e5eb]">Presupuesto Base (BAC)</th>
                    <th colSpan={durationMonths} className="border border-slate-300 px-2 py-1 text-center bg-[#dbe8f9] text-[#005a9e]">Distribución (PV)</th>
                  </tr>
                  <tr className="bg-[#f0f0f0] text-[9px] text-slate-600 uppercase font-bold tracking-wider">
                    <th className="border border-slate-300 px-2 py-1 sticky left-0 z-10 w-20 text-center bg-[#f0f0f0]">WBS</th>
                    <th className="border border-slate-300 px-2 py-1 text-center w-12" title="Ruta Crítica">CPM</th>
                    <th className="border border-slate-300 px-2 py-1 min-w-[280px]">Descripción de Partida</th>
                    <th className="border border-slate-300 px-2 py-1 text-center w-24">Estado</th>
                    <th className="border border-slate-300 px-2 py-1 text-center w-12">Und</th>
                    <th className="border border-slate-300 px-2 py-1 text-right w-20">Metrado</th>
                    <th className="border border-slate-300 px-2 py-1 text-right w-20">P.U. (S/)</th>
                    <th className="border border-slate-300 px-2 py-1 text-right w-24">Parcial (S/)</th>
                    {Array.from({length: durationMonths}, (_, i) => i + 1).map(m => (
                      <th key={m} className="border border-slate-300 px-1 py-1 text-right w-24 bg-[#f8fafc]">
                        <input 
  key={`plabel-${m}-${getPeriodLabel(m)}`}
  type="text" 
  defaultValue={getPeriodLabel(m)} 
  onBlur={(e) => setPeriodLabels(prev => ({...prev, [m]: e.target.value}))}
  className="w-full bg-transparent outline-none text-right font-bold text-slate-600 focus:bg-[#e8f0fe] focus:text-[#005a9e] rounded-sm transition-colors"
  title="Clic para renombrar periodo"
/>
                      </th>
                    ))}
                  </tr>
                </thead>

                <tbody key={`body-${items.length}-${projectConfig.name}`} className="text-[11px] text-slate-800 bg-white">
                  {items.length === 0 && (
                    <tr><td colSpan={8 + durationMonths} className="text-center py-8 text-slate-500 font-medium">Vacío. Importe un archivo CSV o añada un WBS manualmente.</td></tr>
                  )}
                  {items.map((item) => {
                    if (item.type === 'wbs') {
                      const depth = item.id.split('.').length - 1;
                      const isTopLevel = depth === 0;
                      const totalQty = getWBSPartial(item.id, 'qty');
                      const totalCost = getWBSPartial(item.id, 'total');

                      return (
                        <tr key={item.id} className={`font-bold transition-colors group/wbs ${isTopLevel ? 'bg-slate-200 text-[#005a9e] border-y-2 border-slate-400' : 'bg-[#e9ecef] text-slate-900'} ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                          <td className={`border px-2 py-1 sticky left-0 z-10 ${isTopLevel ? 'border-slate-400 bg-slate-200' : 'border-slate-300 bg-[#e9ecef]'}`}>
                            <div className="flex items-center justify-center space-x-1.5">
                              <input type="checkbox" checked={item.isIncluded !== false} onChange={(e) => handleToggleInclude(item.id, e.target.checked, 'wbs')} className="cursor-pointer" title="Incluir en EVM" />
                              <span>{item.id}</span>
                            </div>
                          </td>
                          <td className={`border px-2 py-1 ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                          <td className={`border px-2 py-1 flex items-center group relative h-full ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`} style={{ paddingLeft: `${Math.max(1, depth * 12)}px` }}>
                            <ChevronDown size={12} className={`mr-1 shrink-0 ${isTopLevel ? 'text-slate-600' : 'text-slate-500'}`}/> 
                            <input key={`desc-${item.id}`} type="text" defaultValue={item.desc} onBlur={(e) => handlePlanChange(item.id, 'desc', e.target.value)} className="w-full bg-transparent outline-none text-slate-800 focus:text-[#005a9e] font-semibold" />
                            {!isLocked && (
                            <div className="absolute right-1 opacity-0 group-hover/wbs:opacity-100 transition-opacity flex space-x-0.5">
                              <button onClick={() => { setEditingItem(item); setModalData({ start: item.startDate || projectConfig.startDate, end: item.endDate || projectConfig.endDate, qty: item.qty || 0, price: item.price || 0 }); }} className="p-0.5 bg-slate-100 text-slate-700 hover:bg-white rounded border border-slate-300" title="Definir Fechas Generales"><CalendarDays size={10}/></button>
                              <button onClick={() => handleAddSubWbs(item.id)} className="p-0.5 bg-slate-100 text-slate-700 hover:bg-white rounded border border-slate-300" title="Añadir Sub-Título"><Plus size={10}/></button>
                              <button onClick={() => handleAddSubItem(item.id)} className="p-0.5 bg-blue-100 text-[#005a9e] hover:bg-blue-200 rounded border border-blue-200" title="Añadir Partida"><ListTodo size={10}/></button>
                              <button onClick={() => handleDeleteItem(item.id)} className="p-0.5 bg-red-100 text-red-600 hover:bg-red-200 rounded border border-red-200" title="Eliminar"><Trash2 size={10}/></button>
                            </div>
                            )}
                          </td>
                          <td className={`border px-2 py-1 ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                          <td className={`border px-1 py-1 text-center ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}>
                            <input key={`unit-${item.id}`} type="text" defaultValue={item.unit || ''} onBlur={(e) => handlePlanChange(item.id, 'unit', e.target.value)} className="w-full bg-transparent text-center outline-none font-semibold text-slate-600 focus:text-[#005a9e] uppercase text-[10px]" />
                          </td>
                          <td className={`border px-2 py-1 text-right ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}>{formatNumber(totalQty)}</td>
                          <td className={`border px-2 py-1 text-right ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                          <td className={`border px-2 py-1 text-right font-bold ${isTopLevel ? 'border-slate-400 text-slate-800' : 'border-slate-300 text-slate-800'}`}>S/ {formatCurrency(totalCost)}</td>
                          {Array.from({length: durationMonths}, (_, i) => i + 1).map(m => {
                            const wbsMesPlan = items.filter(i => i.type === 'item' && i.id.startsWith(item.id+'.') && i.isIncluded !== false).reduce((sum, i) => sum + (i[`planM${m}`]*i.price || 0), 0);
                            return <td key={m} className={`border px-2 py-1 text-right ${isTopLevel ? 'border-slate-400 text-[#005a9e] font-bold' : 'border-slate-300 text-slate-600'}`}>{wbsMesPlan > 0 ? `S/ ${formatCurrency(wbsMesPlan)}` : ''}</td>
                          })}
                        </tr>
                      );
                    }

                    const depth = item.id.split('.').length - 1;
                    return (
                    <tr key={item.id} className={`hover:bg-[#f2f8fc] transition-colors group/item bg-white border-b border-slate-200 ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                      <td className="border border-slate-300 px-2 py-1 font-medium text-slate-500 sticky left-0 bg-white group-hover/item:bg-[#f2f8fc]">
                        <div className="flex items-center justify-center space-x-1.5">
                          <input type="checkbox" checked={item.isIncluded !== false} onChange={(e) => handleToggleInclude(item.id, e.target.checked, 'item')} className="cursor-pointer" title="Incluir en EVM" />
                          <span>{item.id}</span>
                        </div>
                      </td>
                      <td className="border border-slate-300 p-0 text-center relative bg-slate-50 group/cpm">
                        <button disabled={isLocked} onClick={() => toggleCPM(item.id)} className={`w-full h-full flex items-center justify-center transition-colors ${item.isCPM ? 'text-[#c5221f] bg-[#fce8e6]' : 'text-transparent hover:text-slate-300'}`} title={item.isCPM ? "En Ruta Crítica" : "Añadir a Ruta Crítica"}>
                           <GitCommit size={14} />
                        </button>
                      </td>
                      <td className="border border-slate-300 px-2 py-1 flex items-center relative h-full" style={{ paddingLeft: `${Math.max(1, depth * 12)}px` }}>
                        <input key={`desc-${item.id}`} type="text" readOnly={isLocked} defaultValue={item.desc} onBlur={(e) => handlePlanChange(item.id, 'desc', e.target.value)} className="w-full bg-transparent outline-none font-semibold text-slate-700 focus:text-[#005a9e] truncate pr-2" />
                        {!isLocked && (
                        <div className="absolute right-1 opacity-0 group-hover/item:opacity-100 transition-opacity flex space-x-0.5">
                           <button onClick={() => { setEditingItem(item); setModalData({ start: item.startDate || projectConfig.startDate, end: item.endDate || projectConfig.endDate, qty: item.qty || 0, price: item.price || 0 }); }} className="p-0.5 bg-slate-100 text-[#005a9e] border border-slate-300 hover:bg-slate-200 rounded" title="Programación Avanzada"><CalendarDays size={12}/></button>
                           <button onClick={() => handleDeleteItem(item.id)} className="p-0.5 bg-slate-100 text-red-500 border border-slate-300 hover:bg-red-50 rounded" title="Eliminar Partida"><Trash2 size={12}/></button>
                        </div>
                        )}
                      </td>
                      <td className="border border-slate-300 p-0 text-center relative">
                        <select disabled={isLocked}
                           value={item.status || 'Pendiente'} 
                           onChange={(e) => handleStatusChange(item, e.target.value)}
                           className={`w-full h-full text-[9px] font-bold uppercase outline-none cursor-pointer appearance-none text-center px-1 ${
                              item.status === 'En Ejecución' ? 'bg-[#e8f0fe] text-[#005a9e]' :
                              item.status === 'Completado' ? 'bg-[#e6f4ea] text-[#137333]' :
                              item.status === 'En Pausa' ? 'bg-[#fce8e6] text-[#c5221f]' :
                              'bg-transparent text-slate-500 hover:bg-slate-50'
                           }`}
                         >
                            <option value="Pendiente">Pendiente</option>
                            <option value="En Ejecución">En Ejecución</option>
                            <option value="En Pausa">En Pausa</option>
                            <option value="Completado">Completado</option>
                         </select>
                      </td>
                      <td className="border border-slate-300 p-0 text-center">
                        <input 
  key={`unit-${item.id}`} 
  type="text" 
  disabled={isLocked} 
  defaultValue={item.unit || ''} 
  onBlur={(e) => handlePlanChange(item.id, 'unit', e.target.value)} 
  className="w-full h-full bg-transparent text-center outline-none uppercase text-[10px] focus:bg-[#e8f0fe]"
/>
                      </td>
                      <td className="border border-slate-300 p-0">
                        <input 
  key={`qty-${item.id}`} 
  type="number" 
  step="any" 
  disabled={isLocked} 
  defaultValue={item.qty === 0 ? '' : item.qty} 
  onBlur={(e) => handlePlanChange(item.id, 'qty', e.target.value)} 
  className="w-full h-full px-2 text-right bg-transparent outline-none font-semibold focus:bg-[#e8f0fe]" 
  placeholder="0.00" 
/>
                      </td>
                      <td className="border border-slate-300 p-0">
                        <input 
  key={`price-${item.id}`} 
  type="number" 
  step="any" 
  disabled={isLocked} 
  defaultValue={item.price === 0 ? '' : item.price} 
  onBlur={(e) => handlePlanChange(item.id, 'price', e.target.value)} 
  className="w-full h-full px-2 text-right bg-transparent outline-none focus:bg-[#e8f0fe]" 
  placeholder="0.00" 
/>
                      </td>
                      <td className="border border-slate-300 px-2 py-1 text-right font-bold bg-slate-50">S/ {formatCurrency(item.qty * item.price)}</td>

                      {Array.from({length: durationMonths}, (_, i) => i + 1).map(m => {
  // 1. Obtenemos el METRADO FÍSICO guardado en tu base de datos
  const valPlan = parseFloat(item[`planM${m}`]) || 0; 
  
  // 2. Magia visual: Qué mostrar según el botón presionado (sin alterar la BD)
  const displayValue = planMode === 'percent' 
    ? (item.qty > 0 && valPlan > 0 ? parseFloat(((valPlan / item.qty) * 100).toFixed(2)) : '') 
    : (valPlan === 0 ? '' : parseFloat(valPlan.toFixed(2)));

  return (
    <td key={m} className="border border-slate-300 p-0 text-right group/cell hover:border-[#005a9e] relative">
      <div className="flex flex-col items-end h-full w-full justify-center px-1">
        <div className="flex items-center w-full justify-end">
          <input
            key={`input-${item.id}-${m}-${planMode}`} 
            type="number"
            step="any"
            disabled={isLocked}
            className={`w-full h-full text-right bg-transparent outline-none text-[11px] font-semibold focus:bg-[#e8f0fe] ${valPlan > 0 ? 'text-[#005a9e]' : 'text-slate-400'}`}
            defaultValue={displayValue}
            onBlur={(e) => {
              let inputValue = parseFloat(e.target.value) || 0;
              let metradoAGuardar = inputValue;
              
              // Si escribes "50" estando en MODO %, lo convertimos a m3 antes de guardarlo
              if (planMode === 'percent' && item.qty > 0) {
                metradoAGuardar = (inputValue / 100) * item.qty;
              }
              
              // Siempre guardamos Metrado en la BD
              handlePlanChange(item.id, `planM${m}`, metradoAGuardar);
            }}
          />
          {planMode === 'percent' && valPlan > 0 && (
            <span className="text-[9px] text-slate-400 ml-0.5">%</span>
          )}
        </div>
      </div>
    </td>
  );
})}
                    </tr>
                  )})}
                </tbody>
                {/* --- PIE DE PRESUPUESTO VISUAL --- */}
                <tfoot className="sticky bottom-0 bg-white z-20 shadow-[0_-4px_6px_-1px_rgba(0,0,0,0.1)] border-t-2 border-slate-400 text-[11px] text-right">
                  <tr>
                    <td colSpan="7" className="border border-slate-300 px-2 py-1 font-bold text-slate-600">COSTO DIRECTO</td>
                    <td className="border border-slate-300 px-2 py-1 font-bold text-slate-800 bg-[#e8f0fe]">S/ {formatCurrency(evmData.CostoDirecto)}</td>
                    <td colSpan={durationMonths} className="border border-slate-300 bg-slate-50"></td>
                  </tr>
                  <tr>
                    <td colSpan="7" className="border border-slate-300 px-2 py-1 font-bold text-slate-600">GASTOS GENERALES ({projectConfig.ggPercent}%)</td>
                    <td className="border border-slate-300 px-2 py-1 font-bold text-slate-700">S/ {formatCurrency(evmData.GastosGenerales)}</td>
                    <td colSpan={durationMonths} className="border border-slate-300 bg-slate-50"></td>
                  </tr>
                  <tr>
                    <td colSpan="7" className="border border-slate-300 px-2 py-1 font-bold text-slate-600">UTILIDAD ({projectConfig.utilPercent}%)</td>
                    <td className="border border-slate-300 px-2 py-1 font-bold text-slate-700">S/ {formatCurrency(evmData.Utilidad)}</td>
                    <td colSpan={durationMonths} className="border border-slate-300 bg-slate-50"></td>
                  </tr>
                  <tr>
                    <td colSpan="7" className="border border-slate-300 px-2 py-1 font-black text-slate-800">SUBTOTAL</td>
                    <td className="border border-slate-300 px-2 py-1 font-black text-slate-800 bg-[#e8f0fe]">S/ {formatCurrency(evmData.Subtotal)}</td>
                    <td colSpan={durationMonths} className="border border-slate-300 bg-slate-50"></td>
                  </tr>
                  <tr>
                    <td colSpan="7" className="border border-slate-300 px-2 py-1 font-bold text-slate-600">IGV ({projectConfig.igvPercent}%)</td>
                    <td className="border border-slate-300 px-2 py-1 font-bold text-slate-700">S/ {formatCurrency(evmData.IGV)}</td>
                    <td colSpan={durationMonths} className="border border-slate-300 bg-slate-50"></td>
                  </tr>
                  <tr>
                    <td colSpan="7" className="border border-slate-300 px-2 py-1.5 font-black text-[#005a9e] text-xs">PRESUPUESTO TOTAL (CONTRATADO)</td>
                    <td className="border border-slate-300 px-2 py-1.5 font-black text-white bg-[#005a9e] text-xs">S/ {formatCurrency(evmData.PresupuestoTotal)}</td>
                    <td colSpan={durationMonths} className="border border-slate-300 bg-slate-50"></td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>
          )}

          {/* === MÓDULO 2: AVANCE === */}
          {activeTab === 'avance' && (
            <div className="bg-white border border-slate-300 rounded-sm overflow-hidden flex flex-col flex-1 animate-in fade-in duration-200">
              <div className="p-2 border-b border-slate-300 bg-slate-50 flex flex-col lg:flex-row justify-between lg:items-center gap-2 shrink-0">
                <div className="flex items-center space-x-1.5">
                  <CheckSquare size={14} className="text-[#005a9e]"/>
                  <h2 className="text-xs font-bold text-slate-800 uppercase tracking-wide">Avance Valorizado (Ejecución Física)</h2>
                <div className="flex items-center space-x-4">
                  <div className="flex items-center space-x-2">
                    <span className="text-[10px] font-semibold text-slate-600">Periodo de Ingreso:</span>
                    <div className="flex bg-white border border-slate-300 rounded-sm overflow-hidden">
                      {Array.from({length: durationMonths}, (_, i) => i + 1).map(m => (
                        <button key={m} onClick={() => setExecMonth(m)} className={`px-2.5 py-1 text-[10px] font-bold border-r border-slate-200 last:border-none transition-colors ${execMonth === m ? 'bg-[#005a9e] text-white' : 'text-slate-600 hover:bg-slate-100'}`}>{getPeriodLabel(m)}</button>
                      ))}
                    </div>
                  </div>
                  
                  <button disabled={isLocked} onClick={handleSyncLeanToEV}
  className="ml-2 flex items-center gap-1.5 bg-emerald-600 hover:bg-emerald-700 text-white text-[10px] font-bold px-3 py-1.5 rounded shadow-sm transition-colors uppercase tracking-wider"
  title="Importar sumatoria de Metrados Reales desde Trenes de Trabajo"
>
  <svg className="w-3.5 h-3.5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M9 19v-6a2 2 0 00-2-2H5a2 2 0 00-2 2v6a2 2 0 002 2h2a2 2 0 002-2zm0 0V9a2 2 0 012-2h2a2 2 0 012 2v10m-6 0a2 2 0 002 2h2a2 2 0 002-2m0 0V5a2 2 0 012-2h2a2 2 0 012 2v14a2 2 0 01-2 2h-2a2 2 0 01-2-2z" />
  </svg>
  Importar Avance Lean
</button>
                  {/* --- NUEVO: INPUT DEL FACTOR K --- */}
                  <div className="flex items-center space-x-2 border-l border-slate-300 pl-4">
                    <span className="text-[10px] font-semibold text-slate-600" title="Coeficiente de Reajuste (Fórmula Polinómica)">Factor K ({getPeriodLabel(execMonth)}):</span>
                    <input 
                      type="number" 
                      disabled={isLocked}
                      step="0.001" 
                      key={`kfactor-${execMonth}`}
                      defaultValue={getKFactor(execMonth)}
                      onBlur={(e) => setKFactors(prev => ({...prev, [execMonth]: parseFloat(e.target.value) || 1}))}
                      className="w-20 px-2 py-1 text-[11px] font-bold text-center text-[#005a9e] border border-[#005a9e] rounded-sm focus:outline-none focus:ring-1 focus:ring-[#005a9e] bg-[#e8f0fe]"
                    />
                  </div>
                </div>
                  <span className="text-[10px] font-semibold text-slate-600">Periodo de Ingreso:</span>
                  <div className="flex bg-white border border-slate-300 rounded-sm overflow-hidden">
                    {Array.from({length: durationMonths}, (_, i) => i + 1).map(m => (
                      <button key={m} onClick={() => setExecMonth(m)} className={`px-2.5 py-1 text-[10px] font-bold border-r border-slate-200 last:border-none transition-colors ${execMonth === m ? 'bg-[#005a9e] text-white' : 'text-slate-600 hover:bg-slate-100'}`}>{getPeriodLabel(m)}</button>
                    ))}
                  </div>
                </div>
              </div>

              <div className="overflow-auto flex-1 bg-slate-50 custom-scrollbar relative">
                <table className="w-full text-left border-collapse min-w-[1000px]">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#f0f0f0] text-[9px] text-slate-600 uppercase font-bold tracking-wider">
                      <th className="border border-slate-300 px-2 py-1 sticky left-0 z-10 w-16 text-center bg-[#f0f0f0]">WBS</th>
                      <th className="border border-slate-300 px-2 py-1 min-w-[250px]">Partida</th>
                      <th className="border border-slate-300 px-2 py-1 text-center w-12">Und</th>
                      <th className="border border-slate-300 px-2 py-1 text-right w-24">Metrado Plan</th>
                      <th className="border border-slate-300 px-2 py-1 text-right w-24">Metrado Acum. Ant.</th>
                      <th className="border border-slate-300 px-2 py-1 text-center bg-[#e8f0fe] w-32"><span className="text-[#005a9e]">Metrado Actual ({getPeriodLabel(execMonth)})</span></th>
                      <th className="border border-slate-300 px-2 py-1 text-center w-28">Avance %</th>
                      <th className="border border-slate-300 px-2 py-1 text-right w-28 bg-[#e6f4ea] text-[#137333]">Valor Ganado (EV)</th>
                    </tr>
                  </thead>
                  <tbody key={`body-${items.length}-${projectConfig.name}`} className="text-[11px] text-slate-800 bg-white">
                    {items.map(item => {
                      if (item.type === 'wbs') {
                        const depth = item.id.split('.').length - 1;
                        const isTopLevel = depth === 0;
                        const evMesTotal = items.filter(i => i.type === 'item' && i.id.startsWith(item.id + '.') && i.isIncluded !== false).reduce((sum, i) => sum + ((i[`execM${execMonth}`] || 0) * i.price), 0);
                        return (
                          <tr key={item.id} className={`font-bold border-b ${isTopLevel ? 'bg-[#3a4a5a] text-white border-blue-900' : 'bg-slate-200 text-slate-900 border-slate-300'} ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                            <td className={`border px-2 py-1 text-center sticky left-0 z-10 ${isTopLevel ? 'border-[#2c3e50] bg-[#3a4a5a]' : 'border-slate-300 bg-[#e9ecef]'}`}>{item.id}</td>
                            <td className={`border px-2 py-1 uppercase truncate max-w-[250px] ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`} style={{ paddingLeft: `${Math.max(1, depth * 12)}px` }}>{item.desc}</td>
                            <td className={`border px-2 py-1 text-center uppercase text-[9px] ${isTopLevel ? 'border-[#2c3e50] text-slate-300' : 'border-slate-300 text-slate-500'}`}>{item.unit || ''}</td>
                            <td colSpan="4" className={`border ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                            <td className={`border px-2 py-1 text-right font-bold ${isTopLevel ? 'border-[#2c3e50] text-green-300' : 'border-slate-300 text-[#137333]'}`}>S/ {formatCurrency(evMesTotal)}</td>
                          </tr>
                        )
                      }

                      const depth = item.id.split('.').length - 1;
                      let cumPrev = 0; for(let i=1; i<execMonth; i++) cumPrev += (item[`execM${i}`] || 0);
                      const currentMonthQty = item[`execM${execMonth}`] || 0;
                      const totalExec = cumPrev + currentMonthQty;
                      const percentage = item.qty > 0 ? (totalExec / item.qty) * 100 : 0;
                      const isComplete = percentage >= 100;
                      const EVMes = currentMonthQty * item.price;

                      return (
                      <tr key={item.id} className={`hover:bg-[#f2f8fc] transition-colors border-b border-slate-200 ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                        <td className="border border-slate-300 px-2 py-1 text-center font-medium text-slate-500 sticky left-0 bg-white">{item.id}</td>
                        <td className="border border-slate-300 px-2 py-1" style={{ paddingLeft: `${depth * 12}px` }}>{item.desc}</td>
                        <td className="border border-slate-300 px-2 py-1 text-center text-slate-500 uppercase text-[9px]">{item.unit}</td>
                        <td className="border border-slate-300 px-2 py-1 text-right font-medium">{item.qty}</td>
                        <td className="border border-slate-300 px-2 py-1 text-right text-slate-400">{cumPrev > 0 ? cumPrev.toFixed(2) : '-'}</td>
                        
                        <td className={`border border-slate-300 p-0 ${isComplete && currentMonthQty === 0 ? 'bg-slate-100' : 'bg-[#f4f8ff]'}`}>
                          <input type="number" step="any"
          key={`exec-${item.id}-${execMonth}`}
          className={`w-full h-full px-2 text-center text-[11px] font-bold outline-none focus:bg-[#e8f0fe] focus:ring-1 focus:ring-[#005a9e] ${isComplete && currentMonthQty === 0 ? 'bg-slate-100 text-slate-400' : 'text-slate-800'}`}
          defaultValue={currentMonthQty === 0 ? '' : currentMonthQty} placeholder=""
          disabled={isLocked || (isComplete && currentMonthQty === 0)}
          onBlur={(e) => handleExecChange(item.id, execMonth, e.target.value)} 
        />
                        </td>

                        <td className="border border-slate-300 px-2 py-1 text-center">
                          <div className="flex items-center justify-center space-x-1.5">
                            <span className={`font-bold text-[9px] w-8 text-right ${isComplete ? 'text-[#137333]' : 'text-slate-600'}`}>{percentage.toFixed(0)}%</span>
                            <div className="w-12 bg-slate-200 h-1.5 rounded-none border border-slate-300"><div className={`h-full ${isComplete ? 'bg-[#137333]' : 'bg-[#005a9e]'}`} style={{ width: `${Math.min(percentage, 100)}%` }}></div></div>
                          </div>
                        </td>
                        
                        <td className={`border border-slate-300 px-2 py-1 text-right font-bold ${EVMes > 0 ? 'text-[#137333]' : 'text-slate-400'}`}>
                          {EVMes > 0 ? `S/ ${formatCurrency(EVMes)}` : '-'}
                        </td>
                      </tr>
                    )})}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* === MÓDULO 3: GASTOS CONTABLES === */}
          {activeTab === 'gastos' && (
            <div className="bg-white border border-slate-300 rounded-sm overflow-hidden flex flex-col flex-1 animate-in fade-in duration-200">
              <div className="p-2 border-b border-slate-300 bg-slate-50 flex flex-col lg:flex-row justify-between lg:items-center gap-2 shrink-0">
                <div className="flex items-center space-x-1.5">
                  <Wallet size={14} className="text-[#e65100]"/>
                  <h2 className="text-xs font-bold text-slate-800 uppercase tracking-wide">Control de Costos Directos Reales (AC)</h2>
                </div>
                <div className="flex items-center space-x-2">
                  <span className="text-[10px] font-semibold text-slate-600">Periodo de Gasto:</span>
                  <div className="flex bg-white border border-slate-300 rounded-sm overflow-hidden">
                    {Array.from({length: durationMonths}, (_, i) => i + 1).map(m => (
                      <button key={m} onClick={() => setExecMonth(m)} className={`px-2.5 py-1 text-[10px] font-bold border-r border-slate-200 last:border-none transition-colors ${execMonth === m ? 'bg-[#e65100] text-white' : 'text-slate-600 hover:bg-slate-100'}`}>{getPeriodLabel(m)}</button>
                    ))}
                  </div>
                  <button disabled={isLocked}
  onClick={handleSyncLeanToAC}
  className="ml-2 flex items-center gap-1.5 bg-indigo-600 hover:bg-indigo-700 text-white text-[10px] font-bold px-3 py-1.5 rounded shadow-sm transition-colors uppercase tracking-wider"
  title="Importar sumatoria de Mano de Obra y Equipos desde Trenes de Trabajo"
>
  <svg className="w-3.5 h-3.5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M4 4v5h.582m15.356 2A8.001 8.001 0 1121.21 3v7m0 0H18" />
  </svg>
  Importar de Lean
</button>
                </div>
              </div>

              <div className="overflow-auto flex-1 bg-slate-50 custom-scrollbar relative">
                <table className="w-full text-left border-collapse min-w-[1200px]">
                  <thead className="sticky top-0 z-20">
                    <tr className="bg-[#f0f0f0] text-[9px] text-slate-600 uppercase font-bold tracking-wider">
                      <th className="border border-slate-300 px-2 py-1 sticky left-0 z-10 w-16 text-center bg-[#f0f0f0]">WBS</th>
                      <th className="border border-slate-300 px-2 py-1 min-w-[200px]">Partida</th>
                      <th className="border border-slate-300 px-2 py-1 text-center bg-[#fff4e5] text-[#e65100]">Mano Obra</th>
                      <th className="border border-slate-300 px-2 py-1 text-center bg-[#fff4e5] text-[#e65100]">Materiales</th>
                      <th className="border border-slate-300 px-2 py-1 text-center bg-[#fff4e5] text-[#e65100]">Equipos</th>
                      <th className="border border-slate-300 px-2 py-1 text-center bg-[#fff4e5] text-[#e65100]">Subcontratos</th>
                      <th className="border border-slate-300 px-2 py-1 text-center bg-[#fff4e5] text-[#e65100]">Otros</th>
                      <th className="border border-slate-300 px-2 py-1 text-right bg-slate-200 font-bold text-slate-800">Total AC {getPeriodLabel(execMonth)}</th>
                    </tr>
                  </thead>
                  <tbody key={`body-${items.length}-${projectConfig.name}`} className="text-[11px] text-slate-800 bg-white">
                    {items.map(item => {
                      // SEGURIDAD 1: Convertir ID a string para evitar colapsos
                      const safeId = String(item.id || '');
                      const depth = safeId.split('.').length - 1;

                      if (item.type === 'wbs') {
                        const isTopLevel = depth === 0;
                        const acMesTotal = items.filter(i => i.type === 'item' && String(i.id).startsWith(safeId + '.') && i.isIncluded !== false).reduce((sum, i) => {
                            const ac = i[`acM${execMonth}`] || {};
                            return sum + (Number(ac.mo)||0) + (Number(ac.mat)||0) + (Number(ac.eq)||0) + (Number(ac.sub)||0) + (Number(ac.ot)||0);
                        }, 0);
                        return (
                          <tr key={safeId} className={`font-bold border-b ${isTopLevel ? 'bg-[#3a4a5a] text-white border-blue-900' : 'bg-slate-200 text-slate-900 border-slate-300'} ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                            <td className={`border px-2 py-1 text-center sticky left-0 z-10 ${isTopLevel ? 'border-[#2c3e50] bg-[#3a4a5a]' : 'border-slate-300 bg-[#e9ecef]'}`}>{safeId}</td>
                            <td className={`border px-2 py-1 uppercase truncate max-w-[200px] ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`} style={{ paddingLeft: `${Math.max(1, depth * 12)}px` }}>{item.desc}</td>
                            <td colSpan="5" className={`border ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                            <td className={`border px-2 py-1 text-right font-bold ${isTopLevel ? 'border-[#2c3e50] text-orange-200' : 'border-slate-300 text-[#e65100]'}`}>S/ {formatCurrency(acMesTotal)}</td>
                          </tr>
                        )
                      }

                      // SEGURIDAD 2: Matemáticas puras para evitar errores de Undefined
                      const ac = item[`acM${execMonth}`] || {};
                      const mo = Number(ac.mo) || 0;
                      const mat = Number(ac.mat) || 0;
                      const eq = Number(ac.eq) || 0;
                      const sub = Number(ac.sub) || 0;
                      const ot = Number(ac.ot) || 0;
                      const totalAC = mo + mat + eq + sub + ot;

                      return (
                      <tr key={safeId} className={`hover:bg-[#fff9f5] transition-colors border-b border-slate-200 ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                        <td className="border border-slate-300 px-2 py-1 text-center font-medium text-slate-500 sticky left-0 bg-white">{safeId}</td>
                        <td className="border border-slate-300 px-2 py-1 truncate max-w-[200px]" style={{ paddingLeft: `${depth * 12}px` }}>{item.desc}</td>
                        
                        <td className="border border-slate-300 p-0"><input key={`mo-${safeId}-${execMonth}`} type="number" step="any" disabled={isLocked} defaultValue={mo === 0 ? '' : mo} onBlur={(e) => handleAcChange(safeId, execMonth, 'mo', e.target.value)} className="w-full h-full text-right px-2 py-1 outline-none bg-transparent focus:bg-[#fff4e5] focus:ring-1 focus:ring-[#e65100]" placeholder="" /></td>
                        <td className="border border-slate-300 p-0"><input key={`mat-${safeId}-${execMonth}`} type="number" step="any" disabled={isLocked} defaultValue={mat === 0 ? '' : mat} onBlur={(e) => handleAcChange(safeId, execMonth, 'mat', e.target.value)} className="w-full h-full text-right px-2 py-1 outline-none bg-transparent focus:bg-[#fff4e5] focus:ring-1 focus:ring-[#e65100]" placeholder="" /></td>
                        <td className="border border-slate-300 p-0"><input key={`eq-${safeId}-${execMonth}`} type="number" step="any" disabled={isLocked} defaultValue={eq === 0 ? '' : eq} onBlur={(e) => handleAcChange(safeId, execMonth, 'eq', e.target.value)} className="w-full h-full text-right px-2 py-1 outline-none bg-transparent focus:bg-[#fff4e5] focus:ring-1 focus:ring-[#e65100]" placeholder="" /></td>
                        <td className="border border-slate-300 p-0"><input key={`sub-${safeId}-${execMonth}`} type="number" step="any" disabled={isLocked} defaultValue={sub === 0 ? '' : sub} onBlur={(e) => handleAcChange(safeId, execMonth, 'sub', e.target.value)} className="w-full h-full text-right px-2 py-1 outline-none bg-transparent focus:bg-[#fff4e5] focus:ring-1 focus:ring-[#e65100]" placeholder="" /></td>
                        <td className="border border-slate-300 p-0"><input key={`ot-${safeId}-${execMonth}`} type="number" step="any" disabled={isLocked} defaultValue={ot === 0 ? '' : ot} onBlur={(e) => handleAcChange(safeId, execMonth, 'ot', e.target.value)} className="w-full h-full text-right px-2 py-1 outline-none bg-transparent focus:bg-[#fff4e5] focus:ring-1 focus:ring-[#e65100]" placeholder="" /></td>
                        
                        <td className={`border border-slate-300 px-2 py-1 text-right font-bold bg-slate-50 ${totalAC > 0 ? 'text-[#e65100]' : 'text-slate-400'}`}>
                          {totalAC > 0 ? `S/ ${formatCurrency(totalAC)}` : '-'}
                        </td>
                      </tr>
                    )})}
                  </tbody>
                </table>
              </div>
            </div>
          )}

{/* === PESTAÑA: DASHBOARD EVM === */}
          {activeTab === 'dashboard' && (
            <div className="flex-1 overflow-y-auto custom-scrollbar p-4 lg:p-6 bg-[#f4f7f6]">
              
              <div className="flex justify-between items-center mb-6 no-print">
                <div>
                   <h2 className="text-xl font-black text-slate-800 uppercase tracking-tight">Dashboard Ejecutivo EVM</h2>
                   <p className="text-xs text-slate-500 font-medium">Control general de obra, salud financiera y desviaciones físicas.</p>
                </div>
                <div className="flex space-x-2">
                  <button onClick={() => window.print()} className="flex items-center justify-center space-x-1.5 px-4 py-2 border border-slate-400 rounded bg-white text-xs font-bold text-slate-700 hover:bg-slate-50 transition-colors shadow-sm">
                    <Printer size={14} className="text-slate-600"/> <span>PDF</span>
                  </button>
                  <button onClick={() => handleExportExcel('table-dashboard', 'Dashboard_EVM')} className="flex items-center justify-center space-x-1.5 px-4 py-2 bg-emerald-600 rounded text-xs font-bold text-white hover:bg-emerald-700 transition-colors shadow-sm">
                    <FileDown size={14}/> <span>Excel</span>
                  </button>
                </div>
              </div>

              {/* CONTENEDOR MAESTRO DEL GRID */}
              <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 animate-in fade-in duration-200">
                
                {/* 1. CURVA S PRINCIPAL (Ancho Completo) */}
                <div className="bg-white p-5 rounded-lg shadow-sm border border-slate-200 flex flex-col lg:col-span-2">
                  <div className="mb-4 flex justify-between items-center border-b border-slate-100 pb-3">
                    <h3 className="text-sm font-bold text-slate-800 uppercase tracking-wider flex items-center">
                      <Activity className="mr-2 text-blue-600" size={18}/> Curva S: Evolución Acumulada
                    </h3>
                  </div>
                  <div className="h-[350px] w-full">
                     <ResponsiveContainer width="100%" height="100%">
                        <ComposedChart data={evmData.chartData} margin={{ top: 20, right: 20, bottom: 0, left: -15 }}>
                          <CartesianGrid strokeDasharray="3 3" vertical={true} stroke="#e2e8f0" />
                          <XAxis dataKey="mes" tick={{fontSize: 10, fill: '#475569'}} axisLine={{stroke: '#cbd5e1'}} tickLine={false} />
                          <YAxis tickFormatter={(val) => `${val.toFixed(0)}%`} tick={{fontSize: 10, fill: '#475569'}} domain={[0, 120]} axisLine={{stroke: '#cbd5e1'}} tickLine={false} />
                          <Tooltip formatter={(value, name) => [`${parseFloat(value).toFixed(2)}%`, name]} labelStyle={{color: '#1e293b', fontWeight: 'bold'}} contentStyle={{fontSize: '11px', borderRadius: '8px'}} />
                          <Legend verticalAlign="top" height={30} iconType="square" wrapperStyle={{fontSize: '11px', fontWeight: '600', color: '#334155'}} />
                          
                          <ReferenceLine x={getPeriodLabel(dashMonth)} stroke="#cbd5e1" strokeDasharray="5 5" label={{ position: 'top', value: 'Corte Actual', fill: '#64748b', fontSize: 10 }} />

                          <Line type="monotone" dataKey="pvPercent" name="Programado" stroke="#3b82f6" strokeWidth={3} dot={false} isAnimationActive={false} />
                          <Line type="linear" dataKey="evPercent" name="Avance Real" stroke="#f97316" strokeWidth={3} dot={{r: 5, fill: '#f97316', strokeWidth: 2, stroke: '#fff'}} activeDot={{r: 7}} isAnimationActive={false} />
                          <Line type="linear" dataKey="acPercent" name="Gastos Contable" stroke="#94a3b8" strokeWidth={2} dot={{r: 3, fill: '#94a3b8'}} isAnimationActive={false} />
                        </ComposedChart>
                     </ResponsiveContainer>
                  </div>
                </div>

                {/* 2. CUADRO RESUMEN Y BARRAS INTEGRADAS (Ancho Completo con sub-divisiones) */}
                <div className="lg:col-span-2 grid grid-cols-1 lg:grid-cols-3 gap-6">
                   
                   {/* CUADRO RESUMEN (Ocupa 1/3) */}
                   <div className="bg-white p-5 rounded-lg shadow-sm border border-slate-200 flex flex-col">
                      <h3 className="text-sm font-bold text-slate-800 uppercase tracking-wide mb-4">
                        Margen de Desviación
                      </h3>
                      <table className="text-[12px] text-left border-collapse border border-slate-300 w-full rounded overflow-hidden">
                        <thead>
                          <tr className="bg-slate-100 text-slate-700">
                            <th colSpan="2" className="p-2 border-b border-slate-300 text-center font-bold uppercase">
                              Resumen al Corte S{dashMonth}
                            </th>
                          </tr>
                        </thead>
                        <tbody>
                          <tr className="bg-blue-600 text-white">
                            <td className="p-2 border-b border-blue-500 font-bold">Avance Planificado</td>
                            <td className="p-2 border-b border-blue-500 text-right font-bold">{evmData.chartData[dashMonth]?.pvPercent?.toFixed(2) || '0.00'}%</td>
                          </tr>
                          <tr className="bg-orange-500 text-white">
                            <td className="p-2 border-b border-orange-400 font-bold">Avance Real</td>
                            <td className="p-2 border-b border-orange-400 text-right font-bold">{evmData.chartData[dashMonth]?.evPercent?.toFixed(2) || '0.00'}%</td>
                          </tr>
                          <tr className="bg-slate-50 text-slate-800">
                            <td className="p-2 font-bold">Variación Física</td>
                            <td className={`p-2 text-right font-bold ${((evmData.chartData[dashMonth]?.evPercent || 0) - (evmData.chartData[dashMonth]?.pvPercent || 0)) >= 0 ? 'text-green-600' : 'text-red-600'}`}>
                              {((evmData.chartData[dashMonth]?.evPercent || 0) - (evmData.chartData[dashMonth]?.pvPercent || 0)).toFixed(2)}%
                            </td>
                          </tr>
                        </tbody>
                      </table>
                   </div>

                   {/* BARRAS AC/EV/PV (Ocupa 2/3) */}
                   <div className="bg-white p-5 rounded-lg shadow-sm border border-slate-200 flex flex-col lg:col-span-2">
                      <h3 className="text-sm font-bold text-slate-800 uppercase tracking-wide mb-4">
                        📊 Comparativa Mensual: AC vs EV vs PV
                      </h3>
                      <div className="h-[250px] w-full">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={evmData.chartData.filter(d => d.mes !== 'Inicio')} margin={{ top: 10, right: 10, bottom: 0, left: -10 }} barGap={0} barCategoryGap="20%">
                            <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                            <XAxis dataKey="mes" tick={{fontSize: 10, fill: '#475569'}} axisLine={{stroke: '#cbd5e1'}} tickLine={false} />
                            
                            {/* Eje Y y Tooltip ahora en formato de Dinero */}
                            <YAxis tickFormatter={(val) => `S/${(val/1000).toFixed(0)}k`} tick={{fontSize: 10, fill: '#475569'}} axisLine={false} tickLine={false} />
                            <Tooltip contentStyle={{ borderRadius: '8px', fontSize: '12px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} formatter={(value, name) => [`S/ ${formatCurrency(value)}`, name]} />
                            <Legend verticalAlign="top" height={30} iconType="square" wrapperStyle={{fontSize: '11px', fontWeight: '600', color: '#334155'}} />
                            
                            {/* Ahora leemos los datos exactos del mes (mesAC, mesEV, mesPV) */}
                            <Bar dataKey="mesAC" name="Gastos Contable" fill="#94a3b8" radius={[2, 2, 0, 0]} maxBarSize={30} />
                            <Bar dataKey="mesEV" name="Avance Real" fill="#f97316" radius={[2, 2, 0, 0]} maxBarSize={30} />
                            <Bar dataKey="mesPV" name="Programado" fill="#3b82f6" radius={[2, 2, 0, 0]} maxBarSize={30} />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                   </div>
                </div>

                {/* 3. SUSPENSIONES (Si existen) */}
                {pausedItemsList.length > 0 && (
                  <div className="bg-[#fce8e6] p-5 rounded-lg border border-red-200 flex flex-col lg:col-span-2 shadow-sm">
                    <h3 className="text-sm font-bold text-[#c5221f] uppercase tracking-wider flex items-center mb-3">
                      <AlertTriangle className="mr-2" size={16}/> Registro de Partidas en Pausa / Suspensión
                    </h3>
                    <div className="overflow-x-auto custom-scrollbar bg-white rounded border border-red-100">
                      <table className="w-full text-left border-collapse text-[10px]">
                        <thead className="bg-red-50 text-[#c5221f] font-bold uppercase">
                          <tr>
                            <th className="p-2 border-b border-red-100 text-center w-16">WBS</th>
                            <th className="p-2 border-b border-red-100">Partida Afectada</th>
                            <th className="p-2 border-b border-red-100">Motivo</th>
                            <th className="p-2 border-b border-red-100 text-center">Desde</th>
                            <th className="p-2 border-b border-red-100 text-center">Hasta</th>
                            <th className="p-2 border-b border-red-100 text-right">Und. Afectadas</th>
                            <th className="p-2 border-b border-red-100 text-right">Impacto (S/)</th>
                          </tr>
                        </thead>
                        <tbody className="text-[11px] text-slate-800">
                          {pausedItemsList.map(item => (
                            <tr key={item.id} className="hover:bg-red-50/50">
                              <td className="p-2 border-b border-slate-100 text-center font-bold text-slate-600">{item.id}</td>
                              <td className="p-2 border-b border-slate-100 font-bold">{item.desc}</td>
                              <td className="p-2 border-b border-slate-100 text-[#c5221f]">{item.pauseDetails.reason}</td>
                              <td className="p-2 border-b border-slate-100 text-center text-slate-600">{new Date(item.pauseDetails.start + 'T00:00:00').toLocaleDateString('es-PE')}</td>
                              <td className="p-2 border-b border-slate-100 text-center text-slate-600">{new Date(item.pauseDetails.end + 'T00:00:00').toLocaleDateString('es-PE')}</td>
                              <td className="p-2 border-b border-slate-100 text-right font-bold text-slate-700">{item.pauseDetails.qty} {item.unit}</td>
                              <td className="p-2 border-b border-slate-100 text-right font-black text-[#c5221f]">S/ {formatCurrency(item.pauseDetails.cost)}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}

                {/* 4. PLANIFICADO VS EJECUTADO FISICO (Dinero) */}
                <div className="bg-white p-5 rounded-lg shadow-sm border border-slate-200 flex flex-col">
                  <div className="mb-4 flex justify-between items-center border-b border-slate-100 pb-3">
                    <h3 className="text-sm font-bold text-slate-800 uppercase tracking-wider flex items-center">
                      <BarChart2 className="mr-2 text-blue-600" size={16}/> Impacto Financiero: PV vs EV
                    </h3>
                  </div>
                  <div className="h-64 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={evmData.chartData.filter((d, i) => i !== 0)} margin={{ top: 5, right: 10, bottom: 0, left: -15 }}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                        <XAxis dataKey="mes" tick={{fontSize: 10, fill: '#475569'}} axisLine={{stroke: '#cbd5e1'}} tickLine={false} />
                        <YAxis tickFormatter={(val) => `S/${val/1000}k`} tick={{fontSize: 10, fill: '#475569'}} axisLine={false} tickLine={false} />
                        <Tooltip content={<CustomTooltipComparativa />} cursor={{fill: '#f1f5f9'}} />
                        <Legend verticalAlign="top" height={30} iconType="square" wrapperStyle={{fontSize: '10px', fontWeight: '600'}}/>
                        <Bar dataKey="PV" name="Planificado (PV)" fill="#5b9bd5" radius={[2, 2, 0, 0]} maxBarSize={30} />
                        <Bar dataKey="EV" name="Ejecutado (EV)" fill="#ed7d31" radius={[2, 2, 0, 0]} maxBarSize={30} />
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

                {/* 5. DESVIACIONES ACUMULADAS */}
                <div className="bg-white p-5 rounded-lg shadow-sm border border-slate-200 flex flex-col">
                  <div className="mb-4 flex justify-between items-center border-b border-slate-100 pb-3">
                    <h3 className="text-sm font-bold text-slate-800 uppercase tracking-wider flex items-center">
                      <TrendingUp className="mr-2 text-red-600" size={16}/> Desviaciones Acumuladas (SV y CV)
                    </h3>
                  </div>
                  <div className="h-64 w-full">
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={evmData.chartData.filter((d, i) => i !== 0)} margin={{ top: 5, right: 10, bottom: 0, left: -15 }}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                        <XAxis dataKey="mes" tick={{fontSize: 10, fill: '#475569'}} axisLine={{stroke: '#cbd5e1'}} tickLine={false} />
                        <YAxis tickFormatter={(val) => `S/${val/1000}k`} tick={{fontSize: 10, fill: '#475569'}} axisLine={false} tickLine={false} />
                        <Tooltip content={<CustomTooltipDesviacion />} cursor={{fill: '#f1f5f9'}} />
                        <ReferenceLine y={0} stroke="#94a3b8" />
                        <Bar dataKey="SV" name="Cronograma (Adelanto/Atraso)" radius={[2, 2, 0, 0]} maxBarSize={30}>
                          {evmData.chartData.map((entry, index) => (
                            <Cell key={`cell-sv-${index}`} fill={entry.SV >= 0 ? '#5b9bd5' : '#e65100'} />
                          ))}
                        </Bar>
                        <Bar dataKey="CV" name="Costo (Ahorro/Sobrecosto)" radius={[2, 2, 0, 0]} maxBarSize={30}>
                          {evmData.chartData.map((entry, index) => (
                            <Cell key={`cell-cv-${index}`} fill={entry.CV >= 0 ? '#137333' : '#d32f2f'} />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                </div>

              </div>
              
              <div className="h-12"></div> {/* Espaciador */}
            </div>
          )}
          {/* === PESTAÑA: CURVA S PROFESIONAL === */}
          {activeTab === 'curve' && (
            <div className="bg-white border border-slate-300 rounded-sm overflow-hidden flex flex-col flex-1 animate-in fade-in duration-200">
              <div className="p-3 border-b border-slate-300 bg-slate-50 flex flex-col sm:flex-row sm:justify-between sm:items-center gap-2 shrink-0">
                <div className="flex items-center space-x-1.5">
                  <Activity size={14} className="text-[#005a9e]"/>
                  <h2 className="text-xs font-bold text-slate-800 uppercase tracking-wide">Curva S: Control Físico Financiero</h2>
                </div>
                <div className="flex items-center space-x-2 no-print">
                   <button onClick={() => window.print()} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-slate-400 rounded-sm text-xs font-bold text-slate-700 hover:bg-slate-200 transition-colors bg-white shadow-sm">
                     <Printer size={14} className="text-slate-600"/> <span>PDF</span>
                   </button>
                   <button onClick={() => handleExportExcel('table-curve-detail', 'Curva_S_EVM')} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-green-600 rounded-sm text-xs font-bold text-green-700 hover:bg-green-50 transition-colors bg-white shadow-sm">
                     <FileDown size={14}/> <span>Excel</span>
                   </button>
                </div>
              </div>
              
              <div className="p-4 flex-1 flex flex-col min-h-[500px] overflow-y-auto custom-scrollbar bg-white">
                {/* --- GRÁFICO 1: CURVA S PRINCIPAL (AHORA MÁS GRANDE Y PROTAGONISTA) --- */}
<div className="flex flex-col w-full shrink-0 border border-slate-300 rounded-lg p-4 shadow-sm bg-white mb-6">
  <h3 className="text-sm font-bold text-slate-800 uppercase tracking-wide mb-4 text-center">
    📈 Evolución del Proyecto (Curva S)
  </h3>
  <div className="h-[450px] w-full">
    <ResponsiveContainer width="100%" height="100%">
      <ComposedChart data={evmData.chartData} margin={{ top: 20, right: 30, bottom: 0, left: -10 }}>
        <CartesianGrid strokeDasharray="3 3" vertical={true} stroke="#e2e8f0" />
        <XAxis dataKey="mes" tick={{fontSize: 10, fill: '#475569'}} axisLine={{stroke: '#cbd5e1'}} tickLine={false}/>
        <YAxis tickFormatter={(val) => `${val.toFixed(0)}%`} tick={{fontSize: 10, fill: '#475569'}} domain={[0, 120]} axisLine={false} tickLine={false}/>
        <Tooltip 
          contentStyle={{ borderRadius: '8px', fontSize: '12px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} 
          formatter={(value, name) => [`${parseFloat(value).toFixed(2)}%`, name]}
        />
        <Legend verticalAlign="top" height={30} iconType="square" wrapperStyle={{fontSize: '11px', fontWeight: 'bold'}} />
        
        <ReferenceLine x={getPeriodLabel(dashMonth)} stroke="#94a3b8" strokeDasharray="3 3" label={{ position: 'top', value: 'Corte Actual', fill: '#64748b', fontSize: 10 }} />

        <Line type="monotone" dataKey="pvPercent" name="Programado" stroke="#3b82f6" strokeWidth={4} dot={false} isAnimationActive={false} />
        <Line type="linear" dataKey="evPercent" name="Avance Real" stroke="#ed7d31" strokeWidth={3} dot={{r: 4, fill: '#ed7d31', strokeWidth: 2, stroke: '#fff'}} activeDot={{r: 6}} isAnimationActive={false} />
        <Line type="linear" dataKey="acPercent" name="Gastos Contable" stroke="#a5a5a5" strokeWidth={2.5} dot={{r: 3, fill: '#a5a5a5'}} isAnimationActive={false} />
      </ComposedChart>
    </ResponsiveContainer>
  </div>
</div>

{/* --- SECCIÓN INFERIOR: PANELES SECUNDARIOS AGRUPADOS --- */}
<div className="grid grid-cols-1 lg:grid-cols-3 gap-6 w-full shrink-0 mb-6">
  
  {/* BLOQUE IZQUIERDO: Cuadro Resumen + Torta Top 5 (Ocupa 1/3) */}
  <div className="flex flex-col gap-6 lg:col-span-1">
    
    {/* CUADRO RESUMEN COMPACTO */}
    <div className="border border-slate-400 rounded shadow-sm overflow-hidden">
      <table className="text-[12px] text-left border-collapse w-full font-bold">
        <thead>
          <tr className="bg-[#e2e8f0] text-slate-800">
            <th colSpan="2" className="p-2 border-b border-slate-400 text-center">Cuadro resumen</th>
          </tr>
        </thead>
        <tbody>
          <tr className="bg-[#3b82f6] text-white">
            <td className="p-2 border-b border-slate-400">Avance Planificado</td>
            <td className="p-2 border-b border-slate-400 text-right">{evmData.chartData[dashMonth]?.pvPercent?.toFixed(2) || '0.00'}%</td>
          </tr>
          <tr className="bg-[#f97316] text-white">
            <td className="p-2 border-b border-slate-400">Avance Real</td>
            <td className="p-2 border-b border-slate-400 text-right">{evmData.chartData[dashMonth]?.evPercent?.toFixed(2) || '0.00'}%</td>
          </tr>
          <tr className="bg-[#e2e8f0] text-slate-800">
            <td className="p-2">Variación</td>
            <td className="p-2 text-right">
              {Math.abs((evmData.chartData[dashMonth]?.pvPercent || 0) - (evmData.chartData[dashMonth]?.evPercent || 0)).toFixed(2)}%
            </td>
          </tr>
        </tbody>
      </table>
    </div>

    {/* GRÁFICO 3: TORTA CLÁSICA CON COLORES VIVOS Y LEYENDA INFERIOR */}
    <div className="border border-slate-200 rounded-lg shadow-[0_2px_10px_rgba(0,0,0,0.05)] p-4 flex flex-col min-h-[380px] bg-white">
      <div className="border-b border-slate-100 pb-2 mb-2 flex justify-center items-center">
        <h3 className="text-[11px] font-black text-slate-800 uppercase tracking-wider">
          Distribución de Avance por Partidas
        </h3>
      </div>
      
      <div className="flex-1 w-full mt-2">
        <ResponsiveContainer width="100%" height="100%">
          {/* Aumentamos los márgenes para que los números respiren */}
          <GraficoTorta margin={{ top: 20, right: 30, bottom: 20, left: 30 }}>
            <Pie
              data={(() => {
                const rawData = items.map(item => {
                  let ev = 0;
                  for(let m = 1; m <= dashMonth; m++) { ev += (item[`execM${m}`] || 0) * (item.price || 0); }
                  return { name: item.desc || 'Partida', value: ev };
                }).filter(d => d.value > 0).sort((a, b) => b.value - a.value);
                
                let finalData = [];
                if (rawData.length > 6) {
                   finalData = rawData.slice(0, 5); 
                   const otrosData = rawData.slice(5); 
                   const otrosValue = otrosData.reduce((acc, curr) => acc + curr.value, 0);
                   finalData.push({
                      name: `Otras (${otrosData.length} partidas)`,
                      value: otrosValue,
                      isOtros: true 
                   });
                } else {
                   finalData = rawData;
                }
                
                return finalData.map(d => ({
                  name: d.name,
                  value: d.value,
                  isOtros: d.isOtros
                }));
              })()}
              // Centramos la torta al medio
              cx="50%" 
              // La subimos un poquito para darle espacio a la leyenda abajo
              cy="45%" 
              // Achicamos el radio para que los números no se salgan de la caja
              outerRadius={75} 
              dataKey="value"
              // Líneas guía más cortas
              labelLine={{ stroke: '#64748b', strokeWidth: 1, length1: 10, length2: 10 }}
              label={(props) => {
                const { cx, cy, midAngle, outerRadius, percent } = props;
                const RADIAN = Math.PI / 180;
                // Separamos el número de la torta
                const radius = outerRadius + 18; 
                const x = cx + radius * Math.cos(-midAngle * RADIAN);
                const y = cy + radius * Math.sin(-midAngle * RADIAN);
                return (
                  <text 
                    x={x} 
                    y={y} 
                    fill="#1e293b" // Texto casi negro para mayor contraste
                    textAnchor={x > cx ? 'start' : 'end'} 
                    dominantBaseline="central" 
                    fontSize="11" 
                    fontWeight="800"
                  >
                    {`${(percent * 100).toFixed(2)}%`}
                  </text>
                );
              }}
            >
              {
                // NUEVA PALETA: Colores Vivos, Dinámicos y Contrastantes
                [
                  '#ef4444', // Rojo brillante
                  '#3b82f6', // Azul vivo
                  '#10b981', // Verde esmeralda
                  '#f59e0b', // Amarillo ámbar
                  '#8b5cf6', // Violeta brillante
                  '#06b6d4', // Cyan
                  '#ec4899', // Rosa fuerte
                  '#f97316'  // Naranja
                ].map((color, index, array) => (
                  <Cell key={`cell-${index}`} fill={index === array.length || index === 5 ? '#94a3b8' : array[index % array.length]} />
                ))
              }
            </Pie>
            <Tooltip 
              formatter={(value) => `S/ ${value.toLocaleString('es-PE', { minimumFractionDigits: 2 })}`} 
              contentStyle={{ borderRadius: '6px', fontSize: '11px', border: '1px solid #e2e8f0', boxShadow: '0 4px 10px rgba(0,0,0,0.08)', fontWeight: 'bold', color: '#334155' }} 
            />
            <Legend 
              // Movemos la leyenda a la parte inferior horizontal
              layout="horizontal" 
              verticalAlign="bottom" 
              align="center"
              iconType="square"
              wrapperStyle={{ fontSize: '10px', color: '#334155', paddingTop: '15px' }} 
            />
          </GraficoTorta>
        </ResponsiveContainer>
      </div>
    </div>
  </div>

  {/* BLOQUE DERECHO: Barras Comparativas (Ocupa 2/3) */}
  <div className="border border-slate-300 rounded-lg shadow-sm p-4 flex flex-col lg:col-span-2 bg-white">
    <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wide mb-4 text-center">
      📊 Comparativa Mensual: AC vs EV vs PV
    </h3>
    <div className="flex-1 w-full min-h-[300px]">
      <ResponsiveContainer width="100%" height="100%">
        <BarChart data={evmData.chartData.filter(d => d.mes !== 'Inicio')} margin={{ top: 10, right: 10, bottom: 0, left: -10 }} barGap={0} barCategoryGap="25%">
          <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
          <XAxis dataKey="mes" tick={{fontSize: 10, fill: '#475569'}} axisLine={{stroke: '#cbd5e1'}} tickLine={false} />
          
          <YAxis tickFormatter={(val) => `S/${(val/1000).toFixed(0)}k`} tick={{fontSize: 10, fill: '#475569'}} axisLine={false} tickLine={false} />
          <Tooltip contentStyle={{ borderRadius: '8px', fontSize: '12px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)' }} formatter={(value, name) => [`S/ ${formatCurrency(value)}`, name]} />
          <Legend verticalAlign="top" height={30} iconType="square" wrapperStyle={{fontSize: '11px', fontWeight: '600', color: '#334155'}} />
          
          <Bar dataKey="mesAC" name="Gastos Contable" fill="#94a3b8" radius={[2, 2, 0, 0]} maxBarSize={35} />
          <Bar dataKey="mesEV" name="Avance Real" fill="#f97316" radius={[2, 2, 0, 0]} maxBarSize={35} />
          <Bar dataKey="mesPV" name="Programado" fill="#3b82f6" radius={[2, 2, 0, 0]} maxBarSize={35} />
        </BarChart>
      </ResponsiveContainer>
    </div>
  </div>


                  <div className="w-full mt-2 overflow-x-auto shrink-0 mb-4">
                    <table className="w-full text-[9px] text-center border-collapse border border-slate-300">
                       <tbody>
                          <tr className="bg-[#f0f0f0]">
                             <td className="border border-slate-300 font-bold p-1 w-32 text-slate-700">PERIODOS</td>
                             {evmData.chartData.map(d => <td key={d.mes} className="border border-slate-300 p-1 font-bold text-slate-700">{d.mes}</td>)}
                          </tr>
                          <tr className="bg-white">
                             <td className="border border-slate-300 text-left p-1 flex items-center font-bold text-slate-700"><div className="w-2 h-2 bg-[#5b9bd5] mr-1.5"></div> Programado</td>
                             {evmData.chartData.map(d => <td key={d.mes} className="border border-slate-300 p-1 text-slate-600">{d.pvPercent.toFixed(2)}%</td>)}
                          </tr>
                          <tr className="bg-white">
                             <td className="border border-slate-300 text-left p-1 flex items-center font-bold text-slate-700"><div className="w-2 h-2 bg-[#ed7d31] mr-1.5"></div> Avance Real</td>
                             {evmData.chartData.map(d => <td key={d.mes} className="border border-slate-300 p-1 text-slate-600">{d.evPercent !== null ? d.evPercent.toFixed(2) : '-'}%</td>)}
                          </tr>
                          <tr className="bg-white">
                             <td className="border border-slate-300 text-left p-1 flex items-center font-bold text-slate-700"><div className="w-2 h-2 bg-[#a5a5a5] mr-1.5"></div> Gastos Contable</td>
                             {evmData.chartData.map(d => <td key={d.mes} className="border border-slate-300 p-1 text-slate-600">{d.acPercent !== null ? d.acPercent.toFixed(2) : '-'}%</td>)}
                          </tr>
                       </tbody>
                    </table>
                  </div>
                </div>

                <div className="mt-4 overflow-x-auto shrink-0 border border-slate-300 rounded-sm">
                   <table id="table-curve-detail" className="w-full text-left border-collapse text-[10px]">
                      <thead className="bg-[#f0f0f0] text-slate-700 font-bold uppercase tracking-wider">
                         <tr>
                           <th className="border border-slate-300 px-2 py-1.5 text-center">Periodo</th>
                           <th className="border border-slate-300 px-2 py-1.5 text-right">Planificado (PV)</th>
                           <th className="border border-slate-300 px-2 py-1.5 text-right">Avance Real (EV)</th>
                           <th className="border border-slate-300 px-2 py-1.5 text-right">Gasto Contable (AC)</th>
                           <th className="border border-slate-300 px-2 py-1.5 text-right bg-[#e1e5eb]">Margen / Desviación (CV)</th>
                           <th className="border border-slate-300 px-2 py-1.5 text-center">SPI</th>
                           <th className="border border-slate-300 px-2 py-1.5 text-center">CPI</th>
                         </tr>
                      </thead>
                      <tbody className="text-slate-800 bg-white">
                         {evmData.chartData.filter((d, i) => i !== 0).map((d, i) => {
                           const isFuture = i + 1 > dashMonth;
                           const dSPI = d.PV > 0 ? (d.EV / d.PV) : 1;
                           const dCPI = d.AC > 0 ? (d.EV / d.AC) : 1;
                           return (
                           <tr key={i} className={`hover:bg-[#f2f8fc] transition-colors ${i + 1 === dashMonth ? 'bg-blue-50/40' : ''}`}>
                             <td className="border border-slate-300 px-2 py-1.5 text-center font-bold flex items-center justify-center">
                                {i + 1 === dashMonth && <div className="w-1.5 h-1.5 bg-[#005a9e] mr-1.5"></div>}
                                {d.mes}
                             </td>
                             <td className="border border-slate-300 px-2 py-1.5 text-right font-medium">S/ {formatCurrency(d.PV)}</td>
                             <td className="border border-slate-300 px-2 py-1.5 text-right text-[#005a9e] font-bold">{isFuture ? '-' : `S/ ${formatCurrency(d.EV)}`}</td>
                             <td className="border border-slate-300 px-2 py-1.5 text-right text-[#e65100] font-bold">{isFuture ? '-' : `S/ ${formatCurrency(d.AC)}`}</td>
                             <td className="border border-slate-300 px-2 py-1.5 text-right bg-slate-50 font-bold">
                                {!isFuture ? (
                                   <span className={d.CV >= 0 ? 'text-[#137333]' : 'text-[#d32f2f]'}>
                                      {d.CV >= 0 ? `+ S/ ${formatCurrency(d.CV)}` : `- S/ ${formatCurrency(Math.abs(d.CV))}`}
                                   </span>
                                ) : <span className="text-slate-400">-</span>}
                             </td>
                             <td className="border border-slate-300 px-2 py-1.5 text-center font-bold">
                                {!isFuture ? (
                                   <span className={dSPI >= 1 ? 'text-[#137333]' : 'text-[#d32f2f]'}>{dSPI.toFixed(2)}</span>
                                ) : <span className="text-slate-400">-</span>}
                             </td>
                             <td className="border border-slate-300 px-2 py-1.5 text-center font-bold">
                                {!isFuture ? (
                                   <span className={dCPI >= 1 ? 'text-[#137333]' : 'text-[#d32f2f]'}>{dCPI.toFixed(2)}</span>
                                ) : <span className="text-slate-400">-</span>}
                             </td>
                           </tr>
                         )})}
                      </tbody>
                   </table>
                </div>
              </div>
            </div>
          )}

          {/* === PESTAÑA: CONTROL TOTAL (MS PROJECT / P6) === */}
          {activeTab === 'msproject' && (
            <div className="bg-white border border-slate-300 rounded-sm overflow-hidden flex flex-col flex-1 animate-in fade-in duration-200">
              <div className="p-3 border-b border-slate-300 bg-slate-50 flex flex-col sm:flex-row sm:justify-between sm:items-center gap-2 shrink-0">
                <div className="flex items-center space-x-1.5">
                  <Calendar size={14} className="text-[#005a9e]"/>
                  <h2 className="text-xs font-bold text-slate-800 uppercase tracking-wide">Control Total del Proyecto (Seguimiento EVM)</h2>
                </div>
                <div className="flex items-center space-x-2 no-print">
                  <span className="text-[10px] font-semibold text-slate-600">Corte al Periodo:</span>
                  <span className="px-2 py-0.5 bg-[#e8f0fe] text-[#005a9e] border border-blue-200 font-bold rounded-sm text-[10px]">{getPeriodLabel(dashMonth)}</span>
                  <div className="w-px h-4 bg-slate-300 mx-2"></div>
                  <button onClick={() => window.print()} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-slate-400 rounded-sm text-xs font-bold text-slate-700 hover:bg-slate-200 transition-colors bg-white shadow-sm">
                     <Printer size={14} className="text-slate-600"/> <span>PDF</span>
                  </button>
                  <button onClick={() => handleExportExcel('table-msproject', 'Control_Total_P6')} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-green-600 rounded-sm text-xs font-bold text-green-700 hover:bg-green-50 transition-colors bg-white shadow-sm">
                     <FileDown size={14}/> <span>Excel</span>
                  </button>
                </div>
              </div>
              {/* --- NUEVO: ALERTA LEGAL OSCE (REGLA DEL 80%) --- */}
              {evmData.PV > 0 && evmData.EV < (0.8 * evmData.PV) && (
                 <div className="bg-[#fce8e6] border-l-4 border-[#c5221f] p-3 mx-3 mt-3 flex items-start space-x-3 rounded-r-sm shadow-sm animate-in fade-in">
                    <ShieldAlert className="text-[#c5221f] shrink-0 mt-0.5" size={18}/>
                    <div>
                       <h4 className="text-[#c5221f] font-black text-[11px] uppercase tracking-wider">¡Alerta Legal OSCE: Atraso Crítico Detectado!</h4>
                       <p className="text-[#c5221f] text-[10px] mt-0.5 font-medium">El Avance Real Acumulado (S/ {formatCurrency(evmData.EV)}) es menor al 80% del Avance Programado Acumulado (S/ {formatCurrency(evmData.PV)}). Según la Ley de Contrataciones del Estado, la obra se encuentra atrasada y requiere la presentación obligatoria de un <strong>Calendario Acelerado de Avance de Obra (CAV)</strong>.</p>
                       <div className="mt-1.5 flex items-center space-x-2">
                          <span className="bg-[#c5221f] text-white px-2 py-0.5 rounded-sm text-[9px] font-bold">Avance Actual: {((evmData.EV / evmData.PV) * 100).toFixed(1)}%</span>
                          <span className="text-[#c5221f] text-[9px] font-bold">Mínimo Legal (80%): S/ {formatCurrency(0.8 * evmData.PV)}</span>
                       </div>
                    </div>
                 </div>
              )}
              <div className="overflow-x-auto flex-1 bg-white custom-scrollbar">
                <table id="table-msproject" className="w-full text-left border-collapse text-[10px] min-w-[1400px]">
                  <thead className="sticky top-0 bg-[#f0f0f0] shadow-sm z-10">
                    <tr className="font-bold text-slate-700 uppercase tracking-wider">
                      <th className="border border-slate-300 p-2 text-center w-16 bg-[#e1e5eb]">WBS</th>
                      <th className="border border-slate-300 p-2 min-w-[200px] bg-[#e1e5eb]">Descripción de Partida</th>
                      <th className="border border-slate-300 p-2 text-center w-16">Inicio</th>
                      <th className="border border-slate-300 p-2 text-center w-16">Fin</th>
                      <th className="border border-slate-300 p-2 text-center w-20">Estado</th>
                      <th className="border border-slate-300 p-1.5 text-right w-20 leading-tight">
  <div className="font-bold">PPTO (BAC)</div>
  <div className="text-[8px] text-slate-500 font-normal normal-case">Presupuesto meta</div>
</th>
<th className="border border-slate-300 p-1.5 text-right w-20 leading-tight">
  <div className="font-bold">PLAN (PV)</div>
  <div className="text-[8px] text-slate-500 font-normal normal-case">Avance programado</div>
</th>
<th className="border border-slate-300 p-1.5 text-right w-20 leading-tight">
  <div className="font-bold">REAL (EV)</div>
  <div className="text-[8px] text-slate-500 font-normal normal-case">Avance valorizado</div>
</th>
<th className="border border-slate-300 p-1.5 text-right w-20 leading-tight">
  <div className="font-bold">GASTO (AC)</div>
  <div className="text-[8px] text-slate-500 font-normal normal-case">Costo invertido</div>
</th>
<th className="border border-slate-300 p-1.5 text-center w-16 bg-[#e8f0fe] text-[#005a9e] leading-tight">
  <div className="font-bold">% FÍSICO</div>
  <div className="text-[8px] font-normal normal-case opacity-80">Avance en obra</div>
</th>
<th className="border border-slate-300 p-1.5 text-right w-24 bg-green-50 text-green-700 leading-tight">
  <div className="font-bold">VAR. COSTO (CV)</div>
  <div className="text-[8px] font-normal normal-case opacity-80">Ahorro o pérdida actual</div>
</th>
<th className="border border-slate-300 p-1.5 text-right w-24 bg-orange-50 text-orange-700 leading-tight">
  <div className="font-bold">VAR. CRONO (SV)</div>
  <div className="text-[8px] font-normal normal-case opacity-80">Adelanto o atraso actual</div>
</th>
<th className="border border-slate-300 p-1.5 text-right w-24 bg-purple-50 text-purple-700 leading-tight">
  <div className="font-bold">PROYECCIÓN (EAC)</div>
  <div className="text-[8px] font-normal normal-case opacity-80">Costo final estimado</div>
</th>
<th className="border border-slate-300 p-1.5 text-right w-24 bg-blue-50 text-blue-700 leading-tight">
  <div className="font-bold">SALDO (VAC)</div>
  <div className="text-[8px] font-normal normal-case opacity-80">Utilidad neta al cierre</div>
</th>
<th className="border border-slate-300 p-1.5 text-center w-14 leading-tight">
  <div className="font-bold">SPI</div>
  <div className="text-[8px] text-slate-500 font-normal normal-case">Eficiencia de tiempo</div>
</th>
<th className="border border-slate-300 p-1.5 text-center w-14 leading-tight">
  <div className="font-bold">CPI</div>
  <div className="text-[8px] text-slate-500 font-normal normal-case">Eficiencia de costo</div>
</th>
                    </tr>
                  </thead>
                  <tbody className="text-[10px] text-slate-800">
                    {items.length === 0 && (
                       <tr><td colSpan="14" className="text-center p-8 text-slate-500">No hay partidas registradas en el proyecto.</td></tr>
                    )}
                    {items.map(item => {
                      let itemBAC = 0, itemPV = 0, itemEV = 0, itemAC = 0;
                      
                      if (item.type === 'wbs') {
                          itemBAC = getWBSPartial(item.id, 'total');
                          const children = items.filter(i => i.type === 'item' && i.id.startsWith(item.id + '.') && i.isIncluded !== false);
                          itemEV = children.reduce((acc, i) => {
                              let sum = 0; for(let m=1; m<=dashMonth; m++) sum += (i[`execM${m}`] || 0) * i.price; return acc + sum;
                          }, 0);
                          itemPV = children.reduce((acc, i) => {
                              let sum = 0; for(let m=1; m<=dashMonth; m++) sum += (i[`planM${m}`] || 0) * i.price; return acc + sum;
                          }, 0);
                          itemAC = children.reduce((acc, i) => {
                              let sum = 0; 
                              for(let m=1; m<=dashMonth; m++) {
                                const ac = i[`acM${m}`] || {...baseAC};
                                sum += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
                              }
                              return acc + sum;
                          }, 0);
                      } else {
                          itemBAC = item.qty * item.price;
                          for(let m=1; m<=dashMonth; m++) {
                              itemPV += (item[`planM${m}`] || 0) * item.price;
                              itemEV += (item[`execM${m}`] || 0) * item.price;
                              const ac = item[`acM${m}`] || {...baseAC};
                              itemAC += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
                          }
                      }

                      const itemCV = itemEV - itemAC;
                      const itemSV = itemEV - itemPV;
                      const itemSPI = itemPV > 0 ? itemEV / itemPV : 1;
                      const itemCPI = itemAC > 0 ? itemEV / itemAC : 1;
                      const itemPercent = itemBAC > 0 ? (itemEV / itemBAC) * 100 : 0;
                      const depth = item.id.split('.').length - 1;
                      const isTopLevel = depth === 0;
                      // --- NUEVO: CÁLCULOS PROYECTIVOS (EVM) ---
const eac = item.cpi !== 0 ? (item.bac / item.cpi) : item.bac;
const vac = item.bac - eac;
                      return (
                      <tr key={item.id} className={`transition-colors ${item.type === 'wbs' ? (isTopLevel ? 'bg-[#3a4a5a] text-white font-bold' : 'bg-[#e9ecef] text-slate-900 font-bold') : 'hover:bg-[#f2f8fc] bg-white border-b border-slate-200'} ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                        <td className={`border p-1.5 text-center ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium text-slate-500'}`}>{item.id}</td>
                        <td className={`border p-1.5 ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50] uppercase' : 'border-slate-300 uppercase') : 'border-slate-300'}`} style={{ paddingLeft: `${Math.max(1, depth * 12)}px` }}>{item.desc}</td>
                        <td className={`border p-1.5 text-center ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 text-slate-600'}`}>{item.type === 'wbs' ? '' : item.startDate}</td>
                        <td className={`border p-1.5 text-center ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 text-slate-600'}`}>{item.type === 'wbs' ? '' : item.endDate}</td>
                        <td className={`border p-1.5 text-center ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300'}`}>
                          {item.type === 'item' && (
                             <span className={`px-1.5 py-0.5 rounded-sm text-[8px] font-bold uppercase tracking-wider ${
                                item.status === 'En Ejecución' ? 'bg-[#e8f0fe] text-[#005a9e]' :
                                item.status === 'Completado' ? 'bg-[#e6f4ea] text-[#137333]' :
                                item.status === 'En Pausa' ? 'bg-[#fce8e6] text-[#c5221f]' :
                                'bg-slate-100 text-slate-500 border border-slate-200'
                             }`}>
                                {item.status || 'Pendiente'}
                             </span>
                          )}
                        </td>
                        <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium'}`}>S/ {formatCurrency(itemBAC)}</td>
                        <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium text-slate-600'}`}>S/ {formatCurrency(itemPV)}</td>
                        <td className={`border p-1.5 text-right font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50] text-blue-200' : 'border-slate-300 text-[#005a9e]') : 'border-slate-300 text-[#005a9e]'}`}>S/ {formatCurrency(itemEV)}</td>
                        <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium text-[#e65100]'}`}>S/ {formatCurrency(itemAC)}</td>
                        
                        <td className={`border p-1.5 text-center font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-[#f4f8ff]'}`}>{itemPercent.toFixed(1)}%</td>
                        
                        <td className={`border p-1.5 text-right font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-slate-50'}`}>
                           <span className={itemCV >= 0 ? (isTopLevel ? 'text-green-300' : 'text-[#137333]') : (isTopLevel ? 'text-red-300' : 'text-[#d32f2f]')}>
                              {itemCV >= 0 ? `+ S/ ${formatCurrency(itemCV)}` : `- S/ ${formatCurrency(Math.abs(itemCV))}`}
                           </span>
                        </td>
                        {/* 2. VAR. CRONO (SV) */}
                      <td className={`border p-1.5 text-right font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-slate-50'}`}>
                        <span className={itemSV >= 0 ? (isTopLevel ? 'text-blue-300' : 'text-[#005a9e]') : (isTopLevel ? 'text-orange-300' : 'text-[#e65100]')}>
                          {itemSV >= 0 ? `+ S/ ${formatCurrency(itemSV)}` : `- S/ ${formatCurrency(Math.abs(itemSV))}`}
                        </span>
                      </td>

                      {/* 3. EAC (PROYECCIÓN FINAL) */}
                      <td className={`border p-1.5 text-right font-bold text-purple-700 ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-purple-50'}`}>
                        {(() => {
                          if (itemBAC === 0) return '-';
                          const calcCPI = itemAC > 0 ? itemEV / itemAC : 1;
                          const calcEAC = calcCPI > 0 ? itemBAC / calcCPI : itemBAC;
                          return `S/ ${formatCurrency(calcEAC)}`;
                        })()}
                      </td>

                      {/* 4. VAC (SALDO / UTILIDAD) */}
                      <td className={`border p-1.5 text-right font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-blue-50'}`}>
                        {(() => {
                          if (itemBAC === 0) return '-';
                          const calcCPI = itemAC > 0 ? itemEV / itemAC : 1;
                          const calcEAC = calcCPI > 0 ? itemBAC / calcCPI : itemBAC;
                          const calcVAC = itemBAC - calcEAC;
                          return (
                            <span className={calcVAC >= 0 ? 'text-blue-600' : 'text-red-600'}>
                              {calcVAC >= 0 ? `+ S/ ${formatCurrency(calcVAC)}` : `- S/ ${formatCurrency(Math.abs(calcVAC))}`}
                            </span>
                          );
                        })()}
                      </td>

                      {/* 5. SPI (TIEMPO) */}
                      <td className={`border p-1.5 text-center font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-slate-50'}`}>
                        {(() => {
                          if (itemPV === 0 && itemEV === 0) return '-';
                          const calcSPI = itemPV > 0 ? itemEV / itemPV : (itemEV > 0 ? 1 : 0);
                          return <span className={calcSPI < 1 ? 'text-red-600' : 'text-green-700'}>{calcSPI.toFixed(2)}</span>;
                        })()}
                      </td>

                      {/* 6. CPI (COSTO) */}
                      <td className={`border p-1.5 text-center font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-slate-50'}`}>
                        {(() => {
                          if (itemAC === 0 && itemEV === 0) return '-';
                          const calcCPI = itemAC > 0 ? itemEV / itemAC : (itemEV > 0 ? 1 : 0);
                          return <span className={calcCPI < 1 ? 'text-red-600' : 'text-green-700'}>{calcCPI.toFixed(2)}</span>;
                        })()}
                      </td>
                      </tr>
                    )})}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* === PESTAÑA: ANÁLISIS INTELIGENTE DE PARTIDAS === */}
          {activeTab === 'analisis' && (
            <div className="bg-white border border-slate-300 rounded-sm overflow-hidden flex flex-col flex-1 animate-in fade-in duration-200">
              <div className="p-3 border-b border-slate-300 bg-slate-50 flex flex-col sm:flex-row sm:justify-between sm:items-center gap-3 shrink-0">
                <div>
                  <h2 className="text-xs font-bold text-slate-800 uppercase flex items-center"><Search className="mr-1.5 text-[#005a9e]" size={14}/> Análisis de Rendimientos y Partidas</h2>
                  <p className="text-[10px] text-slate-500 mt-0.5">Diagnóstico automático de avances físicos y desviaciones contables por partida.</p>
                </div>
                <div className="flex items-center space-x-2 no-print">
                   <div className="relative">
                      <Search className="absolute left-2 top-1/2 -translate-y-1/2 text-slate-400" size={12}/>
                      <input type="text" placeholder="Buscar código o partida..." value={searchAnalisis} onChange={(e) => setSearchAnalisis(e.target.value)} className="pl-6 pr-3 py-1 text-[10px] border border-slate-300 rounded-sm focus:outline-none focus:border-[#005a9e] focus:bg-[#e8f0fe] transition-colors w-64"/>
                      {searchAnalisis && <button onClick={() => setSearchAnalisis('')} className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"><X size={10}/></button>}
                   </div>
                   <div className="w-px h-4 bg-slate-300 mx-1"></div>
                   <button onClick={() => window.print()} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-slate-400 rounded-sm text-xs font-bold text-slate-700 hover:bg-slate-200 transition-colors bg-white shadow-sm">
                     <Printer size={14} className="text-slate-600"/> <span>PDF</span>
                   </button>
                   <button onClick={() => handleExportExcel('table-analisis', 'Analisis_Partidas')} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-green-600 rounded-sm text-xs font-bold text-green-700 hover:bg-green-50 transition-colors bg-white shadow-sm">
                     <FileDown size={14}/> <span>Excel</span>
                   </button>
                </div>
              </div>
              
              <div className="grid grid-cols-5 border-b border-slate-300 text-center shrink-0">
                 <div className="p-1 border-r border-slate-300 bg-slate-50">
                    <p className="text-[9px] font-bold text-slate-500 uppercase">En Tiempo y Costo</p>
                    <p className="text-sm font-black text-slate-700">{analisisKPIs.cNormal}</p>
                 </div>
                 <div className="p-2 border-r border-slate-300 bg-[#e8f0fe]">
                    <p className="text-[9px] font-bold text-[#005a9e] uppercase">Adelantadas / Ahorro</p>
                    <p className="text-lg font-black text-[#005a9e]">{analisisKPIs.cExcelentes}</p>
                 </div>
                 <div className="p-2 border-r border-slate-300 bg-[#fff4e5]">
                    <p className="text-[9px] font-bold text-[#e65100] uppercase">Con Atraso Físico</p>
                    <p className="text-lg font-black text-[#e65100]">{analisisKPIs.cAtraso}</p>
                 </div>
                 <div className="p-2 border-r border-slate-300 bg-[#fce8e6]">
                    <p className="text-[9px] font-bold text-[#c5221f] uppercase">Con Sobrecosto</p>
                    <p className="text-lg font-black text-[#c5221f]">{analisisKPIs.cSobrecosto}</p>
                 </div>
                 <div className="p-2 bg-slate-100">
                    <p className="text-[9px] font-bold text-slate-600 uppercase">Suspendidas</p>
                    <p className="text-lg font-black text-slate-700">{analisisKPIs.cPausas}</p>
                 </div>
              </div>

              <div className="overflow-x-auto flex-1 bg-white custom-scrollbar">
                <table id="table-analisis" className="w-full text-left border-collapse text-[10px] min-w-[1300px]">
                  <thead className="sticky top-0 bg-[#f0f0f0] shadow-sm z-10">
                    <tr className="font-bold text-slate-700 uppercase tracking-wider">
                      <th className="border border-slate-300 p-2 text-center w-16">WBS</th>
                      <th className="border border-slate-300 p-2 min-w-[200px]">Descripción de Partida</th>
                      <th className="border border-slate-300 p-2 text-center w-16">Inicio</th>
                      <th className="border border-slate-300 p-2 text-center w-16">Fin</th>
                      <th className="border border-slate-300 p-2 text-center w-12">Días</th>
                      <th className="border border-slate-300 p-2 text-center w-12">Und</th>
                      <th className="border border-slate-300 p-2 text-right w-16">Metrado</th>
                      <th className="border border-slate-300 p-2 text-right w-16">P.U.</th>
                      <th className="border border-slate-300 p-2 text-right w-20">Parcial</th>
                      <th className="border border-slate-300 p-2 text-right w-20 bg-[#f4f8ff] text-[#005a9e]">Dist. Plan (PV)</th>
                      <th className="border border-slate-300 p-2 text-right w-20 bg-[#fff9f5] text-[#e65100]">Gastos (AC)</th>
                      <th className="border border-slate-300 p-2 text-center w-16 bg-[#e6f4ea] text-[#137333]">Av. Físico</th>
                      <th className="border border-slate-300 p-2 text-right w-20">Dif. vs Prog.</th>
                      <th className="border border-slate-300 p-2 min-w-[220px]">Diagnóstico / Observación Automática</th>
                    </tr>
                  </thead>
                  <tbody className="text-[10px] text-slate-800">
                    {displayAnalisisItems.length === 0 ? (
                      <tr><td colSpan="14" className="text-center p-8 text-slate-500">No se encontraron partidas con ese filtro.</td></tr>
                    ) : (
                      displayAnalisisItems.map(item => {
                          let itemBAC = 0, itemPV = 0, itemEV = 0, itemAC = 0;
                          
                          if (item.type === 'wbs') {
                              itemBAC = getWBSPartial(item.id, 'total');
                              const children = items.filter(i => i.type === 'item' && i.id.startsWith(item.id + '.') && i.isIncluded !== false);
                              itemEV = children.reduce((acc, i) => {
                                  let sum = 0; for(let m=1; m<=dashMonth; m++) sum += (i[`execM${m}`] || 0) * i.price; return acc + sum;
                              }, 0);
                              itemPV = children.reduce((acc, i) => {
                                  let sum = 0; for(let m=1; m<=dashMonth; m++) sum += (i[`planM${m}`] || 0) * i.price; return acc + sum;
                              }, 0);
                              itemAC = children.reduce((acc, i) => {
                                  let sum = 0; 
                                  for(let m=1; m<=dashMonth; m++) {
                                    const ac = i[`acM${m}`] || {...baseAC};
                                    sum += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
                                  }
                                  return acc + sum;
                              }, 0);
                          } else {
                              itemBAC = item.qty * item.price;
                              for(let m=1; m<=dashMonth; m++) {
                                  itemPV += (item[`planM${m}`] || 0) * item.price;
                                  itemEV += (item[`execM${m}`] || 0) * item.price;
                                  const ac = item[`acM${m}`] || {...baseAC};
                                  itemAC += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
                              }
                          }

                          const itemCV = itemEV - itemAC;
                          const itemSV = itemEV - itemPV;
                          const itemPercent = itemBAC > 0 ? (itemEV / itemBAC) * 100 : 0;
                          const depth = item.id.split('.').length - 1;
                          const isTopLevel = depth === 0;

                          let durationDays = 0;
                          if (item.type === 'item') {
                             const startD = new Date(item.startDate || projectConfig.startDate);
                             const endD = new Date(item.endDate || projectConfig.endDate);
                             if (!isNaN(startD) && !isNaN(endD) && endD >= startD) {
                                durationDays = Math.floor((endD - startD) / (1000 * 60 * 60 * 24)) + 1;
                             }
                          }

                          let observacion = "";
                          let badgeColor = "";

                          if (item.type === 'item') {
                             if (item.status === 'En Pausa') {
                                observacion = "Trabajos suspendidos temporalmente. Revisar impacto en cronograma.";
                                badgeColor = "text-[#c5221f] bg-[#fce8e6] border-red-200";
                             } else if (itemPercent >= 100 || item.status === 'Completado') {
                                observacion = "Ejecución al 100% completada.";
                                badgeColor = "text-[#137333] bg-[#e6f4ea] border-green-200";
                             } else if (itemCV < -1 && itemSV < -1) {
                                observacion = "Crítico: Sobrecosto financiero y atraso físico. Urge plan de contingencia.";
                                badgeColor = "text-[#c5221f] bg-[#fce8e6] border-red-200";
                             } else if (itemCV < -1) {
                                observacion = "Sobrecosto detectado. Los gastos contables exceden el valor ganado.";
                                badgeColor = "text-[#c5221f] bg-[#fce8e6] border-red-200";
                             } else if (itemSV < -1) {
                                observacion = "Partida atrasada por bajo rendimiento. Se recomienda aumentar recursos.";
                                badgeColor = "text-[#e65100] bg-[#fff4e5] border-orange-200";
                             } else if (itemCV > 1 && itemSV > 1) {
                                observacion = "Excelente: Ejecución adelantada y generando márgenes de ahorro.";
                                badgeColor = "text-[#005a9e] bg-[#e8f0fe] border-blue-200";
                             } else if (itemPV === 0 && itemEV === 0 && itemAC === 0) {
                                observacion = "No iniciada (Según planificación).";
                                badgeColor = "text-slate-500 bg-slate-100 border-slate-200";
                             } else {
                                observacion = "Avance correcto. Ejecución y costos dentro de los parámetros esperados.";
                                badgeColor = "text-slate-700 bg-slate-50 border-slate-200";
                             }
                          }

                          return (
                             <tr key={item.id} className={`transition-colors ${item.type === 'wbs' ? (isTopLevel ? 'bg-[#3a4a5a] text-white font-bold' : 'bg-[#e9ecef] text-slate-900 font-bold') : 'hover:bg-[#f2f8fc] bg-white border-b border-slate-200'}`}>
                                <td className={`border p-1.5 text-center ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium text-slate-500'}`}>{item.id}</td>
                                <td className={`border p-1.5 ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50] uppercase' : 'border-slate-300 uppercase') : 'border-slate-300'}`} style={{ paddingLeft: `${Math.max(1, depth * 12)}px` }}>{item.desc}</td>
                                {item.type === 'wbs' ? (
                                   <React.Fragment>
                                      <td className={`border p-1.5 text-center ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                                      <td className={`border p-1.5 text-center ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                                      <td className={`border p-1.5 text-center ${isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300'}`}></td>
                                   </React.Fragment>
                                ) : (
                                   <React.Fragment>
                                      <td className="border border-slate-300 p-1.5 text-center text-slate-600">{item.startDate}</td>
                                      <td className="border border-slate-300 p-1.5 text-center text-slate-600">{item.endDate}</td>
                                      <td className="border border-slate-300 p-1.5 text-center font-medium text-slate-600">{durationDays} d</td>
                                   </React.Fragment>
                                )}
                                <td className={`border p-1.5 text-center uppercase ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 text-slate-600'}`}>{item.unit || ''}</td>
                                <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium'}`}>{item.type === 'wbs' ? formatNumber(getWBSPartial(item.id, 'qty')) : item.qty}</td>
                                <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium'}`}>{item.type === 'wbs' ? '' : formatNumber(item.price)}</td>
                                <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-bold text-slate-700'}`}>S/ {formatCurrency(itemBAC)}</td>
                                
                                <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-medium text-[#005a9e] bg-[#f4f8ff]'}`}>S/ {formatCurrency(itemPV)}</td>
                                <td className={`border p-1.5 text-right ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 font-bold text-[#e65100] bg-[#fff9f5]'}`}>S/ {formatCurrency(itemAC)}</td>
                                
                                <td className={`border p-1.5 text-center font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 text-[#137333] bg-[#e6f4ea]'}`}>{itemPercent.toFixed(1)}%</td>
                                
                                <td className={`border p-1.5 text-right font-bold ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300 bg-slate-50'}`}>
                                   <span className={itemSV >= 0 ? (isTopLevel ? 'text-green-300' : 'text-[#137333]') : (isTopLevel ? 'text-orange-300' : 'text-[#e65100]')}>
                                      {itemSV >= 0 ? `+ S/ ${formatCurrency(itemSV)}` : `- S/ ${formatCurrency(Math.abs(itemSV))}`}
                                   </span>
                                </td>
                                
                                <td className={`border p-1.5 ${item.type === 'wbs' ? (isTopLevel ? 'border-[#2c3e50]' : 'border-slate-300') : 'border-slate-300'}`}>
                                   {item.type === 'item' && (
                                      <div className={`px-2 py-1 rounded-sm border text-[9px] font-bold tracking-wide ${badgeColor}`}>
                                        {observacion}
                                      </div>
                                   )}
                                </td>
                             </tr>
                          );
                       })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* === PESTAÑA: RUTA CRÍTICA Y ALERTAS (CPM) === */}
          {activeTab === 'cpm' && (
            <div className="bg-white border border-slate-300 rounded-sm overflow-hidden flex flex-col flex-1 animate-in fade-in duration-200">
              <div className="p-3 border-b border-slate-300 bg-slate-50 flex flex-col sm:flex-row sm:justify-between sm:items-center gap-2 shrink-0">
                <div>
                  <h2 className="text-xs font-bold text-slate-800 uppercase flex items-center"><GitCommit className="mr-1.5 text-[#005a9e]" size={14}/> Ruta Crítica y Panel de Alertas</h2>
                  <p className="text-[10px] text-slate-500 mt-0.5">Control inteligente de partidas en la ruta crítica, pausadas, con retraso físico o generando pérdidas económicas.</p>
                </div>
                <div className="flex items-center space-x-2 no-print">
                   <button onClick={() => window.print()} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-slate-400 rounded-sm text-xs font-bold text-slate-700 hover:bg-slate-200 transition-colors bg-white shadow-sm">
                     <Printer size={14} className="text-slate-600"/> <span>PDF</span>
                   </button>
                   <button onClick={() => handleExportExcel('table-cpm', 'Alertas_CPM')} className="flex items-center justify-center space-x-1.5 px-3 py-1 border border-green-600 rounded-sm text-xs font-bold text-green-700 hover:bg-green-50 transition-colors bg-white shadow-sm">
                     <FileDown size={14}/> <span>Excel</span>
                   </button>
                </div>
              </div>
              <div className="overflow-x-auto flex-1 bg-white custom-scrollbar">
                <table id="table-cpm" className="w-full text-left border-collapse text-[10px]">
                  <thead className="sticky top-0 bg-[#f0f0f0] shadow-sm z-10">
                    <tr className="font-bold text-slate-700 uppercase tracking-wider">
                      <th className="border border-slate-300 p-2 text-center w-16">WBS</th>
                      <th className="border border-slate-300 p-2 min-w-[200px]">Partida Crítica / Alerta</th>
                      <th className="border border-slate-300 p-2 text-center w-16">Avance %</th>
                      <th className="border border-slate-300 p-2 text-right w-20 bg-[#fff4e5] text-[#e65100]">Atraso Físico</th>
                      <th className="border border-slate-300 p-2 text-center w-16 bg-[#fff4e5] text-[#e65100]">Días Atraso</th>
                      <th className="border border-slate-300 p-2 text-right w-24 bg-[#fce8e6] text-[#c5221f]">Pérdida Económica</th>
                      <th className="border border-slate-300 p-2 text-left min-w-[150px]">Condición / Estado Actual</th>
                    </tr>
                  </thead>
                  <tbody className="text-[11px] text-slate-800">
                    {alertItems.length === 0 ? (
                       <tr><td colSpan="7" className="text-center p-8 text-slate-500 font-medium">No hay partidas en alerta ni marcadas en la ruta crítica. El proyecto está saludable.</td></tr>
                    ) : (
                      alertItems.map(item => {
                        let qtyPlan = 0, qtyExec = 0, itemEV = 0, itemAC = 0;
                        for(let m=1; m<=dashMonth; m++) {
                           qtyPlan += (item[`planM${m}`] || 0);
                           qtyExec += (item[`execM${m}`] || 0);
                           itemEV += (item[`execM${m}`] || 0) * item.price;
                           const ac = item[`acM${m}`] || {...baseAC};
                           itemAC += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
                        }
                        
                        const startD = new Date(item.startDate || projectConfig.startDate);
                        const endD = new Date(item.endDate || projectConfig.endDate);
                        let durationDays = 1;
                        if (!isNaN(startD) && !isNaN(endD) && endD >= startD) {
                           durationDays = Math.floor((endD - startD) / (1000 * 60 * 60 * 24)) + 1;
                        }
                        const dailyQty = item.qty > 0 ? item.qty / durationDays : 0;
                        
                        const isPaused = item.status === 'En Pausa';
                        const qtyDiff = qtyPlan - qtyExec;
                        const isDelayed = qtyDiff > 0.001;
                        // NUEVO: Riesgo individual de partida < 80%
                        const isOsceRisk = qtyPlan > 0 && (qtyExec / qtyPlan) < 0.8;
                        const daysDelayed = isDelayed && dailyQty > 0 ? (qtyDiff / dailyQty) : 0;
                        const delayCost = isDelayed ? qtyDiff * item.price : 0;
                        
                        const costDiff = itemAC - itemEV;
                        const isLosingMoney = costDiff > 0.001;
                        const isCPM = item.isCPM;
                        const percent = item.qty > 0 ? (qtyExec / item.qty) * 100 : 0;
                        
                        const totalLoss = delayCost + (isLosingMoney ? costDiff : 0);

                        return (
                          <tr key={item.id} className="hover:bg-[#f2f8fc] transition-colors border-b border-slate-200">
                             <td className="border border-slate-300 p-1.5 text-center font-medium text-slate-500">{item.id}</td>
                             <td className="border border-slate-300 p-1.5 font-bold text-slate-800">
                               {item.desc}
                               {isCPM && <span className="ml-2 inline-flex items-center px-1.5 py-0.5 rounded-sm bg-slate-800 text-white text-[8px] uppercase tracking-wider shadow-sm"><GitCommit size={8} className="mr-1"/> Ruta Crítica</span>}
                             </td>
                             <td className="border border-slate-300 p-1.5 text-center font-bold">
                               <span className={percent >= 100 ? 'text-[#137333]' : 'text-[#005a9e]'}>{percent.toFixed(1)}%</span>
                             </td>
                             <td className="border border-slate-300 p-1.5 text-right font-bold text-[#e65100]">
                               {isDelayed ? `${formatNumber(qtyDiff)} ${item.unit}` : '-'}
                             </td>
                             <td className="border border-slate-300 p-1.5 text-center font-bold text-[#e65100]">
                               {isDelayed && daysDelayed > 0 ? `${daysDelayed.toFixed(1)} d` : '-'}
                             </td>
                             <td className="border border-slate-300 p-1.5 text-right font-bold text-[#c5221f]">
                               {totalLoss > 0 ? `S/ ${formatCurrency(totalLoss)}` : '-'}
                             </td>
                             <td className="border border-slate-300 p-1.5 text-left">
                                <div className="flex flex-wrap gap-1">
                                   {isPaused && (
                                      <span className="inline-flex items-center px-1.5 py-0.5 rounded-sm bg-[#fce8e6] text-[#c5221f] text-[8px] font-bold uppercase border border-red-200">
                                         <AlertTriangle size={8} className="mr-1"/> Pausado: {item.pauseDetails?.reason || 'Sin motivo'}
                                      </span>
                                   )}
                                   {isDelayed && !isPaused && !isOsceRisk && (
                                      <span className="inline-flex items-center px-1.5 py-0.5 rounded-sm bg-[#fff4e5] text-[#e65100] text-[8px] font-bold uppercase border border-orange-200">
                                         <TrendingUp size={8} className="mr-1 transform rotate-45"/> Retraso Leve
                                      </span>
                                   )}
                                   {isDelayed && !isPaused && isOsceRisk && (
                                      <span className="inline-flex items-center px-1.5 py-0.5 rounded-sm bg-[#fce8e6] text-[#c5221f] text-[8px] font-bold uppercase border border-red-200 shadow-sm" title="Ejecución menor al 80% de lo programado para esta partida">
                                         <ShieldAlert size={8} className="mr-1"/> Riesgo OSCE (&lt; 80%)
                                      </span>
                                   )}
                                   {isLosingMoney && !isPaused && (
                                      <span className="inline-flex items-center px-1.5 py-0.5 rounded-sm bg-[#fce8e6] text-[#c5221f] text-[8px] font-bold uppercase border border-red-200">
                                         <ArrowDownRight size={8} className="mr-1"/> Pérdida
                                      </span>
                                   )}
                                   {!isPaused && !isDelayed && !isLosingMoney && isCPM && (
                                      <span className="inline-flex items-center px-1.5 py-0.5 rounded-sm bg-[#e6f4ea] text-[#137333] text-[8px] font-bold uppercase border border-green-200">
                                         <ShieldCheck size={8} className="mr-1"/> Saludable
                                      </span>
                                   )}
                                </div>
                             </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* === PESTAÑA: REPORTES === */}
          {activeTab === 'reports' && (
            <div className="animate-in fade-in duration-300 flex flex-col flex-1 h-full w-full bg-[#eef0f3]"> 
              <div className="flex flex-col sm:flex-row justify-between items-center mb-4 no-print shrink-0 border-b border-slate-300 pb-3 p-4 bg-white shadow-sm">
                 <div className="flex items-center mb-3 sm:mb-0">
                    <div className="p-1.5 bg-[#e8f0fe] rounded-sm mr-3 border border-[#005a9e]/20">
                       <FileText className="text-[#005a9e]" size={20}/>
                    </div>
                    <div>
                       <h2 className="text-lg font-black text-slate-800 uppercase tracking-tight leading-none">Reporte Mensual de Valorización</h2>
                       <p className="text-[10px] text-slate-500 font-medium mt-1 uppercase tracking-wider">Documento formal para presentación a Supervisión / Cliente</p>
                    </div>
                 </div>
                 <div className="flex space-x-2 no-print">
                    <button onClick={() => window.print()} className="px-5 py-2 bg-slate-800 hover:bg-slate-900 border border-slate-900 text-white text-[11px] font-bold uppercase tracking-wider rounded-sm shadow-sm transition-all flex items-center">
                       <Printer size={14} className="mr-2"/> PDF
                    </button>
                    <button onClick={() => handleExportExcel('tabla-detalle-valorizacion', 'Valorizacion_Mensual')} className="px-5 py-2 bg-[#137333] hover:bg-[#0d5224] border border-[#137333] text-white text-[11px] font-bold uppercase tracking-wider rounded-sm shadow-sm transition-all flex items-center">
                       <FileDown size={14} className="mr-2"/> Excel
                    </button>
                 </div>
              </div>

              <div className="flex-1 overflow-y-auto custom-scrollbar p-2 lg:p-4 print:p-0 print:overflow-visible">
                  <div className="bg-white p-6 lg:p-8 mx-auto w-full max-w-[1300px] shadow-[0_8px_30px_rgb(0,0,0,0.04)] border border-slate-200 rounded-lg print:shadow-none print:border-none print:w-full print:max-w-none print:p-0 font-sans print:font-serif">
                     <style>{`@media print { .page-break { page-break-before: always; } }`}</style>
                     
                     <div className="border border-slate-300 print:border-black mb-6 w-full text-[10px] rounded-sm overflow-hidden print:rounded-none">
                        <div className="flex border-b border-slate-300 print:border-black">
                           <div className="w-3/4 p-4 border-r border-slate-300 print:border-black flex flex-col justify-center items-start bg-white">
                              <h1 className="text-[18px] font-black uppercase tracking-tight text-slate-800 print:text-black">Reporte Técnico de Obra</h1>
                              <h2 className="text-[11px] font-bold uppercase mt-1 text-[#005a9e] print:text-black">Valorización N° {dashMonth}</h2>
                           </div>
                           <div className="w-1/4 p-4 flex flex-col justify-center bg-slate-50 print:bg-transparent text-slate-700 print:text-black text-[10px]">
                              <p className="flex justify-between border-b border-slate-200 print:border-gray-300 pb-1 mb-1"><span className="font-bold">Fecha:</span> {new Date().toLocaleDateString('es-PE')}</p>
                              <p className="flex justify-between border-b border-slate-200 print:border-gray-300 pb-1 mb-1"><span className="font-bold">Periodo:</span> {getPeriodLabel(dashMonth)}</p>
                              <p className="flex justify-between"><span className="font-bold">Página:</span> 1 de 1</p>
                           </div>
                        </div>
                        <div className="flex bg-white">
                           <div className="w-full p-3 grid grid-cols-2 md:grid-cols-4 gap-4 text-slate-700 print:text-black">
                              <div className="flex flex-col"><span className="text-[8px] font-bold uppercase text-slate-400 print:text-black">Proyecto</span> <span className="font-bold text-[11px]">{projectConfig.name}</span></div>
                              <div className="flex flex-col"><span className="text-[8px] font-bold uppercase text-slate-400 print:text-black">Cliente</span> <span className="font-bold text-[11px]">{projectConfig.client}</span></div>
                              <div className="flex flex-col"><span className="text-[8px] font-bold uppercase text-slate-400 print:text-black">Ubicación</span> <span className="font-bold text-[11px]">{projectConfig.location}</span></div>
                              <div className="flex flex-col"><span className="text-[8px] font-bold uppercase text-slate-400 print:text-black">Plazo Ejecución</span> <span className="font-bold text-[11px]">{projectDays} días</span></div>
                           </div>
                        </div>
                     </div>

                     <div className="mb-8">
                        <h3 className="text-[12px] font-bold text-white bg-[#1a2233] print:bg-transparent print:text-black print:border-b-2 print:border-black py-2 px-4 uppercase tracking-wider mb-4 rounded-t-sm print:rounded-none flex items-center">
                           1. Resumen Ejecutivo y Estado Financiero (EVM)
                        </h3>
                        
                     </div>
               {/* --- CASCADA FINANCIERA OSCE (CAJITAS DEL PDF) --- */}
              <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-7 gap-2 mb-6 mt-4">
                <div className="border border-slate-300 rounded-sm p-2 bg-slate-50">
                  <h5 className="text-[9px] font-bold text-slate-600 mb-1">1. VAL. BRUTA (FÍSICA)</h5>
                  <p className="text-sm font-bold text-slate-800">S/ {formatCurrency(valBruta)}</p>
                </div>
                <div className="border border-slate-300 rounded-sm p-2 bg-slate-50">
                  <h5 className="text-[9px] font-bold text-slate-600 mb-1">2. REAJUSTES (K)</h5>
                  <p className="text-sm font-bold text-blue-600">S/ {formatCurrency(reajustes)}</p>
                </div>
                <div className="border border-slate-300 rounded-sm p-2 bg-red-50">
                  <h5 className="text-[9px] font-bold text-slate-600 mb-1" title="Amortización Adelanto Directo">3. AMORT. DIRECTA</h5>
                  <p className="text-sm font-bold text-red-600">- S/ {formatCurrency(amortizacionDirecto)}</p>
                </div>
                <div className="border border-slate-300 rounded-sm p-2 bg-red-50">
                  <h5 className="text-[9px] font-bold text-slate-600 mb-1" title="Amortización Adelanto Materiales">4. AMORT. MATERIAL</h5>
                  <p className="text-sm font-bold text-red-600">- S/ {formatCurrency(amortizacionMateriales)}</p>
                </div>
                <div className="border border-green-300 rounded-sm p-2 bg-green-50 shadow-sm">
                  <h5 className="text-[9px] font-bold text-green-700 mb-1">5. VAL. NETA (1+2-3-4)</h5>
                  <p className="text-sm font-bold text-green-700">S/ {formatCurrency(valNeta)}</p>
                </div>
                <div className="border border-slate-300 rounded-sm p-2 bg-slate-50">
                  <h5 className="text-[9px] font-bold text-slate-600 mb-1">6. RETENCIÓN / IGV</h5>
                  <p className="text-[10px] font-bold text-red-600">- S/ {formatCurrency(retencion)} <span className="text-slate-400">|</span> <span className="text-slate-700">+ S/ {formatCurrency(igvFacturar)}</span></p>
                </div>
                <div className="border border-slate-800 rounded-sm p-2 bg-slate-800 text-white shadow-md">
                  <h5 className="text-[9px] font-bold text-slate-300 mb-1">7. TOTAL A PAGAR</h5>
                  <p className="text-sm font-bold text-white">S/ {formatCurrency(totalPagar)}</p>
                </div>
              </div>
                     <div className="mb-8 page-break-inside-avoid">
                        <h3 className="text-[12px] font-bold text-white bg-[#1a2233] print:bg-transparent print:text-black print:border-b-2 print:border-black py-2 px-4 uppercase tracking-wider mb-4 rounded-t-sm print:rounded-none flex items-center">
                           2. Gráficos de Control y Análisis Mensual
                        </h3>
                        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                           <div className="border border-slate-200 print:border-black p-4 rounded-lg print:rounded-none bg-white shadow-sm print:shadow-none flex flex-col">
                              <h4 className="text-[10px] font-bold text-center text-slate-800 print:text-black mb-3 uppercase tracking-wide">Curva S: Evolución Acumulada</h4>
                              <div className="h-56 w-full shrink-0">
                                 <ResponsiveContainer width="100%" height="100%">
                                   <ComposedChart data={evmData.chartData} margin={{ top: 15, right: 10, bottom: 0, left: -20 }}>
  <CartesianGrid strokeDasharray="3 3" vertical={true} stroke="#e2e8f0" />
  <XAxis dataKey="mes" tick={{fontSize: 9, fill: '#64748b'}} axisLine={{stroke: '#94a3b8'}} tickLine={false}/>
  <YAxis tickFormatter={(val) => `${val.toFixed(0)}%`} tick={{fontSize: 9, fill: '#64748b'}} domain={[0, 120]} axisLine={false} tickLine={false}/>
  <Legend verticalAlign="top" height={20} iconType="square" wrapperStyle={{fontSize: '9px', fontWeight: 'bold'}} />
  <ReferenceLine x={getPeriodLabel(dashMonth)} stroke="#000" strokeDasharray="3 3" />

  {/* ÁREA PROGRAMADA (PV) - Ahora es una montaña sombreada */}
  <Area type="monotone" dataKey="pvPercent" name="Programado" fill="#e0f2fe" stroke="#0ea5e9" strokeWidth={2.5} fillOpacity={0.6} isAnimationActive={false} />

  {/* LÍNEA DE EJECUTADO REAL (EV) - Más gruesa y resaltada */}
  <Line type="linear" dataKey="evPercent" name="Avance Real" stroke="#ed7d31" strokeWidth={3} dot={{r: 4, fill: '#ed7d31', strokeWidth: 2, stroke: '#fff'}} activeDot={{r: 6}} isAnimationActive={false} />

  {/* LÍNEA DE GASTO CONTABLE (AC) */}
  <Line type="linear" dataKey="acPercent" name="Gastos Contable" stroke="#a5a5a5" strokeWidth={2.5} dot={{r: 3, fill: '#a5a5a5'}} isAnimationActive={false} />
</ComposedChart>
                                 </ResponsiveContainer>
                              </div>
                           </div>

                           <div className="border border-slate-200 print:border-black rounded-lg print:rounded-none bg-white shadow-sm print:shadow-none overflow-hidden flex flex-col">
                              <h4 className="text-[10px] font-bold text-center text-slate-800 print:text-black m-4 uppercase tracking-wide">Desempeño por Periodo</h4>
                              <div className="overflow-x-auto custom-scrollbar flex-1">
                                 <table className="w-full text-center border-collapse text-[9px]">
                                    <thead className="bg-[#e2e8f0] print:bg-gray-200 text-slate-700 print:text-black border-y border-slate-300 print:border-black">
                                       <tr className="font-bold uppercase tracking-wider">
                                          <th className="p-2.5 border-r border-slate-300 print:border-black">Mes</th>
                                          <th className="p-2.5 border-r border-slate-300 print:border-black">Plan (PV)</th>
                                          <th className="p-2.5 border-r border-slate-300 print:border-black">Real (EV)</th>
                                          <th className="p-2.5 border-r border-slate-300 print:border-black">Gasto (AC)</th>
                                          <th className="p-2.5 border-r border-slate-300 print:border-black">Ganancia</th>
                                          <th className="p-2.5">Av. Fís.</th>
                                       </tr>
                                    </thead>
                                    <tbody className="text-slate-800 print:text-black">
                                       {evmData.chartData.filter(d => d.mes !== 'S0' && d.mes !== 'Inicio').map((d, i) => {
                                          const isFuture = i + 1 > dashMonth;
                                          return (
                                          <tr key={i} className={`border-b border-slate-200 print:border-black ${i + 1 === dashMonth ? 'bg-[#f4f8ff] print:bg-transparent font-bold' : 'hover:bg-slate-50'}`}>
                                             <td className="p-2 border-r border-slate-200 print:border-black font-bold">{d.mes}</td>
                                             <td className="p-2 border-r border-slate-200 print:border-black">S/ {formatCurrency(d.PV)}</td>
                                             <td className="p-2 border-r border-slate-200 print:border-black text-[#005a9e] print:text-black">{isFuture ? '-' : `S/ ${formatCurrency(d.EV)}`}</td>
                                             <td className="p-2 border-r border-slate-200 print:border-black text-[#e65100] print:text-black">{isFuture ? '-' : `S/ ${formatCurrency(d.AC)}`}</td>
                                             <td className={`p-2 border-r border-slate-200 print:border-black font-bold ${!isFuture ? (d.CV >= 0 ? 'text-[#137333] print:text-black' : 'text-[#c5221f] print:text-black') : ''}`}>
                                                {!isFuture ? (d.CV >= 0 ? `+${formatCurrency(d.CV)}` : `-${formatCurrency(Math.abs(d.CV))}`) : '-'}
                                             </td>
                                             <td className="p-2 font-bold">{isFuture ? '-' : `${d.evPercent.toFixed(1)}%`}</td>
                                          </tr>
                                       )})}
                                    </tbody>
                                 </table>
                              </div>
                           </div>
                        </div>
                     </div>

                     <div className="mb-8 page-break-inside-avoid">
                        <h3 className="text-[12px] font-bold text-white bg-[#1a2233] print:bg-transparent print:text-black print:border-b-2 print:border-black py-2 px-4 uppercase tracking-wider mb-4 rounded-t-sm print:rounded-none flex items-center">
                           3. Cuadro Detallado de Control de Partidas
                        </h3>
                        <div className="border border-slate-300 print:border-black rounded-lg print:rounded-none overflow-hidden shadow-sm print:shadow-none">
                           <table id="tabla-detalle-valorizacion" className="w-full text-left border-collapse text-[9px] print:text-[8px]">
                              <thead className="bg-[#e2e8f0] print:bg-gray-200 text-slate-700 print:text-black border-b border-slate-300 print:border-black">
                                 <tr className="font-bold uppercase tracking-wider text-center">
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-8">WBS</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black text-left min-w-[200px]">Descripción de la Partida</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-6">Und</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-12">Metrado<br/>Total</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-12">P.U.<br/>(S/)</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-16">Total Ppto<br/>(S/)</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-16 bg-orange-50 print:bg-transparent text-orange-900 print:text-black">Ejecutado<br/>(AC)</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-16 bg-blue-50 print:bg-transparent text-blue-900 print:text-black">Valorizado<br/>(EV)</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-16">Diferencia<br/>(CV)</th>
                                    <th className="p-2.5 border-r border-slate-300 print:border-black w-8">% Av.</th>
                                    <th className="p-2.5 w-16 text-center">Condición</th>
                                 </tr>
                              </thead>
                              <tbody>
                                 {items.map(item => {
                                    let itemBAC = 0, itemPV = 0, itemEV = 0, itemAC = 0;
                                    
                                    if (item.type === 'wbs') {
                                        itemBAC = getWBSPartial(item.id, 'total');
                                        const children = items.filter(i => i.type === 'item' && i.id.startsWith(item.id + '.') && i.isIncluded !== false);
                                        itemEV = children.reduce((acc, i) => {
                                            let sum = 0; for(let m=1; m<=dashMonth; m++) sum += (i[`execM${m}`] || 0) * i.price; return acc + sum;
                                        }, 0);
                                        itemPV = children.reduce((acc, i) => {
                                            let sum = 0; for(let m=1; m<=dashMonth; m++) sum += (i[`planM${m}`] || 0) * i.price; return acc + sum;
                                        }, 0);
                                        itemAC = children.reduce((acc, i) => {
                                            let sum = 0; 
                                            for(let m=1; m<=dashMonth; m++) {
                                              const ac = i[`acM${m}`] || {...baseAC};
                                              sum += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
                                            }
                                            return acc + sum;
                                        }, 0);
                                    } else {
                                        itemBAC = item.qty * item.price;
                                        for(let m=1; m<=dashMonth; m++) {
                                            itemPV += (item[`planM${m}`] || 0) * item.price;
                                            itemEV += (item[`execM${m}`] || 0) * item.price;
                                            const ac = item[`acM${m}`] || {...baseAC};
                                            itemAC += (ac.mo + ac.mat + ac.eq + ac.sub + ac.ot);
                                        }
                                    }

                                    const depth = item.id.split('.').length - 1;
                                    const isTopLevel = depth === 0;
                                    const percentTotal = itemBAC > 0 ? (itemEV / itemBAC) * 100 : 0;
                                    const itemCV = itemEV - itemAC;

                                    let estadoVisual = "NORMAL";
                                    let badgeClass = "text-slate-600 bg-slate-100 border-slate-200";

                                    if (item.type === 'item') {
                                       if (percentTotal >= 100 || item.status === 'Completado') {
                                           estadoVisual = "FINALIZADO";
                                           badgeClass = "text-[#137333] bg-[#e6f4ea] border-green-200";
                                       } else if (item.status === 'En Pausa') {
                                           estadoVisual = "PAUSADO";
                                           badgeClass = "text-[#c5221f] bg-[#fce8e6] border-red-200";
                                       } else if (itemEV < itemAC) {
                                           estadoVisual = "SOBRECOSTO";
                                           badgeClass = "text-[#e65100] bg-[#fff4e5] border-orange-200";
                                       } else if (itemEV < itemPV) {
                                           estadoVisual = "ATRASO";
                                           badgeClass = "text-amber-700 bg-amber-50 border-amber-200";
                                       } else {
                                           estadoVisual = "EN TIEMPO";
                                           badgeClass = "text-[#005a9e] bg-[#e8f0fe] border-blue-200";
                                       }
                                    }

                                    if (item.type === 'wbs') {
                                       return (
                                          <tr key={item.id} className={`${isTopLevel ? 'bg-slate-300 print:bg-slate-300 font-bold' : 'bg-slate-100 print:bg-gray-100 font-bold'} border-b border-slate-300 print:border-black ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-center">{item.id}</td>
                                             <td className="border-r border-slate-300 print:border-black p-2 uppercase text-slate-800 print:text-black" style={{ paddingLeft: `${Math.max(1, depth * 8)}px` }}>{item.desc}</td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-center uppercase">{item.unit || ''}</td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-right"></td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-right"></td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-right text-slate-800 print:text-black">{formatCurrency(itemBAC)}</td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-right text-[#e65100] print:text-black">{formatCurrency(itemAC)}</td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-right text-[#005a9e] print:text-black bg-blue-50/50 print:bg-transparent">{formatCurrency(itemEV)}</td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-right">
                                                <span className={itemCV >= 0 ? 'text-[#137333] print:text-black' : 'text-[#d32f2f] print:text-black'}>{itemCV >= 0 ? `+${formatCurrency(itemCV)}` : `-${formatCurrency(Math.abs(itemCV))}`}</span>
                                             </td>
                                             <td className="border-r border-slate-300 print:border-black p-2 text-center">{percentTotal.toFixed(1)}%</td>
                                             <td className="p-2 text-center"></td>
                                          </tr>
                                       );
                                    }

                                    return (
                                       <tr key={item.id} className={`bg-white hover:bg-slate-50 transition-colors border-b border-slate-200 print:border-black ${item.isIncluded === false ? 'opacity-40 grayscale' : ''}`}>
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-center text-slate-600 print:text-black">{item.id}</td>
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-slate-700 print:text-black truncate max-w-[200px]" style={{ paddingLeft: `${depth * 8}px` }}>{item.desc}</td>
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-center uppercase text-slate-500 print:text-black">{item.unit}</td>
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-right text-slate-600 print:text-black">{item.qty}</td>
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-right text-slate-600 print:text-black">{item.price}</td>
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-right font-medium text-slate-700 print:text-black">{formatCurrency(itemBAC)}</td>
                                          
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-right text-slate-600 print:text-black">{formatCurrency(itemAC)}</td>
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-right font-bold text-[#005a9e] print:text-black bg-[#f4f8ff] print:bg-transparent">{formatCurrency(itemEV)}</td>
                                          
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-right font-bold">
                                             <span className={itemCV >= 0 ? 'text-[#137333] print:text-black' : 'text-[#d32f2f] print:text-black'}>{itemCV >= 0 ? `+${formatCurrency(itemCV)}` : `-${formatCurrency(Math.abs(itemCV))}`}</span>
                                          </td>
                                          
                                          <td className="border-r border-slate-200 print:border-black p-1.5 text-center font-bold text-slate-700 print:text-black">{percentTotal.toFixed(0)}%</td>
                                          <td className="p-1 text-center">
                                             <div className={`px-1 py-0.5 text-[7px] font-black uppercase tracking-wider rounded-sm border print:border-none print:bg-transparent print:text-black ${badgeClass}`}>
                                                {estadoVisual}
                                             </div>
                                          </td>
                                       </tr>
                                    );
                                 })}
                              </tbody>
                           </table>
                        </div>
                     </div>

                     {pausedItemsList.length > 0 && (
                       <div className="mb-8 page-break-inside-avoid">
                         <h3 className="text-[12px] font-bold text-white bg-[#1a2233] print:bg-transparent print:text-black print:border-b-2 print:border-black py-2 px-4 uppercase tracking-wider mb-4 rounded-t-sm print:rounded-none flex items-center">
                           4. Registro de Partidas en Pausa / Suspensión
                         </h3>
                         <div className="border border-slate-300 print:border-black rounded-lg print:rounded-none overflow-hidden shadow-sm print:shadow-none">
                             <table className="w-full text-left border-collapse text-[9px] print:text-[8px]">
                               <thead className="bg-[#e2e8f0] print:bg-gray-200 text-slate-700 print:text-black border-b border-slate-300 print:border-black">
                                 <tr className="font-bold uppercase tracking-wider text-center">
                                   <th className="p-2 border-r border-slate-300 print:border-black w-8">WBS</th>
                                   <th className="p-2 border-r border-slate-300 print:border-black text-left">Descripción de la Partida</th>
                                   <th className="p-2 border-r border-slate-300 print:border-black text-left">Motivo de Suspensión</th>
                                   <th className="p-2 border-r border-slate-300 print:border-black w-16">Desde</th>
                                   <th className="p-2 border-r border-slate-300 print:border-black w-16">Hasta</th>
                                   <th className="p-2 border-r border-slate-300 print:border-black w-16">Und. Afectadas</th>
                                   <th className="p-2 border-r border-slate-300 print:border-black w-16">Impacto Económico</th>
                                 </tr>
                               </thead>
                               <tbody>
                                 {pausedItemsList.map(item => (
                                   <tr key={item.id} className="bg-white border-b border-slate-200 print:border-black">
                                     <td className="border-r border-slate-200 print:border-black p-2 text-center font-bold">{item.id}</td>
                                     <td className="border-r border-slate-200 print:border-black p-2 font-bold">{item.desc}</td>
                                     <td className="border-r border-slate-200 print:border-black p-2 text-red-700 print:text-black">{item.pauseDetails.reason}</td>
                                     <td className="border-r border-slate-200 print:border-black p-2 text-center">{new Date(item.pauseDetails.start).toLocaleDateString('es-PE')}</td>
                                     <td className="border-r border-slate-200 print:border-black p-2 text-center">{new Date(item.pauseDetails.end).toLocaleDateString('es-PE')}</td>
                                     <td className="border-r border-slate-200 print:border-black p-2 text-right font-bold">{item.pauseDetails.qty} {item.unit}</td>
                                     <td className="p-2 text-right font-bold text-[#c5221f] print:text-black">S/ {formatCurrency(item.pauseDetails.cost)}</td>
                                   </tr>
                                 ))}
                               </tbody>
                             </table>
                         </div>
                       </div>
                     )}

                     <div className="mt-16 flex justify-around items-center px-12 pb-4 page-break-inside-avoid">
                        <div className="text-center w-48">
                           <div className="border-t-2 border-slate-800 print:border-black mb-1.5"></div>
                           <p className="font-bold text-[11px] uppercase text-slate-800 print:text-black">Ing. Residente de Obra</p>
                           <p className="text-[10px] text-slate-500 print:text-black">EMPRESA CONTRATISTA</p>
                        </div>
                        <div className="text-center w-48">
                           <div className="border-t-2 border-slate-800 print:border-black mb-1.5"></div>
                           <p className="font-bold text-[11px] uppercase text-slate-800 print:text-black">Supervisión de Obra</p>
                           <p className="text-[10px] text-slate-500 print:text-black">Firma y Sello</p>
                        </div>
                     </div>
                  </div>
              </div>
            </div>
          )}

{/* === PESTAÑA: HOJA DE VALORIZACIÓN (ESTILO EXCEL) === */}
        {activeTab === 'valuation_matrix' && (
          <div className="animate-in fade-in duration-300 flex flex-col flex-1 h-full w-full bg-[#eef0f3] p-4 overflow-auto custom-scrollbar">
            {/* ======================================================== */}
          {/* --- CAJETÍN TÉCNICO (DINÁMICO PARA SAAS) --- */}
          {/* ======================================================== */}
          <div className="hidden print:grid grid-cols-12 border-2 border-slate-800 text-[10px] uppercase font-sans mb-6 w-full bg-white text-slate-900 tracking-tight shrink-0">
            
            {/* Bloque 1: Logo / Marca Dinámica */}
            <div className="col-span-3 border-r-2 border-slate-800 p-3 flex flex-col justify-center items-center bg-slate-50 text-center">
              <span className="font-black text-xs tracking-widest text-slate-800">
                {projectConfig?.companyName || 'EMPRESA CONTRATISTA'}
              </span>
              <span className="text-[8px] text-slate-500 font-bold mt-0.5 tracking-wider">
                {projectConfig?.companySubtitle || 'Ingeniería y Construcción'}
              </span>
            </div>

            {/* Bloque 2: Información del Proyecto */}
            <div className="col-span-5 border-r-2 border-slate-800 p-2 flex flex-col justify-between space-y-1">
              <div>
                <span className="text-[8px] text-slate-400 block font-bold">PROYECTO:</span>
                <span className="font-bold text-slate-800 text-[10px]">{activeProject?.name || 'NOMBRE DEL PROYECTO'}</span>
              </div>
              <div className="border-t border-slate-200 pt-1">
                <span className="text-[8px] text-slate-400 block font-bold">CONTROL METODOLÓGICO:</span>
                <span className="font-medium">GESTIÓN DE VALORIZACIONES (EVM)</span>
              </div>
            </div>

            {/* Bloque 3: Datos Técnicos de Obra */}
            <div className="col-span-4 p-2 flex flex-col justify-between space-y-1 text-[9px]">
              <div className="grid grid-cols-2 gap-x-2">
                <div>
                  <span className="text-[7px] text-slate-400 block font-bold">CORTE ACTUAL:</span>
                  <span className="font-bold text-blue-700">CORTE S{dashMonth || '1'}</span>
                </div>
                <div>
                  <span className="text-[7px] text-slate-400 block font-bold">ESPECIALIDAD:</span>
                  <span className="font-medium">{projectConfig?.specialty || 'ESTRUCTURAS'}</span>
                </div>
              </div>
              
              <div className="border-t border-slate-200 pt-1 grid grid-cols-2 gap-x-2">
                <div>
                  <span className="text-[7px] text-slate-400 block font-bold">RESPONSABLE:</span>
                  <span className="font-medium text-[8px]">{projectConfig?.responsible || 'ING. RESIDENTE'}</span>
                </div>
                <div>
                  <span className="text-[7px] text-slate-400 block font-bold">FECHA DE EMISIÓN:</span>
                  <span className="font-medium">{new Date().toLocaleDateString('es-PE')}</span>
                </div>
              </div>
            </div>

          </div>
          {/* ======================================================== */}
            {/* Encabezado de la pestaña */}
            <div className="bg-white rounded-t-lg border-b border-slate-300 p-4 shadow-sm flex justify-between items-center no-print">
              <div>
                <h2 className="text-lg font-black text-slate-800 uppercase tracking-tight">Hoja de Valorización de Obra</h2>
                <p className="text-[10px] text-slate-500 mt-0.5 uppercase tracking-wider">Matriz detallada de metrados y saldos acumulativos</p>
              </div>
              
              <div className="flex items-center space-x-3">
                <div className="text-xs font-bold bg-blue-50 text-blue-700 px-3 py-1.5 rounded border border-blue-200">
                  Periodo Actual: Corte S{dashMonth}
                </div>
                
                {/* --- NUEVO BOTÓN DE EXCEL --- */}
                <button 
                  onClick={exportarExcel}
                  className="flex items-center px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white text-[11px] font-bold rounded transition-colors"
                >
                  <FileSpreadsheet size={14} className="mr-1.5" />
                  Exportar a Excel
                </button>
              </div>
            </div>

            {/* === DASHBOARD DE RESÚMENES (ACTUAL E HISTÓRICO) === */}
            {(() => {
            // 1. Porcentajes de Ley
const ggPct = projectConfig?.ggPercent || 0;
const utPct = projectConfig?.utilPercent || 0;
// Ahora el sistema lee tu configuración. Si no existe, pone 0 por defecto.
const igvPct = projectConfig?.igvPercent !== undefined ? projectConfig.igvPercent : 0; 
const retPct = projectConfig?.retPercent !== undefined ? projectConfig.retPercent : 0;

            // 2. Cálculo Histórico (Bucle por todos los meses hasta el actual)
            const historyRows = [];
            let grandTotalCD = 0, grandTotalGG = 0, grandTotalUt = 0, grandTotalSub = 0;
            
            // Tratamos de leer la fecha de inicio de tu configuración (sino usa la de hoy)
            const baseDate = new Date(projectConfig?.startDate ? `${projectConfig.startDate}T12:00:00` : new Date());

            for (let m = 1; m <= dashMonth; m++) {
              let monthCD = 0;
              items.forEach(item => {
                const pu = item.price || item.pu || item.precio || 0;
                const met = item[`execM${m}`] || 0;
                monthCD += (met * pu);
              });

              const monthGG = monthCD * (ggPct / 100);
              const monthUt = monthCD * (utPct / 100);
              const monthSub = monthCD + monthGG + monthUt;

              grandTotalCD += monthCD;
              grandTotalGG += monthGG;
              grandTotalUt += monthUt;
              grandTotalSub += monthSub;

              // Calculamos el nombre del mes (Ej: Mayo 2026)
              const rowDate = new Date(baseDate);
              rowDate.setMonth(rowDate.getMonth() + (m - 1));
              const monthName = rowDate.toLocaleString('es-PE', { month: 'long', year: 'numeric' }).toUpperCase();

              historyRows.push({
                name: `VALORIZACIÓN ${m.toString().padStart(2, '0')} - ${monthName}`,
                cd: monthCD, gg: monthGG, ut: monthUt, sub: monthSub
              });
            }

            // 3. Extraemos los datos del MES ACTUAL para la tabla superior
            const currentMonthData = historyRows[dashMonth - 1]; // El último elemento calculado
            const actSub = currentMonthData.sub;
            const actIgv = actSub * (igvPct / 100);
            const actTotal = actSub + actIgv;
            const actRetencion = actSub * (retPct / 100);
            const actLiquido = actTotal - actRetencion;

            return (
              <div className="flex flex-col xl:flex-row gap-4 mb-4 no-print">
                
                {/* TABLA 1: CUADRO RESUMEN A PAGAR (MES ACTUAL) */}
                <div className="bg-slate-50 border border-slate-300 shadow-sm p-4 flex-1">
                  <h3 className="text-[12px] font-black text-slate-800 uppercase tracking-tight border-b border-slate-300 pb-2 mb-3">
                    🧾 Facturación del Periodo Actual ({currentMonthData.name.split('-')[1].trim()})
                  </h3>
                  <table className="w-full text-center border-collapse bg-white border border-slate-300">
                    <thead>
                      <tr className="bg-slate-800 text-white text-[9px] uppercase tracking-wider">
                        <th className="p-1.5 border border-slate-600">Costo Directo</th>
                        <th className="p-1.5 border border-slate-600">Subtotal</th>
                        <th className="p-1.5 border border-slate-600">IGV ({igvPct}%)</th>
                        <th className="p-1.5 border border-slate-600 bg-slate-600">A Facturar</th>
                        <th className="p-1.5 border border-slate-600 bg-red-900">Retención ({retPct}%)</th>
                        <th className="p-1.5 border border-slate-600 bg-green-700">Líquido</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr className="text-xs font-bold text-slate-800">
                        <td className="p-2 border border-slate-300">{formatCurrency(currentMonthData.cd)}</td>
                        <td className="p-2 border border-slate-300 bg-blue-50 text-blue-900">{formatCurrency(actSub)}</td>
                        <td className="p-2 border border-slate-300">{formatCurrency(actIgv)}</td>
                        <td className="p-2 border border-slate-300 bg-slate-100">{formatCurrency(actTotal)}</td>
                        <td className="p-2 border border-slate-300 text-red-600">- {formatCurrency(actRetencion)}</td>
                        <td className="p-2 border border-slate-300 bg-green-100 text-green-800 text-sm">{formatCurrency(actLiquido)}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>

                {/* TABLA 2: CUADRO RESUMEN HISTÓRICO DE VALORIZACIONES */}
                <div className="bg-slate-50 border border-slate-300 shadow-sm p-4 flex-[1.5]">
                  <h3 className="text-[12px] font-black text-slate-800 uppercase tracking-tight border-b border-slate-300 pb-2 mb-3">
                    📅 Cuadro Resumen de Valorizaciones (Acumulado)
                  </h3>
                  <table className="w-full text-center border-collapse bg-white border border-slate-300">
                    <thead>
                      <tr className="bg-slate-300 text-slate-800 text-[9px] uppercase tracking-wider font-bold">
                        <th className="p-1.5 border border-slate-400 text-left">Valorizaciones</th>
                        <th className="p-1.5 border border-slate-400">Costo Directo</th>
                        <th className="p-1.5 border border-slate-400">G. Generales ({ggPct}%)</th>
                        <th className="p-1.5 border border-slate-400">Utilidad ({utPct}%)</th>
                        <th className="p-1.5 border border-slate-400 bg-slate-400 text-slate-900">Sub Total</th>
                      </tr>
                    </thead>
                    <tbody>
                      {historyRows.map((row, i) => (
                        <tr key={i} className={`text-[10px] ${i === dashMonth - 1 ? 'bg-blue-50 font-bold text-blue-900' : 'text-slate-700'}`}>
                          <td className="p-1.5 border border-slate-300 text-left font-bold">{row.name}</td>
                          <td className="p-1.5 border border-slate-300">{formatCurrency(row.cd)}</td>
                          <td className="p-1.5 border border-slate-300">{formatCurrency(row.gg)}</td>
                          <td className="p-1.5 border border-slate-300">{formatCurrency(row.ut)}</td>
                          <td className={`p-1.5 border border-slate-300 ${i === dashMonth - 1 ? 'bg-blue-100' : 'bg-slate-50'}`}>{formatCurrency(row.sub)}</td>
                        </tr>
                      ))}
                      {/* FILA DE TOTALES ACUMULADOS */}
                      <tr className="bg-slate-800 text-white text-[10px] font-bold uppercase tracking-wider">
                        <td className="p-1.5 border border-slate-700 text-left">Total Acumulado</td>
                        <td className="p-1.5 border border-slate-700">{formatCurrency(grandTotalCD)}</td>
                        <td className="p-1.5 border border-slate-700">{formatCurrency(grandTotalGG)}</td>
                        <td className="p-1.5 border border-slate-700">{formatCurrency(grandTotalUt)}</td>
                        <td className="p-1.5 border border-slate-700 bg-slate-700">{formatCurrency(grandTotalSub)}</td>
                      </tr>
                    </tbody>
                  </table>
                </div>

              </div>
            );
          })()}
          

          {/* Tabla de Control Estilo Excel Peruano */}
          <div className="bg-white rounded-b-lg shadow-sm p-4 pb-20">
            <table id="tabla-valorizacion" className="w-full text-left border-collapse bg-white border border-slate-400 min-w-[1200px]">
              <thead className="text-white text-[9px] text-center uppercase font-bold sticky -top-4 z-[40] shadow-md">
                {/* FILA 1: AGRUPADORES PRINCIPALES */}
                <tr>
                  <th rowSpan="2" className="p-2 border border-slate-500 bg-[#1a2233] w-10">Item</th>
                  <th rowSpan="2" className="p-2 border border-slate-500 bg-[#1a2233] text-left min-w-[200px]">Descripción de la Partida</th>
                  <th rowSpan="2" className="p-2 border border-slate-500 border-r-2 border-r-slate-400 bg-[#1a2233] w-12">Und</th>
   
                  <th colSpan="3" className="p-1.5 border border-slate-500 border-r-2 border-r-slate-400 bg-[#1a2233]">Presupuesto Contratado</th>
                  <th colSpan="3" className="p-1.5 border border-slate-500 border-r-2 border-r-slate-400 bg-[#2c3e50]">Avance Anterior</th>
                  <th colSpan="3" className="p-1.5 border border-slate-500 border-r-2 border-r-slate-400 bg-[#1a2233]">Avance Actual</th>
                  <th colSpan="3" className="p-1.5 border border-slate-500 border-r-2 border-r-slate-400 bg-[#2c3e50]">Avance Acumulado</th>
                  <th colSpan="3" className="p-1.5 border border-slate-500 bg-[#1a2233]">Saldo por Valorizar</th>
                </tr>
                {/* FILA 2: SUB-COLUMNAS TÉCNICAS */}
                <tr>
                  <th className="p-1 border border-slate-500 bg-[#34495e] w-14">Metrado</th>
                  <th className="p-1 border border-slate-500 bg-[#34495e] w-14">P.U. (S/)</th>
                  <th className="p-1 border border-slate-500 border-r-2 border-r-slate-400 bg-[#34495e] w-18">Presup. (S/)</th>

                  <th className="p-1 border border-slate-500 bg-[#475569] w-14">Metrado</th>
                  <th className="p-1 border border-slate-500 bg-[#475569] w-18">Valor (S/)</th>
                  <th className="p-1 border border-slate-500 border-r-2 border-r-slate-400 bg-[#475569] w-12">%</th>

                  <th className="p-1 border border-slate-500 bg-[#34495e] w-14">Metrado</th>
                  <th className="p-1 border border-slate-500 bg-[#34495e] w-18">Valor (S/)</th>
                  <th className="p-1 border border-slate-500 border-r-2 border-r-slate-400 bg-[#34495e] w-12">%</th>

                  <th className="p-1 border border-slate-500 bg-[#475569] w-14">Metrado</th>
                  <th className="p-1 border border-slate-500 bg-[#475569] w-18">Valor (S/)</th>
                  <th className="p-1 border border-slate-500 border-r-2 border-r-slate-400 bg-[#475569] w-12">%</th>

                  <th className="p-1 border border-slate-500 bg-[#34495e] w-14">Metrado</th>
                  <th className="p-1 border border-slate-500 bg-[#34495e] w-18">Valor (S/)</th>
                  <th className="p-1 border border-slate-500 bg-[#34495e] w-12">%</th>
                </tr>
              </thead>
              <tbody className="text-[10px] text-slate-800 font-mono">
                {items?.filter(item => item.isIncluded !== false).map((item, index) => {
                  const isWbs = item.type === 'wbs';
                  // --- MOTOR MATEMÁTICO ACUMULATIVO (CONECTADO A execM) ---
                  const precioUnitario = item.price || 0;
                  const metradoContratado = item.qty || 0;
                  const pptoTotal = item.bac || (metradoContratado * precioUnitario);

                  // 1. Extraemos los metrados mes a mes de tu base de datos (execM1, execM2, etc.)
                  let anteriorMetrado = 0;
                  let actualMetrado = 0;
                  let acumuladoMetrado = 0;

                  // Recorremos desde el mes 1 hasta el mes seleccionado en pantalla (dashMonth)
                  for (let m = 1; m <= dashMonth; m++) {
                    const metradoMes = item[`execM${m}`] || 0; // Lee execM1, execM2, execM3...
                    
                    acumuladoMetrado += metradoMes; // Suma todo hasta el mes actual
                    
                    if (m < dashMonth) {
                      anteriorMetrado += metradoMes; // Solo suma los meses pasados
                    } else if (m === dashMonth) {
                      actualMetrado = metradoMes; // Captura el valor exacto de este mes
                    }
                  }

                  // 2. Convertimos a Dinero (Soles = Metrado * P.U.)
                  const anteriorSoles = anteriorMetrado * precioUnitario;
                  const actualSoles = actualMetrado * precioUnitario;
                  const acumuladoSoles = acumuladoMetrado * precioUnitario;

                  // 3. Calculamos los saldos restantes
                  const saldoMetrado = metradoContratado - acumuladoMetrado;
                  const saldoSoles = pptoTotal - acumuladoSoles;

                  // 4. Calculamos los Porcentajes (%) para el avance
                  const anteriorPct = pptoTotal > 0 ? (anteriorSoles / pptoTotal) * 100 : 0;
                  const actualPct = pptoTotal > 0 ? (actualSoles / pptoTotal) * 100 : 0;
                  const acumuladoPct = pptoTotal > 0 ? (acumuladoSoles / pptoTotal) * 100 : 0;
                  const saldoPct = pptoTotal > 0 ? (saldoSoles / pptoTotal) * 100 : 0;
                  return (
                    <tr 
                      key={item.id || index} 
                      className={`border-b border-slate-300 transition-colors ${isWbs ? 'bg-slate-200 text-slate-900 font-black tracking-wide uppercase text-[11px]' : 'hover:bg-slate-50 text-slate-800'}`}
                    >
                      {/* IDENTIFICACIÓN */}
                      <td className={`p-1.5 border border-slate-300 text-center font-sans bg-slate-100 font-bold ${isWbs ? 'bg-slate-300 text-slate-900' : ''}`}>{item.id}</td>
                      <td className="p-1.5 border border-slate-300 font-sans truncate max-w-[220px]" title={item.desc}>
  <div className="flex items-center justify-between gap-2">
    <span className="truncate">{item.desc}</span>
    
    {!isWbs && item.status && (
      <span className={`text-[8px] px-1.5 py-0.5 rounded font-bold whitespace-nowrap tracking-wide
        ${item.status === 'En Ejecución' ? 'bg-blue-100 text-blue-700 border border-blue-200' : 
          item.status === 'Completado' ? 'bg-emerald-100 text-emerald-700 border border-emerald-200' : 
          item.status === 'En Pausa' ? 'bg-amber-100 text-amber-700 border border-amber-200' : 
          'bg-slate-100 text-slate-500 border border-slate-200'}`}
      >
        {item.status}
      </span>
    )}
  </div>
</td>
                      <td className={`p-1.5 border border-slate-300 text-center font-sans bg-slate-50 text-slate-500 ${isWbs ? 'bg-slate-200' : ''}`}>
  {isWbs ? "" : ((item.unit || item.und || 'GLB').toUpperCase())}
</td>
                      
                      {/* PRESUPUESTO */}
                      <td className="p-1.5 border border-slate-400 text-right">{isWbs ? "" : metradoContratado.toFixed(2)}</td>
                      <td className="p-1.5 border border-slate-400 text-right">{isWbs ? "" : formatCurrency(precioUnitario)}</td>
                      <td className={`p-1.5 border border-slate-400 text-right font-bold ${isWbs ? 'bg-slate-300/30' : 'bg-slate-100'}`}>{isWbs ? "" : formatCurrency(pptoTotal)}</td>
                      
                      {/* ANTERIOR */}
                      <td className="p-1.5 border border-slate-400 text-right text-slate-700">{isWbs ? "" : anteriorMetrado.toFixed(2)}</td>
                      <td className="p-1.5 border border-slate-400 text-right text-slate-700">{isWbs ? "" : formatCurrency(anteriorSoles)}</td>
                      <td className="p-1.5 border border-slate-400 text-center text-slate-600">{isWbs ? "" : `${anteriorPct.toFixed(2)}%`}</td>
                      
                      {/* ACTUAL (EL COBRO DEL MES) */}
                      <td className={`p-1.5 border border-slate-400 text-right font-bold ${isWbs ? '' : 'text-[#e65100] bg-[#fff3e0]'}`}>{isWbs ? "" : actualMetrado.toFixed(2)}</td>
                      <td className={`p-1.5 border border-slate-400 text-right font-bold ${isWbs ? '' : 'text-[#e65100] bg-[#fff3e0]'}`}>{isWbs ? "" : formatCurrency(actualSoles)}</td>
                      <td className={`p-1.5 border border-slate-400 text-center font-bold ${isWbs ? '' : 'text-[#e65100] bg-[#fff3e0]'}`}>{isWbs ? "" : `${actualPct.toFixed(2)}%`}</td>
                      
                      {/* ACUMULADO */}
                      <td className="p-1.5 border border-slate-400 text-right text-slate-800">{isWbs ? "" : acumuladoMetrado.toFixed(2)}</td>
                      <td className="p-1.5 border border-slate-400 text-right font-bold text-slate-800">{isWbs ? "" : formatCurrency(acumuladoSoles)}</td>
                      <td className="p-1.5 border border-slate-400 text-center text-slate-800">{isWbs ? "" : `${acumuladoPct.toFixed(2)}%`}</td>
                      
                      {/* SALDO */}
                      <td className={`p-1.5 border border-slate-400 text-right ${isWbs ? '' : 'text-[#c5221f] bg-[#fce8e6]'}`}>{isWbs ? "" : saldoMetrado.toFixed(2)}</td>
                      <td className={`p-1.5 border border-slate-400 text-right font-bold ${isWbs ? '' : 'text-[#c5221f] bg-[#fce8e6]'}`}>{isWbs ? "" : formatCurrency(saldoSoles)}</td>
                      <td className={`p-1.5 border border-slate-400 text-center font-bold ${isWbs ? '' : 'text-[#c5221f] bg-[#fce8e6]'}`}>{isWbs ? "" : `${saldoPct.toFixed(2)}%`}</td>
                    </tr>
                  );
                })}
              </tbody>
              {/* === CASCADA DE TOTALES FINALES (PIE DE TABLA) === */}
                {(() => {
                  // 1. Sumamos todos los valores de la tabla
                  let tPpto = 0, tAnt = 0, tAct = 0, tAcu = 0;
                  
                  items.forEach(item => {
                    const pu = item.pu || item.price || item.precio || 0;
                    const qty = item.metrado || item.qty || item.cantidad || 0;
                    const ppto = item.bac || (qty * pu);
                    
                    let acmM = 0, antM = 0, actM = 0;
                    for (let m = 1; m <= dashMonth; m++) {
                      const met = item[`execM${m}`] || 0;
                      acmM += met;
                      if (m < dashMonth) antM += met;
                      else if (m === dashMonth) actM = met;
                    }
                    tPpto += ppto;
                    tAnt += (antM * pu);
                    tAct += (actM * pu);
                    tAcu += (acmM * pu);
                  });
                  
                  const tSal = tPpto - tAcu;

                  // 2. Extraemos los porcentajes de tu configuración (o usamos 0 por defecto)
                  const ggPct = projectConfig?.ggPercent || 0;
                  const utPct = projectConfig?.utilPercent || 0;
                  const igvPct = projectConfig?.igvPercent !== undefined ? projectConfig.igvPercent : 0; // Usamos 0 como en tu foto

                  // 3. Función para calcular los impuestos de cualquier columna
                  const calc = (base) => {
                    const gg = base * (ggPct / 100);
                    const ut = base * (utPct / 100);
                    const sub = base + gg + ut;
                    const igv = sub * (igvPct / 100);
                    const tot = sub + igv;
                    return { gg, ut, sub, igv, tot };
                  };

                  const p = calc(tPpto);
                  const a = calc(tAnt);
                  const c = calc(tAct);
                  const u = calc(tAcu);
                  const s = calc(tSal);

                  // 4. Función visual para dibujar las filas limpiamente (Sombreado Gris Claro)
                  const renderRow = (label, ppto, ant, act, acu, sal, isMain = false) => {
                     // Sombreado gris claro idéntico al encabezado de las partidas WBS
                     const baseBg = isMain ? "bg-slate-200" : "bg-slate-100";
                     const textStyleMain = isMain ? "font-black text-slate-800" : "font-bold text-slate-700";
                     
                     // Ajustamos los tonos naranjas y rojos para que combinen con el nuevo gris claro
                     const actBg = isMain ? "bg-[#ffe0b2]" : "bg-[#fff3e0]"; // Naranjas
                     const salBg = isMain ? "bg-[#fadbd8]" : "bg-[#fce8e6]"; // Rojos

                     return (
                        <tr className={`border-t border-slate-300 ${baseBg}`}>
                          {/* ETIQUETA */}
                          <td colSpan="5" className={`p-1.5 border border-slate-300 text-right uppercase border-r-2 border-r-slate-400 ${textStyleMain}`}>{label}</td>
                          
                          {/* PRESUPUESTO */}
                          <td className={`p-1.5 border border-slate-300 text-right border-r-2 border-r-slate-400 ${textStyleMain}`}>{formatCurrency(ppto)}</td>
                          
                          {/* ANTERIOR */}
                          <td className="p-1.5 border border-slate-300 text-center text-slate-500">-</td>
                          <td className={`p-1.5 border border-slate-300 text-right ${textStyleMain}`}>{formatCurrency(ant)}</td>
                          <td className={`p-1.5 border border-slate-300 text-center border-r-2 border-r-slate-400 ${textStyleMain}`}>{ppto > 0 ? ((ant/ppto)*100).toFixed(2) : "0.00"}%</td>
                          
                          {/* ACTUAL (Mantiene el fondo Naranja/Cálido hasta abajo con sombreado) */}
                          <td className={`p-1.5 border border-slate-300 text-center ${actBg} text-[#e65100]/50`}>-</td>
                          <td className={`p-1.5 border border-slate-300 text-right font-black ${actBg} text-[#e65100]`}>{formatCurrency(act)}</td>
                          <td className={`p-1.5 border border-slate-300 text-center border-r-2 border-r-slate-400 font-black ${actBg} text-[#e65100]`}>{ppto > 0 ? ((act/ppto)*100).toFixed(2) : "0.00"}%</td>
                          
                          {/* ACUMULADO */}
                          <td className="p-1.5 border border-slate-300 text-center text-slate-500">-</td>
                          <td className={`p-1.5 border border-slate-300 text-right ${textStyleMain}`}>{formatCurrency(acu)}</td>
                          <td className={`p-1.5 border border-slate-300 text-center border-r-2 border-r-slate-400 ${textStyleMain}`}>{ppto > 0 ? ((acu/ppto)*100).toFixed(2) : "0.00"}%</td>
                          
                          {/* SALDO (Mantiene el fondo Rojo hasta abajo con sombreado) */}
                          <td className={`p-1.5 border border-slate-300 text-center ${salBg} text-[#c5221f]/50`}>-</td>
                          <td className={`p-1.5 border border-slate-300 text-right font-black ${salBg} text-[#c5221f]`}>{formatCurrency(sal)}</td>
                          <td className={`p-1.5 border border-slate-300 text-center font-black ${salBg} text-[#c5221f]`}>{ppto > 0 ? ((sal/ppto)*100).toFixed(2) : "0.00"}%</td>
                        </tr>
                     );
                  };

                  return (
                    <tfoot className="text-[10px]">
                      {/* Dibujamos la cascada idéntica a tu Excel de referencia */}
                      {renderRow("Costo Directo", tPpto, tAnt, tAct, tAcu, tSal, true)}
                      {renderRow(`Gastos Generales (${ggPct}%)`, p.gg, a.gg, c.gg, u.gg, s.gg)}
                      {renderRow(`Utilidad (${utPct}%)`, p.ut, a.ut, c.ut, u.ut, s.ut)}
                      {renderRow("Subtotal", p.sub, a.sub, c.sub, u.sub, s.sub, true)}
                      {renderRow(`IGV (${igvPct}%)`, p.igv, a.igv, c.igv, u.igv, s.igv)}
                      {renderRow("Presupuesto Total (Contratado)", p.tot, a.tot, c.tot, u.tot, s.tot, true)}
                    </tfoot>
                  );
                })()}
            </table>
          </div>
        </div>
      )}
          {/* === MODALES GLOBALES === */}
          {isConfigOpen && (
            <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 animate-in fade-in duration-200 no-print">
              <div className="bg-white rounded-sm shadow-xl w-full max-w-lg overflow-hidden flex flex-col border border-slate-400">
                <div className="px-4 py-3 border-b border-slate-300 flex justify-between items-center bg-[#f0f0f0]">
                  <div className="flex items-center space-x-2">
                    <Settings size={16} className="text-slate-700"/>
                    <div><h2 className="text-sm font-bold text-slate-900 uppercase">Configuración del Proyecto</h2></div>
                  </div>
                  <button onClick={() => setIsConfigOpen(false)} className="text-slate-500 hover:text-slate-800 transition-colors"><X size={16}/></button>
                </div>
                <div className="p-4 space-y-4">
                  <div>
                    <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Nombre de la Obra / Proyecto</label>
                    <input type="text" value={projectConfig.name} onChange={e => setProjectConfig({...projectConfig, name: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 font-bold transition-colors" placeholder="Ej. Construcción de Colegio..."/>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Datos del Cliente</label>
                      <input type="text" value={projectConfig.client} onChange={e => setProjectConfig({...projectConfig, client: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 transition-colors" placeholder="Nombre del Cliente"/>
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Ubicación</label>
                      <input type="text" value={projectConfig.location} onChange={e => setProjectConfig({...projectConfig, location: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 transition-colors" placeholder="Ciudad, País"/>
                    </div>
                  </div>
                  
                  <div className="grid grid-cols-2 gap-4 border-t border-slate-200 pt-4">
                    <div>
                      
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Fecha de Inicio General</label>
                      <input type="date" value={projectConfig.startDate} onChange={e => setProjectConfig({...projectConfig, startDate: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 transition-colors"/>
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Fecha de Término General</label>
                      <input type="date" value={projectConfig.endDate} onChange={e => setProjectConfig({...projectConfig, endDate: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 transition-colors"/>
                    </div>
                    <div className="grid grid-cols-2 gap-4 border-t border-slate-200 pt-4">
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider" title="Por ley, máximo 10%">Adelanto Directo (%)</label>
                      <input type="number" step="any" value={projectConfig.adelantoDirectoPercent || ''} onChange={e => setProjectConfig({...projectConfig, adelantoDirectoPercent: parseFloat(e.target.value) || 0})} className="w-full px-2 py-1.5 border border-red-300 rounded-sm focus:bg-red-50 focus:border-red-500 outline-none text-xs text-slate-800 font-bold transition-colors" placeholder="Ej. 10"/>
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider" title="Por ley, máximo 20%">Adelanto de Materiales (%)</label>
                      <input type="number" step="any" value={projectConfig.adelantoMaterialesPercent || ''} onChange={e => setProjectConfig({...projectConfig, adelantoMaterialesPercent: parseFloat(e.target.value) || 0})} className="w-full px-2 py-1.5 border border-red-300 rounded-sm focus:bg-red-50 focus:border-red-500 outline-none text-xs text-slate-800 font-bold transition-colors" placeholder="Ej. 20"/>
                    </div>
                  </div>
                  </div>
                  <div className="bg-[#f0f0f0] p-2 rounded-sm border border-slate-300">
                     <p className="text-xs text-slate-700"><Activity size={12} className="inline mr-1"/> Duración calculada: <strong>{projectDays} días calendarios</strong>.</p>
                  </div>
                  <div className="flex justify-end pt-2">
                    <button onClick={() => setIsConfigOpen(false)} className="px-4 py-1.5 rounded-sm text-xs font-bold text-white bg-[#005a9e] hover:bg-[#004a82] transition-colors shadow-sm w-full">Guardar Configuración</button>
                  </div>
                </div>
              </div>
            </div>
          )}

          {pausingItem && (
            <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 animate-in fade-in duration-200 no-print">
              <div className="bg-white rounded-sm shadow-xl w-full max-w-xl overflow-hidden flex flex-col border border-slate-400">
                <div className="px-4 py-3 border-b border-slate-300 flex justify-between items-center bg-[#fef5e7]">
                  <div className="flex items-center space-x-2">
                    <AlertTriangle size={16} className="text-[#e65100]"/>
                    <div><h2 className="text-sm font-bold text-[#e65100] uppercase">Registrar Pausa / Suspensión</h2></div>
                  </div>
                  <button onClick={() => setPausingItem(null)} className="text-slate-500 hover:text-slate-800 transition-colors"><X size={16}/></button>
                </div>
                <div className="p-4 space-y-4">
                  <div className="p-2 bg-[#fff9f5] border border-orange-200 flex items-center justify-between rounded-sm">
                    <div>
                      <p className="text-[9px] font-bold text-[#e65100] uppercase tracking-wider mb-0.5">Partida Afectada</p>
                      <p className="text-xs font-bold text-slate-800">{pausingItem.id} - {pausingItem.desc}</p>
                    </div>
                  </div>
                  <div>
                    <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Motivo de la Pausa</label>
                    <input type="text" value={pauseData.reason} onChange={e => setPauseData({...pauseData, reason: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#fff9f5] focus:border-[#e65100] outline-none text-xs text-slate-800 transition-colors" placeholder="Ej. Lluvias intensas, Falta de material..."/>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Fecha Inicio de Pausa</label>
                      <input type="date" value={pauseData.start} onChange={e => setPauseData({...pauseData, start: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#fff9f5] focus:border-[#e65100] outline-none text-xs text-slate-800 transition-colors"/>
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Fecha Fin Estimada</label>
                      <input type="date" value={pauseData.end} onChange={e => setPauseData({...pauseData, end: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#fff9f5] focus:border-[#e65100] outline-none text-xs text-slate-800 transition-colors"/>
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-4">
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Unidades Afectadas ({pausingItem.unit})</label>
                      <input type="number" step="any" value={pauseData.qty} 
                        onChange={e => {
                          const q = parseFloat(e.target.value) || 0;
                          const p = pausingItem.price || 0;
                          setPauseData({...pauseData, qty: q, cost: parseFloat((q * p).toFixed(2))});
                        }} 
                        className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#fff9f5] focus:border-[#e65100] outline-none text-xs text-slate-800 font-bold text-right transition-colors"
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Impacto Económico (S/)</label>
                      <input type="number" step="any" value={pauseData.cost} 
                        onChange={e => {
                          const c = parseFloat(e.target.value) || 0;
                          const p = pausingItem.price || 0;
                          const newQty = p > 0 ? parseFloat((c / p).toFixed(4)) : 0;
                          setPauseData({...pauseData, cost: c, qty: newQty});
                        }} 
                        className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#fff9f5] focus:border-[#e65100] outline-none text-xs text-slate-800 font-bold text-right transition-colors"
                      />
                    </div>
                  </div>
                  <div className="flex justify-end space-x-2 pt-4 border-t border-slate-200">
                    <button onClick={() => setPausingItem(null)} className="px-4 py-1.5 rounded-sm text-xs font-bold text-slate-600 bg-[#f0f0f0] border border-slate-300 hover:bg-slate-200 transition-colors">Cancelar</button>
                    <button onClick={handleSavePause} className="px-4 py-1.5 rounded-sm text-xs font-bold text-white bg-[#e65100] hover:bg-[#c54000] transition-colors flex items-center"><AlertTriangle size={12} className="mr-1.5"/> Registrar Pausa</button>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* === MODAL DE PROGRAMACIÓN AVANZADA Y FECHAS WBS === */}
          {editingItem && (
            <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 animate-in fade-in duration-200 no-print">
              <div className="bg-white rounded-sm shadow-xl w-full max-w-xl overflow-hidden flex flex-col border border-slate-400">
                <div className="px-4 py-3 border-b border-slate-300 flex justify-between items-center bg-[#f0f0f0]">
                  <div className="flex items-center space-x-2">
                    <CalendarDays size={16} className="text-[#005a9e]"/>
                    <div><h2 className="text-sm font-bold text-slate-900 uppercase">{editingItem.type === 'wbs' ? 'Fechas de Partida General (WBS)' : 'Programación Avanzada de Partida'}</h2></div>
                  </div>
                  <button onClick={() => setEditingItem(null)} className="text-slate-500 hover:text-slate-800 transition-colors"><X size={16}/></button>
                </div>
                
                <div className="p-4 space-y-4">
                  <div className={`p-2 border flex items-center justify-between rounded-sm ${editingItem.type === 'wbs' ? 'bg-slate-100 border-slate-300' : 'bg-[#f4f8ff] border-blue-200'}`}>
                    <div>
                      <p className={`text-[9px] font-bold uppercase tracking-wider mb-0.5 ${editingItem.type === 'wbs' ? 'text-slate-600' : 'text-[#005a9e]'}`}>
                        {editingItem.type === 'wbs' ? 'Agrupador Seleccionado' : 'Partida Seleccionada'}
                      </p>
                      <p className="text-xs font-bold text-slate-800">{editingItem.id} - {editingItem.desc}</p>
                    </div>
                    <span className="px-2 py-0.5 bg-white border border-slate-300 text-[10px] font-bold text-slate-600 shadow-sm uppercase">{editingItem.unit || 'WBS'}</span>
                  </div>
                  
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-3">
                      <div>
                        <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Fecha Inicio</label>
                        <input type="date" value={modalData.start} onChange={e => setModalData({...modalData, start: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 transition-colors"/>
                      </div>
                      <div>
                        <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Fecha Fin</label>
                        <input type="date" value={modalData.end} onChange={e => setModalData({...modalData, end: e.target.value})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 transition-colors"/>
                      </div>
                    </div>
                    
                    {/* Ocultamos precios y metrados si es un título general (WBS) */}
                    {editingItem.type !== 'wbs' && (
                      <div className="space-y-3">
                        <div>
                          <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Metrado Total ({editingItem.unit})</label>
                          <input type="number" step="any" value={modalData.qty} onChange={e => setModalData({...modalData, qty: parseFloat(e.target.value)||0})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 font-bold text-right transition-colors"/>
                        </div>
                        <div>
                          <label className="block text-[10px] font-bold text-slate-700 mb-1 uppercase tracking-wider">Precio Unitario (S/)</label>
                          <input type="number" step="any" value={modalData.price} onChange={e => setModalData({...modalData, price: parseFloat(e.target.value)||0})} className="w-full px-2 py-1.5 border border-slate-300 rounded-sm focus:bg-[#e8f0fe] focus:border-[#005a9e] outline-none text-xs text-slate-800 font-bold text-right transition-colors"/>
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Ocultamos cálculos de producción si es WBS */}
                  {editingItem.type !== 'wbs' && (
                    <>
                      <h3 className="text-[10px] font-bold text-slate-600 uppercase tracking-wider mb-2 border-b border-slate-200 pb-1 pt-2">Cálculos de Producción Diaria</h3>
                      <div className="grid grid-cols-3 gap-2">
                        <div className="border border-slate-300 rounded-sm p-2 flex flex-col justify-center bg-slate-50">
                          <p className="text-[9px] text-slate-500 uppercase font-bold mb-0.5">Duración</p>
                          <p className={`text-sm font-bold ${modalDur > 0 ? 'text-slate-800' : 'text-red-600'}`}>{modalDur > 0 ? modalDur : 0} <span className="text-[9px] font-normal text-slate-500">días</span></p>
                        </div>
                        <div className="border border-blue-200 rounded-sm p-2 flex flex-col justify-center bg-[#f4f8ff]">
                          <p className="text-[9px] text-[#005a9e] uppercase font-bold mb-0.5">Producción / Día</p>
                          <p className="text-sm font-bold text-[#005a9e]">{formatNumber(modalDailyQty)} <span className="text-[9px] font-normal">{editingItem.unit}/día</span></p>
                        </div>
                        <div className="border border-slate-300 rounded-sm p-2 flex flex-col justify-center bg-slate-50">
                          <p className="text-[9px] text-slate-500 uppercase font-bold mb-0.5">Costo / Día</p>
                          <p className="text-sm font-bold text-slate-800"><span className="text-[10px]">S/</span> {formatCurrency(modalDailyCost)}</p>
                        </div>
                      </div>
                    </>
                  )}
                  
                  <div className="flex justify-end space-x-2 pt-4">
                    <button onClick={() => setEditingItem(null)} className="px-4 py-1.5 rounded-sm text-xs font-bold text-slate-600 bg-[#f0f0f0] border border-slate-300 hover:bg-slate-200 transition-colors">Cancelar</button>
                    <button onClick={handleSaveAdvanced} className="px-4 py-1.5 rounded-sm text-xs font-bold text-white bg-[#005a9e] hover:bg-[#004a82] transition-colors flex items-center"><CalendarDays size={12} className="mr-1.5"/> Guardar Fechas</button>
                  </div>
                </div>
              </div>
            </div>
          )}

        
        {/* === MÓDULO LEAN: TRENES DE TRABAJO Y LAST PLANNER === */}
        {activeTab === 'lean' && (
          <div className="bg-white border border-slate-300 rounded-sm flex flex-col flex-1 animate-in fade-in duration-200 m-2 overflow-auto custom-scrollbar">
            
            {/* Encabezado Principal */}
            <div className="p-3 border-b border-slate-300 bg-slate-800 flex justify-between items-center">
              <div>
                <h2 className="text-sm font-bold text-white uppercase tracking-wide flex items-center gap-2">
                  🚧 Módulo de Planificación Corto Plazo (Lean Construction)
                </h2>
                <p className="text-[10px] text-slate-300 mt-0.5">Diseña tu tren de actividades semanal y audita el Porcentaje de Plan Completado (PPC).</p>
              </div>
              
              <div className="flex bg-slate-700 p-0.5 rounded border border-slate-600">
                <button 
                  onClick={() => setLeanView('board')}
                  className={`px-3 py-1 text-xs font-bold rounded transition-colors ${leanView === 'board' ? 'bg-blue-600 text-white' : 'text-slate-300 hover:text-white'}`}
                >
                  📅 1. Pizarra Lookahead
                </button>
                <button 
                  onClick={() => setLeanView('ppc')}
                  className={`px-3 py-1 text-xs font-bold rounded transition-colors ${leanView === 'ppc' ? 'bg-emerald-600 text-white' : 'text-slate-300 hover:text-white'}`}
                >
                  📝 2. Reporte PPC (Campo)
                </button>
                <button
                  onClick={() => setLeanView('charts')}
                  className={`px-3 py-1 text-xs font-bold rounded transition-colors ${leanView === 'charts' ? 'bg-indigo-600 text-white' : 'text-slate-300 hover:text-white'}`}
                >
                  📈 3. Dashboard Analítico
                </button>
                <button 
                  onClick={() => setLeanView('tren')}
                  className={`px-3 py-1 text-xs font-bold rounded transition-colors ${leanView === 'tren' ? 'bg-amber-600 text-white' : 'text-slate-300 hover:text-white'}`}
                >
                  🎯 4. Matriz PDCA (Mejora)
                </button>
                <button 
                  onClick={() => setLeanView('personal')}
                  className={`px-3 py-1 text-xs font-bold rounded transition-colors ${leanView === 'personal' ? 'bg-orange-600 text-white' : 'text-slate-300 hover:text-white'}`}
                >
                  👷‍♂️ 5. Tareo y Cuadrillas
                </button>
              </div>
            </div>

            {/* --- CONTENIDO VISTA NUEVA: PADRÓN DE CUADRILLAS --- */}
            {leanView === 'personal' && (
              <div className="flex-1 overflow-y-auto bg-slate-50">
                <GestionPersonal items={items} />
              </div>
            )}

            {/* --- CONTENIDO VISTA NUEVA: TREN VISUAL --- */}
            {leanView === 'tren' && (
              <div className="flex-1 overflow-y-auto bg-slate-50">
                <TrenVisual leanData={leanData} />
              </div>
            )}

            {/* --- CONTENIDO VISTA B: DASHBOARD DE MÉTRICAS --- */}
            {leanView === 'charts' && (
              <div className="flex-1 overflow-y-auto bg-slate-50">
                <LeanDashboard leanData={leanData} />
              </div>
            )}
            
{/* CONTENIDO VISTA A: PIZARRA INTERACTIVA LEAN 2.0 (MODO PANTALLA COMPLETA) */}
{leanView === 'board' && (
  <div className="flex flex-col flex-1 bg-slate-100 p-2 gap-2 animate-in fade-in duration-300 min-h-[650px]">
    
    {/* 🗓️ CABECERA ULTRA COMPACTA: Título + Calendario + Leyenda en una sola línea */}
    <div className="bg-slate-800 text-white p-1.5 px-3 rounded shadow-sm flex items-center justify-between shrink-0 border border-slate-700">
      <div className="flex items-center gap-4">
        <span className="text-[11px] font-black uppercase tracking-wider text-blue-300 flex items-center"><span className="mr-1.5 text-sm">💡</span> Pizarra Lookahead</span>
        
        <div className="h-4 w-px bg-slate-600"></div>
        
        {/* Controles de Mes y Año incrustados */}
        <div className="flex items-center gap-1.5">
          <span className="text-[9px] font-bold text-slate-400 uppercase">Desde el día:</span>
          
          <input 
            type="number" 
            min="1" 
            max="31" 
            value={pizarraMeta.diaInicio || 1} 
            onChange={e => setPizarraMeta({...pizarraMeta, diaInicio: e.target.value})} 
            className="w-10 bg-slate-700 border border-slate-600 text-white text-[10px] font-bold py-0.5 px-1 rounded text-center outline-none focus:border-blue-500 transition-colors" 
          />
          
          <span className="text-[9px] font-bold text-slate-400 uppercase mx-1">de</span>

          <select value={pizarraMeta.mes} onChange={e => setPizarraMeta({...pizarraMeta, mes: e.target.value})} className="bg-slate-700 border border-slate-600 text-white text-[10px] font-bold py-0.5 px-1 rounded outline-none focus:border-blue-500 cursor-pointer">
            <option value="01">Enero</option><option value="02">Febrero</option><option value="03">Marzo</option>
            <option value="04">Abril</option><option value="05">Mayo</option><option value="06">Junio</option>
            <option value="07">Julio</option><option value="08">Agosto</option><option value="09">Septiembre</option>
            <option value="10">Octubre</option><option value="11">Noviembre</option><option value="12">Diciembre</option>
          </select>
          <input type="number" value={pizarraMeta.anio} onChange={e => setPizarraMeta({...pizarraMeta, anio: e.target.value})} className="w-12 bg-slate-700 border border-slate-600 text-white text-[10px] font-bold py-0.5 px-1 rounded text-center outline-none focus:border-blue-500" />
        </div>
      </div>
      
      <div className="flex gap-4 text-[9px] font-bold shrink-0">
        <div className="flex items-center gap-1"><div className="w-2 h-2 rounded-full bg-green-400"></div> Liberado</div>
        <div className="flex items-center gap-1"><div className="w-2 h-2 rounded-full bg-red-500 animate-pulse"></div> Bloqueado</div>
        <div className="flex items-center gap-1 text-emerald-400"><span className="text-[10px]">✓</span> Completado</div>
      </div>
    </div>

    <div className="flex flex-1 overflow-hidden gap-2 min-h-0">
      
      <div className="flex-1 overflow-auto bg-white border border-slate-300 shadow-sm rounded flex flex-col">
        <div className="flex-1 overflow-auto custom-scrollbar">
          <table className="w-full border-collapse">
            <thead>
              <tr className="bg-slate-800 text-white text-[9px] font-black uppercase border-b border-slate-300">
                {/* COLUMNA ENSANCHADA A 220px */}
                <th className="p-2 sticky left-0 bg-slate-800 z-20 min-w-[220px] text-left border border-slate-700 shadow-[2px_0_5px_rgba(0,0,0,0.2)]">Sectores / Días</th>
                {leanDays.map(dia => {
                  const letra = getDiaLetraPizarra(dia);
                  if (letra === '') return null;
                  const isWeekend = letra === 'D';
                  return (
                    <th key={dia} className={`p-1 text-center w-[100px] min-w-[100px] border border-slate-700 sticky top-0 bg-slate-800 z-10 ${isWeekend ? 'text-red-400 bg-slate-900' : ''}`}>
                      <div className="flex flex-col items-center leading-none">
                        <span className="text-[9px] opacity-80">{letra}</span>
                        <span className="text-[11px] font-black">{dia}</span>
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody>
              {leanSectors.map((sector, sIdx) => (
                <tr key={sIdx} className="hover:bg-slate-50/50 transition-colors group border-b border-slate-200">
                  {/* CELDA ENSANCHADA, LETRA MÁS GRANDE (text-xs) Y SOMBRA FLOTANTE */}
                  <td className="p-1.5 sticky left-0 bg-white group-hover:bg-slate-50 z-10 align-top border-r border-slate-200 min-w-[220px] shadow-[2px_0_5px_rgba(0,0,0,0.05)]">
                    <div className="flex justify-between items-center h-full pt-1">
                      <input 
                        type="text" 
                        value={sector} 
                        onChange={(e) => handleEditSectorName(sector, e.target.value, sIdx)} 
                        className="w-full bg-transparent font-bold text-xs text-slate-800 border-none outline-none focus:bg-blue-50 focus:text-blue-800 rounded px-1.5 py-1 transition-colors"
                        title="Haz clic para editar el nombre del sector"
                      />
                      <button onClick={() => handleRemoveSector(sIdx, sector)} className="text-red-400 hover:text-red-600 hover:bg-red-50 rounded opacity-0 group-hover:opacity-100 font-black text-sm px-1.5 py-0.5 ml-1 transition-all">✕</button>
                    </div>
                  </td>
                                    
                  {leanDays.map((dia, dIdx) => {
                    const letra = getDiaLetraPizarra(dia);
                    if (letra === '') return null;
                    const isWeekend = letra === 'D';
                   const tareasHoy = leanData
                      .filter(t => t.sector === sector && (t.dia == dia || t.dia === `Día ${dia}`))
                      .map(tarea => {
                        // Pre-calculamos los datos pesados ANTES de enviarlos a la celda
                        let isPredecesoraBloqueada = false;
                        if (tarea.predecesora) {
                          const predTask = leanData.find(t => t.codigo === tarea.predecesora || t.tarea.toLowerCase() === tarea.predecesora.toLowerCase());
                          if (predTask && predTask.isLiberada === false && !predTask.isCompleted) {
                            isPredecesoraBloqueada = true;
                          }
                        }
                        const partidaPV = items?.find(p => p.item === tarea.codigo);
                        const nombre = partidaPV?.desc || partidaPV?.description || partidaPV?.name || tarea.tarea || 'Partida';
                        
                        return { ...tarea, isPredecesoraBloqueada, nombre };
                      });

                    return (
                      <CeldaLean 
                        key={dIdx}
                        sector={sector}
                        dia={dia}
                        tareasHoy={tareasHoy}
                        isWeekend={isWeekend}
                        onDragOver={handleDragOver}
                        onDrop={handleDrop}
                        onDragStartBoard={handleDragStartBoard}
                        onAbrirRestricciones={handleAbrirRestricciones}
                        onToggleCompleteTask={handleToggleCompleteTask}
                        onRemoveTask={handleRemoveTask}
                      />
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        
        <div className="p-1.5 bg-slate-50 border-t border-slate-200 flex justify-between items-center shrink-0">
          <button onClick={handleAddSector} className="bg-slate-800 hover:bg-slate-700 text-white font-bold text-[10px] px-2 py-1 rounded shadow-sm">+ Agregar Sector</button>
          <button onClick={handleClearLeanBoard} className="text-red-500 font-bold text-[9px] uppercase px-2 py-1 rounded hover:bg-red-50">Limpiar Pizarra</button>
        </div>
      </div>

      <div className="w-56 bg-white border border-slate-300 shadow-sm rounded flex flex-col overflow-hidden shrink-0">
        <div className="bg-slate-800 text-white p-2 text-[10px] font-black uppercase tracking-wider flex justify-between items-center">
          <span>📋 Banco PV</span>
          <span className="bg-slate-700 px-1.5 py-0.5 rounded border border-slate-600">{items?.length || 0}</span>
        </div>
        <div className="flex-1 overflow-y-auto p-1.5 flex flex-col gap-1.5 custom-scrollbar">
          {items?.filter(p => p.isIncluded !== false).map((partida, idx) => {
            const isTitle = !partida.price && !partida.pu && !partida.precio;
            if (isTitle) return <div key={idx} className="text-[8px] font-black text-slate-800 mt-1 bg-slate-100 p-1 rounded border-b border-slate-300 uppercase tracking-wider">{partida.item} {partida.desc}</div>;
            return (
              <div key={idx} draggable onDragStart={(e) => handleDragStartTray(e, partida)} className="bg-white border border-l-2 border-l-indigo-500 border-slate-200 p-1.5 rounded shadow-sm cursor-grab hover:bg-slate-50 transition-all">
                <span className="text-[8px] font-black text-indigo-600 block">{partida.item}</span>
                <p className="text-[9px] font-bold text-slate-700 leading-tight line-clamp-2 mt-0.5">{partida.desc || partida.name}</p>
              </div>
            );
          })}
        </div>
      </div>
    </div>

    {/* PANEL MS PROJECT INFERIOR (Reducido y Minimalista) */}
    <div className="bg-white border border-slate-300 rounded shadow-sm h-32 flex flex-col overflow-hidden shrink-0">
      <div className="bg-slate-700 text-white p-1.5 px-3 text-[10px] font-bold uppercase tracking-wider flex justify-between items-center">
        <span>🔍 Restricciones Semanales</span>
      </div>
      <div className="flex-1 overflow-auto custom-scrollbar">
        <table className="w-full text-left border-collapse whitespace-nowrap">
          <thead>
            <tr className="bg-slate-100 text-slate-600 text-[8px] font-black uppercase border-b border-slate-200 sticky top-0 z-10">
              <th className="p-1.5 border-r">Cód</th>
              <th className="p-1.5 border-r text-amber-600">🔗 Predecesora</th>
              <th className="p-1.5 border-r">Día</th>
              <th className="p-1.5 border-r text-center">Planos</th>
              <th className="p-1.5 border-r text-center">Mat.</th>
              <th className="p-1.5 border-r text-center">Permisos</th>
              <th className="p-1.5 border-r text-center">MO</th>
              <th className="p-1.5 border-r">Estado</th>
              <th className="p-1.5 border-r">Causa Bloqueo</th>
            </tr>
          </thead>
          <tbody className="text-[9px] font-medium text-slate-700">
            {leanData.length === 0 ? (
              <tr><td colSpan="9" className="p-4 text-center text-slate-400 italic">No hay partidas.</td></tr>
            ) : (
              leanData.map(t => {
                const isSelfLiberada = t.isLiberada !== false;
                const isDone = t.isCompleted;
                const predTask = t.predecesora ? leanData.find(x => x.codigo === t.predecesora || x.tarea.toLowerCase() === t.predecesora.toLowerCase()) : null;
                const isPredecesoraBloqueada = predTask && predTask.isLiberada === false && !predTask.isCompleted;
                const isLiberadaEfectiva = isSelfLiberada && !isPredecesoraBloqueada;

                return (
                  <tr key={t.id} className={`border-b border-slate-100 ${isDone ? 'bg-emerald-50/50 opacity-70' : (!isLiberadaEfectiva ? 'bg-red-50/50' : 'hover:bg-slate-50')}`}>
                    <td className="p-1.5 border-r font-mono font-bold text-indigo-600">{t.codigo || '-'}</td>
                    <td className="p-1.5 border-r font-black text-amber-600">{t.predecesora || '-'}</td>
                    <td className="p-1.5 border-r font-bold text-slate-600">{t.dia}</td>
                    <td className={`p-1.5 border-r text-center font-black ${t.planosOk !== false ? 'text-emerald-600' : 'text-red-500'}`}>{t.planosOk !== false ? '🟢' : '❌'}</td>
                    <td className={`p-1.5 border-r text-center font-black ${t.materialesOk !== false ? 'text-emerald-600' : 'text-red-500'}`}>{t.materialesOk !== false ? '🟢' : '❌'}</td>
                    <td className={`p-1.5 border-r text-center font-black ${t.permisosOk !== false ? 'text-emerald-600' : 'text-red-500'}`}>{t.permisosOk !== false ? '🟢' : '❌'}</td>
                    <td className={`p-1.5 border-r text-center font-black ${t.operariosOk !== false ? 'text-emerald-600' : 'text-red-500'}`}>{t.operariosOk !== false ? '🟢' : '❌'}</td>
                    <td className="p-1.5 border-r">
                      {isDone ? (
                         <span className="px-1 py-0.5 rounded text-[7px] font-black bg-emerald-600 text-white">EJECUTADO</span>
                      ) : (
                         <span className={`px-1 py-0.5 rounded text-[7px] font-black ${isLiberadaEfectiva ? 'bg-emerald-100 text-emerald-800' : (isPredecesoraBloqueada ? 'bg-amber-100 text-amber-800' : 'bg-red-100 text-red-800')}`}>
                           {isLiberadaEfectiva ? 'LIBERADO' : (isPredecesoraBloqueada ? 'BLOQUEO EN CADENA' : 'RESTRINGIDO')}
                         </span>
                      )}
                    </td>
                    <td className="p-1.5 border-r truncate max-w-[150px] font-semibold text-slate-600 italic">
                      {isDone ? 'Tarea finalizada' : (isLiberadaEfectiva ? '-' : (isPredecesoraBloqueada ? `🔒 Esperando a: ${t.predecesora}` : t.motivo))}
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>
    </div>

  </div>
)}

            {/* CONTENIDO VISTA B: REPORTE ANALÍTICO PPC COMPLETO (RECURSOS + CAUSAS) */}
            {leanView === 'ppc' && (() => {
              const totalTareas = leanData.length;
              const tareasCumplidas = leanData.filter(t => t.metradoPlan > 0 && t.metradoReal >= t.metradoPlan).length;
              const ppcSemanal = totalTareas > 0 ? ((tareasCumplidas / totalTareas) * 100).toFixed(0) : 0;

              // 1. Función nativa INTELIGENTE para exportar la tabla a Excel (Lee inputs)
              const exportarTablaExcel = () => {
                const table = document.getElementById('tabla-ppc-campo');
                if (!table) { 
  setErrorMessage("⚠️ No se encontró la tabla para exportar."); 
  setTimeout(() => setErrorMessage(null), 3000);
  return; 
}

                // A. Clonamos la tabla para no dañar tu pantalla visual
                const tableClone = table.cloneNode(true);

                // B. Buscamos todas las cajitas originales y las clonadas
                const originalInputs = table.querySelectorAll('input, select, textarea');
                const clonedInputs = tableClone.querySelectorAll('input, select, textarea');

                // C. Reemplazamos las cajitas por texto plano para que Excel lo entienda
                originalInputs.forEach((input, index) => {
                  let valor = '';
                  if (input.tagName === 'SELECT') {
                    // Si es una lista desplegable, sacamos el texto seleccionado
                    valor = input.options[input.selectedIndex]?.text || '';
                  } else {
                    // Si es un input normal, sacamos el número o texto
                    valor = input.value || '';
                  }
                  
                  // Cambiamos el input HTML por el texto puro
                  const textNode = document.createTextNode(valor);
                  if (clonedInputs[index] && clonedInputs[index].parentNode) {
                     clonedInputs[index].parentNode.replaceChild(textNode, clonedInputs[index]);
                  }
                });

                // D. Generamos el Excel con la tabla clonada y limpia
                const html = `
                  <html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
                  <head><meta charset="utf-8"><style>th, td { border: 1px solid #ccc; padding: 6px; text-align: center; font-family: Arial; font-size: 11px; }</style></head><body>
                    ${tableClone.outerHTML}
                  </body></html>
                `;
                const blob = new Blob([html], { type: 'application/vnd.ms-excel' });
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = 'Reporte_Campo_PPC.xls';
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
              };

              return (
                <div className="flex-1 p-3 bg-slate-100 flex flex-col overflow-auto gap-3">
                  
                  {/* --- NUEVA CABECERA CON BOTONES EXCEL Y PDF --- */}
                  <div className="flex flex-col sm:flex-row justify-between items-center bg-white p-3 border border-slate-300 shadow-sm rounded shrink-0 no-print">
                    <div>
                      <h3 className="text-sm font-black text-slate-800 uppercase tracking-tight">Reporte Analítico PPC (Control de Campo)</h3>
                      <p className="text-[10px] text-slate-500 font-medium">Registro diario de metrados, recursos y causas de incumplimiento.</p>
                    </div>
                    <div className="flex space-x-2 mt-2 sm:mt-0">
                      <button onClick={() => window.print()} className="flex items-center justify-center space-x-1.5 px-3 py-1.5 border border-slate-400 rounded bg-white text-xs font-bold text-slate-700 hover:bg-slate-50 transition-colors shadow-sm">
                        <span>📄 PDF</span>
                      </button>
                      <button onClick={exportarTablaExcel} className="flex items-center justify-center space-x-1.5 px-3 py-1.5 bg-[#137333] border border-[#137333] rounded text-xs font-bold text-white hover:bg-[#0d5224] transition-colors shadow-sm">
                        <span>📊 Excel</span>
                      </button>
                    </div>
                  </div>

                  {/* Tarjetas de Indicadores */}
                  <div className="grid grid-cols-3 gap-4">
                    <div className="bg-white p-3 border border-slate-300 shadow-sm rounded flex justify-between items-center">
                      <div><div className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Actividades Programadas</div><div className="text-xl font-black text-slate-800 mt-0.5">{totalTareas} promesas</div></div>
                      <span className="text-xl">📋</span>
                    </div>
                    <div className="bg-white p-3 border border-slate-300 shadow-sm rounded flex justify-between items-center">
                      <div><div className="text-[10px] font-bold text-slate-500 uppercase tracking-wider">Actividades Completadas</div><div className="text-xl font-black text-emerald-600 mt-0.5">{tareasCumplidas} exitosas</div></div>
                      <span className="text-xl">✅</span>
                    </div>
                    <div className="bg-white p-3 border border-emerald-300 bg-emerald-50 shadow-sm rounded flex justify-between items-center">
                      <div><div className="text-[10px] font-bold text-emerald-700 uppercase tracking-wider">PPC Semanal</div><div className="text-2xl font-black text-emerald-800 mt-0.5">{ppcSemanal}%</div></div>
                      <div className="text-right"><span className="text-[9px] font-bold bg-emerald-200 text-emerald-800 px-1.5 py-0.5 rounded">Métrica Lean</span></div>
                    </div>
                  </div>

                  {/* Tabla Analítica Completa */}
                  <div className="bg-white border border-slate-300 rounded shadow-sm overflow-hidden flex-1 flex flex-col">
                    <div className="overflow-x-auto flex-1">
                      <table id="tabla-ppc-campo" className="w-full border-collapse text-left whitespace-nowrap min-w-[1200px]">
                        <thead>
                          <tr className="bg-slate-700 text-white text-[10px] font-bold uppercase tracking-wider">
                            <th className="p-2 border border-slate-600 sticky left-0 bg-slate-700 z-10">EDT</th>
                            <th className="p-2 border border-slate-600 w-48 sticky left-12 bg-slate-700 z-10 shadow-[2px_0_5px_rgba(0,0,0,0.1)]">Nombre de Tarea</th>
                            <th className="p-2 border border-slate-600 text-center">Und</th>
                            <th className="p-2 border border-slate-600 text-center">Met. Total</th>
                            <th className="p-2 border border-slate-600 text-center bg-blue-800">Ratio HH</th>
                            <th className="p-2 border border-slate-600 text-center bg-blue-900">Trabajo (HH)</th>
                            <th className="p-2 border border-slate-600">Sector</th>
                            <th className="p-2 border border-slate-600 text-center">Día</th>
                            <th className="p-2 border border-slate-600 text-center bg-slate-600">Met. Plan</th>
                            <th className="p-2 border border-slate-600 text-center bg-slate-600">Met. Real</th>
                            <th className="p-2 border border-slate-600 text-center bg-emerald-700">MO (S/)</th>
                            <th className="p-2 border border-slate-600 text-center bg-emerald-800">Equipos (S/)</th>
                            <th className="p-2 border border-slate-600 text-center bg-slate-800">Cumplió</th>
                            <th className="p-2 border border-slate-600 text-center w-20">Tipo Causa</th>
                            <th className="p-2 border border-slate-600 w-48 text-center">Comentario (Causa)</th>
                            <th className="p-2 border border-slate-600 w-48 text-center">Medida Correctiva</th>
                          </tr>
                        </thead>
                        <tbody className="text-[11px]">
                          {leanData.length === 0 ? (
                            <tr><td colSpan="16" className="p-8 text-center text-slate-400 font-medium italic bg-slate-50">Arrastra partidas a la pizarra para ver el reporte...</td></tr>
                          ) : (
                            leanData.map((item) => {
                             const cumple = item.metradoPlan > 0 && item.metradoReal >= item.metradoPlan;
                             const trabajoHH = ((item.metradoPlan || 0) * (item.ratioHH || 0)).toFixed(2);

                              return (
                                <tr key={item.id} className="border-b border-slate-200 hover:bg-slate-50 transition-colors">
  <td className="p-2 font-black text-slate-600 sticky left-0 bg-white z-10">{item.codigo}</td>
  <td className="p-2 font-bold text-slate-800 truncate max-w-[200px] sticky left-12 bg-white z-10 shadow-[2px_0_5px_rgba(0,0,0,0.05)]" title={item.tarea}>{item.tarea}</td>
  <td className="p-2 text-center font-bold text-slate-500">{item.unidad}</td>
  <td className="p-2 text-center font-medium text-slate-500 bg-slate-50">{item.metradoTotal}</td>

  <td className="p-1 bg-blue-50">
    <input key={`ratio-${item.id}-${item.ratioHH}`} type="number" step="any" defaultValue={item.ratioHH || ''} placeholder="0.00" onBlur={(e) => handleUpdatePpcField(item.id, 'ratioHH', parseFloat(e.target.value) || 0)} className="w-16 p-1 border border-blue-200 rounded text-[11px] text-center font-bold outline-none focus:border-blue-500" />
  </td>
  <td className="p-2 text-center font-black text-blue-700 bg-blue-100 border-r border-blue-200">
      {((item.metradoPlan || 0) * (item.ratioHH || 0)).toFixed(2)} HH
  </td>

  <td className="p-2 text-slate-600 font-medium">{item.sector}</td>
  <td className="p-2 text-center font-bold text-slate-700">{item.dia}</td>

  <td className="p-1 bg-slate-50">
    <input key={`mplan-${item.id}-${item.metradoPlan}`} type="number" defaultValue={item.metradoPlan || ''} placeholder="0" onBlur={(e) => handleUpdatePpcField(item.id, 'metradoPlan', parseFloat(e.target.value) || 0)} className="w-16 p-1 border border-slate-300 rounded text-[11px] text-center font-bold outline-none focus:border-slate-500 bg-yellow-50" />
  </td>
  <td className="p-1 bg-slate-50">
    <input key={`mreal-${item.id}-${item.metradoReal}`} type="number" defaultValue={item.metradoReal || ''} placeholder="0" onBlur={(e) => handleUpdatePpcField(item.id, 'metradoReal', parseFloat(e.target.value) || 0)} className="w-16 p-1 border border-slate-300 rounded text-[11px] text-center font-bold outline-none focus:border-slate-500" />
  </td>

  <td className="p-1 bg-slate-50 border-r border-slate-200">
    <input key={`mo-${item.id}-${item.costoMO}`} type="number" step="any" min="0" placeholder="0.00" defaultValue={item.costoMO || ''} onBlur={(e) => handleUpdatePpcField(item.id, 'costoMO', parseFloat(e.target.value))} className="w-full h-full p-1 text-center outline-none bg-transparent hover:bg-white focus:bg-emerald-50 font-mono text-emerald-700 font-bold" />
  </td>
  <td className="p-1 bg-slate-50 border-r border-slate-200">
    <input key={`eq-${item.id}-${item.costoEQ}`} type="number" step="any" min="0" placeholder="0.00" defaultValue={item.costoEQ || ''} onBlur={(e) => handleUpdatePpcField(item.id, 'costoEQ', parseFloat(e.target.value))} className="w-full h-full p-1 text-center outline-none bg-transparent hover:bg-white focus:bg-emerald-50 font-mono text-emerald-700 font-bold" />
  </td>

  <td className="p-2 text-center font-black">
    {(item.metradoPlan || 0) === 0 ? <span className="text-slate-400 text-[9px] italic">-</span> : (item.metradoReal || 0) >= (item.metradoPlan || 0) ? <span className="bg-emerald-100 text-emerald-800 px-2 py-0.5 rounded text-[9px]">SÍ</span> : <span className="bg-red-100 text-red-800 px-2 py-0.5 rounded text-[9px]">NO</span>}
  </td>

  <td className="p-1">
    <select disabled={(item.metradoReal || 0) >= (item.metradoPlan || 0) || (item.metradoPlan || 0) === 0} defaultValue={item.tipoCausa || ''} onBlur={(e) => handleUpdatePpcField(item.id, 'tipoCausa', e.target.value)} className="w-full min-w-[70px] p-1 border border-slate-300 rounded text-[10px] outline-none disabled:bg-slate-100 disabled:text-slate-400 font-bold">
      <option value="">-</option>
      <option value="EQ">EQ</option>
      <option value="MAT">MAT</option>
      <option value="PER">PER</option>
      <option value="SU">SU</option>
      <option value="CL">CL</option>
      <option value="ING">ING</option>
    </select>
  </td>
  <td className="p-1">
    <input type="text" disabled={(item.metradoReal || 0) >= (item.metradoPlan || 0) || (item.metradoPlan || 0) === 0} defaultValue={item.comentarioCausa || ''} onBlur={(e) => handleUpdatePpcField(item.id, 'comentarioCausa', e.target.value)} className="w-full min-w-[150px] p-1 border border-slate-300 rounded text-[10px] outline-none focus:border-blue-500 disabled:bg-slate-100 disabled:italic text-slate-700" />
  </td>
  <td className="p-1">
    <input type="text" disabled={(item.metradoReal || 0) >= (item.metradoPlan || 0) || (item.metradoPlan || 0) === 0} defaultValue={item.medidaCorrectiva || ''} onBlur={(e) => handleUpdatePpcField(item.id, 'medidaCorrectiva', e.target.value)} className="w-full min-w-[150px] p-1 border border-slate-300 rounded text-[10px] outline-none focus:border-blue-500 disabled:bg-slate-100 disabled:italic text-slate-700" />
  </td>
</tr>
                              );
                            })
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              );
            })()}

          </div>
        )}
      
      {/* === MÓDULO 7.5: COMPARADOR DE OBRAS (TABLERO EVM COMPLETO) === */}
        {activeTab === 'compare' && (
          <div className="flex-1 overflow-y-auto bg-[#f8fafc] p-4 lg:p-8 custom-scrollbar animate-in fade-in duration-200">
            <div className="max-w-5xl mx-auto space-y-6">
              
              <div className="bg-white p-6 rounded-sm shadow-sm border border-slate-200">
                <h2 className="text-xl font-bold text-slate-800 uppercase tracking-wide flex items-center mb-6">
                  <GitCompare className="mr-2 text-[#005a9e]" /> Tablero de Control de Escenarios (EVM)
                </h2>
                
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  {/* PANEL OBRA A */}
                  <div className="border border-slate-300 rounded-md p-4 flex flex-col justify-center relative bg-blue-50/50">
                    <h3 className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-2">Escenario A (Referencia)</h3>
                    {compareA === 'current' ? (
                      <div className="text-center py-4">
                        <p className="text-sm font-bold text-blue-700 uppercase mb-1">✅ Obra Actual en Pantalla</p>
                        <p className="text-xs text-slate-600 mb-1">{projectConfig?.name || 'Proyecto Actual'}</p>
                        <button onClick={() => setCompareA(null)} className="mt-2 text-[10px] bg-white border border-slate-300 px-3 py-1 rounded hover:bg-slate-100 transition-colors shadow-sm">Comparar dos archivos JSON distintos</button>
                      </div>
                    ) : (
                      <div className="flex flex-col items-center justify-center py-2 relative">
                        <UploadCloud size={24} className={compareA ? 'text-blue-500 mb-2' : 'text-slate-400 mb-2'} />
                        <span className="text-xs font-bold text-slate-700 text-center">Cargar Respaldo A (.json)</span>
                        <input type="file" accept=".evm,.json" onChange={(e) => handleLoadCompare(e, setCompareA)} className="absolute inset-0 w-full h-full opacity-0 cursor-pointer" />
                        {compareA && <p className="text-[10px] text-blue-700 mt-2 font-bold uppercase truncate px-2">✅ {compareA.projectConfig?.name || 'Archivo A'}</p>}
                        <button onClick={() => setCompareA('current')} className="mt-3 text-[10px] text-blue-600 underline">Volver a usar Obra Actual</button>
                      </div>
                    )}
                  </div>

                  {/* PANEL OBRA B */}
                  <div className="border border-slate-300 rounded-md p-4 flex flex-col justify-center relative bg-orange-50/50">
                    <h3 className="text-[10px] font-bold text-slate-500 uppercase tracking-wider mb-2">Escenario B (Comparativa)</h3>
                    <div className="flex flex-col items-center justify-center py-2 relative">
                      <UploadCloud size={24} className={compareB ? 'text-orange-500 mb-2' : 'text-slate-400 mb-2'} />
                      <span className="text-xs font-bold text-slate-700 text-center">{compareB ? 'Cambiar archivo B' : 'Cargar Respaldo B (.json)'}</span>
                      <input type="file" accept=".evm,.json" onChange={(e) => handleLoadCompare(e, setCompareB)} className="absolute inset-0 w-full h-full opacity-0 cursor-pointer" />
                      {compareB && <p className="text-[10px] text-orange-700 mt-2 font-bold uppercase truncate px-2">✅ {compareB.projectConfig?.name || 'Archivo B'}</p>}
                    </div>
                  </div>
                </div>
              </div>

              {/* --- ZONA DE ANÁLISIS EJECUTIVO --- */}
              {compareA && compareB && (() => {
                const getExecutiveMetrics = (source) => {
                  let dataName = source === 'current' ? (projectConfig?.name || 'Proyecto Actual') : (source.projectConfig?.name || 'Obra Importada');
                  let dataClient = source === 'current' ? (projectConfig?.client || 'Sin Cliente Registrado') : (source.projectConfig?.client || 'Sin Cliente Registrado');
                  let dataItems = source === 'current' ? items : (source.items || []);
                  
                  let pv = 0, ev = 0, ac = 0;
                  const cleanNum = (val) => parseFloat(String(val).replace(/[^0-9.-]+/g, "")) || 0;

                  (dataItems || []).forEach(item => {
                    if (item.type === 'wbs' || item.type === 'title' || item.isIncluded === false) return;
                    
                    const metrado = cleanNum(item.qty);
                    const precio = cleanNum(item.price);
                    
                    // PV
                    const itemPV = (metrado * precio) || 0;
                    pv += itemPV;
                    
                    // EV Y AC (Lógica de Extracción Exacta para 'execM' y 'acM')
                    let totalEjecutado = 0;
                    let itemAC = 0;

                    Object.keys(item).forEach(key => {
                      // Sumar todos los meses ejecutados (execM1, execM2...)
                      if (key.startsWith('execM')) {
                        totalEjecutado += cleanNum(item[key]);
                      }
                      // Sumar todos los costos reales (acM1, acM2...)
                      if (key.startsWith('acM')) {
                        const g = item[key];
                        if (g && typeof g === 'object') {
                          itemAC += cleanNum(g.mo) + cleanNum(g.mat) + cleanNum(g.eq) + cleanNum(g.sub) + cleanNum(g.ot) + cleanNum(g.total);
                        } else {
                          itemAC += cleanNum(g);
                        }
                      }
                    });

                    // Cálculo del EV multiplicando el metrado ejecutado total por el precio unitario
                    let itemEV = totalEjecutado * precio;

                    // Fallbacks por si la partida no usa execM (ej. partidas globales o de otro tipo)
                    if (itemEV === 0 && totalEjecutado === 0) {
                      let avanceVal = cleanNum(item.progress) || cleanNum(item.avance) || 0;
                      let factor = avanceVal > 1 ? avanceVal / 100 : avanceVal;
                      itemEV = itemPV * factor;
                    }
                    if (itemAC === 0) {
                      itemAC += cleanNum(item.ac) || cleanNum(item.costoReal);
                    }

                    ev += itemEV;
                    ac += itemAC;
                  });

                  // Extracción desde Totales si todo lo anterior es 0 (Seguridad)
                  if (source !== 'current' && source.evmData?.totals) {
                    if (pv === 0) pv = cleanNum(source.evmData.totals.pv);
                    if (ev === 0) ev = cleanNum(source.evmData.totals.ev);
                    if (ac === 0) ac = cleanNum(source.evmData.totals.ac);
                  }

                  return {
                    name: dataName,
                    client: dataClient,
                    pv, ev, ac,
                    pct: pv > 0 ? (ev / pv) * 100 : 0,
                    spi: pv > 0 ? (ev / pv) : 1,
                    cpi: ac > 0 ? (ev / ac) : 1
                  };
                };

                const mA = getExecutiveMetrics(compareA);
                const mB = getExecutiveMetrics(compareB);
                const nameA = mA.name;
                const nameB = mB.name === mA.name ? `${mB.name} (B)` : mB.name;

                const chartData = [
                  { metric: 'BAC (Presupuesto Base)', [nameA]: mA.pv, [nameB]: mB.pv },
                  { metric: 'EV (Valor Ganado)', [nameA]: mA.ev, [nameB]: mB.ev },
                  { metric: 'AC (Costo Real)', [nameA]: mA.ac, [nameB]: mB.ac }
                ];

                const formatMoney = (val) => `S/ ${Number(val).toLocaleString('es-PE', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;

                return (
                  <div className="space-y-6 animate-in slide-in-from-bottom-4 duration-500">
                    
                    {/* Gráfico Visual */}
                    <div className="bg-white p-6 rounded-sm shadow-sm border border-slate-200">
                      <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider mb-6 text-center">Gráfico de Dinero EVM</h3>
                      <div className="w-full h-[280px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={chartData} margin={{ top: 20, right: 30, left: 20, bottom: 5 }}>
                            <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#e2e8f0" />
                            <XAxis dataKey="metric" tick={{fontSize: 11, fill: '#475569', fontWeight: 'bold'}} axisLine={false} tickLine={false} />
                            <YAxis tickFormatter={(val) => `S/ ${(val/1000).toFixed(0)}k`} tick={{fontSize: 11, fill: '#64748b'}} axisLine={false} tickLine={false} />
                            <Tooltip cursor={{fill: '#f8fafc'}} contentStyle={{ borderRadius: '8px', border: 'none', boxShadow: '0 4px 6px -1px rgb(0 0 0 / 0.1)', fontSize: '12px' }} formatter={(value) => [formatMoney(value), 'Monto']} />
                            <Legend wrapperStyle={{ paddingTop: '10px', fontSize: '12px' }} />
                            <Bar dataKey={nameA} fill="#3b82f6" radius={[4, 4, 0, 0]} maxBarSize={60} minPointSize={5} />
                            <Bar dataKey={nameB} fill="#f97316" radius={[4, 4, 0, 0]} maxBarSize={60} minPointSize={5} />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    </div>

                    {/* Tabla EVM Completa y Directa */}
                    <div className="bg-white p-6 rounded-sm shadow-sm border border-slate-200">
                      <h3 className="text-xs font-bold text-slate-800 uppercase tracking-wider mb-4 border-b border-slate-200 pb-2 flex items-center">
                        <ListChecks size={16} className="mr-2 text-slate-500"/> Reporte Exacto EVM
                      </h3>
                      <div className="overflow-x-auto">
                        <table className="w-full text-left text-[11px] text-slate-600">
                          <thead>
                            <tr className="bg-slate-50 border-b border-slate-200 text-slate-500 uppercase">
                              <th className="p-3 font-bold w-1/3">Parámetro</th>
                              <th className="p-3 font-bold text-blue-700 w-1/3">ESCENARIO A</th>
                              <th className="p-3 font-bold text-orange-700 w-1/3">ESCENARIO B</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            
                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><Briefcase size={14} className="mr-2 text-slate-400"/> Nombre del Proyecto</td>
                              <td className="p-3 font-bold text-slate-800 uppercase">{mA.name}</td>
                              <td className="p-3 font-bold text-slate-800 uppercase">{mB.name}</td>
                            </tr>

                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><Layers size={14} className="mr-2 text-slate-400"/> Cliente Registrado</td>
                              <td className="p-3 text-slate-700">{mA.client}</td>
                              <td className="p-3 text-slate-700">{mB.client}</td>
                            </tr>

                            <tr className="bg-slate-50">
                              <td colSpan="3" className="p-2 font-bold text-slate-500 uppercase text-[10px] text-center border-y border-slate-200">Métricas Financieras y Físicas</td>
                            </tr>

                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><Wallet size={14} className="mr-2 text-slate-400"/> BAC (Presupuesto Base)</td>
                              <td className="p-3 font-mono font-bold text-slate-800">{formatMoney(mA.pv)}</td>
                              <td className="p-3 font-mono font-bold text-slate-800">{formatMoney(mB.pv)}</td>
                            </tr>
                            
                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><Activity size={14} className="mr-2 text-slate-400"/> Avance Físico %</td>
                              <td className="p-3 font-mono text-blue-600 font-bold">{mA.pct.toFixed(2)}%</td>
                              <td className="p-3 font-mono text-orange-600 font-bold">{mB.pct.toFixed(2)}%</td>
                            </tr>

                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><CheckSquare size={14} className="mr-2 text-slate-400"/> EV (Valor Ganado)</td>
                              <td className="p-3 font-mono text-slate-700">{formatMoney(mA.ev)}</td>
                              <td className="p-3 font-mono text-slate-700">{formatMoney(mB.ev)}</td>
                            </tr>

                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><MinusCircle size={14} className="mr-2 text-slate-400"/> AC (Costo Real)</td>
                              <td className="p-3 font-mono text-slate-700">{formatMoney(mA.ac)}</td>
                              <td className="p-3 font-mono text-slate-700">{formatMoney(mB.ac)}</td>
                            </tr>

                            <tr className="bg-slate-50">
                              <td colSpan="3" className="p-2 font-bold text-slate-500 uppercase text-[10px] text-center border-y border-slate-200">Índices de Eficiencia</td>
                            </tr>

                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><CalendarDays size={14} className="mr-2 text-slate-400"/> SPI (Índice de Cronograma)</td>
                              <td className="p-3 font-mono font-bold">
                                <span className={mA.spi < 1 ? 'text-red-600' : 'text-green-600'}>{mA.spi.toFixed(2)}</span>
                              </td>
                              <td className="p-3 font-mono font-bold">
                                <span className={mB.spi < 1 ? 'text-red-600' : 'text-green-600'}>{mB.spi.toFixed(2)}</span>
                              </td>
                            </tr>

                            <tr className="hover:bg-slate-50">
                              <td className="p-3 font-bold text-slate-800 flex items-center"><TrendingUp size={14} className="mr-2 text-slate-400"/> CPI (Índice de Costos)</td>
                              <td className="p-3 font-mono font-bold">
                                <span className={mA.cpi < 1 ? 'text-red-600' : 'text-green-600'}>{mA.cpi.toFixed(2)}</span>
                              </td>
                              <td className="p-3 font-mono font-bold">
                                <span className={mB.cpi < 1 ? 'text-red-600' : 'text-green-600'}>{mB.cpi.toFixed(2)}</span>
                              </td>
                            </tr>

                          </tbody>
                        </table>
                      </div>
                    </div>

                  </div>
                );
              })()}
            </div>
          </div>
        )}
       {/* === MÓDULO 7.8: CONTROL DE CALIDAD E INSPECCIONES (Completo) === */}
        {activeTab === 'quality' && (() => {
          
          // --- 1. MOTOR DE EXTRACCIÓN DE DATOS REALES ---
          const cleanNum = (val) => parseFloat(String(val).replace(/[^0-9.-]+/g, "")) || 0;
          
          let tTotal = 0, tFin = 0, tProg = 0, tNue = 0;
          let acMO = 0, acMAT = 0, acSUB = 0, acEQ = 0, pvTotal = 0;
          let listaPartidasActivas = [];

          (items || []).forEach(item => {
            if (item.type === 'wbs' || item.type === 'title' || item.isIncluded === false) return;
            
            tTotal++;
            const metrado = cleanNum(item.qty) || cleanNum(item.metrado);
            const precio = cleanNum(item.price) || cleanNum(item.precio);
            pvTotal += (metrado * precio);

            let itemEjecutado = 0;
            let iMO = 0, iMAT = 0, iSUB = 0, iEQ = 0;

            Object.keys(item).forEach(key => {
              if (key.startsWith('execM')) itemEjecutado += cleanNum(item[key]);
              if (key.startsWith('acM') && typeof item[key] === 'object') {
                iMO += cleanNum(item[key].mo); iMAT += cleanNum(item[key].mat);
                iSUB += cleanNum(item[key].sub); iEQ += cleanNum(item[key].eq);
              }
            });

            acMO += iMO; acMAT += iMAT; acSUB += iSUB; acEQ += iEQ;

            let pct = 0;
            if (metrado > 0) pct = itemEjecutado / metrado;
            else {
              let avanceDirecto = cleanNum(item.progress) || cleanNum(item.avance) || 0;
              pct = avanceDirecto > 1 ? avanceDirecto / 100 : avanceDirecto;
            }

            if (pct >= 1) tFin++;
            else if (pct > 0) tProg++;
            else tNue++;

            if (pct > 0 && pct < 1) {
              listaPartidasActivas.push({
                nombre: item.desc || item.partida || 'Partida en ejecución',
                fecha: item.startDate || 'Pendiente',
                estado: 'En ejecución',
                avance: `${(pct * 100).toFixed(1)}%`
              });
            }
          });

          // --- 2. PREPARACIÓN DE DATOS PARA GRÁFICAS ---
          const kpis = { 
            total: tTotal, pendientes: tTotal - tFin, finalizadas: tFin, 
            avance: tTotal > 0 ? ((tFin / tTotal) * 100).toFixed(1) : 0, 
            estado: tProg > 0 ? 'En Proceso' : (tFin > 0 ? 'Finalizado' : 'Sin Iniciar') 
          };
          
          const tareasData = [
            { name: 'Nueva', value: tNue, color: '#94a3b8' },
            { name: 'En progreso', value: tProg, color: '#22c55e' },
            { name: 'Finalizada', value: tFin, color: '#ef4444' }
          ].filter(d => d.value > 0);

          const buildChart = (tipoFiltro, estadosConfig) => {
            const dataFiltrada = qcItems.filter(i => i.tipo === tipoFiltro);
            if (dataFiltrada.length === 0) return [{ name: 'Sin Registros', value: 1, color: '#e2e8f0' }];
            return estadosConfig.map(est => ({
              name: est.name,
              value: dataFiltrada.filter(i => i.estado === est.name).length,
              color: est.color
            })).filter(d => d.value > 0);
          };

          const inspeccionesData = buildChart('Inspección', [
            { name: 'Pendiente', color: '#22c55e' }, { name: 'En revisión', color: '#6366f1' }, { name: 'Finalizado', color: '#f59e0b' }, { name: 'Aprobado', color: '#3b82f6' }
          ]);
          const punchListData = buildChart('Lista de Pendientes', [
            { name: 'Pendiente', color: '#22c55e' }, { name: 'En revisión', color: '#6366f1' }, { name: 'Finalizado', color: '#94a3b8' }
          ]);
          const submittalsData = buildChart('Submittal', [
            { name: 'Pendiente', color: '#22c55e' }, { name: 'En revisión', color: '#eab308' }, { name: 'Rechazado', color: '#ef4444' }, { name: 'Aprobado', color: '#3b82f6' }
          ]);

          const gastosContratadosData = [
            { name: 'Gasto Real (AC)', ManoDeObra: acMO, Materiales: acMAT, Subcontratos: acSUB, Equipos: acEQ },
            { name: 'Presupuesto Base', TotalPPTO: pvTotal }
          ];

          const distribucionGastosData = [
            { name: 'Mano de Obra', value: acMO, color: '#8b5cf6' }, { name: 'Materiales', value: acMAT, color: '#d946ef' },
            { name: 'Subcontratos', value: acSUB, color: '#9f1239' }, { name: 'Equipos', value: acEQ, color: '#f59e0b' }
          ].filter(d => d.value > 0);

          const formatMoney = (val) => `S/ ${Number(val).toLocaleString('es-PE', { minimumFractionDigits: 0, maximumFractionDigits: 0 })}`;

          return (
            <div className="flex-1 overflow-y-auto bg-[#f4f7f6] p-4 lg:p-8 custom-scrollbar animate-in fade-in duration-200">
              <div className="max-w-7xl mx-auto space-y-6">
                
                {/* 1. BARRA SUPERIOR DE KPIs */}
                <div className="bg-white p-4 rounded-lg shadow-sm border border-slate-200 flex flex-wrap gap-4 justify-between items-center">
                  <div className="flex items-center space-x-4 border-r border-slate-200 pr-6">
                    <div>
                      <p className="text-[10px] text-slate-500 font-bold uppercase">Proyecto Actual</p>
                      <p className="text-xs font-bold text-slate-800 uppercase">{projectConfig?.name || 'Obra Sin Nombre'}</p>
                    </div>
                  </div>
                  <div className="flex flex-1 justify-between items-center text-center">
                    <div><p className="text-[10px] text-slate-500 font-bold uppercase">Total Partidas</p><p className="text-xl font-black text-slate-800">{kpis.total}</p></div>
                    <div><p className="text-[10px] text-slate-500 font-bold uppercase">Partidas Pendientes</p><p className="text-xl font-black text-slate-800">{kpis.pendientes}</p></div>
                    <div><p className="text-[10px] text-slate-500 font-bold uppercase">Partidas Finalizadas</p><p className="text-xl font-black text-slate-800">{kpis.finalizadas}</p></div>
                    <div><p className="text-[10px] text-slate-500 font-bold uppercase">% Tareas Terminadas</p><p className="text-xl font-black text-slate-800">{kpis.avance}%</p></div>
                    <div><p className="text-[10px] text-slate-500 font-bold uppercase">Status General</p><p className="text-xl font-black text-slate-800">{kpis.estado}</p></div>
                  </div>
                </div>

                {/* 2. FORMULARIO INTERACTIVO */}
                <div className="bg-white p-5 rounded-lg shadow-sm border border-blue-200">
                  <h3 className="text-xs font-bold text-blue-800 uppercase mb-4 flex items-center">
                    <PlusCircle className="mr-2" size={16} /> Crear Nuevo Registro de Calidad
                  </h3>
                  <form onSubmit={(e) => {
                    e.preventDefault();
                    const fd = new FormData(e.target);
                    const newItem = {
                      id: Date.now(),
                      tipo: fd.get('tipo'),
                      estado: fd.get('estado'),
                      desc: fd.get('desc'),
                      resp: fd.get('resp'),
                      fecha: new Date().toLocaleDateString('es-PE')
                    };
                    setQcItems([...qcItems, newItem]);
                    e.target.reset();
                  }} className="grid grid-cols-1 md:grid-cols-6 gap-3 items-end">
                    
                    <div className="md:col-span-1">
                      <label className="text-[10px] font-bold text-slate-500 uppercase">Categoría</label>
                      <select name="tipo" className="w-full text-xs p-2 border border-slate-300 rounded focus:border-blue-500 outline-none">
                        <option value="Inspección">Inspección</option>
                        <option value="Lista de Pendientes">Lista de Pendientes</option>
                        <option value="Submittal">Submittal</option>
                      </select>
                    </div>

                    <div className="md:col-span-2">
                      <label className="text-[10px] font-bold text-slate-500 uppercase">Descripción de la Tarea / Falla</label>
                      <input name="desc" required placeholder="Ej: Revisión de Acero en Zapata Z-1" className="w-full text-xs p-2 border border-slate-300 rounded focus:border-blue-500 outline-none" />
                    </div>

                    <div className="md:col-span-1">
                      <label className="text-[10px] font-bold text-slate-500 uppercase">Estado Inicial</label>
                      <select name="estado" className="w-full text-xs p-2 border border-slate-300 rounded focus:border-blue-500 outline-none">
                        <option value="Pendiente">Pendiente</option>
                        <option value="En revisión">En revisión</option>
                        <option value="Finalizado">Finalizado</option>
                        <option value="Aprobado">Aprobado</option>
                        <option value="Rechazado">Rechazado</option>
                      </select>
                    </div>

                    <div className="md:col-span-1">
                      <label className="text-[10px] font-bold text-slate-500 uppercase">Responsable</label>
                      <input name="resp" required placeholder="Ing. Residente" className="w-full text-xs p-2 border border-slate-300 rounded focus:border-blue-500 outline-none" />
                    </div>

                    <div className="md:col-span-1">
                      <button type="submit" className="w-full bg-blue-600 hover:bg-blue-700 text-white text-xs font-bold py-2 rounded transition-colors shadow-sm">
                        + Registrar
                      </button>
                    </div>
                  </form>
                </div>

                {/* 3. FILA DE GRÁFICOS DE ANILLO */}
                <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
                  {[
                    { title: 'Estado de Partidas Reales', data: tareasData },
                    { title: 'Inspecciones', data: inspeccionesData },
                    { title: 'Lista de Pendientes', data: punchListData },
                    { title: 'Entregables', data: submittalsData }
                  ].map((chart, idx) => (
                    <div key={idx} className="bg-white p-4 rounded-lg shadow-sm border border-slate-200 flex flex-col items-center">
                      <h3 className="text-[11px] font-bold text-slate-700 uppercase mb-2 w-full text-left">{chart.title}</h3>
                      <div className="w-full h-[150px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <GraficoTorta>
                            <Pie data={chart.data} cx="50%" cy="50%" innerRadius={40} outerRadius={60} stroke="none" dataKey="value">
                              {chart.data.map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={entry.color} />
                              ))}
                            </Pie>
                            <Tooltip formatter={(val) => [val, 'Cantidad']} contentStyle={{ fontSize: '10px', borderRadius: '4px' }} />
                          </GraficoTorta>
                        </ResponsiveContainer>
                      </div>
                      <div className="flex flex-wrap justify-center gap-2 mt-2">
                        {chart.data.map((entry, index) => (
                          <div key={index} className="flex items-center text-[9px] font-bold text-slate-600">
                            <span className="w-2 h-2 rounded-full mr-1" style={{ backgroundColor: entry.color }}></span>
                            {entry.name}
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>

                {/* 4. FILA DE GRÁFICOS FINANCIEROS (AHORA SÍ, COMPLETOS) */}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  {/* Gráfico de Barras Apiladas (¡Restaurado!) */}
                  <div className="bg-white p-6 rounded-lg shadow-sm border border-slate-200">
                    <h3 className="text-xs font-bold text-slate-700 mb-6 text-center">Presupuesto Base vs. Gastos Reales (Desglosado)</h3>
                    <div className="w-full h-[200px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart layout="vertical" data={gastosContratadosData} margin={{ top: 5, right: 30, left: 20, bottom: 5 }}>
                          <CartesianGrid strokeDasharray="3 3" horizontal={false} stroke="#e2e8f0" />
                          <XAxis type="number" tickFormatter={(val) => `S/ ${(val/1000).toFixed(0)}k`} tick={{fontSize: 10}} />
                          <YAxis dataKey="name" type="category" tick={{fontSize: 10, fontWeight: 'bold'}} width={100} />
                          <Tooltip formatter={(value) => [formatMoney(value), 'Monto']} contentStyle={{ fontSize: '11px' }} />
                          <Legend wrapperStyle={{ fontSize: '10px', paddingTop: '10px' }} />
                          
                          {/* Barras Apiladas */}
                          <Bar dataKey="ManoDeObra" stackId="a" fill="#8b5cf6" name="Mano de Obra" />
                          <Bar dataKey="Materiales" stackId="a" fill="#d946ef" name="Materiales" />
                          <Bar dataKey="Equipos" stackId="a" fill="#f59e0b" name="Equipos" />
                          <Bar dataKey="Subcontratos" stackId="a" fill="#9f1239" name="Subcontratos" />
                          <Bar dataKey="TotalPPTO" stackId="a" fill="#3b82f6" name="Total Presupuesto" />
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  </div>

                  {/* Gráfico de Torta - Distribución de Gastos */}
                  <div className="bg-white p-6 rounded-lg shadow-sm border border-slate-200 flex flex-col items-center">
                    <h3 className="text-xs font-bold text-slate-700 mb-2 w-full text-left">Distribución de Gastos (Costo Real)</h3>
                    {distribucionGastosData.length > 0 ? (
                      <div className="w-full h-[200px]">
                        <ResponsiveContainer width="100%" height="100%">
                          <GraficoTorta>
                            <Pie data={distribucionGastosData} cx="50%" cy="50%" outerRadius={80} stroke="#fff" strokeWidth={2} dataKey="value" label={({name, percent}) => `${(percent * 100).toFixed(0)}%`} labelLine={false}>
                              {distribucionGastosData.map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={entry.color} />
                              ))}
                            </Pie>
                            <Tooltip formatter={(value) => [formatMoney(value), 'Gastado']} contentStyle={{ fontSize: '11px' }} />
                            <Legend wrapperStyle={{ fontSize: '10px' }} />
                          </GraficoTorta>
                        </ResponsiveContainer>
                      </div>
                    ) : (
                      <div className="w-full h-[200px] flex items-center justify-center text-xs text-slate-400 font-bold uppercase">
                        Sin gastos (AC) reportados.
                      </div>
                    )}
                  </div>
                </div>

                {/* 5. ZONA DE TABLAS */}
                <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
                  
                  {/* Tabla 1: Historial de Registros */}
                  <div className="bg-white p-6 rounded-lg shadow-sm border border-slate-200 overflow-hidden flex flex-col h-[300px]">
                    <h3 className="text-xs font-bold text-slate-700 uppercase mb-4 border-b border-slate-200 pb-2">
                      Historial de Registros de Calidad
                    </h3>
                    <div className="overflow-y-auto flex-1 custom-scrollbar">
                      <table className="w-full text-left text-[10px] text-slate-600">
                        <thead>
                          <tr className="bg-slate-50 text-slate-500 uppercase sticky top-0">
                            <th className="p-2 font-bold">Tipo</th>
                            <th className="p-2 font-bold">Descripción</th>
                            <th className="p-2 font-bold">Estado</th>
                            <th className="p-2 font-bold">Responsable</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {qcItems.length > 0 ? (
                            qcItems.map((item) => (
                              <tr key={item.id} className="hover:bg-slate-50">
                                <td className="p-2 font-bold text-slate-800">{item.tipo}</td>
                                <td className="p-2">{item.desc}</td>
                                <td className="p-2 font-bold text-blue-600">{item.estado}</td>
                                <td className="p-2 italic">{item.resp}</td>
                              </tr>
                            ))
                          ) : (
                            <tr>
                              <td colSpan="4" className="p-6 text-center text-slate-400 font-bold uppercase">
                                Aún no has registrado inspecciones.
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  {/* Tabla 2: Partidas en Ejecución (¡Restaurada!) */}
                  <div className="bg-white p-6 rounded-lg shadow-sm border border-slate-200 overflow-hidden flex flex-col h-[300px]">
                    <h3 className="text-xs font-bold text-slate-700 uppercase mb-4 border-b border-slate-200 pb-2 flex items-center">
                      <ShieldCheck className="mr-2 text-blue-600" size={16} /> Partidas Activas para Inspección
                    </h3>
                    <div className="overflow-y-auto flex-1 custom-scrollbar">
                      <table className="w-full text-left text-[10px] text-slate-600">
                        <thead>
                          <tr className="bg-slate-50 text-slate-500 uppercase sticky top-0">
                            <th className="p-2 font-bold w-1/2">Elemento / Descripción</th>
                            <th className="p-2 font-bold">Fecha Inicio</th>
                            <th className="p-2 font-bold">Avance Actual</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {listaPartidasActivas.length > 0 ? (
                            listaPartidasActivas.map((insp, index) => (
                              <tr key={index} className="hover:bg-slate-50">
                                <td className="p-2 font-bold text-slate-800 uppercase truncate max-w-[200px]">{insp.nombre}</td>
                                <td className="p-2 font-mono">{insp.fecha}</td>
                                <td className="p-2">
                                  <span className="bg-blue-100 text-blue-700 px-2 py-1 rounded font-bold">
                                    {insp.avance}
                                  </span>
                                </td>
                              </tr>
                            ))
                          ) : (
                            <tr>
                              <td colSpan="3" className="p-6 text-center text-slate-400 font-bold uppercase">
                                No hay partidas en ejecución actualmente.
                              </td>
                            </tr>
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>

                </div>

              </div>
            </div>
          );
        })()}
        {/* === MÓDULO 8: GUÍA Y FÓRMULAS (VERSIÓN EXTENDIDA Y PROFESIONAL) === */}
        {activeTab === 'guia' && (
          <div className="flex-1 overflow-y-auto bg-[#f8fafc] p-4 lg:p-8 custom-scrollbar animate-in fade-in duration-200">
            <div className="max-w-6xl mx-auto space-y-8 bg-white p-6 lg:p-10 rounded-sm shadow-sm border border-slate-200">
              
              <div className="border-b border-slate-300 pb-4 flex items-center space-x-3">
                <div className="p-2 bg-blue-50 border border-blue-200 rounded-sm">
                  <BookOpen size={24} className="text-[#005a9e]"/>
                </div>
                <div>
                  <h2 className="text-xl font-black text-slate-800 uppercase tracking-wide">Manual del Sistema y Glosario Técnico</h2>
                  <p className="text-slate-500 text-xs mt-1 font-medium">Guía metodológica oficial: EVM, Lean Construction, Ley de Contrataciones (OSCE) y Fórmulas Operativas.</p>
                </div>
              </div>

              {/* 1. MÓDULO EVM BÁSICO */}
              <section className="space-y-4">
                <h3 className="text-sm font-bold text-[#005a9e] uppercase flex items-center border-b border-slate-100 pb-2"><ListTodo size={16} className="mr-2" /> 1. Variables Base (Gestión del Valor Ganado - EVM)</h3>
                <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
                  <div className="p-4 bg-slate-50 border border-slate-200 rounded-sm border-t-4 border-t-slate-800">
                    <p className="font-black text-slate-800 text-lg">BAC <span className="text-[9px] font-bold text-slate-500 uppercase ml-1">(Budget at Completion)</span></p>
                    <p className="text-[10px] font-bold text-slate-700 mb-2">Presupuesto Base</p>
                    <div className="bg-white border border-slate-300 p-1.5 text-center rounded my-2 font-mono text-[10px] text-slate-800 font-bold">BAC = Metrado Total × P.U.</div>
                    <p className="text-[10px] text-slate-600 leading-relaxed">Presupuesto contratado total al finalizar la partida.</p>
                  </div>
                  <div className="p-4 bg-slate-50 border border-slate-200 rounded-sm border-t-4 border-t-blue-500">
                    <p className="font-black text-slate-800 text-lg">PV <span className="text-[9px] font-bold text-slate-500 uppercase ml-1">(Planned Value)</span></p>
                    <p className="text-[10px] font-bold text-blue-600 mb-2">Valor Programado</p>
                    <div className="bg-white border border-slate-300 p-1.5 text-center rounded my-2 font-mono text-[10px] text-slate-800 font-bold">PV = Metrado Planificado × P.U.</div>
                    <p className="text-[10px] text-slate-600 leading-relaxed">Lo que deberías haber gastado/avanzado a la fecha de corte.</p>
                  </div>
                  <div className="p-4 bg-slate-50 border border-slate-200 rounded-sm border-t-4 border-t-orange-500">
                    <p className="font-black text-slate-800 text-lg">EV <span className="text-[9px] font-bold text-slate-500 uppercase ml-1">(Earned Value)</span></p>
                    <p className="text-[10px] font-bold text-orange-600 mb-2">Valor Ganado (Avance Real)</p>
                    <div className="bg-white border border-slate-300 p-1.5 text-center rounded my-2 font-mono text-[10px] text-slate-800 font-bold">EV = Metrado Ejecutado × P.U.</div>
                    <p className="text-[10px] text-slate-600 leading-relaxed">Valorización real. El dinero que vale el trabajo físico ya construido.</p>
                  </div>
                  <div className="p-4 bg-slate-50 border border-slate-200 rounded-sm border-t-4 border-t-green-500">
                    <p className="font-black text-slate-800 text-lg">AC <span className="text-[9px] font-bold text-slate-500 uppercase ml-1">(Actual Cost)</span></p>
                    <p className="text-[10px] font-bold text-green-600 mb-2">Costo Real (Gasto Contable)</p>
                    <div className="bg-white border border-slate-300 p-1.5 text-center rounded my-2 font-mono text-[9px] text-slate-800 font-bold">AC = MO + MAT + EQ + SUB + OT</div>
                    <p className="text-[10px] text-slate-600 leading-relaxed">Dinero que salió de caja (Planillas, facturas, alquileres).</p>
                  </div>
                </div>
              </section>

              {/* 2. KPIs Y PROYECCIONES */}
              <section className="space-y-4 mt-8">
                <h3 className="text-sm font-bold text-[#005a9e] uppercase flex items-center border-b border-slate-100 pb-2"><TrendingUp size={16} className="mr-2" /> 2. Índices de Salud y Proyecciones Finales (EAC / VAC)</h3>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="p-4 border border-slate-200 rounded-sm bg-white shadow-sm">
                    <p className="font-black text-slate-800 text-sm mb-3">Eficiencia Presente (Al Corte)</p>
                    <div className="space-y-3">
                      <div className="flex items-center justify-between text-[11px] bg-slate-50 p-2 border border-slate-200">
                        <span className="font-bold text-slate-700">Índice de Tiempo (SPI):</span>
                        <span className="font-mono bg-white px-2 py-0.5 border border-slate-300 font-bold">SPI = EV / PV</span>
                        <span className="text-slate-500">(&gt;1 Adelanto, &lt;1 Atraso)</span>
                      </div>
                      <div className="flex items-center justify-between text-[11px] bg-slate-50 p-2 border border-slate-200">
                        <span className="font-bold text-slate-700">Índice de Costo (CPI):</span>
                        <span className="font-mono bg-white px-2 py-0.5 border border-slate-300 font-bold">CPI = EV / AC</span>
                        <span className="text-slate-500">(&gt;1 Ahorro, &lt;1 Pérdida)</span>
                      </div>
                      <div className="flex items-center justify-between text-[11px] bg-slate-50 p-2 border border-slate-200">
                        <span className="font-bold text-slate-700">Var. Cronograma (SV):</span>
                        <span className="font-mono bg-white px-2 py-0.5 border border-slate-300 font-bold text-blue-700">SV = EV - PV</span>
                      </div>
                      <div className="flex items-center justify-between text-[11px] bg-slate-50 p-2 border border-slate-200">
                        <span className="font-bold text-slate-700">Var. Costo (CV):</span>
                        <span className="font-mono bg-white px-2 py-0.5 border border-slate-300 font-bold text-green-700">CV = EV - AC</span>
                      </div>
                    </div>
                  </div>
                  <div className="p-4 border border-slate-200 rounded-sm bg-purple-50/30 shadow-sm">
                    <p className="font-black text-purple-900 text-sm mb-3">Proyecciones al Cierre de Obra</p>
                    <div className="space-y-3">
                      <div className="text-[11px] bg-white p-3 border border-purple-200 rounded-sm shadow-sm">
                        <p className="font-bold text-purple-800 mb-1">EAC (Estimate at Completion)</p>
                        <p className="text-slate-600 mb-2">Es el costo final estimado de la obra si seguimos trabajando con la eficiencia actual (CPI).</p>
                        <div className="font-mono bg-purple-100 text-purple-900 px-2 py-1 text-center font-bold border border-purple-300">EAC = BAC / CPI</div>
                      </div>
                      <div className="text-[11px] bg-white p-3 border border-blue-200 rounded-sm shadow-sm">
                        <p className="font-bold text-blue-800 mb-1">VAC (Variance at Completion)</p>
                        <p className="text-slate-600 mb-2">Es el saldo o la utilidad/pérdida neta proyectada al terminar la obra.</p>
                        <div className="font-mono bg-blue-100 text-blue-900 px-2 py-1 text-center font-bold border border-blue-300">VAC = BAC - EAC</div>
                      </div>
                    </div>
                  </div>
                </div>
              </section>

              {/* 3. LEY OSCE Y FACTURACIÓN */}
              <section className="space-y-4 mt-8">
                <h3 className="text-sm font-bold text-[#005a9e] uppercase flex items-center border-b border-slate-100 pb-2"><FileSpreadsheet size={16} className="mr-2" /> 3. Ley de Contrataciones OSCE y Cascada de Valorización</h3>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  
                  {/* ALERTA 80% */}
                  <div className="bg-[#fce8e6] border-l-4 border-l-[#c5221f] p-4 rounded-r-sm">
                    <div className="flex items-center space-x-2 mb-2">
                      <ShieldAlert className="text-[#c5221f]" size={18}/>
                      <p className="font-black text-[#c5221f] text-sm uppercase tracking-wide">La Regla del 80% (Atraso Crítico)</p>
                    </div>
                    <p className="text-[11px] text-slate-700 leading-relaxed mb-3">
                      Según la Ley de Contrataciones del Estado (Perú), si el avance real acumulado es menor al 80% del avance programado acumulado, el contratista debe presentar un <strong>Calendario Acelerado de Avance de Obra (CAV)</strong> en un plazo máximo de 7 días.
                    </p>
                    <div className="bg-white p-2 border border-red-200 text-center font-mono text-[11px] text-[#c5221f] font-bold">
                      SI (EV Acumulado / PV Acumulado) &lt; 0.80 ➔ ¡ALERTA ROJA!
                    </div>
                  </div>

                  {/* CASCADA DE PAGOS */}
                  <div className="bg-white border border-slate-300 shadow-sm p-4 text-[11px]">
                    <p className="font-black text-slate-800 mb-3 uppercase">Cascada de Facturación Mensual</p>
                    <table className="w-full text-left">
                      <tbody className="divide-y divide-slate-100">
                        <tr><td className="py-1.5 font-bold text-slate-600">1. Valorización Bruta</td><td className="py-1.5 font-mono text-right font-bold">= Avance Físico (EV)</td></tr>
                        <tr><td className="py-1.5 font-bold text-slate-600">2. Reajuste Polinómico</td><td className="py-1.5 font-mono text-right text-blue-600">= Val. Bruta × (K - 1)</td></tr>
                        <tr><td className="py-1.5 font-bold text-slate-600">3. Amortización Adelantos</td><td className="py-1.5 font-mono text-right text-red-600">- (A. Directo + A. Materiales)</td></tr>
                        <tr className="bg-green-50/50"><td className="py-1.5 font-bold text-green-700">4. Valorización Neta</td><td className="py-1.5 font-mono text-right font-black text-green-700">= (1 + 2) - 3</td></tr>
                        <tr><td className="py-1.5 font-bold text-slate-600">5. Retención Fiel Cumplimiento</td><td className="py-1.5 font-mono text-right text-red-600">- (Val. Bruta × 10%)</td></tr>
                        <tr className="bg-slate-100"><td className="py-1.5 font-black text-slate-800">6. A Facturar (Subtotal)</td><td className="py-1.5 font-mono text-right font-black text-slate-800">= 4 - 5</td></tr>
                        <tr className="bg-slate-800 text-white"><td className="py-1.5 font-black px-2">7. TOTAL A PAGAR (+ IGV)</td><td className="py-1.5 font-mono text-right font-black px-2">= Subtotal × 1.18</td></tr>
                      </tbody>
                    </table>
                  </div>

                </div>
              </section>

              {/* 4. LEAN CONSTRUCTION Y TRENES DE TRABAJO */}
              <section className="space-y-4 mt-8">
                <h3 className="text-sm font-bold text-[#005a9e] uppercase flex items-center border-b border-slate-100 pb-2"><LayoutDashboard size={16} className="mr-2" /> 4. Producción, Lean Construction y Trenes de Trabajo</h3>
                
                {/* --- CONCEPTOS: PIZARRA Y SECTORIZACIÓN --- */}
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
                  <div className="p-4 border border-slate-200 rounded-sm bg-white shadow-sm border-l-4 border-l-blue-500">
                    <p className="font-bold text-slate-800 text-sm mb-2">Pizarra Dinámica (Kanban / Lookahead)</p>
                    <p className="text-[10px] text-slate-600 mb-2 leading-relaxed">Sistema visual para controlar el flujo diario de obra basado en la liberación de restricciones (Pull Planning).</p>
                    <ul className="text-[10px] space-y-1.5 text-slate-600">
                      <li className="flex items-start"><span className="font-bold text-slate-700 w-24 shrink-0">🔴 Restringido:</span> Tarea con impedimentos (falta material, frente, permisos, etc.). No debe iniciar.</li>
                      <li className="flex items-start"><span className="font-bold text-slate-700 w-24 shrink-0">🟢 Liberado:</span> Tarea sin restricciones, lista para ejecutarse de forma segura en la semana.</li>
                      <li className="flex items-start"><span className="font-bold text-slate-700 w-24 shrink-0">✅ Completado:</span> Tarea ejecutada en campo al 100% de lo programado para ese día.</li>
                    </ul>
                  </div>
                  <div className="p-4 border border-slate-200 rounded-sm bg-white shadow-sm border-l-4 border-l-orange-500">
                    <p className="font-bold text-slate-800 text-sm mb-2">Trenes de Trabajo (Sectorización)</p>
                    <p className="text-[10px] text-slate-600 mb-2 leading-relaxed">Estrategia que divide la obra en sectores (áreas con metrados equivalentes) para que las cuadrillas avancen a un ritmo constante sin interrupciones.</p>
                    <p className="text-[10px] text-slate-600 leading-relaxed"><strong>Objetivo:</strong> Que cada cuadrilla especializada (ej. acero, encofrado, vaciado) se mueva como el vagón de un tren de un sector a otro cada día, sin detenerse ni generar cuellos de botella a la cuadrilla que viene detrás.</p>
                  </div>
                </div>

                {/* --- FÓRMULAS DE PRODUCCIÓN --- */}
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <div className="p-4 bg-slate-50 border border-slate-200 rounded-sm">
                    <p className="font-bold text-slate-800 text-xs mb-2 uppercase">Porcentaje de Plan Cumplido (PPC)</p>
                    <p className="text-[10px] text-slate-600 mb-3">Mide la confiabilidad de la planificación a corto plazo (Lookahead). Un PPC &gt; 80% indica un flujo de obra sano sin restricciones.</p>
                    <div className="bg-white border border-emerald-300 p-2 text-center rounded font-mono text-[10px] text-emerald-800 font-bold">
                      PPC = (Tareas Completadas / Total Promesas) × 100
                    </div>
                  </div>
                  <div className="p-4 bg-slate-50 border border-slate-200 rounded-sm">
                    <p className="font-bold text-slate-800 text-xs mb-2 uppercase">Horas Hombre (HH)</p>
                    <p className="text-[10px] text-slate-600 mb-3">Mide el esfuerzo humano invertido. Es la base para calcular la planilla de obreros (Costo Directo AC).</p>
                    <div className="bg-white border border-slate-300 p-2 text-center rounded font-mono text-[10px] text-slate-800 font-bold">
                      HH = Cuadrilla × Horas Jornada × Días
                    </div>
                  </div>
                  <div className="p-4 bg-slate-50 border border-slate-200 rounded-sm">
                    <p className="font-bold text-slate-800 text-xs mb-2 uppercase">Ratio HH (Productividad)</p>
                    <p className="text-[10px] text-slate-600 mb-3">Indica cuántas Horas Hombre se necesitan para producir 1 unidad de metrado (m2, m3, kg). Si el Ratio baja, ganas dinero.</p>
                    <div className="bg-white border border-blue-300 p-2 text-center rounded font-mono text-[10px] text-blue-800 font-bold">
                      Ratio = HH Totales / Metrado Real
                    </div>
                  </div>
                </div>
              </section>
              {/* 5. CONTROL DE CALIDAD */}
              <section className="space-y-4 mt-8 pb-8">
                <h3 className="text-sm font-bold text-[#005a9e] uppercase flex items-center border-b border-slate-100 pb-2"><ShieldCheck size={16} className="mr-2" /> 5. Gestión de Calidad (QC) y Entregables</h3>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <div className="p-4 border border-slate-200 rounded-sm hover:shadow-md transition-shadow">
                    <h4 className="font-bold text-slate-800 text-xs mb-2 flex items-center"><CheckSquare size={14} className="mr-1.5 text-blue-600"/> Inspecciones en Campo</h4>
                    <p className="text-[10px] text-slate-600 leading-relaxed">
                      Revisiones rutinarias (Protocolos, Pruebas de concreto, Topografía) mientras la partida está "En Proceso" para garantizar que cumple los planos antes de ser valorizada.
                    </p>
                  </div>
                  <div className="p-4 border border-slate-200 rounded-sm hover:shadow-md transition-shadow">
                    <h4 className="font-bold text-slate-800 text-xs mb-2 flex items-center"><ListChecks size={14} className="mr-1.5 text-orange-500"/> Lista de Pendientes (Punch List)</h4>
                    <p className="text-[10px] text-slate-600 leading-relaxed">
                      Documento crítico emitido al final de la obra. Detalla trabajos menores defectuosos que el contratista debe subsanar para recibir la Retención de Fiel Cumplimiento.
                    </p>
                  </div>
                  <div className="p-4 border border-slate-200 rounded-sm hover:shadow-md transition-shadow">
                    <h4 className="font-bold text-slate-800 text-xs mb-2 flex items-center"><Layers size={14} className="mr-1.5 text-purple-600"/> Entregables (Submittals)</h4>
                    <p className="text-[10px] text-slate-600 leading-relaxed">
                      Fichas técnicas, Planos Taller (Shop Drawings) o muestras físicas que deben ser aprobadas por Supervisión antes de ejecutar la compra de materiales caros.
                    </p>
                  </div>
                </div>
              </section>

            </div>
          </div>
        )}
              </div>
           </main>
        {/* MODAL DE AUDITORÍA LEAN */}
        {auditModal.isOpen && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center bg-black/70 p-4">
            <div className="bg-white rounded-lg shadow-xl w-full max-w-md overflow-hidden">
              <div className="bg-slate-800 px-6 py-4">
                <h3 className="text-white font-bold text-sm">Auditoría de Restricciones</h3>
                <p className="text-slate-300 text-xs">{auditModal.partida?.item} - {auditModal.partida?.desc?.substring(0, 40)}</p>
              </div>
              <div className="p-6">
                {auditModal.step === 0 && (
                  <div className="text-center">
                    <p className="text-lg font-bold mb-6">📐 ¿Los PLANOS están liberados?</p>
                    <div className="flex gap-4 justify-center">
                      <button onClick={() => handleAuditAnswer(0, true)} className="px-6 py-3 bg-green-600 text-white rounded-lg">✅ Sí</button>
                      <button onClick={() => handleAuditAnswer(0, false)} className="px-6 py-3 bg-red-600 text-white rounded-lg">❌ No</button>
                    </div>
                  </div>
                )}
                {auditModal.step === 1 && (
                  <div className="text-center">
                    <p className="text-lg font-bold mb-6">🏗️ ¿Los MATERIALES están en obra?</p>
                    <div className="flex gap-4 justify-center">
                      <button onClick={() => handleAuditAnswer(1, true)} className="px-6 py-3 bg-green-600 text-white rounded-lg">✅ Sí</button>
                      <button onClick={() => handleAuditAnswer(1, false)} className="px-6 py-3 bg-red-600 text-white rounded-lg">❌ No</button>
                    </div>
                  </div>
                )}
                {auditModal.step === 2 && (
                  <div className="text-center">
                    <p className="text-lg font-bold mb-6">📄 ¿Se cuenta con PERMISOS y frentes?</p>
                    <div className="flex gap-4 justify-center">
                      <button onClick={() => handleAuditAnswer(2, true)} className="px-6 py-3 bg-green-600 text-white rounded-lg">✅ Sí</button>
                      <button onClick={() => handleAuditAnswer(2, false)} className="px-6 py-3 bg-red-600 text-white rounded-lg">❌ No</button>
                    </div>
                  </div>
                )}
                {auditModal.step === 3 && (
                  <div className="text-center">
                    <p className="text-lg font-bold mb-6">👷 ¿La CUADRILLA está completa?</p>
                    <div className="flex gap-4 justify-center">
                      <button onClick={() => handleAuditAnswer(3, true)} className="px-6 py-3 bg-green-600 text-white rounded-lg">✅ Sí</button>
                      <button onClick={() => handleAuditAnswer(3, false)} className="px-6 py-3 bg-red-600 text-white rounded-lg">❌ No</button>
                    </div>
                  </div>
                )}
                {auditModal.step === 4 && (
                <div className="text-center animate-in fade-in zoom-in-95 duration-200">
                  <p className="text-lg font-bold mb-3 text-slate-800">🔗 Precedencia Logística</p>
                  <p className="text-[11px] text-slate-600 mb-4 px-2 leading-relaxed">
                    Si esta partida depende de otra para iniciar, escribe su <strong>CÓDIGO</strong> (ej. 1.1).<br/>Si no depende de ninguna, déjalo en blanco.
                  </p>
                  <input
                     type="text"
                     autoFocus
                     value={auditModal.predecesora}
                     onChange={(e) => setAuditModal(prev => ({...prev, predecesora: e.target.value}))}
                     className="w-full px-4 py-3 border border-slate-300 rounded-lg mb-5 outline-none focus:border-blue-500 focus:ring-2 focus:ring-blue-200 font-bold text-center text-slate-800 transition-all shadow-inner"
                     placeholder="Ej: 1.1"
                     onKeyDown={(e) => e.key === 'Enter' && handleFinishAudit(auditModal.predecesora)}
                  />
                  <div className="flex gap-4 justify-center">
                    <button onClick={() => handleFinishAudit(auditModal.predecesora)} className="w-full py-3 bg-blue-600 text-white rounded-lg font-bold hover:bg-blue-700 shadow-md transition-colors">
                      Finalizar y Guardar Partida
                    </button>
                  </div>
                </div>
              )}
              </div>
            </div>
          </div>
        )}

        {/* MODAL PARA CAUSA RAÍZ */}
        {reasonModal.isOpen && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center bg-black/70 p-4">
            <div className="bg-white rounded-lg shadow-xl w-full max-w-md overflow-hidden">
              <div className="bg-red-600 px-6 py-4">
                <h3 className="text-white font-bold text-sm">⚠️ Tarea Bloqueada</h3>
                <p className="text-red-100 text-xs">Ingrese la causa raíz del bloqueo</p>
              </div>
              <div className="p-6 space-y-4">
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-2">Motivo del bloqueo:</label>
                  <input type="text" autoFocus value={reasonModal.motivo} onChange={(e) => setReasonModal(prev => ({ ...prev, motivo: e.target.value }))} className="w-full px-3 py-2 border rounded-lg" placeholder="Ej: Falta de material..." />
                </div>
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-2">Fecha solución:</label>
                  <input type="date" value={reasonModal.fechaSolucion} onChange={(e) => setReasonModal(prev => ({ ...prev, fechaSolucion: e.target.value }))} className="w-full px-3 py-2 border rounded-lg" />
                </div>
                <div className="flex gap-3 pt-4">
                  <button onClick={() => setReasonModal({ isOpen: false, motivo: '', fechaSolucion: '', onComplete: null })} className="flex-1 px-4 py-2 bg-slate-200 rounded-lg">Cancelar</button>
                  <button onClick={() => { if (reasonModal.onComplete) reasonModal.onComplete(reasonModal.motivo, reasonModal.fechaSolucion); setReasonModal({ isOpen: false, motivo: '', fechaSolucion: '', onComplete: null }); }} className="flex-1 px-4 py-2 bg-red-600 text-white rounded-lg">Guardar</button>
                </div>
              </div>
            </div>
          </div>
        )}
                {/* MODAL DE CONTRASEÑA PARA EL CANDADO */}
        {isPasswordModalOpen && (
          <div className="fixed inset-0 z-[200] flex items-center justify-center bg-black/70 p-4">
            <div className="bg-white rounded-lg shadow-xl w-full max-w-md overflow-hidden">
              <div className="bg-slate-800 px-6 py-4">
                <h3 className="text-white font-bold text-sm flex items-center gap-2">
                  <Lock size={16} />
                  Acceso al Modo Edición
                </h3>
              </div>
              <div className="p-6 space-y-4">
                <div>
                  <label className="block text-sm font-bold text-slate-700 mb-2">
                    Ingrese la Clave de Autorización
                  </label>
                  <input
                    type="password"
                    autoFocus
                    value={passwordInput}
                    onChange={(e) => setPasswordInput(e.target.value)}
                    onKeyDown={(e) => e.key === 'Enter' && handlePasswordSubmit()}
                    className="w-full px-3 py-2 border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500"
                    placeholder="••••••••"
                  />
                  {passwordError && (
                    <p className="text-red-500 text-xs font-bold mt-2">
                      {passwordError}
                    </p>
                  )}
                </div>
                <div className="flex gap-3 pt-4">
                  <button
                    onClick={() => {
                      setIsPasswordModalOpen(false);
                      setPasswordInput('');
                      setPasswordError('');
                    }}
                    className="flex-1 px-4 py-2 bg-slate-200 rounded-lg hover:bg-slate-300"
                  >
                    Cancelar
                  </button>
                  <button
                    onClick={handlePasswordSubmit}
                    className="flex-1 px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700"
                  >
                    Desbloquear
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}
        {/* --- FOOTER DE DERECHOS DE AUTOR --- */}
      <div className="w-full bg-slate-800 text-slate-400 text-[10px] text-center py-1.5 border-t border-slate-700 tracking-wide z-50 shrink-0">
        © 2026 Constructor EVM - Gestor de Proyectos. Desarrollado por Fremiot Studio 3D | Lima, Perú.
      </div>
      </div>
    );
  }