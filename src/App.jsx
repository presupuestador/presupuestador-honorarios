import React, { useState, useEffect, useMemo, useRef } from 'react';
import { initializeApp } from 'firebase/app';
import {
  getAuth,
  signInAnonymously,
  signInWithCustomToken,
  onAuthStateChanged
} from 'firebase/auth';
import {
  getFirestore,
  doc,
  setDoc,
  deleteDoc,
  collection,
  onSnapshot
} from 'firebase/firestore';
import {
  Building2,
  Plus,
  Trash2,
  Printer,
  Upload,
  CheckCircle2,
  Cloud,
  AlertTriangle,
  LogOut,
  FolderOpen,
  X,
  Search,
  Edit3,
  FileSpreadsheet,
  ShieldCheck,
  RotateCcw,
  SlidersHorizontal
} from 'lucide-react';

// ============================================================================
// INICIALIZACIÓN SEGURA DE FIREBASE (APP ID INDEPENDIENTE PARA HONORARIOS)
// ============================================================================
let viteEnv = {};
try {
  viteEnv = import.meta.env || {};
} catch {
  viteEnv = {};
}

const ENV_FIREBASE_CONFIG = {
  apiKey: viteEnv.VITE_FIREBASE_API_KEY || '',
  authDomain: viteEnv.VITE_FIREBASE_AUTH_DOMAIN || '',
  projectId: viteEnv.VITE_FIREBASE_PROJECT_ID || '',
  storageBucket: viteEnv.VITE_FIREBASE_STORAGE_BUCKET || '',
  messagingSenderId: viteEnv.VITE_FIREBASE_MESSAGING_SENDER_ID || '',
  appId: viteEnv.VITE_FIREBASE_APP_ID || ''
};

let firebaseApp = null;
let auth = null;
let db = null;

try {
  const firebaseConfig =
    typeof __firebase_config !== 'undefined' && __firebase_config
      ? JSON.parse(__firebase_config)
      : ENV_FIREBASE_CONFIG;

  if (firebaseConfig && firebaseConfig.apiKey) {
    firebaseApp = initializeApp(firebaseConfig);
    auth = getAuth(firebaseApp);
    db = getFirestore(firebaseApp);
  }
} catch (err) {
  console.warn('Firebase operando en respaldo local:', err);
}

// Identificador separado para no mezclar nunca con presupuestador-de-obra
const appId = 'presupuestador-honorarios';
const HOY_ISO = new Date().toISOString().slice(0, 10);

// ============================================================================
// CARGADOR DINÁMICO DE SHEETJS (.XLSX / .XLSM) PARA LEER MATRIZ_LOCAL (ADMIN)
// ============================================================================
function cargarSheetJs() {
  return new Promise((resolve, reject) => {
    if (typeof window !== 'undefined' && window.XLSX) {
      resolve(window.XLSX);
      return;
    }
    const existing = document.querySelector('script[data-sheetjs="true"]');
    if (existing) {
      existing.addEventListener('load', () => resolve(window.XLSX));
      existing.addEventListener('error', () => reject(new Error('No se pudo cargar SheetJS')));
      return;
    }
    const script = document.createElement('script');
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
    script.async = true;
    script.dataset.sheetjs = 'true';
    script.onload = () => (window.XLSX ? resolve(window.XLSX) : reject(new Error('SheetJS no disponible')));
    script.onerror = () => reject(new Error('Error descargando librería Excel'));
    document.head.appendChild(script);
  });
}

// ============================================================================
// CATÁLOGO INICIAL DE RUBROS (BASADO EN MATRIZ_LOCAL DE TU EXCEL)
// ============================================================================
const INITIAL_COTIZACIONES = {
  ui: 6.7291,
  usdBrou: 42.7,
  ur: 1950,
  urCanelones: 1744.25
};

const INITIAL_RUBROS = [
  { id: 'r-1', nombre: 'Asesoría sobre proyectos', minUI: 1000, costoObraUsdM2: 0, unitUI: 5.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-2', nombre: 'BPS certificado de arquitecto baldío', minUI: 1200, costoObraUsdM2: 0, unitUI: 6.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-3', nombre: 'BPS certificado de arquitecto con construcciones', minUI: 1900, costoObraUsdM2: 0, unitUI: 9.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-4', nombre: 'BPS inscripción obra nueva (insumos)', minUI: 3500, costoObraUsdM2: 0, unitUI: 17.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-5', nombre: 'Cédula catastral baldío', minUI: 1000, costoObraUsdM2: 0, unitUI: 5.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-6', nombre: 'Cédula catastral construcciones', minUI: 1600, costoObraUsdM2: 0, unitUI: 8.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-7', nombre: 'Consulta técnica', minUI: 300, costoObraUsdM2: 0, unitUI: 1.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-8', nombre: 'DNB habilitación de bomberos PT', minUI: 5000, costoObraUsdM2: 0, unitUI: 25.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-9', nombre: 'DNB habilitación de bomberos PTC', minUI: 3000, costoObraUsdM2: 0, unitUI: 15.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-10', nombre: 'DNB habilitación PTC + comp.', minUI: 4000, costoObraUsdM2: 0, unitUI: 20.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-11', nombre: 'DNB proyecto detecciones', minUI: 1000, costoObraUsdM2: 0, unitUI: 5.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-12', nombre: 'Gastos administrativos', minUI: 2300, costoObraUsdM2: 0, unitUI: 11.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-13', nombre: 'Gestión ante INAC', minUI: 1300, costoObraUsdM2: 0, unitUI: 6.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-14', nombre: 'Gestión ante MSP', minUI: 1300, costoObraUsdM2: 0, unitUI: 6.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-15', nombre: 'Gestión de residuos', minUI: 1300, costoObraUsdM2: 0, unitUI: 6.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-16', nombre: 'Habilitación comercial Montevideo', minUI: 7000, costoObraUsdM2: 0, unitUI: 35.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-17', nombre: 'Habilitación comercial MVD (básica)', minUI: 5000, costoObraUsdM2: 0, unitUI: 25.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-18', nombre: 'Habilitación de cartelería', minUI: 2500, costoObraUsdM2: 0, unitUI: 12.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-19', nombre: 'Habilitación Funcionamiento A', minUI: 2000, costoObraUsdM2: 0, unitUI: 10.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-20', nombre: 'Habilitación Funcionamiento B', minUI: 6000, costoObraUsdM2: 0, unitUI: 30.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-21', nombre: 'Informe a bancos obras regularizables', minUI: 1200, costoObraUsdM2: 0, unitUI: 6.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-22', nombre: 'Informe incombustibilidad', minUI: 700, costoObraUsdM2: 0, unitUI: 3.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION BOMBEROS' },
  { id: 'r-23', nombre: 'Informes técnicos', minUI: 1500, costoObraUsdM2: 0, unitUI: 15.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'TRAMITE' },
  { id: 'r-24', nombre: 'Insumos para habilitación INAC', minUI: 2500, costoObraUsdM2: 0, unitUI: 12.5, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'HABILITACION FUNCIONAMIENTO' },
  { id: 'r-25', nombre: 'Proyecto obra nueva vivienda social', minUI: 12000, costoObraUsdM2: 850, unitUI: 0, pctHonObra: 7.0, divide4Etapas: true, pAnte: 25, pPerm: 25, pEjec: 20, pDir: 30, categoria: 'OBRA' },
  { id: 'r-26', nombre: 'Proyecto obra nueva vivienda económica', minUI: 15000, costoObraUsdM2: 1000, unitUI: 0, pctHonObra: 7.0, divide4Etapas: true, pAnte: 15, pPerm: 25, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-27', nombre: 'Proyecto obra nueva vivienda buena', minUI: 18000, costoObraUsdM2: 1350, unitUI: 0, pctHonObra: 7.5, divide4Etapas: true, pAnte: 15, pPerm: 30, pEjec: 25, pDir: 30, categoria: 'OBRA' },
  { id: 'r-28', nombre: 'Proyecto obra nueva vivienda confortable', minUI: 22000, costoObraUsdM2: 1650, unitUI: 0, pctHonObra: 8.0, divide4Etapas: true, pAnte: 10, pPerm: 30, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-29', nombre: 'Proyecto obra nueva vivienda muy buena', minUI: 28000, costoObraUsdM2: 2100, unitUI: 0, pctHonObra: 8.5, divide4Etapas: true, pAnte: 10, pPerm: 30, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-30', nombre: 'Proyecto obra nueva galpones', minUI: 14000, costoObraUsdM2: 650, unitUI: 0, pctHonObra: 6.5, divide4Etapas: true, pAnte: 20, pPerm: 25, pEjec: 25, pDir: 30, categoria: 'OBRA' },
  { id: 'r-31', nombre: 'Proyecto obra nueva tinglado', minUI: 10000, costoObraUsdM2: 420, unitUI: 0, pctHonObra: 6.0, divide4Etapas: true, pAnte: 15, pPerm: 25, pEjec: 25, pDir: 35, categoria: 'OBRA' },
  { id: 'r-32', nombre: 'Reforma básica', minUI: 12000, costoObraUsdM2: 900, unitUI: 0, pctHonObra: 8.5, divide4Etapas: true, pAnte: 25, pPerm: 20, pEjec: 20, pDir: 35, categoria: 'REFORMA' },
  { id: 'r-33', nombre: 'Reforma media', minUI: 14000, costoObraUsdM2: 1100, unitUI: 0, pctHonObra: 9.0, divide4Etapas: true, pAnte: 25, pPerm: 20, pEjec: 20, pDir: 35, categoria: 'REFORMA' },
  { id: 'r-34', nombre: 'Reforma total', minUI: 16000, costoObraUsdM2: 1350, unitUI: 0, pctHonObra: 9.5, divide4Etapas: true, pAnte: 20, pPerm: 20, pEjec: 25, pDir: 35, categoria: 'REFORMA' },
  { id: 'r-35', nombre: 'Proyecto comercial', minUI: 18000, costoObraUsdM2: 1250, unitUI: 0, pctHonObra: 8.0, divide4Etapas: true, pAnte: 10, pPerm: 25, pEjec: 35, pDir: 30, categoria: 'OBRA' },
  { id: 'r-36', nombre: 'Regularización de construcciones ante Intendencia y BPS', minUI: 8500, costoObraUsdM2: 0, unitUI: 45.0, pctHonObra: 0, divide4Etapas: false, pAnte: 0, pPerm: 0, pEjec: 0, pDir: 0, categoria: 'REGULARIZACION' }
];

const INITIAL_DESCRIPCION_PROYECTO =
  'Se propone la intervención proyectual y técnica conforme a los rubros detallados, incluyendo los recaudos gráficos y escritos necesarios para su correcta ejecución.';

const INITIAL_GASTOS_CONFIG = {
  municipal: {
    activo: false,
    intendencia: 'CANELONES',
    supObra: 250,
    supRegu: 0,
    supDemol: 0,
    destino: 'VIVIENDA',
    categoria: 'ECONOMICA',
    banosCocinas: 2,
    opcionEspecial: false,
    otrosM2: 0,
    antiguedadMvd: 1.0,
    toleranciaIdx: 0
  },
  bomberos: {
    activo: false,
    destino: 'RESIDENCIAL',
    superficie: 250,
    tramoAlturaIdx: 0,
    excepcionIdx: 0,
    personasCapacitar: 2,
    incluirCopiaPlanos: false
  },
  bps: {
    activo: false,
    mesesGestoria: 1,
    costoMesGestoria: 8500,
    jornalesEstimados: 10,
    valorJornal: 1700
  },
  planos: {
    activo: false,
    laminas: 10,
    precioLamina: 350,
    calcoEscaneo: 0
  },
  timbres: {
    activo: false,
    cantidad: 15,
    valorUnitario: 270,
    extra: 0
  },
  viaticos: {
    activo: false,
    visitas: 10,
    kmPorViaje: 280,
    precioKm: 5,
    peajesPorViaje: 720
  },
  asesores: {
    activo: false,
    hidraulico: 150000,
    transito: 0,
    estructura: 0
  }
};

// ============================================================================
// UTILIDADES DE CÁLCULO (RÉPLICA EXACTA DE MÓDULOS VBA 1, 2 Y 3)
// ============================================================================
function normalizarTexto(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

function parseNum(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  const s = String(v ?? '').trim().replace(/[^0-9,.-]/g, '');
  if (!s) return 0;
  if (s.includes(',') && s.includes('.')) {
    return s.lastIndexOf(',') > s.lastIndexOf('.')
      ? Number(s.replace(/\./g, '').replace(',', '.')) || 0
      : Number(s.replace(/,/g, '')) || 0;
  }
  return Number(s.replace(',', '.')) || 0;
}

function fmtNum(v, decimals = 0) {
  const n = parseNum(v);
  return n.toLocaleString('es-UY', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals
  });
}

function fmtPct(v) {
  const n = parseNum(v);
  return `${n.toLocaleString('es-UY', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1
  })}%`;
}

// Input numérico minimalista: muestra separador de miles (y decimales con coma) con la unidad pegada al número
function NumericInput({
  value,
  onChange,
  onEnter,
  unit = '',
  decimals = 0,
  placeholder = '0',
  className = '',
  inputClassName = '',
  unitClassName = ''
}) {
  const [focused, setFocused] = useState(false);
  const [rawText, setRawText] = useState('');

  const displayValue = focused
    ? rawText
    : value === '' || value === null || value === undefined
    ? ''
    : fmtNum(value, decimals);

  return (
    <div
      className={`flex items-center rounded-lg border border-neutral-200 bg-white px-2.5 py-1.5 transition focus-within:border-neutral-900 focus-within:ring-1 focus-within:ring-neutral-900/10 ${className}`}
    >
      <input
        type="text"
        inputMode="decimal"
        value={displayValue}
        placeholder={placeholder}
        onFocus={() => {
          setFocused(true);
          const strVal =
            value === '' || value === null || value === undefined
              ? ''
              : String(parseNum(value)).replace('.', ',');
          setRawText(strVal);
        }}
        onBlur={() => setFocused(false)}
        onChange={(e) => {
          const limpio = e.target.value.replace(/[^0-9.,]/g, '');
          setRawText(limpio);
          onChange(limpio === '' ? '' : parseNum(limpio));
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter' && onEnter) {
            e.preventDefault();
            onEnter();
          }
        }}
        className={`w-full min-w-0 bg-transparent text-right font-medium text-neutral-900 tabular-nums focus:outline-none placeholder:text-neutral-300 ${inputClassName}`}
      />
      {unit && (
        <span className={`ml-1 text-[11px] font-medium text-neutral-400 shrink-0 select-none ${unitClassName}`}>
          {unit}
        </span>
      )}
    </div>
  );
}

function obtenerTituloProfesional(textoNombres) {
  const txt = String(textoNombres || '').trim();
  if (!txt) return 'Arquitecto';
  const low = ` ${txt.toLowerCase()} `;
  if (low.includes(' y ') || low.includes(' e ') || /[\/&+,-]/.test(txt)) {
    return 'Arquitectos';
  }
  const limpio = txt
    .toLowerCase()
    .replace(/^(arquitecta|arquitecto|arq\.|arq)\s+/i, '')
    .trim();
  const primerNombre = (limpio.split(/\s+/)[0] || '').trim();
  const femeninosSinA = new Set([
    'beatriz', 'carmen', 'ines', 'inés', 'mercedes', 'raquel', 'sol', 'pilar',
    'rocio', 'rocío', 'belen', 'belén', 'guadalupe', 'luz', 'noemi', 'noemí',
    'ester', 'esther', 'ruth', 'miriam', 'mabel', 'gladys', 'iris', 'abril',
    'jazmin', 'jazmín', 'marisol', 'lourdes', 'soledad', 'dolores', 'consuelo'
  ]);
  if (
    (primerNombre.endsWith('a') && !['luca', 'borja', 'nikola'].includes(primerNombre)) ||
    femeninosSinA.has(primerNombre)
  ) {
    return 'Arquitecta';
  }
  return 'Arquitecto';
}

function hashClaveSimple(str) {
  let h = 0;
  const s = String(str || '');
  for (let i = 0; i < s.length; i++) {
    h = (h << 5) - h + s.charCodeAt(i);
    h |= 0;
  }
  return `h_${Math.abs(h)}`;
}

// Escala gradual interpolada exacta de CalcularDescuentoGradualM2 (0 a 60%)
function calcularDescuentoAutomaticoM2(sup) {
  const m2 = Number(sup) || 0;
  const escalasM2 = [1, 100, 200, 400, 800, 1000, 2000, 10000];
  const escalasDto = [0, 5, 10, 20, 30, 40, 50, 60];
  if (m2 <= 1) return 0;
  if (m2 >= 10000) return 60;
  for (let i = 0; i < escalasM2.length - 1; i++) {
    if (m2 >= escalasM2[i] && m2 <= escalasM2[i + 1]) {
      const frac = (m2 - escalasM2[i]) / (escalasM2[i + 1] - escalasM2[i]);
      return escalasDto[i] + frac * (escalasDto[i + 1] - escalasDto[i]);
    }
  }
  return 0;
}

// Liquidación oficial exacta de las 4 Intendencias (Canelones, Montevideo, Maldonado, Colonia)
function calcularGastoMunicipalUYU(cfgMun, cot) {
  const uiVal = Number(cot.ui) || 6.7291;
  const urIMC = Number(cot.urCanelones) || 1744.25;
  const m2PC = Math.max(0, Number(cfgMun.supObra) || 0);
  const m2Regu = Math.max(0, Number(cfgMun.supRegu) || 0);
  const m2Dem = Math.max(0, Number(cfgMun.supDemol) || 0);
  const vSan = Math.max(0, Number(cfgMun.banosCocinas) || 0);
  const vExt = Math.max(0, Number(cfgMun.otrosM2) || 0);
  const destino = String(cfgMun.destino || 'VIVIENDA').toUpperCase();
  const categoria = String(cfgMun.categoria || 'MEDIANA').toUpperCase();
  const opcEsp = Boolean(cfgMun.opcionEspecial);
  const tolIdx = Number(cfgMun.toleranciaIdx) || 0;

  if (cfgMun.intendencia === 'CANELONES') {
    const m2Tot = m2PC + m2Regu;
    if (m2Tot + m2Dem <= 0) return { total: 0, detalle: 'Sin m² cargados' };
    const subIngreso = opcEsp ? 6585 : 4167;
    const costoIFO = 6551.88;
    let urEdif = 0;
    if (m2Tot > 0) {
      if (m2Tot <= 49) urEdif = 4;
      else if (m2Tot <= 99) urEdif = 8;
      else if (m2Tot <= 199) urEdif = 16;
      else if (m2Tot <= 499) urEdif = 32;
      else if (m2Tot <= 599) urEdif = 50;
      else urEdif = 50 + Math.floor((m2Tot - 500) / 100) * 5;
    }
    const tasaEdif = urEdif * urIMC;
    const esCom = destino.includes('COMERC');
    const tasaSan = vSan * (esCom ? 2 : 1) * urIMC;
    const recargoRegu = m2Regu > 0 && m2Tot > 0 ? (tasaEdif + tasaSan) * (m2Regu / m2Tot) * 0.5 : 0;
    const tasaDem = m2Dem > 0 ? (Math.floor((m2Dem - 0.01) / 100) + 1) * 2 * urIMC : 0;
    const urTolMap = [0, 4, 8, 12];
    const tasaTol = (urTolMap[tolIdx] || 0) * urIMC;
    const total = subIngreso + tasaEdif + tasaSan + recargoRegu + tasaDem + tasaTol + costoIFO;
    return {
      total,
      detalle: `Ingreso: $${Math.round(subIngreso).toLocaleString('es-UY')} + Edif. (${urEdif} UR): $${Math.round(tasaEdif).toLocaleString('es-UY')} + Sanit.: $${Math.round(tasaSan).toLocaleString('es-UY')} + Rec.Regu: $${Math.round(recargoRegu).toLocaleString('es-UY')} + Tol.: $${Math.round(tasaTol).toLocaleString('es-UY')} + IFO: $${Math.round(costoIFO).toLocaleString('es-UY')}`
    };
  }

  if (cfgMun.intendencia === 'MONTEVIDEO') {
    const uiTolMap = [0, 4684, 9369, 14052, 18737];
    const uiTol = uiTolMap[tolIdx] || 0;
    if (m2PC + m2Regu + vExt <= 0 && uiTol <= 0) return { total: 0, detalle: 'Sin m² cargados' };
    const aprobPlanos = 1658 + 2 * 253;
    let tarifaM2 = 382;
    let costoBano = 625;
    if (destino.includes('GALPON')) {
      tarifaM2 = 94;
      costoBano = 417;
    } else if (destino.includes('COMERC')) {
      if (categoria === 'ECONOMICA' || categoria === 'MODESTA') {
        tarifaM2 = 229;
        costoBano = 417;
      } else if (categoria === 'CONFORTABLE') {
        tarifaM2 = 751;
        costoBano = 834;
      } else {
        tarifaM2 = 334;
        costoBano = 625;
      }
    } else {
      if (categoria === 'ECONOMICA' || categoria === 'MODESTA') {
        tarifaM2 = 229;
        costoBano = 417;
      } else if (categoria === 'CONFORTABLE') {
        tarifaM2 = 994;
        costoBano = 834;
      } else {
        tarifaM2 = 382;
        costoBano = 625;
      }
    }
    const pctAnt = Number(cfgMun.antiguedadMvd) || 1;
    const tasaObra = m2PC * tarifaM2;
    const tasaRegu = m2Regu * tarifaM2 * pctAnt;
    const tasaBanosAleros = vSan * costoBano + vExt * 123;
    const tasaTol = uiTol * uiVal;
    const total = aprobPlanos + tasaObra + tasaRegu + tasaBanosAleros + tasaTol;
    return {
      total,
      detalle: `Planos/Inf.: $${Math.round(aprobPlanos).toLocaleString('es-UY')} + Obra/Regu ($${tarifaM2}/m² al ${Math.round(pctAnt * 100)}%): $${Math.round(tasaObra + tasaRegu).toLocaleString('es-UY')} + Baños/Aleros: $${Math.round(tasaBanosAleros).toLocaleString('es-UY')} + Tol. (${uiTol} UI): $${Math.round(tasaTol).toLocaleString('es-UY')}`
    };
  }

  if (cfgMun.intendencia === 'MALDONADO') {
    const m2Tot = m2PC + m2Regu;
    const fictoBaseOtros = 1469;
    const alicuota = 0.015;
    let fictoM2 = 0;
    if (m2Tot > 0) {
      if (destino.includes('GALPON')) {
        fictoM2 = fictoBaseOtros;
      } else if (destino.includes('COMERC')) {
        fictoM2 = m2Tot <= 100 ? 2936 : m2Tot <= 300 ? 4391 : 5896;
      } else if (opcEsp) {
        fictoM2 = m2Tot > 100 ? 7327 : 5896;
      } else {
        if (m2Tot <= 100) fictoM2 = 3716;
        else if (m2Tot <= 150) fictoM2 = 5896;
        else if (m2Tot <= 200) fictoM2 = 7327;
        else if (m2Tot <= 300) fictoM2 = 11782;
        else fictoM2 = 16169;
      }
    }
    const fictoTotal = m2PC * fictoM2 * alicuota + m2Regu * fictoM2 * alicuota * 2;
    const tasaOtros = (m2Dem * fictoBaseOtros + vExt * 0.1 * fictoBaseOtros + vSan * fictoBaseOtros) * alicuota;
    const total = fictoTotal + tasaOtros;
    return {
      total,
      detalle: `Ficto Resol. 11909/2025: $${fictoM2.toLocaleString('es-UY')}/m² | Ficto Obra: $${Math.round(m2Tot * fictoM2).toLocaleString('es-UY')} | Tasa 1,5%: $${Math.round(total).toLocaleString('es-UY')}`
    };
  }

  // COLONIA
  const m2Tot = m2PC + m2Regu + m2Dem;
  if (m2Tot <= 0) return { total: 0, detalle: 'Sin m² cargados' };
  const tasaRevPlanos = m2Tot <= 500 ? 1901 : m2Tot <= 1000 ? 3802 : 15208;
  if (m2PC + m2Regu <= 0) {
    return {
      total: tasaRevPlanos + vExt * 7,
      detalle: `Demolición Art. 121 V: Revisión de Planos ($${tasaRevPlanos.toLocaleString('es-UY')})`
    };
  }
  const avisoObra = 398;
  let tarifaM2 = 53;
  if (destino.includes('GALPON') || destino.includes('DEPOSITO')) tarifaM2 = 14;
  else if (destino.includes('COMERC')) tarifaM2 = 26;
  else if (categoria === 'MODESTA') tarifaM2 = 13;
  else if (categoria === 'ECONOMICA') tarifaM2 = 26;
  else if (categoria === 'CONFORTABLE') tarifaM2 = 80;
  const derObra = m2PC * tarifaM2;
  let totalCol = 0;
  let derRegu = 0;
  if (m2Regu > 0) {
    if (opcEsp) {
      derRegu = m2Regu * tarifaM2 * 0.5;
      totalCol = tasaRevPlanos + avisoObra + derObra + derRegu;
    } else {
      derRegu = m2Regu * tarifaM2 * 1.5;
      totalCol = m2PC === 0 ? (tasaRevPlanos + avisoObra) * 1.5 + derRegu : tasaRevPlanos + avisoObra + derObra + derRegu;
    }
  } else {
    totalCol = tasaRevPlanos + avisoObra + derObra;
  }
  const total = totalCol + vExt * 7;
  return {
    total,
    detalle: `Rev. Planos (Art.120): $${tasaRevPlanos.toLocaleString('es-UY')} + Aviso ($398) + Derechos ($${tarifaM2}/m²): $${Math.round(derObra + derRegu).toLocaleString('es-UY')}`
  };
}

// Liquidación oficial DNB según CalcularTasasBomberosDNBOficial
function calcularGastoBomberosUYU(cfgB, cot) {
  const ui = Number(cot.ui) || 6.7291;
  const ur = Number(cot.ur) || 1950;
  const esRes = cfgB.destino === 'RESIDENCIAL';
  const m2Area = Math.max(0, Number(cfgB.superficie) || 0);
  const hIdx = Number(cfgB.tramoAlturaIdx) || 0;
  const exIdx = Number(cfgB.excepcionIdx) || 0;

  let uiBase = 2123.2;
  if (esRes) {
    uiBase = [2123.2, 2654, 3981, 5307.9][hIdx] ?? 5307.9;
  } else if (m2Area <= 750 && hIdx <= 1) {
    uiBase = m2Area <= 100 ? 530.8 : m2Area <= 300 ? 1061.6 : 2123.2;
  } else if (m2Area <= 1500 && hIdx <= 1) {
    uiBase = 2654;
  } else if (m2Area <= 3000 && hIdx <= 2) {
    uiBase = 3981;
  } else if (m2Area <= 5000) {
    uiBase = 5307.9;
  } else {
    uiBase = 7961.9;
  }

  const uiExcep = [0, 265.4, 796.2, 1592.4][exIdx] || 0;
  const uiCopia = cfgB.incluirCopiaPlanos ? 265.4 : 0;
  const tasaUI = uiBase + uiExcep + uiCopia;
  const tasaPesos = tasaUI * ui;
  const capPesos = (Number(cfgB.personasCapacitar) || 0) * ur;
  return {
    total: tasaPesos + capPesos,
    detalle: `Tasa DNB: ${tasaUI.toLocaleString('es-UY', { minimumFractionDigits: 1, maximumFractionDigits: 1 })} U.I. ($${Math.round(tasaPesos).toLocaleString('es-UY')}) + Capacitaciones (${cfgB.personasCapacitar} pers.): $${Math.round(capPesos).toLocaleString('es-UY')}`
  };
}

function convertirDesdeUYU(montoUYU, moneda, cot) {
  const val = Number(montoUYU) || 0;
  if (moneda === 'USD') return val / (Number(cot.usdBrou) || 42.7);
  if (moneda === 'UI') return val / (Number(cot.ui) || 6.7291);
  return val;
}

function formatMoneda(montoUYU, moneda, cot, decimales = 2) {
  const conv = convertirDesdeUYU(montoUYU, moneda, cot);
  const sym = moneda === 'USD' ? 'USD' : moneda === 'UI' ? 'U.I.' : '$ UYU';
  return `${sym} ${conv.toLocaleString('es-UY', {
    minimumFractionDigits: decimales,
    maximumFractionDigits: decimales
  })}`;
}

function comprimirLogo(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const ratio = Math.min(320 / img.width, 130 / img.height, 1);
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(img.width * ratio);
        canvas.height = Math.round(img.height * ratio);
        canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
        resolve(canvas.toDataURL('image/png', 0.9));
      };
      img.onerror = reject;
      img.src = reader.result;
    };
    reader.onerror = reject;
    reader.readAsDataURL(file);
  });
}

// ============================================================================
// COMPONENTE PRINCIPAL APP
// ============================================================================
export default function App() {
  const [fbUser, setFbUser] = useState(null);
  const [authReady, setAuthReady] = useState(false);
  const [currentAccount, setCurrentAccount] = useState(null);
  const [isAdminSession, setIsAdminSession] = useState(false);
  const [vistaAdminOpen, setVistaAdminOpen] = useState(false);

  const [registeredUsers, setRegisteredUsers] = useState([]);
  const [rubrosCatalogo, setRubrosCatalogo] = useState(INITIAL_RUBROS);
  const [cotizaciones, setCotizaciones] = useState(INITIAL_COTIZACIONES);
  const [claveMaestra, setClaveMaestra] = useState('Brune2007');

  // Ajustes locales del profesional (rubros editados/nuevos sin autorizar aún por Admin)
  const [overridesRubrosUsuario, setOverridesRubrosUsuario] = useState({});
  const [rubrosPrivadosUsuario, setRubrosPrivadosUsuario] = useState([]);
  const [propuestasMatriz, setPropuestasMatriz] = useState([]);
  const [avisoRecomendadoFila, setAvisoRecomendadoFila] = useState('');

  // Propuestas guardadas del profesional
  const [propuestasCloud, setPropuestasCloud] = useState([]);
  const [activePropId, setActivePropId] = useState(null);
  const [syncState, setSyncState] = useState('sincronizado');

  // Estado del presupuesto activo
  const [numeroPresupuesto, setNumeroPresupuesto] = useState(() =>
    String(Math.floor(26120000 + Math.random() * 9000))
  );
  const [fechaPresupuesto, setFechaPresupuesto] = useState(HOY_ISO);
  const [cliente, setCliente] = useState({
    nombre: '',
    ubicacion: '',
    padron: ''
  });
  const [estudio, setEstudio] = useState({
    arquitectoFirma: '',
    cuentaBanco: '',
    whatsapp: '',
    logoUrl: ''
  });
  const [monedaPdf, setMonedaPdf] = useState('UYU');
  const [ivaPct, setIvaPct] = useState(22);

  // Selector de rubros
  const [busquedaRubro, setBusquedaRubro] = useState('');
  const [rubroElegidoId, setRubroElegidoId] = useState('');
  const [mostrarDropdownRubros, setMostrarDropdownRubros] = useState(false);
  const [indiceRubroActivo, setIndiceRubroActivo] = useState(0);
  const [supInput, setSupInput] = useState('');
  const [descExtraInput, setDescExtraInput] = useState('');

  // Items cargados en el presupuesto
  const [itemsCotizados, setItemsCotizados] = useState([]);
  const [etapasActivas, setEtapasActivas] = useState({
    e1: true,
    e2: true,
    e3: true,
    e4: true
  });

  // 7 Gastos fijos configurables + textos Sección 4
  const [gastos, setGastos] = useState(INITIAL_GASTOS_CONFIG);
  const [descProyecto, setDescProyecto] = useState(INITIAL_DESCRIPCION_PROYECTO);
  const [textoSeccion4Personalizado, setTextoSeccion4Personalizado] = useState('');

  // Modales
  const [modalGastoActivo, setModalGastoActivo] = useState(null);
  const [modalNuevoRubroOpen, setModalNuevoRubroOpen] = useState(false);
  const [modalEditarRubroMatriz, setModalEditarRubroMatriz] = useState(null);
  const [modalEditarDescripOpen, setModalEditarDescripOpen] = useState(false);
  const [modalMisPropuestasOpen, setModalMisPropuestasOpen] = useState(false);
  const [modalEditarItem, setModalEditarItem] = useState(null);
  const [nuevoRubroForm, setNuevoRubroForm] = useState({
    nombre: '',
    rubroBaseId: '',
    minUI: 2000,
    unitUI: 10,
    costoObraUsdM2: 1000,
    pctHonObra: 8,
    pAnte: 15,
    pPerm: 25,
    pEjec: 25,
    pDir: 35,
    categoria: 'TRAMITE'
  });

  const [toast, setToast] = useState(null);
  const logoInputRef = useRef(null);
  const excelInputRef = useRef(null);
  const itemDropdownRefs = useRef([]);
  const saveTimerRef = useRef(null);
  const hidratandoRef = useRef(false);

  const mostrarToast = (msg, tipo = 'ok') => {
    setToast({ msg, tipo });
    setTimeout(() => setToast(null), 3400);
  };

  // ============================================================================
  // FIREBASE AUTH & SINCRONIZACIÓN
  // ============================================================================
  useEffect(() => {
    if (!auth || !db) {
      try {
        const u = localStorage.getItem('hon_users_v1');
        if (u) setRegisteredUsers(JSON.parse(u));
        const r = localStorage.getItem('hon_rubros_v1');
        if (r) setRubrosCatalogo(JSON.parse(r));
        const c = localStorage.getItem('hon_cotiz_v1');
        if (c) setCotizaciones((p) => ({ ...p, ...JSON.parse(c) }));
        const pr = localStorage.getItem('hon_proposals_v1');
        if (pr) setPropuestasMatriz(JSON.parse(pr));
      } catch {}
      setFbUser({ uid: 'local_uid' });
      setAuthReady(true);
      return;
    }

    const init = async () => {
      try {
        if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) {
          await signInWithCustomToken(auth, __initial_auth_token);
        } else {
          await signInAnonymously(auth);
        }
      } catch {
        setFbUser({ uid: 'local_fallback' });
        setAuthReady(true);
      }
    };
    init();

    return onAuthStateChanged(auth, (u) => {
      setFbUser(u || { uid: 'local_fallback' });
      setAuthReady(true);
    });
  }, []);

  useEffect(() => {
    if (!fbUser || !db) return;
    const unsubCat = onSnapshot(
      doc(db, 'artifacts', appId, 'public', 'data', 'master_honorarios', 'v1'),
      (snap) => {
        if (snap.exists()) {
          const data = snap.data();
          if (Array.isArray(data.rubros) && data.rubros.length > 0) setRubrosCatalogo(data.rubros);
          if (data.cotizaciones) setCotizaciones((p) => ({ ...p, ...data.cotizaciones }));
          if (data.claveMaestra) setClaveMaestra(data.claveMaestra);
        }
      },
      () => {}
    );
    const unsubUsers = onSnapshot(
      collection(db, 'artifacts', appId, 'public', 'data', 'registered_accounts'),
      (snap) => setRegisteredUsers(snap.docs.map((d) => ({ id: d.id, ...d.data() }))),
      () => {}
    );
    const unsubProps = onSnapshot(
      collection(db, 'artifacts', appId, 'public', 'data', 'honorarios_proposals'),
      (snap) => {
        const list = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        list.sort((a, b) => String(b.createdAt || '').localeCompare(String(a.createdAt || '')));
        setPropuestasMatriz(list);
      },
      () => {}
    );
    return () => {
      unsubCat();
      unsubUsers();
      unsubProps();
    };
  }, [fbUser]);

  const coleccionCuenta = useMemo(() => {
    if (!currentAccount?.id) return null;
    return `propuestas_${String(currentAccount.id).replace(/[^a-zA-Z0-9_-]/g, '_')}`;
  }, [currentAccount]);

  useEffect(() => {
    if (!currentAccount?.id) return;
    try {
      const savedProf = localStorage.getItem(`hon_profile_${currentAccount.id}`);
      if (savedProf) setEstudio((p) => ({ ...p, ...JSON.parse(savedProf) }));
      const savedOv = localStorage.getItem(`hon_overrides_${currentAccount.id}`);
      if (savedOv) setOverridesRubrosUsuario(JSON.parse(savedOv));
      const savedPriv = localStorage.getItem(`hon_priv_rubros_${currentAccount.id}`);
      if (savedPriv) setRubrosPrivadosUsuario(JSON.parse(savedPriv));
    } catch {}
    const remoteUser = registeredUsers.find((u) => u.id === currentAccount.id);
    if (remoteUser?.estudioProfile) {
      setEstudio((p) => ({ ...p, ...remoteUser.estudioProfile }));
    }
  }, [currentAccount?.id, registeredUsers]);

  const rubrosEfectivos = useMemo(() => {
    const listaOficial = rubrosCatalogo.map((r) => {
      const ov = overridesRubrosUsuario[r.id];
      if (!ov) {
        return { ...r, esAjustadoLocal: false, oficialRef: r };
      }
      return {
        ...r,
        ...ov,
        esAjustadoLocal: true,
        oficialRef: r
      };
    });
    const idsOficiales = new Set(rubrosCatalogo.map((r) => normalizarTexto(r.nombre)));
    const privadosPendientes = rubrosPrivadosUsuario
      .filter((p) => !idsOficiales.has(normalizarTexto(p.nombre)))
      .map((p) => ({ ...p, esAjustadoLocal: true, esNuevoPendiente: true, oficialRef: null }));
    return [...listaOficial, ...privadosPendientes];
  }, [rubrosCatalogo, overridesRubrosUsuario, rubrosPrivadosUsuario]);

  const cargarPropuestaEnMemoria = (prop) => {
    if (!prop) return;
    hidratandoRef.current = true;
    setActivePropId(prop.id);
    setNumeroPresupuesto(prop.numeroPresupuesto || '26120001');
    setFechaPresupuesto(prop.fechaPresupuesto || HOY_ISO);
    setCliente(prop.cliente || { nombre: '', ubicacion: '', padron: '' });
    setMonedaPdf(prop.monedaPdf || 'UYU');
    setIvaPct(prop.ivaPct ?? 22);
    setItemsCotizados(Array.isArray(prop.itemsCotizados) ? prop.itemsCotizados : []);
    setEtapasActivas(prop.etapasActivas || { e1: true, e2: true, e3: true, e4: true });
    setGastos(prop.gastos ? { ...INITIAL_GASTOS_CONFIG, ...prop.gastos } : INITIAL_GASTOS_CONFIG);
    setDescProyecto(prop.descProyecto ?? INITIAL_DESCRIPCION_PROYECTO);
    setTextoSeccion4Personalizado(prop.textoSeccion4Personalizado ?? '');
    setTimeout(() => {
      hidratandoRef.current = false;
    }, 80);
  };

  useEffect(() => {
    if (!fbUser || !currentAccount || !coleccionCuenta) return;

    const crearBaseInicial = () => ({
      numeroPresupuesto: String(Math.floor(26120000 + Math.random() * 9000)),
      fechaPresupuesto: HOY_ISO,
      cliente: { nombre: '', ubicacion: '', padron: '' },
      monedaPdf: 'UYU',
      ivaPct: 22,
      itemsCotizados: [],
      etapasActivas: { e1: true, e2: true, e3: true, e4: true },
      gastos: INITIAL_GASTOS_CONFIG,
      descProyecto: INITIAL_DESCRIPCION_PROYECTO,
      textoSeccion4Personalizado: '',
      updatedAt: new Date().toISOString()
    });

    if (!db) {
      try {
        const raw = localStorage.getItem(`hon_${coleccionCuenta}`);
        let lista = raw ? JSON.parse(raw) : [];
        if (!lista.length) {
          lista = [{ id: 'prop_' + Date.now(), ...crearBaseInicial() }];
          localStorage.setItem(`hon_${coleccionCuenta}`, JSON.stringify(lista));
        }
        setPropuestasCloud(lista);
        cargarPropuestaEnMemoria(lista[0]);
      } catch {}
      return;
    }

    const colRef = collection(db, 'artifacts', appId, 'public', 'data', coleccionCuenta);
    return onSnapshot(
      colRef,
      async (snap) => {
        const docs = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        docs.sort((a, b) => String(b.updatedAt || '').localeCompare(String(a.updatedAt || '')));
        if (docs.length === 0) {
          const nuevaId = 'prop_' + Date.now();
          try {
            await setDoc(doc(colRef, nuevaId), crearBaseInicial());
          } catch {}
          return;
        }
        setPropuestasCloud(docs);
        if (!activePropId || !docs.some((d) => d.id === activePropId)) {
          cargarPropuestaEnMemoria(docs[0]);
        }
      },
      () => {}
    );
  }, [fbUser, currentAccount, coleccionCuenta]);

  useEffect(() => {
    if (!currentAccount || !coleccionCuenta || !activePropId || hidratandoRef.current) return;
    setSyncState('guardando');
    if (saveTimerRef.current) clearTimeout(saveTimerRef.current);

    saveTimerRef.current = setTimeout(async () => {
      const payload = {
        numeroPresupuesto,
        fechaPresupuesto,
        cliente,
        monedaPdf,
        ivaPct,
        itemsCotizados,
        etapasActivas,
        gastos,
        descProyecto,
        textoSeccion4Personalizado,
        updatedAt: new Date().toISOString()
      };

      if (!db) {
        setPropuestasCloud((prev) => {
          const next = prev.map((p) => (p.id === activePropId ? { id: activePropId, ...payload } : p));
          try {
            localStorage.setItem(`hon_${coleccionCuenta}`, JSON.stringify(next));
          } catch {}
          return next;
        });
        setSyncState('sincronizado');
        return;
      }

      try {
        await setDoc(
          doc(db, 'artifacts', appId, 'public', 'data', coleccionCuenta, activePropId),
          payload,
          { merge: true }
        );
        setSyncState('sincronizado');
      } catch {
        setSyncState('error');
      }
    }, 450);

    return () => clearTimeout(saveTimerRef.current);
  }, [
    numeroPresupuesto,
    fechaPresupuesto,
    cliente,
    monedaPdf,
    ivaPct,
    itemsCotizados,
    etapasActivas,
    gastos,
    descProyecto,
    textoSeccion4Personalizado
  ]);

  const guardarCatalogoEnNube = async (nuevosRubros, nuevasCotiz = cotizaciones) => {
    setRubrosCatalogo(nuevosRubros);
    setCotizaciones(nuevasCotiz);
    try {
      localStorage.setItem('hon_rubros_v1', JSON.stringify(nuevosRubros));
      localStorage.setItem('hon_cotiz_v1', JSON.stringify(nuevasCotiz));
    } catch {}
    if (db) {
      try {
        await setDoc(
          doc(db, 'artifacts', appId, 'public', 'data', 'master_honorarios', 'v1'),
          { rubros: nuevosRubros, cotizaciones: nuevasCotiz, claveMaestra, updatedAt: new Date().toISOString() },
          { merge: true }
        );
      } catch {}
    }
  };

  const registrarPropuestaMatriz = async (prop) => {
    setPropuestasMatriz((prev) => [prop, ...prev]);
    try {
      const curr = JSON.parse(localStorage.getItem('hon_proposals_v1') || '[]');
      localStorage.setItem('hon_proposals_v1', JSON.stringify([prop, ...curr]));
    } catch {}
    if (db) {
      try {
        await setDoc(doc(db, 'artifacts', appId, 'public', 'data', 'honorarios_proposals', prop.id), prop);
      } catch {}
    }
  };

  const aprobarPropuestaMatrizAdmin = async (prop) => {
    let nextRubros = [...rubrosCatalogo];
    if (prop.tipo === 'NUEVO') {
      const limpio = { ...prop.rubroPropuesto, esAjustadoLocal: false, esNuevoPendiente: false };
      if (!nextRubros.some((r) => normalizarTexto(r.nombre) === normalizarTexto(limpio.nombre))) {
        nextRubros.push(limpio);
      }
    } else if (prop.tipo === 'AJUSTE') {
      nextRubros = nextRubros.map((r) =>
        r.id === prop.rubroId ? { ...r, ...prop.valoresNuevos } : r
      );
    }
    await guardarCatalogoEnNube(nextRubros);
    if (db) {
      try {
        await setDoc(
          doc(db, 'artifacts', appId, 'public', 'data', 'honorarios_proposals', prop.id),
          { status: 'APROBADO', reviewedAt: new Date().toISOString() },
          { merge: true }
        );
      } catch {}
    }
    setPropuestasMatriz((prev) =>
      prev.map((p) => (p.id === prop.id ? { ...p, status: 'APROBADO' } : p))
    );
    mostrarToast(`Oficializado en la Matriz Global: ${prop.nombreRubro}`);
  };

  const mantenerPrivadoPropuestaAdmin = async (prop) => {
    if (db) {
      try {
        await setDoc(
          doc(db, 'artifacts', appId, 'public', 'data', 'honorarios_proposals', prop.id),
          { status: 'MANTENIDO_PRIVADO', reviewedAt: new Date().toISOString() },
          { merge: true }
        );
      } catch {}
    }
    setPropuestasMatriz((prev) =>
      prev.map((p) => (p.id === prop.id ? { ...p, status: 'MANTENIDO_PRIVADO' } : p))
    );
    mostrarToast('Se mantiene solo para ese arquitecto');
  };

  // ============================================================================
  // CÁLCULO DE HONORARIOS POR RUBRO + TOTALES + GASTOS FIJOS
  // ============================================================================
  const calcularMontoItemUYU = (rubro, supRaw, descExtraRaw, etapasSel = etapasActivas) => {
    if (!rubro) {
      return {
        montoUYU: 0,
        montoFull4EtapasUYU: 0,
        costoObraUSD: 0,
        criterioTexto: 'Honorario mínimo',
        descM2: 0,
        unitarioUYU: 0,
        etapas: { e1: 0, e2: 0, e3: 0, e4: 0, p1: 0, p2: 0, p3: 0, p4: 0, pctTotalObra: 0 }
      };
    }

    const sup = Math.max(0, parseNum(supRaw));
    const descExtra = Math.min(90, Math.max(0, parseNum(descExtraRaw)));
    const uiVal = Number(cotizaciones.ui) || 6.7291;
    const usdVal = Number(cotizaciones.usdBrou) || 42.7;
    const descM2 = calcularDescuentoAutomaticoM2(sup);
    const minUYU = (Number(rubro.minUI) || 0) * uiVal;

    const esObra =
      Boolean(rubro.divide4Etapas) ||
      rubro.categoria === 'OBRA' ||
      rubro.categoria === 'REFORMA';

    const unitUIEfectivo = esObra
      ? ((Number(rubro.costoObraUsdM2) || 0) * ((Number(rubro.pctHonObra) || 0) / 100) * usdVal) / uiVal
      : Number(rubro.unitUI) > 0
      ? Number(rubro.unitUI)
      : (Number(rubro.minUI) || 0) / 200;

    const montoPorM2UYU = sup * unitUIEfectivo * (1 - descM2 / 100) * uiVal;
    const usaPorM2 = montoPorM2UYU > minUYU;
    const base100UYU = Math.max(montoPorM2UYU, minUYU);

    if (esObra) {
      const p1Rel = (Number(rubro.pAnte) || 15) / 100;
      const p2Rel = (Number(rubro.pPerm) || 25) / 100;
      const p3Rel = (Number(rubro.pEjec) || 25) / 100;
      const p4Rel = (Number(rubro.pDir) || 35) / 100;
      const facEt =
        (etapasSel.e1 ? p1Rel : 0) +
        (etapasSel.e2 ? p2Rel : 0) +
        (etapasSel.e3 ? p3Rel : 0) +
        (etapasSel.e4 ? p4Rel : 0);

      const base100ConDtoExtra = base100UYU * (1 - descExtra / 100);
      const e1 = etapasSel.e1 ? base100ConDtoExtra * p1Rel : 0;
      const e2 = etapasSel.e2 ? base100ConDtoExtra * p2Rel : 0;
      const e3 = etapasSel.e3 ? base100ConDtoExtra * p3Rel : 0;
      const e4 = etapasSel.e4 ? base100ConDtoExtra * p4Rel : 0;
      const totalUYU = base100UYU * facEt * (1 - descExtra / 100);
      const costoObraUSD = sup * (Number(rubro.costoObraUsdM2) || 0);
      const pctBase = Number(rubro.pctHonObra) || 8.0;

      return {
        montoUYU: totalUYU,
        montoFull4EtapasUYU: base100ConDtoExtra,
        costoObraUSD,
        criterioTexto: usaPorM2 ? 'Por m²' : 'Honorario mínimo',
        descM2: usaPorM2 ? descM2 : 0,
        unitarioUYU: unitUIEfectivo * (1 - descM2 / 100) * facEt * uiVal,
        etapas: {
          e1,
          e2,
          e3,
          e4,
          p1: p1Rel * pctBase,
          p2: p2Rel * pctBase,
          p3: p3Rel * pctBase,
          p4: p4Rel * pctBase,
          pctTotalObra: facEt * pctBase
        }
      };
    }

    const montoFinalUYU = base100UYU * (1 - descExtra / 100);
    return {
      montoUYU: montoFinalUYU,
      montoFull4EtapasUYU: montoFinalUYU,
      costoObraUSD: 0,
      criterioTexto: usaPorM2 ? 'Por m²' : 'Honorario mínimo',
      descM2: usaPorM2 ? descM2 : 0,
      unitarioUYU: unitUIEfectivo * (1 - descM2 / 100) * uiVal,
      etapas: { e1: 0, e2: 0, e3: 0, e4: 0, p1: 0, p2: 0, p3: 0, p4: 0, pctTotalObra: 0 }
    };
  };

  const rubrosFiltradosBuscador = useMemo(() => {
    const q = normalizarTexto(busquedaRubro);
    if (!q) return rubrosEfectivos;
    return rubrosEfectivos.filter((r) =>
      normalizarTexto(`${r.nombre} ${r.categoria}`).includes(q)
    );
  }, [rubrosEfectivos, busquedaRubro]);

  useEffect(() => {
    setIndiceRubroActivo(0);
  }, [busquedaRubro, rubrosFiltradosBuscador.length]);

  useEffect(() => {
    if (mostrarDropdownRubros && itemDropdownRefs.current[indiceRubroActivo]) {
      itemDropdownRefs.current[indiceRubroActivo].scrollIntoView({ block: 'nearest' });
    }
  }, [indiceRubroActivo, mostrarDropdownRubros]);

  const rubroElegidoObj = useMemo(
    () => rubrosEfectivos.find((r) => r.id === rubroElegidoId) || null,
    [rubrosEfectivos, rubroElegidoId]
  );

  const previewMontoTrabajoUYU = useMemo(() => {
    if (!rubroElegidoObj) return 0;
    return calcularMontoItemUYU(rubroElegidoObj, supInput, descExtraInput).montoUYU;
  }, [rubroElegidoObj, supInput, descExtraInput, cotizaciones, etapasActivas]);

  const previewRecomendadoOficialUYU = useMemo(() => {
    if (!rubroElegidoObj?.esAjustadoLocal || !rubroElegidoObj?.oficialRef) return null;
    return calcularMontoItemUYU(rubroElegidoObj.oficialRef, supInput, descExtraInput).montoUYU;
  }, [rubroElegidoObj, supInput, descExtraInput, cotizaciones, etapasActivas]);

  const itemsCalculados = useMemo(() => {
    const catMap = new Map(rubrosEfectivos.map((r) => [r.id, r]));
    return itemsCotizados.map((it) => {
      const rub = catMap.get(it.rubroId) || it.rubroSnapshot;
      const calc = calcularMontoItemUYU(rub, it.sup, it.descExtra, etapasActivas);
      const calcOficial =
        rub?.esAjustadoLocal && rub?.oficialRef
          ? calcularMontoItemUYU(rub.oficialRef, it.sup, it.descExtra, etapasActivas)
          : null;
      return { ...it, rubro: rub, calc, calcOficial };
    });
  }, [itemsCotizados, rubrosEfectivos, cotizaciones, etapasActivas]);

  const itemsObraReforma = useMemo(
    () =>
      itemsCalculados.filter(
        (x) =>
          x.rubro?.divide4Etapas ||
          x.rubro?.categoria === 'OBRA' ||
          x.rubro?.categoria === 'REFORMA'
      ),
    [itemsCalculados]
  );

  const totalesHonorarios = useMemo(() => {
    const subtotalUYU = itemsCalculados.reduce((acc, it) => acc + it.calc.montoUYU, 0);
    const ivaUYU = subtotalUYU * ((Number(ivaPct) || 0) / 100);
    const totalConIvaUYU = subtotalUYU + ivaUYU;
    const montoEstimadoObraUSD = itemsObraReforma.reduce((acc, it) => acc + it.calc.costoObraUSD, 0);
    const montoEstimadoObraUYU = montoEstimadoObraUSD * (Number(cotizaciones.usdBrou) || 42.7);
    const supObraTotal = itemsObraReforma.reduce((acc, it) => acc + parseNum(it.sup), 0);
    const e1Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e1, 0);
    const e2Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e2, 0);
    const e3Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e3, 0);
    const e4Total = itemsObraReforma.reduce((acc, it) => acc + it.calc.etapas.e4, 0);

    return {
      subtotalUYU,
      ivaUYU,
      totalConIvaUYU,
      montoEstimadoObraUSD,
      montoEstimadoObraUYU,
      supObraTotal,
      e1Total,
      e2Total,
      e3Total,
      e4Total
    };
  }, [itemsCalculados, itemsObraReforma, ivaPct, cotizaciones.usdBrou]);

  const montosGastosUYU = useMemo(() => {
    const mun = calcularGastoMunicipalUYU(gastos.municipal, cotizaciones);
    const dnb = calcularGastoBomberosUYU(gastos.bomberos, cotizaciones);
    const bps =
      (Number(gastos.bps.mesesGestoria) || 0) * (Number(gastos.bps.costoMesGestoria) || 8500) +
      (Number(gastos.bps.jornalesEstimados) || 0) * (Number(gastos.bps.valorJornal) || 0);
    const planos =
      (Number(gastos.planos.laminas) || 0) * (Number(gastos.planos.precioLamina) || 0) +
      (Number(gastos.planos.calcoEscaneo) || 0);
    const timbres =
      (Number(gastos.timbres.cantidad) || 0) * (Number(gastos.timbres.valorUnitario) || 0) +
      (Number(gastos.timbres.extra) || 0);
    const viaticos =
      (Number(gastos.viaticos.visitas) || 0) *
      ((Number(gastos.viaticos.kmPorViaje) || 0) * (Number(gastos.viaticos.precioKm) || 5) +
        (Number(gastos.viaticos.peajesPorViaje) || 0));
    const asesores =
      (Number(gastos.asesores.hidraulico) || 0) +
      (Number(gastos.asesores.transito) || 0) +
      (Number(gastos.asesores.estructura) || 0);

    const totalActivos =
      (gastos.municipal.activo ? mun.total : 0) +
      (gastos.bomberos.activo ? dnb.total : 0) +
      (gastos.bps.activo ? bps : 0) +
      (gastos.planos.activo ? planos : 0) +
      (gastos.timbres.activo ? timbres : 0) +
      (gastos.viaticos.activo ? viaticos : 0) +
      (gastos.asesores.activo ? asesores : 0);

    return {
      municipal: mun.total,
      municipalDetalle: mun.detalle,
      bomberos: dnb.total,
      bomberosDetalle: dnb.detalle,
      bps,
      planos,
      timbres,
      viaticos,
      asesores,
      totalActivos
    };
  }, [gastos, cotizaciones]);

  const totalGeneralConGastosUYU = totalesHonorarios.totalConIvaUYU + montosGastosUYU.totalActivos;

  const categoriasActivasTexto = useMemo(() => {
    const cats = Array.from(new Set(itemsCalculados.map((x) => x.rubro?.categoria).filter(Boolean)));
    return cats.length ? cats.join(' + ') : 'TRAMITE';
  }, [itemsCalculados]);

  // Generador automático de la Sección 4
  const borradorAutoSeccion4 = useMemo(() => {
    const tieneObra = itemsCalculados.some(
      (x) => x.rubro?.categoria === 'OBRA' || x.rubro?.categoria === 'REFORMA' || x.rubro?.divide4Etapas
    );
    const tieneDNB = itemsCalculados.some((x) => x.rubro?.categoria === 'HABILITACION BOMBEROS');
    const tieneRegu = itemsCalculados.some((x) => x.rubro?.categoria === 'REGULARIZACION');
    const tieneHF = itemsCalculados.some((x) => x.rubro?.categoria === 'HABILITACION FUNCIONAMIENTO');
    const tieneBPS = itemsCalculados.some(
      (x) => x.rubro?.categoria === 'TRAMITE' && normalizarTexto(x.rubro?.nombre).includes('bps')
    );
    const tieneTram = itemsCalculados.some(
      (x) => x.rubro?.categoria === 'TRAMITE' && !normalizarTexto(x.rubro?.nombre).includes('bps')
    );

    const costoTot = totalesHonorarios.montoEstimadoObraUSD;
    const pctRel = (k, def) => {
      if (costoTot <= 0) return def;
      const sum = itemsObraReforma.reduce(
        (acc, it) =>
          acc +
          it.calc.costoObraUSD *
            ((Number(it.rubro?.pctHonObra) || 8) / 100) *
            ((Number(it.rubro?.[k]) || 25) / 100),
        0
      );
      return (sum / costoTot) * 100;
    };
    const p1 = pctRel('pAnte', 1.2);
    const p2 = pctRel('pPerm', 2.0);
    const p3 = pctRel('pEjec', 2.0);
    const p4 = pctRel('pDir', 2.8);
    const pTot =
      (etapasActivas.e1 ? p1 : 0) +
      (etapasActivas.e2 ? p2 : 0) +
      (etapasActivas.e3 ? p3 : 0) +
      (etapasActivas.e4 ? p4 : 0);

    let txt = '[FORMA DE PAGO]\n';
    txt += tieneObra
      ? '• 50 % al confirmar cada etapa, 50 % al terminar la misma.\n'
      : '• 50 % al confirmar el presupuesto, 40 % al presentar el trámite ante los organismos y 10 % al aprobarse.\n';
    const datosContactoCobro = [
      estudio.cuentaBanco?.trim() ? `Cuenta: ${estudio.cuentaBanco.trim()}` : '',
      estudio.whatsapp?.trim() ? `WhatsApp: ${estudio.whatsapp.trim()}` : ''
    ]
      .filter(Boolean)
      .join(' | ');
    txt += `• Para ajuste de pagos se toma como referencia la Unidad Indexada del día (${fechaPresupuesto}) — COTIZACIÓN U.I.: $ ${cotizaciones.ui} | DÓLAR BROU: $ ${cotizaciones.usdBrou}${datosContactoCobro ? ` | ${datosContactoCobro}` : ''}\n`;
    txt += '• Los gastos extras y municipales están sujetos a liquidación por parte de los organismos, pagando los mismos en red de cobranza.\n';

    if (tieneObra) {
      txt += '• De existir una diferencia importante entre el costo estimado y el costo real cotizado por las empresas, a solicitud del cliente se pueden recalcular los honorarios para asimilarlos a los precios obtenidos para la realización de la obra, incluso considerando la realización de la obra en etapas.\n\n';
      txt += `[DESCRIPCIÓN DE PROYECTO]\n${descProyecto || INITIAL_DESCRIPCION_PROYECTO}\n\n`;
      txt += `[DESCRIPCIÓN DE ETAPAS (Porcentajes sobre Costo de Obra: Total ${fmtPct(pTot)})]\n`;
      if (etapasActivas.e1) {
        txt += `[${fmtPct(p1)}  Anteproyecto (Tiempo estimado: 15 días)]\nSe realizará una propuesta arquitectónica de acuerdo a las afectaciones normativas vigentes. Se entregarán planos a escala 1/100 en formato papel y digital PDF. Incluye fachadas, cortes y plantas (no incluye perspectivas). Esta etapa no incluye el relevamiento ni digitalización de lo existente.\n`;
      }
      if (etapasActivas.e3) {
        txt += `[${fmtPct(p3)}  Proyecto Ejecutivo (Tiempo estimado: 30 días)]\nConsiste en la confección de los recaudos necesarios para la realización y cotización de la obra: Memoria constructiva, Planos generales, Albañilería esc. 1:50, Sanitarias esc. 1:50, Anteproyecto Eléctricas esc. 1:50 y Planillas de carpinterías, cocina y baños esc. 1:20.\n`;
      }
      if (etapasActivas.e2) {
        txt += `[${fmtPct(p2)}  Permiso ante organismos (Tiempo estimado: presentación 15 días)]\nIncluye presentación y seguimiento del permiso de construcción ante organismos públicos: Planos Municipales, planos BPS, formularios, Albañilería esc. 1:100 e Instalaciones Sanitarias esc. 1:100.\n`;
      }
      if (etapasActivas.e4) {
        txt += `[${fmtPct(p4)}  Dirección de Obra (Tiempo estimado: 3 meses de obra)]\nSeguimiento y control de ejecución de obra y ajustes de proyecto sobre variantes que puedan surgir. Se estima una (1) visita por semana a obra.\n`;
      }
      txt += '\n[GASTOS EXTRAS Y NOTAS DE OBRA]\n• Gastos extras: Gestoría para tramitación en BPS, planos, timbres, perspectivas (USD 100 c/u), costos de organismos públicos, certificados notariales y asesores de estructura / hidráulico.\n• NOTA 1: En caso de actividad comercial no incluye habilitaciones de funcionamiento ni de bomberos.\n• NOTA 2: El titular deberá presentar Certificado Notarial y Tributos Municipales al día.\n';
    }
    if (tieneDNB) {
      txt += '\n[NOTAS CORRESPONDIENTES A DIRECCIÓN NACIONAL DE BOMBEROS (DNB)]\n• Gastos extras son estimados; dependen de la cantidad de personas a capacitar y la categoría del establecimiento, sujeto a liquidación por Bomberos.\n• No incluye asesores extras ni plan de evacuación. El titular deberá presentar Cédula, boleta de extintores, medidas de detección y Firma técnica (Form. A4) de Electricista autorizado por UTE.\n';
    }
    if (tieneBPS) {
      txt += '\n[NOTAS CORRESPONDIENTES A LA GESTIÓN ANTE BPS]\n• El cálculo final de jornales será definido por BPS. El titular deberá presentar Minuta notarial según modelo BPS y Cédula. Se entregan formularios F1, F3 y F6 con firma técnica.\n• IMPORTANTE: EN LOS HONORARIOS NO SE INCLUYE GESTORÍA ANTE BPS.\n';
    }
    if (tieneRegu) {
      txt += '\n[NOTAS CORRESPONDIENTES A REGULARIZACIÓN MUNICIPAL (INTENDENCIA)]\n• De no cumplir con normativas municipales se solicitará tolerancia con los recargos que la Intendencia disponga. El titular deberá presentar Minuta notarial y Tributos municipales al día. NO INCLUYE ASESORES.\n';
    }
    if (tieneHF) {
      txt += '\n[NOTAS CORRESPONDIENTES A HABILITACIÓN DE FUNCIONAMIENTO COMERCIAL]\n• El titular deberá presentar Minuta notarial, Tributos municipales al día y Contrato con empresa recolectora de residuos comerciales.\n';
    }
    if (tieneTram) {
      txt += '\n[NOTAS DE TRÁMITES TÉCNICOS Y DIGITALIZACIÓN]\n• El titular deberá presentar planos antecedentes registrados en BPS o Intendencia y Tributos municipales al día. Plazo estimado: 10 a 15 días hábiles.\n';
    }
    return txt.trim();
  }, [
    itemsCalculados,
    itemsObraReforma,
    totalesHonorarios.montoEstimadoObraUSD,
    etapasActivas,
    fechaPresupuesto,
    cotizaciones,
    estudio.cuentaBanco,
    estudio.whatsapp,
    descProyecto
  ]);

  const textoFinalSeccion4 = textoSeccion4Personalizado.trim()
    ? textoSeccion4Personalizado
    : borradorAutoSeccion4;

  const propuestasPendientesCount = useMemo(
    () => propuestasMatriz.filter((p) => p.status === 'PENDIENTE').length,
    [propuestasMatriz]
  );

  // ============================================================================
  // ACCIONES DE RUBROS, AJUSTES LOCALES + PROPUESTAS ADMIN Y EXCEL MATRIZ_LOCAL
  // ============================================================================
  const agregarRubroALista = () => {
    if (!rubroElegidoObj) {
      if (busquedaRubro.trim()) {
        setNuevoRubroForm((p) => ({ ...p, nombre: busquedaRubro.trim() }));
        setModalNuevoRubroOpen(true);
        mostrarToast(`"${busquedaRubro.trim()}" no está en la matriz: crealo aquí`, 'warn');
      } else {
        mostrarToast('Seleccioná un rubro del buscador primero', 'warn');
      }
      return;
    }
    const sup = parseNum(supInput);
    const descExtra = parseNum(descExtraInput);

    setItemsCotizados((prev) => [
      ...prev,
      {
        id: 'it-' + Date.now(),
        rubroId: rubroElegidoObj.id,
        rubroSnapshot: rubroElegidoObj,
        sup,
        descExtra
      }
    ]);

    if (rubroElegidoObj.divide4Etapas && sup > 0) {
      setGastos((prev) => ({
        ...prev,
        municipal: { ...prev.municipal, supObra: sup },
        bomberos: { ...prev.bomberos, superficie: sup }
      }));
    } else if (rubroElegidoObj.categoria === 'REGULARIZACION' && sup > 0) {
      setGastos((prev) => ({
        ...prev,
        municipal: { ...prev.municipal, supRegu: sup }
      }));
    }

    setBusquedaRubro('');
    setRubroElegidoId('');
    setSupInput('');
    setDescExtraInput('');
    mostrarToast(`Agregado: ${rubroElegidoObj.nombre}`);
  };

  const guardarNuevoRubroEnCatalogo = async (e) => {
    e.preventDefault();
    if (!nuevoRubroForm.nombre.trim()) return;
    const esObra = nuevoRubroForm.categoria === 'OBRA' || nuevoRubroForm.categoria === 'REFORMA';
    const p1 = parseNum(nuevoRubroForm.pAnte);
    const p2 = parseNum(nuevoRubroForm.pPerm);
    const p3 = parseNum(nuevoRubroForm.pEjec);
    const p4 = parseNum(nuevoRubroForm.pDir);
    if (esObra && Math.abs(p1 + p2 + p3 + p4 - 100) > 0.5) {
      mostrarToast('La suma de las 4 etapas debe ser 100%', 'warn');
      return;
    }

    const nuevo = {
      id: 'r-custom-' + Date.now(),
      nombre: nuevoRubroForm.nombre.trim(),
      minUI: parseNum(nuevoRubroForm.minUI),
      unitUI: esObra ? 0 : parseNum(nuevoRubroForm.unitUI),
      costoObraUsdM2: esObra ? parseNum(nuevoRubroForm.costoObraUsdM2) : 0,
      pctHonObra: esObra ? parseNum(nuevoRubroForm.pctHonObra) : 0,
      divide4Etapas: esObra,
      pAnte: esObra ? p1 : 0,
      pPerm: esObra ? p2 : 0,
      pEjec: esObra ? p3 : 0,
      pDir: esObra ? p4 : 0,
      categoria: nuevoRubroForm.categoria || 'TRAMITE'
    };

    if (isAdminSession) {
      await guardarCatalogoEnNube([...rubrosCatalogo, nuevo]);
      mostrarToast(`Rubro "${nuevo.nombre}" oficializado en la Matriz Global`);
    } else {
      const nextPriv = [...rubrosPrivadosUsuario, nuevo];
      setRubrosPrivadosUsuario(nextPriv);
      try {
        localStorage.setItem(`hon_priv_rubros_${currentAccount?.id}`, JSON.stringify(nextPriv));
      } catch {}
      await registrarPropuestaMatriz({
        id: 'pr-' + Date.now(),
        tipo: 'NUEVO',
        status: 'PENDIENTE',
        nombreRubro: nuevo.nombre,
        rubroPropuesto: nuevo,
        arquitecto: estudio.arquitectoFirma || currentAccount?.nombre || 'Arquitecto',
        email: currentAccount?.email || '',
        createdAt: new Date().toISOString()
      });
      mostrarToast(`"${nuevo.nombre}" guardado para vos (*) y enviado a autorización Admin`);
    }

    setModalNuevoRubroOpen(false);
    setNuevoRubroForm({
      nombre: '',
      rubroBaseId: '',
      minUI: 2000,
      unitUI: 10,
      costoObraUsdM2: 1000,
      pctHonObra: 8,
      pAnte: 15,
      pPerm: 25,
      pEjec: 25,
      pDir: 35,
      categoria: 'TRAMITE'
    });
  };

  const guardarAjusteRubroMatriz = async () => {
    if (!modalEditarRubroMatriz) return;
    const { rubroId, nombre, esObra, minUI, unitUI, costoObraUsdM2, pctHonObra, oficialRef } =
      modalEditarRubroMatriz;
    const valoresNuevos = {
      minUI: parseNum(minUI),
      ...(esObra
        ? { costoObraUsdM2: parseNum(costoObraUsdM2), pctHonObra: parseNum(pctHonObra) }
        : { unitUI: parseNum(unitUI) })
    };

    if (isAdminSession) {
      const next = rubrosCatalogo.map((r) => (r.id === rubroId ? { ...r, ...valoresNuevos } : r));
      await guardarCatalogoEnNube(next);
      mostrarToast(`Rubro "${nombre}" actualizado oficialmente para todos`);
    } else {
      const nextOv = { ...overridesRubrosUsuario, [rubroId]: valoresNuevos };
      setOverridesRubrosUsuario(nextOv);
      try {
        localStorage.setItem(`hon_overrides_${currentAccount?.id}`, JSON.stringify(nextOv));
      } catch {}
      await registrarPropuestaMatriz({
        id: 'pr-adj-' + Date.now(),
        tipo: 'AJUSTE',
        status: 'PENDIENTE',
        rubroId,
        nombreRubro: nombre,
        esObra,
        valoresOficiales: oficialRef
          ? {
              minUI: oficialRef.minUI,
              unitUI: oficialRef.unitUI,
              costoObraUsdM2: oficialRef.costoObraUsdM2,
              pctHonObra: oficialRef.pctHonObra
            }
          : null,
        valoresNuevos,
        arquitecto: estudio.arquitectoFirma || currentAccount?.nombre || 'Arquitecto',
        email: currentAccount?.email || '',
        createdAt: new Date().toISOString()
      });
      mostrarToast('Ajuste guardado para vos (*) · Valor oficial mantenido como referencia');
    }
    setModalEditarRubroMatriz(null);
  };

  const restaurarRecomendadoRubro = (rubroId) => {
    const nextOv = { ...overridesRubrosUsuario };
    delete nextOv[rubroId];
    setOverridesRubrosUsuario(nextOv);
    try {
      localStorage.setItem(`hon_overrides_${currentAccount?.id}`, JSON.stringify(nextOv));
    } catch {}
    setModalEditarRubroMatriz(null);
    mostrarToast('Valores restaurados al Recomendado de la Matriz Oficial');
  };

  const importarMatrizLocalExcel = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const XLSX = await cargarSheetJs();
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const sheetName =
        wb.SheetNames.find((n) => normalizarTexto(n).includes('matriz')) || wb.SheetNames[0];
      const ws = wb.Sheets[sheetName];
      const filas = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

      const importados = [];
      let headerIdx = -1;
      for (let i = 0; i < Math.min(12, filas.length); i++) {
        const joined = (filas[i] || []).map((c) => normalizarTexto(c)).join(' ');
        if (joined.includes('detalle del rubro') || joined.includes('honorario minimo')) {
          headerIdx = i;
          break;
        }
      }

      if (headerIdx >= 0) {
        for (let r = headerIdx + 1; r < filas.length; r++) {
          const row = filas[r] || [];
          const nombre = String(row[1] ?? '').trim();
          if (!nombre) continue;
          const minUI = parseNum(row[2]);
          const costoObraUsdM2 = parseNum(row[4]);
          const unitUI = parseNum(row[5]);
          let pctHonObra = parseNum(row[6]);
          if (pctHonObra > 0 && pctHonObra < 1) pctHonObra = Number((pctHonObra * 100).toFixed(2));
          const divide4Etapas = normalizarTexto(row[8]) === 'si';
          let pAnte = parseNum(row[9]);
          let pPerm = parseNum(row[10]);
          let pEjec = parseNum(row[11]);
          let pDir = parseNum(row[12]);
          if (pAnte > 0 && pAnte <= 1) pAnte *= 100;
          if (pPerm > 0 && pPerm <= 1) pPerm *= 100;
          if (pEjec > 0 && pEjec <= 1) pEjec *= 100;
          if (pDir > 0 && pDir <= 1) pDir *= 100;
          const categoria = String(row[13] ?? '').trim() || (divide4Etapas ? 'OBRA' : 'TRAMITE');

          importados.push({
            id: `r-xl-${r}`,
            nombre,
            minUI,
            costoObraUsdM2,
            unitUI,
            pctHonObra,
            divide4Etapas,
            pAnte: pAnte || (divide4Etapas ? 15 : 0),
            pPerm: pPerm || (divide4Etapas ? 25 : 0),
            pEjec: pEjec || (divide4Etapas ? 25 : 0),
            pDir: pDir || (divide4Etapas ? 35 : 0),
            categoria
          });
        }
      }

      if (importados.length > 0) {
        await guardarCatalogoEnNube(importados);
        mostrarToast(`Importados ${importados.length} rubros desde "${sheetName}"`);
      } else {
        mostrarToast('No se encontraron rubros en la hoja MATRIZ_LOCAL', 'warn');
      }
    } catch (err) {
      mostrarToast(`Error leyendo Excel: ${err?.message || 'formato inválido'}`, 'warn');
    }
    e.target.value = '';
  };

  const crearNuevaPropuesta = async () => {
    if (!coleccionCuenta) return;
    const nuevaId = 'prop_' + Date.now();
    const nueva = {
      numeroPresupuesto: String(Math.floor(26120000 + Math.random() * 9000)),
      fechaPresupuesto: HOY_ISO,
      cliente: { nombre: '', ubicacion: '', padron: '' },
      monedaPdf: 'UYU',
      ivaPct: 22,
      itemsCotizados: [],
      etapasActivas: { e1: true, e2: true, e3: true, e4: true },
      gastos: INITIAL_GASTOS_CONFIG,
      descProyecto: INITIAL_DESCRIPCION_PROYECTO,
      textoSeccion4Personalizado: '',
      updatedAt: new Date().toISOString()
    };
    if (db) {
      await setDoc(doc(db, 'artifacts', appId, 'public', 'data', coleccionCuenta, nuevaId), nueva);
    } else {
      const next = [{ id: nuevaId, ...nueva }, ...propuestasCloud];
      setPropuestasCloud(next);
      localStorage.setItem(`hon_${coleccionCuenta}`, JSON.stringify(next));
    }
    cargarPropuestaEnMemoria({ id: nuevaId, ...nueva });
    setModalMisPropuestasOpen(false);
    mostrarToast('Nuevo presupuesto en blanco creado');
  };

  const eliminarPropuesta = async (id) => {
    if (propuestasCloud.length <= 1) {
      mostrarToast('Debe quedar al menos un presupuesto activo', 'warn');
      return;
    }
    if (db) {
      await deleteDoc(doc(db, 'artifacts', appId, 'public', 'data', coleccionCuenta, id));
    } else {
      const next = propuestasCloud.filter((p) => p.id !== id);
      setPropuestasCloud(next);
      localStorage.setItem(`hon_${coleccionCuenta}`, JSON.stringify(next));
    }
    if (id === activePropId) {
      const otra = propuestasCloud.find((p) => p.id !== id);
      if (otra) cargarPropuestaEnMemoria(otra);
    }
    mostrarToast('Presupuesto eliminado');
  };

  const actualizarPerfilEstudio = (parcial) => {
    setEstudio((prev) => {
      const next = { ...prev, ...parcial };
      if (currentAccount?.id) {
        try {
          localStorage.setItem(`hon_profile_${currentAccount.id}`, JSON.stringify(next));
        } catch {}
        if (db) {
          setDoc(
            doc(db, 'artifacts', appId, 'public', 'data', 'registered_accounts', currentAccount.id),
            { estudioProfile: next, updatedAt: new Date().toISOString() },
            { merge: true }
          ).catch(() => {});
        }
      }
      return next;
    });
  };

  // ============================================================================
  // PORTAL DE ACCESO
  // ============================================================================
  if (!authReady) {
    return (
      <div className="min-h-screen bg-neutral-950 text-white flex items-center justify-center text-sm">
        Cargando Presupuestador de Honorarios...
      </div>
    );
  }

  if (!currentAccount) {
    return (
      <AuthPortalHonorarios
        fbUser={fbUser}
        registeredUsers={registeredUsers}
        claveMaestra={claveMaestra}
        onRegisterLocal={(nueva) => {
          setRegisteredUsers((prev) => {
            const next = [nueva, ...prev.filter((x) => x.id !== nueva.id)];
            try {
              localStorage.setItem('hon_users_v1', JSON.stringify(next));
            } catch {}
            return next;
          });
        }}
        onLoginSuccess={(acc, isAdm) => {
          setCurrentAccount(acc);
          setIsAdminSession(Boolean(isAdm));
          mostrarToast(isAdm ? 'Sesión Administrador activa' : `Bienvenido, ${acc.nombre}`);
        }}
      />
    );
  }

  const listaGastosCards = [
    { key: 'municipal', num: 1, label: `Mun. ${gastos.municipal.intendencia.slice(0, 3)}`, monto: montosGastosUYU.municipal },
    { key: 'bomberos', num: 2, label: 'Bomberos', monto: montosGastosUYU.bomberos },
    { key: 'bps', num: 3, label: 'BPS', monto: montosGastosUYU.bps },
    { key: 'planos', num: 4, label: 'Planos', monto: montosGastosUYU.planos },
    { key: 'timbres', num: 5, label: 'Timbres', monto: montosGastosUYU.timbres },
    { key: 'viaticos', num: 6, label: 'Viáticos', monto: montosGastosUYU.viaticos },
    { key: 'asesores', num: 7, label: 'Asesores', monto: montosGastosUYU.asesores }
  ];

  return (
    <div className="min-h-screen bg-[#FAFAFA] print:bg-white text-neutral-900 antialiased">
      <input
        ref={logoInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={async (e) => {
          const f = e.target.files?.[0];
          if (!f) return;
          try {
            const url = await comprimirLogo(f);
            actualizarPerfilEstudio({ logoUrl: url });
            mostrarToast('Logo del estudio guardado');
          } catch {
            mostrarToast('No se pudo cargar la imagen', 'warn');
          }
          e.target.value = '';
        }}
      />
      <input
        ref={excelInputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls"
        className="hidden"
        onChange={importarMatrizLocalExcel}
      />

      {/* ====================================================================
          BARRA SUPERIOR MINIMALISTA CON LOGO CUADRADO FIJO Y COTIZACIONES
      ==================================================================== */}
      <header className="bg-neutral-950 text-white border-b border-neutral-800/80 sticky top-0 z-30 print:hidden">
        <div className="max-w-7xl mx-auto px-5 py-2.5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3.5">
            <button
              type="button"
              onClick={() => logoInputRef.current?.click()}
              title="Clic para cargar o cambiar el logo de tu estudio (queda guardado para todos los presupuestos)"
              className={`group relative w-10 h-10 rounded-lg border flex items-center justify-center overflow-hidden shrink-0 transition ${
                estudio.logoUrl
                  ? 'bg-white border-neutral-700'
                  : 'bg-neutral-900 hover:bg-neutral-800 border-neutral-800'
              }`}
            >
              {estudio.logoUrl ? (
                <>
                  <img
                    src={estudio.logoUrl}
                    alt="Logo Estudio"
                    className="w-full h-full object-contain p-1"
                  />
                  <span className="absolute inset-0 bg-neutral-950/75 opacity-0 group-hover:opacity-100 text-[9px] font-medium text-white flex items-center justify-center transition">
                    Cambiar
                  </span>
                </>
              ) : (
                <div className="flex flex-col items-center justify-center text-neutral-400 group-hover:text-white">
                  <Upload className="w-3.5 h-3.5" />
                  <span className="text-[8px] font-medium uppercase tracking-wider mt-0.5">Logo</span>
                </div>
              )}
            </button>
            <div>
              <h1 className="text-sm font-semibold tracking-tight text-white">
                Presupuestador de Honorarios de Arquitectura
              </h1>
              <div className="flex items-center gap-2 text-[11px] text-neutral-400">
                <span>{currentAccount.nombre}</span>
                <span>·</span>
                <span className="inline-flex items-center gap-1">
                  {syncState === 'guardando' && <Cloud className="w-3 h-3 text-neutral-300 animate-pulse" />}
                  {syncState === 'sincronizado' && <CheckCircle2 className="w-3 h-3 text-neutral-400" />}
                  {syncState === 'error' && <AlertTriangle className="w-3 h-3 text-neutral-400" />}
                  {syncState === 'guardando' ? 'Guardando...' : 'Sincronizado'}
                </span>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-[11px] bg-neutral-900/90 border border-neutral-800 rounded-lg px-3 py-1">
            <div className="flex items-center gap-1.5">
              <span className="text-neutral-400 font-medium">U.I.</span>
              <NumericInput
                value={cotizaciones.ui}
                decimals={4}
                unit="$"
                onChange={(val) =>
                  guardarCatalogoEnNube(rubrosCatalogo, {
                    ...cotizaciones,
                    ui: parseNum(val) || 6.7291
                  })
                }
                className="!bg-neutral-950 !border-neutral-800 !px-2 !py-0.5 w-24"
                inputClassName="!text-neutral-100 !text-[11px]"
                unitClassName="!text-neutral-500 !text-[10px]"
              />
            </div>
            <span className="text-neutral-800">|</span>
            <div className="flex items-center gap-1.5">
              <span className="text-neutral-400 font-medium">USD BROU</span>
              <NumericInput
                value={cotizaciones.usdBrou}
                decimals={2}
                unit="$"
                onChange={(val) =>
                  guardarCatalogoEnNube(rubrosCatalogo, {
                    ...cotizaciones,
                    usdBrou: parseNum(val) || 42.7
                  })
                }
                className="!bg-neutral-950 !border-neutral-800 !px-2 !py-0.5 w-20"
                inputClassName="!text-neutral-100 !text-[11px]"
                unitClassName="!text-neutral-500 !text-[10px]"
              />
            </div>
            <span className="text-neutral-800">|</span>
            <div className="flex items-center gap-1.5">
              <span className="text-neutral-400 font-medium">U.R.</span>
              <NumericInput
                value={cotizaciones.ur}
                decimals={0}
                unit="$"
                onChange={(val) =>
                  guardarCatalogoEnNube(rubrosCatalogo, {
                    ...cotizaciones,
                    ur: parseNum(val) || 1950
                  })
                }
                className="!bg-neutral-950 !border-neutral-800 !px-2 !py-0.5 w-20"
                inputClassName="!text-neutral-100 !text-[11px]"
                unitClassName="!text-neutral-500 !text-[10px]"
              />
            </div>
          </div>

          <div className="flex items-center gap-1.5">
            {isAdminSession && (
              <button
                type="button"
                onClick={() => setVistaAdminOpen((v) => !v)}
                className={`px-3 py-1.5 rounded-lg text-xs font-medium inline-flex items-center gap-1.5 border transition ${
                  vistaAdminOpen
                    ? 'bg-white text-neutral-950 border-white'
                    : 'bg-neutral-900 hover:bg-neutral-800 text-neutral-200 border-neutral-800'
                }`}
              >
                <ShieldCheck className="w-3.5 h-3.5" />
                <span>Autorizaciones ({propuestasPendientesCount})</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => setModalMisPropuestasOpen(true)}
              className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 border border-neutral-800 text-neutral-200 text-xs font-medium inline-flex items-center gap-1.5 transition"
            >
              <FolderOpen className="w-3.5 h-3.5 text-neutral-400" />
              <span>Mis Presupuestos ({propuestasCloud.length})</span>
            </button>
            <button
              type="button"
              onClick={() => {
                setCurrentAccount(null);
                setIsAdminSession(false);
              }}
              className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 border border-neutral-800 text-neutral-400 hover:text-white text-xs font-medium inline-flex items-center gap-1 transition"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span>Salir</span>
            </button>
          </div>
        </div>
      </header>

      {/* ====================================================================
          CONTENIDO INTERACTIVO EN PANTALLA
      ==================================================================== */}
      <main className="max-w-7xl mx-auto px-5 py-5 space-y-4 print:hidden">
        {isAdminSession && vistaAdminOpen && (
          <section className="bg-white border border-neutral-900 rounded-xl p-4 space-y-3 shadow-sm text-xs">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-neutral-200 pb-2.5">
              <div>
                <h2 className="font-semibold text-sm text-neutral-900">
                  Panel de Autorización de Rubros y Tarifas — Matriz Nube
                </h2>
                <p className="text-[11px] text-neutral-500">
                  Los rubros nuevos o modificados por arquitectos quedan privados con marca <strong>(*)</strong> hasta que los oficialices aquí para todos.
                </p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => excelInputRef.current?.click()}
                  className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 text-white font-medium inline-flex items-center gap-1.5"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" />
                  <span>Cargar Excel Matriz</span>
                </button>
                <button
                  type="button"
                  onClick={() => setVistaAdminOpen(false)}
                  className="px-2.5 py-1.5 rounded-lg border border-neutral-200 bg-white font-medium text-neutral-700 hover:bg-neutral-50"
                >
                  Cerrar
                </button>
              </div>
            </div>

            {propuestasMatriz.filter((p) => p.status === 'PENDIENTE').length === 0 ? (
              <div className="text-neutral-400 py-2">
                No hay cambios ni rubros nuevos pendientes de autorización.
              </div>
            ) : (
              <div className="divide-y divide-neutral-200 bg-neutral-50/70 rounded-lg border border-neutral-200">
                {propuestasMatriz
                  .filter((p) => p.status === 'PENDIENTE')
                  .map((prop) => (
                    <div key={prop.id} className="p-3 flex flex-wrap items-center justify-between gap-3">
                      <div className="space-y-0.5">
                        <div className="font-semibold text-neutral-900">
                          <span className="px-1.5 py-0.5 rounded bg-neutral-900 text-white text-[10px] mr-1.5">
                            {prop.tipo === 'NUEVO' ? 'RUBRO NUEVO' : 'AJUSTE TARIFA'}
                          </span>
                          {prop.nombreRubro}
                        </div>
                        <div className="text-neutral-500">
                          Enviado por: <strong className="text-neutral-800">{prop.arquitecto}</strong> ({prop.email})
                        </div>
                        {prop.tipo === 'AJUSTE' && prop.valoresNuevos && (
                          <div className="text-[11px] text-neutral-700 tabular-nums">
                            Propuesto: Mín. <strong>{fmtNum(prop.valoresNuevos.minUI)} U.I.</strong>
                            {prop.esObra
                              ? ` · Obra ${fmtNum(prop.valoresNuevos.costoObraUsdM2)} USD/m² · Hon. ${fmtPct(prop.valoresNuevos.pctHonObra)}`
                              : ` · Unit. ${fmtNum(prop.valoresNuevos.unitUI, 1)} U.I./m²`}
                            {prop.valoresOficiales && (
                              <span className="text-neutral-400 ml-2">
                                (Oficial: Mín. {fmtNum(prop.valoresOficiales.minUI)} U.I.
                                {prop.esObra
                                  ? ` · ${fmtNum(prop.valoresOficiales.costoObraUsdM2)} USD/m² · ${fmtPct(prop.valoresOficiales.pctHonObra)}`
                                  : ` · ${fmtNum(prop.valoresOficiales.unitUI, 1)} U.I./m²`}
                                )
                              </span>
                            )}
                          </div>
                        )}
                      </div>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={() => aprobarPropuestaMatrizAdmin(prop)}
                          className="px-3 py-1.5 rounded-lg bg-neutral-900 hover:bg-neutral-800 text-white font-medium"
                        >
                          Oficializar para todos
                        </button>
                        <button
                          type="button"
                          onClick={() => mantenerPrivadoPropuestaAdmin(prop)}
                          className="px-3 py-1.5 rounded-lg border border-neutral-200 bg-white text-neutral-700 font-medium hover:bg-neutral-50"
                        >
                          Dejar solo al usuario
                        </button>
                      </div>
                    </div>
                  ))}
              </div>
            )}
          </section>
        )}

        {/* BLOQUE 1: DATOS CLIENTE Y DATOS PARA PRESUPUESTO PDF */}
        <section className="bg-white rounded-xl border border-neutral-200/80 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)]">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 text-xs">
            <div className="lg:col-span-6 space-y-2.5">
              <div className="text-[10px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                Datos del Cliente / Obra
              </div>
              <div className="grid grid-cols-12 items-center gap-2">
                <label className="col-span-4 font-medium text-neutral-500">Nombre Cliente</label>
                <input
                  value={cliente.nombre}
                  onChange={(e) => setCliente({ ...cliente, nombre: e.target.value })}
                  placeholder="Nombre del cliente"
                  className="col-span-8 rounded-lg border border-neutral-200 bg-white px-3 py-1.5 font-medium text-neutral-900 placeholder:text-neutral-300 focus:outline-none focus:border-neutral-900"
                />
              </div>
              <div className="grid grid-cols-12 items-center gap-2">
                <label className="col-span-4 font-medium text-neutral-500">Ubicación</label>
                <input
                  value={cliente.ubicacion}
                  onChange={(e) => setCliente({ ...cliente, ubicacion: e.target.value })}
                  placeholder="Dirección de la obra / inmueble"
                  className="col-span-8 rounded-lg border border-neutral-200 bg-white px-3 py-1.5 text-neutral-900 placeholder:text-neutral-300 focus:outline-none focus:border-neutral-900"
                />
              </div>
              <div className="grid grid-cols-12 items-center gap-2">
                <label className="col-span-4 font-medium text-neutral-500">Padrón / N° Pres.</label>
                <input
                  value={cliente.padron}
                  onChange={(e) => setCliente({ ...cliente, padron: e.target.value })}
                  placeholder="N° Padrón"
                  className="col-span-4 rounded-lg border border-neutral-200 bg-white px-3 py-1.5 text-neutral-900 placeholder:text-neutral-300 focus:outline-none focus:border-neutral-900"
                />
                <input
                  value={numeroPresupuesto}
                  onChange={(e) => setNumeroPresupuesto(e.target.value)}
                  placeholder="N° Presupuesto"
                  className="col-span-4 rounded-lg border border-neutral-200 bg-neutral-50/70 px-3 py-1.5 font-mono text-neutral-600 focus:outline-none focus:border-neutral-900 focus:bg-white"
                />
              </div>
            </div>

            <div className="lg:col-span-6 space-y-2.5 lg:border-l lg:border-neutral-100 lg:pl-6">
              <div className="flex items-center justify-between">
                <span className="text-[10px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                  Para presupuesto PDF
                </span>
                <button
                  type="button"
                  onClick={() => setModalNuevoRubroOpen(true)}
                  className="px-2.5 py-1 rounded-lg border border-neutral-200 bg-neutral-50 hover:bg-neutral-100 font-medium text-neutral-700 text-[11px] transition"
                >
                  + Nuevo Rubro
                </button>
              </div>
              <div className="grid grid-cols-12 items-center gap-2">
                <label className="col-span-4 font-medium text-neutral-500">Nombre</label>
                <input
                  value={estudio.arquitectoFirma}
                  onChange={(e) => actualizarPerfilEstudio({ arquitectoFirma: e.target.value })}
                  placeholder="Nombre del profesional o estudio"
                  className="col-span-8 rounded-lg border border-neutral-200 bg-white px-3 py-1.5 font-medium text-neutral-900 placeholder:text-neutral-300 focus:outline-none focus:border-neutral-900"
                />
              </div>
              <div className="grid grid-cols-12 items-center gap-2">
                <label className="col-span-4 font-medium text-neutral-500">Cuenta Banco</label>
                <input
                  value={estudio.cuentaBanco}
                  onChange={(e) => actualizarPerfilEstudio({ cuentaBanco: e.target.value })}
                  placeholder="Ej: BROU CA 000000000-00000"
                  className="col-span-8 rounded-lg border border-neutral-200 bg-white px-3 py-1.5 text-neutral-900 placeholder:text-neutral-300 focus:outline-none focus:border-neutral-900"
                />
              </div>
              <div className="grid grid-cols-12 items-center gap-2">
                <label className="col-span-4 font-medium text-neutral-500">WhatsApp</label>
                <input
                  value={estudio.whatsapp}
                  onChange={(e) => actualizarPerfilEstudio({ whatsapp: e.target.value })}
                  placeholder="Ej: 099 000 000"
                  className="col-span-8 rounded-lg border border-neutral-200 bg-white px-3 py-1.5 text-neutral-900 placeholder:text-neutral-300 focus:outline-none focus:border-neutral-900"
                />
              </div>
            </div>
          </div>
        </section>

        {/* BLOQUE 2: INGRESAR PRESUPUESTO Y TABLA DE RUBROS COTIZADOS */}
        <section className="bg-white rounded-xl border border-neutral-200/80 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)] space-y-3.5">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="text-[10px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
              Ingresar Presupuesto · {rubrosEfectivos.length} rubros disponibles (doble clic en la tabla para editar)
            </div>
            <div className="inline-flex items-center p-0.5 rounded-lg bg-neutral-100 border border-neutral-200/70 text-[11px]">
              {['UYU', 'USD', 'UI'].map((m) => (
                <label
                  key={m}
                  className={`px-2.5 py-1 rounded-md cursor-pointer font-medium transition ${
                    monedaPdf === m
                      ? 'bg-neutral-950 text-white shadow-xs'
                      : 'text-neutral-500 hover:text-neutral-900'
                  }`}
                >
                  <input
                    type="radio"
                    name="monedaPdf"
                    checked={monedaPdf === m}
                    onChange={() => setMonedaPdf(m)}
                    className="sr-only"
                  />
                  {m === 'UYU' ? '$ UYU' : m === 'UI' ? 'U.I.' : 'USD'}
                </label>
              ))}
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-12 gap-2.5 items-end text-xs">
            <div className="md:col-span-5 relative">
              <label className="text-[10px] font-medium uppercase tracking-[0.06em] text-neutral-400">
                Rubro de Honorarios
              </label>
              <div className="relative mt-1">
                <Search className="w-3.5 h-3.5 text-neutral-400 absolute left-3 top-2.5" />
                <input
                  value={busquedaRubro}
                  onFocus={() => setMostrarDropdownRubros(true)}
                  onBlur={() => setTimeout(() => setMostrarDropdownRubros(false), 180)}
                  onChange={(e) => {
                    setBusquedaRubro(e.target.value);
                    setRubroElegidoId('');
                    setMostrarDropdownRubros(true);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'ArrowDown') {
                      e.preventDefault();
                      setMostrarDropdownRubros(true);
                      setIndiceRubroActivo((prev) =>
                        rubrosFiltradosBuscador.length > 0
                          ? (prev + 1) % rubrosFiltradosBuscador.length
                          : 0
                      );
                    } else if (e.key === 'ArrowUp') {
                      e.preventDefault();
                      setMostrarDropdownRubros(true);
                      setIndiceRubroActivo((prev) =>
                        rubrosFiltradosBuscador.length > 0
                          ? (prev - 1 + rubrosFiltradosBuscador.length) %
                            rubrosFiltradosBuscador.length
                          : 0
                      );
                    } else if (e.key === 'Enter') {
                      e.preventDefault();
                      if (mostrarDropdownRubros && rubrosFiltradosBuscador[indiceRubroActivo]) {
                        const elegido = rubrosFiltradosBuscador[indiceRubroActivo];
                        setRubroElegidoId(elegido.id);
                        setBusquedaRubro(elegido.nombre);
                        setMostrarDropdownRubros(false);
                      } else if (rubroElegidoObj) {
                        agregarRubroALista();
                      }
                    } else if (e.key === 'Escape') {
                      setMostrarDropdownRubros(false);
                    }
                  }}
                  placeholder="Ej: obra nueva vivienda, cocina, bomberos, informes técnicos..."
                  className="w-full pl-8 pr-3 py-1.5 rounded-lg border border-neutral-200 font-medium text-neutral-900 placeholder:text-neutral-300 focus:outline-none focus:border-neutral-900"
                />
              </div>
              {mostrarDropdownRubros && rubrosFiltradosBuscador.length > 0 && (
                <div className="absolute z-40 left-0 right-0 mt-1 bg-white border border-neutral-200 rounded-xl shadow-lg max-h-60 overflow-y-auto divide-y divide-neutral-100">
                  {rubrosFiltradosBuscador.map((r, idx) => {
                    const activo = idx === indiceRubroActivo;
                    return (
                      <button
                        key={r.id}
                        ref={(el) => {
                          itemDropdownRefs.current[idx] = el;
                        }}
                        type="button"
                        onMouseEnter={() => setIndiceRubroActivo(idx)}
                        onMouseDown={(e) => {
                          e.preventDefault();
                          setRubroElegidoId(r.id);
                          setBusquedaRubro(r.nombre);
                          setMostrarDropdownRubros(false);
                        }}
                        className={`w-full text-left px-3 py-2 flex items-center justify-between gap-2 transition ${
                          activo
                            ? 'bg-neutral-900 text-white'
                            : 'bg-white text-neutral-800 hover:bg-neutral-50'
                        }`}
                      >
                        <span className="font-medium truncate">
                          {r.nombre} {r.esAjustadoLocal ? '(*)' : ''}
                        </span>
                        <span className="text-[10px] opacity-70 shrink-0 tabular-nums">
                          {r.divide4Etapas
                            ? `${fmtPct(r.pctHonObra)} · ${fmtNum(r.costoObraUsdM2)} USD/m²`
                            : `Mín. ${fmtNum(r.minUI)} U.I. · ${fmtNum(r.unitUI, 1)} U.I./m²`}
                        </span>
                      </button>
                    );
                  })}
                </div>
              )}
            </div>

            <div className="md:col-span-1">
              <label className="text-[10px] font-medium uppercase tracking-[0.06em] text-neutral-400">
                Superficie
              </label>
              <NumericInput
                value={supInput}
                decimals={0}
                unit="m²"
                placeholder="0"
                onChange={(val) => setSupInput(val)}
                onEnter={agregarRubroALista}
                className="mt-1"
              />
            </div>

            <div className="md:col-span-1">
              <label className="text-[10px] font-medium uppercase tracking-[0.06em] text-neutral-400">
                Desc. Extra
              </label>
              <NumericInput
                value={descExtraInput}
                decimals={1}
                unit="%"
                placeholder="0,0"
                onChange={(val) => setDescExtraInput(val)}
                onEnter={agregarRubroALista}
                className="mt-1"
              />
            </div>

            <div className="md:col-span-2">
              <label className="text-[10px] font-medium uppercase tracking-[0.06em] text-neutral-400">
                Monto Trabajo
              </label>
              <div className="mt-1 w-full rounded-lg border border-neutral-200/80 bg-neutral-50 px-3 py-1.5 text-right font-semibold text-neutral-900 tabular-nums">
                {formatMoneda(previewMontoTrabajoUYU, monedaPdf, cotizaciones)}
              </div>
              {previewRecomendadoOficialUYU !== null && (
                <div className="text-[10px] font-medium text-neutral-500 text-right mt-0.5 tabular-nums">
                  Sugerido: {formatMoneda(previewRecomendadoOficialUYU, monedaPdf, cotizaciones)}
                </div>
              )}
            </div>

            <div className="md:col-span-3">
              <button
                type="button"
                onClick={agregarRubroALista}
                className="w-full py-1.5 px-4 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-medium text-xs tracking-wide inline-flex items-center justify-center gap-1.5 transition"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Agregar Rubro</span>
              </button>
            </div>
          </div>

          <div className="overflow-x-auto border border-neutral-200/80 rounded-lg">
            <table className="w-full text-xs">
              <thead className="bg-neutral-50 text-neutral-500 text-[10px] uppercase tracking-[0.06em] border-b border-neutral-200">
                <tr>
                  <th className="px-3 py-2.5 text-left font-semibold w-10">N°</th>
                  <th className="px-3 py-2.5 text-left font-semibold">Rubro Ingresado (doble clic para editar)</th>
                  <th className="px-3 py-2.5 text-right font-semibold w-24">Superficie</th>
                  <th className="px-3 py-2.5 text-center font-semibold w-28">Criterio</th>
                  <th className="px-3 py-2.5 text-center font-semibold w-24">Desc. m²</th>
                  <th className="px-3 py-2.5 text-center font-semibold w-24">Desc. Extra</th>
                  <th className="px-3 py-2.5 text-right font-semibold w-36">Monto Cotizado</th>
                  <th className="px-3 py-2.5 text-center font-semibold w-20">Acciones</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-neutral-100">
                {itemsCalculados.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-8 text-center text-neutral-400">
                      Todavía no hay rubros cargados. Buscá un rubro arriba y tocá <strong className="text-neutral-600">+ Agregar Rubro</strong>.
                    </td>
                  </tr>
                ) : (
                  itemsCalculados.map((it, idx) => (
                    <tr
                      key={it.id}
                      onClick={() => {
                        if (it.rubro?.esAjustadoLocal && it.calcOficial) {
                          setAvisoRecomendadoFila(
                            `(*) Rubro ajustado (sin autorizar)  |  Precio Recomendado Matriz: ${formatMoneda(it.calcOficial.montoUYU, monedaPdf, cotizaciones)}  (Cotizado: ${formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)})`
                          );
                        } else {
                          setAvisoRecomendadoFila('');
                        }
                      }}
                      onDoubleClick={() => {
                        if (!it.rubro) return;
                        setModalEditarRubroMatriz({
                          rubroId: it.rubro.id,
                          nombre: it.rubro.nombre,
                          esObra: Boolean(
                            it.rubro.divide4Etapas ||
                              it.rubro.categoria === 'OBRA' ||
                              it.rubro.categoria === 'REFORMA'
                          ),
                          minUI: it.rubro.minUI,
                          unitUI: it.rubro.unitUI,
                          costoObraUsdM2: it.rubro.costoObraUsdM2,
                          pctHonObra: it.rubro.pctHonObra,
                          esAjustadoLocal: Boolean(it.rubro.esAjustadoLocal),
                          oficialRef: it.rubro.oficialRef || it.rubro
                        });
                      }}
                      title="Doble clic para editar honorario mínimo / unitario de este rubro"
                      className="hover:bg-neutral-50/90 cursor-pointer transition-colors"
                    >
                      <td className="px-3 py-2.5 font-medium text-neutral-400 tabular-nums">
                        {String(idx + 1).padStart(2, '0')}
                      </td>
                      <td className="px-3 py-2.5 font-medium text-neutral-900">
                        {it.rubro?.nombre}
                        {it.rubro?.esAjustadoLocal && (
                          <span className="ml-1.5 text-[10px] px-1.5 py-0.5 rounded bg-neutral-100 text-neutral-700 font-medium border border-neutral-200">
                            (*) Sin autorizar
                          </span>
                        )}
                        {it.rubro?.divide4Etapas && (
                          <span className="ml-2 text-[10px] px-1.5 py-0.5 rounded bg-neutral-100 text-neutral-500 font-medium">
                            4 Etapas
                          </span>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-right font-medium text-neutral-700 tabular-nums">
                        {it.sup ? `${fmtNum(it.sup)} m²` : '—'}
                      </td>
                      <td className="px-3 py-2.5 text-center text-neutral-500">{it.calc.criterioTexto}</td>
                      <td className="px-3 py-2.5 text-center font-medium text-neutral-600 tabular-nums">
                        {it.calc.descM2 > 0.01 ? fmtPct(it.calc.descM2) : '—'}
                      </td>
                      <td className="px-3 py-2.5 text-center font-medium text-neutral-600 tabular-nums">
                        {Number(it.descExtra) > 0.01 ? fmtPct(it.descExtra) : '—'}
                      </td>
                      <td className="px-3 py-2.5 text-right font-semibold text-neutral-950 tabular-nums">
                        {formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)}
                        {it.calcOficial && (
                          <div className="text-[10px] font-normal text-neutral-400">
                            Rec.: {formatMoneda(it.calcOficial.montoUYU, monedaPdf, cotizaciones)}
                          </div>
                        )}
                      </td>
                      <td className="px-3 py-2.5 text-center whitespace-nowrap">
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setModalEditarItem({
                              id: it.id,
                              nombre: it.rubro?.nombre,
                              sup: it.sup,
                              descExtra: it.descExtra
                            });
                          }}
                          className="p-1 text-neutral-400 hover:text-neutral-900 hover:bg-neutral-100 rounded transition"
                          title="Editar m² / Desc."
                        >
                          <Edit3 className="w-3.5 h-3.5" />
                        </button>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setItemsCotizados((prev) => prev.filter((x) => x.id !== it.id));
                          }}
                          className="p-1 text-neutral-400 hover:text-neutral-900 hover:bg-neutral-100 rounded ml-1 transition"
                          title="Quitar renglón"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-stretch pt-1">
            <div className="md:col-span-6 bg-neutral-50/80 border border-neutral-200/70 rounded-xl p-3.5 flex flex-col justify-center">
              <div className="text-[10px] font-semibold uppercase tracking-[0.06em] text-neutral-400">
                Monto Estimado de Obra / Reforma
              </div>
              <div className="text-sm sm:text-base font-semibold text-neutral-950 mt-1 tabular-nums">
                {totalesHonorarios.montoEstimadoObraUSD > 0 ? (
                  <>
                    USD {fmtNum(totalesHonorarios.montoEstimadoObraUSD, 2)}{' '}
                    <span className="text-xs font-normal text-neutral-400">
                      (Equiv. $ UYU {fmtNum(Math.round(totalesHonorarios.montoEstimadoObraUYU))})
                    </span>
                  </>
                ) : (
                  <span className="text-neutral-400 font-normal text-xs">
                    USD 0,00 — Sin rubros de Obra / Reforma cargados
                  </span>
                )}
              </div>
            </div>

            <div className="md:col-span-6 bg-neutral-50/80 border border-neutral-200/70 rounded-xl p-3.5 space-y-1.5 text-xs tabular-nums">
              <div className="flex justify-between">
                <span className="font-medium text-neutral-500">Subtotal Honorarios</span>
                <span className="font-semibold text-neutral-900">
                  {formatMoneda(totalesHonorarios.subtotalUYU, monedaPdf, cotizaciones)}
                </span>
              </div>
              <div className="flex justify-between items-center">
                <span className="font-medium text-neutral-500 inline-flex items-center gap-1.5">
                  I.V.A.
                  <NumericInput
                    value={ivaPct}
                    decimals={1}
                    unit="%"
                    onChange={(val) => setIvaPct(parseNum(val))}
                    className="!px-1.5 !py-0.5 w-20"
                    inputClassName="!text-xs"
                  />
                </span>
                <span className="font-medium text-neutral-700">
                  {formatMoneda(totalesHonorarios.ivaUYU, monedaPdf, cotizaciones)}
                </span>
              </div>
              <div className="flex justify-between pt-1.5 border-t border-neutral-200 text-sm">
                <span className="font-semibold text-neutral-950">Total Honorarios con IVA</span>
                <span className="font-bold text-neutral-950">
                  {formatMoneda(totalesHonorarios.totalConIvaUYU, monedaPdf, cotizaciones)}
                </span>
              </div>
            </div>
          </div>
        </section>

        {/* BLOQUE 3: ETAPAS OBRA / REFORMA (CHECKBOXES INTEGRADOS EN LOS ENCABEZADOS DE LA TABLA) */}
        <section className="bg-white rounded-xl border border-neutral-200/80 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)]">
          <div className="overflow-x-auto border border-neutral-200/80 rounded-lg">
            <table className="w-full text-xs">
              <thead className="bg-neutral-50 text-neutral-600 text-[10px] uppercase tracking-[0.06em] border-b border-neutral-200">
                <tr>
                  <th className="px-3 py-2.5 text-left font-semibold">Rubro Obra / Reforma (tildá las etapas a cotizar)</th>
                  <th className="px-2 py-2.5 text-right font-semibold w-20">Sup.</th>
                  {[
                    { key: 'e1', label: '1. Anteproyecto' },
                    { key: 'e2', label: '2. Permisos' },
                    { key: 'e3', label: '3. Ejecutivo' },
                    { key: 'e4', label: '4. Dirección' }
                  ].map((et) => (
                    <th key={et.key} className="px-2 py-2.5 text-right font-semibold">
                      <label className="inline-flex items-center justify-end gap-1.5 cursor-pointer select-none hover:text-neutral-950">
                        <input
                          type="checkbox"
                          checked={etapasActivas[et.key]}
                          onChange={(e) =>
                            setEtapasActivas((prev) => ({ ...prev, [et.key]: e.target.checked }))
                          }
                          className="rounded accent-neutral-900"
                        />
                        <span className={etapasActivas[et.key] ? 'text-neutral-900' : 'line-through opacity-45'}>
                          {et.label}
                        </span>
                      </label>
                    </th>
                  ))}
                  <th className="px-3 py-2.5 text-right font-semibold">Total Etapas</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-neutral-100 tabular-nums">
                {itemsObraReforma.length === 0 ? (
                  <tr>
                    <td colSpan={7} className="px-3 py-4 text-neutral-400">
                      Sin rubros de Obra Nueva o Reforma cargados actualmente
                    </td>
                  </tr>
                ) : (
                  itemsObraReforma.map((it) => (
                    <tr key={it.id} className="hover:bg-neutral-50/80">
                      <td className="px-3 py-2.5 font-medium text-neutral-800">{it.rubro?.nombre}</td>
                      <td className="px-2 py-2.5 text-right text-neutral-600">{fmtNum(it.sup)} m²</td>
                      <td className={`px-2 py-2.5 text-right ${etapasActivas.e1 ? 'text-neutral-800' : 'opacity-30'}`}>
                        {formatMoneda(it.calc.etapas.e1, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-400">({fmtPct(it.calc.etapas.p1)})</span>
                      </td>
                      <td className={`px-2 py-2.5 text-right ${etapasActivas.e2 ? 'text-neutral-800' : 'opacity-30'}`}>
                        {formatMoneda(it.calc.etapas.e2, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-400">({fmtPct(it.calc.etapas.p2)})</span>
                      </td>
                      <td className={`px-2 py-2.5 text-right ${etapasActivas.e3 ? 'text-neutral-800' : 'opacity-30'}`}>
                        {formatMoneda(it.calc.etapas.e3, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-400">({fmtPct(it.calc.etapas.p3)})</span>
                      </td>
                      <td className={`px-2 py-2.5 text-right ${etapasActivas.e4 ? 'text-neutral-800' : 'opacity-30'}`}>
                        {formatMoneda(it.calc.etapas.e4, monedaPdf, cotizaciones, 0)}{' '}
                        <span className="text-[10px] text-neutral-400">({fmtPct(it.calc.etapas.p4)})</span>
                      </td>
                      <td className="px-3 py-2.5 text-right font-semibold text-neutral-950">
                        {formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)}{' '}
                        <span className="text-[10px] font-medium text-neutral-500">({fmtPct(it.calc.etapas.pctTotalObra)})</span>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
              {itemsObraReforma.length > 0 && (
                <tfoot className="bg-neutral-50 font-semibold text-neutral-900 border-t border-neutral-200 tabular-nums">
                  <tr>
                    <td className="px-3 py-2.5">Total de las etapas</td>
                    <td className="px-2 py-2.5 text-right">{fmtNum(totalesHonorarios.supObraTotal)} m²</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e1Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e2Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e3Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-2 py-2.5 text-right">{formatMoneda(totalesHonorarios.e4Total, monedaPdf, cotizaciones)}</td>
                    <td className="px-3 py-2.5 text-right font-bold text-neutral-950">
                      {formatMoneda(
                        totalesHonorarios.e1Total +
                          totalesHonorarios.e2Total +
                          totalesHonorarios.e3Total +
                          totalesHonorarios.e4Total,
                        monedaPdf,
                        cotizaciones
                      )}
                    </td>
                  </tr>
                </tfoot>
              )}
            </table>
          </div>
        </section>

        {/* BLOQUE 4: GASTOS FIJOS COMPACTOS (1 FRANJA DE 7 MÓDULOS) + BOTÓN IMPRIMIR PDF */}
        <section className="bg-white rounded-xl border border-neutral-200/80 p-4 shadow-[0_1px_2px_rgba(0,0,0,0.03)] space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <span className="text-[10px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
              Gastos Fijos (solo los marcados salen en el PDF · tocá el ícono para configurar)
            </span>
            <span className={`text-[11px] ${avisoRecomendadoFila ? 'text-neutral-900 font-medium' : 'text-neutral-400'}`}>
              {avisoRecomendadoFila || (
                <>
                  Notas PDF: <strong className="text-neutral-600 font-medium">{categoriasActivasTexto}</strong>
                </>
              )}
            </span>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-2 text-[11px]">
            {listaGastosCards.map((g) => {
              const activo = gastos[g.key].activo;
              return (
                <div
                  key={g.key}
                  className={`flex items-center justify-between gap-1 px-2.5 py-2 rounded-lg border transition ${
                    activo
                      ? 'bg-neutral-950 text-white border-neutral-950'
                      : 'bg-neutral-50/60 text-neutral-700 border-neutral-200/80 hover:border-neutral-300'
                  }`}
                >
                  <label className="flex items-center gap-1.5 cursor-pointer min-w-0 flex-1">
                    <input
                      type="checkbox"
                      checked={activo}
                      onChange={(e) =>
                        setGastos((prev) => ({
                          ...prev,
                          [g.key]: { ...prev[g.key], activo: e.target.checked }
                        }))
                      }
                      className="rounded accent-neutral-700 shrink-0"
                    />
                    <div className="min-w-0 leading-tight">
                      <div className="font-medium truncate">{g.num}. {g.label}</div>
                      <div className={`text-[10px] truncate tabular-nums mt-0.5 ${activo ? 'text-neutral-300' : 'text-neutral-400'}`}>
                        {fmtNum(Math.round(convertirDesdeUYU(g.monto, monedaPdf, cotizaciones)))}
                      </div>
                    </div>
                  </label>
                  <button
                    type="button"
                    onClick={() => setModalGastoActivo(g.key)}
                    title={`Configurar ${g.label}`}
                    className={`p-1 rounded transition shrink-0 ${
                      activo
                        ? 'hover:bg-neutral-800 text-neutral-300'
                        : 'hover:bg-neutral-200/70 text-neutral-400 hover:text-neutral-900'
                    }`}
                  >
                    <SlidersHorizontal className="w-3.5 h-3.5" />
                  </button>
                </div>
              );
            })}
          </div>

          <div className="pt-3 border-t border-neutral-100 flex flex-wrap items-center justify-between gap-3">
            <div className="text-xs sm:text-sm text-neutral-500 tabular-nums">
              Gastos Fijos:{' '}
              <strong className="text-neutral-800 font-semibold">
                {formatMoneda(montosGastosUYU.totalActivos, monedaPdf, cotizaciones)}
              </strong>
              <span className="text-neutral-300 mx-2.5">|</span>
              Total General:{' '}
              <strong className="text-neutral-950 font-bold">
                {formatMoneda(totalGeneralConGastosUYU, monedaPdf, cotizaciones)}
              </strong>
            </div>

            <button
              type="button"
              onClick={() => setModalEditarDescripOpen(true)}
              className="px-5 py-2 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-medium text-xs tracking-wide inline-flex items-center gap-2 transition"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>Guardar / Imprimir PDF</span>
            </button>
          </div>
        </section>
      </main>

      {/* ====================================================================
          HOJA DE IMPRESIÓN PDF PROFESIONAL
      ==================================================================== */}
      <div className="hidden print:block max-w-4xl mx-auto p-6 text-slate-900 bg-white text-xs">
        <div className="flex items-start justify-between border-b-2 border-slate-900 pb-4">
          <div>
            {estudio.logoUrl ? (
              <img src={estudio.logoUrl} alt="Logo" className="max-h-14 object-contain" />
            ) : (
              <div className="text-lg font-extrabold tracking-tight uppercase">
                {estudio.arquitectoFirma || 'Estudio de Arquitectura'}
                {estudio.arquitectoFirma ? ` | ${obtenerTituloProfesional(estudio.arquitectoFirma)}` : ''}
              </div>
            )}
          </div>
          <div className="text-right space-y-0.5">
            {estudio.arquitectoFirma && (
              <div className="text-sm font-extrabold">
                {estudio.arquitectoFirma} | {obtenerTituloProfesional(estudio.arquitectoFirma)}
              </div>
            )}
            <div className="text-[11px] text-slate-600">
              Presupuesto N° <strong>{numeroPresupuesto}</strong> · Fecha: <strong>{fechaPresupuesto}</strong> · Moneda:{' '}
              <strong>{monedaPdf === 'UYU' ? '$ UYU' : monedaPdf === 'UI' ? 'U.I.' : 'USD'}</strong>
            </div>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-2 py-3 border-b border-slate-300 text-[11px]">
          <div>
            <div><strong>CLIENTE:</strong> {cliente.nombre || '—'}</div>
            <div><strong>UBICACIÓN:</strong> {cliente.ubicacion || '—'}</div>
          </div>
          <div className="text-right">
            <div>
              <strong>PADRÓN:</strong> {cliente.padron || '—'} · <strong>U.I.:</strong> $ {cotizaciones.ui} |{' '}
              <strong>USD BROU:</strong> $ {cotizaciones.usdBrou}
            </div>
            {totalesHonorarios.montoEstimadoObraUSD > 0 && (
              <div>
                <strong>COSTO ESTIMADO DE OBRA:</strong> USD{' '}
                {totalesHonorarios.montoEstimadoObraUSD.toLocaleString('es-UY', { minimumFractionDigits: 2 })}
              </div>
            )}
          </div>
        </div>

        <div className="mt-4">
          <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase text-[11px]">
            1. Detalle de Rubros Cotizados
          </div>
          <table className="w-full border-collapse mt-1">
            <thead>
              <tr className="border-b border-slate-400 text-[10px] uppercase text-slate-600">
                <th className="py-1.5 text-left">Rubro</th>
                <th className="py-1.5 text-right w-24">Superficie</th>
                <th className="py-1.5 text-center w-40">Criterio</th>
                <th className="py-1.5 text-right w-32">Sub Total</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {itemsCalculados.map((it) => (
                <tr key={it.id}>
                  <td className="py-1.5 font-semibold uppercase">{it.rubro?.nombre}</td>
                  <td className="py-1.5 text-right">{it.sup ? `${Number(it.sup).toLocaleString('es-UY')} m²` : '—'}</td>
                  <td className="py-1.5 text-center text-[10px] text-slate-600">
                    {it.calc.criterioTexto}
                    {it.calc.descM2 > 0.01 ? ` (desc/m²: ${fmtPct(it.calc.descM2)})` : ''}
                    {Number(it.descExtra) > 0.01 ? ` (desc/extra: ${fmtPct(it.descExtra)})` : ''}
                  </td>
                  <td className="py-1.5 text-right font-bold">
                    {formatMoneda(it.calc.montoUYU, monedaPdf, cotizaciones)}
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot className="border-t-2 border-slate-800">
              <tr>
                <td colSpan={3} className="pt-2 pb-1 text-right font-bold">SUBTOTAL HONORARIOS COTIZADOS:</td>
                <td className="pt-2 pb-1 text-right font-bold">
                  {formatMoneda(totalesHonorarios.subtotalUYU, monedaPdf, cotizaciones)}
                </td>
              </tr>
              <tr>
                <td colSpan={3} className="py-1 text-right font-bold">I.V.A. ({fmtPct(ivaPct)}):</td>
                <td className="py-1 text-right font-bold">
                  {formatMoneda(totalesHonorarios.ivaUYU, monedaPdf, cotizaciones)}
                </td>
              </tr>
              <tr className="border-t border-slate-400 text-sm">
                <td colSpan={3} className="py-2 text-right font-extrabold">TOTAL HONORARIOS CON IVA INCLUIDO:</td>
                <td className="py-2 text-right font-extrabold">
                  {formatMoneda(totalesHonorarios.totalConIvaUYU, monedaPdf, cotizaciones)}
                </td>
              </tr>
            </tfoot>
          </table>
        </div>

        {itemsObraReforma.length > 0 && (
          <div className="mt-4">
            <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase text-[11px]">
              2. Desglose por Etapas (Obra / Reforma)
            </div>
            <table className="w-full border-collapse mt-1">
              <thead>
                <tr className="border-b border-slate-400 text-[10px] uppercase text-slate-600">
                  <th className="py-1.5 text-left">Etapa</th>
                  <th className="py-1.5 text-center w-24">Estado</th>
                  <th className="py-1.5 text-right w-32">Monto Etapa (Sin IVA)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                <tr>
                  <td className="py-1">Etapa 1: Anteproyecto Arquitectónico</td>
                  <td className="py-1 text-center">{etapasActivas.e1 ? 'Cotizada' : 'No incluida'}</td>
                  <td className="py-1 text-right font-semibold">{formatMoneda(totalesHonorarios.e1Total, monedaPdf, cotizaciones)}</td>
                </tr>
                <tr>
                  <td className="py-1">Etapa 2: Permiso ante Organismos (Intendencia / BPS)</td>
                  <td className="py-1 text-center">{etapasActivas.e2 ? 'Cotizada' : 'No incluida'}</td>
                  <td className="py-1 text-right font-semibold">{formatMoneda(totalesHonorarios.e2Total, monedaPdf, cotizaciones)}</td>
                </tr>
                <tr>
                  <td className="py-1">Etapa 3: Proyecto Ejecutivo</td>
                  <td className="py-1 text-center">{etapasActivas.e3 ? 'Cotizada' : 'No incluida'}</td>
                  <td className="py-1 text-right font-semibold">{formatMoneda(totalesHonorarios.e3Total, monedaPdf, cotizaciones)}</td>
                </tr>
                <tr>
                  <td className="py-1">Etapa 4: Dirección de Obra</td>
                  <td className="py-1 text-center">{etapasActivas.e4 ? 'Cotizada' : 'No incluida'}</td>
                  <td className="py-1 text-right font-semibold">{formatMoneda(totalesHonorarios.e4Total, monedaPdf, cotizaciones)}</td>
                </tr>
              </tbody>
            </table>
          </div>
        )}

        {montosGastosUYU.totalActivos > 0 && (
          <div className="mt-4">
            <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase text-[11px]">
              3. Gastos Fijos y Tasas Estimadas ante Organismos
            </div>
            <table className="w-full border-collapse mt-1">
              <tbody className="divide-y divide-slate-200">
                {listaGastosCards
                  .filter((g) => gastos[g.key].activo)
                  .map((g) => (
                    <tr key={g.key}>
                      <td className="py-1 font-semibold">{g.num}. {g.label}</td>
                      <td className="py-1 text-right font-bold">
                        {formatMoneda(g.monto, monedaPdf, cotizaciones)}
                      </td>
                    </tr>
                  ))}
              </tbody>
              <tfoot className="border-t-2 border-slate-800">
                <tr>
                  <td className="py-1.5 text-right font-extrabold">TOTAL GASTOS FIJOS:</td>
                  <td className="py-1.5 text-right font-extrabold">
                    {formatMoneda(montosGastosUYU.totalActivos, monedaPdf, cotizaciones)}
                  </td>
                </tr>
                <tr className="text-sm">
                  <td className="py-1.5 text-right font-extrabold">TOTAL GENERAL (HONORARIOS + GASTOS):</td>
                  <td className="py-1.5 text-right font-extrabold">
                    {formatMoneda(totalGeneralConGastosUYU, monedaPdf, cotizaciones)}
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}

        <div className="mt-4 space-y-2 text-[11px] leading-relaxed">
          <div className="bg-slate-200 px-2.5 py-1.5 font-extrabold uppercase">
            4. Forma de Pago, Descripción de Proyecto, Etapas y Notas de la Gestión
          </div>
          <div className="space-y-1.5">
            {textoFinalSeccion4.split(/\r?\n/).map((linea, idx) => {
              const t = linea.trim();
              if (!t) return null;
              if (t.startsWith('[') && t.endsWith(']')) {
                return (
                  <div
                    key={idx}
                    className="font-extrabold text-slate-800 border-b border-slate-300 pt-2 pb-0.5 uppercase text-[10.5px]"
                  >
                    {t.slice(1, -1)}
                  </div>
                );
              }
              return (
                <div
                  key={idx}
                  className={t.toUpperCase().includes('IMPORTANTE:') ? 'font-bold text-slate-900' : 'text-slate-700'}
                >
                  {t}
                </div>
              );
            })}
          </div>
        </div>

        <div className="mt-12 flex justify-end">
          <div className="w-60 border-t border-slate-700 pt-1.5 text-center">
            <div className="font-extrabold text-slate-900">
              {estudio.arquitectoFirma || 'Estudio de Arquitectura'}
            </div>
            {estudio.arquitectoFirma && (
              <div className="text-[10px] text-slate-600">{obtenerTituloProfesional(estudio.arquitectoFirma)}</div>
            )}
          </div>
        </div>
      </div>

      {/* ====================================================================
          MODALES DE CONFIGURACIÓN DE LOS 7 GASTOS FIJOS
      ==================================================================== */}
      {modalGastoActivo && (
        <div className="fixed inset-0 z-50 bg-slate-950/60 flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-2xl w-full overflow-hidden shadow-2xl border border-slate-200 max-h-[90vh] flex flex-col">
            <div className="bg-slate-900 text-white px-5 py-3.5 flex items-center justify-between">
              <h3 className="font-extrabold text-sm uppercase">
                {modalGastoActivo === 'municipal' && '1. Liquidación Automática de Permisos por Intendencia'}
                {modalGastoActivo === 'bomberos' && '2. Liquidación de Tasas de Bomberos (DNB) en U.I. + Capacitaciones'}
                {modalGastoActivo === 'bps' && '3. Configurar Gastos BPS (Gestoría y Jornales)'}
                {modalGastoActivo === 'planos' && '4. Configurar Impresión de Planos y Copias'}
                {modalGastoActivo === 'timbres' && '5. Configurar Timbres Profesionales'}
                {modalGastoActivo === 'viaticos' && '6. Configurar Viáticos de Obra / Relevamiento'}
                {modalGastoActivo === 'asesores' && '7. Configurar Honorarios de Asesores Técnicos'}
              </h3>
              <button type="button" onClick={() => setModalGastoActivo(null)} className="p-1 hover:bg-slate-800 rounded">
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="p-5 space-y-4 text-xs overflow-y-auto">
              {modalGastoActivo === 'municipal' && (
                <>
                  <div className="flex flex-wrap items-center gap-3 p-3 bg-slate-50 rounded-xl border">
                    <span className="font-bold text-slate-700">INTENDENCIA:</span>
                    {['CANELONES', 'MONTEVIDEO', 'MALDONADO', 'COLONIA'].map((intd) => (
                      <label key={intd} className="inline-flex items-center gap-1.5 font-bold cursor-pointer">
                        <input
                          type="radio"
                          checked={gastos.municipal.intendencia === intd}
                          onChange={() =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, intendencia: intd, toleranciaIdx: 0 }
                            }))
                          }
                        />
                        {intd}
                      </label>
                    ))}
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Superficie Obra Nueva / Reforma (m²):</span>
                      <input
                        type="number"
                        value={gastos.municipal.supObra}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, supObra: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Superficie a Regularizar sin permiso (m²):</span>
                      <input
                        type="number"
                        value={gastos.municipal.supRegu}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, supRegu: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Superficie Demolición / Galpones (m²):</span>
                      <input
                        type="number"
                        value={gastos.municipal.supDemol}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, supDemol: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Destino del Inmueble:</span>
                      <select
                        value={gastos.municipal.destino}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, destino: e.target.value } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                      >
                        <option value="VIVIENDA">VIVIENDA</option>
                        <option value="COMERCIO / INDUSTRIA">COMERCIO / INDUSTRIA</option>
                        <option value="DEPOSITO / GALPON">DEPÓSITO / GALPÓN</option>
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">Categoría Constructiva:</span>
                      <select
                        value={gastos.municipal.categoria}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, municipal: { ...p.municipal, categoria: e.target.value } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                      >
                        <option value="MODESTA">MODESTA</option>
                        <option value="ECONOMICA">ECONÓMICA</option>
                        <option value="MEDIANA">MEDIANA</option>
                        <option value="CONFORTABLE">CONFORTABLE</option>
                      </select>
                    </label>
                    <div className="flex items-end gap-3">
                      <label className="flex-1 space-y-1">
                        <span className="font-bold text-slate-700">
                          {gastos.municipal.intendencia === 'MALDONADO'
                            ? 'Aberturas a cambiar:'
                            : 'Baños y Cocinas:'}
                        </span>
                        <input
                          type="number"
                          value={gastos.municipal.banosCocinas}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, banosCocinas: parseNum(e.target.value) }
                            }))
                          }
                          className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                        />
                      </label>
                      <label className="inline-flex items-center gap-1.5 pb-2 font-bold cursor-pointer">
                        <input
                          type="checkbox"
                          checked={gastos.municipal.opcionEspecial}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, opcionEspecial: e.target.checked }
                            }))
                          }
                        />
                        {gastos.municipal.intendencia === 'COLONIA' ? 'Amnistía Art. 125' : 'Régimen PH'}
                      </label>
                    </div>
                    <label className="space-y-1">
                      <span className="font-bold text-slate-700">
                        {gastos.municipal.intendencia === 'MONTEVIDEO'
                          ? 'Aleros / Cobertizos (m²):'
                          : gastos.municipal.intendencia === 'MALDONADO'
                          ? 'Cambio de Techos (m²):'
                          : 'Otros m² adicionales:'}
                      </span>
                      <input
                        type="number"
                        value={gastos.municipal.otrosM2}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            municipal: { ...p.municipal, otrosM2: parseNum(e.target.value) }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    {gastos.municipal.intendencia === 'MONTEVIDEO' && (
                      <label className="space-y-1">
                        <span className="font-bold text-slate-700">Antigüedad Regularización (MVD):</span>
                        <select
                          value={gastos.municipal.antiguedadMvd}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, antiguedadMvd: parseNum(e.target.value) || 1 }
                            }))
                          }
                          className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                        >
                          <option value={1}>2006 en adelante (100%)</option>
                          <option value={0.9}>2000 - 2005 (90%)</option>
                          <option value={0.75}>1995 - 1999 (75%)</option>
                          <option value={0.6}>1991 - 1994 (60%)</option>
                          <option value={0.35}>1986 - 1990 (35%)</option>
                          <option value={0.3}>1982 - 1985 (30%)</option>
                          <option value={0.15}>Hasta 1981 (15%)</option>
                        </select>
                      </label>
                    )}
                    {(gastos.municipal.intendencia === 'CANELONES' ||
                      gastos.municipal.intendencia === 'MONTEVIDEO') && (
                      <label className="space-y-1 sm:col-span-2">
                        <span className="font-bold text-slate-700">Resolución de Tolerancia:</span>
                        <select
                          value={gastos.municipal.toleranciaIdx}
                          onChange={(e) =>
                            setGastos((p) => ({
                              ...p,
                              municipal: { ...p.municipal, toleranciaIdx: Number(e.target.value) || 0 }
                            }))
                          }
                          className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                        >
                          {gastos.municipal.intendencia === 'CANELONES' ? (
                            <>
                              <option value={0}>Sin Tolerancia (0 U.R.)</option>
                              <option value={1}>1. Resuelta por DGGTVAU (4 U.R.)</option>
                              <option value={2}>2. Considerada por Intendente (8 U.R.)</option>
                              <option value={3}>3. Legislativo Departamental (12 U.R.)</option>
                            </>
                          ) : (
                            <>
                              <option value={0}>Sin Tolerancia (0 U.I.)</option>
                              <option value={1}>1. Director de Servicio (4.684 U.I.)</option>
                              <option value={2}>2. Director de División (9.369 U.I.)</option>
                              <option value={3}>3. Director de Departamento (14.052 U.I.)</option>
                              <option value={4}>4. Intendente (18.737 U.I.)</option>
                            </>
                          )}
                        </select>
                      </label>
                    )}
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border space-y-1">
                    <div className="text-[11px] text-slate-600">{montosGastosUYU.municipalDetalle}</div>
                    <div className="text-sm font-extrabold text-slate-900">
                      COSTO MUNICIPAL ({gastos.municipal.intendencia}): ${' '}
                      {montosGastosUYU.municipal.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                    </div>
                  </div>
                </>
              )}

              {modalGastoActivo === 'bomberos' && (
                <>
                  <div className="flex flex-wrap gap-4 p-3 bg-slate-50 rounded-xl border font-bold">
                    <label className="inline-flex items-center gap-1.5 cursor-pointer">
                      <input
                        type="radio"
                        checked={gastos.bomberos.destino === 'NO_RESIDENCIAL'}
                        onChange={() =>
                          setGastos((p) => ({ ...p, bomberos: { ...p.bomberos, destino: 'NO_RESIDENCIAL' } }))
                        }
                      />
                      USO NO RESIDENCIAL (Comercio / Industria)
                    </label>
                    <label className="inline-flex items-center gap-1.5 cursor-pointer">
                      <input
                        type="radio"
                        checked={gastos.bomberos.destino === 'RESIDENCIAL'}
                        onChange={() =>
                          setGastos((p) => ({ ...p, bomberos: { ...p.bomberos, destino: 'RESIDENCIAL' } }))
                        }
                      />
                      USO RESIDENCIAL (Vivienda Colectiva)
                    </label>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Superficie Local / Edificio (m²):</span>
                      <input
                        type="number"
                        value={gastos.bomberos.superficie}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, superficie: parseNum(e.target.value) }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Altura de Edificación (Tramo H):</span>
                      <select
                        value={gastos.bomberos.tramoAlturaIdx}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, tramoAlturaIdx: Number(e.target.value) || 0 }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white"
                      >
                        <option value={0}>1. Altura H &lt;= 6 m (PTC Res. 2.123,2 UI / No Res. s/Área)</option>
                        <option value={1}>2. Altura 6 m &lt; H &lt;= 12 m (PT Res. 2.654,0 UI)</option>
                        <option value={2}>3. Altura 12 m &lt; H &lt;= 23 m (PT 3.981,0 UI)</option>
                        <option value={3}>4. Altura H &gt; 23 m (PT 5.307,9 UI)</option>
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Tasa Adicional Estudio de Excepción:</span>
                      <select
                        value={gastos.bomberos.excepcionIdx}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, excepcionIdx: Number(e.target.value) || 0 }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 bg-white"
                      >
                        <option value={0}>Sin Estudio de Excepción (0 U.I.)</option>
                        <option value={1}>1. Excepción 6 m &lt; H &lt;= 12 m (265,4 U.I.)</option>
                        <option value={2}>2. Excepción 12 m &lt; H &lt;= 23 m (796,2 U.I.)</option>
                        <option value={3}>3. Excepción Altura H &gt; 23 m (1.592,4 U.I.)</option>
                      </select>
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Personas a Capacitar (1 U.R. c/u):</span>
                      <input
                        type="number"
                        value={gastos.bomberos.personasCapacitar}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, personasCapacitar: parseNum(e.target.value) }
                          }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5"
                      />
                    </label>
                    <label className="inline-flex items-center gap-2 font-bold cursor-pointer sm:col-span-2">
                      <input
                        type="checkbox"
                        checked={gastos.bomberos.incluirCopiaPlanos}
                        onChange={(e) =>
                          setGastos((p) => ({
                            ...p,
                            bomberos: { ...p.bomberos, incluirCopiaPlanos: e.target.checked }
                          }))
                        }
                      />
                      Incluir Copia de Planos (265,4 U.I.)
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border space-y-1">
                    <div className="text-[11px] text-slate-600">{montosGastosUYU.bomberosDetalle}</div>
                    <div className="text-sm font-extrabold text-slate-900">
                      COSTO TOTAL BOMBEROS ($ UYU): ${' '}
                      {montosGastosUYU.bomberos.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                    </div>
                  </div>
                </>
              )}

              {modalGastoActivo === 'bps' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Meses de Gestoría ante BPS ($ 8.500/mes):</span>
                      <input
                        type="number"
                        value={gastos.bps.mesesGestoria}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, bps: { ...p.bps, mesesGestoria: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Jornales Estimados:</span>
                      <input
                        type="number"
                        value={gastos.bps.jornalesEstimados}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, bps: { ...p.bps, jornalesEstimados: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Valor por Jornal Estimado ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.bps.valorJornal}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, bps: { ...p.bps, valorJornal: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.bps.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'planos' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Láminas en Papel:</span>
                      <input
                        type="number"
                        value={gastos.planos.laminas}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, planos: { ...p.planos, laminas: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Precio Unitario por Lámina ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.planos.precioLamina}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, planos: { ...p.planos, precioLamina: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Costo Adicional por Calco / Escaneo ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.planos.calcoEscaneo}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, planos: { ...p.planos, calcoEscaneo: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.planos.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'timbres' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Timbres Profesionales:</span>
                      <input
                        type="number"
                        value={gastos.timbres.cantidad}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, timbres: { ...p.timbres, cantidad: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Valor Unitario del Timbre ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.timbres.valorUnitario}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, timbres: { ...p.timbres, valorUnitario: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Timbres Extra / Reposición ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.timbres.extra}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, timbres: { ...p.timbres, extra: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.timbres.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'viaticos' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Cantidad de Visitas / Viajes:</span>
                      <input
                        type="number"
                        value={gastos.viaticos.visitas}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, viaticos: { ...p.viaticos, visitas: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Kilómetros por Viaje (a $ 5/km):</span>
                      <input
                        type="number"
                        value={gastos.viaticos.kmPorViaje}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, viaticos: { ...p.viaticos, kmPorViaje: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1 sm:col-span-2">
                      <span className="font-bold">Costo de Peajes por Viaje ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.viaticos.peajesPorViaje}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, viaticos: { ...p.viaticos, peajesPorViaje: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.viaticos.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}

              {modalGastoActivo === 'asesores' && (
                <div className="space-y-3">
                  <div className="grid grid-cols-1 gap-3">
                    <label className="space-y-1">
                      <span className="font-bold">Asesor Ingeniero Hidráulico ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.asesores.hidraulico}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, asesores: { ...p.asesores, hidraulico: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Asesor Estudio de Tránsito ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.asesores.transito}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, asesores: { ...p.asesores, transito: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                    <label className="space-y-1">
                      <span className="font-bold">Asesor Cálculo de Estructura ($ UYU):</span>
                      <input
                        type="number"
                        value={gastos.asesores.estructura}
                        onChange={(e) =>
                          setGastos((p) => ({ ...p, asesores: { ...p.asesores, estructura: parseNum(e.target.value) } }))
                        }
                        className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                      />
                    </label>
                  </div>
                  <div className="p-3 rounded-xl bg-slate-50 border font-extrabold text-sm">
                    TOTAL CALCULADO ($ UYU): ${' '}
                    {montosGastosUYU.asesores.toLocaleString('es-UY', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </div>
                </div>
              )}
            </div>

            <div className="px-5 py-3 bg-slate-50 border-t flex justify-end gap-2 text-xs">
              <button
                type="button"
                onClick={() => setModalGastoActivo(null)}
                className="px-4 py-2 rounded-xl border border-slate-300 bg-white font-bold text-slate-700"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={() => {
                  setGastos((prev) => ({
                    ...prev,
                    [modalGastoActivo]: { ...prev[modalGastoActivo], activo: true }
                  }));
                  setModalGastoActivo(null);
                  mostrarToast('Gasto fijo guardado y activado en el presupuesto');
                }}
                className="px-5 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white font-extrabold"
              >
                GUARDAR Y APLICAR GASTO
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL EDITAR SUPERFICIE (M2) Y DESCUENTO EXTRA DE UN RENGLÓN */}
      {modalEditarItem && (
        <div className="fixed inset-0 z-50 bg-neutral-950/50 backdrop-blur-[2px] flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-md w-full p-6 space-y-4 shadow-2xl border border-neutral-200 text-xs">
            <div className="flex items-center justify-between border-b border-neutral-100 pb-3">
              <div>
                <div className="text-[10px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                  Editar Renglón
                </div>
                <h3 className="font-semibold text-sm text-neutral-950 mt-0.5">{modalEditarItem.nombre}</h3>
              </div>
              <button
                type="button"
                onClick={() => setModalEditarItem(null)}
                className="p-1 text-neutral-400 hover:text-neutral-900 rounded-lg transition"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="space-y-3">
              <div className="space-y-1">
                <span className="font-medium text-neutral-600 block">Superficie del Rubro</span>
                <NumericInput
                  value={modalEditarItem.sup}
                  decimals={0}
                  unit="m²"
                  onChange={(val) => setModalEditarItem((p) => ({ ...p, sup: val }))}
                />
              </div>
              <div className="space-y-1">
                <span className="font-medium text-neutral-600 block">Descuento Extra</span>
                <NumericInput
                  value={modalEditarItem.descExtra}
                  decimals={1}
                  unit="%"
                  onChange={(val) => setModalEditarItem((p) => ({ ...p, descExtra: val }))}
                />
              </div>
              <div className="p-3 rounded-lg bg-neutral-50 border border-neutral-200/70 text-neutral-500 tabular-nums">
                Descuento automático por escala ({fmtNum(parseNum(modalEditarItem.sup))} m²):{' '}
                <strong className="text-neutral-900 font-semibold">
                  {fmtPct(calcularDescuentoAutomaticoM2(parseNum(modalEditarItem.sup)))}
                </strong>
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-3 border-t border-neutral-100">
              <button
                type="button"
                onClick={() => setModalEditarItem(null)}
                className="px-3.5 py-1.5 rounded-lg border border-neutral-200 text-neutral-600 hover:bg-neutral-50 font-medium transition"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={() => {
                  setItemsCotizados((prev) =>
                    prev.map((x) =>
                      x.id === modalEditarItem.id
                        ? { ...x, sup: parseNum(modalEditarItem.sup), descExtra: parseNum(modalEditarItem.descExtra) }
                        : x
                    )
                  );
                  setModalEditarItem(null);
                  mostrarToast('Renglón actualizado');
                }}
                className="px-4 py-1.5 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-medium transition"
              >
                Aplicar Cambios
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL EDITAR RUBRO EN MATRIZ (MINIMALISTA · UNIDADES JUNTO AL NÚMERO · SEPARADOR DE MILES · 00,0%) */}
      {modalEditarRubroMatriz && (
        <div className="fixed inset-0 z-50 bg-neutral-950/50 backdrop-blur-[2px] flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-xl w-full p-6 space-y-5 shadow-2xl border border-neutral-200 text-xs">
            <div className="flex items-start justify-between border-b border-neutral-100 pb-3.5">
              <div>
                <div className="text-[10px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                  Editar Rubro
                </div>
                <h3 className="font-semibold text-base text-neutral-950 mt-0.5 capitalize">
                  {modalEditarRubroMatriz.nombre}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setModalEditarRubroMatriz(null)}
                className="p-1 text-neutral-400 hover:text-neutral-900 rounded-lg transition"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="space-y-4">
              {/* Fila: Honorario Mínimo */}
              <div className="grid grid-cols-12 gap-4 items-center">
                <div className="col-span-7 space-y-1">
                  <span className="text-[11px] font-medium text-neutral-600 block">Honorario Mínimo</span>
                  <NumericInput
                    value={modalEditarRubroMatriz.minUI}
                    decimals={0}
                    unit="U.I."
                    onChange={(val) =>
                      setModalEditarRubroMatriz((p) => ({ ...p, minUI: val }))
                    }
                    className="!py-2"
                    inputClassName="text-sm !font-semibold"
                  />
                  <div className="text-[11px] text-neutral-400 text-right tabular-nums pr-1">
                    Equiv. $ UYU {fmtNum(Math.round(parseNum(modalEditarRubroMatriz.minUI) * cotizaciones.ui))}
                  </div>
                </div>
                <div className="col-span-5 bg-neutral-50 border border-neutral-200/70 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                  <div className="text-[9px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                    Recomendado
                  </div>
                  <div className="text-sm font-semibold text-neutral-900 mt-0.5">
                    {fmtNum(modalEditarRubroMatriz.oficialRef?.minUI ?? 0)}{' '}
                    <span className="text-[11px] font-normal text-neutral-500">U.I.</span>
                  </div>
                  <div className="text-[10px] text-neutral-400">
                    $ UYU {fmtNum(Math.round((modalEditarRubroMatriz.oficialRef?.minUI ?? 0) * cotizaciones.ui))}
                  </div>
                </div>
              </div>

              {!modalEditarRubroMatriz.esObra ? (
                /* Fila: Unitario por m² */
                <div className="grid grid-cols-12 gap-4 items-center pt-3.5 border-t border-neutral-100">
                  <div className="col-span-7 space-y-1">
                    <span className="text-[11px] font-medium text-neutral-600 block">Unitario por m²</span>
                    <NumericInput
                      value={modalEditarRubroMatriz.unitUI}
                      decimals={1}
                      unit="U.I./m²"
                      onChange={(val) =>
                        setModalEditarRubroMatriz((p) => ({ ...p, unitUI: val }))
                      }
                      className="!py-2"
                      inputClassName="text-sm !font-semibold"
                    />
                    <div className="text-[11px] text-neutral-400 text-right tabular-nums pr-1">
                      Equiv. $ UYU {fmtNum(parseNum(modalEditarRubroMatriz.unitUI) * cotizaciones.ui, 2)}/m²
                    </div>
                  </div>
                  <div className="col-span-5 bg-neutral-50 border border-neutral-200/70 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                    <div className="text-[9px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                      Recomendado
                    </div>
                    <div className="text-sm font-semibold text-neutral-900 mt-0.5">
                      {fmtNum(modalEditarRubroMatriz.oficialRef?.unitUI ?? 0, 1)}{' '}
                      <span className="text-[11px] font-normal text-neutral-500">U.I./m²</span>
                    </div>
                    <div className="text-[10px] text-neutral-400">
                      $ UYU {fmtNum((modalEditarRubroMatriz.oficialRef?.unitUI ?? 0) * cotizaciones.ui, 2)}/m²
                    </div>
                  </div>
                </div>
              ) : (
                <>
                  {/* Fila: Costo de Obra */}
                  <div className="grid grid-cols-12 gap-4 items-center pt-3.5 border-t border-neutral-100">
                    <div className="col-span-7 space-y-1">
                      <span className="text-[11px] font-medium text-neutral-600 block">Costo de Obra</span>
                      <NumericInput
                        value={modalEditarRubroMatriz.costoObraUsdM2}
                        decimals={0}
                        unit="USD/m²"
                        onChange={(val) =>
                          setModalEditarRubroMatriz((p) => ({ ...p, costoObraUsdM2: val }))
                        }
                        className="!py-2"
                        inputClassName="text-sm !font-semibold"
                      />
                    </div>
                    <div className="col-span-5 bg-neutral-50 border border-neutral-200/70 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                      <div className="text-[9px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                        Recomendado
                      </div>
                      <div className="text-sm font-semibold text-neutral-900 mt-0.5">
                        {fmtNum(modalEditarRubroMatriz.oficialRef?.costoObraUsdM2 ?? 0)}{' '}
                        <span className="text-[11px] font-normal text-neutral-500">USD/m²</span>
                      </div>
                    </div>
                  </div>

                  {/* Fila: Honorarios para las 4 tareas */}
                  <div className="grid grid-cols-12 gap-4 items-center pt-3.5 border-t border-neutral-100">
                    <div className="col-span-7 space-y-1">
                      <span className="text-[11px] font-medium text-neutral-600 block">
                        Honorarios para las 4 tareas
                      </span>
                      <NumericInput
                        value={modalEditarRubroMatriz.pctHonObra}
                        decimals={1}
                        unit="%"
                        onChange={(val) =>
                          setModalEditarRubroMatriz((p) => ({ ...p, pctHonObra: val }))
                        }
                        className="!py-2"
                        inputClassName="text-sm !font-semibold"
                      />
                    </div>
                    <div className="col-span-5 bg-neutral-50 border border-neutral-200/70 rounded-xl px-3.5 py-2.5 text-right tabular-nums">
                      <div className="text-[9px] font-semibold uppercase tracking-[0.08em] text-neutral-400">
                        Recomendado
                      </div>
                      <div className="text-sm font-semibold text-neutral-900 mt-0.5">
                        {fmtPct(modalEditarRubroMatriz.oficialRef?.pctHonObra ?? 0)}
                      </div>
                    </div>
                  </div>
                </>
              )}
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 pt-3.5 border-t border-neutral-100">
              {modalEditarRubroMatriz.esAjustadoLocal && (
                <button
                  type="button"
                  onClick={() => restaurarRecomendadoRubro(modalEditarRubroMatriz.rubroId)}
                  className="px-3 py-1.5 rounded-lg border border-neutral-200 text-neutral-600 hover:bg-neutral-50 font-medium inline-flex items-center gap-1.5 transition"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Restaurar Recomendado
                </button>
              )}
              <div className="flex items-center gap-2 ml-auto">
                <button
                  type="button"
                  onClick={() => setModalEditarRubroMatriz(null)}
                  className="px-3.5 py-1.5 rounded-lg border border-neutral-200 text-neutral-600 hover:bg-neutral-50 font-medium transition"
                >
                  Cancelar
                </button>
                <button
                  type="button"
                  onClick={guardarAjusteRubroMatriz}
                  className="px-4 py-1.5 rounded-lg bg-neutral-950 hover:bg-neutral-800 text-white font-medium transition"
                >
                  {isAdminSession ? 'Guardar Oficial' : 'Guardar Ajuste (*)'}
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL NUEVO RUBRO */}
      {modalNuevoRubroOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 print:hidden">
          <form onSubmit={guardarNuevoRubroEnCatalogo} className="bg-white rounded-2xl max-w-xl w-full p-5 space-y-3 shadow-xl text-xs">
            <div className="flex items-center justify-between border-b pb-2">
              <h3 className="font-extrabold text-sm">Nuevo Rubro de Honorarios</h3>
              <button type="button" onClick={() => setModalNuevoRubroOpen(false)}>
                <X className="w-5 h-5" />
              </button>
            </div>

            <label className="block space-y-1">
              <span className="font-bold text-slate-600">Copiar valores de un Rubro base (opcional):</span>
              <select
                value={nuevoRubroForm.rubroBaseId}
                onChange={(e) => {
                  const base = rubrosEfectivos.find((r) => r.id === e.target.value);
                  if (!base) {
                    setNuevoRubroForm((p) => ({ ...p, rubroBaseId: '' }));
                    return;
                  }
                  setNuevoRubroForm((p) => ({
                    ...p,
                    rubroBaseId: base.id,
                    nombre: p.nombre || `${base.nombre} (nuevo)`,
                    categoria: base.categoria || 'TRAMITE',
                    minUI: base.minUI,
                    unitUI: base.unitUI,
                    costoObraUsdM2: base.costoObraUsdM2,
                    pctHonObra: base.pctHonObra,
                    pAnte: base.pAnte || 15,
                    pPerm: base.pPerm || 25,
                    pEjec: base.pEjec || 25,
                    pDir: base.pDir || 35
                  }));
                }}
                className="w-full rounded-lg border px-3 py-1.5 bg-slate-50"
              >
                <option value="">-- Empezar desde cero --</option>
                {rubrosEfectivos.map((r) => (
                  <option key={r.id} value={r.id}>
                    {r.nombre} ({r.categoria})
                  </option>
                ))}
              </select>
            </label>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <label className="space-y-1">
                <span className="font-bold">Nombre del Nuevo Rubro:</span>
                <input
                  required
                  placeholder="Ej: Reforma local gastronómico"
                  value={nuevoRubroForm.nombre}
                  onChange={(e) => setNuevoRubroForm((p) => ({ ...p, nombre: e.target.value }))}
                  className="w-full rounded-lg border px-3 py-1.5 font-semibold"
                />
              </label>
              <label className="space-y-1">
                <span className="font-bold">Categoría / Notas PDF:</span>
                <select
                  value={nuevoRubroForm.categoria}
                  onChange={(e) => setNuevoRubroForm((p) => ({ ...p, categoria: e.target.value }))}
                  className="w-full rounded-lg border px-3 py-1.5 bg-white font-semibold"
                >
                  <option value="TRAMITE">TRAMITE</option>
                  <option value="OBRA">OBRA</option>
                  <option value="REFORMA">REFORMA</option>
                  <option value="REGULARIZACION">REGULARIZACION</option>
                  <option value="HABILITACION BOMBEROS">HABILITACION BOMBEROS</option>
                  <option value="HABILITACION FUNCIONAMIENTO">HABILITACION FUNCIONAMIENTO</option>
                </select>
              </label>
            </div>

            <div className="grid grid-cols-2 gap-3">
              <label className="space-y-1">
                <span className="font-bold">Honorario Mínimo (U.I.):</span>
                <input
                  type="number"
                  value={nuevoRubroForm.minUI}
                  onChange={(e) => setNuevoRubroForm((p) => ({ ...p, minUI: e.target.value }))}
                  className="w-full rounded-lg border px-3 py-1.5"
                />
              </label>
              {nuevoRubroForm.categoria !== 'OBRA' && nuevoRubroForm.categoria !== 'REFORMA' ? (
                <label className="space-y-1">
                  <span className="font-bold">Unitario (U.I. / m²):</span>
                  <input
                    type="number"
                    step="0.5"
                    value={nuevoRubroForm.unitUI}
                    onChange={(e) => setNuevoRubroForm((p) => ({ ...p, unitUI: e.target.value }))}
                    className="w-full rounded-lg border px-3 py-1.5"
                  />
                </label>
              ) : (
                <>
                  <label className="space-y-1">
                    <span className="font-bold">Costo Obra (USD/m²):</span>
                    <input
                      type="number"
                      value={nuevoRubroForm.costoObraUsdM2}
                      onChange={(e) => setNuevoRubroForm((p) => ({ ...p, costoObraUsdM2: e.target.value }))}
                      className="w-full rounded-lg border px-3 py-1.5"
                    />
                  </label>
                  <label className="space-y-1 col-span-2">
                    <span className="font-bold">% Honorarios s/ Obra:</span>
                    <input
                      type="number"
                      step="0.1"
                      value={nuevoRubroForm.pctHonObra}
                      onChange={(e) => setNuevoRubroForm((p) => ({ ...p, pctHonObra: e.target.value }))}
                      className="w-full rounded-lg border px-3 py-1.5"
                    />
                  </label>
                  <div className="col-span-2 grid grid-cols-4 gap-2 bg-slate-50 p-2.5 rounded-xl border">
                    {[
                      { k: 'pAnte', l: 'Ant. %' },
                      { k: 'pPerm', l: 'Perm. %' },
                      { k: 'pEjec', l: 'Ejec. %' },
                      { k: 'pDir', l: 'Dir. %' }
                    ].map((et) => (
                      <label key={et.k} className="space-y-0.5">
                        <span className="text-[10px] font-bold text-slate-600">{et.l}</span>
                        <input
                          type="number"
                          value={nuevoRubroForm[et.k]}
                          onChange={(e) => setNuevoRubroForm((p) => ({ ...p, [et.k]: e.target.value }))}
                          className="w-full rounded border bg-white px-2 py-1 text-right font-bold"
                        />
                      </label>
                    ))}
                  </div>
                </>
              )}
            </div>

            <div className="flex justify-end gap-2 pt-2 border-t">
              <button
                type="button"
                onClick={() => setModalNuevoRubroOpen(false)}
                className="px-3.5 py-1.5 rounded-lg border font-bold"
              >
                Cancelar
              </button>
              <button
                type="submit"
                className="px-4 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white font-bold"
              >
                {isAdminSession ? 'Guardar Rubro Oficial' : 'Guardar Rubro (*)'}
              </button>
            </div>
          </form>
        </div>
      )}

      {/* MODAL EDITAR DESCRIPCIÓN DE PROYECTO Y SECCIÓN 4 ANTES DE IMPRIMIR PDF */}
      {modalEditarDescripOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-3xl w-full p-5 space-y-3 shadow-xl text-xs max-h-[88vh] overflow-y-auto">
            <div className="flex items-center justify-between border-b pb-2">
              <h3 className="font-extrabold text-sm uppercase">
                Revisar Descripción y Notas antes de Imprimir PDF
              </h3>
              <button type="button" onClick={() => setModalEditarDescripOpen(false)}>
                <X className="w-5 h-5" />
              </button>
            </div>
            <label className="block space-y-1">
              <span className="font-bold text-slate-700">Descripción de Proyecto:</span>
              <textarea
                rows={3}
                value={descProyecto}
                onChange={(e) => setDescProyecto(e.target.value)}
                className="w-full rounded-lg border border-slate-300 p-2.5"
              />
            </label>
            <div className="flex items-center justify-between">
              <span className="font-bold text-slate-700">
                Texto Completo Sección 4 en PDF (los títulos entre [CORCHETES] salen destacados):
              </span>
              <button
                type="button"
                onClick={() => setTextoSeccion4Personalizado('')}
                className="px-2.5 py-1 rounded-lg border border-slate-300 bg-slate-50 hover:bg-slate-100 font-bold"
              >
                Restaurar Automático
              </button>
            </div>
            <textarea
              rows={12}
              value={textoFinalSeccion4}
              onChange={(e) => setTextoSeccion4Personalizado(e.target.value)}
              className="w-full rounded-lg border border-slate-300 p-2.5 font-mono text-[11px]"
            />
            <div className="flex justify-end gap-2 pt-2 border-t">
              <button
                type="button"
                onClick={() => setModalEditarDescripOpen(false)}
                className="px-4 py-2 rounded-xl border border-slate-300 bg-white font-bold text-slate-700"
              >
                Cerrar
              </button>
              <button
                type="button"
                onClick={() => {
                  setModalEditarDescripOpen(false);
                  setTimeout(() => window.print(), 120);
                }}
                className="px-5 py-2 rounded-xl bg-slate-950 hover:bg-slate-800 text-white font-extrabold inline-flex items-center gap-2 shadow-sm"
              >
                <Printer className="w-4 h-4" />
                <span>IMPRIMIR PDF</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL MIS PRESUPUESTOS */}
      {modalMisPropuestasOpen && (
        <div className="fixed inset-0 z-50 bg-black/50 flex items-center justify-center p-4 print:hidden">
          <div className="bg-white rounded-2xl max-w-2xl w-full p-5 space-y-4 shadow-xl text-xs">
            <div className="flex items-center justify-between">
              <h3 className="font-extrabold text-sm">Mis Presupuestos de Honorarios en la Nube</h3>
              <button type="button" onClick={() => setModalMisPropuestasOpen(false)}>
                <X className="w-5 h-5" />
              </button>
            </div>
            <button
              type="button"
              onClick={crearNuevaPropuesta}
              className="px-3.5 py-2 rounded-xl bg-slate-900 hover:bg-slate-800 text-white font-bold inline-flex items-center gap-1.5"
            >
              <Plus className="w-4 h-4" />
              <span>Nuevo Presupuesto de Honorarios</span>
            </button>
            <div className="divide-y border rounded-xl max-h-72 overflow-y-auto">
              {propuestasCloud.map((p) => (
                <div key={p.id} className="p-3 flex items-center justify-between gap-2">
                  <div>
                    <div className="font-bold text-slate-900">
                      {p.cliente?.nombre || 'Sin cliente'} — N° {p.numeroPresupuesto}
                    </div>
                    <div className="text-slate-500">
                      {p.cliente?.ubicacion || 'Sin ubicación'} · {(p.itemsCotizados || []).length} rubros · {p.fechaPresupuesto}
                    </div>
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        cargarPropuestaEnMemoria(p);
                        setModalMisPropuestasOpen(false);
                      }}
                      className="px-3 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-900 font-bold"
                    >
                      Abrir
                    </button>
                    <button
                      type="button"
                      onClick={() => eliminarPropuesta(p.id)}
                      className="p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900 rounded-lg"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {toast && (
        <div
          className={`fixed bottom-5 right-5 z-50 px-4 py-2.5 rounded-xl text-white text-xs font-bold shadow-lg print:hidden ${
            toast.tipo === 'warn' ? 'bg-amber-600' : 'bg-slate-900'
          }`}
        >
          {toast.msg}
        </div>
      )}
    </div>
  );
}

// ============================================================================
// PORTAL DE INGRESO SOBRIO (SIN PESTAÑA ADMINISTRADOR — ACCESO OCULTO POR CORREO)
// ============================================================================
function AuthPortalHonorarios({ fbUser, registeredUsers, claveMaestra, onRegisterLocal, onLoginSuccess }) {
  const [registro, setRegistro] = useState(false);
  const [nombre, setNombre] = useState('');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [err, setErr] = useState('');

  const handleSubmit = async (e) => {
    e.preventDefault();
    setErr('');

    const entradaCorreo = email.trim().toLowerCase();
    if (!entradaCorreo || !password.trim()) {
      setErr('Completá correo y contraseña.');
      return;
    }

    // Acceso oculto de administrador escribiendo "administrador" en el campo de correo
    if (!registro && (entradaCorreo === 'administrador' || entradaCorreo === 'adminsitrador')) {
      if (password.trim() !== (claveMaestra || 'Brune2007')) {
        setErr('Contraseña incorrecta.');
        return;
      }
      onLoginSuccess(
        {
          id: 'acc_admin_hon',
          nombre: 'Dirección del Estudio',
          email: 'administrador',
          isAdmin: true
        },
        true
      );
      return;
    }

    const id = 'acc_' + entradaCorreo.replace(/[^a-z0-9]/g, '_');
    const existe = registeredUsers.find((u) => u.id === id || u.email === entradaCorreo);

    if (registro) {
      if (entradaCorreo === 'administrador' || entradaCorreo === 'adminsitrador') {
        setErr('Ingresá un correo electrónico válido para crear tu cuenta.');
        return;
      }
      const nueva = {
        id,
        nombre: nombre.trim() || entradaCorreo.split('@')[0],
        email: entradaCorreo,
        passwordHash: hashClaveSimple(password),
        createdAt: HOY_ISO
      };
      if (db) {
        try {
          await setDoc(doc(db, 'artifacts', appId, 'public', 'data', 'registered_accounts', id), nueva);
        } catch {}
      }
      onRegisterLocal(nueva);
      onLoginSuccess(nueva, false);
    } else {
      if (!existe) {
        setErr('Cuenta no encontrada. Seleccioná "Crear cuenta" para registrarte.');
        return;
      }
      if (existe.passwordHash && existe.passwordHash !== hashClaveSimple(password)) {
        setErr('Contraseña incorrecta.');
        return;
      }
      onLoginSuccess(existe, false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-950 flex items-center justify-center p-4">
      <div className="w-full max-w-md bg-white rounded-3xl p-7 shadow-2xl border border-slate-200 space-y-5">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 rounded-xl bg-slate-950 text-white flex items-center justify-center">
            <Building2 className="w-5 h-5" />
          </div>
          <div>
            <h1 className="font-extrabold text-slate-950 text-base">Presupuestador de Honorarios</h1>
            <p className="text-xs text-slate-500">Arquitectura · U.I. / USD / U.R.</p>
          </div>
        </div>

        <div className="grid grid-cols-2 bg-slate-100 p-1 rounded-xl text-xs font-bold">
          <button
            type="button"
            onClick={() => {
              setRegistro(false);
              setErr('');
            }}
            className={`py-2 rounded-lg transition ${
              !registro ? 'bg-slate-950 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Ingresar
          </button>
          <button
            type="button"
            onClick={() => {
              setRegistro(true);
              setErr('');
            }}
            className={`py-2 rounded-lg transition ${
              registro ? 'bg-slate-950 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
            }`}
          >
            Crear cuenta
          </button>
        </div>

        <form onSubmit={handleSubmit} className="space-y-3">
          {registro && (
            <input
              type="text"
              placeholder="Nombre o Estudio de Arquitectura"
              value={nombre}
              onChange={(e) => setNombre(e.target.value)}
              className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:outline-none focus:border-slate-900"
            />
          )}
          <input
            type="text"
            placeholder="Correo electrónico"
            value={email}
            onChange={(e) => setEmail(e.target.value)}
            className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:outline-none focus:border-slate-900"
          />
          <input
            type="password"
            placeholder="Contraseña"
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            className="w-full rounded-xl border border-slate-300 px-3.5 py-2.5 text-sm focus:outline-none focus:border-slate-900"
          />
          {err && (
            <div className="text-xs text-slate-800 bg-slate-100 border border-slate-300 rounded-xl px-3 py-2 font-semibold">
              {err}
            </div>
          )}
          <button
            type="submit"
            className="w-full py-2.5 rounded-xl bg-slate-950 hover:bg-slate-800 text-white font-bold text-sm transition"
          >
            {registro ? 'Crear cuenta' : 'Ingresar'}
          </button>
        </form>

        <div className="text-[11px] text-slate-400 text-center">
          Nube: {fbUser?.uid ? 'Activa' : 'Local'}
        </div>
      </div>
    </div>
  );
}
