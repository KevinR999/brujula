import { AlertTriangle, Check, CheckCircle2, ChevronDown, Download, Loader2, Plus, RotateCcw, X, XCircle } from 'lucide-react';
import React, { useState, useMemo, useEffect, useRef } from 'react';
import {
  Area,
  CartesianGrid,
  ComposedChart,
  Line,
  ReferenceDot,
  ReferenceLine,
  ResponsiveContainer,
  Tooltip,
  XAxis, YAxis
} from 'recharts';
import * as XLSX from 'xlsx';

const DEFAULTS = [
  { id: 'conservador', nombre: 'Conservador', costoVariable: 12000, costosFijos: 3000000, precio: 21000, volumen: 280, comisionPct: 6, comprasPorCliente: 1.2, mesesVidaCliente: 6, metaClientesMes: 30,
    canales: [
      { id: 'meta',     nombre: 'Meta Ads',  gasto: 900000, clientesNuevos: 14 },
      { id: 'google',   nombre: 'Google Ads', gasto: 400000, clientesNuevos: 7 },
      { id: 'organico', nombre: 'Orgánico',   gasto: 200000, clientesNuevos: 4 },
    ] },
  { id: 'base',        nombre: 'Base',        costoVariable: 12000, costosFijos: 3000000, precio: 25000, volumen: 400, comisionPct: 6, comprasPorCliente: 1.5, mesesVidaCliente: 8, metaClientesMes: 45,
    canales: [
      { id: 'meta',     nombre: 'Meta Ads',  gasto: 1100000, clientesNuevos: 22 },
      { id: 'google',   nombre: 'Google Ads', gasto: 600000, clientesNuevos: 12 },
      { id: 'organico', nombre: 'Orgánico',   gasto: 300000, clientesNuevos: 6 },
    ] },
  { id: 'optimista',   nombre: 'Optimista',   costoVariable: 12000, costosFijos: 3000000, precio: 29000, volumen: 560, comisionPct: 6, comprasPorCliente: 1.8, mesesVidaCliente: 10, metaClientesMes: 70,
    canales: [
      { id: 'meta',     nombre: 'Meta Ads',  gasto: 1400000, clientesNuevos: 36 },
      { id: 'google',   nombre: 'Google Ads', gasto: 700000, clientesNuevos: 18 },
      { id: 'organico', nombre: 'Orgánico',   gasto: 400000, clientesNuevos: 11 },
    ] },
];

const CURRENCIES = [
  { code: 'USD', label: 'Dólar estadounidense', symbol: '$',  decimals: 2 },
  { code: 'EUR', label: 'Euro',                 symbol: '€',  decimals: 2 },
  { code: 'COP', label: 'Peso colombiano',       symbol: '$',  decimals: 0 },
  { code: 'MXN', label: 'Peso mexicano',         symbol: '$',  decimals: 2 },
  { code: 'ARS', label: 'Peso argentino',        symbol: '$',  decimals: 0 },
  { code: 'CLP', label: 'Peso chileno',          symbol: '$',  decimals: 0 },
  { code: 'PEN', label: 'Sol peruano',           symbol: 'S/', decimals: 2 },
  { code: 'BRL', label: 'Real brasileño',        symbol: 'R$', decimals: 2 },
  { code: 'GBP', label: 'Libra esterlina',       symbol: '£',  decimals: 2 },
];

function fmt(n, cur) {
  if (!isFinite(n)) return '—';
  const c = cur || CURRENCIES[2];
  const sign = n < 0 ? '-' : '';
  const abs = Math.abs(n);
  const body = abs.toLocaleString('es-CO', { minimumFractionDigits: c.decimals, maximumFractionDigits: c.decimals });
  return sign + c.symbol + body;
}
function fmtUnits(n) {
  if (!isFinite(n)) return '—';
  return Math.ceil(n).toLocaleString('es-CO') + ' u.';
}
function fmtPct(n) {
  if (!isFinite(n)) return '—';
  return (n * 100).toFixed(1) + '%';
}

function formatNumberDisplay(n) {
  if (n === '' || n === null || n === undefined || isNaN(n)) return '';
  return Number(n).toLocaleString('es-CO', { maximumFractionDigits: 2 });
}

// Input numérico controlado a mano: evita el bug del "0" que no se borra en
// los <input type="number"> de React, y muestra separador de miles (punto) y
// coma decimal cuando el campo no está enfocado.
function NumberField({ value, onChange, className }) {
  const [focused, setFocused] = useState(false);
  const [draft, setDraft] = useState(formatNumberDisplay(value));

  useEffect(() => {
    if (!focused) setDraft(formatNumberDisplay(value));
  }, [value, focused]);

  function handleFocus() {
    setFocused(true);
    setDraft(value === 0 ? '' : String(value).replace('.', ','));
  }

  function handleChange(e) {
    let raw = e.target.value.replace(/[^0-9,]/g, '');
    const firstComma = raw.indexOf(',');
    if (firstComma !== -1) {
      raw = raw.slice(0, firstComma + 1) + raw.slice(firstComma + 1).replace(/,/g, '');
    }
    raw = raw.replace(/^0+(?=\d)/, '');
    setDraft(raw);
    const numeric = parseFloat(raw.replace(',', '.'));
    onChange(isNaN(numeric) ? 0 : numeric);
  }

  function handleBlur() {
    setFocused(false);
    setDraft(formatNumberDisplay(value));
  }

  return (
    <input
      className={className}
      type="text"
      inputMode="decimal"
      value={draft}
      onFocus={handleFocus}
      onChange={handleChange}
      onBlur={handleBlur}
    />
  );
}

function computeMetrics(s) {
  const comision = (s.comisionPct || 0) / 100;
  const precioNeto = s.precio * (1 - comision);
  const ingresos = precioNeto * s.volumen;
  const costosVarTotal = s.costoVariable * s.volumen;
  const margenUnit = precioNeto - s.costoVariable;
  const margenPct = s.precio > 0 ? margenUnit / s.precio : 0;
  const utilidadBruta = ingresos - costosVarTotal;
  const utilidadNeta = utilidadBruta - s.costosFijos;
  const margenNetoPct = ingresos > 0 ? utilidadNeta / ingresos : 0;
  const puntoEquilibrioUnidades = margenUnit > 0 ? s.costosFijos / margenUnit : Infinity;
  const precioNetoMinimo = s.volumen > 0 ? s.costoVariable + s.costosFijos / s.volumen : Infinity;
  const precioMinimoViable = comision < 1 ? precioNetoMinimo / (1 - comision) : Infinity;
  return { ingresos, costosVarTotal, margenUnit, margenPct, utilidadBruta, utilidadNeta, margenNetoPct, puntoEquilibrioUnidades, precioMinimoViable, precioNeto };
}

function getStatus(m) {
  if (m.margenUnit <= 0 || m.margenNetoPct < 0) return { label: 'En pérdida', tone: 'danger', Icon: XCircle };
  if (m.margenNetoPct < 0.15) return { label: 'Margen ajustado', tone: 'warn', Icon: AlertTriangle };
  return { label: 'Margen saludable', tone: 'good', Icon: CheckCircle2 };
}

function computeAcquisition(s, margenUnit) {
  const canales = s.canales || [];
  const totalGasto = canales.reduce((a, c) => a + (c.gasto || 0), 0);
  const totalClientes = canales.reduce((a, c) => a + (c.clientesNuevos || 0), 0);
  const cac = totalClientes > 0 ? totalGasto / totalClientes : Infinity;
  const comprasVida = s.comprasPorCliente * s.mesesVidaCliente;
  const ltv = margenUnit * comprasVida;
  const ratio = (isFinite(cac) && cac > 0) ? ltv / cac : Infinity;
  const roi = (isFinite(cac) && cac > 0) ? (ltv - cac) / cac : Infinity;
  const porCanal = canales
    .map(c => {
      const cacC = c.clientesNuevos > 0 ? c.gasto / c.clientesNuevos : Infinity;
      const ratioC = (isFinite(cacC) && cacC > 0) ? ltv / cacC : Infinity;
      return { ...c, cac: cacC, ratio: ratioC };
    })
    .sort((a, b) => (isFinite(a.cac) ? a.cac : Infinity) - (isFinite(b.cac) ? b.cac : Infinity));
  return { cac, comprasVida, ltv, ratio, roi, totalGasto, totalClientes, porCanal };
}

function getAcqStatus(ratio) {
  if (!isFinite(ratio)) return { label: 'Sin datos suficientes', tone: 'warn', Icon: AlertTriangle };
  if (ratio < 1) return { label: 'CAC insostenible', tone: 'danger', Icon: XCircle };
  if (ratio < 3) return { label: 'Adquisición ajustada', tone: 'warn', Icon: AlertTriangle };
  return { label: 'Adquisición saludable', tone: 'good', Icon: CheckCircle2 };
}

function sensitivityData(s) {
  const comision = (s.comisionPct || 0) / 100;
  const min = Math.max(0, s.costoVariable * 0.6);
  const spread = Math.max(s.costoVariable * 2.5, (s.costosFijos / Math.max(s.volumen, 1)) * 2);
  const max = s.costoVariable + spread;
  const points = 26;
  const data = [];
  for (let i = 0; i <= points; i++) {
    const precio = min + (max - min) * (i / points);
    const precioNeto = precio * (1 - comision);
    const utilidad = (precioNeto - s.costoVariable) * s.volumen - s.costosFijos;
    data.push({ precio: Math.round(precio), utilidad: Math.round(utilidad) });
  }
  return data;
}

const FIELDS = [
  { key: 'costoVariable', label: 'Costo variable / unidad', help: 'materia prima, insumos, comisión' },
  { key: 'costosFijos',   label: 'Costos fijos mensuales',  help: 'arriendo, nómina, servicios' },
  { key: 'volumen',       label: 'Volumen estimado',        help: 'unidades por mes' },
  { key: 'comisionPct',   label: 'Comisiones e impuestos (%)', help: 'pasarela de pago, marketplace, IVA', step: 0.5 },
];

const FIELDS_ACQ = [
  { key: 'comprasPorCliente', label: 'Compras por cliente / mes',  help: 'frecuencia de recompra', step: 0.1 },
  { key: 'mesesVidaCliente',  label: 'Vida del cliente (meses)',   help: 'tiempo promedio activo' },
];

const TONE = {
  good:   { c: '#34D399', glow: 'rgba(52,211,153,0.16)' },
  warn:   { c: '#FBBF24', glow: 'rgba(251,191,36,0.16)' },
  danger: { c: '#FB7185', glow: 'rgba(251,113,133,0.16)' },
};

const STORAGE_KEY = 'brujula:v1';
const STORAGE_KEY_LEGACY = 'margen-vivo:v1';

export default function App() {
  const [scenarios, setScenarios] = useState(DEFAULTS);
  const [active, setActive] = useState(1);
  const [monedaCode, setMonedaCode] = useState('COP');
  const moneda = CURRENCIES.find(c => c.code === monedaCode) || CURRENCIES[0];

  const [loaded, setLoaded] = useState(false);
  const [saveState, setSaveState] = useState('idle');

  const segRefs = useRef([]);
  const [indicator, setIndicator] = useState({ left: 0, width: 0 });

  useEffect(() => {
    function measure() {
      const el = segRefs.current[active];
      if (el) setIndicator({ left: el.offsetLeft, width: el.offsetWidth });
    }
    measure();
    window.addEventListener('resize', measure);
    return () => window.removeEventListener('resize', measure);
  }, [active, scenarios.length]);

  useEffect(() => {
  try {
    const raw = localStorage.getItem(STORAGE_KEY) || localStorage.getItem(STORAGE_KEY_LEGACY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed.scenarios)) setScenarios(parsed.scenarios);
      if (typeof parsed.active === 'number') setActive(parsed.active);
      if (parsed.monedaCode) setMonedaCode(parsed.monedaCode);
    }
  } catch (err) {
    // no hay datos guardados todavía; se sigue con los valores de ejemplo
  } finally {
    setLoaded(true);
  }
}, []);

useEffect(() => {
  if (!loaded) return;
  setSaveState('saving');
  const handle = setTimeout(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify({ scenarios, active, monedaCode }));
      setSaveState('saved');
    } catch (err) {
      setSaveState('error');
    }
  }, 600);
  return () => clearTimeout(handle);
}, [scenarios, active, monedaCode, loaded]);

function resetDefaults() {
  setScenarios(DEFAULTS);
  setActive(1);
  setMonedaCode('COP');
  try { localStorage.removeItem(STORAGE_KEY); } catch (err) { /* nada que borrar */ }
}

  function exportExcel() {
    const filas = scenarios.map(sc => {
      const m = computeMetrics(sc);
      const a = computeAcquisition(sc, m.margenUnit);
      return {
        'Escenario': sc.nombre,
        [`Precio (${moneda.code})`]: sc.precio,
        [`Costo variable (${moneda.code})`]: sc.costoVariable,
        [`Costos fijos (${moneda.code})`]: sc.costosFijos,
        'Volumen (u./mes)': sc.volumen,
        'Comisiones/impuestos (%)': sc.comisionPct,
        [`Margen por unidad (${moneda.code})`]: Math.round(m.margenUnit),
        'Margen neto (%)': +(m.margenNetoPct * 100).toFixed(1),
        'Punto de equilibrio (u.)': isFinite(m.puntoEquilibrioUnidades) ? Math.ceil(m.puntoEquilibrioUnidades) : null,
        [`Precio mínimo viable (${moneda.code})`]: isFinite(m.precioMinimoViable) ? Math.round(m.precioMinimoViable) : null,
        [`Utilidad mensual (${moneda.code})`]: Math.round(m.utilidadNeta),
        [`CAC promedio (${moneda.code})`]: isFinite(a.cac) ? Math.round(a.cac) : null,
        [`LTV (${moneda.code})`]: Math.round(a.ltv),
        'LTV : CAC': isFinite(a.ratio) ? +a.ratio.toFixed(2) : null,
        'Meta clientes/mes': sc.metaClientesMes,
        [`Presupuesto para meta (${moneda.code})`]: isFinite(a.cac) ? Math.round(sc.metaClientesMes * a.cac) : null,
      };
    });

    const filasCanales = [];
    scenarios.forEach(sc => {
      sc.canales.forEach(c => {
        const cacC = c.clientesNuevos > 0 ? c.gasto / c.clientesNuevos : null;
        filasCanales.push({
          'Escenario': sc.nombre,
          'Canal': c.nombre,
          [`Gasto (${moneda.code})`]: c.gasto,
          'Clientes nuevos': c.clientesNuevos,
          [`CAC (${moneda.code})`]: cacC !== null ? Math.round(cacC) : null,
        });
      });
    });

    try {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(filas), 'Comparativo');
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(filasCanales), 'Canales');
      XLSX.writeFile(wb, 'brujula.xlsx');
    } catch (err) {
      // si la exportación falla, no rompemos la interfaz
    }
  }

  const s = scenarios[active];
  const metrics = useMemo(() => computeMetrics(s), [s]);
  const status = getStatus(metrics);
  const tone = TONE[status.tone];
  const data = useMemo(() => sensitivityData(s), [s]);
  const acq = useMemo(() => computeAcquisition(s, metrics.margenUnit), [s, metrics.margenUnit]);
  const acqStatus = getAcqStatus(acq.ratio);
  const acqTone = TONE[acqStatus.tone];

  function updateField(key, value) {
    setScenarios(prev => prev.map((sc, i) => i === active ? { ...sc, [key]: value } : sc));
  }

  function updateCanal(canalId, key, value) {
    setScenarios(prev => prev.map((sc, i) => {
      if (i !== active) return sc;
      return { ...sc, canales: sc.canales.map(c => c.id === canalId ? { ...c, [key]: value } : c) };
    }));
  }

  function addCanal() {
    const nuevo = { id: 'canal-' + Date.now().toString(36), nombre: 'Nuevo canal', gasto: 0, clientesNuevos: 0 };
    setScenarios(prev => prev.map((sc, i) => i === active ? { ...sc, canales: [...sc.canales, nuevo] } : sc));
  }

  function removeCanal(canalId) {
    setScenarios(prev => prev.map((sc, i) => i === active ? { ...sc, canales: sc.canales.filter(c => c.id !== canalId) } : sc));
  }

  const sliderMax = Math.max(s.costoVariable * 4, s.costoVariable + 20000);

  const comisionFrac = Math.max(0, Math.min(1, (s.comisionPct || 0) / 100));
  const costoPct = Math.max(0, Math.min(1 - comisionFrac, s.costoVariable / s.precio || 0));
  const fijosPorUnidad = s.volumen > 0 ? s.costosFijos / s.volumen : 0;
  const fijosPct = Math.max(0, Math.min(1 - comisionFrac - costoPct, fijosPorUnidad / s.precio || 0));
  const gananciaPct = Math.max(0, 1 - comisionFrac - costoPct - fijosPct);

  return (
    <div className="app">
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;600;700&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500;600;700&display=swap');

        .app {
          --bg: #0A0C12;
          --surface: rgba(255,255,255,0.045);
          --surface-solid: #12141D;
          --border: rgba(255,255,255,0.09);
          --border-strong: rgba(255,255,255,0.18);
          --text: #EEF0F6;
          --text-dim: #8D93A6;
          --violet: #8B5CF6;
          --teal: #2DD4BF;
          --grad: linear-gradient(135deg, var(--violet), var(--teal));

          position: relative;
          font-family: 'Inter', sans-serif;
          color: var(--text);
          background: var(--bg);
          min-height: 100%;
          padding: 32px 18px 48px;
          box-sizing: border-box;
          overflow: hidden;
        }
        .app * { box-sizing: border-box; }

        .glow {
          position: absolute;
          border-radius: 50%;
          filter: blur(90px);
          opacity: 0.35;
          pointer-events: none;
          animation: float 14s ease-in-out infinite;
        }
        .glow-a { width: 420px; height: 420px; background: var(--violet); top: -140px; left: -100px; }
        .glow-b { width: 380px; height: 380px; background: var(--teal); bottom: -160px; right: -80px; animation-delay: -6s; }
        @keyframes float {
          0%, 100% { transform: translate(0,0) scale(1); }
          50% { transform: translate(30px,-20px) scale(1.06); }
        }

        .shell { position: relative; max-width: 1000px; margin: 0 auto; z-index: 1; }

        .top {
          display: flex;
          justify-content: space-between;
          align-items: center;
          flex-wrap: wrap;
          gap: 16px;
          margin-bottom: 22px;
        }
        .title {
          font-family: 'Space Grotesk', sans-serif;
          font-weight: 700;
          font-size: 28px;
          margin: 0;
          background: var(--grad);
          -webkit-background-clip: text;
          background-clip: text;
          color: transparent;
        }
        .subtitle { font-size: 13px; color: var(--text-dim); margin-top: 3px; }

        .top-controls { display: flex; flex-direction: column; align-items: flex-end; gap: 10px; }
        .util-row { display: flex; align-items: center; gap: 8px; }
        .save-indicator {
          display: flex;
          align-items: center;
          gap: 5px;
          font-size: 10.5px;
          color: var(--text-dim);
          font-family: 'JetBrains Mono', monospace;
          white-space: nowrap;
        }
        .spin { animation: spin 1s linear infinite; }
        @keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }
        .icon-btn {
          display: flex;
          align-items: center;
          gap: 5px;
          background: var(--surface);
          border: 1px solid var(--border);
          border-radius: 999px;
          padding: 6px 10px;
          font-family: 'Inter', sans-serif;
          font-size: 11px;
          font-weight: 600;
          color: var(--text-dim);
          cursor: pointer;
          transition: border-color 0.2s, color 0.2s;
        }
        .icon-btn:hover { border-color: var(--border-strong); color: var(--text); }
        .currency-note {
          font-size: 11px;
          color: var(--text-dim);
          opacity: 0.75;
          margin: -12px 0 20px;
        }

        .currency-wrap { position: relative; display: inline-block; }
        .currency-select {
          appearance: none;
          -webkit-appearance: none;
          background: var(--surface);
          border: 1px solid var(--border);
          border-radius: 999px;
          padding: 7px 30px 7px 14px;
          font-family: 'Inter', sans-serif;
          font-weight: 600;
          font-size: 12px;
          color: var(--text);
          cursor: pointer;
          outline: none;
          max-width: 220px;
          color-scheme: dark;
        }
        .currency-select:focus { border-color: var(--violet); }
        .currency-select option {
          background: #12141D;
          color: #EEF0F6;
        }
        .currency-chevron { position: absolute; right: 11px; top: 50%; transform: translateY(-50%); color: var(--text-dim); pointer-events: none; }

        .segmented {
          position: relative;
          display: flex;
          background: var(--surface);
          border: 1px solid var(--border);
          border-radius: 999px;
          padding: 4px;
          width: fit-content;
        }
        .seg-indicator {
          position: absolute;
          top: 4px; bottom: 4px;
          border-radius: 999px;
          background: var(--grad);
          transition: left 0.28s cubic-bezier(.4,0,.2,1), width 0.28s cubic-bezier(.4,0,.2,1);
          box-shadow: 0 4px 16px rgba(139,92,246,0.35);
        }
        .seg-btn {
          position: relative;
          z-index: 1;
          border: none;
          background: transparent;
          color: var(--text-dim);
          font-family: 'Inter', sans-serif;
          font-weight: 600;
          font-size: 12.5px;
          padding: 8px 18px;
          border-radius: 999px;
          cursor: pointer;
          transition: color 0.2s;
          white-space: nowrap;
        }
        .seg-btn.active { color: #fff; }

        .grid-main {
          display: grid;
          grid-template-columns: 300px 1fr;
          gap: 18px;
        }
        @media (max-width: 760px) { .grid-main { grid-template-columns: 1fr; } }

        .card {
          background: var(--surface);
          border: 1px solid var(--border);
          border-radius: 20px;
          padding: 20px;
          backdrop-filter: blur(20px);
        }

        .card-label {
          font-size: 11px;
          text-transform: uppercase;
          letter-spacing: 0.06em;
          color: var(--text-dim);
          font-weight: 600;
          margin-bottom: 16px;
        }

        .field { margin-bottom: 18px; }
        .field-label { font-size: 12.5px; color: var(--text-dim); margin-bottom: 6px; font-weight: 500; }
        .field-input {
          width: 100%;
          background: rgba(255,255,255,0.03);
          border: 1px solid var(--border);
          border-radius: 10px;
          padding: 10px 12px;
          font-family: 'JetBrains Mono', monospace;
          font-size: 14px;
          font-weight: 500;
          color: var(--text);
          outline: none;
          transition: border-color 0.2s, background 0.2s;
        }
        .field-input:focus { border-color: var(--violet); background: rgba(139,92,246,0.06); }
        .field-help { font-size: 10.5px; color: var(--text-dim); opacity: 0.7; margin-top: 5px; }

        .price-value {
          font-family: 'Space Grotesk', sans-serif;
          font-weight: 700;
          font-size: 24px;
          margin: 2px 0 10px;
        }
        input[type=range] {
          -webkit-appearance: none;
          width: 100%;
          height: 4px;
          border-radius: 3px;
          background: linear-gradient(90deg, var(--violet), var(--teal));
          outline: none;
        }
        input[type=range]::-webkit-slider-thumb {
          -webkit-appearance: none;
          width: 17px; height: 17px;
          border-radius: 50%;
          background: #fff;
          border: 3px solid var(--violet);
          box-shadow: 0 2px 8px rgba(0,0,0,0.4);
          cursor: pointer;
          margin-top: -6.5px;
        }
        input[type=range]::-moz-range-thumb {
          width: 17px; height: 17px;
          border-radius: 50%;
          background: #fff;
          border: 3px solid var(--violet);
          cursor: pointer;
        }

        .right-col { display: flex; flex-direction: column; gap: 18px; }

        .status-row { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; }
        .status-value { font-family: 'Space Grotesk', sans-serif; font-weight: 700; font-size: 30px; margin-top: 4px; }
        .pill {
          display: inline-flex;
          align-items: center;
          gap: 7px;
          font-size: 12.5px;
          font-weight: 600;
          padding: 8px 14px;
          border-radius: 999px;
          border: 1px solid currentColor;
        }
        .pulse-dot {
          width: 7px; height: 7px; border-radius: 50%;
          background: currentColor;
          box-shadow: 0 0 0 rgba(0,0,0,0);
          animation: pulse 1.8s infinite;
        }
        @keyframes pulse {
          0% { box-shadow: 0 0 0 0 currentColor; opacity: 1; }
          70% { box-shadow: 0 0 0 6px transparent; opacity: 0.6; }
          100% { box-shadow: 0 0 0 0 transparent; opacity: 1; }
        }

        .bento { display: grid; grid-template-columns: repeat(2, 1fr); gap: 12px; }
        @media (max-width: 420px) { .bento { grid-template-columns: 1fr; } }
        .stat {
          background: rgba(255,255,255,0.03);
          border: 1px solid var(--border);
          border-radius: 14px;
          padding: 12px 14px;
          transition: border-color 0.2s, transform 0.2s;
        }
        .stat:hover { border-color: var(--border-strong); transform: translateY(-2px); }
        .stat-label { font-size: 10.5px; color: var(--text-dim); text-transform: uppercase; letter-spacing: 0.04em; }
        .stat-value { font-family: 'JetBrains Mono', monospace; font-weight: 700; font-size: 16px; margin-top: 5px; }

        .breakdown-bar {
          display: flex;
          width: 100%;
          height: 30px;
          border-radius: 999px;
          overflow: hidden;
          border: 1px solid var(--border);
        }
        .seg { display: flex; align-items: center; justify-content: center; font-size: 10px; font-family: 'JetBrains Mono', monospace; color: rgba(255,255,255,0.92); white-space: nowrap; }
        .legend { display: flex; gap: 16px; margin-top: 10px; font-size: 11px; color: var(--text-dim); flex-wrap: wrap; }
        .dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; margin-right: 5px; }

        .canal-card {
          border: 1px solid var(--border);
          border-radius: 12px;
          padding: 10px 12px;
          margin-bottom: 10px;
          background: rgba(255,255,255,0.02);
        }
        .canal-head { display: flex; justify-content: space-between; align-items: center; gap: 8px; }
        .canal-name-input {
          background: transparent;
          border: none;
          border-bottom: 1px solid var(--border);
          font-family: 'Inter', sans-serif;
          font-weight: 600;
          font-size: 13px;
          color: var(--text);
          padding: 2px 0;
          outline: none;
          flex: 1;
          min-width: 0;
        }
        .canal-name-input:focus { border-bottom-color: var(--violet); }
        .canal-remove {
          background: none;
          border: none;
          color: var(--text-dim);
          cursor: pointer;
          padding: 3px;
          border-radius: 6px;
          display: flex;
          flex-shrink: 0;
        }
        .canal-remove:hover { color: #FB7185; background: rgba(251,113,133,0.1); }
        .canal-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-top: 8px; }
        .canal-field-label { font-size: 9.5px; color: var(--text-dim); text-transform: uppercase; letter-spacing: 0.03em; margin-bottom: 3px; }
        .canal-field-input {
          width: 100%;
          background: rgba(255,255,255,0.03);
          border: 1px solid var(--border);
          border-radius: 8px;
          padding: 6px 8px;
          font-family: 'JetBrains Mono', monospace;
          font-size: 12px;
          color: var(--text);
          outline: none;
        }
        .canal-field-input:focus { border-color: var(--violet); }
        .canal-cac { font-size: 11px; color: var(--text-dim); margin-top: 8px; font-family: 'JetBrains Mono', monospace; }
        .add-canal-btn {
          width: 100%;
          padding: 9px;
          border-radius: 10px;
          border: 1px dashed var(--border-strong);
          background: transparent;
          color: var(--text-dim);
          font-family: 'Inter', sans-serif;
          font-size: 12px;
          font-weight: 600;
          cursor: pointer;
          margin-top: 4px;
          transition: border-color 0.2s, color 0.2s;
        }
        .add-canal-btn:hover { border-color: var(--violet); color: var(--text); }

        .rank-track { height: 8px; border-radius: 999px; background: rgba(255,255,255,0.06); overflow: hidden; }
        .rank-fill { height: 100%; border-radius: 999px; transition: width 0.3s ease; }

        .cmp-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; }
        @media (max-width: 640px) { .cmp-grid { grid-template-columns: 1fr; } }
        .cmp-card {
          border-radius: 16px;
          padding: 14px 16px;
          border: 1px solid var(--border);
          background: rgba(255,255,255,0.03);
          cursor: pointer;
          transition: border-color 0.2s, background 0.2s;
        }
        .cmp-card.active { border-color: var(--violet); background: rgba(139,92,246,0.08); }
        .cmp-name { font-weight: 600; font-size: 13px; margin-bottom: 8px; }
        .cmp-row { display: flex; justify-content: space-between; font-size: 11.5px; color: var(--text-dim); margin-top: 4px; font-family: 'JetBrains Mono', monospace; }
        .cmp-row span:last-child { color: var(--text); }

        .section-title { font-size: 12px; text-transform: uppercase; letter-spacing: 0.06em; color: var(--text-dim); font-weight: 600; margin: 26px 0 12px; }
      `}</style>

      <div className="glow glow-a" />
      <div className="glow glow-b" />

      <div className="shell">
        <div className="top">
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
              <svg width="30" height="30" viewBox="0 0 32 32" aria-hidden="true">
                <defs>
                  <linearGradient id="logoGradTop" x1="0" y1="0" x2="1" y2="1">
                    <stop offset="0%" stopColor="#8B5CF6" />
                    <stop offset="100%" stopColor="#A78BFA" />
                  </linearGradient>
                  <linearGradient id="logoGradBottom" x1="0" y1="0" x2="1" y2="1">
                    <stop offset="0%" stopColor="#2DD4BF" />
                    <stop offset="100%" stopColor="#5EEAD4" />
                  </linearGradient>
                </defs>
                <polygon points="16,2 22,16 10,16" fill="url(#logoGradTop)" />
                <polygon points="16,30 22,16 10,16" fill="url(#logoGradBottom)" />
                <circle cx="16" cy="16" r="2.4" fill="#0A0C12" />
              </svg>
              <h1 className="title">Brújula</h1>
            </div>
            <p className="subtitle">Tu brújula para precios, márgenes y crecimiento</p>
          </div>
          <div className="top-controls">
            <div className="util-row">
              <div className="save-indicator">
                {!loaded ? (
                  <><Loader2 size={12} className="spin" /> cargando...</>
                ) : saveState === 'saving' ? (
                  <><Loader2 size={12} className="spin" /> guardando...</>
                ) : saveState === 'error' ? (
                  <span style={{ color: '#FB7185' }}>no se pudo guardar</span>
                ) : (
                  <><Check size={12} /> guardado</>
                )}
              </div>
              <button className="icon-btn" onClick={resetDefaults} title="Restablecer valores de ejemplo">
                <RotateCcw size={13} />
              </button>
              <button className="icon-btn" onClick={exportExcel} title="Exportar a Excel">
                <Download size={13} />
                Excel
              </button>
            </div>
            <div className="currency-wrap">
              <select className="currency-select" value={monedaCode} onChange={e => setMonedaCode(e.target.value)}>
                {CURRENCIES.map(c => (
                  <option key={c.code} value={c.code}>{c.symbol} {c.code} — {c.label}</option>
                ))}
              </select>
              <ChevronDown size={13} className="currency-chevron" />
            </div>
            <div className="segmented">
              <div className="seg-indicator" style={{ left: indicator.left + 'px', width: indicator.width + 'px' }} />
              {scenarios.map((sc, i) => (
                <button
                  key={sc.id}
                  ref={el => { segRefs.current[i] = el; }}
                  className={'seg-btn' + (i === active ? ' active' : '')}
                  onClick={() => setActive(i)}
                >
                  {sc.nombre}
                </button>
              ))}
            </div>
          </div>
        </div>
        <p className="currency-note">Los montos no se convierten entre monedas — ingresa las cifras ya en la moneda que elegiste. Tus datos se guardan automáticamente en este navegador.</p>

        <div className="grid-main">
          <div className="card">
            <div className="card-label">Datos de entrada</div>
            {FIELDS.map(f => (
              <div className="field" key={f.key}>
                <div className="field-label">{f.label}</div>
                <NumberField
                  className="field-input"
                  value={s[f.key]}
                  onChange={val => updateField(f.key, val)}
                />
                <div className="field-help">{f.help}</div>
              </div>
            ))}
            <div className="field">
              <div className="field-label">Precio de venta</div>
              <div className="price-value">{fmt(s.precio, moneda)}</div>
              <input
                type="range"
                min={0}
                max={sliderMax}
                step={100}
                value={s.precio}
                onChange={e => updateField('precio', Number(e.target.value))}
              />
              <div className="field-help">arrastra para simular en vivo</div>
            </div>
          </div>

          <div className="right-col">
            <div className="card">
              <div className="status-row">
                <div>
                  <div className="card-label" style={{ marginBottom: 4 }}>Margen neto sobre ingresos</div>
                  <div className="status-value">{fmtPct(metrics.margenNetoPct)}</div>
                </div>
                <div className="pill" style={{ color: tone.c, background: tone.glow }}>
                  <span className="pulse-dot" />
                  {status.label}
                </div>
              </div>

              <div className="bento" style={{ marginTop: 18 }}>
                <div className="stat">
                  <div className="stat-label">Margen por unidad</div>
                  <div className="stat-value">{fmt(metrics.margenUnit, moneda)}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">Punto de equilibrio</div>
                  <div className="stat-value">{fmtUnits(metrics.puntoEquilibrioUnidades)}/mes</div>
                </div>
                <div className="stat">
                  <div className="stat-label">Precio mínimo viable</div>
                  <div className="stat-value">{fmt(metrics.precioMinimoViable, moneda)}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">Utilidad mensual</div>
                  <div className="stat-value" style={{ color: metrics.utilidadNeta >= 0 ? '#34D399' : '#FB7185' }}>
                    {fmt(metrics.utilidadNeta, moneda)}
                  </div>
                </div>
              </div>
            </div>

            <div className="card">
              <div className="card-label">Desglose del precio por unidad</div>
              <div className="breakdown-bar">
                <div className="seg" style={{ width: (comisionFrac * 100) + '%', background: 'linear-gradient(135deg, #94A3B8, #475569)' }}>
                  {comisionFrac > 0.14 ? fmt(s.precio * comisionFrac, moneda) : ''}
                </div>
                <div className="seg" style={{ width: (costoPct * 100) + '%', background: 'rgba(255,255,255,0.16)' }}>
                  {costoPct > 0.14 ? fmt(s.costoVariable, moneda) : ''}
                </div>
                <div className="seg" style={{ width: (fijosPct * 100) + '%', background: 'linear-gradient(135deg, var(--violet), #6D28D9)' }}>
                  {fijosPct > 0.14 ? fmt(fijosPorUnidad, moneda) : ''}
                </div>
                <div className="seg" style={{ width: (gananciaPct * 100) + '%', background: metrics.utilidadNeta >= 0 ? 'linear-gradient(135deg, var(--teal), #059669)' : 'linear-gradient(135deg, #FB7185, #BE123C)' }}>
                  {gananciaPct > 0.14 ? fmt(metrics.margenUnit - fijosPorUnidad, moneda) : ''}
                </div>
              </div>
              <div className="legend">
                <span><span className="dot" style={{ background: '#94A3B8' }}></span>comisiones e impuestos</span>
                <span><span className="dot" style={{ background: 'rgba(255,255,255,0.5)' }}></span>costo variable</span>
                <span><span className="dot" style={{ background: 'var(--violet)' }}></span>costos fijos prorrateados</span>
                <span><span className="dot" style={{ background: 'var(--teal)' }}></span>ganancia neta</span>
              </div>
            </div>
          </div>
        </div>

        <div className="card" style={{ marginTop: 18 }}>
          <div className="card-label">Sensibilidad: utilidad neta según precio (volumen fijo en {s.volumen} u./mes)</div>
          <ResponsiveContainer width="100%" height={220}>
            <ComposedChart data={data} margin={{ top: 8, right: 12, left: -12, bottom: 0 }}>
              <defs>
                <linearGradient id="areaFill" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="0%" stopColor="#2DD4BF" stopOpacity={0.35} />
                  <stop offset="100%" stopColor="#2DD4BF" stopOpacity={0} />
                </linearGradient>
                <linearGradient id="lineStroke" x1="0" y1="0" x2="1" y2="0">
                  <stop offset="0%" stopColor="#8B5CF6" />
                  <stop offset="100%" stopColor="#2DD4BF" />
                </linearGradient>
              </defs>
              <CartesianGrid stroke="rgba(255,255,255,0.06)" strokeDasharray="3 3" vertical={false} />
              <XAxis dataKey="precio" tick={{ fontSize: 10, fontFamily: 'JetBrains Mono', fill: '#8D93A6' }} tickFormatter={v => moneda.symbol + (v / 1000).toFixed(0) + 'k'} stroke="rgba(255,255,255,0.15)" />
              <YAxis tick={{ fontSize: 10, fontFamily: 'JetBrains Mono', fill: '#8D93A6' }} tickFormatter={v => (v / 1000).toFixed(0) + 'k'} stroke="rgba(255,255,255,0.15)" />
              <Tooltip
                formatter={(v) => [fmt(v, moneda), 'Utilidad neta']}
                labelFormatter={(l) => 'Precio ' + fmt(l, moneda)}
                contentStyle={{ fontFamily: 'JetBrains Mono', fontSize: 12, background: '#12141D', border: '1px solid rgba(255,255,255,0.15)', borderRadius: 10, color: '#EEF0F6' }}
              />
              <ReferenceLine y={0} stroke="rgba(255,255,255,0.35)" strokeWidth={1} />
              <ReferenceLine x={Math.round(metrics.precioMinimoViable)} stroke="#8B5CF6" strokeDasharray="4 3" label={{ value: 'mín. viable', fontSize: 10, fill: '#8B5CF6', position: 'insideTopRight' }} />
              <Area type="monotone" dataKey="utilidad" stroke="none" fill="url(#areaFill)" />
              <Line type="monotone" dataKey="utilidad" stroke="url(#lineStroke)" strokeWidth={2.5} dot={false} />
              <ReferenceDot x={s.precio} y={metrics.utilidadNeta} r={5.5} fill={tone.c} stroke="#0A0C12" strokeWidth={2} />
            </ComposedChart>
          </ResponsiveContainer>
        </div>

        <div className="section-title">Adquisición de clientes — LTV / CAC por canal</div>
        <div className="grid-main">
          <div className="card">
            <div className="card-label">Canales de adquisición</div>
            {s.canales.map(c => {
              const cacC = c.clientesNuevos > 0 ? c.gasto / c.clientesNuevos : Infinity;
              return (
                <div className="canal-card" key={c.id}>
                  <div className="canal-head">
                    <input
                      className="canal-name-input"
                      value={c.nombre}
                      onChange={e => updateCanal(c.id, 'nombre', e.target.value)}
                    />
                    <button className="canal-remove" onClick={() => removeCanal(c.id)} aria-label="Eliminar canal">
                      <X size={14} />
                    </button>
                  </div>
                  <div className="canal-grid">
                    <div>
                      <div className="canal-field-label">Gasto / mes</div>
                      <NumberField
                        className="canal-field-input"
                        value={c.gasto}
                        onChange={val => updateCanal(c.id, 'gasto', val)}
                      />
                    </div>
                    <div>
                      <div className="canal-field-label">Clientes nuevos</div>
                      <NumberField
                        className="canal-field-input"
                        value={c.clientesNuevos}
                        onChange={val => updateCanal(c.id, 'clientesNuevos', val)}
                      />
                    </div>
                  </div>
                  <div className="canal-cac">CAC: {fmt(cacC, moneda)}</div>
                </div>
              );
            })}
            <button className="add-canal-btn" onClick={addCanal}>
              <Plus size={13} style={{ verticalAlign: -2, marginRight: 4 }} />
              Agregar canal
            </button>

            <div className="card-label" style={{ marginTop: 22 }}>Comportamiento del cliente</div>
            {FIELDS_ACQ.map(f => (
              <div className="field" key={f.key}>
                <div className="field-label">{f.label}</div>
                <NumberField
                  className="field-input"
                  value={s[f.key]}
                  onChange={val => updateField(f.key, val)}
                />
                <div className="field-help">{f.help}</div>
              </div>
            ))}

            <div className="field">
              <div className="field-label">Meta de clientes nuevos / mes</div>
              <NumberField
                className="field-input"
                value={s.metaClientesMes}
                onChange={val => updateField('metaClientesMes', val)}
              />
              <div className="field-help">para el planeador de presupuesto</div>
            </div>
          </div>

          <div className="right-col">
            <div className="card">
              <div className="status-row">
                <div>
                  <div className="card-label" style={{ marginBottom: 4 }}>Relación LTV : CAC (mezcla de canales)</div>
                  <div className="status-value">{isFinite(acq.ratio) ? acq.ratio.toFixed(1) + ' : 1' : '—'}</div>
                </div>
                <div className="pill" style={{ color: acqTone.c, background: acqTone.glow }}>
                  <span className="pulse-dot" />
                  {acqStatus.label}
                </div>
              </div>

              <div className="bento" style={{ marginTop: 18 }}>
                <div className="stat">
                  <div className="stat-label">CAC promedio ponderado</div>
                  <div className="stat-value">{fmt(acq.cac, moneda)}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">Compras en su vida</div>
                  <div className="stat-value">{isFinite(acq.comprasVida) ? acq.comprasVida.toFixed(1) : '—'}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">LTV (valor de vida)</div>
                  <div className="stat-value">{fmt(acq.ltv, moneda)}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">ROI de adquisición</div>
                  <div className="stat-value" style={{ color: acq.roi >= 0 ? '#34D399' : '#FB7185' }}>
                    {isFinite(acq.roi) ? fmtPct(acq.roi) : '—'}
                  </div>
                </div>
              </div>
            </div>

            <div className="card">
              <div className="card-label">Ranking de canales por CAC</div>
              {s.canales.length === 0 ? (
                <div className="field-help">Agrega al menos un canal para comparar.</div>
              ) : acq.porCanal.map((c, i) => {
                const maxCac = Math.max(...acq.porCanal.map(x => isFinite(x.cac) ? x.cac : 0), 1);
                const widthPct = isFinite(c.cac) ? Math.max(6, (c.cac / maxCac) * 100) : 100;
                const t = !isFinite(c.ratio) ? TONE.warn : c.ratio < 1 ? TONE.danger : c.ratio < 3 ? TONE.warn : TONE.good;
                return (
                  <div key={c.id} style={{ marginBottom: 14 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12, marginBottom: 5 }}>
                      <span style={{ fontWeight: 600 }}>{i === 0 ? 'Más eficiente — ' : ''}{c.nombre}</span>
                      <span style={{ fontFamily: 'JetBrains Mono', color: t.c, fontSize: 11.5 }}>
                        {fmt(c.cac, moneda)} · {isFinite(c.ratio) ? c.ratio.toFixed(1) + ':1' : '—'}
                      </span>
                    </div>
                    <div className="rank-track">
                      <div className="rank-fill" style={{ width: widthPct + '%', background: t.c }} />
                    </div>
                  </div>
                );
              })}
            </div>

            <div className="card">
              <div className="card-label">CAC frente a LTV por cliente</div>
              {(() => {
                const total = Math.max(acq.ltv, acq.cac, 1);
                const cacFrac = Math.max(0, Math.min(1, acq.cac / total));
                const restFrac = Math.max(0, 1 - cacFrac);
                return (
                  <>
                    <div className="breakdown-bar">
                      <div className="seg" style={{ width: (cacFrac * 100) + '%', background: 'linear-gradient(135deg, #FB7185, #BE123C)' }}>
                        {cacFrac > 0.14 ? fmt(acq.cac, moneda) : ''}
                      </div>
                      <div className="seg" style={{ width: (restFrac * 100) + '%', background: acq.ltv >= acq.cac ? 'linear-gradient(135deg, var(--teal), #059669)' : 'rgba(255,255,255,0.1)' }}>
                        {restFrac > 0.14 ? fmt(Math.max(acq.ltv - acq.cac, 0), moneda) : ''}
                      </div>
                    </div>
                    <div className="legend">
                      <span><span className="dot" style={{ background: '#FB7185' }}></span>CAC recuperado</span>
                      <span><span className="dot" style={{ background: 'var(--teal)' }}></span>valor neto ganado por cliente</span>
                    </div>
                  </>
                );
              })()}
            </div>

            <div className="card">
              <div className="card-label">Planeador: presupuesto para tu meta</div>
              <div className="bento">
                <div className="stat">
                  <div className="stat-label">Meta de clientes</div>
                  <div className="stat-value">{s.metaClientesMes}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">Presupuesto necesario</div>
                  <div className="stat-value">{fmt(s.metaClientesMes * acq.cac, moneda)}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">Valor esperado (LTV total)</div>
                  <div className="stat-value">{fmt(s.metaClientesMes * acq.ltv, moneda)}</div>
                </div>
                <div className="stat">
                  <div className="stat-label">Retorno neto esperado</div>
                  <div className="stat-value" style={{ color: (s.metaClientesMes * (acq.ltv - acq.cac)) >= 0 ? '#34D399' : '#FB7185' }}>
                    {fmt(s.metaClientesMes * (acq.ltv - acq.cac), moneda)}
                  </div>
                </div>
              </div>
              <div className="field-help" style={{ marginTop: 10 }}>calculado con tu CAC promedio ponderado actual entre canales</div>
            </div>
          </div>
        </div>

        <div className="section-title">Comparativo de escenarios</div>
        <div className="cmp-grid">
          {scenarios.map((sc, i) => {
            const m = computeMetrics(sc);
            const a = computeAcquisition(sc, m.margenUnit);
            return (
              <div key={sc.id} className={'cmp-card' + (i === active ? ' active' : '')} onClick={() => setActive(i)}>
                <div className="cmp-name">{sc.nombre}</div>
                <div className="cmp-row"><span>Precio</span><span>{fmt(sc.precio, moneda)}</span></div>
                <div className="cmp-row"><span>Margen/u.</span><span>{fmt(m.margenUnit, moneda)}</span></div>
                <div className="cmp-row"><span>Pto. equilibrio</span><span>{fmtUnits(m.puntoEquilibrioUnidades)}</span></div>
                <div className="cmp-row"><span>Utilidad/mes</span><span style={{ color: m.utilidadNeta >= 0 ? '#34D399' : '#FB7185' }}>{fmt(m.utilidadNeta, moneda)}</span></div>
                <div className="cmp-row"><span>LTV : CAC</span><span style={{ color: a.ratio >= 3 ? '#34D399' : a.ratio >= 1 ? '#FBBF24' : '#FB7185' }}>{isFinite(a.ratio) ? a.ratio.toFixed(1) + ':1' : '—'}</span></div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}
