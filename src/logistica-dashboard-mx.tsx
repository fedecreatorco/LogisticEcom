import { useState, useRef, useMemo } from "react";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip,
  ResponsiveContainer, ReferenceLine, Cell,
} from "recharts";
import * as XLSX from "xlsx";
import {
  UploadSimple,
  CheckCircle,
  Warning,
  ArrowCounterClockwise,
  Truck,
  XCircle,
  FileXls,
  Package,
  FileText,
  MinusCircle,
  CurrencyDollar,
  ChartLineUp,
} from "@phosphor-icons/react";
import mexicoPaths from "./mexico-paths.json";

// ── Tipos ────────────────────────────────────────────────────────────────────

interface Orden {
  id: string;
  fecha: string;
  cliente: string;
  telefono: string;
  guia: string;
  estadoOriginal: string;
  estadoGrupo: GrupoEstado;
  ciudad: string;
  estado: string;
  transportadora: string;
  producto: string;
  cantidad: string;
  total: number;
  ganancia: number;
  novedad: string;
}

type GrupoEstado =
  | "Guía generada"
  | "Despachado"
  | "Novedad"
  | "Devolución"
  | "Cancelado"
  | "Entregado";

// ── Mapeo de estatus Dropi México ────────────────────────────────────────────

const GRUPOS: Record<string, GrupoEstado> = {
  GUIA_GENERADA: "Guía generada",
  "PENDIENTE CONFIRMACION": "Guía generada",
  PENDIENTE: "Guía generada",
  "PREPARADO PARA TRANSPORTADORA": "Guía generada",
  "POR ENVIAR": "Guía generada",
  DESPACHADA: "Despachado",
  "EN BODEGA ORIGEN": "Despachado",
  "EN REPARTO": "Despachado",
  "EN BODEGA TRANSPORTADORA": "Despachado",
  "EN TRANSITO": "Despachado",
  "EN RUTA": "Despachado",
  "EN ESPERA DE RUTA DOMESTICA": "Despachado",
  "BODEGA DESTINO": "Despachado",
  "EN BODEGA DESTINO": "Despachado",
  "EN PROCESAMIENTO": "Despachado",
  "INTENTO DE ENTREGA": "Despachado",
  "RECLAME EN OFICINA": "Despachado",
  "SIN MOVIMIENTOS": "Despachado",
  "EN CAMINO": "Despachado",
  RECOLECTADO: "Despachado",
  "NOVEDAD SOLUCIONADA": "Despachado",
  NOVEDAD: "Novedad",
  DEVOLUCION: "Devolución",
  "EN PROCESO DE DEVOLUCION": "Devolución",
  DEVUELTO: "Devolución",
  CANCELADO: "Cancelado",
  RECHAZADO: "Cancelado",
  ENTREGADO: "Entregado",
};

function grupoDeEstado(estatus: string): GrupoEstado {
  const key = (estatus ?? "").toUpperCase().trim();
  return GRUPOS[key] ?? "Despachado";
}

const GRUPO_CONFIG: Record<
  GrupoEstado,
  { color: string; bg: string; border: string; icon: React.ElementType }
> = {
  "Guía generada": { color: "text-blue-500",    bg: "bg-blue-500/10",    border: "border-blue-500/20",    icon: FileXls },
  Despachado:      { color: "text-amber-500",   bg: "bg-amber-500/10",   border: "border-amber-500/20",   icon: Truck },
  Novedad:         { color: "text-orange-500",  bg: "bg-orange-500/10",  border: "border-orange-500/20",  icon: Warning },
  Devolución:      { color: "text-red-500",     bg: "bg-red-500/10",     border: "border-red-500/20",     icon: ArrowCounterClockwise },
  Cancelado:       { color: "text-slate-400",   bg: "bg-slate-100",      border: "border-slate-200",      icon: XCircle },
  Entregado:       { color: "text-emerald-500", bg: "bg-emerald-500/10", border: "border-emerald-500/20", icon: CheckCircle },
};

const GRUPOS_ORDEN: GrupoEstado[] = [
  "Guía generada", "Despachado", "Novedad", "Devolución", "Cancelado", "Entregado",
];

// ── Normalización de nombres de estado ──────────────────────────────────────

function normEstado(s: string): string {
  return (s ?? "")
    .toUpperCase()
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/\bCIUDAD\s+DE\s+MEXICO\b/g, "CIUDAD DE MEXICO")
    .replace(/\bCDMX\b/g, "CIUDAD DE MEXICO")
    .replace(/\bD\.?F\.?\b/g, "CIUDAD DE MEXICO")
    .replace(/\bEDO\.?\s*(DE\s*)?MEX(ICO)?\b/g, "MEXICO")
    .replace(/\bESTADO\s+DE\s+MEXICO\b/g, "MEXICO")
    .replace(/\bNL\b/g, "NUEVO LEON")
    .replace(/\bQROO\b/g, "QUINTANA ROO")
    .replace(/\bBC\b/g, "BAJA CALIFORNIA")
    .replace(/\bBCS\b/g, "BAJA CALIFORNIA SUR")
    .replace(/\bSLP\b/g, "SAN LUIS POTOSI")
    .replace(/[.,]/g, "")
    .trim();
}

// ── Lectura del Excel ───────────────────────────────────────────────────────

function buscarCol(headers: string[], ...candidatos: string[]): number {
  for (const c of candidatos) {
    const idx = headers.indexOf(c.toUpperCase().trim());
    if (idx >= 0) return idx;
  }
  return -1;
}

function parsearExcel(
  file: File
): Promise<{ ordenes: Orden[]; fechaReporte: string; fechaDesde: string; fechaHasta: string }> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target!.result as ArrayBuffer);
        const wb = XLSX.read(data, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows: string[][] = XLSX.utils.sheet_to_json(ws, {
          header: 1, raw: false, defval: "",
        }) as string[][];

        if (rows.length < 2) { reject(new Error("El archivo no contiene datos.")); return; }

        const headers = rows[0].map((h) => String(h).trim().toUpperCase());

        const COL = {
          fechaReporte: buscarCol(headers, "FECHA DE REPORTE", "REPORT DATE"),
          id:           buscarCol(headers, "ID", "ORDER ID", "PEDIDO"),
          fecha:        buscarCol(headers, "FECHA", "DATE", "FECHA PEDIDO", "FECHA DE PEDIDO"),
          cliente:      buscarCol(headers, "NOMBRE CLIENTE", "CLIENTE", "CUSTOMER NAME", "NOMBRE"),
          telefono:     buscarCol(headers, "TELÉFONO", "TELEFONO", "PHONE", "TEL"),
          guia:         buscarCol(headers, "NÚMERO GUIA", "NUMERO GUIA", "GUIA", "TRACKING", "NUMERO DE GUIA"),
          estatus:      buscarCol(headers, "ESTATUS", "STATUS", "ESTADO", "ESTADO PEDIDO"),
          ciudad:       buscarCol(headers, "CIUDAD DESTINO", "CIUDAD", "CITY", "MUNICIPIO", "DELEGACION"),
          estadoDest:   buscarCol(headers,
            "ESTADO DESTINO", "ESTADO", "DEPARTAMENTO DESTINO", "DEPARTAMENTO",
            "STATE", "PROVINCIA", "ENTIDAD"
          ),
          transportadora: buscarCol(headers, "TRANSPORTADORA", "CARRIER", "PAQUETERIA", "MENSAJERIA"),
          totalOrden:   buscarCol(headers, "TOTAL DE LA ORDEN", "TOTAL", "MONTO", "VALOR", "PRECIO"),
          ganancia:     buscarCol(headers, "GANANCIA", "PROFIT", "UTILIDAD", "MARGEN"),
          producto:     buscarCol(headers, "PRODUCTO", "PRODUCT", "ARTICULO", "ITEM"),
          cantidad:     buscarCol(headers, "CANTIDAD", "QTY", "QUANTITY", "PIEZAS"),
          novedad:      buscarCol(headers, "NOVEDAD", "INCIDENCIA", "ISSUE", "OBSERVACION"),
        };

        const fechaReporte =
          COL.fechaReporte >= 0 ? String(rows[1][COL.fechaReporte] ?? "") : "";

        const rawOrdenes: Orden[] = rows.slice(1).map((row) => {
          const get = (i: number) => (i >= 0 ? String(row[i] ?? "").trim() : "");
          const getNum = (i: number) =>
            i >= 0 ? parseFloat(String(row[i] ?? "0").replace(/,/g, "")) || 0 : 0;

          return {
            id:             get(COL.id),
            fecha:          get(COL.fecha),
            cliente:        get(COL.cliente),
            telefono:       get(COL.telefono),
            guia:           get(COL.guia),
            estadoOriginal: get(COL.estatus),
            estadoGrupo:    grupoDeEstado(get(COL.estatus)),
            ciudad:         get(COL.ciudad),
            estado:         get(COL.estadoDest),
            transportadora: get(COL.transportadora),
            total:          getNum(COL.totalOrden),
            ganancia:       getNum(COL.ganancia),
            producto:       get(COL.producto),
            cantidad:       get(COL.cantidad),
            novedad:        get(COL.novedad),
          };
        });

        const mapaOrdenes = new Map<string, Orden>();
        for (const o of rawOrdenes) {
          if (!o.id) continue;
          if (mapaOrdenes.has(o.id)) {
            const base = mapaOrdenes.get(o.id)!;
            base.producto = base.producto ? `${base.producto} + ${o.producto}` : o.producto;
            base.cantidad = String((parseInt(base.cantidad) || 0) + (parseInt(o.cantidad) || 0));
            base.total    += o.total;
            base.ganancia += o.ganancia;
            if (o.novedad && !base.novedad) base.novedad = o.novedad;
          } else {
            mapaOrdenes.set(o.id, { ...o });
          }
        }
        const ordenes = Array.from(mapaOrdenes.values());

        const fechas     = ordenes.map((o) => o.fecha).filter(Boolean);
        const fechaDesde = fechas[fechas.length - 1] ?? "";
        const fechaHasta = fechas[0] ?? "";
        resolve({ ordenes, fechaReporte, fechaDesde, fechaHasta });
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error("No se pudo leer el archivo."));
    reader.readAsArrayBuffer(file);
  });
}

// ── Utilidades ───────────────────────────────────────────────────────────────

function dmdyToISO(fecha: string): string {
  const [d, m, y] = fecha.split("-");
  if (!d || !m || !y) return "";
  return `${y}-${m}-${d}`;
}

function formatMXN(n: number) {
  if (!n) return "$0";
  return "$" + Math.round(n).toLocaleString("es-MX");
}

// ── Sub-estados para KPI cards ───────────────────────────────────────────────

const ESTADOS_TRANSITO_GLOBAL  = ["EN TRANSITO", "EN RUTA", "EN ESPERA DE RUTA DOMESTICA", "BODEGA DESTINO", "EN BODEGA DESTINO", "EN BODEGA ORIGEN", "EN BODEGA TRANSPORTADORA", "EN PROCESAMIENTO", "EN CAMINO", "RECOLECTADO"];
const ESTADOS_REPARTO_GLOBAL   = ["EN REPARTO", "INTENTO DE ENTREGA"];
const ESTADOS_RECLAMA_GLOBAL   = ["RECLAME EN OFICINA"];
const ESTADOS_SIN_MOV_GLOBAL   = ["SIN MOVIMIENTOS"];

// ── Fila de agregación ───────────────────────────────────────────────────────

type FilaAgg = {
  nombre: string; keyNorm: string;
  recibidos: number; recibidosMonto: number;
  despachados: number; despachadosMonto: number;
  sinRecaudo: number; sinRecaudoMonto: number;
  entregados: number; entregadosMonto: number;
};

function crearFila(nombre: string, keyNorm: string): FilaAgg {
  return { nombre, keyNorm, recibidos: 0, recibidosMonto: 0, despachados: 0, despachadosMonto: 0, sinRecaudo: 0, sinRecaudoMonto: 0, entregados: 0, entregadosMonto: 0 };
}

function acumularFila(f: FilaAgg, o: Orden) {
  f.recibidos      += 1;
  f.recibidosMonto += o.total;
  const g = o.estadoGrupo;
  if (g === "Despachado" || g === "Entregado" || g === "Novedad") {
    f.despachados      += 1;
    f.despachadosMonto += o.total;
  }
  if (g === "Entregado") {
    f.entregados      += 1;
    f.entregadosMonto += o.total;
  }
  if (g === "Cancelado" || g === "Devolución") {
    f.sinRecaudo      += 1;
    f.sinRecaudoMonto += o.total;
  }
}

// ── Mapa de México ───────────────────────────────────────────────────────────

type EstadoPath = { n: string; d: string; cx: number; cy: number };

function MapaMexico({
  data, montos, seleccionado, onSelect,
}: {
  data: Record<string, number>;
  montos: Record<string, number>;
  seleccionado: string | null;
  onSelect: (k: string) => void;
}) {
  const valores = Object.values(data).filter((v) => v > 0).sort((a, b) => a - b);
  const q1 = valores[Math.floor(valores.length * 0.25)] ?? 0;
  const q2 = valores[Math.floor(valores.length * 0.50)] ?? 0;
  const q3 = valores[Math.floor(valores.length * 0.75)] ?? 0;

  function fillFor(v: number): string {
    if (!v) return "rgb(241,245,249)";
    if (v <= q1) return "rgba(59,130,246,0.18)";
    if (v <= q2) return "rgba(59,130,246,0.40)";
    if (v <= q3) return "rgba(59,130,246,0.65)";
    return "rgba(59,130,246,0.92)";
  }

  const opacidades = [0, 0.18, 0.40, 0.65, 0.92];

  return (
    <div className="relative w-full">
      <div className="absolute top-0 right-0 flex items-center gap-2 text-[10px] text-slate-400 z-10">
        <span>Menos</span>
        <div className="flex gap-0.5">
          {opacidades.map((op) => (
            <div
              key={op}
              className="w-3 h-3 rounded-sm border border-slate-200"
              style={{ background: op === 0 ? "rgb(241,245,249)" : `rgba(59,130,246,${op})` }}
            />
          ))}
        </div>
        <span>Más</span>
      </div>
      <svg viewBox="0 0 900 650" className="w-full h-auto">
        {(mexicoPaths as EstadoPath[]).map((est) => {
          const k      = normEstado(est.n);
          const count  = data[k] ?? 0;
          const monto  = montos[k] ?? 0;
          const activo = seleccionado === k;
          const nombre = est.n.toLowerCase().replace(/\b\w/g, (c) => c.toUpperCase());
          return (
            <path
              key={est.n}
              d={est.d}
              fill={fillFor(count)}
              stroke={activo ? "#FF5911" : count ? "rgba(148,163,184,0.7)" : "rgba(203,213,225,0.8)"}
              strokeWidth={activo ? 1.8 : 0.7}
              onClick={count ? () => onSelect(k) : undefined}
              style={{
                cursor: count ? "pointer" : "default",
                opacity: seleccionado && !activo ? 0.45 : 1,
                transition: "opacity 0.15s ease, stroke-width 0.15s ease",
              }}
            >
              <title>
                {nombre}: {count} pedidos · {monto ? "$" + Math.round(monto).toLocaleString("es-MX") : "$0"}
              </title>
            </path>
          );
        })}
      </svg>
    </div>
  );
}

// ── Componente principal ─────────────────────────────────────────────────────

export function LogisticaDashboardMX() {
  const [ordenes, setOrdenes]               = useState<Orden[]>([]);
  const [fechaReporte, setFechaReporte]     = useState("");
  const [fechaDesde, setFechaDesde]         = useState("");
  const [fechaHasta, setFechaHasta]         = useState("");
  const [nombreArchivo, setNombreArchivo]   = useState("");
  const [filtro, setFiltro]                 = useState<GrupoEstado | "Todas">("Todas");
  const [pagina, setPagina]                 = useState(1);
  const [porPagina, setPorPagina]           = useState(10);
  const [filtroDesdeISO, setFiltroDesdeISO] = useState("");
  const [filtroHastaISO, setFiltroHastaISO] = useState("");
  const [cargando, setCargando]             = useState(false);
  const [error, setError]                   = useState("");
  const [drag, setDrag]                     = useState(false);
  const [busquedaProducto, setBusquedaProducto] = useState("");
  const [estadoSeleccionado, setEstadoSeleccionado] = useState<string | null>(null);
  // Nuevos campos manuales
  const [ordenesReales, setOrdenesReales]   = useState<string>("");
  const [gastoAds, setGastoAds]             = useState<string>("");
  const [tasaEntrega, setTasaEntrega]       = useState<number>(60);
  const inputRef = useRef<HTMLInputElement>(null);

  async function procesar(file: File) {
    if (!file.name.endsWith(".xlsx") && !file.name.endsWith(".xls")) {
      setError("El archivo debe ser .xlsx o .xls");
      return;
    }
    setCargando(true);
    setError("");
    try {
      const { ordenes: data, fechaReporte: fecha, fechaDesde: desde, fechaHasta: hasta } =
        await parsearExcel(file);
      setOrdenes(data);
      setFechaReporte(fecha);
      setFechaDesde(desde);
      setFechaHasta(hasta);
      setFiltroDesdeISO(dmdyToISO(desde));
      setFiltroHastaISO(dmdyToISO(hasta));
      setNombreArchivo(file.name);
      setFiltro("Todas");
    } catch {
      setError("No se pudo leer el archivo. Asegúrate de que sea el reporte de Dropi México.");
    } finally {
      setCargando(false);
    }
  }

  function onInputChange(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (file) procesar(file);
    e.target.value = "";
  }

  function onDrop(e: React.DragEvent) {
    e.preventDefault();
    setDrag(false);
    const file = e.dataTransfer.files?.[0];
    if (file) procesar(file);
  }

  const ordenesFiltradas = useMemo(() => {
    return ordenes.filter((o) => {
      if (!filtroDesdeISO && !filtroHastaISO) return true;
      const iso = dmdyToISO(o.fecha);
      if (filtroDesdeISO && iso < filtroDesdeISO) return false;
      if (filtroHastaISO && iso > filtroHastaISO) return false;
      return true;
    });
  }, [ordenes, filtroDesdeISO, filtroHastaISO]);

  const conteosPorGrupo = useMemo(
    () => GRUPOS_ORDEN.reduce((acc, g) => {
      acc[g] = ordenesFiltradas.filter((o) => o.estadoGrupo === g).length;
      return acc;
    }, {} as Record<GrupoEstado, number>),
    [ordenesFiltradas]
  );

  const totalFacturado = useMemo(() => ordenesFiltradas.reduce((s, o) => s + o.total, 0), [ordenesFiltradas]);
  const totalGanancia  = useMemo(() => ordenesFiltradas.reduce((s, o) => s + o.ganancia, 0), [ordenesFiltradas]);

  const agregacionEstado = useMemo(() => {
    const acc: Record<string, FilaAgg> = {};
    for (const o of ordenesFiltradas) {
      const nombre = o.estado || "Sin dato";
      const k = normEstado(nombre);
      if (!acc[k]) acc[k] = crearFila(nombre, k);
      acumularFila(acc[k], o);
    }
    const filas = Object.values(acc).sort((a, b) => b.recibidos - a.recibidos);
    const dataMapa: Record<string, number>  = {};
    const montosMapa: Record<string, number> = {};
    for (const f of filas) { dataMapa[f.keyNorm] = f.recibidos; montosMapa[f.keyNorm] = f.recibidosMonto; }
    return { filas, dataMapa, montosMapa };
  }, [ordenesFiltradas]);

  const agregacionMunicipio = useMemo(() => {
    if (!estadoSeleccionado) return [] as FilaAgg[];
    const acc: Record<string, FilaAgg> = {};
    for (const o of ordenesFiltradas) {
      if (normEstado(o.estado || "Sin dato") !== estadoSeleccionado) continue;
      const nombre = o.ciudad || "Sin dato";
      const k = normEstado(nombre);
      if (!acc[k]) acc[k] = crearFila(nombre, k);
      acumularFila(acc[k], o);
    }
    return Object.values(acc).sort((a, b) => b.recibidos - a.recibidos);
  }, [ordenesFiltradas, estadoSeleccionado]);

  const agregacionEstadoGeneral = useMemo(() => {
    const total = ordenesFiltradas.length || 1;
    const upper = (s: string) => (s ?? "").toUpperCase().trim();
    const inSet = (set: string[]) => ordenesFiltradas.filter((o) => set.includes(upper(o.estadoOriginal)));
    const despachados = ordenesFiltradas.filter((o) => o.estadoGrupo === "Despachado" || o.estadoGrupo === "Entregado");
    const entregados  = ordenesFiltradas.filter((o) => o.estadoGrupo === "Entregado");
    const devs        = ordenesFiltradas.filter((o) => o.estadoGrupo === "Devolución");
    const novs        = ordenesFiltradas.filter((o) => o.estadoGrupo === "Novedad");
    const transito    = inSet(ESTADOS_TRANSITO_GLOBAL);
    const reparto     = inSet(ESTADOS_REPARTO_GLOBAL);
    const reclama     = inSet(ESTADOS_RECLAMA_GLOBAL);
    const sinMov      = inSet(ESTADOS_SIN_MOV_GLOBAL);
    const sum = (arr: Orden[]) => arr.reduce((s, o) => s + o.total, 0);
    return {
      total, despachados, entregados, devs, novs, transito, reparto, reclama, sinMov,
      totalDespachado: sum(despachados), totalEntregado: sum(entregados),
      totalDev: sum(devs), totalNov: sum(novs),
      totalTransito: sum(transito), totalReparto: sum(reparto),
      totalReclama: sum(reclama), totalSinMov: sum(sinMov),
    };
  }, [ordenesFiltradas]);

  const agregacionProductos = useMemo(() => {
    type StatsProd = {
      nombre: string; total: number; totalMonto: number;
      entregados: number; entregadosMonto: number;
      transito: number; transitoMonto: number;
      reparto: number; repartoMonto: number;
      cancelados: number; canceladosMonto: number;
      devueltos: number; devueltosMonto: number;
    };
    const upper = (s: string) => (s ?? "").toUpperCase().trim();
    const map: Record<string, StatsProd> = {};
    for (const o of ordenesFiltradas) {
      const nombre = o.producto || "Sin producto";
      if (!map[nombre]) map[nombre] = { nombre, total: 0, totalMonto: 0, entregados: 0, entregadosMonto: 0, transito: 0, transitoMonto: 0, reparto: 0, repartoMonto: 0, cancelados: 0, canceladosMonto: 0, devueltos: 0, devueltosMonto: 0 };
      const s = map[nombre];
      s.total += 1; s.totalMonto += o.total;
      if (o.estadoGrupo === "Entregado") { s.entregados++; s.entregadosMonto += o.total; }
      else if (o.estadoGrupo === "Despachado") {
        if (ESTADOS_REPARTO_GLOBAL.includes(upper(o.estadoOriginal))) { s.reparto++; s.repartoMonto += o.total; }
        else { s.transito++; s.transitoMonto += o.total; }
      } else if (o.estadoGrupo === "Cancelado") { s.cancelados++; s.canceladosMonto += o.total; }
        else if (o.estadoGrupo === "Devolución") { s.devueltos++; s.devueltosMonto += o.total; }
    }
    return Object.values(map).sort((a, b) => b.totalMonto - a.totalMonto);
  }, [ordenesFiltradas]);

  // Cálculos para tasa de cancelación real (antes de entrar a Dropi)
  const ordenesRealesNum = parseInt(ordenesReales.replace(/\D/g, "")) || 0;
  const canceladasAntesDropi = Math.max(0, ordenesRealesNum - ordenesFiltradas.length);
  const tasaCancelacionReal = ordenesRealesNum > 0
    ? Math.round((canceladasAntesDropi / ordenesRealesNum) * 100)
    : null;

  // Cálculos para flujo de caja / ads
  const gastoAdsNum = parseFloat(gastoAds.replace(/[^0-9.]/g, "")) || 0;
  const ordenesEnTransito = useMemo(
    () => ordenesFiltradas.filter((o) => o.estadoGrupo === "Despachado" || o.estadoGrupo === "Novedad"),
    [ordenesFiltradas]
  );
  const montoEnTransito = ordenesEnTransito.reduce((s, o) => s + o.total, 0);

  // Ganancia potencial estimada usando tasa de entrega ajustable (default 60%)
  // Margen promedio calculado desde órdenes ya entregadas
  const totalEntregadosFacturado = useMemo(
    () => ordenesFiltradas.filter((o) => o.estadoGrupo === "Entregado").reduce((s, o) => s + o.total, 0),
    [ordenesFiltradas]
  );
  const margenPromedio = totalEntregadosFacturado > 0 ? totalGanancia / totalEntregadosFacturado : 0;
  // Ganancia estimada: monto en tránsito × % de entrega esperada × margen promedio
  const gananciaEnTransitoEstimada = montoEnTransito * (tasaEntrega / 100) * margenPromedio;

  const rentabilidadNetaAds = totalGanancia - gastoAdsNum;
  const flujoCajaProyectado = totalGanancia + gananciaEnTransitoEstimada - gastoAdsNum;

  const filasFiltradas = filtro === "Todas" ? ordenesFiltradas : ordenesFiltradas.filter((o) => o.estadoGrupo === filtro);
  const totalPaginas   = Math.max(1, Math.ceil(filasFiltradas.length / porPagina));
  const paginaActual   = Math.min(pagina, totalPaginas);
  const filasVisibles  = filasFiltradas.slice((paginaActual - 1) * porPagina, paginaActual * porPagina);

  function cambiarFiltro(g: GrupoEstado | "Todas") { setFiltro(g); setPagina(1); }
  function cambiarPorPagina(n: number) { setPorPagina(n); setPagina(1); }

  const cardClass = "bg-white border border-slate-200 rounded-2xl shadow-[0_4px_16px_rgba(91,140,170,0.10)]";

  // ── Estado vacío ─────────────────────────────────────────────────────────
  if (ordenes.length === 0) {
    return (
      <div className="w-full">
        <div
          className={`rounded-2xl border-2 border-dashed p-12 flex flex-col items-center gap-4 cursor-pointer transition-all ${drag ? "border-[#FF5911]/60 bg-[#FF5911]/5" : "border-slate-200 bg-white hover:border-slate-300"}`}
          onClick={() => inputRef.current?.click()}
          onDragOver={(e) => { e.preventDefault(); setDrag(true); }}
          onDragLeave={() => setDrag(false)}
          onDrop={onDrop}
        >
          <div className="w-14 h-14 rounded-2xl bg-slate-50 border border-slate-200 flex items-center justify-center">
            {cargando
              ? <div className="w-5 h-5 border-2 border-[#FF5911]/40 border-t-[#FF5911] rounded-full animate-spin" />
              : <UploadSimple size={24} weight="light" className="text-slate-400" />}
          </div>
          <div className="text-center">
            <p className="text-sm text-slate-500">{cargando ? "Procesando..." : "Arrastra tu archivo aquí o haz clic para subir"}</p>
            <p className="text-xs text-slate-400 mt-1">Reporte .xlsx de Dropi México</p>
          </div>
        </div>
        {error && <p className="mt-4 text-sm text-red-500 text-center">{error}</p>}
        <input ref={inputRef} type="file" accept=".xlsx,.xls" className="hidden" onChange={onInputChange} />
      </div>
    );
  }

  // ── Dashboard con datos ──────────────────────────────────────────────────
  return (
    <div className="w-full flex flex-col gap-6">

      {/* Barra de reporte */}
      <div className={`${cardClass} px-6 py-4 flex items-center justify-between gap-6`}>
        <div className="flex flex-col gap-0.5 min-w-0">
          <p className="font-extrabold text-xl text-slate-900 leading-tight truncate">{nombreArchivo}</p>
          <p className="text-xs text-slate-400">
            {fechaDesde && fechaHasta
              ? `Reporte del ${fechaDesde}${fechaDesde !== fechaHasta ? ` al ${fechaHasta}` : ""}`
              : fechaReporte}
          </p>
        </div>
        <div className="flex items-center gap-3 bg-slate-50 border border-slate-200 rounded-xl px-4 py-2.5">
          <span className="text-xs text-slate-400 shrink-0">Filtrar</span>
          <div className="flex items-center gap-2">
            <input type="date" value={filtroDesdeISO} min={dmdyToISO(fechaDesde)} max={filtroHastaISO || dmdyToISO(fechaHasta)} onChange={(e) => { setFiltroDesdeISO(e.target.value); setPagina(1); }} className="bg-transparent text-sm text-slate-700 outline-none cursor-pointer" />
            <span className="text-slate-300">—</span>
            <input type="date" value={filtroHastaISO} min={filtroDesdeISO || dmdyToISO(fechaDesde)} max={dmdyToISO(fechaHasta)} onChange={(e) => { setFiltroHastaISO(e.target.value); setPagina(1); }} className="bg-transparent text-sm text-slate-700 outline-none cursor-pointer" />
          </div>
          {(filtroDesdeISO !== dmdyToISO(fechaDesde) || filtroHastaISO !== dmdyToISO(fechaHasta)) && (
            <button onClick={() => { setFiltroDesdeISO(dmdyToISO(fechaDesde)); setFiltroHastaISO(dmdyToISO(fechaHasta)); setPagina(1); }} className="text-xs text-[#FF5911]/70 hover:text-[#FF5911] transition shrink-0">Limpiar</button>
          )}
        </div>
        <button onClick={() => inputRef.current?.click()} className="flex items-center gap-2 bg-slate-50 border border-slate-200 text-slate-500 text-sm rounded-xl px-4 py-2.5 hover:bg-slate-100 hover:text-slate-700 transition shrink-0">
          <UploadSimple size={15} /> Cargar otro
        </button>
        <input ref={inputRef} type="file" accept=".xlsx,.xls" className="hidden" onChange={onInputChange} />
      </div>

      {/* ── Tasa de Efectividad Logística Real (ciclo cerrado) ── */}
      {(() => {
        const entregados    = conteosPorGrupo["Entregado"];
        const devoluciones  = conteosPorGrupo["Devolución"];
        const enProceso     = conteosPorGrupo["Despachado"];
        const novedades     = conteosPorGrupo["Novedad"];
        const cancelados    = conteosPorGrupo["Cancelado"];
        const guiaGen       = conteosPorGrupo["Guía generada"];
        const cicloCerrado  = entregados + devoluciones;
        const totalPedidos  = ordenesFiltradas.length;
        const tasaEf        = cicloCerrado > 0
          ? Math.round((entregados / cicloCerrado) * 10000) / 100
          : null;

        const colorNum  = tasaEf === null ? "text-slate-400"
          : tasaEf >= 70 ? "text-emerald-500"
          : tasaEf >= 55 ? "text-amber-500"
          : "text-red-500";
        const colorBg   = tasaEf === null ? "bg-slate-100"
          : tasaEf >= 70 ? "bg-emerald-50"
          : tasaEf >= 55 ? "bg-amber-50"
          : "bg-red-50";
        const colorBar  = tasaEf === null ? "bg-slate-300"
          : tasaEf >= 70 ? "bg-emerald-500"
          : tasaEf >= 55 ? "bg-amber-500"
          : "bg-red-500";
        const colorBorder = tasaEf === null ? "border-slate-200"
          : tasaEf >= 70 ? "border-emerald-200"
          : tasaEf >= 55 ? "border-amber-200"
          : "border-red-200";
        const etiqueta  = tasaEf === null ? "Sin datos de ciclo cerrado"
          : tasaEf >= 70 ? "Excelente · sigue optimizando"
          : tasaEf >= 55 ? "Aceptable · margen de mejora"
          : "Crítica · revisar transportadora y validación";

        return (
          <div className={`${colorBg} border-2 ${colorBorder} rounded-2xl p-6 shadow-[0_4px_20px_rgba(91,140,170,0.10)]`}>
            {/* Header */}
            <div className="flex items-center justify-between mb-5">
              <div>
                <p className="text-xs tracking-widest uppercase text-slate-500 font-semibold">Tasa de Efectividad Logística Real</p>
                <p className="text-xs text-slate-400 mt-0.5">Método de ciclo cerrado · excluye paquetes en tránsito, novedades y cancelados</p>
              </div>
              {tasaEf !== null && (
                <span className={`text-xs font-semibold px-3 py-1 rounded-full border ${colorBorder} ${colorNum} bg-white`}>
                  {etiqueta}
                </span>
              )}
            </div>

            <div className="flex gap-8 items-start flex-wrap md:flex-nowrap">
              {/* Número grande */}
              <div className="shrink-0">
                <p className={`text-7xl font-extrabold leading-none ${colorNum}`}>
                  {tasaEf !== null ? `${tasaEf.toFixed(2)}%` : "—"}
                </p>
                <p className="text-sm text-slate-500 mt-2">
                  {cicloCerrado > 0
                    ? `${entregados} cobros exitosos de ${cicloCerrado} intentos cerrados`
                    : "No hay ciclo cerrado aún · todos en tránsito"}
                </p>
                {cicloCerrado > 0 && (
                  <div className="mt-3 w-48">
                    <div className="h-2.5 bg-white/70 rounded-full overflow-hidden border border-white/50">
                      <div className={`h-full rounded-full ${colorBar} transition-all`}
                        style={{ width: `${tasaEf}%` }} />
                    </div>
                  </div>
                )}
              </div>

              {/* Divisor */}
              <div className="hidden md:block w-px self-stretch bg-slate-200" />

              {/* Desglose paso a paso */}
              <div className="flex-1 min-w-0">
                <p className="text-xs tracking-widest uppercase text-slate-400 mb-3">Desglose del cálculo</p>
                <div className="flex flex-col gap-1.5">
                  <div className="flex items-center justify-between text-sm py-1 border-b border-slate-200/60">
                    <span className="text-slate-500">Total pedidos del período</span>
                    <span className="font-semibold text-slate-800">{totalPedidos}</span>
                  </div>
                  <div className="flex items-center justify-between text-sm py-1 border-b border-slate-200/60">
                    <span className="text-slate-400 flex items-center gap-1.5">
                      <span className="w-2 h-2 rounded-full bg-amber-400 inline-block" />
                      Excluidos · en despacho (aún en tránsito)
                    </span>
                    <span className="text-slate-400">−{enProceso}</span>
                  </div>
                  <div className="flex items-center justify-between text-sm py-1 border-b border-slate-200/60">
                    <span className="text-slate-400 flex items-center gap-1.5">
                      <span className="w-2 h-2 rounded-full bg-orange-400 inline-block" />
                      Excluidos · novedades (pendientes de resolución)
                    </span>
                    <span className="text-slate-400">−{novedades}</span>
                  </div>
                  <div className="flex items-center justify-between text-sm py-1 border-b border-slate-200/60">
                    <span className="text-slate-400 flex items-center gap-1.5">
                      <span className="w-2 h-2 rounded-full bg-slate-400 inline-block" />
                      Excluidos · cancelados + guía generada
                    </span>
                    <span className="text-slate-400">−{cancelados + guiaGen}</span>
                  </div>
                  <div className="flex items-center justify-between text-sm py-2 bg-white/50 rounded-lg px-2 mt-1 font-medium">
                    <span className="text-slate-700">= Universo de ciclo cerrado</span>
                    <span className="text-slate-900 font-bold">{cicloCerrado} pedidos</span>
                  </div>
                  <div className="flex items-center justify-between text-sm py-1">
                    <span className="text-emerald-600 flex items-center gap-1.5">
                      <span className="w-2 h-2 rounded-full bg-emerald-500 inline-block" />
                      Entregados y cobrados ✓
                    </span>
                    <span className="font-bold text-emerald-600">{entregados}</span>
                  </div>
                  <div className="flex items-center justify-between text-sm py-1">
                    <span className="text-red-500 flex items-center gap-1.5">
                      <span className="w-2 h-2 rounded-full bg-red-500 inline-block" />
                      Devoluciones (costo hundido) ✗
                    </span>
                    <span className="font-bold text-red-500">{devoluciones}</span>
                  </div>
                  <div className={`flex items-center justify-between text-sm py-2 rounded-lg px-2 mt-1 ${colorBg} border ${colorBorder}`}>
                    <span className="font-bold text-slate-700">
                      Efectividad = {entregados} ÷ {cicloCerrado}
                    </span>
                    <span className={`font-extrabold text-lg ${colorNum}`}>
                      {tasaEf !== null ? `${tasaEf.toFixed(2)}%` : "—"}
                    </span>
                  </div>
                </div>
              </div>

              {/* Divisor */}
              <div className="hidden md:block w-px self-stretch bg-slate-200" />

              {/* Proyección de los en tránsito */}
              {enProceso > 0 && tasaEf !== null && (
                <div className="shrink-0 min-w-[180px]">
                  <p className="text-xs tracking-widests uppercase text-slate-400 mb-3">Proyección de los {enProceso} en tránsito</p>
                  <div className="flex flex-col gap-2">
                    <div className="text-center bg-white/70 rounded-xl p-3 border border-slate-200">
                      <p className="text-2xl font-extrabold text-emerald-500">
                        ~{Math.round(enProceso * (tasaEf / 100))}
                      </p>
                      <p className="text-xs text-slate-500 mt-0.5">entregas probables</p>
                      <p className="text-[10px] text-slate-400">si mantiene {tasaEf.toFixed(0)}%</p>
                    </div>
                    <div className="text-center bg-white/70 rounded-xl p-3 border border-slate-200">
                      <p className="text-2xl font-extrabold text-red-400">
                        ~{Math.round(enProceso * (1 - tasaEf / 100))}
                      </p>
                      <p className="text-xs text-slate-500 mt-0.5">devoluciones probables</p>
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>
        );
      })()}

      {/* Resumen general */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Resumen general</p>
      <div className="grid grid-cols-3 gap-3">
        {[
          { label: "Total órdenes Dropi",  value: ordenesFiltradas.length.toString() },
          { label: "Total facturado",       value: formatMXN(totalFacturado) },
          { label: "Ganancia neta",         value: formatMXN(totalGanancia) },
          { label: "Ticket promedio",       value: ordenesFiltradas.length ? formatMXN(totalFacturado / ordenesFiltradas.length) : "$0" },
          { label: "Tasa de devolución",    value: (() => { const dev = conteosPorGrupo["Devolución"]; const ent = conteosPorGrupo["Entregado"]; return dev + ent > 0 ? `${Math.round((dev / (dev + ent)) * 100)}%` : "0%"; })() },
        ].map((m) => (
          <div key={m.label} className={`${cardClass} p-4`}>
            <p className="text-xs tracking-widest uppercase text-slate-400 mb-1">{m.label}</p>
            <p className="text-xl font-extrabold text-slate-900">{m.value}</p>
          </div>
        ))}

        {/* Campo: Órdenes reales (Shopify/Ads) */}
        <div className="bg-white border-2 border-[#FF5911]/35 rounded-2xl shadow-[0_4px_20px_rgba(255,89,17,0.12)] p-4 col-span-1">
          <div className="flex items-center justify-between mb-2">
            <p className="text-xs tracking-widest uppercase text-slate-500">Órdenes reales (Shopify/Ads)</p>
            <span className="text-[10px] font-semibold uppercase tracking-wider bg-[#FF5911]/10 text-[#FF5911] px-2 py-0.5 rounded-full">✏ Manual</span>
          </div>
          <input
            type="number"
            min="0"
            placeholder={ordenesFiltradas.length.toString()}
            value={ordenesReales}
            onChange={(e) => setOrdenesReales(e.target.value)}
            className="w-full text-2xl font-extrabold text-slate-900 bg-transparent outline-none placeholder:text-slate-300 border-b-2 border-[#FF5911]/30 focus:border-[#FF5911] pb-1 transition-colors [appearance:textfield] [&::-webkit-outer-spin-button]:appearance-none [&::-webkit-inner-spin-button]:appearance-none"
          />
          <p className="text-xs text-slate-400 mt-2">Total pedidos creados en Shopify/Ads (incluye los cancelados antes de Dropi)</p>
        </div>

        {/* Tasa de cancelación real */}
        {ordenesRealesNum > 0 && (
          <div className={`${cardClass} p-4 col-span-2`}>
            <p className="text-xs tracking-widest uppercase text-slate-400 mb-2">Tasa de cancelación real (antes de Dropi)</p>
            <div className="flex items-end gap-6">
              <div>
                <p className="text-2xl font-extrabold text-red-500">{tasaCancelacionReal}%</p>
                <p className="text-xs text-slate-400 mt-0.5">{canceladasAntesDropi} órdenes canceladas antes de entrar a Dropi</p>
              </div>
              <div className="border-l border-slate-100 pl-6">
                <p className="text-2xl font-extrabold text-slate-700">
                  {ordenesFiltradas.length > 0 ? Math.round((conteosPorGrupo["Cancelado"] / ordenesFiltradas.length) * 100) : 0}%
                </p>
                <p className="text-xs text-slate-400 mt-0.5">Cancelación interna Dropi ({conteosPorGrupo["Cancelado"]} órdenes)</p>
              </div>
              <div className="border-l border-slate-100 pl-6">
                <p className="text-2xl font-extrabold text-slate-900">{ordenesRealesNum.toLocaleString()}</p>
                <p className="text-xs text-slate-400 mt-0.5">vs {ordenesFiltradas.length.toLocaleString()} en Dropi</p>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Estados generales */}
      <div className="flex flex-col gap-2">
        <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Estados generales</p>
        <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3">
          {GRUPOS_ORDEN.map((grupo) => {
            const cfg = GRUPO_CONFIG[grupo];
            const Icon = cfg.icon;
            const count = conteosPorGrupo[grupo];
            const pct = ordenesFiltradas.length ? Math.round((count / ordenesFiltradas.length) * 100) : 0;
            return (
              <button key={grupo} onClick={() => cambiarFiltro(filtro === grupo ? "Todas" : grupo)}
                className={`rounded-2xl border p-4 flex flex-col gap-2 text-left transition-all shadow-[0_4px_16px_rgba(91,140,170,0.10)] ${filtro === grupo ? `${cfg.bg} ${cfg.border}` : "bg-white border-slate-200 hover:border-slate-300"}`}>
                <Icon size={22} weight="light" className={filtro === grupo ? cfg.color : "text-slate-400"} />
                <div>
                  <p className="text-2xl font-extrabold text-slate-900 leading-none">{count}</p>
                  <p className={`text-xs mt-1 leading-snug ${filtro === grupo ? cfg.color : "text-slate-500"}`}>{grupo}</p>
                  <p className="text-xs text-slate-400 mt-0.5">{pct}%</p>
                </div>
              </button>
            );
          })}
        </div>
      </div>

      {/* Distribución */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Distribución</p>
      <div className={`${cardClass} p-6 flex gap-8 items-center`}>
        {(() => {
          const r = 70; const cx = 100; const cy = 100;
          const circum = 2 * Math.PI * r;
          const BAR_COLOR: Record<GrupoEstado, string> = { "Guía generada": "#3b82f6", Despachado: "#f59e0b", Novedad: "#f97316", Devolución: "#ef4444", Cancelado: "rgba(148,163,184,0.6)", Entregado: "#10b981" };
          let offset = 0;
          const totalSinCancelado = ordenesFiltradas.filter((o) => o.estadoGrupo !== "Cancelado").length;
          const pctEntregado = totalSinCancelado ? Math.round((conteosPorGrupo["Entregado"] / totalSinCancelado) * 100) : 0;
          return (
            <div className="relative shrink-0" style={{ width: 200, height: 200 }}>
              <svg width="200" height="200" viewBox="0 0 200 200">
                <circle cx={cx} cy={cy} r={r} fill="none" stroke="rgb(226,232,240)" strokeWidth={18} />
                {GRUPOS_ORDEN.filter((g) => g !== "Cancelado").map((grupo) => {
                  const count = conteosPorGrupo[grupo];
                  if (!count) return null;
                  const pct  = count / totalSinCancelado;
                  const dash = pct * circum;
                  const gap  = circum - dash;
                  const seg  = <circle key={grupo} cx={cx} cy={cy} r={r} fill="none" stroke={BAR_COLOR[grupo]} strokeWidth={18} strokeDasharray={`${dash} ${gap}`} strokeDashoffset={circum * 0.25 - offset} strokeLinecap="butt" />;
                  offset += dash;
                  return seg;
                })}
              </svg>
              <div className="absolute inset-0 flex flex-col items-center justify-center">
                <span className="text-3xl font-extrabold text-slate-900">{pctEntregado}%</span>
                <span className="text-xs text-slate-400 mt-0.5">entregado</span>
              </div>
            </div>
          );
        })()}
        <div className="flex flex-col gap-3 flex-1">
          <p className="text-xs tracking-widest uppercase text-slate-400 mb-1">Por estado</p>
          {GRUPOS_ORDEN.filter((g) => g !== "Cancelado").map((grupo) => {
            const cfg = GRUPO_CONFIG[grupo];
            const count = conteosPorGrupo[grupo];
            const totalSinCancelado = ordenesFiltradas.filter((o) => o.estadoGrupo !== "Cancelado").length;
            const pct = totalSinCancelado ? (count / totalSinCancelado) * 100 : 0;
            const BAR_COLOR_TW: Record<GrupoEstado, string> = { "Guía generada": "bg-blue-500", Despachado: "bg-amber-500", Novedad: "bg-orange-500", Devolución: "bg-red-500", Cancelado: "bg-slate-300", Entregado: "bg-emerald-500" };
            return (
              <div key={grupo} className="flex items-center gap-3">
                <span className={`text-sm w-32 shrink-0 ${cfg.color}`}>{grupo}</span>
                <div className="flex-1 h-2 bg-slate-100 rounded-full overflow-hidden">
                  <div className={`h-full rounded-full ${BAR_COLOR_TW[grupo]}`} style={{ width: `${pct}%` }} />
                </div>
                <span className="text-sm text-slate-500 w-10 text-right">{Math.round(pct)}%</span>
                <span className="text-sm text-slate-400 w-10 text-right">{count}</span>
              </div>
            );
          })}
        </div>
      </div>

      {/* Análisis por categoría */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Análisis por categoría</p>
      <div className="grid grid-cols-3 gap-4">
        {([
          { titulo: "Por paquetería", key: "transportadora" as keyof Orden },
          { titulo: "Por estado",     key: "estado"          as keyof Orden },
          { titulo: "Por producto",   key: "producto"        as keyof Orden },
        ] as { titulo: string; key: keyof Orden }[]).map(({ titulo, key }) => {
          const conteo: Record<string, number> = {};
          for (const o of ordenesFiltradas) { const val = (o[key] as string) || "Sin dato"; conteo[val] = (conteo[val] ?? 0) + 1; }
          const items = Object.entries(conteo).sort((a, b) => b[1] - a[1]).slice(0, 8);
          const total = ordenesFiltradas.length;
          return (
            <div key={titulo} className={`${cardClass} p-5 flex flex-col gap-3`}>
              <p className="text-xs tracking-widest uppercase text-slate-400">{titulo}</p>
              <div className="flex flex-col gap-2.5">
                {items.map(([nombre, count]) => {
                  const pct = total ? (count / total) * 100 : 0;
                  return (
                    <div key={nombre} className="flex items-center gap-3">
                      <span className="text-sm text-slate-600 truncate flex-1 min-w-0">{nombre}</span>
                      <div className="w-28 shrink-0 h-1.5 bg-slate-100 rounded-full overflow-hidden">
                        <div className="h-full rounded-full bg-[#FF5911]/70" style={{ width: `${pct}%` }} />
                      </div>
                      <span className="text-sm text-slate-500 w-9 text-right shrink-0">{Math.round(pct)}%</span>
                      <span className="text-sm text-slate-400 w-8 text-right shrink-0">{count}</span>
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })}
      </div>

      {/* Eficiencia operativa por paquetería */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Eficiencia operativa</p>
      {(() => {
        const trans: Record<string, { total: number; entregadas: number; devoluciones: number }> = {};
        for (const o of ordenesFiltradas) {
          const t = o.transportadora || "Sin dato";
          if (!trans[t]) trans[t] = { total: 0, entregadas: 0, devoluciones: 0 };
          trans[t].total++;
          if (o.estadoGrupo === "Entregado") trans[t].entregadas++;
          if (o.estadoGrupo === "Devolución") trans[t].devoluciones++;
        }
        const items = Object.entries(trans).sort((a, b) => b[1].total - a[1].total);
        return (
          <div className={`${cardClass} overflow-hidden`}>
            <table className="w-full text-sm">
              <thead className="bg-slate-50">
                <tr>
                  {["Paquetería", "Total", "Entregadas", "Tasa entrega", "Devoluciones", "Tasa devolución"].map((h) => (
                    <th key={h} className="text-left text-xs tracking-widest uppercase text-slate-400 px-5 py-3 font-medium whitespace-nowrap">{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {items.map(([nombre, d]) => {
                  const tasaEnt = d.total ? (d.entregadas / d.total) * 100 : 0;
                  const tasaDev = d.total ? (d.devoluciones / d.total) * 100 : 0;
                  return (
                    <tr key={nombre} className="border-t border-slate-100 hover:bg-slate-50 transition-colors">
                      <td className="px-5 py-3 text-slate-700 font-medium">{nombre}</td>
                      <td className="px-5 py-3 text-slate-500">{d.total}</td>
                      <td className="px-5 py-3 text-emerald-500">{d.entregadas}</td>
                      <td className="px-5 py-3"><div className="flex items-center gap-2"><div className="w-24 h-1.5 bg-slate-100 rounded-full overflow-hidden"><div className="h-full rounded-full bg-emerald-500" style={{ width: `${tasaEnt}%` }} /></div><span className="text-sm text-emerald-500 font-semibold">{Math.round(tasaEnt)}%</span></div></td>
                      <td className="px-5 py-3 text-red-500">{d.devoluciones}</td>
                      <td className="px-5 py-3"><div className="flex items-center gap-2"><div className="w-24 h-1.5 bg-slate-100 rounded-full overflow-hidden"><div className="h-full rounded-full bg-red-500" style={{ width: `${tasaDev}%` }} /></div><span className="text-sm text-red-500 font-semibold">{Math.round(tasaDev)}%</span></div></td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        );
      })()}

      {/* Novedades + Gráfica por fecha */}
      <div className="grid grid-cols-2 gap-4 items-stretch" style={{ gridAutoRows: "400px" }}>
        {(() => {
          const novedades: Record<string, number> = {};
          for (const o of ordenesFiltradas) { const n = o.novedad?.trim(); if (n) novedades[n] = (novedades[n] ?? 0) + 1; }
          const items = Object.entries(novedades).sort((a, b) => b[1] - a[1]);
          const totalNov = items.reduce((s, [, c]) => s + c, 0);
          return (
            <div className={`${cardClass} p-5 flex flex-col gap-3 h-full`}>
              <p className="text-xs tracking-widest uppercase text-slate-400">Incidencias <span className="text-slate-500 normal-case tracking-normal">({totalNov})</span></p>
              {items.length === 0 ? <p className="text-sm text-slate-400">Sin incidencias registradas</p> : (
                <div className="flex flex-col gap-2 overflow-y-auto flex-1 pr-1">
                  {items.map(([nombre, count]) => {
                    const pct = totalNov ? (count / totalNov) * 100 : 0;
                    return (
                      <div key={nombre} className="flex items-center gap-3">
                        <span className="text-sm text-orange-500 truncate flex-1 min-w-0">{nombre}</span>
                        <div className="w-28 shrink-0 h-1.5 bg-slate-100 rounded-full overflow-hidden"><div className="h-full rounded-full bg-orange-500/60" style={{ width: `${pct}%` }} /></div>
                        <span className="text-sm text-slate-500 w-9 text-right shrink-0">{Math.round(pct)}%</span>
                        <span className="text-sm text-slate-400 w-8 text-right shrink-0">{count}</span>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          );
        })()}

        {(() => {
          const porFecha: Record<string, number> = {};
          for (const o of ordenesFiltradas) { if (o.fecha) porFecha[o.fecha] = (porFecha[o.fecha] ?? 0) + 1; }
          const diasConDatos = Object.entries(porFecha).sort((a, b) => a[0].localeCompare(b[0]));
          if (diasConDatos.length < 2) return null;
          const primerISO = dmdyToISO(diasConDatos[0][0]);
          const ultimoISO = dmdyToISO(diasConDatos[diasConDatos.length - 1][0]);
          const dias: [string, number][] = [];
          const cur = new Date(primerISO); const fin = new Date(ultimoISO);
          while (cur <= fin) {
            const dd = String(cur.getDate()).padStart(2, "0"); const mm = String(cur.getMonth() + 1).padStart(2, "0"); const yyyy = cur.getFullYear();
            const dmdy = `${dd}-${mm}-${yyyy}`; dias.push([dmdy, porFecha[dmdy] ?? 0]); cur.setDate(cur.getDate() + 1);
          }
          const maxVal  = Math.max(...dias.map(([, c]) => c));
          const totalOrd = dias.reduce((s, [, c]) => s + c, 0);
          const promedio = Math.round(totalOrd / dias.length);
          const data     = dias.map(([fecha, count]) => ({ fecha: fecha.slice(0, 5), count }));
          return (
            <div className={`${cardClass} p-5 flex flex-col gap-4 h-full`}>
              <div className="flex items-center justify-between">
                <p className="text-xs tracking-widest uppercase text-slate-400">Órdenes por fecha</p>
                <div className="flex gap-5 text-xs text-slate-400">
                  <span>Total <span className="text-slate-900 font-semibold">{totalOrd}</span></span>
                  <span>Promedio/día <span className="text-slate-900 font-semibold">{promedio}</span></span>
                  <span>Pico <span className="text-[#FF5911] font-semibold">{maxVal}</span></span>
                </div>
              </div>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={data} barCategoryGap="20%" margin={{ top: 8, right: 4, left: -10, bottom: 0 }}>
                  <CartesianGrid vertical={false} stroke="rgb(226,232,240)" />
                  <XAxis dataKey="fecha" tick={{ fill: "rgb(100,116,139)", fontSize: 11 }} axisLine={false} tickLine={false} interval={dias.length > 20 ? Math.floor(dias.length / 10) : 0} />
                  <YAxis tick={{ fill: "rgb(100,116,139)", fontSize: 11 }} axisLine={false} tickLine={false} />
                  <Tooltip cursor={{ fill: "rgba(226,232,240,0.5)" }} contentStyle={{ background: "#fff", border: "1px solid rgb(226,232,240)", borderRadius: 12, fontSize: 13 }} labelStyle={{ color: "rgb(100,116,139)" }} itemStyle={{ color: "#FF5911" }} formatter={(v: unknown) => [typeof v === "number" ? v.toLocaleString() : String(v ?? ""), "Órdenes"]} />
                  <ReferenceLine y={promedio} stroke="#FF5911" strokeDasharray="4 3" strokeOpacity={0.4} />
                  <Bar dataKey="count" radius={[4, 4, 0, 0]} maxBarSize={32}>
                    {data.map((entry) => <Cell key={entry.fecha} fill="#FF5911" opacity={entry.count === maxVal ? 1 : 0.45} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          );
        })()}
      </div>

      {/* Despacho por estado */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Despacho por estado</p>
      {(() => {
        const { filas, dataMapa, montosMapa } = agregacionEstado;
        const pct = (a: number, b: number) => (b > 0 ? Math.round((a / b) * 100) : 0);
        const toggle = (k: string) => setEstadoSeleccionado((p) => (p === k ? null : k));
        const filaSel = estadoSeleccionado ? filas.find((f) => f.keyNorm === estadoSeleccionado) : null;
        return (
          <div className="flex flex-col gap-4">
            <div className="grid grid-cols-1 lg:grid-cols-[1fr_1.3fr] gap-4">
              <div className={`${cardClass} p-5 relative flex flex-col`}>
                <MapaMexico data={dataMapa} montos={montosMapa} seleccionado={estadoSeleccionado} onSelect={toggle} />
                <p className="text-[10px] text-slate-400 text-center mt-2">Toca un estado para ver sus municipios</p>
              </div>
              <div className={`${cardClass} overflow-hidden`}>
                <div className="overflow-y-auto" style={{ maxHeight: 440 }}>
                  <table className="w-full text-sm">
                    <thead className="bg-slate-50 sticky top-0">
                      <tr>
                        <th className="text-left text-xs tracking-widest uppercase text-slate-400 px-4 py-3 font-medium whitespace-nowrap">
                          Estado
                          <span className="block text-[10px] text-slate-400 normal-case tracking-normal mt-0.5">{filas.length} estados</span>
                        </th>
                        {["Recibidos", "Despachados", "Sin recaudo", "Entregados"].map((h) => (
                          <th key={h} className="text-right text-xs tracking-widest uppercase text-slate-400 px-4 py-3 font-medium whitespace-nowrap">{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {filas.map((f) => {
                        const activo = estadoSeleccionado === f.keyNorm;
                        return (
                          <tr key={f.keyNorm} onClick={() => toggle(f.keyNorm)} className={`border-t border-slate-100 cursor-pointer transition-colors ${activo ? "bg-[#FF5911]/5" : "hover:bg-slate-50"}`}>
                            <td className={`px-4 py-3 whitespace-nowrap ${activo ? "text-slate-900 font-medium border-l-2 border-[#FF5911]" : "text-slate-600"}`}>{f.nombre}</td>
                            <td className="px-4 py-3 text-right"><div className="text-sm text-slate-800">{f.recibidos}</div><div className="text-xs text-slate-400">{formatMXN(f.recibidosMonto)}</div></td>
                            <td className="px-4 py-3 text-right"><div className="text-sm text-blue-500">{f.despachados}<span className="text-slate-400 ml-1">({pct(f.despachados, f.recibidos)}%)</span></div><div className="text-xs text-slate-400">{formatMXN(f.despachadosMonto)}</div></td>
                            <td className="px-4 py-3 text-right"><div className="text-sm text-slate-500">{f.sinRecaudo}<span className="text-slate-400 ml-1">({pct(f.sinRecaudo, f.recibidos)}%)</span></div><div className="text-xs text-slate-400">{formatMXN(f.sinRecaudoMonto)}</div></td>
                            <td className="px-4 py-3 text-right"><div className="text-sm text-emerald-500">{f.entregados}<span className="text-emerald-400 ml-1">({pct(f.entregados, f.recibidos)}%)</span></div><div className="text-xs text-slate-400">{formatMXN(f.entregadosMonto)}</div></td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>

            {filaSel && (
              <div className="bg-white border border-[#FF5911]/30 rounded-2xl overflow-hidden shadow-[0_4px_16px_rgba(91,140,170,0.10)]">
                <div className="flex items-center justify-between px-5 py-4 border-b border-slate-100">
                  <div>
                    <p className="text-[10px] tracking-widest uppercase text-[#FF5911]">Despacho por municipio</p>
                    <p className="text-lg font-extrabold text-slate-900">{filaSel.nombre}</p>
                  </div>
                  <button onClick={() => setEstadoSeleccionado(null)} className="text-slate-400 hover:text-slate-700 transition text-sm">Cerrar ✕</button>
                </div>
                <div className="grid grid-cols-2 md:grid-cols-4 gap-px bg-slate-100">
                  {[
                    { label: "Recibidos",   valor: `${filaSel.recibidos}`,                                                    monto: filaSel.recibidosMonto,   color: "text-slate-900" },
                    { label: "Despachados", valor: `${filaSel.despachados} (${pct(filaSel.despachados, filaSel.recibidos)}%)`, monto: filaSel.despachadosMonto, color: "text-blue-500" },
                    { label: "Sin recaudo", valor: `${filaSel.sinRecaudo} (${pct(filaSel.sinRecaudo, filaSel.recibidos)}%)`,   monto: filaSel.sinRecaudoMonto,  color: "text-slate-500" },
                    { label: "Entregados",  valor: `${filaSel.entregados} (${pct(filaSel.entregados, filaSel.recibidos)}%)`,   monto: filaSel.entregadosMonto,  color: "text-emerald-500" },
                  ].map((m) => (
                    <div key={m.label} className="bg-white px-5 py-4">
                      <p className="text-[10px] tracking-widest uppercase text-slate-400 mb-1">{m.label}</p>
                      <p className={`text-lg font-extrabold ${m.color}`}>{m.valor}</p>
                      <p className="text-xs text-slate-400">{formatMXN(m.monto)}</p>
                    </div>
                  ))}
                </div>
                <div className="overflow-y-auto" style={{ maxHeight: 360 }}>
                  <table className="w-full text-sm">
                    <thead className="bg-slate-50 sticky top-0">
                      <tr>
                        <th className="text-left text-xs tracking-widest uppercase text-slate-400 px-4 py-3 font-medium whitespace-nowrap">
                          Municipio / Ciudad
                          <span className="block text-[10px] text-slate-400 normal-case tracking-normal mt-0.5">{agregacionMunicipio.length} municipio{agregacionMunicipio.length !== 1 ? "s" : ""}</span>
                        </th>
                        {["Recibidos", "Despachados", "Sin recaudo", "Entregados"].map((h) => (
                          <th key={h} className="text-right text-xs tracking-widest uppercase text-slate-400 px-4 py-3 font-medium whitespace-nowrap">{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {agregacionMunicipio.map((c) => (
                        <tr key={c.keyNorm} className="border-t border-slate-100">
                          <td className="px-4 py-3 text-slate-600 whitespace-nowrap">{c.nombre}</td>
                          <td className="px-4 py-3 text-right"><div className="text-sm text-slate-800">{c.recibidos}</div><div className="text-xs text-slate-400">{formatMXN(c.recibidosMonto)}</div></td>
                          <td className="px-4 py-3 text-right"><div className="text-sm text-blue-500">{c.despachados}<span className="text-slate-400 ml-1">({pct(c.despachados, c.recibidos)}%)</span></div><div className="text-xs text-slate-400">{formatMXN(c.despachadosMonto)}</div></td>
                          <td className="px-4 py-3 text-right"><div className="text-sm text-slate-500">{c.sinRecaudo}<span className="text-slate-400 ml-1">({pct(c.sinRecaudo, c.recibidos)}%)</span></div><div className="text-xs text-slate-400">{formatMXN(c.sinRecaudoMonto)}</div></td>
                          <td className="px-4 py-3 text-right"><div className="text-sm text-emerald-500">{c.entregados}<span className="text-emerald-400 ml-1">({pct(c.entregados, c.recibidos)}%)</span></div><div className="text-xs text-slate-400">{formatMXN(c.entregadosMonto)}</div></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        );
      })()}

      {/* Estado general — KPI cards */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Estado general</p>
      {ordenesFiltradas.length === 0 ? (
        <div className={`${cardClass} p-8 text-center`}><p className="text-sm text-slate-400">No hay órdenes en el rango seleccionado.</p></div>
      ) : (() => {
        const { total, despachados, entregados, devs, novs, transito, reparto, reclama, sinMov, totalDespachado, totalEntregado, totalDev, totalNov, totalTransito, totalReparto, totalReclama, totalSinMov } = agregacionEstadoGeneral;
        const pct = (n: number) => Math.round((n / total) * 100);

        // Grupo 1 — métricas principales del ciclo
        const kpisMain = [
          {
            label: "Despachados",
            subtitle: "Órdenes enviadas a paquetería · incluye las entregadas",
            icon: Truck, valor: `+${formatMXN(totalDespachado)}`, valorColor: "text-amber-500",
            porcentaje: pct(despachados.length), texto: `${despachados.length} de ${ordenesFiltradas.length}`, barra: "bg-amber-500",
          },
          {
            label: "Entregados",
            subtitle: "Confirmados como entregados al cliente final",
            icon: CheckCircle, valor: `+${formatMXN(totalEntregado)}`, valorColor: "text-emerald-500",
            porcentaje: pct(entregados.length), texto: `${entregados.length} a destino final`, barra: "bg-emerald-500",
          },
          {
            label: "Devoluciones",
            subtitle: "Devueltas al vendedor (afectan tu ganancia)",
            icon: ArrowCounterClockwise, valor: `-${formatMXN(totalDev)}`, valorColor: "text-red-500",
            porcentaje: pct(devs.length), texto: `${devs.length} devueltas`, barra: "bg-red-500",
          },
          {
            label: "Con novedad",
            subtitle: "Incidencias que requieren atención",
            icon: Warning, valor: `-${formatMXN(totalNov)}`, valorColor: "text-orange-500",
            porcentaje: pct(novs.length), texto: `${novs.length} con problema`, barra: "bg-orange-500",
          },
        ];

        // Grupo 2 — sub-estados de Despachado (dependen del nombre exacto en Dropi)
        const kpisSub = [
          {
            label: "En tránsito",
            subtitle: "Viajando entre bodegas de la paquetería",
            icon: Truck, valor: formatMXN(totalTransito), valorColor: "text-amber-500",
            porcentaje: pct(transito.length), texto: `${transito.length} en camino`, barra: "bg-amber-400",
          },
          {
            label: "En reparto",
            subtitle: "Última milla · mensajero camino al cliente",
            icon: Package, valor: formatMXN(totalReparto), valorColor: "text-amber-500",
            porcentaje: pct(reparto.length), texto: `${reparto.length} con mensajero`, barra: "bg-amber-400",
          },
          {
            label: "Ocurre en oficina",
            subtitle: "El cliente debe recoger en sucursal",
            icon: FileText, valor: formatMXN(totalReclama), valorColor: "text-amber-500",
            porcentaje: pct(reclama.length), texto: `${reclama.length} esperando`, barra: "bg-amber-400",
          },
          {
            label: "Sin movimiento",
            subtitle: "Guía sin actualización reciente en el sistema",
            icon: MinusCircle, valor: `-${formatMXN(totalSinMov)}`, valorColor: "text-slate-500",
            porcentaje: pct(sinMov.length), texto: `${sinMov.length} sin avance`, barra: "bg-slate-400",
          },
        ];

        return (
          <div className="flex flex-col gap-3">
            {/* Fila principal */}
            <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
              {kpisMain.map((t) => {
                const Icon = t.icon;
                return (
                  <div key={t.label} className={`${cardClass} p-5`}>
                    <div className="flex items-center gap-2 mb-1">
                      <Icon size={14} className="text-slate-400" />
                      <p className="text-xs tracking-widest uppercase text-slate-400">{t.label}</p>
                    </div>
                    <p className="text-[10px] text-slate-400 mb-2">{t.subtitle}</p>
                    <p className={`text-2xl font-extrabold ${t.valorColor} mb-1`}>{t.valor}</p>
                    <p className="text-sm text-slate-500 mb-3">
                      <span className="text-slate-700 font-semibold">{t.porcentaje}%</span> · {t.texto}
                    </p>
                    <div className="h-1.5 bg-slate-100 rounded-full overflow-hidden">
                      <div className={`h-full rounded-full ${t.barra}`} style={{ width: `${Math.min(100, t.porcentaje)}%` }} />
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Separador — sub-estados */}
            <div className="flex items-center gap-3 mt-1">
              <div className="h-px flex-1 bg-slate-100" />
              <p className="text-[10px] tracking-widest uppercase text-slate-400 px-2 bg-white">
                Desglose de Despachados por sub-estado
              </p>
              <div className="h-px flex-1 bg-slate-100" />
            </div>

            {/* Sub-estados: bordes discontinuos para diferenciarlos visualmente */}
            <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
              {kpisSub.map((t) => {
                const Icon = t.icon;
                return (
                  <div key={t.label} className="bg-white border border-dashed border-slate-300 rounded-2xl p-5 shadow-[0_2px_8px_rgba(91,140,170,0.06)]">
                    <div className="flex items-center gap-2 mb-1">
                      <Icon size={14} className="text-slate-300" />
                      <p className="text-xs tracking-widest uppercase text-slate-400">{t.label}</p>
                    </div>
                    <p className="text-[10px] text-slate-400 mb-2">{t.subtitle}</p>
                    <p className={`text-2xl font-extrabold ${t.valorColor} mb-1`}>{t.valor}</p>
                    <p className="text-sm text-slate-500 mb-3">
                      <span className="text-slate-700 font-semibold">{t.porcentaje}%</span> · {t.texto}
                    </p>
                    <div className="h-1 bg-slate-100 rounded-full overflow-hidden">
                      <div className={`h-full rounded-full ${t.barra}`} style={{ width: `${Math.min(100, t.porcentaje)}%` }} />
                    </div>
                  </div>
                );
              })}
            </div>
            <p className="text-[11px] text-slate-400 bg-slate-50 rounded-xl px-4 py-2.5">
              ⓘ Los sub-estados (cuadros con borde punteado) se extraen del campo "Estado Dropi" de tu reporte.
              Si el nombre del estado no coincide exactamente con los de Dropi, aparecerá en 0.
              La suma de los 4 sub-estados puede ser menor al total "Despachados" del grupo principal.
            </p>
          </div>
        );
      })()}

      {/* Ventas y logística por producto */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Ventas y logística por producto</p>
      {(() => {
        const q = busquedaProducto.trim().toLowerCase();
        const lista = q ? agregacionProductos.filter((p) => p.nombre.toLowerCase().includes(q)) : agregacionProductos.slice(0, 15);
        return (
          <div className={`${cardClass} p-6 flex flex-col gap-4`}>
            <div className="flex items-center justify-between gap-4 flex-wrap">
              <div className="flex flex-col gap-2">
                <p className="text-xs text-slate-500 font-medium">Ciclo completo por producto · Tasas de devolución y cancelación</p>
                {/* Leyenda de colores de la barra */}
                <div className="flex items-center gap-4 flex-wrap">
                  <span className="text-[10px] text-slate-400 uppercase tracking-widest">Leyenda:</span>
                  {[
                    { color: "bg-emerald-500/80", label: "Entregados" },
                    { color: "bg-blue-500/80",    label: "En despacho (tránsito)" },
                    { color: "bg-blue-400/70",    label: "En reparto (última milla)" },
                    { color: "bg-amber-500/80",   label: "Cancelados" },
                    { color: "bg-red-500/80",     label: "Devueltos" },
                  ].map(({ color, label }) => (
                    <div key={label} className="flex items-center gap-1.5">
                      <div className={`w-3 h-3 rounded-sm ${color}`} />
                      <span className="text-[11px] text-slate-500">{label}</span>
                    </div>
                  ))}
                </div>
              </div>
              <input type="text" placeholder="Buscar producto..." value={busquedaProducto} onChange={(e) => setBusquedaProducto(e.target.value)} className="bg-slate-50 border border-slate-200 rounded-xl px-3 py-2 text-xs text-slate-700 placeholder:text-slate-400 outline-none focus:border-[#FF5911]/40 w-64 shrink-0" />
            </div>
            <div className="flex flex-col gap-3">
              {lista.length === 0 && <p className="text-sm text-slate-400 text-center py-6">Sin productos para mostrar</p>}
              {lista.map((p) => {
                const pctDev = p.total > 0 ? Math.round((p.devueltos / p.total) * 100) : 0;
                const segs = [
                  { label: "Entregados", count: p.entregados, monto: p.entregadosMonto, color: "bg-emerald-500/80" },
                  { label: "En despacho", count: p.transito,   monto: p.transitoMonto,   color: "bg-blue-500/80" },
                  { label: "En reparto",  count: p.reparto,    monto: p.repartoMonto,    color: "bg-blue-400/70" },
                  { label: "Cancelados",  count: p.cancelados, monto: p.canceladosMonto, color: "bg-amber-500/80" },
                  { label: "Devueltos",   count: p.devueltos,  monto: p.devueltosMonto,  color: "bg-red-500/80" },
                ].filter((s) => s.count > 0);
                const sumSeg = segs.reduce((s, x) => s + x.count, 0) || 1;
                return (
                  <div key={p.nombre} className="bg-slate-50 border border-slate-100 rounded-xl p-4 flex flex-col gap-3">
                    <div className="flex items-center justify-between gap-4">
                      <p className="text-sm text-slate-800 font-medium truncate">{p.nombre}</p>
                      <div className="flex items-center gap-4 shrink-0">
                        <p className="text-xs text-red-500">Devueltos ({p.devueltos}) {pctDev}% · {formatMXN(p.devueltosMonto)}</p>
                        <p className="text-xs text-emerald-500">{formatMXN(p.totalMonto)} vendidos</p>
                      </div>
                    </div>
                    <div className="flex h-9 rounded-lg overflow-hidden border border-slate-200">
                      {segs.map((s) => {
                        const pct = (s.count / sumSeg) * 100;
                        const mostrar = pct >= 8;
                        return (
                          <div key={s.label} className={`${s.color} flex flex-col items-center justify-center text-white overflow-hidden`} style={{ width: `${pct}%` }}>
                            {mostrar && (<><span className="text-[10px] font-semibold leading-tight whitespace-nowrap">{s.label} {s.count} · {Math.round(pct)}%</span><span className="text-[9px] opacity-90 leading-tight whitespace-nowrap">{formatMXN(s.monto)}</span></>)}
                          </div>
                        );
                      })}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        );
      })()}

      {/* Detalle de órdenes */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold">Detalle de órdenes</p>
      <div className={`${cardClass} overflow-hidden`}>
        <div className="flex items-center gap-1 p-3 border-b border-slate-100 overflow-x-auto">
          {(["Todas", ...GRUPOS_ORDEN] as (GrupoEstado | "Todas")[]).map((g) => {
            const activo = filtro === g;
            return (
              <button key={g} onClick={() => cambiarFiltro(g)} className={`text-sm whitespace-nowrap px-3 py-1.5 rounded-lg transition ${activo ? "bg-[#FF5911] text-white font-semibold" : "text-slate-500 hover:text-slate-700"}`}>
                {g}{g !== "Todas" && <span className="ml-1 opacity-60">({conteosPorGrupo[g as GrupoEstado]})</span>}
              </button>
            );
          })}
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-sm">
            <thead className="sticky top-0 bg-slate-50">
              <tr>
                {["ID", "Fecha", "Cliente", "Producto", "Cant.", "Estado general", "Estado Dropi", "Municipio", "Estado", "Paquetería", "Total MXN"].map((h) => (
                  <th key={h} className="text-left text-xs tracking-widest uppercase text-slate-400 px-4 py-3 font-medium whitespace-nowrap">{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {filasVisibles.map((o, i) => {
                const cfg = GRUPO_CONFIG[o.estadoGrupo];
                return (
                  <tr key={o.id + i} className="border-t border-slate-100 hover:bg-slate-50 transition-colors">
                    <td className="px-4 py-3 text-slate-400 font-mono">{o.id}</td>
                    <td className="px-4 py-3 text-slate-500 whitespace-nowrap">{o.fecha}</td>
                    <td className="px-4 py-3 text-slate-600 max-w-[140px] truncate">{o.cliente}</td>
                    <td className="px-4 py-3 text-slate-600 max-w-[160px] truncate">{o.producto}</td>
                    <td className="px-4 py-3 text-slate-500 text-center">{o.cantidad}</td>
                    <td className="px-4 py-3"><span className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-xs font-medium ${cfg.bg} ${cfg.color} border ${cfg.border}`}>{o.estadoGrupo}</span></td>
                    <td className={`px-4 py-3 whitespace-nowrap text-xs ${cfg.color}`}>{o.estadoOriginal}</td>
                    <td className="px-4 py-3 text-slate-500 whitespace-nowrap">{o.ciudad}</td>
                    <td className="px-4 py-3 text-slate-500 whitespace-nowrap">{o.estado}</td>
                    <td className="px-4 py-3 text-slate-500">{o.transportadora}</td>
                    <td className="px-4 py-3 text-slate-600 text-right whitespace-nowrap">{formatMXN(o.total)}</td>
                  </tr>
                );
              })}
              {filasFiltradas.length === 0 && (
                <tr><td colSpan={11} className="px-4 py-8 text-center text-slate-400 text-sm">Sin órdenes en este estado</td></tr>
              )}
            </tbody>
          </table>
        </div>
        <div className="px-4 py-3 border-t border-slate-100 flex items-center justify-between gap-4 flex-wrap">
          <div className="flex items-center gap-3">
            <span className="text-xs text-slate-400">{filasFiltradas.length} orden{filasFiltradas.length !== 1 ? "es" : ""}{filtro !== "Todas" && ` · "${filtro}"`}</span>
            <div className="flex items-center gap-1">
              {[10, 50, 100, 500, 1000].map((n) => (
                <button key={n} onClick={() => cambiarPorPagina(n)} className={`text-xs px-2.5 py-1 rounded-lg transition ${porPagina === n ? "bg-slate-100 text-slate-900" : "text-slate-400 hover:text-slate-600"}`}>{n}</button>
              ))}
            </div>
          </div>
          <div className="flex items-center gap-1">
            <button onClick={() => setPagina(1)} disabled={paginaActual === 1} className="text-xs px-2.5 py-1 rounded-lg text-slate-400 hover:text-slate-600 disabled:opacity-20 disabled:cursor-default transition">«</button>
            <button onClick={() => setPagina((p) => Math.max(1, p - 1))} disabled={paginaActual === 1} className="text-xs px-2.5 py-1 rounded-lg text-slate-400 hover:text-slate-600 disabled:opacity-20 disabled:cursor-default transition">‹</button>
            {Array.from({ length: totalPaginas }, (_, i) => i + 1)
              .filter((p) => p === 1 || p === totalPaginas || Math.abs(p - paginaActual) <= 2)
              .reduce<(number | "…")[]>((acc, p, idx, arr) => { if (idx > 0 && p - (arr[idx - 1] as number) > 1) acc.push("…"); acc.push(p); return acc; }, [])
              .map((p, idx) => p === "…"
                ? <span key={`ellipsis-${idx}`} className="text-xs px-2 text-slate-300">…</span>
                : <button key={p} onClick={() => setPagina(p as number)} className={`text-xs px-2.5 py-1 rounded-lg transition ${paginaActual === p ? "bg-[#FF5911] text-white font-semibold" : "text-slate-400 hover:text-slate-600"}`}>{p}</button>
              )}
            <button onClick={() => setPagina((p) => Math.min(totalPaginas, p + 1))} disabled={paginaActual === totalPaginas} className="text-xs px-2.5 py-1 rounded-lg text-slate-400 hover:text-slate-600 disabled:opacity-20 disabled:cursor-default transition">›</button>
            <button onClick={() => setPagina(totalPaginas)} disabled={paginaActual === totalPaginas} className="text-xs px-2.5 py-1 rounded-lg text-slate-400 hover:text-slate-600 disabled:opacity-20 disabled:cursor-default transition">»</button>
          </div>
        </div>
      </div>

      {/* ── Rentabilidad y Flujo de Caja ────────────────────────────────────── */}
      <p className="text-sm tracking-widest uppercase text-slate-600 font-semibold mt-4">Rentabilidad y flujo de caja</p>
      <p className="text-xs text-slate-400 -mt-4">Análisis del período · ingresa el gasto de publicidad para ver la rentabilidad neta</p>

      {/* Campo de Gasto en Ads */}
      <div className="bg-white border-2 border-[#FF5911]/35 rounded-2xl shadow-[0_4px_20px_rgba(255,89,17,0.12)] p-6">
        <div className="flex items-center justify-between mb-1">
          <div className="flex items-center gap-3">
            <CurrencyDollar size={16} className="text-[#FF5911]" />
            <p className="text-xs tracking-widest uppercase text-slate-500">Gasto en publicidad (Ads) del período</p>
          </div>
          <span className="text-[10px] font-semibold uppercase tracking-wider bg-[#FF5911]/10 text-[#FF5911] px-2 py-0.5 rounded-full">✏ Manual</span>
        </div>
        <div className="flex items-center gap-3 mt-3">
          <span className="text-2xl font-extrabold text-slate-400">$</span>
          <input
            type="text"
            inputMode="numeric"
            placeholder="0"
            value={gastoAds}
            onChange={(e) => setGastoAds(e.target.value)}
            className="text-2xl font-extrabold text-slate-900 bg-transparent outline-none placeholder:text-slate-300 flex-1 border-b-2 border-[#FF5911]/30 focus:border-[#FF5911] pb-1 transition-colors"
          />
          <span className="text-sm text-slate-400">MXN</span>
        </div>
        <p className="text-xs text-slate-400 mt-2">Total invertido en Meta Ads / Google Ads / TikTok Ads · debe corresponder al período analizado</p>
      </div>

      {/* Tarjetas de métricas de flujo de caja */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
        {/* Ganancia neta confirmada */}
        <div className={`${cardClass} p-5`}>
          <div className="flex items-center gap-2 mb-3">
            <CheckCircle size={14} className="text-emerald-500" />
            <p className="text-xs tracking-widest uppercase text-slate-400">Ganancia confirmada</p>
          </div>
          <p className="text-2xl font-extrabold text-emerald-500">{formatMXN(totalGanancia)}</p>
          <p className="text-xs text-slate-400 mt-1">{conteosPorGrupo["Entregado"]} órdenes entregadas y cobradas</p>
          <div className="h-1 bg-slate-100 rounded-full overflow-hidden mt-3">
            <div className="h-full rounded-full bg-emerald-500" style={{ width: totalGanancia > 0 ? "100%" : "0%" }} />
          </div>
        </div>

        {/* Rentabilidad después de Ads */}
        <div className={`${cardClass} p-5`}>
          <div className="flex items-center gap-2 mb-3">
            <ChartLineUp size={14} className={rentabilidadNetaAds >= 0 ? "text-emerald-500" : "text-red-500"} />
            <p className="text-xs tracking-widest uppercase text-slate-400">Rentabilidad neta (después de Ads)</p>
          </div>
          <p className={`text-2xl font-extrabold ${rentabilidadNetaAds >= 0 ? "text-emerald-500" : "text-red-500"}`}>
            {rentabilidadNetaAds >= 0 ? "+" : ""}{formatMXN(rentabilidadNetaAds)}
          </p>
          <p className="text-xs text-slate-400 mt-1">
            {gastoAdsNum > 0
              ? `Ganancia ${formatMXN(totalGanancia)} − Ads ${formatMXN(gastoAdsNum)}`
              : "Ingresa el gasto en ads para ver este dato"}
          </p>
          {gastoAdsNum > 0 && (
            <div className="h-1 bg-slate-100 rounded-full overflow-hidden mt-3">
              <div className={`h-full rounded-full ${rentabilidadNetaAds >= 0 ? "bg-emerald-500" : "bg-red-500"}`}
                style={{ width: `${Math.min(100, Math.abs(rentabilidadNetaAds / Math.max(totalGanancia, 1)) * 100)}%` }} />
            </div>
          )}
        </div>

        {/* Dinero en tránsito — pendiente de cobro */}
        <div className={`${cardClass} p-5`}>
          <div className="flex items-center gap-2 mb-3">
            <Truck size={14} className="text-amber-500" />
            <p className="text-xs tracking-widest uppercase text-slate-400">Dinero por recogerse</p>
          </div>
          <p className="text-2xl font-extrabold text-amber-500">{formatMXN(montoEnTransito)}</p>
          <p className="text-xs text-slate-400 mt-1">
            {ordenesEnTransito.length} órdenes en despacho · ganancia estimada {formatMXN(gananciaEnTransitoEstimada)}
          </p>
          <div className="h-1 bg-slate-100 rounded-full overflow-hidden mt-3">
            <div className="h-full rounded-full bg-amber-500"
              style={{ width: montoEnTransito > 0 ? `${Math.min(100, (montoEnTransito / Math.max(totalFacturado, 1)) * 100)}%` : "0%" }} />
          </div>
        </div>

        {/* Flujo de caja proyectado */}
        <div className={`${cardClass} p-5`}>
          <div className="flex items-center gap-2 mb-3">
            <ChartLineUp size={14} className={flujoCajaProyectado >= 0 ? "text-blue-500" : "text-red-500"} />
            <p className="text-xs tracking-widest uppercase text-slate-400">Flujo proyectado</p>
          </div>
          <p className={`text-2xl font-extrabold ${flujoCajaProyectado >= 0 ? "text-blue-500" : "text-red-500"}`}>
            {flujoCajaProyectado >= 0 ? "+" : ""}{formatMXN(flujoCajaProyectado)}
          </p>
          <p className="text-xs text-slate-400 mt-1">
            Con {tasaEntrega}% de entrega estimada
            {gastoAdsNum > 0 ? ` − Ads ${formatMXN(gastoAdsNum)}` : ""}
          </p>
          <div className="h-1 bg-slate-100 rounded-full overflow-hidden mt-3">
            <div className={`h-full rounded-full ${flujoCajaProyectado >= 0 ? "bg-blue-500" : "bg-red-500"}`}
              style={{ width: `${tasaEntrega}%` }} />
          </div>
        </div>
      </div>

      {/* Slider tasa de entrega estimada */}
      <div className="bg-white border-2 border-[#FF5911]/35 rounded-2xl shadow-[0_4px_20px_rgba(255,89,17,0.12)] p-5">
        <div className="flex items-center justify-between mb-3">
          <div className="flex items-center gap-2">
            <Truck size={14} className="text-[#FF5911]" />
            <p className="text-xs tracking-widest uppercase text-slate-500">Tasa de entrega estimada (órdenes en despacho)</p>
            <span className="text-[10px] font-semibold uppercase tracking-wider bg-[#FF5911]/10 text-[#FF5911] px-2 py-0.5 rounded-full">✏ Ajustable</span>
          </div>
          <div className="flex items-center gap-2">
            <span className={`text-2xl font-extrabold ${tasaEntrega >= 60 ? "text-emerald-500" : tasaEntrega >= 40 ? "text-amber-500" : "text-red-500"}`}>
              {tasaEntrega}%
            </span>
            <button
              onClick={() => setTasaEntrega(60)}
              className="text-xs text-slate-400 hover:text-[#FF5911] transition border border-slate-200 rounded-lg px-2 py-1"
            >
              Reset 60%
            </button>
          </div>
        </div>
        <input
          type="range"
          min={0}
          max={100}
          step={1}
          value={tasaEntrega}
          onChange={(e) => setTasaEntrega(parseInt(e.target.value))}
          className="w-full h-2 rounded-full appearance-none cursor-pointer accent-[#FF5911] bg-slate-100"
        />
        <div className="flex justify-between text-[10px] text-slate-400 mt-1.5">
          <span>0%</span>
          <span className="text-slate-500">40%</span>
          <span className="text-emerald-500 font-medium">60% (base)</span>
          <span className="text-slate-500">80%</span>
          <span>100%</span>
        </div>
        <div className="mt-3 flex gap-6 text-xs text-slate-500 bg-slate-50 rounded-xl px-4 py-3">
          <div>
            <span className="text-slate-400">Órdenes en despacho:</span>
            <span className="font-semibold text-slate-800 ml-1">{ordenesEnTransito.length}</span>
          </div>
          <div>
            <span className="text-slate-400">Entregas esperadas:</span>
            <span className="font-semibold text-amber-500 ml-1">{Math.round(ordenesEnTransito.length * tasaEntrega / 100)}</span>
          </div>
          <div>
            <span className="text-slate-400">Margen promedio (de entregados):</span>
            <span className="font-semibold text-slate-800 ml-1">{Math.round(margenPromedio * 100)}%</span>
          </div>
          <div>
            <span className="text-slate-400">Ganancia estimada:</span>
            <span className="font-semibold text-emerald-500 ml-1">{formatMXN(gananciaEnTransitoEstimada)}</span>
          </div>
        </div>
      </div>

      {/* Resumen flujo de caja */}
      <div className={`${cardClass} p-6`}>
        <p className="text-xs tracking-widest uppercase text-slate-400 mb-4">Resumen del período</p>
        <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
          <div className="flex flex-col gap-3">
            <p className="text-xs text-slate-500 font-medium">Ingresos confirmados</p>
            <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
              <span className="text-slate-500">Total facturado</span>
              <span className="text-slate-800 font-semibold">{formatMXN(totalFacturado)}</span>
            </div>
            <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
              <span className="text-slate-500">Ganancia neta Dropi</span>
              <span className="text-emerald-500 font-semibold">+{formatMXN(totalGanancia)}</span>
            </div>
            {gastoAdsNum > 0 && (
              <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
                <span className="text-slate-500">Gasto en Ads</span>
                <span className="text-red-500 font-semibold">-{formatMXN(gastoAdsNum)}</span>
              </div>
            )}
            <div className="flex items-center justify-between text-sm pt-1">
              <span className="text-slate-700 font-semibold">Balance actual</span>
              <span className={`font-extrabold text-base ${rentabilidadNetaAds >= 0 ? "text-emerald-500" : "text-red-500"}`}>
                {rentabilidadNetaAds >= 0 ? "+" : ""}{formatMXN(rentabilidadNetaAds)}
              </span>
            </div>
          </div>

          <div className="flex flex-col gap-3">
            <p className="text-xs text-slate-500 font-medium">Dinero en tránsito</p>
            <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
              <span className="text-slate-500">Órdenes despachadas</span>
              <span className="text-slate-800 font-semibold">{ordenesEnTransito.length}</span>
            </div>
            <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
              <span className="text-slate-500">Valor total COD en despacho</span>
              <span className="text-amber-500 font-semibold">{formatMXN(montoEnTransito)}</span>
            </div>
            <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
              <span className="text-slate-500">Tasa entrega estimada</span>
              <span className="text-amber-500 font-semibold">{tasaEntrega}% ({Math.round(ordenesEnTransito.length * tasaEntrega / 100)} órdenes)</span>
            </div>
            <div className="flex items-center justify-between text-sm pt-1">
              <span className="text-slate-700 font-semibold">Ganancia estimada por cobrar</span>
              <span className="text-amber-500 font-extrabold text-base">+{formatMXN(gananciaEnTransitoEstimada)}</span>
            </div>
          </div>

          <div className="flex flex-col gap-3">
            <p className="text-xs text-slate-500 font-medium">Proyección total del período</p>
            <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
              <span className="text-slate-500">Ganancia confirmada</span>
              <span className="text-emerald-500 font-semibold">+{formatMXN(totalGanancia)}</span>
            </div>
            <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
              <span className="text-slate-500">Ganancia estimada en tránsito ({tasaEntrega}%)</span>
              <span className="text-amber-500 font-semibold">+{formatMXN(gananciaEnTransitoEstimada)}</span>
            </div>
            {gastoAdsNum > 0 && (
              <div className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
                <span className="text-slate-500">Gasto en Ads</span>
                <span className="text-red-500 font-semibold">-{formatMXN(gastoAdsNum)}</span>
              </div>
            )}
            <div className={`flex items-center justify-between text-sm pt-1 rounded-xl px-3 py-2 ${flujoCajaProyectado >= 0 ? "bg-emerald-50" : "bg-red-50"}`}>
              <span className="text-slate-700 font-semibold">Flujo proyectado</span>
              <span className={`font-extrabold text-base ${flujoCajaProyectado >= 0 ? "text-emerald-600" : "text-red-600"}`}>
                {flujoCajaProyectado >= 0 ? "+" : ""}{formatMXN(flujoCajaProyectado)}
              </span>
            </div>
          </div>
        </div>
      </div>

    </div>
  );
}
