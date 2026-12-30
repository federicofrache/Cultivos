import React, { useState, useEffect, useRef } from "react";
import { auth, db, storage } from "./firebase";
import {
  onAuthStateChanged, signInWithEmailAndPassword, createUserWithEmailAndPassword,
  signOut, sendPasswordResetEmail,
} from "firebase/auth";
import {
  collection, onSnapshot, addDoc, updateDoc, deleteDoc, doc, query, where, setDoc,
} from "firebase/firestore";
import { ref, uploadBytes, getDownloadURL } from "firebase/storage";
import * as XLSX from "xlsx";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";
import {
  BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer,
} from "recharts";
import {
  Sprout, Snowflake, Sun, Wheat, Receipt, Mic, Camera, MapPin, TrendingUp,
  TrendingDown, Plus, Trash2, Loader2, LogOut, ChevronRight, ChevronLeft,
  Truck, DollarSign, FileText, AlertCircle, CheckCircle2, Paperclip, Pencil, X, Package, Boxes, Copy, Search,
  Download, RotateCcw, Trash, LayoutDashboard, Menu, Users, ClipboardList, FileDown, History, Bell,
  Sparkles, Send, BookOpen, Volume2, VolumeX, MicOff,
} from "lucide-react";

/* ------------------------------------------------------------------ */
/*  Constantes de dominio                                              */
/* ------------------------------------------------------------------ */
// Cultivos que se pueden elegir al armar una campaña. "tipo" es el cultivo base: se usa para juntar
// la cosecha y las ventas (ej: Soja 1 y Soja 2 comparten el mismo stock de grano de "Soja").
const OPCIONES_CULTIVO = [
  { nombre: "Soja 1", tipo: "Soja", categoria: "verano" },
  { nombre: "Soja 2", tipo: "Soja", categoria: "verano" },
  { nombre: "Maiz 1", tipo: "Maíz", categoria: "verano" },
  { nombre: "Maiz 2", tipo: "Maíz", categoria: "verano" },
  { nombre: "Girasol 1", tipo: "Girasol", categoria: "verano" },
  { nombre: "Girasol 2", tipo: "Girasol", categoria: "verano" },
  { nombre: "Sorgo", tipo: "Sorgo", categoria: "verano" },
  { nombre: "Trigo", tipo: "Trigo", categoria: "invierno" },
  { nombre: "Cebada", tipo: "Cebada", categoria: "invierno" },
  { nombre: "Colza", tipo: "Colza", categoria: "invierno" },
  { nombre: "Lupino", tipo: "Lupino", categoria: "invierno" },
  { nombre: "Camelina", tipo: "Camelina", categoria: "invierno" },
  { nombre: "Verdeos", tipo: "Verdeos", categoria: "invierno" },
  { nombre: "Moha", tipo: "Moha", categoria: "invierno" },
];
const CAT_COLOR = { verano: "#C68A2E", invierno: "#3D6E8C" };
const UNIDADES_INSUMO = ["Litros", "Unidades", "Kg", "Bolsas"];
const abrevUnidad = (u) => ({ Litros: "L", Unidades: "u.", Kg: "kg", Bolsas: "b." }[u] || u || "L");
const CATEGORIAS_GASTO = ["Insumos", "Servicio", "Renta", "Seguro", "Asesoramiento", "Otro"];
const GASTO_CAT_COLOR = {
  Insumo: "#5B4B8A", Insumos: "#5B4B8A", Servicio: "#8A6D3B", Renta: "#8C3D3D", Seguro: "#3D6E8C", Asesoramiento: "#5C7A4E", Otro: "#7A7267",
};
const PALETA_SOCIOS = ["#8A6D3B", "#3D6E8C", "#5C7A4E", "#8C3D3D", "#5B4B8A", "#C68A2E", "#4E7A7A", "#9E5B2E"];
function colorPorTexto(texto) {
  if (texto === "Sin asignar") return "#B5AF98";
  let hash = 0;
  for (let i = 0; i < texto.length; i++) hash = texto.charCodeAt(i) + ((hash << 5) - hash);
  return PALETA_SOCIOS[Math.abs(hash) % PALETA_SOCIOS.length];
}

const fmt = (n, decimals = 0) => {
  if (n === null || n === undefined || isNaN(n)) return "-";
  return new Intl.NumberFormat("es-UY", { minimumFractionDigits: decimals, maximumFractionDigits: decimals }).format(n);
};
const fmtUSD = (n, decimales = 0) => `U$S ${fmt(n, decimales)}`;
// Nombre de insumo "normalizado": sin tildes, sin mayúsculas y sin espacios de más. Los insumos con el mismo
// nombre normalizado ("Speed weet maxion rojo" y "Speed weet maxion Rojo") se suman en un solo stock.
const normInsumo = (s) => (s || "").toString().trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ");
// Evita que un formulario se guarde dos veces si se toca "Guardar" dos veces seguidas: mientras el primer
// guardado sigue en curso, los toques siguientes se ignoran (y el botón se deshabilita).
function useGuardadoUnico() {
  const enCurso = useRef(false);
  const [guardando, setGuardando] = useState(false);
  const ejecutar = async (fn) => {
    if (enCurso.current) return;
    enCurso.current = true;
    setGuardando(true);
    try { return await fn(); } finally { enCurso.current = false; setGuardando(false); }
  };
  return [guardando, ejecutar];
}

// Convierte a número un valor que puede venir escrito con coma decimal (como se escribe
// naturalmente en español: "9,50"), ya que los inputs numéricos del navegador solo aceptan punto.
const numLocal = (v) => {
  if (v === "" || v === null || v === undefined) return 0;
  const n = parseFloat(String(v).trim().replace(",", "."));
  return isNaN(n) ? 0 : n;
};
// Normaliza la categoría de un gasto para mostrar siempre "Insumos" (algunos gastos viejos
// quedaron guardados como "Insumo", en singular, antes de unificar el nombre).
const catGasto = (g) => {
  const c = g.categoriaGasto || (g.insumoNombre ? "Insumos" : "Otro");
  return c === "Insumo" ? "Insumos" : c;
};
const uid = () => Math.random().toString(36).slice(2, 10) + Date.now().toString(36);

// Calcula el costo de consumir `litrosNuevos` de un insumo, tomando primero de las
// compras más antiguas que todavía tengan saldo (FIFO), salteando lo ya consumido
// por otros gastos anteriores (`litrosYaConsumidos`).
function costoFIFO(comprasDelInsumo, litrosYaConsumidos, litrosNuevos) {
  const ordenadas = [...comprasDelInsumo].sort((a, b) => (a.fecha || "").localeCompare(b.fecha || "") || String(a.id).localeCompare(String(b.id)));
  let restanteYaConsumido = litrosYaConsumidos;
  let restanteNuevo = litrosNuevos;
  let costoTotal = 0;
  let litrosAsignados = 0;
  for (const c of ordenadas) {
    let disponibleAqui = Number(c.litros || 0);
    if (restanteYaConsumido > 0) {
      const salteado = Math.min(disponibleAqui, restanteYaConsumido);
      disponibleAqui -= salteado;
      restanteYaConsumido -= salteado;
    }
    if (disponibleAqui <= 0 || restanteNuevo <= 0) continue;
    const tomar = Math.min(disponibleAqui, restanteNuevo);
    const precioPorLitro = c.litros ? Number(c.precio || 0) / Number(c.litros) : 0;
    costoTotal += tomar * precioPorLitro;
    litrosAsignados += tomar;
    restanteNuevo -= tomar;
  }
  if (restanteNuevo > 0 && ordenadas.length) {
    const ultima = ordenadas[ordenadas.length - 1];
    const precioPorLitro = ultima.litros ? Number(ultima.precio || 0) / Number(ultima.litros) : 0;
    costoTotal += restanteNuevo * precioPorLitro;
    litrosAsignados += restanteNuevo;
  }
  return { costoTotal, costoPromedioEfectivo: litrosAsignados ? costoTotal / litrosAsignados : 0 };
}

// Reparte los Kg SL de los remitos de un cultivo hacia un lote puntual.
// Si el remito es de un solo lote, todo el kg le corresponde. Si es "compartido" entre
// varios lotes, se reparte proporcional a las hectáreas de cada uno (o por partes iguales
// si no hay hectáreas cargadas).
function kgAtribuidoALote(remitosCultivo, loteId, lotesTodos) {
  let total = 0;
  remitosCultivo.forEach((r) => {
    const ids = r.loteIds && r.loteIds.length ? r.loteIds : (r.loteId ? [r.loteId] : []);
    if (!ids.includes(loteId)) return;
    if (r.kgPorLote && r.kgPorLote[loteId] != null) { total += Number(r.kgPorLote[loteId]); return; }
    if (ids.length <= 1) { total += Number(r.kgSL || 0); return; }
    const hectareasTotales = ids.reduce((s, id) => s + Number(lotesTodos.find((l) => l.id === id)?.hectareas || 0), 0);
    if (hectareasTotales > 0) {
      const hectareasEste = Number(lotesTodos.find((l) => l.id === loteId)?.hectareas || 0);
      total += Number(r.kgSL || 0) * (hectareasEste / hectareasTotales);
    } else {
      total += Number(r.kgSL || 0) / ids.length;
    }
  });
  return total;
}

// Kg SL que le corresponden a UN cultivo puntual dentro de un remito puntual (puede ser
// un solo lote, o una porción si el remito es compartido y algunos de esos lotes son de este cultivo).
function kgAtribuidoEnRemito(remito, cultivo, lotesTodos) {
  const ids = remito.loteIds && remito.loteIds.length ? remito.loteIds : (remito.loteId ? [remito.loteId] : []);
  const idsDelCultivo = ids.filter((id) => (cultivo.loteIds || []).includes(id));
  if (!idsDelCultivo.length) return 0;
  if (remito.kgPorLote) return idsDelCultivo.reduce((s, id) => s + Number(remito.kgPorLote[id] || 0), 0);
  if (ids.length <= 1) return Number(remito.kgSL || 0);
  const hectareasTotales = ids.reduce((s, id) => s + Number(lotesTodos.find((l) => l.id === id)?.hectareas || 0), 0);
  if (hectareasTotales > 0) {
    const hectareasDelCultivo = idsDelCultivo.reduce((s, id) => s + Number(lotesTodos.find((l) => l.id === id)?.hectareas || 0), 0);
    return Number(remito.kgSL || 0) * (hectareasDelCultivo / hectareasTotales);
  }
  return Number(remito.kgSL || 0) * (idsDelCultivo.length / ids.length);
}

// Los cultivos en sociedad llevan su cosecha y sus ventas aparte de los cultivos propios.
// La "clave de sociedad" separa los grupos: "" = propio, "soc:<con quién>" = cada sociedad.
function claveSociedadDe(cultivo) {
  return cultivo.enSociedad ? `soc:${(cultivo.socios || "sin nombre").trim().toLowerCase()}` : "";
}

// Cómo se reparte una orden de trabajo entre sus cultivos: [{ cultivoId, loteIds, superficie }].
// Las órdenes viejas (de un solo cultivo) no lo tienen guardado, así que se arma con sus datos.
function repartoDeOrden(orden) {
  if (orden.reparto && orden.reparto.length) return orden.reparto;
  return [{ cultivoId: orden.cultivoId, loteIds: orden.loteIds || [], superficie: Number(orden.superficie || 0) }];
}
// Nombre de un lote dentro de una orden; si la orden usa solo una parte del lote, lo aclara: "Lote 1 (80 de 147 ha)"
function etiquetaLoteDeOrden(orden, lote) {
  const usada = orden.hectareasPorLote ? Number(orden.hectareasPorLote[lote.id]) : NaN;
  const total = Number(lote.hectareas || 0);
  if (!isNaN(usada) && total > 0 && usada < total - 0.001) return `${lote.nombre} (${fmt(usada, 1)} de ${fmt(total, 1)} ha)`;
  return lote.nombre;
}
// Nombres de los cultivos de una orden, ej: "Soja 1 + Soja 2"
function nombresCultivosDeOrden(orden, cultivos) {
  const ids = orden.cultivoIds && orden.cultivoIds.length ? orden.cultivoIds : (orden.cultivoId ? [orden.cultivoId] : []);
  return ids.map((id) => cultivos.find((x) => x.id === id)?.nombre).filter(Boolean).join(" + ");
}

// Todos los remitos (de una campaña) que tocan a un cultivo puntual, con el kg que le corresponde a cada uno
function remitosDeCultivo(remitosDeLaCampania, cultivo, lotesTodos) {
  return remitosDeLaCampania
    .filter((r) => (r.loteIds || (r.loteId ? [r.loteId] : [])).some((id) => (cultivo.loteIds || []).includes(id)))
    .map((r) => ({ ...r, kgAtribuido: kgAtribuidoEnRemito(r, cultivo, lotesTodos) }));
}

/* ------------------------------------------------------------------ */
/*  Claude API (voz e imagen de factura)                               */
/* ------------------------------------------------------------------ */
async function askClaudeJSON(content) {
  const res = await fetch("/api/ask-claude", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ content }),
  });
  const data = await res.json();
  if (!res.ok) throw new Error(data?.error || "Error consultando la IA");
  const text = (data.content || []).map((b) => b.text || "").join("\n");
  return JSON.parse(text.replace(/```json/g, "").replace(/```/g, "").trim());
}
function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result.split(",")[1]);
    r.onerror = reject;
    r.readAsDataURL(file);
  });
}

function exportarExcel(nombreArchivo, hojas) {
  const wb = XLSX.utils.book_new();
  hojas.forEach((h) => {
    const ws = XLSX.utils.json_to_sheet(h.filas);
    XLSX.utils.book_append_sheet(wb, ws, h.nombre.slice(0, 31));
  });
  XLSX.writeFile(wb, `${nombreArchivo}.xlsx`);
}

const GLOBAL_STYLES = `
  @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,400;9..144,600;9..144,700&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap');
  :root{
    --bg:#F1EEE1; --panel:#FBFAF4; --ink:#26241C; --soil:#2C3A24; --soil-light:#3E4F32;
    --gold:#C68A2E; --frost:#3D6E8C; --rust:#8C3D3D; --line:#DEDACB;
    --font-display:'Fraunces',serif; --font-body:'Inter',sans-serif; --font-mono:'IBM Plex Mono',monospace;
  }
  body{margin:0;}
  .cc-h{font-family:var(--font-display);}
  .cc-mono{font-family:var(--font-mono);}
  .cc-card{background:var(--panel); border:1px solid var(--line); border-radius:10px;}
  .cc-input{width:100%; border:1.5px solid #C9C3AC; border-radius:8px; padding:12px 14px; background:#fff; font-family:var(--font-body); font-size:15.5px; transition:border-color .12s ease;}
  .cc-input:hover{border-color:#A69B7A;}
  .cc-input:focus{outline:none; border-color:var(--gold); box-shadow:0 0 0 3px rgba(198,138,46,0.18);}
  .cc-input:disabled{background:#F1EFE6; color:#8A8570; border-color:var(--line);}
  label{font-size:13px !important; font-weight:600; color:#5A5647 !important; display:block; margin-bottom:3px;}
  .cc-btn{border-radius:7px; padding:9px 16px; font-weight:600; font-size:14px; display:inline-flex; align-items:center; gap:6px; cursor:pointer; border:none;}
  .cc-btn-primary{background:var(--soil); color:#fff;}
  .cc-btn-primary:hover{background:var(--soil-light);}
  .cc-btn-ghost{background:transparent; border:1px solid var(--line); color:var(--ink);}
  .cc-btn-ghost:hover{background:rgba(0,0,0,.03);}
  .cc-chip{font-size:11px; font-weight:600; padding:3px 9px; border-radius:99px; letter-spacing:.02em;}
  .cc-sub{display:flex; align-items:center; gap:6px; padding:8px 14px; font-size:13px; font-weight:600; border-radius:8px 8px 0 0; cursor:pointer;}

  html, body { overflow-x: hidden; }
  .flex{display:flex;} .flex-col{flex-direction:column;} .flex-wrap{flex-wrap:wrap;}
  .items-center{align-items:center;} .items-start{align-items:flex-start;} .items-end{align-items:flex-end;}
  .justify-between{justify-content:space-between;} .justify-center{justify-content:center;} .justify-end{justify-content:flex-end;}
  .grid{display:grid;}
  .gap-1{gap:4px;} .gap-2{gap:8px;} .gap-3{gap:12px;} .gap-4{gap:16px;}
  .space-y-2>*+*{margin-top:8px;} .space-y-3>*+*{margin-top:12px;} .space-y-4>*+*{margin-top:16px;} .space-y-5>*+*{margin-top:20px;} .space-y-6>*+*{margin-top:24px;}
  .mb-1{margin-bottom:4px;} .mb-2{margin-bottom:8px;} .mb-3{margin-bottom:12px;} .mb-4{margin-bottom:16px;} .mb-5{margin-bottom:20px;}
  .mt-2{margin-top:8px;} .mt-3{margin-top:12px;}
  .p-4{padding:16px;} .p-6{padding:24px;}
  .px-3{padding-left:12px;padding-right:12px;} .px-4{padding-left:16px;padding-right:16px;} .px-6{padding-left:24px;padding-right:24px;}
  .py-2{padding-top:8px;padding-bottom:8px;} .py-4{padding-top:16px;padding-bottom:16px;} .py-6{padding-top:24px;padding-bottom:24px;} .py-16{padding-top:64px;padding-bottom:64px;}
  .max-w-6xl{max-width:72rem;} .mx-auto{margin-left:auto;margin-right:auto;}
  .w-full{width:100%;} .text-center{text-align:center;} .text-right{text-align:right;}
  .cursor-pointer{cursor:pointer;}
  .animate-spin{animation:cc-spin 1s linear infinite;} @keyframes cc-spin{to{transform:rotate(360deg);}}

  .cc-card.overflow-hidden{overflow-x:auto; -webkit-overflow-scrolling:touch;}
  .cc-card.overflow-hidden table{min-width:520px;}

  @media (max-width: 640px){
    .cc-input{font-size:16px;}
    .px-6{padding-left:14px;padding-right:14px;}
    .py-4{padding-top:12px;padding-bottom:12px;}
  }

  .cc-nav-desktop{display:flex;flex:1;min-width:0;flex-wrap:wrap;justify-content:flex-end;row-gap:8px;}
  .cc-nav-desktop > *{flex-shrink:0;white-space:nowrap;}
  .cc-nav-toggle{display:none;}
  @media (max-width: 900px){
    .cc-nav-desktop{display:none;}
    .cc-nav-toggle{display:inline-flex !important;}
  }
`;

/* ------------------------------------------------------------------ */
/*  Login                                                               */
/* ------------------------------------------------------------------ */
function Login() {
  const [email, setEmail] = useState("");
  const [pass, setPass] = useState("");
  const [modo, setModo] = useState("ingresar");
  const [error, setError] = useState("");
  const [cargando, setCargando] = useState(false);

  const submit = async (e) => {
    e.preventDefault();
    setError(""); setCargando(true);
    try {
      if (modo === "ingresar") await signInWithEmailAndPassword(auth, email, pass);
      else await createUserWithEmailAndPassword(auth, email, pass);
    } catch (err) {
      const msgs = {
        "auth/invalid-credential": "Usuario o contraseña incorrectos.",
        "auth/email-already-in-use": "Ese email ya tiene una cuenta creada.",
        "auth/weak-password": "La contraseña debe tener al menos 6 caracteres.",
        "auth/invalid-email": "El email no es válido.",
      };
      setError(msgs[err.code] || "Ocurrió un error. Probá de nuevo.");
    } finally { setCargando(false); }
  };
  const recuperar = async () => {
    if (!email) { setError("Escribí tu email arriba y volvé a tocar 'Olvidé mi contraseña'."); return; }
    try { await sendPasswordResetEmail(auth, email); setError("Te enviamos un email para restablecer la contraseña."); }
    catch { setError("No pudimos enviar el email de recuperación."); }
  };

  return (
    <div style={{ background: "var(--bg)", minHeight: "100vh" }} className="flex items-center justify-center">
      <style>{GLOBAL_STYLES}</style>
      <form onSubmit={submit} className="cc-card p-6" style={{ width: 340 }}>
        <div className="flex items-center gap-2 justify-center mb-1"><Wheat color="var(--gold)" size={26} /></div>
        <div className="cc-h text-center" style={{ fontSize: 20, fontWeight: 600 }}>Campo & Costo</div>
        <div className="text-center mb-5" style={{ fontSize: 12, color: "#8A8570" }}>Campañas · Cultivos · Gastos e Ingresos</div>
        <label style={{ fontSize: 12, color: "#8A8570" }}>Email</label>
        <input className="cc-input mb-3" type="email" required value={email} onChange={(e) => setEmail(e.target.value)} />
        <label style={{ fontSize: 12, color: "#8A8570" }}>Contraseña</label>
        <input className="cc-input mb-3" type="password" required minLength={6} value={pass} onChange={(e) => setPass(e.target.value)} />
        {error && <div style={{ fontSize: 12.5, color: "var(--rust)", marginBottom: 10 }}>{error}</div>}
        <button className="cc-btn cc-btn-primary w-full justify-center" disabled={cargando} type="submit">
          {cargando ? <Loader2 size={18} className="animate-spin" /> : null}{modo === "ingresar" ? "Ingresar" : "Crear cuenta"}
        </button>
        <div className="flex justify-between mt-3" style={{ fontSize: 12 }}>
          <button type="button" onClick={() => setModo(modo === "ingresar" ? "crear" : "ingresar")} style={{ color: "var(--frost)" }}>
            {modo === "ingresar" ? "Crear una cuenta nueva" : "Ya tengo cuenta"}
          </button>
          {modo === "ingresar" && <button type="button" onClick={recuperar} style={{ color: "#8A8570" }}>Olvidé mi contraseña</button>}
        </div>
      </form>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  App principal                                                       */
/* ------------------------------------------------------------------ */
export default function App() {
  const [user, setUser] = useState(undefined);
  const [campaniasRaw, setCampaniasRaw] = useState([]);
  const [cultivosRaw, setCultivosRaw] = useState([]);
  const [camposRaw, setCamposRaw] = useState([]);
  const [lotesRaw, setLotesRaw] = useState([]);
  const [insumosComprasRaw, setInsumosComprasRaw] = useState([]);
  const [puntosStockRaw, setPuntosStockRaw] = useState([]);
  const [ajustesStockRaw, setAjustesStockRaw] = useState([]);
  const [cuadernoRaw, setCuadernoRaw] = useState([]);
  const [problemasDescartados, setProblemasDescartados] = useState(() => {
    try { return JSON.parse(localStorage.getItem("cc_problemas_descartados") || "[]"); } catch (e) { return []; }
  });
  const [ordenesRaw, setOrdenesRaw] = useState([]);
  const [ventasPoolRaw, setVentasPoolRaw] = useState([]);
  const [gastosRaw, setGastosRaw] = useState([]);
  const [ventasRaw, setVentasRaw] = useState([]);
  const [remitosRaw, setRemitosRaw] = useState([]);
  const [usuariosRaw, setUsuariosRaw] = useState([]);
  const [nav, setNav] = useState({ view: "pendientes", campaniaId: null, cultivoId: null, campoId: null });
  const [menuMovilAbierto, setMenuMovilAbierto] = useState(false);

  useEffect(() => onAuthStateChanged(auth, (u) => setUser(u)), []);

  useEffect(() => {
    if (!user) return;
    const u1 = onSnapshot(collection(db, "campanias"), (s) => setCampaniasRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u2 = onSnapshot(collection(db, "cultivos"), (s) => setCultivosRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u3 = onSnapshot(collection(db, "lotes"), (s) => setLotesRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u4 = onSnapshot(collection(db, "insumos_compras"), (s) => setInsumosComprasRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u5 = onSnapshot(collection(db, "gastos"), (s) => setGastosRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u6 = onSnapshot(collection(db, "ventas"), (s) => setVentasRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u7 = onSnapshot(collection(db, "remitos"), (s) => setRemitosRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u8 = onSnapshot(collection(db, "campos"), (s) => setCamposRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u9 = onSnapshot(collection(db, "usuarios"), (s) => setUsuariosRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u10 = onSnapshot(collection(db, "puntos_stock"), (s) => setPuntosStockRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u11 = onSnapshot(collection(db, "ordenes_trabajo"), (s) => setOrdenesRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u12 = onSnapshot(collection(db, "ventas_pool"), (s) => setVentasPoolRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u13 = onSnapshot(collection(db, "ajustes_stock"), (s) => setAjustesStockRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    const u14 = onSnapshot(collection(db, "cuaderno"), (s) => setCuadernoRaw(s.docs.map((d) => ({ id: d.id, ...d.data() }))));
    return () => { u1(); u2(); u3(); u4(); u5(); u6(); u7(); u8(); u9(); u10(); u11(); u12(); u13(); u14(); };
  }, [user]);

  const miUsuario = usuariosRaw.find((u) => u.id === user?.email);
  const miRol = miUsuario?.rol || "admin";
  const puedeEditar = miRol !== "lectura";
  const esAdmin = miRol === "admin";
  // "default" = el espacio compartido de siempre (el de todo tu equipo). Si a un usuario
  // le asignás otro valor en "Usuarios", pasa a tener su propio espacio, separado del resto.
  const miWorkspaceId = miUsuario?.workspaceId || "default";
  const esDeMiWorkspace = (x) => (x.workspaceId || "default") === miWorkspaceId;

  const campanias = campaniasRaw.filter((x) => !x.eliminado && esDeMiWorkspace(x));
  const campaniaIdsActivas = new Set(campanias.map((c) => c.id));
  const cultivos = cultivosRaw.filter((x) => !x.eliminado && campaniaIdsActivas.has(x.campaniaId));
  const cultivoIdsActivos = new Set(cultivos.map((c) => c.id));
  const campos = camposRaw.filter((x) => !x.eliminado && esDeMiWorkspace(x));
  const campoIdsActivos = new Set(campos.map((c) => c.id));
  const lotes = lotesRaw.filter((x) => !x.eliminado && esDeMiWorkspace(x) && (!x.campoId || campoIdsActivos.has(x.campoId)));
  const insumosCompras = insumosComprasRaw.filter((x) => !x.eliminado && esDeMiWorkspace(x));
  const puntosStock = puntosStockRaw.filter((x) => !x.eliminado && esDeMiWorkspace(x));
  const ajustesStock = ajustesStockRaw.filter((x) => !x.eliminado && esDeMiWorkspace(x));
  const notasCuaderno = cuadernoRaw.filter((x) => !x.eliminado && esDeMiWorkspace(x));
  const gastosTodos = gastosRaw.filter((x) => !x.eliminado && cultivoIdsActivos.has(x.cultivoId));
  const ventasTodas = ventasRaw.filter((x) => !x.eliminado && cultivoIdsActivos.has(x.cultivoId));
  const remitosTodos = remitosRaw.filter((x) => !x.eliminado && campaniaIdsActivas.has(x.campaniaId));
  // Remitos cargados antes de este cambio: todavía tienen cultivoId, pero no campaniaId/tipoCultivo
  const remitosSinMigrar = remitosRaw.filter((x) => !x.eliminado && !x.campaniaId && x.cultivoId);
  const ordenesTodas = ordenesRaw.filter((x) => !x.eliminado && cultivoIdsActivos.has(x.cultivoId));
  const ventasPoolTodas = ventasPoolRaw.filter((x) => !x.eliminado && campaniaIdsActivas.has(x.campaniaId));

  if (user === undefined) {
    return <div style={{ background: "var(--bg)", minHeight: "100vh" }} className="flex items-center justify-center"><style>{GLOBAL_STYLES}</style><Loader2 className="animate-spin" color="var(--soil)" size={30} /></div>;
  }
  if (!user) return <Login />;

  const softDeleteApi = (coleccion) => ({
    add: (data) => addDoc(collection(db, coleccion), { ...data, workspaceId: miWorkspaceId, creadoPor: user.email, creadoEn: new Date().toISOString() }),
    update: (id, data) => updateDoc(doc(db, coleccion, id), { ...data, modificadoPor: user.email, modificadoEn: new Date().toISOString() }),
    remove: (id) => updateDoc(doc(db, coleccion, id), { eliminado: true, eliminadoEn: new Date().toISOString(), eliminadoPor: user.email }),
    restaurar: (id) => updateDoc(doc(db, coleccion, id), { eliminado: false, eliminadoEn: null, eliminadoPor: null }),
    eliminarDefinitivo: (id) => deleteDoc(doc(db, coleccion, id)),
  });

  const campaniasApi = softDeleteApi("campanias");
  const cultivosApi = softDeleteApi("cultivos");
  const camposApi = softDeleteApi("campos");
  const lotesApi = softDeleteApi("lotes");
  const insumosApi = softDeleteApi("insumos_compras");
  const puntosStockApi = softDeleteApi("puntos_stock");
  const ajustesStockApi = softDeleteApi("ajustes_stock");
  const cuadernoApi = softDeleteApi("cuaderno");
  const ordenesApi = softDeleteApi("ordenes_trabajo");
  const ventasPoolApi = softDeleteApi("ventas_pool");
  const ventasApiGlobal = softDeleteApi("ventas");
  const remitosApiGlobal = softDeleteApi("remitos");
  const gastosApiGlobal = softDeleteApi("gastos");

  // El stock se suma por NOMBRE de insumo: si compraste el mismo producto en distintos lugares o puntos de stock,
  // se junta en una sola fila con el total. El punto de stock queda como dato de cada compra (dónde se compró).
  const stockInsumos = (() => {
    const mapa = {};
    const nuevoItem = (nombre, unidad) => ({ nombre, puntoStockId: null, puntoStockNombre: "Stock total", puntosMapa: {}, unidades: new Set(), litrosComprados: 0, costoComprado: 0, litrosConsumidos: 0, ajusteManual: 0, unidad: unidad || "Litros" });
    insumosCompras.forEach((c) => {
      const k = normInsumo(c.nombre);
      if (!mapa[k]) mapa[k] = nuevoItem(c.nombre, c.unidad);
      const m = mapa[k];
      m.litrosComprados += Number(c.litros || 0);
      m.costoComprado += Number(c.precio || 0);
      m.unidad = c.unidad || m.unidad;
      m.unidades.add(c.unidad || "Litros");
      const punto = c.puntoStockNombre || "Sin punto asignado";
      m.puntosMapa[punto] = (m.puntosMapa[punto] || 0) + Number(c.litros || 0);
    });
    gastosTodos.forEach((g) => {
      if (!g.insumoNombre) return;
      const k = normInsumo(g.insumoNombre);
      if (mapa[k]) mapa[k].litrosConsumidos += Number(g.litrosUsados || 0);
    });
    ajustesStock.forEach((a) => {
      const k = normInsumo(a.nombre);
      if (!mapa[k]) mapa[k] = nuevoItem(a.nombre, a.unidad);
      mapa[k].ajusteManual += Number(a.litros || 0);
    });
    return Object.values(mapa).map((i) => ({
      ...i,
      puntos: Object.entries(i.puntosMapa).map(([nombre, litros]) => ({ nombre, litros })),
      unidadesMezcladas: i.unidades.size > 1,
      disponible: i.litrosComprados - i.litrosConsumidos + i.ajusteManual,
      costoPromedioPorLitro: i.litrosComprados ? i.costoComprado / i.litrosComprados : 0,
    }));
  })();

  // Cuando se edita o borra una compra, los gastos que ya consumieron de ese insumo
  // (de ese insumo, sumando todos los puntos de stock) pueden haber quedado con un costo desactualizado.
  // Esto vuelve a recorrer la cadena FIFO en orden y corrige el monto de cada gasto afectado.
  const recalcularConsumosDeInsumo = async (nombre, puntoStockId) => {
    const comprasRelevantes = insumosCompras.filter((c) => normInsumo(c.nombre) === normInsumo(nombre));
    const consumos = gastosTodos
      .filter((g) => normInsumo(g.insumoNombre) === normInsumo(nombre))
      .sort((a, b) => (a.fecha || "").localeCompare(b.fecha || "") || String(a.id).localeCompare(String(b.id)));
    let consumidoAcumulado = 0;
    for (const g of consumos) {
      const litrosUsados = Number(g.litrosUsados || 0);
      const fifo = costoFIFO(comprasRelevantes, consumidoAcumulado, litrosUsados);
      const cambioMonto = Math.abs(fifo.costoTotal - Number(g.monto || 0)) > 0.005;
      const cambioCosto = Math.abs(fifo.costoPromedioEfectivo - Number(g.costoPorLitro || 0)) > 0.005;
      if (cambioMonto || cambioCosto) {
        await gastosApiGlobal.update(g.id, { monto: fifo.costoTotal, costoPorLitro: fifo.costoPromedioEfectivo });
      }
      consumidoAcumulado += litrosUsados;
    }
  };

  const exportarBackupCompleto = () => {
    const nombreCampania = (id) => { const c = campanias.find((x) => x.id === id); return c ? (c.nombre || c.anio) : ""; };
    const nombreCultivo = (id) => cultivos.find((x) => x.id === id)?.nombre || "";
    const itemsOrdenes = [];
    ordenesTodas.forEach((o) => {
      (o.items || []).forEach((it) => {
        itemsOrdenes.push({
          "N° Orden": o.numero || "", Campaña: nombreCampania(o.campaniaId), Cultivo: nombresCultivosDeOrden(o, cultivos), Fecha: o.fecha, Detalle: o.detalle || "",
          Insumo: it.insumoNombre, "Punto de stock": it.puntoStockNombre, "Dosis/ha": it.dosisPorHa, "Litros necesarios": it.litrosCalculados,
          "Litros reales": it.litrosReales, Confirmado: it.confirmado ? "Sí" : "No",
        });
      });
    });
    exportarExcel(`backup_completo_${new Date().toISOString().slice(0, 10)}`, [
      { nombre: "Campañas", filas: campanias.map((c) => ({ Año: c.anio, Nombre: c.nombre || "" })) },
      { nombre: "Cultivos", filas: cultivos.map((c) => ({ Campaña: nombreCampania(c.campaniaId), Nombre: c.nombre, Tipo: c.tipo, Categoría: c.categoria, "En sociedad": c.enSociedad ? "Sí" : "No", Socios: c.socios || "", Presupuesto: c.presupuesto || "" })) },
      { nombre: "Campos y lotes", filas: lotes.map((l) => ({ Campo: campos.find((c) => c.id === l.campoId)?.nombre || "Sin campo", Lote: l.nombre, Hectáreas: l.hectareas || "" })) },
      { nombre: "Gastos", filas: gastosTodos.map((g) => ({ Fecha: g.fecha, Cultivo: nombreCultivo(g.cultivoId), Categoría: catGasto(g), Origen: g.origen, Socio: g.socio || "", Detalle: g.detalle, Monto: g.monto, "N° Orden": g.ordenNumero || "" })) },
      { nombre: "Ventas", filas: ventasTodas.map((v) => ({ Fecha: v.fecha, Cultivo: nombreCultivo(v.cultivoId), Origen: v.origen, Toneladas: v.toneladas, "U$S/ton": v.dolaresPorTonelada, Total: Number(v.toneladas || 0) * Number(v.dolaresPorTonelada || 0) })) },
      { nombre: "Remitos", filas: remitosTodos.map((r) => ({ Fecha: r.fecha, Remito: r.remito, Campaña: nombreCampania(r.campaniaId), "Tipo cultivo": r.tipoCultivo || "", Campo: r.campo, Lote: r.lote, Compartido: r.compartido ? "Sí" : "No", "Kg SL": r.kgSL, "Kg por lote": r.kgPorLote ? Object.entries(r.kgPorLote).map(([id, kg]) => `${lotes.find((l) => l.id === id)?.nombre || "lote"}: ${kg}`).join(" | ") : "", "Humedad %": r.humedad })) },
      { nombre: "Compras insumos", filas: insumosCompras.map((c) => ({ Fecha: c.fecha, Origen: c.origen, Insumo: c.nombre, "Punto de stock": c.puntoStockNombre || "Sin punto", Cantidad: c.litros, Unidad: c.unidad, Precio: c.precio, Socio: c.socio || "" })) },
      { nombre: "Cuaderno de campo", filas: notasCuaderno.map((n) => ({ Fecha: n.fecha, Campo: n.campoNombre || "", Lote: n.loteNombre || "", Nota: n.texto || "", Fotos: (n.fotos || []).map((f) => f.url).join(" | "), Usuario: n.creadoPor || "" })) },
      { nombre: "Puntos de stock", filas: puntosStock.map((p) => ({ Nombre: p.nombre })) },
      { nombre: "Órdenes de trabajo", filas: itemsOrdenes },
    ]);
  };

  // Conteo de pendientes para el aviso en el menú (remitos sin confirmar, stock agotado,
  // compras pendientes de órdenes, labores/órdenes sin confirmar)
  const cantRemitosPendientes = remitosTodos.filter((r) => !r.kgSL || !r.humedad).length;
  const cantInsumosAgotados = stockInsumos.filter((i) => i.disponible < 0).length;
  const comprasPendientesMapa = {};
  ordenesTodas.forEach((o) => (o.items || []).forEach((it) => {
    if (it.pendienteDeStock && !it.confirmado) comprasPendientesMapa[`${it.insumoNombre}||${it.unidad}`] = true;
  }));
  const cantComprasPendientes = Object.keys(comprasPendientesMapa).length;
  const cantOrdenesParciales = ordenesTodas.filter((o) => estadoOrden(o.items || []) === "Parcial").length;
  const cantLaboresSinConfirmar = ordenesTodas.filter((o) => o.valorLaborPorHa && !o.laborConfirmada).length;
  // Posibles errores en los datos (los que ya marcaste como "Ignorar" no se vuelven a mostrar)
  const problemasDatos = detectarProblemasDatos({ insumosCompras, gastosTodos, ordenesTodas, remitosTodos, ventasTodas, lotes, cultivos, campanias, stockInsumos })
    .filter((p) => !problemasDescartados.includes(p.id));
  const descartarProblema = (id) => {
    const nuevos = [...problemasDescartados, id];
    setProblemasDescartados(nuevos);
    try { localStorage.setItem("cc_problemas_descartados", JSON.stringify(nuevos)); } catch (e) { /* sin almacenamiento */ }
  };
  const irAProblema = (ir) => {
    if (!ir) return;
    if (ir.vista === "campania") setNav({ view: "cultivos", campaniaId: ir.campaniaId, cultivoId: null });
    else if (ir.vista === "campos") setNav({ view: "campos", campaniaId: null, cultivoId: null, campoId: null });
    else if (ir.vista === "cultivo") setNav({ view: "cultivo", campaniaId: ir.campaniaId, cultivoId: ir.cultivoId });
    else if (ir.vista === "insumos") setNav({ view: "insumos", campaniaId: null, cultivoId: null });
  };
  // Deja un solo nombre para un insumo escrito de dos maneras: compras, gastos, ajustes y órdenes
  const unificarNombreInsumo = async (claves, nombreFinal) => {
    const esVariante = (n) => !!n && claves.includes(normInsumo(n)) && n !== nombreFinal;
    const operaciones = [];
    insumosCompras.forEach((x) => { if (esVariante(x.nombre)) operaciones.push(insumosApi.update(x.id, { nombre: nombreFinal })); });
    gastosTodos.forEach((g) => {
      if (g.insumoNombre && esVariante(g.insumoNombre)) {
        const cambios = { insumoNombre: nombreFinal };
        if (g.origen && normInsumo(g.origen) === normInsumo(g.insumoNombre)) cambios.origen = nombreFinal;
        operaciones.push(gastosApiGlobal.update(g.id, cambios));
      }
    });
    ajustesStock.forEach((a) => { if (esVariante(a.nombre)) operaciones.push(ajustesStockApi.update(a.id, { nombre: nombreFinal })); });
    ordenesTodas.forEach((o) => {
      if ((o.items || []).some((it) => esVariante(it.insumoNombre))) {
        operaciones.push(ordenesApi.update(o.id, { items: o.items.map((it) => (esVariante(it.insumoNombre) ? { ...it, insumoNombre: nombreFinal } : it)) }));
      }
    });
    await Promise.all(operaciones);
    await recalcularConsumosDeInsumo(nombreFinal, null);
  };

  const totalPendientes = cantRemitosPendientes + cantInsumosAgotados + cantComprasPendientes + cantOrdenesParciales + cantLaboresSinConfirmar + problemasDatos.length;

  const campaniaActual = campanias.find((c) => c.id === nav.campaniaId);
  const cultivoActual = cultivos.find((c) => c.id === nav.cultivoId);
  const campoActual = nav.campoId === "__sin_campo__" ? { id: "__sin_campo__", nombre: "Sin campo asignado" } : campos.find((c) => c.id === nav.campoId);

  return (
    <div style={{ background: "var(--bg)", fontFamily: "var(--font-body)", color: "var(--ink)", minHeight: "100vh" }}>
      <style>{GLOBAL_STYLES}</style>
      <AvisoVersionNueva />
      <header style={{ background: "var(--soil)" }} className="px-6 py-4">
        <div className="flex items-center justify-between max-w-6xl mx-auto">
          <button className="flex items-center gap-3" title="Ir a Campañas" style={{ flexShrink: 0, marginRight: 16, background: "transparent", border: "none", padding: 0, cursor: "pointer" }} onClick={() => setNav({ view: "campanias", campaniaId: null, cultivoId: null })}>
            <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 40, height: 40, borderRadius: "50%", background: "rgba(198,138,46,0.18)" }}><Wheat color="var(--gold)" size={22} /></span>
            <div style={{ textAlign: "left" }}>
              <div className="cc-h" style={{ color: "#fff", fontSize: 20, fontWeight: 600, lineHeight: 1 }}>Campo & Costo</div>
              <div style={{ color: "#B8C2AC", fontSize: 12 }}>Campañas · Cultivos · Gastos e Ingresos</div>
            </div>
          </button>

          <div className="cc-nav-desktop items-center gap-3">
            <button onClick={() => setNav({ view: "pendientes", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5, position: "relative" }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: totalPendientes > 0 ? "var(--gold)" : "#4C5A40" }}><Bell size={13} color="#fff" /></span> Pendientes
              {totalPendientes > 0 && <span className="cc-mono" style={{ background: "var(--rust)", color: "#fff", borderRadius: 99, fontSize: 10, fontWeight: 700, padding: "1px 6px", marginLeft: 2 }}>{totalPendientes}</span>}
            </button>
            <button onClick={() => setNav({ view: "asistente", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "var(--gold)" }}><Sparkles size={13} color="#fff" /></span> Preguntar
            </button>
            <button onClick={() => setNav({ view: "resumen_general", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "var(--frost)" }}><LayoutDashboard size={13} color="#fff" /></span> Resumen general
            </button>
            <button onClick={() => setNav({ view: "sociedades", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "#5B4B8A" }}><Users size={13} color="#fff" /></span> Sociedades
            </button>
            <button onClick={() => setNav({ view: "insumos", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "var(--gold)" }}><Package size={13} color="#fff" /></span> Insumos
            </button>
            <button onClick={() => setNav({ view: "ordenes", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "#5B4B8A" }}><ClipboardList size={13} color="#fff" /></span> Órdenes
            </button>
            <button onClick={() => setNav({ view: "campos", campaniaId: null, cultivoId: null, campoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "var(--soil-light)" }}><MapPin size={13} color="#fff" /></span> Lotes
            </button>
            <button onClick={() => setNav({ view: "historial", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "var(--frost)" }}><History size={13} color="#fff" /></span> Historial
            </button>
            <button onClick={() => setNav({ view: "cuaderno", campaniaId: null, cultivoId: null, loteId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "#5C7A4E" }}><BookOpen size={13} color="#fff" /></span> Cuaderno
            </button>
            <button onClick={() => setNav({ view: "papelera", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "var(--rust)" }}><Trash size={13} color="#fff" /></span> Papelera
            </button>
            <button onClick={exportarBackupCompleto} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "#4E7A7A" }}><Download size={13} color="#fff" /></span> Backup
            </button>
            {esAdmin && (
              <button onClick={() => setNav({ view: "usuarios", campaniaId: null, cultivoId: null })} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}>
                <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 22, height: 22, borderRadius: "50%", background: "var(--soil-light)" }}><Users size={13} color="#fff" /></span> Usuarios
              </button>
            )}
            <span style={{ color: "#D8DECB", fontSize: 12.5 }}>{user.email}</span>
            <button onClick={() => signOut(auth)} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "6px 12px", fontSize: 12.5 }}><LogOut size={16} /> Salir</button>
          </div>

          <button className="cc-nav-toggle" onClick={() => setMenuMovilAbierto((v) => !v)} style={{ background: "transparent", border: "1px solid #4C5A40", color: "#fff", padding: "8px", borderRadius: 7 }}>
            {menuMovilAbierto ? <X size={20} /> : <Menu size={20} />}
          </button>
        </div>

        {menuMovilAbierto && (
          <div className="flex flex-col gap-2 mt-3" style={{ maxWidth: "72rem", margin: "12px auto 0" }}>
            {[
              { label: totalPendientes > 0 ? `Pendientes (${totalPendientes})` : "Pendientes", icon: Bell, color: totalPendientes > 0 ? "var(--gold)" : "#4C5A40", onClick: () => setNav({ view: "pendientes", campaniaId: null, cultivoId: null }) },
              { label: "Preguntar", icon: Sparkles, color: "var(--gold)", onClick: () => setNav({ view: "asistente", campaniaId: null, cultivoId: null }) },
              { label: "Resumen general", icon: LayoutDashboard, color: "var(--frost)", onClick: () => setNav({ view: "resumen_general", campaniaId: null, cultivoId: null }) },
              { label: "Sociedades", icon: Users, color: "#5B4B8A", onClick: () => setNav({ view: "sociedades", campaniaId: null, cultivoId: null }) },
              { label: "Insumos", icon: Package, color: "var(--gold)", onClick: () => setNav({ view: "insumos", campaniaId: null, cultivoId: null }) },
              { label: "Órdenes", icon: ClipboardList, color: "#5B4B8A", onClick: () => setNav({ view: "ordenes", campaniaId: null, cultivoId: null }) },
              { label: "Lotes", icon: MapPin, color: "var(--soil-light)", onClick: () => setNav({ view: "campos", campaniaId: null, cultivoId: null, campoId: null }) },
              { label: "Historial", icon: History, color: "var(--frost)", onClick: () => setNav({ view: "historial", campaniaId: null, cultivoId: null }) },
              { label: "Cuaderno", icon: BookOpen, color: "#5C7A4E", onClick: () => setNav({ view: "cuaderno", campaniaId: null, cultivoId: null, loteId: null }) },
              { label: "Papelera", icon: Trash, color: "var(--rust)", onClick: () => setNav({ view: "papelera", campaniaId: null, cultivoId: null }) },
              { label: "Backup", icon: Download, color: "#4E7A7A", onClick: exportarBackupCompleto },
              ...(esAdmin ? [{ label: "Usuarios", icon: Users, color: "var(--soil-light)", onClick: () => setNav({ view: "usuarios", campaniaId: null, cultivoId: null }) }] : []),
            ].map((it) => {
              const Icon = it.icon;
              return (
                <button key={it.label} onClick={() => { it.onClick(); setMenuMovilAbierto(false); }} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "10px 12px", fontSize: 13.5, justifyContent: "flex-start" }}>
                  <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 24, height: 24, borderRadius: "50%", background: it.color }}><Icon size={14} color="#fff" /></span> {it.label}
                </button>
              );
            })}
            <div style={{ borderTop: "1px solid #4C5A40", margin: "4px 0" }} />
            <div style={{ color: "#D8DECB", fontSize: 12.5, padding: "0 4px" }}>{user.email}</div>
            <button onClick={() => signOut(auth)} className="cc-btn" style={{ background: "transparent", border: "1px solid #4C5A40", color: "#D8DECB", padding: "10px 12px", fontSize: 13.5, justifyContent: "flex-start" }}><LogOut size={16} /> Salir</button>
          </div>
        )}
      </header>

      <main className="max-w-6xl mx-auto px-6 py-6">
        <Breadcrumb nav={nav} setNav={setNav} campania={campaniaActual} cultivo={cultivoActual} campo={campoActual} />

        {!puedeEditar && nav.view !== "papelera" && (
          <div className="flex items-center gap-2 mb-4" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "8px 12px", fontSize: 12.5, color: "#7A5A1E" }}>
            <AlertCircle size={16} /> Estás con acceso de <b>solo lectura</b>: podés ver todo, pero no crear ni borrar datos.
          </div>
        )}

        {nav.view === "campanias" && <CampaniasView campanias={campanias} api={campaniasApi} cultivosApi={cultivosApi} cultivos={cultivos} onOpen={(id) => setNav({ view: "cultivos", campaniaId: id, cultivoId: null })} puedeEditar={puedeEditar} />}

        {nav.view === "cultivos" && campaniaActual && (
          <CultivosDeCampania campania={campaniaActual} cultivos={cultivos.filter((c) => c.campaniaId === campaniaActual.id)} api={cultivosApi}
            lotes={lotes} campos={campos} remitosTodos={remitosTodos} remitosSinMigrar={remitosSinMigrar} remitosApiGlobal={remitosApiGlobal} ventasTodas={ventasTodas} ventasPool={ventasPoolTodas} ventasPoolApi={ventasPoolApi} ventasApiGlobal={ventasApiGlobal}
            onOpen={(id) => setNav({ view: "cultivo", campaniaId: campaniaActual.id, cultivoId: id })} puedeEditar={puedeEditar} />
        )}

        {nav.view === "cultivo" && cultivoActual && <CultivoDetail cultivo={cultivoActual} lotes={lotes} lotesApi={lotesApi} cultivosApi={cultivosApi} user={user} stockInsumos={stockInsumos} insumosCompras={insumosCompras} gastosTodos={gastosTodos} remitosTodos={remitosTodos} ordenesTodas={ordenesTodas} campanias={campanias} campos={campos} puedeEditar={puedeEditar} miWorkspaceId={miWorkspaceId} />}

        {nav.view === "campos" && <CamposView campos={campos} api={camposApi} lotesApi={lotesApi} lotes={lotes} onOpen={(id) => setNav({ view: "lotes", campaniaId: null, cultivoId: null, campoId: id })} puedeEditar={puedeEditar} />}

        {nav.view === "lotes" && campoActual && (
          <LotesView campo={campoActual} lotes={campoActual.id === "__sin_campo__" ? lotes.filter((l) => !l.campoId) : lotes.filter((l) => l.campoId === campoActual.id)} api={lotesApi} sinCampo={campoActual.id === "__sin_campo__"} campos={campos} puedeEditar={puedeEditar} />
        )}

        {nav.view === "insumos" && <InsumosView compras={insumosCompras} api={insumosApi} stockInsumos={stockInsumos} user={user} puedeEditar={puedeEditar} puntosStock={puntosStock} puntosStockApi={puntosStockApi} recalcularConsumos={recalcularConsumosDeInsumo} ajustesStockApi={ajustesStockApi} ordenesTodas={ordenesTodas} />}

        {nav.view === "ordenes" && (
          <OrdenesTrabajoView
            campanias={campanias} cultivos={cultivos} lotes={lotes} campos={campos} stockInsumos={stockInsumos} insumosCompras={insumosCompras} gastosTodos={gastosTodos}
            ordenes={ordenesTodas} api={ordenesApi} gastosApiGlobal={gastosApiGlobal} recalcularConsumos={recalcularConsumosDeInsumo}
            user={user} puedeEditar={puedeEditar}
          />
        )}

        {nav.view === "resumen_general" && (
          <ResumenGeneralView campanias={campanias} cultivos={cultivos} gastos={gastosTodos} ventas={ventasTodas} remitos={remitosTodos} lotes={lotes}
            onOpenCultivo={(cultivoId, campaniaId) => setNav({ view: "cultivo", campaniaId, cultivoId })} />
        )}

        {nav.view === "pendientes" && (
          <PendientesView
            remitosTodos={remitosTodos} stockInsumos={stockInsumos} ordenesTodas={ordenesTodas} campanias={campanias} cultivos={cultivos}
            onIrARemitos={(campaniaId) => setNav({ view: "cultivos", campaniaId, cultivoId: null })}
            onIrAInsumos={() => setNav({ view: "insumos", campaniaId: null, cultivoId: null })}
            onIrAOrdenes={() => setNav({ view: "ordenes", campaniaId: null, cultivoId: null })}
            problemas={problemasDatos} onDescartarProblema={descartarProblema} onUnificarInsumo={unificarNombreInsumo} onIrAProblema={irAProblema}
          />
        )}

        {nav.view === "sociedades" && (
          <SociedadesView campanias={campanias} cultivos={cultivos} gastos={gastosTodos}
            onOpenCultivo={(cultivoId, campaniaId) => setNav({ view: "cultivo", campaniaId, cultivoId })} />
        )}

        {nav.view === "historial" && (
          <HistorialView campos={campos} lotes={lotes} cultivos={cultivos} campanias={campanias} remitosTodos={remitosTodos} gastosTodos={gastosTodos} ventasTodas={ventasTodas}
            notas={notasCuaderno} onVerCuaderno={(loteId) => setNav({ view: "cuaderno", campaniaId: null, cultivoId: null, loteId })}
            onOpenCultivo={(cultivoId, campaniaId) => setNav({ view: "cultivo", campaniaId, cultivoId })} />
        )}

        {nav.view === "cuaderno" && (
          <CuadernoView lotes={lotes} campos={campos} notas={notasCuaderno} notasApi={cuadernoApi} user={user} puedeEditar={puedeEditar} loteInicial={nav.loteId || null} />
        )}

        {nav.view === "asistente" && (
          <AsistenteView armarContexto={() => armarContextoAsistente({ campanias, cultivos, lotes, campos, gastosTodos, ventasTodas, remitosTodos, insumosCompras, stockInsumos, ordenesTodas, notas: notasCuaderno })} />
        )}

        {nav.view === "usuarios" && esAdmin && <UsuariosView usuarios={usuariosRaw} miEmail={user.email} />}

        {nav.view === "papelera" && (
          <PapeleraView
            grupos={[
              { titulo: "Campañas", items: campaniasRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: campaniasApi, campo: (x) => x.nombre || x.anio },
              { titulo: "Cultivos", items: cultivosRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: cultivosApi, campo: (x) => x.nombre },
              { titulo: "Campos", items: camposRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: camposApi, campo: (x) => x.nombre },
              { titulo: "Lotes", items: lotesRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: lotesApi, campo: (x) => x.nombre },
              { titulo: "Insumos (compras)", items: insumosComprasRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: insumosApi, campo: (x) => `${x.nombre} — ${fmt(x.litros, 1)} ${abrevUnidad(x.unidad)}` },
              { titulo: "Puntos de stock", items: puntosStockRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: puntosStockApi, campo: (x) => x.nombre },
              { titulo: "Ajustes de stock", items: ajustesStockRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: ajustesStockApi, campo: (x) => `${x.nombre} — ${x.litros >= 0 ? "+" : ""}${fmt(x.litros, 1)} ${abrevUnidad(x.unidad)}` },
              { titulo: "Cuaderno de campo", items: cuadernoRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: cuadernoApi, campo: (x) => `${x.loteNombre || "Lote"} — ${x.fecha || ""}` },
              { titulo: "Gastos", items: gastosRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: gastosApiGlobal, campo: (x) => `${x.origen} — ${fmtUSD(x.monto)}` },
              { titulo: "Ventas", items: ventasRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: ventasApiGlobal, campo: (x) => `${x.origen} — ${fmt(x.toneladas, 2)} tn` },
              { titulo: "Remitos", items: remitosRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: remitosApiGlobal, campo: (x) => `Remito ${x.remito}` },
              { titulo: "Órdenes de trabajo", items: ordenesRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: ordenesApi, campo: (x) => x.detalle || "Orden sin detalle" },
              { titulo: "Ventas por tipo de cultivo", items: ventasPoolRaw.filter((x) => x.eliminado && esDeMiWorkspace(x)), api: ventasPoolApi, campo: (x) => `${x.tipoCultivo} — ${fmt(x.toneladas, 2)} tn` },
            ]}
            puedeEditar={puedeEditar}
          />
        )}
      </main>
    </div>
  );
}

function Breadcrumb({ nav, setNav, campania, cultivo, campo }) {
  if (["campanias", "campos", "insumos", "resumen_general", "papelera", "usuarios", "ordenes", "sociedades", "historial", "pendientes", "cuaderno", "asistente"].includes(nav.view)) return null;
  return (
    <div className="flex items-center gap-1 mb-4" style={{ fontSize: 13, color: "#8A8570" }}>
      {nav.view === "lotes" ? (
        <>
          <button onClick={() => setNav({ view: "campos", campaniaId: null, cultivoId: null, campoId: null })} style={{ color: "var(--frost)", fontWeight: 600 }}>Campos</button>
          {campo && (
            <>
              <ChevronRight size={16} />
              <span style={{ color: "var(--ink)", fontWeight: 600 }}>{campo.nombre}</span>
            </>
          )}
        </>
      ) : (
        <>
          <button onClick={() => setNav({ view: "campanias", campaniaId: null, cultivoId: null })} style={{ color: "var(--frost)", fontWeight: 600 }}>Campañas</button>
          {campania && (
            <>
              <ChevronRight size={16} />
              <button onClick={() => setNav({ view: "cultivos", campaniaId: campania.id, cultivoId: null })} style={{ color: nav.view === "cultivos" ? "var(--ink)" : "var(--frost)", fontWeight: 600 }}>
                {campania.nombre || campania.anio}
              </button>
            </>
          )}
          {cultivo && (
            <>
              <ChevronRight size={16} />
              <span style={{ color: "var(--ink)", fontWeight: 600 }}>{cultivo.nombre}</span>
            </>
          )}
        </>
      )}
    </div>
  );
}

function EmptyState({ icon: Icon, title, text }) {
  return (
    <div className="cc-card flex flex-col items-center text-center py-16 px-6">
      <Icon size={32} color="var(--gold)" style={{ marginBottom: 10 }} />
      <div className="cc-h" style={{ fontSize: 17, fontWeight: 600 }}>{title}</div>
      <div style={{ color: "#8A8570", fontSize: 13, maxWidth: 380, marginTop: 4 }}>{text}</div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Campañas                                                            */
/* ------------------------------------------------------------------ */
function CampaniasView({ campanias, api, cultivosApi, cultivos, onOpen, puedeEditar = true }) {
  const [anio, setAnio] = useState(new Date().getFullYear());
  const [nombre, setNombre] = useState("");

  const crear = () => {
    if (!anio || Number(anio) < 1900 || Number(anio) > 2100) { alert("Ingresá un año válido."); return; }
    api.add({ anio: Number(anio), nombre: nombre.trim() || `Campaña ${anio}` }); setNombre("");
  };
  const eliminar = (id) => {
    if (!confirm("Esta campaña y todos sus cultivos se moverán a la papelera (se puede restaurar después). ¿Continuar?")) return;
    api.remove(id);
    cultivos.filter((cu) => cu.campaniaId === id).forEach((cu) => cultivosApi.remove(cu.id));
  };

  return (
    <div className="space-y-5">
      {puedeEditar && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 10 }}>Nueva campaña</div>
          <div className="flex gap-3 flex-wrap items-end">
            <div style={{ width: 140 }}><label style={{ fontSize: 12, color: "#8A8570" }}>Año</label><input className="cc-input" type="number" value={anio} onChange={(e) => setAnio(e.target.value)} /></div>
            <div style={{ flex: 1, minWidth: 180 }}><label style={{ fontSize: 12, color: "#8A8570" }}>Nombre (opcional)</label><input className="cc-input" value={nombre} onChange={(e) => setNombre(e.target.value)} placeholder={`Campaña ${anio}`} /></div>
            <button className="cc-btn cc-btn-primary" onClick={crear}><Plus size={18} /> Crear</button>
          </div>
        </div>
      )}

      {campanias.length === 0 ? (
        <EmptyState icon={Sprout} title="No hay campañas todavía" text="Creá tu primera campaña (por ejemplo, por año) y luego agregale los cultivos que sembraste." />
      ) : (
        <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fill, minmax(240px, 1fr))" }}>
          {[...campanias].sort((a, b) => b.anio - a.anio).map((c) => {
            const nCultivos = cultivos.filter((cu) => cu.campaniaId === c.id).length;
            return (
              <div key={c.id} className="cc-card p-4 cursor-pointer" onClick={() => onOpen(c.id)}>
                <div className="flex items-start justify-between">
                  <div>
                    <div className="cc-h" style={{ fontSize: 18, fontWeight: 600 }}>{c.nombre || c.anio}</div>
                    <div style={{ fontSize: 12, color: "#8A8570" }}>{nCultivos} cultivo{nCultivos !== 1 ? "s" : ""}</div>
                  </div>
                  {puedeEditar && <button onClick={(e) => { e.stopPropagation(); eliminar(c.id); }}><Trash2 size={17} color="var(--rust)" /></button>}
                </div>
                <div className="flex items-center gap-1 mt-3" style={{ color: "var(--frost)", fontSize: 12.5, fontWeight: 600 }}>Ver cultivos <ChevronRight size={16} /></div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Cultivos de una campaña                                             */
/* ------------------------------------------------------------------ */
function CultivosDeCampania({ campania, cultivos, api, onOpen, puedeEditar = true, lotes = [], campos = [], remitosTodos = [], remitosSinMigrar = [], remitosApiGlobal, ventasTodas = [], ventasPool = [], ventasPoolApi, ventasApiGlobal }) {
  const [categoria, setCategoria] = useState("verano");
  const [nombre, setNombre] = useState(OPCIONES_CULTIVO[0].nombre);
  const [nombreCustom, setNombreCustom] = useState("");
  const [enSociedad, setEnSociedad] = useState(false);
  const [socios, setSocios] = useState("");
  const [busquedaCultivo, setBusquedaCultivo] = useState("");
  const opcionesDeCategoria = OPCIONES_CULTIVO.filter((o) => o.categoria === categoria);
  const sociosSugeridos = Array.from(new Set(cultivos.map((c) => c.socios).filter(Boolean)));

  // Grupos de cosecha y ventas: tipo de cultivo + propio/sociedad. Los cultivos en sociedad llevan sus kilos
  // y sus ventas aparte de los propios, y cada sociedad (según con quién) es un grupo distinto.
  const gruposDisponibles = Array.from(new Map(cultivos.map((cv) => {
    const tipo = cv.tipo || cv.nombre;
    const clave = claveSociedadDe(cv);
    return [`${tipo}||${clave}`, { key: `${tipo}||${clave}`, tipo, clave, categoria: cv.categoria, enSociedad: !!cv.enSociedad, socios: cv.enSociedad ? (cv.socios || "").trim() : "" }];
  })).values()).sort((a, b) => (a.categoria !== b.categoria ? (a.categoria === "verano" ? -1 : 1) : a.tipo !== b.tipo ? a.tipo.localeCompare(b.tipo) : a.clave.localeCompare(b.clave)));
  const [grupoSeleccionado, setGrupoSeleccionado] = useState("");
  const grupoActivo = gruposDisponibles.find((g) => g.key === grupoSeleccionado) || gruposDisponibles[0] || null;
  const tipoActivo = grupoActivo ? grupoActivo.tipo : "";
  const claveActiva = grupoActivo ? grupoActivo.clave : "";
  const etiquetaDe = (g) => (g.enSociedad ? `${g.tipo} · Sociedad${g.socios ? `: ${g.socios}` : ""}` : g.tipo);

  const cultivosDelTipoActivo = grupoActivo ? cultivos.filter((cv) => (cv.tipo || cv.nombre) === tipoActivo && claveSociedadDe(cv) === claveActiva) : [];
  const idsDelTipoActivo = new Set(cultivosDelTipoActivo.map((cv) => cv.id));
  const remitosSinMigrarDelTipo = remitosSinMigrar.filter((r) => idsDelTipoActivo.has(r.cultivoId));

  // A qué grupo pertenece un remito: el del cultivo dueño de su lote (así también quedan bien los remitos
  // cargados antes de separar las sociedades); si no se encuentra, el que quedó guardado.
  const claveDeRemito = (r) => {
    const ids = r.loteIds && r.loteIds.length ? r.loteIds : (r.loteId ? [r.loteId] : []);
    const cv = cultivos.find((x) => (x.tipo || x.nombre) === r.tipoCultivo && (x.loteIds || []).some((id) => ids.includes(id)));
    if (cv) return claveSociedadDe(cv);
    return r.sociedadClave || "";
  };
  const remitosDelTipoActivo = remitosTodos.filter((r) => r.campaniaId === campania.id && r.tipoCultivo === tipoActivo && claveDeRemito(r) === claveActiva);
  const clavePoolDoc = (v) => {
    const venta = ventasTodas.find((x) => x.id === (v.ventaIds || [])[0]);
    const cv = venta ? cultivos.find((x) => x.id === venta.cultivoId) : null;
    if (cv) return claveSociedadDe(cv);
    return v.sociedadClave || "";
  };
  const ventasPoolDelGrupo = ventasPool.filter((v) => v.campaniaId === campania.id && v.tipoCultivo === tipoActivo && clavePoolDoc(v) === claveActiva);

  const grupoCosecha = (() => {
    if (!grupoActivo || !cultivosDelTipoActivo.length) return null;
    const cultivosConSuperficie = cultivosDelTipoActivo.map((cv) => ({
      id: cv.id, nombre: cv.nombre,
      superficie: lotes.filter((l) => (cv.loteIds || []).includes(l.id)).reduce((s, l) => s + Number(l.hectareas || 0), 0),
    }));
    const cultivoIds = cultivosConSuperficie.map((cv) => cv.id);
    const superficieTotal = cultivosConSuperficie.reduce((s, cv) => s + cv.superficie, 0);
    const cosechadoKg = remitosDelTipoActivo.reduce((s, r) => s + Number(r.kgSL || 0), 0);
    const vendidoTon = ventasTodas.filter((v) => cultivoIds.includes(v.cultivoId)).reduce((s, v) => s + Number(v.toneladas || 0), 0);
    const cosechadoTon = cosechadoKg / 1000;
    return {
      campaniaId: campania.id, tipoCultivo: tipoActivo, categoria: grupoActivo.categoria, sociedadClave: claveActiva, etiqueta: etiquetaDe(grupoActivo),
      campaniaNombre: campania.nombre || campania.anio, cultivos: cultivosConSuperficie,
      superficieTotal, cosechadoTon, vendidoTon, restanteTon: cosechadoTon - vendidoTon,
    };
  })();

  const crear = () => {
    const opcion = OPCIONES_CULTIVO.find((o) => o.nombre === nombre) || OPCIONES_CULTIVO[0];
    api.add({ campaniaId: campania.id, categoria: opcion.categoria, tipo: opcion.tipo, nombre: nombreCustom.trim() || opcion.nombre, enSociedad, socios: enSociedad ? socios.trim() : "" });
    setNombreCustom(""); setEnSociedad(false); setSocios("");
  };
  const eliminar = (id) => { if (confirm("Este cultivo se moverá a la papelera (se puede restaurar después). ¿Continuar?")) api.remove(id); };

  const sinTildes = (s) => (s || "").toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  const textoBuscado = sinTildes(busquedaCultivo.trim());
  const cultivosFiltrados = textoBuscado
    ? cultivos.filter((cv) => [cv.nombre, cv.tipo, cv.categoria, cv.enSociedad ? `sociedad ${cv.socios || ""}` : ""].some((v) => sinTildes(v).includes(textoBuscado)))
    : cultivos;

  return (
    <div className="space-y-5">
      {puedeEditar && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 10 }}>Agregar cultivo a {campania.nombre || campania.anio}</div>
          <div className="flex gap-3 flex-wrap items-end">
            <div style={{ width: 160 }}>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Categoría</label>
              <select className="cc-input" value={categoria} onChange={(e) => { setCategoria(e.target.value); setNombre(OPCIONES_CULTIVO.find((o) => o.categoria === e.target.value).nombre); }}>
                <option value="verano">Verano</option><option value="invierno">Invierno</option>
              </select>
            </div>
            <div style={{ width: 200 }}>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Cultivo</label>
              <select className="cc-input" value={nombre} onChange={(e) => setNombre(e.target.value)}>{opcionesDeCategoria.map((o) => <option key={o.nombre} value={o.nombre}>{o.nombre}</option>)}</select>
            </div>
            <button className="cc-btn cc-btn-primary" onClick={crear}><Plus size={18} /> Agregar</button>
          </div>
          <div style={{ marginTop: 12, maxWidth: 320 }}>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Nombre para este cultivo (opcional)</label>
            <input className="cc-input" value={nombreCustom} onChange={(e) => setNombreCustom(e.target.value)} placeholder={`Ej: ${nombre} Norte, ${nombre} Hotel...`} />
            <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 4 }}>Si lo dejás vacío, se usa "{nombre}". Útil si vas a tener más de un lote de {nombre} en la misma campaña.</div>
          </div>
          <div style={{ marginTop: 12 }}>
            <label style={{ fontSize: 12, color: "#8A8570" }}>¿Este cultivo es en sociedad?</label>
            <div className="flex gap-1">
              <button type="button" onClick={() => setEnSociedad(false)} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: !enSociedad ? "var(--soil)" : "#fff", color: !enSociedad ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>No, es individual</button>
              <button type="button" onClick={() => setEnSociedad(true)} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: enSociedad ? "var(--gold)" : "#fff", color: enSociedad ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Sí, en sociedad</button>
            </div>
            {enSociedad && (
              <div style={{ marginTop: 8, maxWidth: 320 }}>
                <label style={{ fontSize: 12, color: "#8A8570" }}>¿Con quién? (socio o socios)</label>
                <input className="cc-input" list="socios-cultivo" value={socios} onChange={(e) => setSocios(e.target.value)} placeholder="Ej: Juan Pérez, Hermanos Frache SRL" />
                <datalist id="socios-cultivo">{sociosSugeridos.map((s) => <option key={s} value={s} />)}</datalist>
              </div>
            )}
          </div>
        </div>
      )}

      {gruposDisponibles.length > 0 && (
        <div>
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 4 }}>Cosecha y ventas</div>
          <div style={{ fontSize: 12.5, color: "#8A8570", marginBottom: 8 }}>Elegí un cultivo para ver cuánto se cosechó, cuánto se vendió, y repartir las ventas entre los cultivos de ese grupo según su superficie. Los cultivos en sociedad llevan sus kilos y sus ventas aparte de los propios.</div>
          <div className="flex flex-wrap gap-2 mb-3">
            {gruposDisponibles.map((g) => {
              const activo = grupoActivo && grupoActivo.key === g.key;
              return (
                <button key={g.key} onClick={() => setGrupoSeleccionado(g.key)} className="cc-btn" style={{ padding: "7px 12px", fontSize: 12.5, background: activo ? (g.enSociedad ? "#5B4B8A" : g.categoria === "verano" ? "var(--gold)" : "var(--frost)") : "#fff", color: activo ? "#fff" : "var(--ink)", border: `1px solid ${g.enSociedad ? "#5B4B8A" : "var(--line)"}` }}>
                  {g.enSociedad ? <Users size={14} /> : g.categoria === "verano" ? <Sun size={14} /> : <Snowflake size={14} />} {etiquetaDe(g)}
                </button>
              );
            })}
          </div>
          {grupoCosecha && (
            <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(360px,1fr))", alignItems: "start" }}>
              <RemitosCampaniaSection campaniaId={campania.id} tipoCultivo={tipoActivo} categoria={grupoCosecha.categoria} sociedadClave={claveActiva} etiqueta={grupoCosecha.etiqueta} cultivosDelTipo={cultivosDelTipoActivo}
                lotes={lotes} campos={campos} remitos={remitosDelTipoActivo} remitosSinMigrar={remitosSinMigrarDelTipo} remitosApiGlobal={remitosApiGlobal} puedeEditar={puedeEditar} />
              <CosechaVentaCard grupo={grupoCosecha} ventasPool={ventasPoolDelGrupo}
                ventasPoolApi={ventasPoolApi} ventasApiGlobal={ventasApiGlobal} puedeEditar={puedeEditar} />
            </div>
          )}
        </div>
      )}

      {cultivos.length === 0 ? (
        <EmptyState icon={Sprout} title="Todavía no hay cultivos en esta campaña" text="Agregá los cultivos sembrados (ej: Soja, Trigo) para empezar a cargar sus gastos e ingresos." />
      ) : (
        <>
        {cultivos.length > 3 && (
          <div style={{ position: "relative", maxWidth: 380 }}>
            <Search size={16} color="#8A8570" style={{ position: "absolute", left: 12, top: "50%", transform: "translateY(-50%)", pointerEvents: "none" }} />
            <input
              className="cc-input" style={{ paddingLeft: 36, paddingRight: 36 }} value={busquedaCultivo} onChange={(e) => setBusquedaCultivo(e.target.value)}
              onKeyDown={(e) => { if (e.key === "Enter" && cultivosFiltrados.length === 1) onOpen(cultivosFiltrados[0].id); if (e.key === "Escape") setBusquedaCultivo(""); }}
              placeholder="Buscar cultivo (ej: Roble, Goñi, sociedad)..."
            />
            {busquedaCultivo && <button onClick={() => setBusquedaCultivo("")} title="Borrar búsqueda" style={{ position: "absolute", right: 10, top: "50%", transform: "translateY(-50%)", background: "transparent", border: "none", padding: 0, cursor: "pointer" }}><X size={16} color="#8A8570" /></button>}
          </div>
        )}
        {textoBuscado && (
          <div style={{ fontSize: 12.5, color: "#8A8570" }}>
            {cultivosFiltrados.length === 0 ? "Ningún cultivo coincide con la búsqueda." : `${cultivosFiltrados.length} de ${cultivos.length} cultivos${cultivosFiltrados.length === 1 ? " · tocá Enter para abrirlo" : ""}`}
          </div>
        )}
        <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fill, minmax(220px, 1fr))" }}>
          {cultivosFiltrados.map((c) => (
            <div key={c.id} className="cc-card p-4 cursor-pointer" onClick={() => onOpen(c.id)}>
              <div className="flex items-start justify-between">
                <div>
                  <div className="cc-h" style={{ fontSize: 17, fontWeight: 600 }}>{c.nombre}</div>
                  <div className="flex items-center gap-1 flex-wrap" style={{ marginTop: 2 }}>
                    <span className="cc-chip" style={{ background: CAT_COLOR[c.categoria] + "22", color: CAT_COLOR[c.categoria] }}>{c.categoria === "verano" ? "Verano" : "Invierno"}</span>
                    {c.enSociedad && <span className="cc-chip" style={{ background: "#EDE7F6", color: "#5B4B8A" }}>Sociedad{c.socios ? `: ${c.socios}` : ""}</span>}
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  {c.categoria === "verano" ? <Sun color="var(--gold)" size={21} /> : <Snowflake color="var(--frost)" size={21} />}
                  {puedeEditar && <button onClick={(e) => { e.stopPropagation(); eliminar(c.id); }}><Trash2 size={16} color="var(--rust)" /></button>}
                </div>
              </div>
              <div className="flex items-center gap-1 mt-3" style={{ color: "var(--frost)", fontSize: 12.5, fontWeight: 600 }}>Gastos e ingresos <ChevronRight size={16} /></div>
            </div>
          ))}
        </div>
        </>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Detalle de un cultivo: Resumen / Gastos / Ventas / Remitos          */
/* ------------------------------------------------------------------ */
function CultivoDetail({ cultivo, lotes, lotesApi, cultivosApi, user, stockInsumos, insumosCompras, gastosTodos, remitosTodos = [], ordenesTodas = [], campanias = [], campos, puedeEditar = true, miWorkspaceId }) {
  const [tab, setTab] = useState("resumen");
  const campaniaDelCultivo = campanias.find((x) => x.id === cultivo.campaniaId);
  const campaniaNombre = campaniaDelCultivo ? (campaniaDelCultivo.nombre || campaniaDelCultivo.anio) : "";
  const [gastos, setGastos] = useState([]);
  const [ventas, setVentas] = useState([]);

  useEffect(() => {
    const q1 = query(collection(db, "gastos"), where("cultivoId", "==", cultivo.id));
    const q2 = query(collection(db, "ventas"), where("cultivoId", "==", cultivo.id));
    const u1 = onSnapshot(q1, (s) => setGastos(s.docs.map((d) => ({ id: d.id, ...d.data() })).filter((x) => !x.eliminado)));
    const u2 = onSnapshot(q2, (s) => setVentas(s.docs.map((d) => ({ id: d.id, ...d.data() })).filter((x) => !x.eliminado)));
    return () => { u1(); u2(); };
  }, [cultivo.id]);

  const gastosApi = {
    add: (d) => addDoc(collection(db, "gastos"), { ...d, workspaceId: miWorkspaceId, creadoPor: user.email, creadoEn: new Date().toISOString() }),
    update: (id, d) => updateDoc(doc(db, "gastos", id), { ...d, modificadoPor: user.email, modificadoEn: new Date().toISOString() }),
    remove: (id) => updateDoc(doc(db, "gastos", id), { eliminado: true, eliminadoEn: new Date().toISOString(), eliminadoPor: user.email }),
  };

  // Los remitos ya no se cargan adentro del cultivo: se cargan una sola vez por tipo de
  // cultivo en la pantalla de la Campaña, y acá se calcula qué parte le toca a este cultivo puntual
  // (según de qué lote/es salió cada remito).
  const remitosDeLaCampania = remitosTodos.filter((r) => r.campaniaId === cultivo.campaniaId);
  const remitos = remitosDeCultivo(remitosDeLaCampania, cultivo, lotes);

  const totalGastos = gastos.reduce((s, g) => s + Number(g.monto || 0), 0);
  const totalIngresos = ventas.reduce((s, v) => s + Number(v.toneladas || 0) * Number(v.dolaresPorTonelada || 0), 0);
  const totalToneladasVentas = ventas.reduce((s, v) => s + Number(v.toneladas || 0), 0);
  const totalKgSL = remitos.reduce((s, r) => s + Number(r.kgAtribuido || 0), 0);
  const totalTonRemitos = totalKgSL / 1000;

  const loteIds = cultivo.loteIds || [];
  const superficie = lotes.filter((l) => loteIds.includes(l.id)).reduce((s, l) => s + Number(l.hectareas || 0), 0);
  const costoPorHa = superficie ? totalGastos / superficie : null;
  const ingresoPorHa = superficie ? totalIngresos / superficie : null;
  const balancePorHa = costoPorHa !== null && ingresoPorHa !== null ? ingresoPorHa - costoPorHa : null;
  const precioPromedioVenta = totalToneladasVentas ? totalIngresos / totalToneladasVentas : null;
  const rindeEquilibrio = costoPorHa !== null && precioPromedioVenta ? costoPorHa / precioPromedioVenta : null;
  const rendimientoReal = superficie && totalTonRemitos ? totalTonRemitos / superficie : null;

  const TABS = [
    { id: "resumen", label: "Resumen", icon: TrendingUp, color: "var(--frost)" },
    { id: "lotes", label: "Lotes", icon: MapPin, color: "var(--gold)" },
    { id: "gastos", label: "Gastos", icon: Receipt, color: "var(--rust)" },
    { id: "ventas", label: "Ingresos · Ventas", icon: DollarSign, color: "var(--soil-light)" },
    { id: "remitos", label: "Ingresos · Remitos", icon: Truck, color: "var(--soil-light)" },
  ];

  return (
    <div>
      <div className="flex gap-1 mb-4 flex-wrap">
        {TABS.map((t) => {
          const Icon = t.icon; const active = tab === t.id;
          return (
            <button key={t.id} onClick={() => setTab(t.id)} className="cc-sub" style={{ background: active ? "var(--panel)" : "transparent", color: active ? "var(--soil)" : "#8A8570", border: active ? "1px solid var(--line)" : "1px solid transparent", borderBottom: active ? "1px solid var(--panel)" : "none" }}>
              <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 24, height: 24, borderRadius: "50%", background: active ? t.color : t.color + "22" }}>
                <Icon size={14} color={active ? "#fff" : t.color} />
              </span>
              {t.label}
            </button>
          );
        })}
      </div>

      {tab === "resumen" && (
        <div className="space-y-4">
          <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(200px,1fr))" }}>
            <StatCard label="Superficie" value={`${fmt(superficie, 1)} ha`} icon={MapPin} color="var(--frost)" />
            <StatCard label="Total gastos" value={fmtUSD(totalGastos)} icon={Receipt} color="var(--rust)" />
            <StatCard label="Total ingresos (ventas)" value={fmtUSD(totalIngresos)} icon={DollarSign} color="var(--soil-light)" />
            <StatCard label="Margen" value={fmtUSD(totalIngresos - totalGastos)} icon={totalIngresos - totalGastos >= 0 ? TrendingUp : TrendingDown} color={totalIngresos - totalGastos >= 0 ? "var(--soil-light)" : "var(--rust)"} />
          </div>

          <PresupuestoCard cultivo={cultivo} cultivosApi={cultivosApi} totalGastos={totalGastos} />
          <SociedadCard cultivo={cultivo} cultivosApi={cultivosApi} />

          {!superficie ? (
            <div className="flex items-start gap-2" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "10px 12px" }}>
              <AlertCircle size={16} color="#7A5A1E" style={{ marginTop: 1, flexShrink: 0 }} />
              <div style={{ fontSize: 13, color: "#7A5A1E" }}>Todavía no asociaste lotes a este cultivo — andá a la pestaña "Lotes" para cargar la superficie y ver los indicadores por hectárea.</div>
            </div>
          ) : (
            <div className="cc-card p-4">
              <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Indicadores por hectárea</div>
              <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(180px,1fr))" }}>
                <MiniStat label="Gasto / ha" value={fmtUSD(costoPorHa)} />
                <MiniStat label="Ingreso / ha" value={fmtUSD(ingresoPorHa)} />
                <MiniStat label="Balance / ha" value={fmtUSD(balancePorHa)} />
                <MiniStat label="Precio prom. venta" value={precioPromedioVenta ? fmtUSD(precioPromedioVenta) + "/tn" : "-"} />
                <MiniStat label="Rendimiento real" value={rendimientoReal !== null ? `${fmt(rendimientoReal, 2)} tn/ha` : "-"} sub={rendimientoReal !== null ? `${fmt(rendimientoReal * 1000, 0)} kg/ha` : "Cargá remitos para calcularlo"} />
                <MiniStat label="Rinde de equilibrio" value={rindeEquilibrio !== null ? `${fmt(rindeEquilibrio, 2)} tn/ha` : "-"} />
              </div>
              {rindeEquilibrio === null && <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 6 }}>Cargá al menos una venta para calcular el rinde de equilibrio.</div>}
              {rendimientoReal !== null && rindeEquilibrio !== null && (
                <div style={{ fontSize: 11.5, color: rendimientoReal >= rindeEquilibrio ? "var(--soil-light)" : "var(--rust)", marginTop: 6, fontWeight: 600 }}>
                  {rendimientoReal >= rindeEquilibrio
                    ? `Vas ${fmt(rendimientoReal - rindeEquilibrio, 2)} tn/ha por encima del rinde de equilibrio.`
                    : `Vas ${fmt(rindeEquilibrio - rendimientoReal, 2)} tn/ha por debajo del rinde de equilibrio.`}
                </div>
              )}
            </div>
          )}

          <div className="cc-card p-4">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Gastos por tipo</div>
            {gastos.length === 0 ? (
              <div style={{ fontSize: 13, color: "#8A8570" }}>Todavía no hay gastos cargados en este cultivo.</div>
            ) : (
              <div className="space-y-3">
                {Object.entries(
                  gastos.reduce((acc, g) => {
                    const cat = catGasto(g);
                    acc[cat] = (acc[cat] || 0) + Number(g.monto || 0);
                    return acc;
                  }, {})
                )
                  .sort((a, b) => b[1] - a[1])
                  .map(([cat, monto]) => {
                    const pct = totalGastos ? (monto / totalGastos) * 100 : 0;
                    const color = GASTO_CAT_COLOR[cat] || GASTO_CAT_COLOR.Otro;
                    return (
                      <div key={cat}>
                        <div className="flex items-center justify-between" style={{ fontSize: 13 }}>
                          <span style={{ fontWeight: 600, color: "#5A5647" }}>{cat}</span>
                          <span className="cc-mono">{fmtUSD(monto)} <span style={{ color: "#8A8570" }}>({fmt(pct, 1)}%)</span></span>
                        </div>
                        <div style={{ background: "#EEEADA", borderRadius: 99, height: 8, marginTop: 4, overflow: "hidden" }}>
                          <div style={{ width: `${Math.min(pct, 100)}%`, background: color, height: "100%", borderRadius: 99 }} />
                        </div>
                      </div>
                    );
                  })}
              </div>
            )}
          </div>

          <div className="cc-card p-4">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Aporte por socio</div>
            {gastos.length === 0 ? (
              <div style={{ fontSize: 13, color: "#8A8570" }}>Todavía no hay gastos cargados en este cultivo.</div>
            ) : (
              <div className="space-y-3">
                {Object.entries(
                  gastos.reduce((acc, g) => {
                    const socio = g.socio && g.socio.trim() ? g.socio.trim() : "Sin asignar";
                    acc[socio] = (acc[socio] || 0) + Number(g.monto || 0);
                    return acc;
                  }, {})
                )
                  .sort((a, b) => b[1] - a[1])
                  .map(([socio, monto]) => {
                    const pct = totalGastos ? (monto / totalGastos) * 100 : 0;
                    const color = colorPorTexto(socio);
                    return (
                      <div key={socio}>
                        <div className="flex items-center justify-between" style={{ fontSize: 13 }}>
                          <span style={{ fontWeight: 600, color: socio === "Sin asignar" ? "#8A8570" : "#5A5647" }}>{socio}</span>
                          <span className="cc-mono">{fmtUSD(monto)} <span style={{ color: "#8A8570" }}>({fmt(pct, 1)}%)</span></span>
                        </div>
                        <div style={{ background: "#EEEADA", borderRadius: 99, height: 8, marginTop: 4, overflow: "hidden" }}>
                          <div style={{ width: `${Math.min(pct, 100)}%`, background: color, height: "100%", borderRadius: 99 }} />
                        </div>
                      </div>
                    );
                  })}
              </div>
            )}
          </div>

          <div className="cc-card p-4">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Conciliación de toneladas</div>
            <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(180px,1fr))" }}>
              <MiniStat label="Toneladas (ventas)" value={`${fmt(totalToneladasVentas, 2)} tn`} />
              <MiniStat label="Kg SL acumulados (remitos)" value={`${fmt(totalKgSL, 0)} kg`} />
              <MiniStat label="Equivalente en toneladas" value={`${fmt(totalTonRemitos, 2)} tn`} />
            </div>
            <div className="flex items-center gap-2 mt-3" style={{ fontSize: 13 }}>
              {Math.abs(totalTonRemitos - totalToneladasVentas) < 0.05 && totalToneladasVentas > 0 ? (
                <><CheckCircle2 size={18} color="var(--soil-light)" /><span style={{ color: "var(--soil-light)" }}>Los remitos coinciden con las toneladas vendidas.</span></>
              ) : (
                <><AlertCircle size={18} color="var(--rust)" /><span style={{ color: "var(--rust)" }}>
                  Diferencia de {fmt(Math.abs(totalTonRemitos - totalToneladasVentas), 2)} tn entre remitos y ventas.
                </span></>
              )}
            </div>
          </div>
        </div>
      )}

      {tab === "lotes" && <CultivoLotesTab cultivo={cultivo} lotes={lotes} lotesApi={lotesApi} cultivosApi={cultivosApi} superficie={superficie} campos={campos} puedeEditar={puedeEditar} />}

      {tab === "gastos" && <GastosTab cultivo={cultivo} gastos={gastos} api={gastosApi} user={user} stockInsumos={stockInsumos} insumosCompras={insumosCompras} gastosTodos={gastosTodos} superficie={superficie} ordenes={ordenesTodas} lotesTodos={lotes} camposTodos={campos} campaniaNombre={campaniaNombre} puedeEditar={puedeEditar} />}
      {tab === "ventas" && <VentasTab cultivo={cultivo} ventas={ventas} />}
      {tab === "remitos" && <RemitosTab cultivo={cultivo} remitos={remitos} totalToneladasVentas={totalToneladasVentas} />}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Lotes asociados a un cultivo                                        */
/* ------------------------------------------------------------------ */
function CultivoLotesTab({ cultivo, lotes, lotesApi, cultivosApi, superficie, campos = [], puedeEditar = true }) {
  const [nombre, setNombre] = useState("");
  const [hectareas, setHectareas] = useState("");
  const [filtroCampo, setFiltroCampo] = useState("todos");
  const loteIds = cultivo.loteIds || [];

  const toggle = async (loteId) => {
    const nuevos = loteIds.includes(loteId) ? loteIds.filter((id) => id !== loteId) : [...loteIds, loteId];
    await cultivosApi.update(cultivo.id, { loteIds: nuevos });
  };

  const agregarNuevoLote = async () => {
    if (!nombre.trim() || !hectareas) { alert("Completá nombre y hectáreas del lote."); return; }
    if (Number(hectareas) <= 0) { alert("Las hectáreas tienen que ser un número mayor a 0."); return; }
    const ref = await lotesApi.add({ nombre: nombre.trim(), hectareas: Number(hectareas) });
    await cultivosApi.update(cultivo.id, { loteIds: [...loteIds, ref.id] });
    setNombre(""); setHectareas("");
  };

  const lotesFiltrados = filtroCampo === "todos" ? lotes : filtroCampo === "__sin_campo__" ? lotes.filter((l) => !l.campoId) : lotes.filter((l) => l.campoId === filtroCampo);
  const gruposOrden = [...campos.map((c) => c.id), "__sin_campo__"];
  const nombreCampo = (id) => (id === "__sin_campo__" ? "Sin campo asignado" : (campos.find((c) => c.id === id)?.nombre || "Campo eliminado"));
  const grupos = {};
  lotesFiltrados.forEach((l) => {
    const key = l.campoId && campos.some((c) => c.id === l.campoId) ? l.campoId : "__sin_campo__";
    if (!grupos[key]) grupos[key] = [];
    grupos[key].push(l);
  });

  return (
    <div className="space-y-5">
      {puedeEditar && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Agregar un lote nuevo y sumarlo a este cultivo</div>
          <div className="flex gap-3 flex-wrap items-end">
            <div style={{ flex: 1, minWidth: 180 }}>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Nombre del lote</label>
              <input className="cc-input" value={nombre} onChange={(e) => setNombre(e.target.value)} placeholder="Ej: Lote 4 - La Loma" />
            </div>
            <div style={{ width: 150 }}>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Hectáreas</label>
              <input className="cc-input" type="number" value={hectareas} onChange={(e) => setHectareas(e.target.value)} placeholder="93" />
            </div>
            <button className="cc-btn cc-btn-primary" onClick={agregarNuevoLote}><Plus size={17} /> Agregar y sumar</button>
          </div>
          <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 6 }}>Se agrega sin campo asignado; podés ordenarlo después desde "Lotes" en el menú superior.</div>
        </div>
      )}

      <div className="cc-card p-4">
        <div className="flex items-center justify-between mb-3 flex-wrap gap-2">
          <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>Lotes de este cultivo</div>
          <div className="cc-mono" style={{ fontSize: 15, fontWeight: 700, color: "var(--frost)" }}>{fmt(superficie, 1)} ha totales</div>
        </div>

        {campos.length > 0 && (
          <div className="mb-3" style={{ maxWidth: 260 }}>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Filtrar por campo</label>
            <select className="cc-input" value={filtroCampo} onChange={(e) => setFiltroCampo(e.target.value)}>
              <option value="todos">Todos los campos</option>
              {campos.map((c) => <option key={c.id} value={c.id}>{c.nombre}</option>)}
              {lotes.some((l) => !l.campoId) && <option value="__sin_campo__">Sin campo asignado</option>}
            </select>
          </div>
        )}

        {lotes.length === 0 ? (
          <div style={{ fontSize: 13, color: "#8A8570" }}>Todavía no hay lotes cargados. Agregá uno arriba.</div>
        ) : lotesFiltrados.length === 0 ? (
          <div style={{ fontSize: 13, color: "#8A8570" }}>No hay lotes en ese campo.</div>
        ) : (
          <div className="space-y-4">
            {gruposOrden.filter((k) => grupos[k]?.length).map((key) => (
              <div key={key}>
                {campos.length > 0 && <div style={{ fontSize: 12, fontWeight: 700, color: "#8A8570", marginBottom: 6, textTransform: "uppercase", letterSpacing: ".03em" }}>{nombreCampo(key)}</div>}
                <div className="flex flex-wrap gap-2">
                  {grupos[key].map((l) => {
                    const sel = loteIds.includes(l.id);
                    return (
                      <button key={l.id} onClick={() => puedeEditar && toggle(l.id)} disabled={!puedeEditar} className="cc-btn"
                        style={{ padding: "8px 12px", fontSize: 13, background: sel ? "var(--soil)" : "#fff", color: sel ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>
                        {sel ? <CheckCircle2 size={16} /> : <MapPin size={16} />} {l.nombre} ({fmt(l.hectareas, 1)} ha)
                      </button>
                    );
                  })}
                </div>
              </div>
            ))}
          </div>
        )}
        <div style={{ fontSize: 12, color: "#8A8570", marginTop: 10 }}>Tocá un lote para sumarlo o sacarlo de este cultivo. Un mismo lote puede pertenecer a distintos cultivos si corresponde (por ejemplo, cambió de campaña).</div>
      </div>
    </div>
  );
}


/* ------------------------------------------------------------------ */
/*  Presupuesto vs. real                                                */
/* ------------------------------------------------------------------ */
function PresupuestoCard({ cultivo, cultivosApi, totalGastos }) {
  const [editando, setEditando] = useState(false);
  const [valor, setValor] = useState(cultivo.presupuesto ?? "");

  const guardar = async () => {
    if (valor && Number(valor) <= 0) { alert("El presupuesto tiene que ser un número mayor a 0."); return; }
    await cultivosApi.update(cultivo.id, { presupuesto: valor ? Number(valor) : null });
    setEditando(false);
  };

  if (!cultivo.presupuesto && !editando) {
    return (
      <div className="cc-card p-4 flex items-center justify-between flex-wrap gap-2">
        <div style={{ fontSize: 13, color: "#8A8570" }}>Todavía no cargaste un presupuesto estimado para este cultivo.</div>
        <button className="cc-btn cc-btn-ghost" onClick={() => setEditando(true)}><Plus size={17} /> Cargar presupuesto</button>
      </div>
    );
  }

  if (editando) {
    return (
      <div className="cc-card p-4">
        <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Presupuesto estimado (U$S)</div>
        <div className="flex gap-2 items-end flex-wrap">
          <div style={{ width: 180 }}><input className="cc-input" type="number" value={valor} onChange={(e) => setValor(e.target.value)} placeholder="Ej: 45000" /></div>
          <button className="cc-btn cc-btn-primary" onClick={guardar}><CheckCircle2 size={17} /> Guardar</button>
          <button className="cc-btn cc-btn-ghost" onClick={() => { setEditando(false); setValor(cultivo.presupuesto ?? ""); }}><X size={17} /> Cancelar</button>
        </div>
      </div>
    );
  }

  const pct = cultivo.presupuesto ? (totalGastos / cultivo.presupuesto) * 100 : 0;
  const color = pct >= 100 ? "var(--rust)" : pct >= 80 ? "var(--gold)" : "var(--soil-light)";

  return (
    <div className="cc-card p-4">
      <div className="flex items-center justify-between mb-2 flex-wrap gap-2">
        <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>Presupuesto vs. real</div>
        <button style={{ fontSize: 12, color: "var(--frost)" }} onClick={() => setEditando(true)}>Editar</button>
      </div>
      <div className="flex items-center justify-between" style={{ fontSize: 13 }}>
        <span className="cc-mono">{fmtUSD(totalGastos)} gastado</span>
        <span className="cc-mono" style={{ color: "#8A8570" }}>de {fmtUSD(cultivo.presupuesto)} ({fmt(pct, 0)}%)</span>
      </div>
      <div style={{ background: "#EEEADA", borderRadius: 99, height: 10, marginTop: 6, overflow: "hidden" }}>
        <div style={{ width: `${Math.min(pct, 100)}%`, background: color, height: "100%", borderRadius: 99 }} />
      </div>
      {pct >= 100 && <div style={{ fontSize: 12, color: "var(--rust)", marginTop: 6 }}>Ya superaste el presupuesto estimado.</div>}
      {pct >= 80 && pct < 100 && <div style={{ fontSize: 12, color: "#7A5A1E", marginTop: 6 }}>Te estás acercando al presupuesto estimado.</div>}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Sociedad del cultivo (individual o compartido con otro/s socio/s)  */
/* ------------------------------------------------------------------ */
function SociedadCard({ cultivo, cultivosApi }) {
  const [editando, setEditando] = useState(false);
  const [enSociedad, setEnSociedad] = useState(!!cultivo.enSociedad);
  const [socios, setSocios] = useState(cultivo.socios || "");

  const guardar = async () => {
    if (enSociedad && !socios.trim()) { alert("Ingresá el nombre del socio o socios."); return; }
    await cultivosApi.update(cultivo.id, { enSociedad, socios: enSociedad ? socios.trim() : "" });
    setEditando(false);
  };
  const cancelar = () => { setEditando(false); setEnSociedad(!!cultivo.enSociedad); setSocios(cultivo.socios || ""); };

  if (!editando) {
    return (
      <div className="cc-card p-4 flex items-center justify-between flex-wrap gap-2">
        <div style={{ fontSize: 13 }}>
          {cultivo.enSociedad ? (
            <span><b>En sociedad</b> con: {cultivo.socios || "sin especificar"}</span>
          ) : (
            <span style={{ color: "#8A8570" }}>Cultivo individual (no está en sociedad)</span>
          )}
        </div>
        <button className="cc-btn cc-btn-ghost" onClick={() => setEditando(true)}><Pencil size={16} /> Editar</button>
      </div>
    );
  }

  return (
    <div className="cc-card p-4">
      <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>¿Este cultivo es en sociedad?</div>
      <div className="flex gap-1 mb-3">
        <button type="button" onClick={() => setEnSociedad(false)} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: !enSociedad ? "var(--soil)" : "#fff", color: !enSociedad ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>No, es individual</button>
        <button type="button" onClick={() => setEnSociedad(true)} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: enSociedad ? "var(--gold)" : "#fff", color: enSociedad ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Sí, en sociedad</button>
      </div>
      {enSociedad && (
        <div style={{ maxWidth: 320, marginBottom: 12 }}>
          <label style={{ fontSize: 12, color: "#8A8570" }}>¿Con quién? (socio o socios)</label>
          <input className="cc-input" value={socios} onChange={(e) => setSocios(e.target.value)} placeholder="Ej: Juan Pérez, Hermanos Frache SRL" />
        </div>
      )}
      <div className="flex gap-2">
        <button className="cc-btn cc-btn-primary" onClick={guardar}><CheckCircle2 size={17} /> Guardar</button>
        <button className="cc-btn cc-btn-ghost" onClick={cancelar}><X size={17} /> Cancelar</button>
      </div>
    </div>
  );
}

function StatCard({ label, value, icon: Icon, color }) {
  return (
    <div className="cc-card p-4 flex items-center gap-3">
      <div style={{ background: color + "1A", borderRadius: "50%", width: 38, height: 38, display: "flex", alignItems: "center", justifyContent: "center" }}><Icon size={19} color={color} /></div>
      <div><div style={{ fontSize: 11, color: "#8A8570", textTransform: "uppercase", letterSpacing: ".03em" }}>{label}</div><div className="cc-mono" style={{ fontSize: 17, fontWeight: 600 }}>{value}</div></div>
    </div>
  );
}
function MiniStat({ label, value, sub }) {
  return <div><div style={{ fontSize: 10.5, color: "#8A8570", textTransform: "uppercase", letterSpacing: ".03em" }}>{label}</div><div className="cc-mono" style={{ fontSize: 15, fontWeight: 500 }}>{value}</div>{sub && <div style={{ fontSize: 10.5, color: "#8A8570" }}>{sub}</div>}</div>;
}

/* ------------------------------------------------------------------ */
/*  Gastos                                                               */
/* ------------------------------------------------------------------ */
const emptyGasto = (email) => ({ origen: "", monto: "", detalle: "", fecha: "", usuario: email, categoriaGasto: "Servicio", socio: "" });

function GastosTab({ cultivo, gastos, api, user, stockInsumos, insumosCompras, gastosTodos, superficie, ordenes = [], lotesTodos = [], camposTodos = [], campaniaNombre = "", puedeEditar = true }) {
  const [form, setForm] = useState(emptyGasto(user.email));
  const [editId, setEditId] = useState(null);
  const [tipo, setTipo] = useState("general"); // "general" | "insumo"
  const [insumoSel, setInsumoSel] = useState("");
  const [litrosUsados, setLitrosUsados] = useState("");
  const [archivos, setArchivos] = useState([]);
  const [previews, setPreviews] = useState([]);
  const [subiendo, setSubiendo] = useState(false);
  const [extrayendo, setExtrayendo] = useState(false);
  const [grabando, setGrabando] = useState(false);
  const [transcripcion, setTranscripcion] = useState("");
  const [interpretando, setInterpretando] = useState(false);
  const [error, setError] = useState("");
  const recRef = useRef(null);
  const set = (k, v) => setForm({ ...form, [k]: v });
  const [busqueda, setBusqueda] = useState("");
  const [filtroCategoria, setFiltroCategoria] = useState("todas");
  const [mensaje, setMensaje] = useState("");
  const avisar = (texto) => { setMensaje(texto); setTimeout(() => setMensaje(""), 2500); };
  const [moneda, setMoneda] = useState("USD");
  const [montoPesos, setMontoPesos] = useState("");
  const [cotizacion, setCotizacion] = useState("");
  const [cotizandoAuto, setCotizandoAuto] = useState(false);
  const [modoMonto, setModoMonto] = useState("total"); // "total" | "porHa"
  const [valorPorHa, setValorPorHa] = useState("");

  useEffect(() => {
    let cancelado = false;
    setCotizandoAuto(true);
    fetch("https://open.er-api.com/v6/latest/USD")
      .then((r) => r.json())
      .then((d) => { if (!cancelado && d?.rates?.UYU) setCotizacion(String(Math.round(d.rates.UYU * 100) / 100)); })
      .catch(() => {})
      .finally(() => { if (!cancelado) setCotizandoAuto(false); });
    return () => { cancelado = true; };
  }, []);

  useEffect(() => {
    if (moneda === "UYU" && montoPesos && numLocal(cotizacion) > 0) {
      setForm((f) => ({ ...f, monto: (numLocal(montoPesos) / numLocal(cotizacion)).toFixed(2) }));
    }
  }, [moneda, montoPesos, cotizacion]);

  // Cuando el modo es "Valor por hectárea", el monto total se recalcula solo (valor/ha × superficie del cultivo)
  useEffect(() => {
    if (modoMonto === "porHa" && valorPorHa && superficie) {
      setForm((f) => ({ ...f, monto: (numLocal(valorPorHa) * superficie).toFixed(2) }));
    }
  }, [modoMonto, valorPorHa, superficie]);

  // Lotes a los que iba dirigida la orden de trabajo de la que salió un gasto (vacío si no vino de una orden)
  const lotesDeGasto = (g) => {
    if (!g.ordenTrabajoId && !g.ordenNumero) return "";
    const orden = ordenes.find((o) => o.id === g.ordenTrabajoId) || ordenes.find((o) => o.numero && o.numero === g.ordenNumero && o.cultivoId === g.cultivoId);
    if (!orden) return "";
    const parte = (orden.reparto || []).find((r) => r.cultivoId === g.cultivoId);
    const idsLotes = parte ? parte.loteIds : (orden.loteIds || []);
    return lotesTodos.filter((l) => idsLotes.includes(l.id)).map((l) => etiquetaLoteDeOrden(orden, l)).join(", ");
  };

  // ---- Vista de gastos: una tarjeta por orden de trabajo (labor primero, después los insumos) + gastos sueltos ----
  const hoyStr = new Date().toISOString().slice(0, 10);
  const gastosVisibles = [...gastos].filter((g) => {
    const q = busqueda.trim().toLowerCase();
    if (filtroCategoria !== "todas" && catGasto(g) !== filtroCategoria) return false;
    if (!q) return true;
    if (g.ordenNumero && q.replace("n°", "").replace("orden", "").trim() === String(g.ordenNumero)) return true;
    return [g.origen, g.detalle, g.usuario, lotesDeGasto(g)].some((v) => (v || "").toLowerCase().includes(q));
  }).sort((a, b) => (b.fecha || "").localeCompare(a.fecha || ""));

  const ordenDe = (g) => ordenes.find((o) => o.id === g.ordenTrabajoId) || ordenes.find((o) => o.numero && o.numero === g.ordenNumero && o.cultivoId === g.cultivoId) || null;
  const fechaDeGrupo = (gr) => gr.gastos.map((g) => g.fecha || "").sort().slice(-1)[0] || gr.orden?.fecha || "";
  // Agrupa una lista de gastos por orden de trabajo (la de fecha más nueva primero) y deja aparte los gastos sin orden
  const agruparGastos = (lista) => {
    const mapa = {};
    const sueltos = [];
    lista.forEach((g) => {
      if (g.ordenTrabajoId || g.ordenNumero) {
        const k = g.ordenTrabajoId || `n${g.ordenNumero}`;
        if (!mapa[k]) mapa[k] = { key: k, ordenNumero: g.ordenNumero, orden: ordenDe(g), gastos: [] };
        mapa[k].gastos.push(g);
      } else sueltos.push(g);
    });
    const grupos = Object.values(mapa)
      .sort((a, b) => fechaDeGrupo(b).localeCompare(fechaDeGrupo(a)) || (Number(b.ordenNumero) || 0) - (Number(a.ordenNumero) || 0))
      .map((gr) => ({ ...gr, gastos: [...gr.gastos].sort((a, b) => (a.insumoNombre ? 1 : 0) - (b.insumoNombre ? 1 : 0) || (a.origen || "").localeCompare(b.origen || "")) }));
    return { grupos, sueltos };
  };
  const { grupos: gruposOrden, sueltos: gastosSueltos } = agruparGastos(gastosVisibles);
  const totalGeneralGastos = gastos.reduce((s, g) => s + Number(g.monto || 0), 0);

  // Dosis por hectárea y precio unitario de un insumo consumido (la dosis solo se conoce si el gasto vino de una orden)
  const detalleInsumoDeGasto = (g) => {
    if (!g.insumoNombre) return null;
    const cantidad = Number(g.litrosUsados || 0);
    const unidad = stockInsumos.find((s) => normInsumo(s.nombre) === normInsumo(g.insumoNombre))?.unidad || "Litros";
    const orden = ordenDe(g);
    const parte = orden ? (orden.reparto || []).find((r) => r.cultivoId === g.cultivoId) : null;
    const hectareas = parte ? Number(parte.superficie || 0) : Number(orden?.superficie || 0);
    return {
      u: abrevUnidad(unidad), cantidad, hectareas,
      dosis: hectareas > 0 && cantidad > 0 ? cantidad / hectareas : null,
      precio: cantidad > 0 ? Number(g.monto || 0) / cantidad : null,
    };
  };

  // Planilla de gastos en PDF: encabezado con los totales y, abajo, el detalle agrupado por orden
  const exportarPDF = () => {
    const doc = new jsPDF();
    const verde = [44, 58, 36];
    const fondoEtiqueta = [238, 234, 218];
    const hectareas = Number(superficie || 0);
    const porHa = (n) => (hectareas > 0 ? fmtUSD(n / hectareas, 2) : "-");
    const lotesDelCultivo = lotesTodos.filter((l) => (cultivo.loteIds || []).includes(l.id));
    const nombresCampos = Array.from(new Set(lotesDelCultivo.map((l) => (l.campoId ? camposTodos.find((x) => x.id === l.campoId)?.nombre : null) || "Sin campo")));
    const sumaDe = (lista) => lista.reduce((s, g) => s + Number(g.monto || 0), 0);
    const total = sumaDe(gastos);
    const insumos = sumaDe(gastos.filter((g) => catGasto(g) === "Insumos"));
    const servicios = sumaDe(gastos.filter((g) => catGasto(g) === "Servicio"));
    const renta = sumaDe(gastos.filter((g) => catGasto(g) === "Renta"));
    const otros = total - insumos - servicios - renta;

    doc.setFontSize(16); doc.setTextColor(...verde); doc.text("Planilla de gastos", 14, 16);
    doc.setFontSize(9); doc.setTextColor(120, 120, 120); doc.text(`Emitida el ${new Date().toLocaleDateString("es-UY")}`, 196, 16, { align: "right" });
    doc.setTextColor(0, 0, 0);

    const etiqueta = (t) => ({ content: t, styles: { fontStyle: "bold", fillColor: fondoEtiqueta } });
    autoTable(doc, {
      startY: 22, theme: "grid", styles: { fontSize: 9.5, cellPadding: 2.2 },
      body: [
        [etiqueta("Campo"), nombresCampos.join(", ") || "-", etiqueta("Cultivo"), cultivo.nombre],
        [etiqueta("Campaña"), campaniaNombre || "-", etiqueta("Hectáreas"), `${fmt(hectareas, 1)} ha`],
        [etiqueta("Lotes"), { content: lotesDelCultivo.map((l) => l.nombre).join(", ") || "-", colSpan: 3 }],
      ],
      columnStyles: { 0: { cellWidth: 26 }, 1: { cellWidth: 65 }, 2: { cellWidth: 26 }, 3: { cellWidth: 65 } },
    });

    const negrita = { fontStyle: "bold" };
    const filaResumen = (nombre, monto, enNegrita) => [
      { content: nombre, styles: enNegrita ? negrita : {} },
      { content: fmtUSD(monto, 2), styles: enNegrita ? negrita : {} },
      { content: porHa(monto), styles: enNegrita ? negrita : {} },
    ];
    const cuerpoResumen = [
      filaResumen("Gastos totales", total, true),
      filaResumen("Gasto de insumos", insumos),
      filaResumen("Gasto de servicios", servicios),
      filaResumen("Gasto de renta", renta),
    ];
    if (Math.abs(otros) > 0.005) cuerpoResumen.push(filaResumen("Otros gastos (seguro, asesoramiento, otros)", otros));
    autoTable(doc, {
      startY: doc.lastAutoTable.finalY + 5,
      head: [["Resumen de gastos", "Total (U$S)", "U$S por hectárea"]],
      body: cuerpoResumen,
      headStyles: { fillColor: verde }, styles: { fontSize: 9.5, cellPadding: 2.2 },
      columnStyles: { 0: { cellWidth: 92 }, 1: { cellWidth: 45, halign: "right" }, 2: { cellWidth: 45, halign: "right" } },
    });

    // ---- Detalle: una franja por orden de trabajo (labor primero, después los insumos) y al final los gastos sin orden ----
    const { grupos, sueltos } = agruparGastos(gastos);
    const filaDeGasto = (g) => {
      const d = detalleInsumoDeGasto(g);
      let concepto = `${catGasto(g)} - ${g.origen || ""}`;
      let detalle = g.detalle || "";
      if (d) {
        concepto += ` (${fmt(d.cantidad, 1)} ${d.u})`;
        const partes = [
          d.dosis !== null ? `Dosis ${fmt(d.dosis, d.dosis < 10 ? 2 : 1)} ${d.u}/ha x ${fmt(d.hectareas, 1)} ha` : null,
          d.precio !== null ? `Precio ${fmtUSD(d.precio, d.precio < 1 ? 3 : 2)}/${d.u}` : null,
        ].filter(Boolean);
        if (partes.length) detalle = partes.join(" - ");
      } else if (g.modoMonto === "porHa") {
        detalle = `${fmtUSD(g.valorPorHectarea, Number.isInteger(Number(g.valorPorHectarea)) ? 0 : 2)}/ha x ${fmt(g.hectareasUsadas, 1)} ha`;
      }
      return [g.fecha || "", concepto, detalle, g.socio || "-", { content: fmtUSD(g.monto, 2), styles: { halign: "right" } }];
    };
    const franja = (texto, montoTexto) => [
      { content: texto, colSpan: 4, styles: { fillColor: [232, 238, 229], fontStyle: "bold", textColor: [44, 58, 36] } },
      { content: montoTexto, styles: { fillColor: [232, 238, 229], fontStyle: "bold", halign: "right", textColor: [44, 58, 36] } },
    ];
    const filas = [];
    grupos.forEach((gr) => {
      const orden = gr.orden;
      const parte = orden ? (orden.reparto || []).find((r) => r.cultivoId === cultivo.id) : null;
      const ha = parte ? parte.superficie : orden?.superficie;
      const labor = sumaDe(gr.gastos.filter((g) => !g.insumoNombre));
      const ins = sumaDe(gr.gastos.filter((g) => g.insumoNombre));
      const laborGasto = gr.gastos.find((g) => !g.insumoNombre);
      const titulo = `${gr.ordenNumero ? `N° ${gr.ordenNumero} - ` : ""}${orden?.detalle || laborGasto?.origen || "Orden de trabajo"}`;
      const lineaInfo = [fechaDeGrupo(gr), lotesDeGasto(gr.gastos[0]), ha ? `${fmt(ha, 1)} ha` : null].filter(Boolean).join("  |  ");
      const lineaPartes = [labor > 0 ? `Labor ${fmtUSD(labor, 2)}` : null, ins > 0 ? `Insumos ${fmtUSD(ins, 2)}` : null].filter(Boolean).join("  |  ");
      filas.push(franja(`${titulo}\n${lineaInfo}${lineaPartes ? `\n${lineaPartes}` : ""}`, fmtUSD(labor + ins, 2)));
      gr.gastos.forEach((g) => filas.push(filaDeGasto(g)));
    });
    if (sueltos.length) {
      filas.push(franja(grupos.length ? "Otros gastos (sin orden de trabajo)" : "Gastos", fmtUSD(sumaDe(sueltos), 2)));
      sueltos.forEach((g) => filas.push(filaDeGasto(g)));
    }

    let y = doc.lastAutoTable.finalY + 10;
    if (y > 250) { doc.addPage(); y = 18; }
    doc.setFontSize(12); doc.setTextColor(...verde); doc.text("Detalle de gastos", 14, y); doc.setTextColor(0, 0, 0);
    autoTable(doc, {
      startY: y + 3,
      head: [["Fecha", "Concepto", "Dosis / detalle", "Socio", "Monto (U$S)"]],
      body: filas,
      headStyles: { fillColor: verde }, styles: { fontSize: 8.5, cellPadding: 1.8, overflow: "linebreak" },
      columnStyles: { 0: { cellWidth: 21 }, 1: { cellWidth: 52 }, 2: { cellWidth: 56 }, 3: { cellWidth: 24 }, 4: { cellWidth: 29, halign: "right" } },
    });

    const paginas = doc.internal.getNumberOfPages();
    for (let i = 1; i <= paginas; i++) {
      doc.setPage(i); doc.setFontSize(8); doc.setTextColor(140, 140, 140);
      doc.text(`${cultivo.nombre} - Planilla de gastos`, 14, 290);
      doc.text(`Página ${i} de ${paginas}`, 196, 290, { align: "right" });
    }
    doc.save(`gastos_${(cultivo.nombre || "cultivo").replace(/\s+/g, "_")}_${new Date().toISOString().slice(0, 10)}.pdf`);
  };

  // Fila de un gasto. En una tarjeta de orden se muestran menos columnas (la orden ya da el contexto).
  const filaGasto = (g, enOrden) => {
    const esProgramado = g.fecha && g.fecha > hoyStr;
    const esLabor = !g.insumoNombre;
    const colorCat = GASTO_CAT_COLOR[catGasto(g)] || GASTO_CAT_COLOR.Otro;
    const chipCategoria = <span className="cc-chip" style={{ background: colorCat + "22", color: colorCat }}>{catGasto(g)}</span>;
    const fondo = editId === g.id ? "#FDF3E0" : esProgramado ? "#FDF8EC" : enOrden && esLabor ? "#F7F5EC" : "transparent";
    return (
      <tr key={g.id} style={{ borderTop: "1px solid var(--line)", background: fondo }}>
        <td className="px-3 py-2 cc-mono" style={{ color: esProgramado ? "#B8860B" : "var(--ink)", fontWeight: esProgramado ? 700 : 400, whiteSpace: "nowrap" }}>
          {g.fecha}
          {esProgramado && <div style={{ fontSize: 10, fontWeight: 600, color: "var(--gold)" }}>Programado</div>}
        </td>
        {!enOrden && <td className="px-3 py-2">{chipCategoria}</td>}
        <td className="px-3 py-2" style={{ fontWeight: enOrden && esLabor ? 700 : 400 }}>
          {enOrden && <span style={{ marginRight: 6 }}>{chipCategoria}</span>}
          {g.origen}
          {g.insumoNombre && <span className="cc-chip" style={{ background: "#EDE7F6", color: "#5B4B8A", marginLeft: 6 }}>{fmt(g.litrosUsados, 1)} {detalleInsumoDeGasto(g).u}{g.puntoStockNombre ? ` · ${g.puntoStockNombre}` : ""}</span>}
          {g.modoMonto === "porHa" && <span className="cc-chip" style={{ background: "#E8F0EA", color: "var(--soil-light)", marginLeft: 6 }}>{fmtUSD(g.valorPorHectarea, Number.isInteger(Number(g.valorPorHectarea)) ? 0 : 2)}/ha</span>}
          {g.insumoNombre && (() => {
            const d = detalleInsumoDeGasto(g);
            return (
              <div style={{ fontSize: 11.5, color: "#5A5647", marginTop: 3, fontWeight: 400 }}>
                {d.dosis !== null && <>Dosis <b>{fmt(d.dosis, d.dosis < 10 ? 2 : 1)} {d.u}/ha</b> × {fmt(d.hectareas, 1)} ha = {fmt(d.cantidad, 1)} {d.u}</>}
                {d.dosis !== null && d.precio !== null && " · "}
                {d.precio !== null && <>Precio <b>{fmtUSD(d.precio, d.precio < 1 ? 3 : 2)}/{d.u}</b></>}
              </div>
            );
          })()}
        </td>
        <td className="px-3 py-2" style={{ color: "#5A5647" }}>{g.socio || "-"}</td>
        {!enOrden && <td className="px-3 py-2" style={{ color: "#5A5647" }}>{g.detalle}</td>}
        <td className="px-3 py-2" style={{ color: "#8A8570", fontSize: 12 }}>
          {g.usuario}
          {g.modificadoPor && g.modificadoPor !== g.usuario && <div style={{ fontStyle: "italic", fontSize: 10.5 }}>editado por {g.modificadoPor}</div>}
        </td>
        <td className="px-3 py-2 text-right cc-mono" style={{ whiteSpace: "nowrap" }}>
          {fmtUSD(g.monto, 2)}
          {g.montoPesos ? <div style={{ fontSize: 10.5, color: "#8A8570", fontWeight: 400 }}>$ {fmt(g.montoPesos, 0)} @ {fmt(g.cotizacionUsada, 2)}</div> : null}
          {g.modoMonto === "porHa" ? <div style={{ fontSize: 10.5, color: "#8A8570", fontWeight: 400 }}>{fmt(g.hectareasUsadas, 1)} ha</div> : null}
        </td>
        <td className="px-3 py-2">
          <div className="flex gap-2 justify-end items-center">
            {(g.facturaUrls && g.facturaUrls.length ? g.facturaUrls : g.facturaUrl ? [g.facturaUrl] : []).map((u, i) => (
              <a key={i} href={u} target="_blank" rel="noreferrer"><FileText size={17} color="var(--frost)" /></a>
            ))}
            <button onClick={() => duplicar(g)} title="Duplicar"><Copy size={16} color="#8A8570" /></button>
            {puedeEditar && <button onClick={() => editar(g)} title="Editar"><Pencil size={16} color="var(--frost)" /></button>}
            {puedeEditar && <button onClick={() => eliminar(g.id)} title="Eliminar"><Trash2 size={16} color="var(--rust)" /></button>}
          </div>
        </td>
      </tr>
    );
  };

  const origenesSugeridos = Array.from(new Set(gastos.map((g) => g.origen).filter(Boolean)));
  const sociosSugeridos = Array.from(new Set(gastos.map((g) => g.socio).filter(Boolean)));
  const insumoElegido = stockInsumos.find((i) => normInsumo(i.nombre) === insumoSel);
  const insumoNombreSel = insumoElegido?.nombre || "";
  const puntoStockIdSel = insumoElegido?.puntoStockId || null;
  const comprasDeEsteInsumo = insumosCompras.filter((c) => normInsumo(c.nombre) === normInsumo(insumoNombreSel));
  const litrosYaConsumidosPorOtros = gastosTodos
    .filter((g) => normInsumo(g.insumoNombre) === normInsumo(insumoNombreSel) && g.id !== editId)
    .reduce((s, g) => s + Number(g.litrosUsados || 0), 0);
  const fifo = insumoElegido ? costoFIFO(comprasDeEsteInsumo, litrosYaConsumidosPorOtros, Number(litrosUsados || 0)) : { costoTotal: 0, costoPromedioEfectivo: 0 };
  const montoCalculado = fifo.costoTotal;

  const editar = (g) => {
    setEditId(g.id);
    if (g.insumoNombre) {
      setTipo("insumo"); setInsumoSel(normInsumo(g.insumoNombre)); setLitrosUsados(String(g.litrosUsados ?? ""));
      setForm({ origen: g.origen || "", monto: g.monto ?? "", detalle: g.detalle || "", fecha: g.fecha || "", usuario: g.usuario || user.email, categoriaGasto: "Insumos", socio: g.socio || "" });
    } else {
      setTipo("general"); setInsumoSel(""); setLitrosUsados("");
      setForm({ origen: g.origen || "", monto: g.monto ?? "", detalle: g.detalle || "", fecha: g.fecha || "", usuario: g.usuario || user.email, categoriaGasto: g.categoriaGasto || "Servicio", socio: g.socio || "" });
    }
    if (g.modoMonto === "porHa" && g.valorPorHectarea) { setModoMonto("porHa"); setValorPorHa(String(g.valorPorHectarea)); }
    else { setModoMonto("total"); setValorPorHa(""); }
    setArchivos([]); setPreviews([]); setTranscripcion(""); setError("");
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const duplicar = (g) => {
    setEditId(null);
    if (g.insumoNombre) {
      setTipo("insumo"); setInsumoSel(normInsumo(g.insumoNombre)); setLitrosUsados(String(g.litrosUsados ?? ""));
      setForm({ origen: g.origen || "", monto: "", detalle: g.detalle || "", fecha: "", usuario: user.email, categoriaGasto: "Insumos", socio: g.socio || "" });
    } else {
      setTipo("general"); setInsumoSel(""); setLitrosUsados("");
      setForm({ origen: g.origen || "", monto: String(g.monto ?? ""), detalle: g.detalle || "", fecha: "", usuario: user.email, categoriaGasto: g.categoriaGasto || "Servicio", socio: g.socio || "" });
    }
    if (g.modoMonto === "porHa" && g.valorPorHectarea) { setModoMonto("porHa"); setValorPorHa(String(g.valorPorHectarea)); }
    else { setModoMonto("total"); setValorPorHa(""); }
    setArchivos([]); setPreviews([]); setTranscripcion(""); setError("");
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const cancelarEdicion = () => {
    setEditId(null); setForm(emptyGasto(user.email)); setArchivos([]); setPreviews([]); setTranscripcion("");
    setTipo("general"); setInsumoSel(""); setLitrosUsados(""); setMoneda("USD"); setMontoPesos("");
    setModoMonto("total"); setValorPorHa("");
  };

  const onFile = (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;
    setArchivos(files);
    setPreviews(files.map((f) => (f.type.startsWith("image/") ? URL.createObjectURL(f) : null)));
  };
  const quitarArchivo = (i) => {
    setArchivos(archivos.filter((_, idx) => idx !== i));
    setPreviews(previews.filter((_, idx) => idx !== i));
  };

  const extraerDeFactura = async () => {
    const primera = archivos[0];
    if (!primera || !primera.type.startsWith("image/")) { setError("La extracción automática funciona con fotos (JPG/PNG) — toma la primera imagen adjunta."); return; }
    setExtrayendo(true); setError("");
    try {
      const b64 = await fileToBase64(primera);
      const data = await askClaudeJSON([
        { type: "image", source: { type: "base64", media_type: primera.type, data: b64 } },
        { type: "text", text: `Esta imagen es una factura de un proveedor agropecuario uruguayo. Devolvé SOLO un JSON (sin texto extra, sin markdown) con: {"origen":"nombre del proveedor/emisor","monto":number (total de la factura en dólares),"detalle":"resumen breve de qué incluye la factura, 1 línea","fecha":"YYYY-MM-DD o vacío"}.` },
      ]);
      setForm({ ...form, ...data, usuario: user.email });
    } catch (e) { setError("No se pudo leer la factura automáticamente. Completá los campos a mano."); }
    finally { setExtrayendo(false); }
  };

  const grabar = () => {
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) { setError("Este navegador no soporta dictado por voz."); return; }
    const rec = new SR(); rec.lang = "es-UY"; rec.continuous = true; rec.interimResults = true;
    rec.onresult = (ev) => { let t = ""; for (let i = 0; i < ev.results.length; i++) t += ev.results[i][0].transcript + " "; setTranscripcion(t); };
    rec.onend = () => setGrabando(false);
    rec.start(); recRef.current = rec; setGrabando(true); setError("");
  };
  const detener = () => { recRef.current?.stop(); setGrabando(false); };
  const interpretarVoz = async () => {
    if (!transcripcion.trim()) return;
    setInterpretando(true); setError("");
    try {
      const data = await askClaudeJSON(`Convertí esta nota de voz de un productor agropecuario en JSON con el esquema {"origen":"string","monto":number,"detalle":"string","fecha":"YYYY-MM-DD o vacío"}. Solo el JSON, sin texto extra. Texto: """${transcripcion}"""`);
      setForm({ ...form, ...data, usuario: user.email });
    } catch (e) { setError("No se pudo interpretar el audio."); }
    finally { setInterpretando(false); }
  };

  const [guardandoGasto, ejecutarGuardadoGasto] = useGuardadoUnico();
  const guardar = () => ejecutarGuardadoGasto(guardarGasto);
  const guardarGasto = async () => {
    if (tipo === "insumo") {
      if (!insumoSel || !litrosUsados || !form.fecha) { alert("Elegí el insumo, los litros usados y la fecha."); return; }
      if (Number(litrosUsados) <= 0) { alert("Los litros usados tienen que ser un número mayor a 0."); return; }
      if (!editId && Number(litrosUsados) > (insumoElegido?.disponible || 0)) {
        if (!confirm(`Solo hay ${fmt(insumoElegido?.disponible || 0, 1)} ${abrevUnidad(insumoElegido?.unidad)} disponibles de ${insumoNombreSel} en ${insumoElegido?.puntoStockNombre || "ese punto"}. ¿Registrar igual el consumo?`)) return;
      }
    } else if (modoMonto === "porHa") {
      if (!superficie) { alert("Este cultivo todavía no tiene hectáreas cargadas — andá a la pestaña \"Lotes\" para asociarle lotes, o cargá el gasto por monto total."); return; }
      if (!valorPorHa || numLocal(valorPorHa) <= 0) { alert("Ingresá un valor por hectárea mayor a 0."); return; }
      if (!form.origen || !form.fecha) { alert("Completá al menos origen y fecha."); return; }
    } else if (moneda === "UYU" && (!montoPesos || !cotizacion || numLocal(montoPesos) <= 0 || numLocal(cotizacion) <= 0)) { alert("Completá el monto en pesos y la cotización del dólar (tienen que ser mayores a 0)."); return; }
    else if (!form.origen || !form.monto || !form.fecha) { alert("Completá al menos origen, monto y fecha."); return; }
    else if (numLocal(form.monto) <= 0) { alert("El monto tiene que ser un número mayor a 0."); return; }

    let facturaUrls, facturaNombres;
    if (archivos.length) {
      setSubiendo(true);
      try {
        const subidos = await Promise.all(archivos.map(async (a) => {
          const path = `facturas/${cultivo.id}/${Date.now()}_${a.name}`;
          const r = ref(storage, path);
          await uploadBytes(r, a);
          return { url: await getDownloadURL(r), nombre: a.name };
        }));
        facturaUrls = subidos.map((s) => s.url);
        facturaNombres = subidos.map((s) => s.nombre);
      } catch (e) { alert("No se pudieron subir todas las facturas adjuntas, pero se guardará el gasto."); }
      setSubiendo(false);
    }

    let datos;
    if (tipo === "insumo") {
      datos = {
        origen: form.origen || insumoNombreSel, monto: montoCalculado, detalle: form.detalle || `Consumo de ${insumoNombreSel} — ${litrosUsados} L`,
        fecha: form.fecha, usuario: form.usuario || user.email, insumoNombre: insumoNombreSel, litrosUsados: Number(litrosUsados), costoPorLitro: fifo.costoPromedioEfectivo,
        puntoStockId: puntoStockIdSel, puntoStockNombre: "",
        categoriaGasto: "Insumos", socio: form.socio || "", modoMonto: null, valorPorHectarea: null,
      };
    } else {
      const montoFinal = modoMonto === "porHa" ? numLocal(valorPorHa) * superficie : numLocal(form.monto);
      datos = {
        origen: form.origen, monto: montoFinal, detalle: form.detalle, fecha: form.fecha, usuario: form.usuario || user.email,
        insumoNombre: null, litrosUsados: null, categoriaGasto: form.categoriaGasto || "Otro", socio: form.socio || "",
        modoMonto: modoMonto === "porHa" ? "porHa" : null,
        valorPorHectarea: modoMonto === "porHa" ? numLocal(valorPorHa) : null,
        hectareasUsadas: modoMonto === "porHa" ? superficie : null,
      };
      if (moneda === "UYU" && modoMonto !== "porHa") { datos.montoPesos = numLocal(montoPesos); datos.cotizacionUsada = numLocal(cotizacion); }
    }
    if (archivos.length) { datos.facturaUrls = facturaUrls; datos.facturaNombres = facturaNombres; }

    if (editId) {
      await api.update(editId, datos);
    } else {
      await api.add({ cultivoId: cultivo.id, ...datos, facturaUrls: facturaUrls || [], facturaNombres: facturaNombres || [] });
    }
    const eraEdicion = !!editId;
    setEditId(null); setForm(emptyGasto(user.email)); setArchivos([]); setPreviews([]); setTranscripcion("");
    setTipo("general"); setInsumoSel(""); setLitrosUsados(""); setMoneda("USD"); setMontoPesos("");
    setModoMonto("total"); setValorPorHa("");
    avisar(eraEdicion ? "Cambios guardados ✓" : "Gasto guardado ✓");
  };

  const eliminar = (id) => { if (confirm("Este gasto se moverá a la papelera. ¿Continuar?")) api.remove(id); };

  return (
    <div className="space-y-5">
      <div className="flex items-center gap-2" style={{ fontSize: 13, color: "#5A5647" }}>
        <MapPin size={16} color="var(--frost)" />
        Superficie de este cultivo: <b className="cc-mono">{fmt(superficie, 1)} ha</b>
        {!superficie && <span style={{ color: "#8A8570" }}>— asociá lotes en la pestaña "Lotes" para calcular costo/ha.</span>}
      </div>

      {puedeEditar && (
      <div className="cc-card p-4 space-y-4">
        <div className="flex flex-wrap gap-2">
          <label className="cc-btn cc-btn-ghost" style={{ cursor: "pointer" }}><Paperclip size={17} /> {archivos.length ? `${archivos.length} factura(s) elegida(s)` : "Adjuntar factura(s) (imagen o PDF)"}<input type="file" accept="image/*,.pdf" multiple onChange={onFile} style={{ display: "none" }} /></label>
          {archivos[0]?.type?.startsWith("image/") && <button className="cc-btn cc-btn-ghost" onClick={extraerDeFactura} disabled={extrayendo}>{extrayendo ? <Loader2 size={17} className="animate-spin" /> : <Camera size={17} />} Extraer datos con IA (1ra foto)</button>}
          <button className="cc-btn" style={{ background: grabando ? "var(--rust)" : "var(--soil)", color: "#fff" }} onClick={grabando ? detener : grabar}><Mic size={17} /> {grabando ? "Detener" : "Dictar por voz"}</button>
        </div>

        {archivos.length > 0 && (
          <div className="flex flex-wrap gap-2">
            {archivos.map((a, i) => (
              <div key={i} className="flex items-center gap-2" style={{ background: "#F7F5EC", border: "1px solid var(--line)", borderRadius: 8, padding: "6px 10px" }}>
                {previews[i] ? <img src={previews[i]} alt={a.name} style={{ width: 32, height: 32, objectFit: "cover", borderRadius: 4 }} /> : <FileText size={17} color="var(--frost)" />}
                <span style={{ fontSize: 12 }}>{a.name}</span>
                <button onClick={() => quitarArchivo(i)}><X size={15} color="var(--rust)" /></button>
              </div>
            ))}
          </div>
        )}

        {(transcripcion || grabando) && (
          <div>
            <textarea className="cc-input" rows={2} placeholder="Ej: flete a Nueva Palmira, ochocientos dólares, quince de marzo" value={transcripcion} onChange={(e) => setTranscripcion(e.target.value)} />
            <button className="cc-btn cc-btn-ghost mt-2" onClick={interpretarVoz} disabled={interpretando}>{interpretando ? <Loader2 size={17} className="animate-spin" /> : <Sprout size={17} />} Interpretar con IA</button>
          </div>
        )}

        {error && <div style={{ color: "var(--rust)", fontSize: 13, display: "flex", gap: 6, alignItems: "center" }}><AlertCircle size={17} />{error}</div>}

        {editId && (
          <div className="flex items-center gap-2" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "6px 10px", fontSize: 12.5, color: "#7A5A1E" }}>
            <Pencil size={16} /> Editando un gasto ya guardado.
          </div>
        )}

        <div className="flex gap-2">
          <button className="cc-btn" onClick={() => setTipo("general")} style={{ background: tipo === "general" ? "var(--soil)" : "#fff", color: tipo === "general" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Gasto general</button>
          <button className="cc-btn" onClick={() => setTipo("insumo")} style={{ background: tipo === "insumo" ? "var(--soil)" : "#fff", color: tipo === "insumo" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}><Boxes size={17} /> Insumo de stock</button>
        </div>

        {tipo === "insumo" ? (
          <div className="grid gap-3" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(150px,1fr))" }}>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Insumo</label>
              <select className="cc-input" value={insumoSel} onChange={(e) => setInsumoSel(e.target.value)}>
                <option value="">Elegir...</option>
                {[...stockInsumos].sort((a, b) => a.nombre.localeCompare(b.nombre) || a.puntoStockNombre.localeCompare(b.puntoStockNombre)).map((i) => (
                  <option key={normInsumo(i.nombre)} value={normInsumo(i.nombre)}>
                    {i.nombre} ({fmt(i.disponible, 1)} {abrevUnidad(i.unidad)} disp.)
                  </option>
                ))}
              </select>
              {stockInsumos.length === 0 && <div style={{ fontSize: 11.5, color: "#8A8570" }}>No hay insumos cargados todavía — cargalos desde "Insumos" en el menú superior.</div>}
            </div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Cantidad usada{insumoElegido ? ` (${abrevUnidad(insumoElegido.unidad)})` : ""}</label>
              <input className="cc-input" type="number" value={litrosUsados} onChange={(e) => setLitrosUsados(e.target.value)} />
              {insumoElegido && (
                <div style={{ fontSize: 11.5, marginTop: 3, color: insumoElegido.disponible <= 0 ? "var(--rust)" : "#8A8570" }}>
                  Disponible: <b>{fmt(insumoElegido.disponible, 1)} {abrevUnidad(insumoElegido.unidad)}</b>
                </div>
              )}
            </div>
            <div><label style={{ fontSize: 12, color: "#8A8570" }}>Fecha</label><input className="cc-input" type="date" value={form.fecha} onChange={(e) => set("fecha", e.target.value)} /></div>
            <div><label style={{ fontSize: 12, color: "#8A8570" }}>Costo estimado (FIFO)</label><input className="cc-input" value={`U$S ${fmt(montoCalculado, 2)}`} disabled /></div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Socio que aporta (opcional)</label>
              <input className="cc-input" list="socios-gastos" value={form.socio} onChange={(e) => set("socio", e.target.value)} placeholder="Ej: Juan Pérez" />
              <datalist id="socios-gastos">{sociosSugeridos.map((s) => <option key={s} value={s} />)}</datalist>
            </div>
            <div style={{ gridColumn: "1 / -1" }}><label style={{ fontSize: 12, color: "#8A8570" }}>Detalle (opcional)</label><input className="cc-input" value={form.detalle} onChange={(e) => set("detalle", e.target.value)} placeholder={insumoNombreSel ? `Consumo de ${insumoNombreSel}` : ""} /></div>
          </div>
        ) : (
          <div className="grid gap-3" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(150px,1fr))" }}>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Categoría</label>
              <select className="cc-input" value={form.categoriaGasto} onChange={(e) => set("categoriaGasto", e.target.value)}>
                {CATEGORIAS_GASTO.map((c) => <option key={c} value={c}>{c}</option>)}
              </select>
            </div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Origen</label>
              <input className="cc-input" list="origenes-gastos" value={form.origen} onChange={(e) => set("origen", e.target.value)} placeholder="Proveedor, gasoil, renta..." />
              <datalist id="origenes-gastos">{origenesSugeridos.map((o) => <option key={o} value={o} />)}</datalist>
            </div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>¿Cómo cargás el monto?</label>
              <div className="flex gap-1">
                <button type="button" onClick={() => setModoMonto("total")} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: modoMonto === "total" ? "var(--soil)" : "#fff", color: modoMonto === "total" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Monto total</button>
                <button type="button" onClick={() => setModoMonto("porHa")} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: modoMonto === "porHa" ? "var(--soil)" : "#fff", color: modoMonto === "porHa" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>U$S / hectárea</button>
              </div>
            </div>

            {modoMonto === "porHa" ? (
              <>
                <div>
                  <label style={{ fontSize: 12, color: "#8A8570" }}>Valor por hectárea (U$S/ha)</label>
                  <input className="cc-input" type="text" inputMode="decimal" value={valorPorHa} onChange={(e) => setValorPorHa(e.target.value)} placeholder="Ej: 25,50" />
                </div>
                <div style={{ fontSize: 12.5, color: "#8A8570", display: "flex", alignItems: "end", paddingBottom: 6 }}>
                  {superficie ? (
                    <span>{fmt(superficie, 1)} ha × {valorPorHa ? fmtUSD(numLocal(valorPorHa), 2) : "U$S -"} = <b style={{ color: "var(--ink)", marginLeft: 4 }}>{fmtUSD(numLocal(form.monto), 2)}</b></span>
                  ) : (
                    <span style={{ color: "var(--rust)" }}>Este cultivo no tiene hectáreas cargadas — andá a "Lotes" primero.</span>
                  )}
                </div>
              </>
            ) : moneda === "USD" ? (
              <div><label style={{ fontSize: 12, color: "#8A8570" }}>Monto (U$S)</label><input className="cc-input" type="text" inputMode="decimal" value={form.monto} onChange={(e) => set("monto", e.target.value)} placeholder="Ej: 150,50" /></div>
            ) : (
              <>
                <div><label style={{ fontSize: 12, color: "#8A8570" }}>Monto ($ pesos)</label><input className="cc-input" type="text" inputMode="decimal" value={montoPesos} onChange={(e) => setMontoPesos(e.target.value)} /></div>
                <div>
                  <label style={{ fontSize: 12, color: "#8A8570" }}>Cotización del dólar {cotizandoAuto && "(buscando...)"}</label>
                  <input className="cc-input" type="text" inputMode="decimal" value={cotizacion} onChange={(e) => setCotizacion(e.target.value)} />
                </div>
                <div style={{ fontSize: 12.5, color: "#8A8570", display: "flex", alignItems: "end", paddingBottom: 6 }}>Equivale a: <b style={{ color: "var(--ink)", marginLeft: 4 }}>{fmtUSD(numLocal(form.monto), 2)}</b></div>
              </>
            )}

            {modoMonto !== "porHa" && (
              <div>
                <label style={{ fontSize: 12, color: "#8A8570" }}>Moneda</label>
                <div className="flex gap-1">
                  <button type="button" onClick={() => setMoneda("USD")} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: moneda === "USD" ? "var(--soil)" : "#fff", color: moneda === "USD" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Dólares</button>
                  <button type="button" onClick={() => setMoneda("UYU")} className="cc-btn" style={{ padding: "8px 12px", fontSize: 12.5, background: moneda === "UYU" ? "var(--gold)" : "#fff", color: moneda === "UYU" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Pesos</button>
                </div>
              </div>
            )}
            <div><label style={{ fontSize: 12, color: "#8A8570" }}>Fecha</label><input className="cc-input" type="date" value={form.fecha} onChange={(e) => set("fecha", e.target.value)} /></div>
            <div><label style={{ fontSize: 12, color: "#8A8570" }}>Usuario</label><input className="cc-input" value={form.usuario} disabled /></div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Socio que aporta (opcional)</label>
              <input className="cc-input" list="socios-gastos" value={form.socio} onChange={(e) => set("socio", e.target.value)} placeholder="Ej: Juan Pérez" />
              <datalist id="socios-gastos">{sociosSugeridos.map((s) => <option key={s} value={s} />)}</datalist>
            </div>
            <div style={{ gridColumn: "1 / -1" }}><label style={{ fontSize: 12, color: "#8A8570" }}>Detalle</label><input className="cc-input" value={form.detalle} onChange={(e) => set("detalle", e.target.value)} placeholder="Descripción del gasto" /></div>
          </div>
        )}
        {editId && archivos.length === 0 && <div style={{ fontSize: 12, color: "#8A8570" }}>Las facturas adjuntas actuales se mantienen salvo que subas nuevas arriba.</div>}
        <div className="flex gap-2 items-center flex-wrap">
          <button className="cc-btn cc-btn-primary" onClick={guardar} disabled={subiendo || guardandoGasto}>
            {subiendo || guardandoGasto ? <Loader2 size={18} className="animate-spin" /> : editId ? <Pencil size={18} /> : <Plus size={18} />} {guardandoGasto ? "Guardando..." : editId ? "Guardar cambios" : "Guardar gasto"}
          </button>
          {editId && <button className="cc-btn cc-btn-ghost" onClick={cancelarEdicion}><X size={18} /> Cancelar</button>}
          {mensaje && <span style={{ color: "var(--soil-light)", fontWeight: 700, fontSize: 13.5 }}>{mensaje}</span>}
        </div>
      </div>
      )}

      {gastos.length > 0 && (
        <div className="flex items-center gap-3 flex-wrap">
          <div style={{ maxWidth: 320, flex: 1 }}>
            <input className="cc-input" value={busqueda} onChange={(e) => setBusqueda(e.target.value)} placeholder="Buscar por origen, detalle, usuario, lote o N° de orden..." />
          </div>
          <div style={{ width: 190 }}>
            <select className="cc-input" value={filtroCategoria} onChange={(e) => setFiltroCategoria(e.target.value)}>
              <option value="todas">Todas las categorías</option>
              {CATEGORIAS_GASTO.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </div>
          <button className="cc-btn cc-btn-ghost" onClick={exportarPDF}><FileDown size={17} /> Exportar PDF</button>
          <button className="cc-btn cc-btn-ghost" onClick={() => exportarExcel(`gastos_${cultivo.nombre}`, [{ nombre: "Gastos", filas: gastos.map((g) => ({ Fecha: g.fecha, Categoría: catGasto(g), "N° Orden": g.ordenNumero || "", "Lotes de la orden": lotesDeGasto(g), Origen: g.origen, Socio: g.socio || "", Detalle: g.detalle, Insumo: g.insumoNombre || "", "Litros usados": g.litrosUsados || "", "U$S/ha": g.valorPorHectarea || "", Usuario: g.usuario, Monto: g.monto })) }])}>
            <Download size={17} /> Exportar Excel
          </button>
        </div>
      )}

      {gastos.length === 0 ? <EmptyState icon={Receipt} title="Sin gastos cargados" text="Cargá el primer gasto de este cultivo, escrito, por voz o desde una foto de factura." /> : (
        <div className="space-y-4">
          <div className="flex items-center justify-between flex-wrap gap-2" style={{ fontSize: 11.5, color: "#8A8570" }}>
            <div className="flex items-center gap-4">
              <span className="flex items-center gap-1"><span style={{ width: 10, height: 10, borderRadius: "50%", background: "#FDF3E0", border: "1px solid var(--gold)", display: "inline-block" }} /> Programado (fecha futura)</span>
              <span className="flex items-center gap-1"><span style={{ width: 10, height: 10, borderRadius: "50%", background: "#fff", border: "1px solid var(--line)", display: "inline-block" }} /> Realizado</span>
            </div>
            <div className="cc-mono" style={{ fontSize: 13, fontWeight: 700, color: "var(--ink)" }}>Total gastos: {fmtUSD(totalGeneralGastos, 2)}</div>
          </div>

          {gastosVisibles.length === 0 && <div style={{ fontSize: 13, color: "#8A8570" }}>Ningún gasto coincide con la búsqueda o el filtro.</div>}

          {gruposOrden.map((gr) => {
            const color = gr.ordenNumero ? colorPorTexto(`orden-${gr.ordenNumero}`) : "#2C3A24";
            const orden = gr.orden;
            const parte = orden ? (orden.reparto || []).find((r) => r.cultivoId === cultivo.id) : null;
            const hectareas = parte ? parte.superficie : orden?.superficie;
            const lotesTxt = lotesDeGasto(gr.gastos[0]);
            const laborTotal = gr.gastos.filter((g) => !g.insumoNombre).reduce((s, g) => s + Number(g.monto || 0), 0);
            const insumosTotal = gr.gastos.filter((g) => g.insumoNombre).reduce((s, g) => s + Number(g.monto || 0), 0);
            const totalOrden = laborTotal + insumosTotal;
            const laborGasto = gr.gastos.find((g) => !g.insumoNombre);
            const titulo = orden?.detalle || laborGasto?.origen || "Orden de trabajo";
            const fechaOrden = fechaDeGrupo(gr);
            const programada = fechaOrden && fechaOrden > hoyStr;
            const partesTotal = [laborTotal > 0 ? `Labor ${fmtUSD(laborTotal, 2)}` : null, insumosTotal > 0 ? `Insumos ${fmtUSD(insumosTotal, 2)}` : null].filter(Boolean).join(" · ");
            return (
              <div key={gr.key} className="cc-card overflow-hidden" style={{ borderLeft: `5px solid ${color}` }}>
                <div className="flex items-start justify-between flex-wrap gap-2 px-4 py-3" style={{ background: color + "14", borderBottom: "1px solid var(--line)" }}>
                  <div>
                    <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>
                      {gr.ordenNumero && <span className="cc-chip" style={{ background: color, color: "#fff", marginRight: 8 }}>N° {gr.ordenNumero}</span>}
                      {titulo}
                      {programada && <span className="cc-chip" style={{ background: "#FDF3E0", color: "#B8860B", marginLeft: 8 }}>Programada</span>}
                    </div>
                    <div style={{ fontSize: 12, color: "#5A5647", marginTop: 2 }}>
                      {fechaOrden}
                      {lotesTxt && <> · <MapPin size={11} style={{ display: "inline", verticalAlign: "-1px", marginRight: 2 }} />{lotesTxt}</>}
                      {hectareas ? ` · ${fmt(hectareas, 1)} ha` : ""}
                    </div>
                  </div>
                  <div style={{ textAlign: "right" }}>
                    <div className="cc-mono" style={{ fontSize: 15, fontWeight: 700 }}>{fmtUSD(totalOrden, 2)}</div>
                    {partesTotal && <div style={{ fontSize: 11, color: "#8A8570" }}>{partesTotal}</div>}
                  </div>
                </div>
                <div style={{ overflowX: "auto" }}>
                  <table className="w-full" style={{ fontSize: 13, minWidth: 620 }}>
                    <tbody>{gr.gastos.map((g) => filaGasto(g, true))}</tbody>
                  </table>
                </div>
              </div>
            );
          })}

          {gastosSueltos.length > 0 && (
            <div className="cc-card overflow-hidden">
              <div className="flex items-center justify-between px-4 py-3" style={{ background: "#F7F5EC", borderBottom: "1px solid var(--line)" }}>
                <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>{gruposOrden.length > 0 ? "Otros gastos (sin orden de trabajo)" : "Gastos"}</div>
                <div className="cc-mono" style={{ fontSize: 14, fontWeight: 700 }}>{fmtUSD(gastosSueltos.reduce((s, g) => s + Number(g.monto || 0), 0), 2)}</div>
              </div>
              <div style={{ overflowX: "auto" }}>
                <table className="w-full" style={{ fontSize: 13, minWidth: 760 }}>
                  <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-3 py-2">Fecha</th><th className="px-3 py-2">Categoría</th><th className="px-3 py-2">Origen</th><th className="px-3 py-2">Socio</th><th className="px-3 py-2">Detalle</th><th className="px-3 py-2">Usuario</th><th className="px-3 py-2 text-right">Monto</th><th className="px-3 py-2"></th></tr></thead>
                  <tbody>{gastosSueltos.map((g) => filaGasto(g, false))}</tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Ingresos · Ventas                                                    */
/* ------------------------------------------------------------------ */
function VentasTab({ cultivo, ventas }) {
  const totalTon = ventas.reduce((s, v) => s + Number(v.toneladas || 0), 0);
  const totalUSD = ventas.reduce((s, v) => s + Number(v.toneladas || 0) * Number(v.dolaresPorTonelada || 0), 0);

  return (
    <div className="space-y-5">
      <div className="flex items-center gap-2" style={{ background: "#EEF2F7", border: "1px solid var(--frost)", borderRadius: 8, padding: "10px 12px", fontSize: 13, color: "#2C4A5E" }}>
        <AlertCircle size={16} /> Las ventas ya no se cargan acá — se cargan una sola vez por tipo de cultivo, desde la pantalla de la Campaña ("Cosecha y ventas"), y se reparten solas entre los cultivos según su superficie. Esto es lo que le tocó a este cultivo puntual.
      </div>

      {ventas.length > 0 && (
        <div className="flex justify-end">
          <button className="cc-btn cc-btn-ghost" onClick={() => exportarExcel(`ventas_${cultivo.nombre}`, [{ nombre: "Ventas", filas: ventas.map((v) => ({ Fecha: v.fecha, Origen: v.origen, Toneladas: v.toneladas, "U$S/ton": v.dolaresPorTonelada, Total: v.toneladas * v.dolaresPorTonelada })) }])}>
            <Download size={17} /> Exportar Excel
          </button>
        </div>
      )}

      {ventas.length === 0 ? <EmptyState icon={DollarSign} title="Sin ventas todavía" text="Cuando cargues una venta de este tipo de cultivo en la pantalla de la Campaña, la parte que le corresponde a este cultivo va a aparecer acá." /> : (
        <div className="cc-card overflow-hidden">
          <table className="w-full" style={{ fontSize: 13 }}>
            <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-3 py-2">Fecha</th><th className="px-3 py-2">Origen</th><th className="px-3 py-2 text-right">Toneladas</th><th className="px-3 py-2 text-right">U$S/ton</th><th className="px-3 py-2 text-right">Total</th></tr></thead>
            <tbody>
              {[...ventas].sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")).map((v) => (
                <tr key={v.id} style={{ borderTop: "1px solid var(--line)" }}>
                  <td className="px-3 py-2 cc-mono">{v.fecha}</td><td className="px-3 py-2">{v.origen}</td>
                  <td className="px-3 py-2 text-right cc-mono">{fmt(v.toneladas, 2)}</td>
                  <td className="px-3 py-2 text-right cc-mono">{fmtUSD(v.dolaresPorTonelada)}</td>
                  <td className="px-3 py-2 text-right cc-mono">{fmtUSD(v.toneladas * v.dolaresPorTonelada)}</td>
                </tr>
              ))}
            </tbody>
            <tfoot><tr style={{ borderTop: "2px solid var(--line)", fontWeight: 700 }}><td className="px-3 py-2" colSpan={2}>Total</td><td className="px-3 py-2 text-right cc-mono">{fmt(totalTon, 2)}</td><td></td><td className="px-3 py-2 text-right cc-mono">{fmtUSD(totalUSD)}</td></tr></tfoot>
          </table>
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Ingresos · Remitos                                                   */
/* ------------------------------------------------------------------ */
function RemitosTab({ cultivo, remitos, totalToneladasVentas }) {
  const totalKgSL = remitos.reduce((s, r) => s + Number(r.kgAtribuido || 0), 0);

  return (
    <div className="space-y-5">
      <div className="flex items-center gap-2" style={{ background: "#EEF2F7", border: "1px solid var(--frost)", borderRadius: 8, padding: "10px 12px", fontSize: 13, color: "#2C4A5E" }}>
        <AlertCircle size={16} /> Los remitos ya no se cargan acá — se cargan una sola vez por tipo de cultivo, desde la pantalla de la Campaña. Acá ves los que le corresponden a este cultivo puntual (según de qué lote salió cada uno).
      </div>

      {remitos.length > 0 && (
        <div className="flex justify-end">
          <button className="cc-btn cc-btn-ghost" onClick={() => exportarExcel(`remitos_${cultivo.nombre}`, [{ nombre: "Remitos", filas: remitos.map((r) => ({ Fecha: r.fecha, Remito: r.remito, Campo: r.campo, Lote: r.lote, Compartido: r.compartido ? "Sí" : "No", Destino: r.destino, "Kg SL total del remito": r.kgSL, "Kg atribuido a este cultivo": Math.round(r.kgAtribuido), "Humedad %": r.humedad })) }])}>
            <Download size={17} /> Exportar Excel
          </button>
        </div>
      )}

      {remitos.length === 0 ? <EmptyState icon={Truck} title="Sin remitos todavía" text="Cuando cargues un remito de este tipo de cultivo (desde la pantalla de la Campaña) que salga de un lote de este cultivo, va a aparecer acá." /> : (
        <div className="cc-card overflow-hidden">
          <table className="w-full" style={{ fontSize: 12.5 }}>
            <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-3 py-2">Fecha</th><th className="px-3 py-2">Remito</th><th className="px-3 py-2">Lote</th><th className="px-3 py-2">Destino</th><th className="px-3 py-2 text-right">Kg SL (de este cultivo)</th><th className="px-3 py-2 text-right">Hum.%</th></tr></thead>
            <tbody>
              {[...remitos].sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")).map((r) => (
                <tr key={r.id} style={{ borderTop: "1px solid var(--line)" }}>
                  <td className="px-3 py-2 cc-mono">{r.fecha}</td><td className="px-3 py-2">{r.remito}</td>
                  <td className="px-3 py-2">{r.lote || "-"}{r.compartido && <span className="cc-chip" style={{ background: "#EDE7F6", color: "#5B4B8A", marginLeft: 6 }}>Compartido</span>}</td>
                  <td className="px-3 py-2">{r.destino}</td>
                  <td className="px-3 py-2 text-right cc-mono" style={{ color: !r.kgSL ? "var(--rust)" : "var(--ink)", fontWeight: !r.kgSL ? 700 : 400 }}>{r.kgSL ? fmt(r.kgAtribuido) : "A confirmar"}</td>
                  <td className="px-3 py-2 text-right cc-mono">{fmt(r.humedad, 1)}</td>
                </tr>
              ))}
            </tbody>
            <tfoot><tr style={{ borderTop: "2px solid var(--line)", fontWeight: 700 }}><td className="px-3 py-2" colSpan={4}>Total Kg SL</td><td className="px-3 py-2 text-right cc-mono">{fmt(totalKgSL)}</td><td></td></tr></tfoot>
          </table>
          <div className="px-3 py-2" style={{ fontSize: 12, color: "#8A8570", borderTop: "1px solid var(--line)" }}>
            Equivalente a {fmt(totalKgSL / 1000, 2)} tn — {Math.abs(totalKgSL / 1000 - totalToneladasVentas) < 0.05 && totalToneladasVentas > 0 ? "coincide con las ventas cargadas." : `las ventas cargadas suman ${fmt(totalToneladasVentas, 2)} tn.`}
          </div>
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Usuarios y roles (solo admins)                                       */
/* ------------------------------------------------------------------ */
function UsuariosView({ usuarios, miEmail }) {
  const [email, setEmail] = useState("");
  const [rol, setRol] = useState("lectura");
  const [workspaceId, setWorkspaceId] = useState("");
  const [editandoWorkspace, setEditandoWorkspace] = useState(null);
  const [workspaceEditado, setWorkspaceEditado] = useState("");

  const agregar = async () => {
    const e = email.trim().toLowerCase();
    if (!e || !e.includes("@")) { alert("Ingresá un email válido."); return; }
    if (e === miEmail.toLowerCase()) { alert("No podés cambiarte el rol a vos mismo desde acá (para evitar quedarte afuera por error)."); return; }
    await setDoc(doc(db, "usuarios", e), { email: e, rol, workspaceId: workspaceId.trim() || "default" });
    setEmail(""); setWorkspaceId("");
  };

  const cambiarRol = async (id, nuevoRol) => {
    if (id === miEmail.toLowerCase()) { alert("No podés cambiarte el rol a vos mismo desde acá."); return; }
    const actual = usuarios.find((u) => u.id === id);
    await setDoc(doc(db, "usuarios", id), { email: id, rol: nuevoRol, workspaceId: actual?.workspaceId || "default" });
  };

  const guardarWorkspace = async (id) => {
    if (id === miEmail.toLowerCase()) { alert("No podés cambiarte tu propio espacio de trabajo desde acá."); return; }
    const actual = usuarios.find((u) => u.id === id);
    await setDoc(doc(db, "usuarios", id), { email: id, rol: actual?.rol || "lectura", workspaceId: workspaceEditado.trim() || "default" });
    setEditandoWorkspace(null);
  };

  const quitar = async (id) => {
    if (id === miEmail.toLowerCase()) { alert("No podés quitarte a vos mismo de la lista."); return; }
    if (confirm("Este usuario va a quedar como editor normal, en el espacio de trabajo compartido. ¿Continuar?")) await deleteDoc(doc(db, "usuarios", id));
  };

  return (
    <div className="space-y-5">
      <div>
        <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Usuarios</div>
        <div style={{ fontSize: 12.5, color: "#8A8570" }}>Administrá quién puede editar datos y en qué espacio de trabajo entra cada uno. Si un email no aparece en esta lista, tiene acceso completo de edición en el espacio compartido por defecto.</div>
      </div>

      <div className="cc-card p-4">
        <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Asignar rol y espacio a un usuario</div>
        <div className="flex gap-3 flex-wrap items-end">
          <div style={{ flex: 1, minWidth: 200 }}>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Email del usuario</label>
            <input className="cc-input" type="email" value={email} onChange={(e) => setEmail(e.target.value)} placeholder="persona@ejemplo.com" />
          </div>
          <div style={{ width: 170 }}>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Rol</label>
            <select className="cc-input" value={rol} onChange={(e) => setRol(e.target.value)}>
              <option value="lectura">Solo lectura</option>
              <option value="admin">Editor / Admin</option>
            </select>
          </div>
          <div style={{ width: 220 }}>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Espacio de trabajo (opcional)</label>
            <input className="cc-input" value={workspaceId} onChange={(e) => setWorkspaceId(e.target.value)} placeholder="Dejalo vacío para el compartido" />
          </div>
          <button className="cc-btn cc-btn-primary" onClick={agregar}><Plus size={18} /> Guardar</button>
        </div>
        <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 8 }}>
          La persona tiene que crear su cuenta con este mismo email desde la pantalla de ingreso. Si dejás el "Espacio de trabajo" vacío, comparte campañas, cultivos y todo lo demás con el resto del equipo (como hasta ahora).
          Si le ponés un nombre propio (ej: <code>juan-privado</code>), esa persona va a ver una app completamente vacía y separada — sus campañas, gastos y todo lo que cargue no lo va a ver nadie más, ni vos, salvo que compartas ese mismo nombre de espacio con otro usuario.
        </div>
      </div>

      {usuarios.length === 0 ? (
        <EmptyState icon={Users} title="Todos comparten el mismo espacio" text="Todavía no le asignaste un rol o espacio de trabajo distinto a nadie." />
      ) : (
        <div className="cc-card overflow-hidden">
          <table className="w-full" style={{ fontSize: 13 }}>
            <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-3 py-2">Email</th><th className="px-3 py-2">Rol</th><th className="px-3 py-2">Espacio de trabajo</th><th className="px-3 py-2"></th></tr></thead>
            <tbody>
              {usuarios.map((u) => (
                <tr key={u.id} style={{ borderTop: "1px solid var(--line)" }}>
                  <td className="px-3 py-2">{u.id}{u.id === miEmail.toLowerCase() && <span className="cc-chip" style={{ marginLeft: 6, background: "#EEEADA" }}>vos</span>}</td>
                  <td className="px-3 py-2">
                    <select className="cc-input" style={{ padding: "5px 8px", fontSize: 12.5, width: 160 }} value={u.rol} disabled={u.id === miEmail.toLowerCase()} onChange={(e) => cambiarRol(u.id, e.target.value)}>
                      <option value="lectura">Solo lectura</option>
                      <option value="admin">Editor / Admin</option>
                    </select>
                  </td>
                  <td className="px-3 py-2">
                    {editandoWorkspace === u.id ? (
                      <div className="flex gap-1 items-center">
                        <input className="cc-input" style={{ padding: "5px 8px", fontSize: 12.5, width: 160 }} value={workspaceEditado} onChange={(e) => setWorkspaceEditado(e.target.value)} placeholder="default" />
                        <button onClick={() => guardarWorkspace(u.id)} title="Guardar"><CheckCircle2 size={17} color="var(--soil-light)" /></button>
                        <button onClick={() => setEditandoWorkspace(null)} title="Cancelar"><X size={17} color="var(--rust)" /></button>
                      </div>
                    ) : (
                      <button
                        onClick={() => { if (u.id !== miEmail.toLowerCase()) { setEditandoWorkspace(u.id); setWorkspaceEditado(u.workspaceId && u.workspaceId !== "default" ? u.workspaceId : ""); } }}
                        style={{ color: u.workspaceId && u.workspaceId !== "default" ? "var(--frost)" : "#8A8570", fontWeight: u.workspaceId && u.workspaceId !== "default" ? 700 : 400 }}
                        disabled={u.id === miEmail.toLowerCase()}
                      >
                        {u.workspaceId && u.workspaceId !== "default" ? u.workspaceId : "Compartido (default)"}
                      </button>
                    )}
                  </td>
                  <td className="px-3 py-2 text-right">{u.id !== miEmail.toLowerCase() && <button onClick={() => quitar(u.id)}><Trash2 size={16} color="var(--rust)" /></button>}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}


/* ------------------------------------------------------------------ */
/*  Campos (establecimientos)                                           */
/* ------------------------------------------------------------------ */
function CamposView({ campos, api, lotesApi, lotes, onOpen, puedeEditar = true }) {
  const [nombre, setNombre] = useState("");
  const lotesSinCampo = lotes.filter((l) => !l.campoId);

  const crear = () => { if (!nombre.trim()) return; api.add({ nombre: nombre.trim() }); setNombre(""); };
  const eliminar = (id) => {
    if (!confirm("Este campo y todos sus lotes se moverán a la papelera (se puede restaurar después). ¿Continuar?")) return;
    api.remove(id);
    lotes.filter((l) => l.campoId === id).forEach((l) => lotesApi.remove(l.id));
  };

  return (
    <div className="space-y-5">
      {puedeEditar && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 10 }}>Nuevo campo</div>
          <div className="flex gap-3 flex-wrap items-end">
            <div style={{ flex: 1, minWidth: 180 }}>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Nombre</label>
              <input className="cc-input" value={nombre} onChange={(e) => setNombre(e.target.value)} placeholder="Ej: Establecimiento La Loma" />
            </div>
            <button className="cc-btn cc-btn-primary" onClick={crear}><Plus size={18} /> Agregar</button>
          </div>
        </div>
      )}

      {campos.length === 0 && lotesSinCampo.length === 0 ? (
        <EmptyState icon={MapPin} title="Todavía no hay campos cargados" text="Creá un campo (establecimiento) para después agruparle sus lotes." />
      ) : (
        <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fill, minmax(220px, 1fr))" }}>
          {lotesSinCampo.length > 0 && (
            <div className="cc-card p-4 cursor-pointer" style={{ border: "1.5px dashed var(--line)" }} onClick={() => onOpen("__sin_campo__")}>
              <div className="flex items-start justify-between">
                <div>
                  <div className="cc-h" style={{ fontSize: 17, fontWeight: 600, color: "#8A8570" }}>Sin campo asignado</div>
                  <div style={{ fontSize: 12, color: "#8A8570" }}>{lotesSinCampo.length} lote{lotesSinCampo.length !== 1 ? "s" : ""} suelto{lotesSinCampo.length !== 1 ? "s" : ""}</div>
                </div>
              </div>
              <div className="flex items-center gap-1 mt-3" style={{ color: "var(--frost)", fontSize: 12.5, fontWeight: 600 }}>Ver y ordenar <ChevronRight size={16} /></div>
            </div>
          )}
          {campos.map((c) => {
            const nLotes = lotes.filter((l) => l.campoId === c.id).length;
            const hasTotal = lotes.filter((l) => l.campoId === c.id).reduce((s, l) => s + Number(l.hectareas || 0), 0);
            return (
              <div key={c.id} className="cc-card p-4 cursor-pointer" onClick={() => onOpen(c.id)}>
                <div className="flex items-start justify-between">
                  <div>
                    <div className="cc-h" style={{ fontSize: 17, fontWeight: 600 }}>{c.nombre}</div>
                    <div style={{ fontSize: 12, color: "#8A8570" }}>{nLotes} lote{nLotes !== 1 ? "s" : ""}{hasTotal ? ` · ${fmt(hasTotal, 1)} ha` : ""}</div>
                  </div>
                  {puedeEditar && <button onClick={(e) => { e.stopPropagation(); eliminar(c.id); }}><Trash2 size={16} color="var(--rust)" /></button>}
                </div>
                <div className="flex items-center gap-1 mt-3" style={{ color: "var(--frost)", fontSize: 12.5, fontWeight: 600 }}>Ver lotes <ChevronRight size={16} /></div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Lotes de un campo                                                    */
/* ------------------------------------------------------------------ */
function LotesView({ campo, lotes, api, sinCampo, campos = [], puedeEditar = true }) {
  const [nombre, setNombre] = useState("");
  const [hectareas, setHectareas] = useState("");
  const [editId, setEditId] = useState(null);
  const [editNombre, setEditNombre] = useState("");
  const [editHectareas, setEditHectareas] = useState("");

  const guardar = () => {
    if (!nombre.trim()) return;
    if (hectareas && Number(hectareas) <= 0) { alert("Las hectáreas tienen que ser un número mayor a 0."); return; }
    api.add({ nombre: nombre.trim(), hectareas: hectareas ? Number(hectareas) : null, campoId: campo.id }); setNombre(""); setHectareas("");
  };
  const eliminar = (id) => { if (confirm("Este lote se moverá a la papelera. ¿Continuar?")) api.remove(id); };
  const mover = (id, campoId) => { if (campoId) api.update(id, { campoId }); };

  const empezarEdicion = (l) => { setEditId(l.id); setEditNombre(l.nombre); setEditHectareas(l.hectareas ?? ""); };
  const cancelarEdicion = () => { setEditId(null); setEditNombre(""); setEditHectareas(""); };
  const guardarEdicion = async (id) => {
    if (!editNombre.trim()) { alert("El nombre no puede quedar vacío."); return; }
    if (editHectareas && Number(editHectareas) <= 0) { alert("Las hectáreas tienen que ser un número mayor a 0."); return; }
    await api.update(id, { nombre: editNombre.trim(), hectareas: editHectareas ? Number(editHectareas) : null });
    cancelarEdicion();
  };

  return (
    <div className="space-y-5">
      {sinCampo ? (
        <div className="cc-card p-4" style={{ background: "#FDF3E0", border: "1px solid var(--gold)" }}>
          <div style={{ fontSize: 13, color: "#7A5A1E" }}>Estos lotes son de antes de tener "Campos" y no pertenecen a ninguno. Asignalos a un campo desde el selector de cada fila, o borralos si ya no los usás.</div>
        </div>
      ) : puedeEditar ? (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 10 }}>Nuevo lote en {campo.nombre}</div>
          <div className="flex gap-3 flex-wrap items-end">
            <div style={{ flex: 1, minWidth: 180 }}><label style={{ fontSize: 12, color: "#8A8570" }}>Nombre</label><input className="cc-input" value={nombre} onChange={(e) => setNombre(e.target.value)} placeholder="Lote 4 - La Loma" /></div>
            <div style={{ width: 140 }}><label style={{ fontSize: 12, color: "#8A8570" }}>Hectáreas (opcional)</label><input className="cc-input" type="number" value={hectareas} onChange={(e) => setHectareas(e.target.value)} /></div>
            <button className="cc-btn cc-btn-primary" onClick={guardar}><Plus size={18} /> Agregar</button>
          </div>
        </div>
      ) : null}
      {lotes.length === 0 ? <EmptyState icon={MapPin} title="No hay lotes cargados en este campo" text="Los lotes son de referencia: van a aparecer como sugerencia al cargar el 'Campo' de cada remito." /> : (
        <div className="cc-card overflow-hidden">
          <table className="w-full" style={{ fontSize: 13 }}>
            <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-4 py-2">Lote</th><th className="px-4 py-2">Hectáreas</th>{sinCampo && puedeEditar && <th className="px-4 py-2">Asignar a campo</th>}<th className="px-4 py-2" colSpan={2}></th></tr></thead>
            <tbody>{lotes.map((l) => {
              const enEdicion = editId === l.id;
              return (
              <tr key={l.id} style={{ borderTop: "1px solid var(--line)", background: enEdicion ? "#FDF3E0" : "transparent" }}>
                {enEdicion ? (
                  <>
                    <td className="px-4 py-2"><input className="cc-input" style={{ padding: "5px 8px", fontSize: 12.5 }} value={editNombre} onChange={(e) => setEditNombre(e.target.value)} /></td>
                    <td className="px-4 py-2"><input className="cc-input" style={{ padding: "5px 8px", fontSize: 12.5, width: 100 }} type="number" value={editHectareas} onChange={(e) => setEditHectareas(e.target.value)} /></td>
                    {sinCampo && puedeEditar && <td className="px-4 py-2"></td>}
                    <td className="px-4 py-2 text-right" colSpan={2}>
                      <div className="flex gap-2 justify-end">
                        <button onClick={() => guardarEdicion(l.id)} title="Guardar"><CheckCircle2 size={17} color="var(--soil-light)" /></button>
                        <button onClick={cancelarEdicion} title="Cancelar"><X size={17} color="var(--rust)" /></button>
                      </div>
                    </td>
                  </>
                ) : (
                  <>
                    <td className="px-4 py-2">{l.nombre}</td>
                    <td className="px-4 py-2 cc-mono">{l.hectareas ? `${fmt(l.hectareas, 1)} ha` : "-"}</td>
                    {sinCampo && puedeEditar && (
                      <td className="px-4 py-2">
                        <select className="cc-input" style={{ padding: "5px 8px", fontSize: 12.5 }} defaultValue="" onChange={(e) => mover(l.id, e.target.value)}>
                          <option value="" disabled>Elegir campo…</option>
                          {campos.map((c) => <option key={c.id} value={c.id}>{c.nombre}</option>)}
                        </select>
                      </td>
                    )}
                    <td className="px-4 py-2 text-right">{puedeEditar && <button onClick={() => empezarEdicion(l)} title="Editar"><Pencil size={16} color="var(--frost)" /></button>}</td>
                    <td className="px-4 py-2 text-right">{puedeEditar && <button onClick={() => eliminar(l.id)} title="Eliminar"><Trash2 size={17} color="var(--rust)" /></button>}</td>
                  </>
                )}
              </tr>
            );
            })}</tbody>
          </table>
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Insumos (compras + stock, referencia global)                        */
/* ------------------------------------------------------------------ */
const emptyItemInsumo = () => ({ nombre: "", litros: "", unidad: "Litros", precioUnitario: "" });

function InsumosView({ compras, api, stockInsumos, user, puedeEditar = true, puntosStock, puntosStockApi, recalcularConsumos, ajustesStockApi, ordenesTodas = [] }) {
  const [fecha, setFecha] = useState("");
  const [origen, setOrigen] = useState("");
  const [socio, setSocio] = useState("");
  const [numeroFactura, setNumeroFactura] = useState("");
  const [puntoStockId, setPuntoStockId] = useState("");
  const [items, setItems] = useState([emptyItemInsumo()]);
  const [archivo, setArchivo] = useState(null);
  const [preview, setPreview] = useState(null);
  const [mediaType, setMediaType] = useState("image/jpeg");
  const [imgB64, setImgB64] = useState(null);
  const [extrayendo, setExtrayendo] = useState(false);
  const [subiendo, setSubiendo] = useState(false);
  const [error, setError] = useState("");
  const [mensaje, setMensaje] = useState("");
  const [busqueda, setBusqueda] = useState("");
  const [nuevoPunto, setNuevoPunto] = useState("");
  const [gestionandoPuntos, setGestionandoPuntos] = useState(false);
  const [editId, setEditId] = useState(null);
  const [editOriginal, setEditOriginal] = useState(null); // { nombre, puntoStockId } de antes de editar, para recalcular esa cadena también
  const [recalculando, setRecalculando] = useState(false);
  const [filtroInsumo, setFiltroInsumo] = useState("");
  const [filtroPunto, setFiltroPunto] = useState("todos");
  const [mostrarAgotados, setMostrarAgotados] = useState(false);
  const [editandoStockKey, setEditandoStockKey] = useState(null);
  const [valorStockEditado, setValorStockEditado] = useState("");
  const [ajustando, setAjustando] = useState(false);

  const origenesSugeridos = Array.from(new Set(compras.map((c) => c.origen).filter(Boolean)));
  const nombresSugeridos = Array.from(new Set(compras.map((c) => c.nombre).filter(Boolean)));
  const sociosSugeridos = Array.from(new Set(compras.map((c) => c.socio).filter(Boolean)));

  const setItem = (i, next) => setItems(items.map((it, idx) => (idx === i ? next : it)));
  const agregarItem = () => setItems([...items, emptyItemInsumo()]);
  const quitarItem = (i) => setItems(items.filter((_, idx) => idx !== i));

  const onFile = async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    setArchivo(f);
    setMediaType(f.type || "image/jpeg");
    if (f.type.startsWith("image/")) { setPreview(URL.createObjectURL(f)); setImgB64(await fileToBase64(f)); }
    else { setPreview(null); setImgB64(null); }
  };

  const extraer = async () => {
    if (!imgB64) { setError("La extracción automática funciona con fotos (JPG/PNG) de la factura."); return; }
    setExtrayendo(true); setError("");
    try {
      const data = await askClaudeJSON([
        { type: "image", source: { type: "base64", media_type: mediaType, data: imgB64 } },
        { type: "text", text: `Esta imagen es una factura de compra de insumos agropecuarios (agroquímicos, fertilizantes, combustible, etc.) en Uruguay. Devolvé SOLO un JSON (sin texto extra, sin markdown) con: {"origen":"nombre del proveedor","fecha":"YYYY-MM-DD o vacío","numeroFactura":"número de factura si se ve en la imagen, sino vacío","items":[{"nombre":"nombre del insumo","litros":number (cantidad total, en la unidad que corresponda),"unidad":"Litros, Unidades, Kg o Bolsas — la que más se ajuste al insumo","precio":number (precio TOTAL pagado por esa cantidad, en dólares)}]}. Incluí un objeto en "items" por cada insumo distinto de la factura.` },
      ]);
      setOrigen(data.origen || origen);
      if (data.fecha) setFecha(data.fecha);
      if (data.numeroFactura) setNumeroFactura(data.numeroFactura);
      if (Array.isArray(data.items) && data.items.length) setItems(data.items.map((it) => {
        const litros = it.litros ?? "";
        const unidad = UNIDADES_INSUMO.includes(it.unidad) ? it.unidad : "Litros";
        const precioUnitario = litros && it.precio ? (Number(it.precio) / Number(litros)) : "";
        return { nombre: it.nombre || "", litros, unidad, precioUnitario };
      }));
    } catch (e) { setError("No se pudo leer la factura automáticamente. Completá los ítems a mano."); }
    finally { setExtrayendo(false); }
  };

  const [guardandoCompra, ejecutarGuardadoCompra] = useGuardadoUnico();
  const guardar = () => ejecutarGuardadoCompra(guardarCompra);
  const guardarCompra = async () => {
    const validos = items.filter((it) => it.nombre && it.litros && it.precioUnitario);
    if (!fecha || !origen || !validos.length) { alert("Completá fecha, origen y al menos un insumo con nombre, cantidad y precio por unidad."); return; }
    if (validos.some((it) => Number(it.litros) <= 0 || Number(it.precioUnitario) <= 0)) { alert("La cantidad y el precio por unidad de cada insumo tienen que ser números mayores a 0."); return; }
    // Aviso si esta misma compra ya está cargada (mismo día, proveedor, factura, insumo, cantidad y precio)
    if (!editId) {
      const repetidas = validos.filter((it) => compras.some((x) =>
        x.fecha === fecha && normInsumo(x.origen) === normInsumo(origen) && normInsumo(x.nombre) === normInsumo(it.nombre) &&
        Math.abs(Number(x.litros) - Number(it.litros)) < 0.001 && Math.abs(Number(x.precio) - Number(it.litros) * Number(it.precioUnitario)) < 0.01 &&
        (x.numeroFactura || "") === (numeroFactura || "")));
      if (repetidas.length && !confirm(`Ya hay una compra igual cargada (${repetidas.map((it) => it.nombre).join(", ")}, mismo día, proveedor, cantidad y precio). ¿Querés cargarla otra vez de todos modos?`)) return;
    }
    let facturaUrl = null, facturaNombre = null;
    if (archivo) {
      setSubiendo(true);
      try {
        const path = `insumos/${Date.now()}_${archivo.name}`;
        const r = ref(storage, path);
        await uploadBytes(r, archivo);
        facturaUrl = await getDownloadURL(r);
        facturaNombre = archivo.name;
      } catch (e) { alert("No se pudo subir la factura adjunta, pero se guardará la compra sin el archivo."); }
      setSubiendo(false);
    }
    const puntoNombre = puntosStock.find((p) => p.id === puntoStockId)?.nombre || "";

    if (editId) {
      // Edición: siempre es un solo insumo (cada compra es un documento individual)
      const it = validos[0];
      const datos = {
        fecha, origen, nombre: it.nombre, litros: Number(it.litros), unidad: it.unidad || "Litros",
        precio: Number(it.litros) * Number(it.precioUnitario), precioUnitario: Number(it.precioUnitario),
        numeroFactura: numeroFactura || "", socio: socio || "",
        puntoStockId: puntoStockId || null, puntoStockNombre: puntoNombre || "Sin punto asignado",
      };
      if (archivo) { datos.facturaUrl = facturaUrl; datos.facturaNombre = facturaNombre; }
      await api.update(editId, datos);
      setRecalculando(true);
      try {
        // Recalcula la cadena de consumos del insumo/punto nuevo, y también la del insumo/punto
        // original si cambiaste el nombre o el punto de stock al editar
        await recalcularConsumos(it.nombre, puntoStockId || null);
        if (editOriginal && (editOriginal.nombre !== it.nombre || (editOriginal.puntoStockId || null) !== (puntoStockId || null))) {
          await recalcularConsumos(editOriginal.nombre, editOriginal.puntoStockId || null);
        }
      } finally { setRecalculando(false); }
      setMensaje("Compra actualizada ✓ (gastos recalculados)"); setTimeout(() => setMensaje(""), 3500);
      setEditId(null); setEditOriginal(null);
    } else {
      await Promise.all(validos.map((it) => api.add({
        fecha, origen, nombre: it.nombre, litros: Number(it.litros), unidad: it.unidad || "Litros",
        precio: Number(it.litros) * Number(it.precioUnitario), precioUnitario: Number(it.precioUnitario),
        facturaUrl, facturaNombre, numeroFactura: numeroFactura || "", usuario: user.email, socio: socio || "",
        puntoStockId: puntoStockId || null, puntoStockNombre: puntoNombre || "Sin punto asignado",
      })));
      // Si la fecha de esta compra nueva es anterior a consumos ya cargados, el orden FIFO puede cambiar
      setRecalculando(true);
      try { await Promise.all(validos.map((it) => recalcularConsumos(it.nombre, puntoStockId || null))); } finally { setRecalculando(false); }
      setMensaje("Compra guardada ✓"); setTimeout(() => setMensaje(""), 2500);
    }
    setFecha(""); setOrigen(""); setSocio(""); setNumeroFactura(""); setPuntoStockId(""); setItems([emptyItemInsumo()]); setArchivo(null); setPreview(null); setImgB64(null);
  };

  const editar = (c) => {
    setEditId(c.id);
    setEditOriginal({ nombre: c.nombre, puntoStockId: c.puntoStockId || null });
    setFecha(c.fecha || ""); setOrigen(c.origen || ""); setSocio(c.socio || ""); setNumeroFactura(c.numeroFactura || "");
    setPuntoStockId(c.puntoStockId || "");
    setItems([{ nombre: c.nombre, litros: String(c.litros ?? ""), unidad: c.unidad || "Litros", precioUnitario: String(c.precioUnitario ?? (c.litros ? c.precio / c.litros : "")) }]);
    setArchivo(null); setPreview(null); setImgB64(null); setError("");
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const cancelarEdicion = () => {
    setEditId(null); setEditOriginal(null);
    setFecha(""); setOrigen(""); setSocio(""); setNumeroFactura(""); setPuntoStockId(""); setItems([emptyItemInsumo()]); setArchivo(null); setPreview(null); setImgB64(null);
  };

  const eliminar = async (id) => {
    if (!confirm("Esta compra se moverá a la papelera (se descontará del stock hasta que la restaures). ¿Continuar?")) return;
    const c = compras.find((x) => x.id === id);
    await api.remove(id);
    if (c) { setRecalculando(true); try { await recalcularConsumos(c.nombre, c.puntoStockId || null); } finally { setRecalculando(false); } }
  };

  const empezarAjusteStock = (i) => {
    setEditandoStockKey(normInsumo(i.nombre));
    setValorStockEditado(String(i.disponible));
  };
  const guardarAjusteStock = async (i) => {
    const nuevoValor = Number(valorStockEditado);
    if (isNaN(nuevoValor)) { alert("Ingresá un número válido."); return; }
    const diferencia = nuevoValor - i.disponible;
    if (Math.abs(diferencia) < 0.001) { setEditandoStockKey(null); return; }
    setAjustando(true);
    try {
      await ajustesStockApi.add({
        nombre: i.nombre, puntoStockId: i.puntoStockId || null, puntoStockNombre: i.puntoStockNombre, unidad: i.unidad,
        litros: diferencia, motivo: "Ajuste manual de stock", fecha: new Date().toISOString().slice(0, 10),
      });
      setEditandoStockKey(null);
    } finally { setAjustando(false); }
  };

  const puntosPresentes = Array.from(new Set(stockInsumos.flatMap((i) => i.puntos.map((p) => p.nombre))));
  const stockFiltrado = stockInsumos.filter((i) => {
    if (!mostrarAgotados && i.disponible === 0) return false;
    if (filtroInsumo.trim() && !i.nombre.toLowerCase().includes(filtroInsumo.trim().toLowerCase())) return false;
    if (filtroPunto !== "todos" && !i.puntos.some((p) => p.nombre === filtroPunto)) return false;
    return true;
  });

  // Compras que parecen repetidas: mismo día, proveedor, factura, insumo, cantidad y precio. La primera cargada se
  // considera la original; las siguientes se marcan como "Posible duplicada" para revisarlas y borrarlas.
  const idsPosiblesDuplicadas = (() => {
    const grupos = {};
    compras.forEach((x) => {
      const k = [x.fecha, normInsumo(x.origen), normInsumo(x.nombre), Number(x.litros || 0).toFixed(3), Number(x.precio || 0).toFixed(2), x.numeroFactura || ""].join("|");
      (grupos[k] ||= []).push(x);
    });
    const ids = new Set();
    Object.values(grupos).forEach((g) => {
      if (g.length < 2) return;
      [...g].sort((a, b) => (a.creadoEn || "").localeCompare(b.creadoEn || "")).slice(1).forEach((x) => ids.add(x.id));
    });
    return ids;
  })();

  // Suma, de todas las órdenes de trabajo activas, los insumos marcados "Todavía no lo tengo
  // (voy a comprarlo)" que todavía no se asociaron a una compra real
  const pendientesDeComprar = (() => {
    const mapa = {};
    ordenesTodas.forEach((orden) => {
      (orden.items || []).forEach((it) => {
        if (!it.pendienteDeStock || it.confirmado) return;
        const k = `${it.insumoNombre}||${it.unidad || "Litros"}`;
        if (!mapa[k]) mapa[k] = { nombre: it.insumoNombre, unidad: it.unidad || "Litros", cantidad: 0, ordenes: new Set() };
        mapa[k].cantidad += Number(it.litrosCalculados || 0);
        if (orden.numero) mapa[k].ordenes.add(orden.numero);
      });
    });
    return Object.values(mapa).map((p) => ({ ...p, ordenes: Array.from(p.ordenes).sort((a, b) => a - b) })).sort((a, b) => a.nombre.localeCompare(b.nombre));
  })();

  const cargarCompraDesdePendiente = (p) => {
    setItems([{ nombre: p.nombre, litros: String(Math.ceil(p.cantidad * 100) / 100), unidad: p.unidad, precioUnitario: "" }]);
    window.scrollTo({ top: 0, behavior: "smooth" });
  };

  return (
    <div className="space-y-6">
      <div>
        <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Insumos</div>
        <div style={{ fontSize: 12.5, color: "#8A8570" }}>Registrá las compras de insumos. El stock se descuenta solo cuando lo consumís desde "Gastos" en cada cultivo.</div>
      </div>

      <div className="cc-card p-4 space-y-4" style={{ display: puedeEditar ? undefined : "none" }}>
        <div className="flex flex-wrap gap-2">
          <label className="cc-btn cc-btn-ghost" style={{ cursor: "pointer" }}>
            <Paperclip size={17} /> {archivo ? archivo.name : "Adjuntar factura (imagen o PDF)"}
            <input type="file" accept="image/*,.pdf" capture="environment" onChange={onFile} style={{ display: "none" }} />
          </label>
          {imgB64 && <button className="cc-btn cc-btn-ghost" onClick={extraer} disabled={extrayendo}>{extrayendo ? <Loader2 size={17} className="animate-spin" /> : <Camera size={17} />} Extraer datos con IA</button>}
        </div>
        {preview && <img src={preview} alt="Factura" style={{ maxWidth: 140, borderRadius: 8, border: "1px solid var(--line)" }} />}
        {error && <div style={{ color: "var(--rust)", fontSize: 13, display: "flex", gap: 6, alignItems: "center" }}><AlertCircle size={17} />{error}</div>}

        <div className="grid gap-3" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(160px,1fr))" }}>
          <div><label style={{ fontSize: 12, color: "#8A8570" }}>Fecha</label><input className="cc-input" type="date" value={fecha} onChange={(e) => setFecha(e.target.value)} /></div>
          <div>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Origen (proveedor)</label>
            <input className="cc-input" list="origenes-insumos" value={origen} onChange={(e) => setOrigen(e.target.value)} placeholder="Agromotora, Barraca..." />
            <datalist id="origenes-insumos">{origenesSugeridos.map((o) => <option key={o} value={o} />)}</datalist>
          </div>
          <div>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Socio que aporta (opcional)</label>
            <input className="cc-input" list="socios-insumos" value={socio} onChange={(e) => setSocio(e.target.value)} placeholder="Ej: Juan Pérez" />
            <datalist id="socios-insumos">{sociosSugeridos.map((s) => <option key={s} value={s} />)}</datalist>
          </div>
          <div>
            <label style={{ fontSize: 12, color: "#8A8570" }}>N° de factura (opcional)</label>
            <input className="cc-input" value={numeroFactura} onChange={(e) => setNumeroFactura(e.target.value)} placeholder="Ej: A-0001234" />
          </div>
          <div>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Punto de stock</label>
            <select className="cc-input" value={puntoStockId} onChange={(e) => setPuntoStockId(e.target.value)}>
              <option value="">Sin punto asignado</option>
              {puntosStock.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
            </select>
          </div>
        </div>

        <div>
          <button className="cc-btn cc-btn-ghost" onClick={() => setGestionandoPuntos((v) => !v)}><Boxes size={17} /> {gestionandoPuntos ? "Ocultar" : "Gestionar"} puntos de stock</button>
          {gestionandoPuntos && (
            <div className="mt-3 p-3" style={{ background: "#F7F5EC", borderRadius: 8, border: "1px solid var(--line)" }}>
              <div className="flex gap-2 flex-wrap items-end mb-3">
                <div style={{ flex: 1, minWidth: 160 }}>
                  <label style={{ fontSize: 12, color: "#8A8570" }}>Nombre del punto (ej: Depósito Central, Silo Norte)</label>
                  <input className="cc-input" value={nuevoPunto} onChange={(e) => setNuevoPunto(e.target.value)} />
                </div>
                <button className="cc-btn cc-btn-primary" onClick={async () => { if (!nuevoPunto.trim()) return; await puntosStockApi.add({ nombre: nuevoPunto.trim() }); setNuevoPunto(""); }}><Plus size={17} /> Agregar</button>
              </div>
              {puntosStock.length === 0 ? (
                <div style={{ fontSize: 13, color: "#8A8570" }}>Todavía no hay puntos de stock cargados.</div>
              ) : (
                <div className="flex flex-wrap gap-2">
                  {puntosStock.map((p) => (
                    <span key={p.id} className="cc-chip" style={{ background: "#EEEADA", display: "flex", alignItems: "center", gap: 6, padding: "6px 10px" }}>
                      {p.nombre}
                      <button onClick={() => { if (confirm(`¿Eliminar el punto "${p.nombre}"? Se moverá a la papelera.`)) puntosStockApi.remove(p.id); }}><X size={13} color="var(--rust)" /></button>
                    </span>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>

        <div>
          <div style={{ fontSize: 12, color: "#8A8570", marginBottom: 4 }}>Insumos de esta factura</div>
          <div className="space-y-2">
            {items.map((it, i) => {
              const total = it.litros && it.precioUnitario ? Number(it.litros) * Number(it.precioUnitario) : null;
              return (
                <div key={i} className="flex gap-2 items-end flex-wrap">
                  <div style={{ flex: 2, minWidth: 160 }}>
                    <input className="cc-input" list="nombres-insumos" placeholder="Nombre (ej: Glifosato)" value={it.nombre} onChange={(e) => setItem(i, { ...it, nombre: e.target.value })} />
                  </div>
                  <div style={{ width: 110 }}><input className="cc-input" type="number" placeholder="Cantidad" value={it.litros} onChange={(e) => setItem(i, { ...it, litros: e.target.value })} /></div>
                  <div style={{ width: 110 }}>
                    <select className="cc-input" value={it.unidad || "Litros"} onChange={(e) => setItem(i, { ...it, unidad: e.target.value })}>
                      {UNIDADES_INSUMO.map((u) => <option key={u} value={u}>{u}</option>)}
                    </select>
                  </div>
                  <div style={{ width: 150 }}><input className="cc-input" type="number" placeholder={`U$S por ${abrevUnidad(it.unidad)}`} value={it.precioUnitario} onChange={(e) => setItem(i, { ...it, precioUnitario: e.target.value })} /></div>
                  {total !== null && <div style={{ fontSize: 12.5, color: "#8A8570", minWidth: 110 }}>Total: <b style={{ color: "var(--ink)" }}>{fmtUSD(total)}</b></div>}
                  {items.length > 1 && <button onClick={() => quitarItem(i)}><X size={19} color="var(--rust)" /></button>}
                </div>
              );
            })}
            <datalist id="nombres-insumos">{nombresSugeridos.map((n) => <option key={n} value={n} />)}</datalist>
          </div>
          {!editId && <button className="cc-btn cc-btn-ghost mt-2" onClick={agregarItem}><Plus size={17} /> Agregar otro insumo a esta factura</button>}
        </div>

        {editId && (
          <div className="flex items-center gap-2" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "6px 10px", fontSize: 12.5, color: "#7A5A1E" }}>
            <Pencil size={16} /> Editando una compra ya guardada. Al guardar, se recalculan los gastos de insumo que ya se hayan cargado.
          </div>
        )}

        <div className="flex items-center gap-3 flex-wrap">
          <button className="cc-btn cc-btn-primary" onClick={guardar} disabled={subiendo || recalculando || guardandoCompra}>
            {subiendo || recalculando || guardandoCompra ? <Loader2 size={18} className="animate-spin" /> : editId ? <Pencil size={18} /> : <Plus size={18} />}
            {recalculando ? "Recalculando gastos..." : guardandoCompra ? "Guardando..." : editId ? "Guardar cambios" : "Guardar compra"}
          </button>
          {editId && <button className="cc-btn cc-btn-ghost" onClick={cancelarEdicion}><X size={18} /> Cancelar</button>}
          {mensaje && <span style={{ color: "var(--soil-light)", fontWeight: 700, fontSize: 13.5 }}>{mensaje}</span>}
        </div>
      </div>

      {pendientesDeComprar.length > 0 && (
        <div>
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 4 }}>Pendiente de comprar</div>
          <div style={{ fontSize: 12.5, color: "#8A8570", marginBottom: 10 }}>Suma de los insumos marcados "todavía no lo tengo" en tus Órdenes de trabajo, que todavía no asociaste a una compra real.</div>
          <div className="cc-card overflow-hidden">
            <table className="w-full" style={{ fontSize: 13 }}>
              <thead><tr style={{ background: "#FDF3E0", textAlign: "left" }}><th className="px-3 py-2">Insumo</th><th className="px-3 py-2 text-right">Cantidad necesaria</th><th className="px-3 py-2">De las órdenes</th><th className="px-3 py-2"></th></tr></thead>
              <tbody>
                {pendientesDeComprar.map((p) => (
                  <tr key={`${p.nombre}||${p.unidad}`} style={{ borderTop: "1px solid var(--line)" }}>
                    <td className="px-3 py-2" style={{ fontWeight: 600 }}>{p.nombre}</td>
                    <td className="px-3 py-2 text-right cc-mono" style={{ color: "var(--rust)", fontWeight: 700 }}>{fmt(p.cantidad, 1)} {abrevUnidad(p.unidad)}</td>
                    <td className="px-3 py-2" style={{ color: "#8A8570" }}>{p.ordenes.map((n) => `N° ${n}`).join(", ") || "-"}</td>
                    <td className="px-3 py-2 text-right">
                      {puedeEditar && <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => cargarCompraDesdePendiente(p)}><Plus size={14} /> Cargar compra</button>}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      <div>
        <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 10 }}>Stock actual</div>

        {stockInsumos.some((i) => i.disponible < 0) && (
          <div className="flex items-start gap-2 mb-3" style={{ background: "#FBEAEA", border: "1px solid var(--rust)", borderRadius: 8, padding: "10px 12px" }}>
            <AlertCircle size={16} color="var(--rust)" style={{ marginTop: 1, flexShrink: 0 }} />
            <div style={{ fontSize: 13, color: "#7A2E2E" }}>
              <b>Stock negativo:</b> {stockInsumos.filter((i) => i.disponible < 0).map((i) => i.nombre).join(", ")}. Revisá si falta cargar alguna compra, o ajustá el stock a mano.
            </div>
          </div>
        )}

        {stockInsumos.length === 0 ? <EmptyState icon={Boxes} title="Sin insumos cargados" text="Cuando registres una compra, el stock disponible va a aparecer acá." /> : (
          <>
            <div className="flex gap-3 flex-wrap items-end mb-3">
              <div style={{ minWidth: 180, flex: 1 }}>
                <label style={{ fontSize: 12, color: "#8A8570" }}>Insumo</label>
                <input className="cc-input" value={filtroInsumo} onChange={(e) => setFiltroInsumo(e.target.value)} placeholder="Buscar insumo..." />
              </div>
              <div style={{ minWidth: 180 }}>
                <label style={{ fontSize: 12, color: "#8A8570" }}>Comprado en</label>
                <select className="cc-input" value={filtroPunto} onChange={(e) => setFiltroPunto(e.target.value)}>
                  <option value="todos">Todos</option>
                  {puntosPresentes.map((p) => <option key={p} value={p}>{p}</option>)}
                </select>
              </div>
              <label className="flex items-center gap-2" style={{ fontSize: 12.5, color: "#5A5647", paddingBottom: 10, cursor: "pointer" }}>
                <input type="checkbox" checked={mostrarAgotados} onChange={(e) => setMostrarAgotados(e.target.checked)} />
                Mostrar agotados (en 0)
              </label>
            </div>

            {stockFiltrado.length === 0 ? (
              <div style={{ fontSize: 13, color: "#8A8570" }}>No hay insumos que coincidan con el filtro.</div>
            ) : (
              <div className="cc-card overflow-hidden">
                <table className="w-full" style={{ fontSize: 13 }}>
                  <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-3 py-2">Insumo</th><th className="px-3 py-2">Comprado en</th><th className="px-3 py-2 text-right">Comprado</th><th className="px-3 py-2 text-right">Consumido</th><th className="px-3 py-2 text-right">Disponible</th><th className="px-3 py-2 text-right">Costo prom. / unidad</th><th className="px-3 py-2"></th></tr></thead>
                  <tbody>
                    {[...stockFiltrado].sort((a, b) => a.nombre.localeCompare(b.nombre) || a.puntoStockNombre.localeCompare(b.puntoStockNombre)).map((i) => {
                      const key = normInsumo(i.nombre);
                      const editando = editandoStockKey === key;
                      return (
                        <tr key={key} style={{ borderTop: "1px solid var(--line)", background: i.disponible < 0 ? "#FBEAEA" : editando ? "#FDF3E0" : "transparent" }}>
                          <td className="px-3 py-2">{i.nombre} {i.disponible < 0 && <AlertCircle size={13} color="var(--rust)" style={{ display: "inline", marginLeft: 4, verticalAlign: "-2px" }} />}{i.unidadesMezcladas && <span title="Este insumo se compró con unidades distintas (litros, kg...): revisá las compras, el total mezcla unidades"><AlertCircle size={13} color="var(--gold)" style={{ display: "inline", marginLeft: 4, verticalAlign: "-2px" }} /></span>}</td>
                          <td className="px-3 py-2" style={{ color: "#5A5647", fontSize: 12 }}>{i.puntos.length ? i.puntos.map((p) => `${p.nombre}: ${fmt(p.litros, 1)} ${abrevUnidad(i.unidad)}`).join(" · ") : "-"}</td>
                          <td className="px-3 py-2 text-right cc-mono">{fmt(i.litrosComprados, 1)} {abrevUnidad(i.unidad)}</td>
                          <td className="px-3 py-2 text-right cc-mono">{fmt(i.litrosConsumidos, 1)} {abrevUnidad(i.unidad)}</td>
                          <td className="px-3 py-2 text-right cc-mono" style={{ color: i.disponible < 0 ? "var(--rust)" : i.disponible === 0 ? "#8A8570" : "var(--soil-light)", fontWeight: 700 }}>
                            {editando ? (
                              <input className="cc-input" style={{ padding: "4px 8px", fontSize: 12.5, width: 100, display: "inline-block" }} type="number" value={valorStockEditado} onChange={(e) => setValorStockEditado(e.target.value)} autoFocus />
                            ) : (
                              <>{fmt(i.disponible, 1)} {abrevUnidad(i.unidad)}</>
                            )}
                          </td>
                          <td className="px-3 py-2 text-right cc-mono">{fmtUSD(i.costoPromedioPorLitro, 2)}</td>
                          <td className="px-3 py-2 text-right">
                            {puedeEditar && (
                              editando ? (
                                <div className="flex gap-1 justify-end">
                                  <button onClick={() => guardarAjusteStock(i)} disabled={ajustando} title="Guardar">{ajustando ? <Loader2 size={15} className="animate-spin" /> : <CheckCircle2 size={15} color="var(--soil-light)" />}</button>
                                  <button onClick={() => setEditandoStockKey(null)} title="Cancelar"><X size={15} color="var(--rust)" /></button>
                                </div>
                              ) : (
                                <button onClick={() => empezarAjusteStock(i)} title="Ajustar stock manualmente"><Pencil size={15} color="var(--frost)" /></button>
                              )
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
                <div className="px-3 py-2" style={{ fontSize: 11.5, color: "#8A8570", borderTop: "1px solid var(--line)" }}>
                  El lápiz te deja corregir el disponible a mano (por ejemplo, después de un recuento físico). El ajuste queda registrado aparte, sin cambiar el costo promedio calculado a partir de las compras.
                </div>
              </div>
            )}
          </>
        )}
      </div>

      <div>
        <div className="flex items-center justify-between mb-2 flex-wrap gap-2">
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600 }}>Historial de compras</div>
          <div className="flex items-center gap-2">
            {compras.length > 0 && <input className="cc-input" style={{ maxWidth: 280 }} value={busqueda} onChange={(e) => setBusqueda(e.target.value)} placeholder="Buscar por insumo u origen..." />}
            {compras.length > 0 && (
              <button className="cc-btn cc-btn-ghost" onClick={() => exportarExcel("compras_insumos", [{ nombre: "Compras", filas: compras.map((c) => ({ Fecha: c.fecha, Origen: c.origen, "N° factura": c.numeroFactura || "", Socio: c.socio || "", "Punto de stock": c.puntoStockNombre || "Sin punto asignado", Insumo: c.nombre, Cantidad: c.litros, Unidad: c.unidad || "Litros", "Precio por unidad": c.precioUnitario ?? (c.litros ? c.precio / c.litros : ""), "Precio total": c.precio })) }, { nombre: "Stock", filas: stockInsumos.map((i) => ({ Insumo: i.nombre, "Punto de stock": i.puntoStockNombre, Unidad: i.unidad, Comprado: i.litrosComprados, Consumido: i.litrosConsumidos, Disponible: i.disponible, "Costo prom/unidad": i.costoPromedioPorLitro })) }])}>
                <Download size={17} /> Exportar Excel
              </button>
            )}
          </div>
        </div>
        {compras.length === 0 ? <EmptyState icon={Receipt} title="Sin compras registradas" text="Registrá tu primera compra de insumos arriba." /> : (
          <div className="cc-card overflow-hidden">
            <table className="w-full" style={{ fontSize: 12.5 }}>
              <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-3 py-2">Fecha</th><th className="px-3 py-2">Origen</th><th className="px-3 py-2">N° factura</th><th className="px-3 py-2">Socio</th><th className="px-3 py-2">Punto de stock</th><th className="px-3 py-2">Insumo</th><th className="px-3 py-2 text-right">Litros</th><th className="px-3 py-2 text-right">Precio</th><th className="px-3 py-2"></th><th className="px-3 py-2"></th><th className="px-3 py-2"></th></tr></thead>
              <tbody>
                {[...compras]
                  .filter((c) => {
                    const q = busqueda.trim().toLowerCase();
                    if (!q) return true;
                    return [c.nombre, c.origen, c.numeroFactura].some((v) => (v || "").toLowerCase().includes(q));
                  })
                  .sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")).map((c) => (
                  <tr key={c.id} style={{ borderTop: "1px solid var(--line)", background: editId === c.id ? "#FDF3E0" : idsPosiblesDuplicadas.has(c.id) ? "#FBEAEA" : "transparent" }}>
                    <td className="px-3 py-2 cc-mono">{c.fecha}</td>
                    <td className="px-3 py-2">{c.origen}{idsPosiblesDuplicadas.has(c.id) && <span className="cc-chip" style={{ background: "#F3C9C9", color: "var(--rust)", marginLeft: 6 }}>Posible duplicada</span>}</td>
                    <td className="px-3 py-2 cc-mono" style={{ color: "#5A5647" }}>{c.numeroFactura || "-"}</td>
                    <td className="px-3 py-2" style={{ color: "#5A5647" }}>{c.socio || "-"}</td>
                    <td className="px-3 py-2" style={{ color: "#5A5647" }}>{c.puntoStockNombre || "Sin punto asignado"}</td>
                    <td className="px-3 py-2">{c.nombre}</td>
                    <td className="px-3 py-2 text-right cc-mono">{fmt(c.litros, 1)} {abrevUnidad(c.unidad)}</td>
                    <td className="px-3 py-2 text-right cc-mono">{fmtUSD(c.precio)}</td>
                    <td className="px-3 py-2">{c.facturaUrl && <a href={c.facturaUrl} target="_blank" rel="noreferrer"><FileText size={17} color="var(--frost)" /></a>}</td>
                    <td className="px-3 py-2 text-right">{puedeEditar && <button onClick={() => editar(c)} title="Editar"><Pencil size={16} color="var(--frost)" /></button>}</td>
                    <td className="px-3 py-2 text-right">{puedeEditar && <button onClick={() => eliminar(c.id)} title="Eliminar"><Trash2 size={16} color="var(--rust)" /></button>}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {compras.length > 0 && (
        <div>
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 10 }}>Aporte por socio (insumos)</div>
          <div className="cc-card p-4 space-y-3">
            {Object.entries(
              compras.reduce((acc, c) => {
                const s = c.socio && c.socio.trim() ? c.socio.trim() : "Sin asignar";
                acc[s] = (acc[s] || 0) + Number(c.precio || 0);
                return acc;
              }, {})
            )
              .sort((a, b) => b[1] - a[1])
              .map(([s, monto]) => {
                const totalCompras = compras.reduce((sum, c) => sum + Number(c.precio || 0), 0);
                const pct = totalCompras ? (monto / totalCompras) * 100 : 0;
                const color = colorPorTexto(s);
                return (
                  <div key={s}>
                    <div className="flex items-center justify-between" style={{ fontSize: 13 }}>
                      <span style={{ fontWeight: 600, color: s === "Sin asignar" ? "#8A8570" : "#5A5647" }}>{s}</span>
                      <span className="cc-mono">{fmtUSD(monto)} <span style={{ color: "#8A8570" }}>({fmt(pct, 1)}%)</span></span>
                    </div>
                    <div style={{ background: "#EEEADA", borderRadius: 99, height: 8, marginTop: 4, overflow: "hidden" }}>
                      <div style={{ width: `${Math.min(pct, 100)}%`, background: color, height: "100%", borderRadius: 99 }} />
                    </div>
                  </div>
                );
              })}
          </div>
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Resumen general (todas las campañas y cultivos)                     */
/* ------------------------------------------------------------------ */
/* ------------------------------------------------------------------ */
/*  Órdenes de trabajo                                                  */
/* ------------------------------------------------------------------ */
const emptyItemOrden = () => ({ modo: "stock", insumoKey: "", nombrePendiente: "", unidadPendiente: "Litros", dosis: "", litrosReales: "" });

function estadoOrden(items) {
  if (!items.length) return "Sin ítems";
  const confirmados = items.filter((it) => it.confirmado).length;
  if (confirmados === 0) return "Pendiente";
  if (confirmados === items.length) return "Completada";
  return "Parcial";
}
const ESTADO_ORDEN_COLOR = { "Pendiente": "var(--gold)", "Parcial": "var(--frost)", "Completada": "var(--soil-light)", "Sin ítems": "#8A8570" };

function OrdenesTrabajoView({ campanias, cultivos, lotes, campos, stockInsumos, insumosCompras, gastosTodos, ordenes, api, gastosApiGlobal, recalcularConsumos, user, puedeEditar = true }) {
  const [mostrandoForm, setMostrandoForm] = useState(false);
  const [campaniaId, setCampaniaId] = useState("");
  const [cultivoIds, setCultivoIds] = useState([]);
  const [loteIdsSel, setLoteIdsSel] = useState([]);
  const [detalle, setDetalle] = useState("");
  const [valorLaborPorHa, setValorLaborPorHa] = useState("");
  const [fecha, setFecha] = useState("");
  const [socio, setSocio] = useState("");
  const [items, setItems] = useState([emptyItemOrden()]);
  const [guardando, setGuardando] = useState(false);
  const [mensaje, setMensaje] = useState("");
  const [confirmandoId, setConfirmandoId] = useState(null);
  const [editandoOrdenId, setEditandoOrdenId] = useState(null);
  const [repitiendoDe, setRepitiendoDe] = useState(null);
  const [busquedaLote, setBusquedaLote] = useState("");
  const [hectareasLote, setHectareasLote] = useState({});

  const cultivosDeCampania = cultivos.filter((c) => c.campaniaId === campaniaId);
  const tiposLaborSugeridos = Array.from(new Set(ordenes.map((o) => o.detalle).filter(Boolean)));
  const cultivosSel = cultivosDeCampania.filter((c) => cultivoIds.includes(c.id));
  // Cada lote elegido se asigna al primer cultivo (de los elegidos) que lo tiene; de ahí sale el reparto de la orden
  // Hectáreas que usa la orden de cada lote: por defecto el lote entero; se pueden bajar si la orden es solo de una parte
  const haUsadaDeLote = (l) => {
    const v = hectareasLote[l.id];
    return v !== undefined && String(v).trim() !== "" ? numLocal(v) : Number(l.hectareas || 0);
  };
  const repartoSel = (() => {
    const usados = new Set();
    return cultivosSel.map((c) => {
      const ids = loteIdsSel.filter((id) => (c.loteIds || []).includes(id) && !usados.has(id));
      ids.forEach((id) => usados.add(id));
      const superficie = lotes.filter((l) => ids.includes(l.id)).reduce((s, l) => s + haUsadaDeLote(l), 0);
      return { cultivoId: c.id, loteIds: ids, superficie };
    }).filter((r) => r.loteIds.length > 0);
  })();
  const superficieSel = repartoSel.reduce((s, r) => s + r.superficie, 0);

  const toggleLote = (id) => {
    if (loteIdsSel.includes(id)) setHectareasLote((h) => { const n = { ...h }; delete n[id]; return n; });
    setLoteIdsSel((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);
  };
  const setItem = (i, next) => setItems(items.map((it, idx) => (idx === i ? next : it)));
  const agregarItem = () => setItems([...items, emptyItemOrden()]);
  const quitarItem = (i) => setItems(items.filter((_, idx) => idx !== i));

  const elegirCampania = (id) => { setCampaniaId(id); setCultivoIds([]); setLoteIdsSel([]); setHectareasLote({}); };
  // Al tildar un cultivo se suman todos sus lotes; al destildarlo se sacan los que solo eran de ese cultivo
  const toggleCultivo = (id) => {
    const c = cultivos.find((x) => x.id === id);
    if (!c) return;
    if (cultivoIds.includes(id)) {
      const restantes = cultivosDeCampania.filter((x) => cultivoIds.includes(x.id) && x.id !== id);
      const lotesQueSiguen = new Set(restantes.flatMap((x) => x.loteIds || []));
      setCultivoIds(cultivoIds.filter((x) => x !== id));
      setLoteIdsSel(loteIdsSel.filter((l) => lotesQueSiguen.has(l) || !(c.loteIds || []).includes(l)));
    } else {
      setCultivoIds([...cultivoIds, id]);
      setLoteIdsSel(Array.from(new Set([...loteIdsSel, ...(c.loteIds || [])])));
    }
  };

  const [, ejecutarGuardadoOrden] = useGuardadoUnico();
  const guardar = () => ejecutarGuardadoOrden(guardarOrden);
  const guardarOrden = async () => {
    if (!repartoSel.length) { alert("Elegí al menos un cultivo y un lote."); return; }
    const lotesDeLaOrden = lotes.filter((l) => repartoSel.some((r) => r.loteIds.includes(l.id)));
    const loteSinHa = lotesDeLaOrden.find((l) => !(haUsadaDeLote(l) > 0));
    if (loteSinHa) { alert(`Poné las hectáreas de "${loteSinHa.nombre}" (mayores a 0), o sacá ese lote de la orden.`); return; }
    const lotePasado = lotesDeLaOrden.find((l) => Number(l.hectareas || 0) > 0 && haUsadaDeLote(l) > Number(l.hectareas) + 0.001);
    if (lotePasado) { alert(`Las hectáreas de "${lotePasado.nombre}" no pueden superar las del lote (${fmt(lotePasado.hectareas, 1)} ha).`); return; }
    if (!fecha) { alert("Ingresá la fecha de la orden."); return; }
    const validos = items.filter((it) => it.dosis && (it.modo === "pendiente" ? it.nombrePendiente.trim() : it.insumoKey));
    if (!validos.length) { alert("Agregá al menos un insumo con su dosis."); return; }
    if (validos.some((it) => Number(it.dosis) <= 0)) { alert("La dosis tiene que ser un número mayor a 0."); return; }
    setGuardando(true);
    const itemsGuardar = validos.map((it) => {
      const dosis = Number(it.dosis);
      const litrosCalculados = dosis * superficieSel;
      if (it.modo === "pendiente") {
        return {
          insumoNombre: it.nombrePendiente.trim(), puntoStockId: null, puntoStockNombre: "Pendiente de compra",
          unidad: it.unidadPendiente || "Litros", dosisPorHa: dosis, litrosCalculados, litrosReales: null, confirmado: false, gastoId: null,
          pendienteDeStock: true,
        };
      }
      const stock = stockInsumos.find((s) => normInsumo(s.nombre) === it.insumoKey);
      return {
        insumoNombre: stock?.nombre || "", puntoStockId: stock?.puntoStockId || null, puntoStockNombre: stock?.puntoStockNombre || "Sin punto asignado",
        unidad: stock?.unidad || "Litros", dosisPorHa: dosis, litrosCalculados, litrosReales: null, confirmado: false, gastoId: null,
        pendienteDeStock: false,
      };
    });
    const costoLaborCalculado = valorLaborPorHa ? Number(valorLaborPorHa) * superficieSel : null;

    if (editandoOrdenId) {
      await api.update(editandoOrdenId, {
        campaniaId, cultivoId: repartoSel[0].cultivoId, cultivoIds: repartoSel.map((r) => r.cultivoId), reparto: repartoSel,
        loteIds: repartoSel.flatMap((r) => r.loteIds), hectareasPorLote: Object.fromEntries(lotesDeLaOrden.map((l) => [l.id, haUsadaDeLote(l)])), superficie: superficieSel, detalle: detalle.trim(), fecha, socio: socio.trim(),
        valorLaborPorHa: valorLaborPorHa ? Number(valorLaborPorHa) : null, costoLaborCalculado,
        items: itemsGuardar,
      });
      setMensaje("Orden actualizada ✓");
    } else {
      const numero = Math.max(0, ...ordenes.map((o) => Number(o.numero) || 0)) + 1;
      await api.add({
        numero, campaniaId, cultivoId: repartoSel[0].cultivoId, cultivoIds: repartoSel.map((r) => r.cultivoId), reparto: repartoSel,
        loteIds: repartoSel.flatMap((r) => r.loteIds), hectareasPorLote: Object.fromEntries(lotesDeLaOrden.map((l) => [l.id, haUsadaDeLote(l)])), superficie: superficieSel, detalle: detalle.trim(), fecha, socio: socio.trim(),
        valorLaborPorHa: valorLaborPorHa ? Number(valorLaborPorHa) : null, costoLaborCalculado, laborConfirmada: false, laborGastoId: null,
        items: itemsGuardar,
      });
      setMensaje(`Orden N° ${numero} guardada ✓`);
    }
    setGuardando(false);
    setCampaniaId(""); setCultivoIds([]); setLoteIdsSel([]); setDetalle(""); setFecha(""); setSocio(""); setItems([emptyItemOrden()]); setValorLaborPorHa(""); setEditandoOrdenId(null); setRepitiendoDe(null); setBusquedaLote(""); setHectareasLote({});
    setMostrandoForm(false);
    setTimeout(() => setMensaje(""), 2500);
  };

  // "Plantillas": la orden más reciente de cada tipo de labor, para empezar una orden nueva copiándola
  const plantillasOrden = (() => {
    const mapa = {};
    [...ordenes].sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "") || (Number(b.numero) || 0) - (Number(a.numero) || 0)).forEach((o) => {
      const k = normInsumo(o.detalle || "sin tipo de labor");
      if (!mapa[k]) mapa[k] = o;
    });
    return Object.values(mapa);
  })();

  // Carga una orden existente en el formulario (la usan "Editar" y "Repetir")
  const cargarOrdenEnFormulario = (orden) => {
    setCampaniaId(orden.campaniaId || "");
    setCultivoIds(orden.cultivoIds && orden.cultivoIds.length ? orden.cultivoIds : (orden.cultivoId ? [orden.cultivoId] : []));
    setLoteIdsSel(orden.loteIds || []);
    setHectareasLote(orden.hectareasPorLote ? Object.fromEntries(Object.entries(orden.hectareasPorLote).map(([k, v]) => [k, String(v)])) : {});
    setDetalle(orden.detalle || "");
    setValorLaborPorHa(orden.valorLaborPorHa != null ? String(orden.valorLaborPorHa) : "");
    setFecha(orden.fecha || "");
    setSocio(orden.socio || "");
    setItems((orden.items && orden.items.length ? orden.items : [{}]).map((it) => (
      it.pendienteDeStock
        ? { modo: "pendiente", insumoKey: "", nombrePendiente: it.insumoNombre || "", unidadPendiente: it.unidad || "Litros", dosis: it.dosisPorHa != null ? String(it.dosisPorHa) : "", litrosReales: "" }
        : { modo: "stock", insumoKey: it.insumoNombre ? normInsumo(it.insumoNombre) : "", nombrePendiente: "", unidadPendiente: "Litros", dosis: it.dosisPorHa != null ? String(it.dosisPorHa) : "", litrosReales: "" }
    )));
    setMostrandoForm(true);
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const iniciarEdicion = (orden) => {
    setEditandoOrdenId(orden.id);
    setRepitiendoDe(null);
    cargarOrdenEnFormulario(orden);
  };
  // Repetir: arma una orden nueva con los mismos lotes, labor, valor e insumos con sus dosis; solo falta la fecha
  const repetirOrden = (orden) => {
    setEditandoOrdenId(null);
    cargarOrdenEnFormulario(orden);
    setFecha("");
    setRepitiendoDe(orden.numero || "anterior");
  };
  const cancelarEdicionOrden = () => {
    setEditandoOrdenId(null); setRepitiendoDe(null);
    setCampaniaId(""); setCultivoIds([]); setLoteIdsSel([]); setDetalle(""); setFecha(""); setSocio(""); setItems([emptyItemOrden()]); setValorLaborPorHa(""); setBusquedaLote(""); setHectareasLote({});
    setMostrandoForm(false);
  };

  const eliminarOrden = async (orden) => {
    if (!confirm("Esta orden se moverá a la papelera. También se van a borrar los gastos que generó, para no descontar el stock dos veces. ¿Continuar?")) return;
    const gastosDeLaOrden = gastosTodos.filter((g) => g.ordenTrabajoId === orden.id);
    // Borrar (papelera) los gastos que esta orden había generado
    await Promise.all(gastosDeLaOrden.map((g) => gastosApiGlobal.remove(g.id)));
    // Recalcular la cadena FIFO de cada insumo afectado, ya que se liberó stock que estaba consumido
    const combos = new Set(gastosDeLaOrden.filter((g) => g.insumoNombre).map((g) => `${g.insumoNombre}||${g.puntoStockId || ""}`));
    await Promise.all([...combos].map((key) => { const [nombre, punto] = key.split("||"); return recalcularConsumos(nombre, punto || null); }));
    // Dejar los ítems de la orden "sin confirmar", por si se restaura desde la Papelera más adelante
    const itemsReseteados = (orden.items || []).map((it) => ({ ...it, confirmado: false, litrosReales: null, gastoId: null }));
    await api.update(orden.id, { items: itemsReseteados, laborConfirmada: false, laborGastoId: null });
    await api.remove(orden.id);
  };

  // Crea el gasto de un insumo consumido en una orden. Si la orden tiene varios cultivos, reparte los litros
  // entre ellos según su superficie y crea un gasto por cada cultivo (cada uno descuenta del stock con FIFO).
  const crearGastosInsumo = async (orden, item, puntoStockId, puntoStockNombre, litros, sufijoDetalle = "", fechaReal = null) => {
    const reparto = repartoDeOrden(orden);
    const superficieTotal = reparto.reduce((s, r) => s + Number(r.superficie || 0), 0);
    const comprasRelevantes = insumosCompras.filter((x) => normInsumo(x.nombre) === normInsumo(item.insumoNombre));
    let acumulado = gastosTodos
      .filter((g) => normInsumo(g.insumoNombre) === normInsumo(item.insumoNombre))
      .reduce((s, g) => s + Number(g.litrosUsados || 0), 0);
    const ids = [];
    for (const r of reparto) {
      const litrosCultivo = superficieTotal > 0 ? litros * (Number(r.superficie || 0) / superficieTotal) : litros / reparto.length;
      if (!(litrosCultivo > 0)) continue;
      const fifo = costoFIFO(comprasRelevantes, acumulado, litrosCultivo);
      const nuevoGasto = await gastosApiGlobal.add({
        cultivoId: r.cultivoId, origen: item.insumoNombre,
        monto: fifo.costoTotal, detalle: orden.detalle ? `${orden.detalle} — ${item.insumoNombre}${sufijoDetalle}` : `Consumo de ${item.insumoNombre}${sufijoDetalle}`,
        fecha: fechaReal || orden.fechaReal || orden.fecha, usuario: user.email, insumoNombre: item.insumoNombre, litrosUsados: litrosCultivo,
        costoPorLitro: fifo.costoPromedioEfectivo, puntoStockId, puntoStockNombre: puntoStockNombre || "",
        categoriaGasto: "Insumos", socio: orden.socio || "", modoMonto: null, valorPorHectarea: null, ordenTrabajoId: orden.id, ordenNumero: orden.numero || null,
      });
      acumulado += litrosCultivo;
      ids.push(nuevoGasto.id);
    }
    await recalcularConsumos(item.insumoNombre, puntoStockId);
    return ids;
  };

  const confirmarLitros = async (orden, idx, valorCrudo, fechaReal = null) => {
    const litros = Number(valorCrudo);
    if (!litros || litros <= 0) { alert("Ingresá una cantidad mayor a 0."); return; }
    const item = orden.items[idx];
    setConfirmandoId(`${orden.id}-${idx}`);
    try {
      const puntoStockId = item.puntoStockId || null;
      const gastoIds = await crearGastosInsumo(orden, item, puntoStockId, item.puntoStockNombre || "", litros, "", fechaReal);
      const nuevosItems = orden.items.map((it, i) => (i === idx ? { ...it, litrosReales: litros, confirmado: true, gastoId: gastoIds[0] || null, gastoIds, fuentes: [{ puntoStockId, puntoStockNombre: item.puntoStockNombre || "", litros }] } : it));
      await api.update(orden.id, { items: nuevosItems, ...(fechaReal ? { fechaReal } : {}) });
    } finally { setConfirmandoId(null); }
  };

  // Igual que confirmarLitros, pero repartiendo el consumo entre varios puntos de stock del
  // mismo insumo (ej: compraste el mismo producto en dos lugares distintos y usaste de los dos)
  const confirmarLitrosSplit = async (orden, idx, splits, fechaReal = null) => {
    const splitsValidos = splits.filter((s) => s.puntoStockKey && Number(s.litros) > 0);
    if (!splitsValidos.length) { alert("Completá al menos un punto de stock con una cantidad mayor a 0."); return; }
    const item = orden.items[idx];
    setConfirmandoId(`${orden.id}-${idx}`);
    try {
      const fuentes = [];
      for (const s of splitsValidos) {
        const puntoStockId = s.puntoStockKey === "sin_punto" ? null : s.puntoStockKey;
        const gastoIds = await crearGastosInsumo(orden, item, puntoStockId, s.puntoStockNombre || "", Number(s.litros), ` (${s.puntoStockNombre})`, fechaReal);
        fuentes.push({ gastoIds, puntoStockId, puntoStockNombre: s.puntoStockNombre, litros: Number(s.litros) });
      }
      const totalLitros = fuentes.reduce((s, f) => s + f.litros, 0);
      const todosLosGastos = fuentes.flatMap((f) => f.gastoIds);
      const nuevosItems = orden.items.map((it, i) => (i === idx ? {
        ...it, litrosReales: totalLitros, confirmado: true, gastoId: todosLosGastos[0] || null, gastoIds: todosLosGastos, fuentes,
      } : it));
      await api.update(orden.id, { items: nuevosItems, ...(fechaReal ? { fechaReal } : {}) });
    } finally { setConfirmandoId(null); }
  };

  // Avisa si se va a confirmar más de lo que hay en stock (se puede confirmar igual)
  const confirmarSiHayStock = (stock, cantidad) => {
    if (!stock || !(cantidad > stock.disponible + 0.0001)) return true;
    return confirm(`Solo hay ${fmt(stock.disponible, 1)} ${abrevUnidad(stock.unidad)} en stock de ${stock.nombre} y vas a confirmar ${fmt(cantidad, 1)}. ¿Confirmar igual?`);
  };

  // Para un insumo marcado "pendiente de compra" que en realidad ya está en stock: lo asocia y lo confirma de una vez
  const asociarYConfirmarItem = async (orden, idx, stockKey, litros, fechaReal) => {
    const stock = stockInsumos.find((s) => normInsumo(s.nombre) === stockKey);
    if (!stock) return;
    setConfirmandoId(`${orden.id}-${idx}`);
    try {
      const itemAsociado = { ...orden.items[idx], insumoNombre: stock.nombre, puntoStockId: stock.puntoStockId || null, puntoStockNombre: stock.puntoStockNombre, unidad: stock.unidad, pendienteDeStock: false };
      const puntoStockId = itemAsociado.puntoStockId;
      const gastoIds = await crearGastosInsumo(orden, itemAsociado, puntoStockId, itemAsociado.puntoStockNombre || "", litros, "", fechaReal);
      const nuevosItems = orden.items.map((it, i) => (i === idx ? { ...itemAsociado, litrosReales: litros, confirmado: true, gastoId: gastoIds[0] || null, gastoIds, fuentes: [{ puntoStockId, puntoStockNombre: itemAsociado.puntoStockNombre || "", litros }] } : it));
      await api.update(orden.id, { items: nuevosItems, ...(fechaReal ? { fechaReal } : {}) });
    } finally { setConfirmandoId(null); }
  };

  const asociarItemAStock = async (orden, idx, stockKey) => {
    const stock = stockInsumos.find((s) => normInsumo(s.nombre) === stockKey);
    if (!stock) return;
    const nuevosItems = orden.items.map((it, i) => (i === idx ? {
      ...it, insumoNombre: stock.nombre, puntoStockId: stock.puntoStockId || null, puntoStockNombre: stock.puntoStockNombre, unidad: stock.unidad, pendienteDeStock: false,
    } : it));
    await api.update(orden.id, { items: nuevosItems });
  };

  const [confirmandoLaborId, setConfirmandoLaborId] = useState(null);

  // Antes de confirmar una labor o un insumo se pregunta qué día se hizo realmente, y los gastos quedan con esa fecha.
  // Si la orden ya tiene una fecha real (porque se confirmó otra parte antes), se ofrece esa misma.
  const [pedirFecha, setPedirFecha] = useState(null);
  const pedirFechaReal = (orden, titulo, accion) => {
    const hoy = hoyLocalISO();
    const sugerida = orden.fechaReal || (orden.fecha && orden.fecha <= hoy ? orden.fecha : hoy);
    setPedirFecha({ titulo, fecha: sugerida, accion });
  };
  const confirmarLabor = async (orden, fechaReal = null) => {
    if (!orden.valorLaborPorHa || orden.laborConfirmada) return;
    setConfirmandoLaborId(orden.id);
    try {
      // Un gasto de labor por cada cultivo de la orden, según las hectáreas que le tocan
      const ids = [];
      for (const r of repartoDeOrden(orden)) {
        const hectareas = Number(r.superficie || 0);
        const nuevoGasto = await gastosApiGlobal.add({
          cultivoId: r.cultivoId, origen: orden.detalle || "Labor", monto: Number(orden.valorLaborPorHa) * hectareas,
          detalle: orden.detalle || "Labor realizada", fecha: fechaReal || orden.fechaReal || orden.fecha, usuario: user.email,
          insumoNombre: null, litrosUsados: null, categoriaGasto: "Servicio", socio: orden.socio || "",
          modoMonto: "porHa", valorPorHectarea: orden.valorLaborPorHa, hectareasUsadas: hectareas, ordenTrabajoId: orden.id, ordenNumero: orden.numero || null,
        });
        ids.push(nuevoGasto.id);
      }
      await api.update(orden.id, { laborConfirmada: true, laborGastoId: ids[0] || null, laborGastoIds: ids, ...(fechaReal ? { fechaReal } : {}) });
    } finally { setConfirmandoLaborId(null); }
  };

  const exportarPDF = (orden) => {
    const campania = campanias.find((c) => c.id === orden.campaniaId);
    const cultivo = cultivos.find((c) => c.id === orden.cultivoId);
    const lotesDeOrden = lotes.filter((l) => (orden.loteIds || []).includes(l.id));
    // Agrupar los lotes por campo, para que quede claro a qué campo pertenece cada uno
    const gruposCampoLote = {};
    lotesDeOrden.forEach((l) => {
      const nombreCampo = l.campoId ? (campos.find((c) => c.id === l.campoId)?.nombre || "Campo eliminado") : "Sin campo asignado";
      (gruposCampoLote[nombreCampo] ||= []).push(etiquetaLoteDeOrden(orden, l));
    });
    const doc = new jsPDF();
    doc.setFontSize(16); doc.text(orden.numero ? `Orden de trabajo N° ${orden.numero}` : "Orden de trabajo", 14, 18);
    doc.setFontSize(10);
    let y = 28;
    const linea = (label, valor) => { doc.text(`${label}: ${valor}`, 14, y); y += 6; };
    linea("Campaña", campania ? (campania.nombre || campania.anio) : "-");
    const repartoPdf = repartoDeOrden(orden);
    linea(repartoPdf.length > 1 ? "Cultivos" : "Cultivo", nombresCultivosDeOrden(orden, cultivos) || (cultivo ? cultivo.nombre : "-"));
    if (Object.keys(gruposCampoLote).length) {
      doc.text("Campo y lotes:", 14, y); y += 6;
      Object.entries(gruposCampoLote).forEach(([nombreCampo, nombresLotes]) => {
        doc.text(`  • ${nombreCampo}: ${nombresLotes.join(", ")}`, 14, y); y += 6;
      });
    } else {
      linea("Lotes", "-");
    }
    linea("Superficie", `${fmt(orden.superficie, 1)} ha`);
    if (repartoPdf.length > 1) {
      repartoPdf.forEach((r) => {
        const nom = cultivos.find((x) => x.id === r.cultivoId)?.nombre || "Cultivo eliminado";
        doc.text(`  • ${nom}: ${fmt(r.superficie, 1)} ha`, 14, y); y += 6;
      });
    }
    linea("Fecha", orden.fecha || "-");
    if (orden.detalle) linea("Detalle", orden.detalle);
    y += 2;
    autoTable(doc, {
      startY: y,
      head: [["Insumo", "Stock", "Dosis / ha", "Litros necesarios", "Litros reales"]],
      body: (orden.items || []).map((it) => [
        it.insumoNombre, it.puntoStockNombre || "-", `${fmt(it.dosisPorHa, 2)} ${abrevUnidad(it.unidad)}/ha`,
        `${fmt(it.litrosCalculados, 1)} ${abrevUnidad(it.unidad)}`, it.confirmado ? `${fmt(it.litrosReales, 1)} ${abrevUnidad(it.unidad)}` : "______________",
      ]),
      styles: { fontSize: 9 },
      headStyles: { fillColor: [44, 58, 36] },
    });
    doc.save(`orden_${orden.numero ? "N" + orden.numero + "_" : ""}${(repartoPdf.length > 1 ? "varios_cultivos" : (cultivo?.nombre || "trabajo")).replace(/\s+/g, "_")}_${orden.fecha || ""}.pdf`);
  };

  return (
    <div className="space-y-5">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Órdenes de trabajo</div>
          <div style={{ fontSize: 12.5, color: "#8A8570" }}>Precargá la labor con la dosis, imprimí la orden, y después cargá los litros reales usados para que se descuenten del stock solos.</div>
        </div>
        {puedeEditar && <button className="cc-btn cc-btn-primary" onClick={() => { if (mostrandoForm) cancelarEdicionOrden(); else setMostrandoForm(true); }}><Plus size={18} /> {mostrandoForm ? "Cerrar" : "Nueva orden"}</button>}
      </div>

      {pedirFecha && (
        <div onClick={() => setPedirFecha(null)} style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.45)", zIndex: 2000, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <div className="cc-card p-5" onClick={(e) => e.stopPropagation()} style={{ width: 340, maxWidth: "100%" }}>
            <div className="cc-h" style={{ fontSize: 16, fontWeight: 600 }}>{pedirFecha.titulo}</div>
            <div style={{ fontSize: 12.5, color: "#8A8570", margin: "4px 0 10px" }}>¿Qué día se hizo realmente? Los gastos quedan cargados con esa fecha.</div>
            <input className="cc-input" type="date" value={pedirFecha.fecha} onChange={(e) => setPedirFecha({ ...pedirFecha, fecha: e.target.value })} autoFocus />
            <div className="flex gap-2 mt-4 justify-end">
              <button className="cc-btn cc-btn-ghost" onClick={() => setPedirFecha(null)}>Cancelar</button>
              <button className="cc-btn cc-btn-primary" disabled={!pedirFecha.fecha} onClick={() => { const p = pedirFecha; setPedirFecha(null); p.accion(p.fecha); }}><CheckCircle2 size={16} /> Confirmar</button>
            </div>
          </div>
        </div>
      )}

      {mostrandoForm && puedeEditar && (
        <div className="cc-card p-4 space-y-4">
          {editandoOrdenId && (
            <div className="flex items-center gap-2" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "6px 10px", fontSize: 12.5, color: "#7A5A1E" }}>
              <Pencil size={16} /> Editando una orden ya guardada. Su número no cambia.
            </div>
          )}
          {repitiendoDe && !editandoOrdenId && (
            <div className="flex items-center gap-2" style={{ background: "#E8F0EA", border: "1px solid var(--soil-light)", borderRadius: 8, padding: "6px 10px", fontSize: 12.5, color: "#2F4A2A" }}>
              <Copy size={16} /> Nueva orden copiada de la N° {repitiendoDe}. Poné la fecha y cambiá los lotes, las hectáreas o las dosis si hace falta.
            </div>
          )}
          {!editandoOrdenId && plantillasOrden.length > 0 && (
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Empezar desde una orden anterior (opcional)</label>
              <select className="cc-input" value="" onChange={(e) => { const o = ordenes.find((x) => x.id === e.target.value); if (o) repetirOrden(o); }}>
                <option value="">Elegir una labor ya hecha para copiarla...</option>
                {plantillasOrden.map((o) => (
                  <option key={o.id} value={o.id}>{(o.detalle || "Sin tipo de labor")} · N° {o.numero} · {o.fecha} · {nombresCultivosDeOrden(o, cultivos) || "cultivo eliminado"} · {(o.items || []).length} insumo{(o.items || []).length === 1 ? "" : "s"}</option>
                ))}
              </select>
              <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 2 }}>Copia los lotes, la labor, el valor por hectárea y los insumos con sus dosis. Después cambiás la fecha y lo que haga falta.</div>
            </div>
          )}
          <div className="grid gap-3" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(180px,1fr))" }}>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Campaña</label>
              <select className="cc-input" value={campaniaId} onChange={(e) => elegirCampania(e.target.value)}>
                <option value="">Elegir...</option>
                {[...campanias].sort((a, b) => b.anio - a.anio).map((c) => <option key={c.id} value={c.id}>{c.nombre || c.anio}</option>)}
              </select>
            </div>
            <div style={{ gridColumn: "span 2" }}>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Cultivos <span style={{ fontWeight: 400 }}>(podés elegir más de uno)</span></label>
              {!campaniaId ? (
                <div style={{ fontSize: 12.5, color: "#8A8570", padding: "10px 0" }}>Elegí una campaña primero</div>
              ) : cultivosDeCampania.length === 0 ? (
                <div style={{ fontSize: 12.5, color: "#8A8570", padding: "10px 0" }}>Esta campaña todavía no tiene cultivos.</div>
              ) : (
                <div className="flex flex-wrap gap-1 mt-1">
                  {cultivosDeCampania.map((c) => {
                    const sel = cultivoIds.includes(c.id);
                    return (
                      <button key={c.id} type="button" onClick={() => toggleCultivo(c.id)} className="cc-btn" style={{ padding: "7px 10px", fontSize: 12.5, background: sel ? "var(--soil)" : "#fff", color: sel ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>
                        {sel ? <CheckCircle2 size={14} /> : <Sprout size={14} />} {c.nombre}
                      </button>
                    );
                  })}
                </div>
              )}
            </div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Fecha</label>
              <input className="cc-input" type="date" value={fecha} onChange={(e) => setFecha(e.target.value)} />
            </div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Socio que aporta (opcional)</label>
              <input className="cc-input" value={socio} onChange={(e) => setSocio(e.target.value)} placeholder="Ej: Juan Pérez" />
            </div>
          </div>

          {cultivosSel.length > 0 && (
            <div>
              <div className="flex items-center justify-between">
                <label style={{ fontSize: 12, color: "#8A8570" }}>Lotes de esta orden</label>
                <span className="cc-mono" style={{ fontSize: 13, fontWeight: 700, color: "var(--frost)" }}>{repartoSel.reduce((s, r) => s + r.loteIds.length, 0)} lotes · {fmt(superficieSel, 1)} ha</span>
              </div>
              <div style={{ position: "relative", maxWidth: 320, marginTop: 6 }}>
                <Search size={15} color="#8A8570" style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", pointerEvents: "none" }} />
                <input className="cc-input" style={{ paddingLeft: 32, paddingTop: 7, paddingBottom: 7, fontSize: 13 }} value={busquedaLote} onChange={(e) => setBusquedaLote(e.target.value)} placeholder="Buscar lote o campo..." />
              </div>
              <div className="space-y-2 mt-2">
                {cultivosSel.map((cv) => {
                  const textoBusqueda = busquedaLote.trim().toLowerCase();
                  const todosLosLotes = lotes.filter((l) => (cv.loteIds || []).includes(l.id));
                  const lotesDelCultivo = textoBusqueda
                    ? todosLosLotes.filter((l) => (l.nombre || "").toLowerCase().includes(textoBusqueda) || (campos.find((x) => x.id === l.campoId)?.nombre || "").toLowerCase().includes(textoBusqueda))
                    : todosLosLotes;
                  const parte = repartoSel.find((r) => r.cultivoId === cv.id);
                  return (
                    <div key={cv.id}>
                      {cultivosSel.length > 1 && (
                        <div style={{ fontSize: 11, fontWeight: 700, color: "#8A8570", textTransform: "uppercase", letterSpacing: ".03em", marginBottom: 3 }}>
                          {cv.nombre} <span style={{ fontWeight: 400, textTransform: "none" }}>· {fmt(parte ? parte.superficie : 0, 1)} ha</span>
                        </div>
                      )}
                      {lotesDelCultivo.length === 0 ? (
                        <div style={{ fontSize: 12.5, color: "#8A8570" }}>{todosLosLotes.length === 0 ? "Este cultivo todavía no tiene lotes asociados." : "Ningún lote coincide con la búsqueda."}</div>
                      ) : (
                        <div className="flex flex-wrap gap-2">
                          {lotesDelCultivo.map((l) => {
                            const sel = loteIdsSel.includes(l.id);
                            return (
                              <button key={l.id} type="button" onClick={() => toggleLote(l.id)} className="cc-btn" style={{ padding: "6px 10px", fontSize: 12.5, background: sel ? "var(--soil)" : "#fff", color: sel ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>
                                {sel ? <CheckCircle2 size={14} /> : <MapPin size={14} />} {l.nombre} ({fmt(l.hectareas, 1)} ha)
                              </button>
                            );
                          })}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
              <div className="mt-3 p-2" style={{ background: "#fff", border: "1px solid var(--line)", borderRadius: 8 }}>
                <div style={{ fontSize: 11.5, fontWeight: 700, color: "#5A5647" }}>Hectáreas de esta orden</div>
                <div style={{ fontSize: 11, color: "#8A8570", margin: "2px 0 6px" }}>Si la orden es solo de una parte del lote, cambiá las hectáreas. Los litros, el costo de la labor y los gastos se calculan con estas hectáreas.</div>
                <div className="space-y-1">
                  {lotes.filter((l) => repartoSel.some((r) => r.loteIds.includes(l.id))).map((l) => {
                    const parcial = haUsadaDeLote(l) < Number(l.hectareas || 0) - 0.001;
                    return (
                      <div key={l.id} className="flex items-center justify-between gap-2">
                        <span style={{ fontSize: 12.5 }}>{l.nombre} <span style={{ color: "#8A8570", fontSize: 11 }}>· lote de {fmt(l.hectareas, 1)} ha</span></span>
                        <div className="flex items-center gap-1">
                          <input className="cc-input" style={{ padding: "6px 8px", fontSize: 13, width: 90, textAlign: "right", borderColor: parcial ? "var(--gold)" : undefined }} type="text" inputMode="decimal"
                            placeholder={fmt(l.hectareas, 1)} value={hectareasLote[l.id] ?? ""} onChange={(e) => setHectareasLote({ ...hectareasLote, [l.id]: e.target.value })} />
                          <span style={{ fontSize: 12, color: "#8A8570" }}>ha</span>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
              {cultivosSel.length > 1 && <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 6 }}>Los litros y el costo de la labor se reparten entre los cultivos según las hectáreas de cada uno.</div>}
            </div>
          )}

          <div className="grid gap-3" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(200px,1fr))" }}>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Tipo de labor (opcional)</label>
              <input className="cc-input" list="tipos-labor" value={detalle} onChange={(e) => setDetalle(e.target.value)} placeholder="Ej: Pulverización barbecho, Siembra..." />
              <datalist id="tipos-labor">{tiposLaborSugeridos.map((t) => <option key={t} value={t} />)}</datalist>
              <div style={{ fontSize: 11, color: "#8A8570", marginTop: 3 }}>Lo que escribas queda guardado para la próxima vez.</div>
            </div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Valor de la labor (U$S/ha, opcional)</label>
              <input className="cc-input" type="number" value={valorLaborPorHa} onChange={(e) => setValorLaborPorHa(e.target.value)} placeholder="Ej: 12" />
              {valorLaborPorHa && superficieSel > 0 && (
                <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 3 }}>
                  {fmt(superficieSel, 1)} ha × {fmtUSD(Number(valorLaborPorHa))} = <b style={{ color: "var(--ink)" }}>{fmtUSD(Number(valorLaborPorHa) * superficieSel)}</b>
                </div>
              )}
            </div>
          </div>

          <div>
            <div style={{ fontSize: 12, color: "#8A8570", marginBottom: 4 }}>Insumos a aplicar</div>
            <div className="space-y-3">
              {items.map((it, i) => {
                const stock = stockInsumos.find((s) => normInsumo(s.nombre) === it.insumoKey);
                const unidadDosis = it.modo === "pendiente" ? it.unidadPendiente : stock?.unidad;
                const litrosCalc = it.dosis && superficieSel ? Number(it.dosis) * superficieSel : null;
                return (
                  <div key={i} className="p-3" style={{ background: "#F7F5EC", borderRadius: 8, border: "1px solid var(--line)" }}>
                    <div className="flex gap-1 mb-2">
                      <button type="button" onClick={() => setItem(i, { ...it, modo: "stock" })} className="cc-btn" style={{ padding: "5px 10px", fontSize: 11.5, background: it.modo !== "pendiente" ? "var(--soil)" : "#fff", color: it.modo !== "pendiente" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Ya lo tengo en stock</button>
                      <button type="button" onClick={() => setItem(i, { ...it, modo: "pendiente" })} className="cc-btn" style={{ padding: "5px 10px", fontSize: 11.5, background: it.modo === "pendiente" ? "var(--gold)" : "#fff", color: it.modo === "pendiente" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Todavía no lo tengo (voy a comprarlo)</button>
                    </div>
                    <div className="flex gap-2 items-end flex-wrap">
                      {it.modo === "pendiente" ? (
                        <>
                          <div style={{ flex: 2, minWidth: 180 }}>
                            <label style={{ fontSize: 11, color: "#8A8570" }}>Nombre del insumo a comprar</label>
                            <input className="cc-input" value={it.nombrePendiente} onChange={(e) => setItem(i, { ...it, nombrePendiente: e.target.value })} placeholder="Ej: Glifosato" />
                          </div>
                          <div style={{ width: 110 }}>
                            <label style={{ fontSize: 11, color: "#8A8570" }}>Unidad</label>
                            <select className="cc-input" value={it.unidadPendiente} onChange={(e) => setItem(i, { ...it, unidadPendiente: e.target.value })}>
                              {UNIDADES_INSUMO.map((u) => <option key={u} value={u}>{u}</option>)}
                            </select>
                          </div>
                        </>
                      ) : (
                        <div style={{ flex: 2, minWidth: 200 }}>
                          <label style={{ fontSize: 11, color: "#8A8570" }}>Insumo</label>
                          <select className="cc-input" value={it.insumoKey} onChange={(e) => setItem(i, { ...it, insumoKey: e.target.value })}>
                            <option value="">Elegir...</option>
                            {[...stockInsumos].sort((a, b) => a.nombre.localeCompare(b.nombre)).map((s) => (
                              <option key={normInsumo(s.nombre)} value={normInsumo(s.nombre)}>
                                {s.nombre} ({fmt(s.disponible, 1)} {abrevUnidad(s.unidad)} disp.)
                              </option>
                            ))}
                          </select>
                        </div>
                      )}
                      <div style={{ width: 130 }}>
                        <label style={{ fontSize: 11, color: "#8A8570" }}>Dosis{unidadDosis ? ` (${abrevUnidad(unidadDosis)}/ha)` : "/ha"}</label>
                        <input className="cc-input" type="number" value={it.dosis} onChange={(e) => setItem(i, { ...it, dosis: e.target.value })} />
                      </div>
                      <div style={{ width: 150, fontSize: 12.5, color: "#8A8570" }}>
                        Litros necesarios<br />
                        <b style={{ color: "var(--ink)" }}>{litrosCalc !== null ? `${fmt(litrosCalc, 1)} ${abrevUnidad(unidadDosis)}` : "-"}</b>
                      </div>
                      {items.length > 1 && <button onClick={() => quitarItem(i)}><X size={19} color="var(--rust)" /></button>}
                    </div>
                  </div>
                );
              })}
            </div>
            <button className="cc-btn cc-btn-ghost mt-2" onClick={agregarItem}><Plus size={17} /> Agregar otro insumo</button>
          </div>

          <div className="flex items-center gap-3 flex-wrap">
            <button className="cc-btn cc-btn-primary" onClick={guardar} disabled={guardando}>
              {guardando ? <Loader2 size={18} className="animate-spin" /> : editandoOrdenId ? <Pencil size={18} /> : <Plus size={18} />} {editandoOrdenId ? "Guardar cambios" : "Guardar orden"}
            </button>
            {editandoOrdenId && <button className="cc-btn cc-btn-ghost" onClick={cancelarEdicionOrden}><X size={18} /> Cancelar</button>}
            {mensaje && <span style={{ color: "var(--soil-light)", fontWeight: 700, fontSize: 13.5 }}>{mensaje}</span>}
          </div>
        </div>
      )}

      {ordenes.length === 0 ? (
        <EmptyState icon={ClipboardList} title="Sin órdenes de trabajo" text="Creá tu primera orden para precargar una labor con su dosis y calcular los litros necesarios." />
      ) : (
        <div className="space-y-4">
          {[...ordenes].sort((a, b) => (Number(b.numero) || 0) - (Number(a.numero) || 0)).map((orden) => {
            const campania = campanias.find((c) => c.id === orden.campaniaId);
            const cultivo = cultivos.find((c) => c.id === orden.cultivoId);
            const nombresLotes = lotes.filter((l) => (orden.loteIds || []).includes(l.id)).map((l) => etiquetaLoteDeOrden(orden, l)).join(", ");
            const estado = estadoOrden(orden.items || []);
            const colorOrden = orden.numero ? colorPorTexto(`orden-${orden.numero}`) : "#2C3A24";
            return (
              <div key={orden.id} className="cc-card p-4" style={{ borderLeft: `5px solid ${colorOrden}` }}>
                <div className="flex items-start justify-between flex-wrap gap-2 mb-3">
                  <div>
                    <div className="cc-h" style={{ fontSize: 16, fontWeight: 600 }}>
                      {orden.numero && <span className="cc-chip" style={{ background: colorOrden, color: "#fff", marginRight: 8 }}>N° {orden.numero}</span>}
                      {nombresCultivosDeOrden(orden, cultivos) || "Cultivo eliminado"} <span style={{ color: "#8A8570", fontWeight: 400, fontSize: 13 }}>· {campania ? (campania.nombre || campania.anio) : "-"}</span>
                    </div>
                    <div style={{ fontSize: 12.5, color: "#8A8570" }}>{orden.fecha}{orden.fechaReal && orden.fechaReal !== orden.fecha ? ` (realizada el ${orden.fechaReal})` : ""} · {nombresLotes || "sin lotes"} · {fmt(orden.superficie, 1)} ha{orden.detalle ? ` · ${orden.detalle}` : ""}</div>
                  </div>
                  <div className="flex items-center gap-2">
                    <span className="cc-chip" style={{ background: ESTADO_ORDEN_COLOR[estado] + "22", color: ESTADO_ORDEN_COLOR[estado] }}>{estado}</span>
                    <button className="cc-btn cc-btn-ghost" onClick={() => exportarPDF(orden)}><FileDown size={16} /> PDF</button>
                    {puedeEditar && <button onClick={() => repetirOrden(orden)} title="Repetir esta orden (copia lotes, labor e insumos; solo cambiás la fecha)"><Copy size={17} color="#8A8570" /></button>}
                    {puedeEditar && estado === "Pendiente" && !orden.laborConfirmada && (
                      <button onClick={() => iniciarEdicion(orden)} title="Editar orden"><Pencil size={17} color="var(--frost)" /></button>
                    )}
                    {puedeEditar && <button onClick={() => eliminarOrden(orden)} title="Eliminar"><Trash2 size={17} color="var(--rust)" /></button>}
                  </div>
                </div>
                <div className="cc-card overflow-hidden" style={{ border: "1px solid var(--line)" }}>
                  <table className="w-full" style={{ fontSize: 12.5 }}>
                    <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}>
                      <th className="px-3 py-2">Insumo</th><th className="px-3 py-2">Stock</th>
                      <th className="px-3 py-2 text-right">Dosis/ha</th><th className="px-3 py-2 text-right">Litros necesarios</th>
                      <th className="px-3 py-2 text-right">Litros reales</th><th className="px-3 py-2"></th>
                    </tr></thead>
                    <tbody>
                      {(orden.items || []).map((it, idx) => (
                        <ItemOrdenFila key={idx} item={it} onConfirmar={(valor) => {
                          if (!(Number(valor) > 0)) { alert("Ingresá una cantidad mayor a 0."); return; }
                          const st = stockInsumos.find((s) => normInsumo(s.nombre) === normInsumo(it.insumoNombre));
                          if (!confirmarSiHayStock(st, Number(valor))) return;
                          pedirFechaReal(orden, `Confirmar ${it.insumoNombre}`, (f) => confirmarLitros(orden, idx, valor, f));
                        }}
                        onAsociarYConfirmar={(key, litros) => {
                          if (!(Number(litros) > 0)) { alert("Ingresá una cantidad mayor a 0."); return; }
                          const st = stockInsumos.find((s) => normInsumo(s.nombre) === key);
                          if (!confirmarSiHayStock(st, Number(litros))) return;
                          pedirFechaReal(orden, `Confirmar ${st?.nombre || it.insumoNombre}`, (f) => asociarYConfirmarItem(orden, idx, key, Number(litros), f));
                        }} onConfirmarSplit={(splits) => pedirFechaReal(orden, `Confirmar ${it.insumoNombre}`, (f) => confirmarLitrosSplit(orden, idx, splits, f))} onAsociar={(key) => asociarItemAStock(orden, idx, key)} stockInsumos={stockInsumos} procesando={confirmandoId === `${orden.id}-${idx}`} puedeEditar={puedeEditar} />
                      ))}
                    </tbody>
                  </table>
                </div>

                {orden.valorLaborPorHa ? (
                  <div className="flex items-center justify-between flex-wrap gap-2 mt-3 p-3" style={{ background: orden.laborConfirmada ? "#EEF4EA" : "#FDF3E0", borderRadius: 8, border: `1px solid ${orden.laborConfirmada ? "var(--soil-light)" : "var(--gold)"}` }}>
                    <div style={{ fontSize: 12.5 }}>
                      <b>Costo de la labor</b> ({orden.detalle || "sin detalle"}): {fmt(orden.superficie, 1)} ha × {fmtUSD(orden.valorLaborPorHa)}/ha = <b className="cc-mono">{fmtUSD(orden.costoLaborCalculado)}</b>
                    </div>
                    {orden.laborConfirmada ? (
                      <span style={{ color: "var(--soil-light)", fontWeight: 700, fontSize: 12.5, display: "flex", alignItems: "center", gap: 4 }}><CheckCircle2 size={15} /> Cargado a gastos</span>
                    ) : puedeEditar && (
                      <button className="cc-btn cc-btn-primary" style={{ padding: "6px 12px", fontSize: 12.5 }} onClick={() => pedirFechaReal(orden, "Confirmar labor realizada", (f) => confirmarLabor(orden, f))} disabled={confirmandoLaborId === orden.id}>
                        {confirmandoLaborId === orden.id ? <Loader2 size={14} className="animate-spin" /> : <CheckCircle2 size={14} />} Confirmar labor realizada
                      </button>
                    )}
                  </div>
                ) : null}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

function ItemOrdenFila({ item, onConfirmar, onConfirmarSplit, onAsociar, onAsociarYConfirmar, stockInsumos, procesando, puedeEditar }) {
  const [valor, setValor] = useState(item.litrosReales != null ? String(item.litrosReales) : "");
  const [asociando, setAsociando] = useState(false);
  const [stockKey, setStockKey] = useState("");
  const [modoSplit, setModoSplit] = useState(false);
  const [splits, setSplits] = useState([{ puntoStockKey: "", puntoStockNombre: "", litros: "" }]);
  const [enfocado, setEnfocado] = useState(false);
  const [litrosPendiente, setLitrosPendiente] = useState("");

  // Lo que hay en stock de este insumo (se muestra al tocar el casillero de litros reales)
  const stockDelItem = stockInsumos.find((s) => normInsumo(s.nombre) === normInsumo(item.insumoNombre));
  const cantidadActual = valor !== "" ? Number(valor) : Number(item.litrosCalculados || 0);
  const excedeStock = !!stockDelItem && cantidadActual > stockDelItem.disponible + 0.0001;

  if (item.pendienteDeStock && !item.confirmado) {
    // Si en realidad el insumo ya está en stock: se elige cuál es, se ve cuánto hay y se confirma de una vez
    const stockElegido = stockInsumos.find((s) => normInsumo(s.nombre) === stockKey);
    const litrosAConfirmar = litrosPendiente !== "" ? Number(litrosPendiente) : Number(item.litrosCalculados || 0);
    const pasaStock = !!stockElegido && litrosAConfirmar > stockElegido.disponible + 0.0001;
    return (
      <tr style={{ borderTop: "1px solid var(--line)", background: "#FDF3E0" }}>
        <td className="px-3 py-2">
          {item.insumoNombre}
          <span className="cc-chip" style={{ background: "#F0DDB0", color: "#7A5A1E", marginLeft: 6 }}>Pendiente de compra</span>
        </td>
        <td className="px-3 py-2" colSpan={puedeEditar ? 1 : 2} style={{ color: "#8A8570" }}>Todavía no está en stock</td>
        <td className="px-3 py-2 text-right cc-mono">{fmt(item.dosisPorHa, 2)} {abrevUnidad(item.unidad)}</td>
        <td className="px-3 py-2 text-right cc-mono">{fmt(item.litrosCalculados, 1)} {abrevUnidad(item.unidad)}</td>
        {puedeEditar ? (
          <>
            <td className="px-3 py-2 text-right">
              {asociando ? (
                <div className="space-y-1">
                  <select className="cc-input" style={{ padding: "5px 8px", fontSize: 12 }} value={stockKey} onChange={(e) => setStockKey(e.target.value)}>
                    <option value="">Elegir el insumo que tengo...</option>
                    {[...stockInsumos].sort((a, b) => a.nombre.localeCompare(b.nombre)).map((s) => (
                      <option key={normInsumo(s.nombre)} value={normInsumo(s.nombre)}>
                        {s.nombre} ({fmt(s.disponible, 1)} {abrevUnidad(s.unidad)} disp.)
                      </option>
                    ))}
                  </select>
                  {stockElegido && (
                    <div style={{ fontSize: 11, color: pasaStock ? "var(--rust)" : "#5A5647" }}>
                      En stock: <b>{fmt(stockElegido.disponible, 1)} {abrevUnidad(stockElegido.unidad)}</b>{pasaStock ? " · te pasás" : ""}
                    </div>
                  )}
                  <input className="cc-input" type="number" style={{ padding: "5px 8px", fontSize: 12.5, width: 110 }} value={litrosPendiente} placeholder={`Litros: ${fmt(item.litrosCalculados, 1)}`} onChange={(e) => setLitrosPendiente(e.target.value)} />
                </div>
              ) : null}
            </td>
            <td className="px-3 py-2 text-right">
              {!asociando ? (
                <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => setAsociando(true)}>Ya lo tengo en stock</button>
              ) : (
                <div className="flex gap-1 justify-end flex-wrap">
                  <button className="cc-btn cc-btn-primary" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => stockKey && onAsociarYConfirmar(stockKey, litrosAConfirmar)} disabled={!stockKey || procesando}>
                    {procesando ? <Loader2 size={14} className="animate-spin" /> : <CheckCircle2 size={14} />} Confirmar
                  </button>
                  <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => stockKey && onAsociar(stockKey)} disabled={!stockKey || procesando} title="Solo vincula el insumo con el stock, sin confirmar todavía">Solo asociar</button>
                  <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => setAsociando(false)}>Cancelar</button>
                </div>
              )}
            </td>
          </>
        ) : <td className="px-3 py-2" colSpan={2}></td>}
      </tr>
    );
  }

  // Otros puntos de stock donde también hay (o hubo) este mismo insumo — para poder repartir el consumo
  const opcionesPunto = stockInsumos.filter((s) => s.nombre === item.insumoNombre);
  const setSplit = (i, next) => setSplits(splits.map((s, idx) => (idx === i ? next : s)));
  const agregarSplit = () => setSplits([...splits, { puntoStockKey: "", puntoStockNombre: "", litros: "" }]);
  const quitarSplit = (i) => setSplits(splits.filter((_, idx) => idx !== i));
  const totalSplit = splits.reduce((s, x) => s + (Number(x.litros) || 0), 0);
  const guardarSplit = () => {
    const splitsConNombre = splits.map((s) => {
      const opt = opcionesPunto.find((o) => `${o.puntoStockId || "sin_punto"}` === s.puntoStockKey);
      return { ...s, puntoStockNombre: opt?.puntoStockNombre || "Sin punto asignado" };
    });
    onConfirmarSplit(splitsConNombre);
  };

  return (
    <>
      <tr style={{ borderTop: "1px solid var(--line)" }}>
        <td className="px-3 py-2">{item.insumoNombre}</td>
        <td className="px-3 py-2" style={{ color: "#5A5647" }}>{item.confirmado && item.fuentes && item.fuentes.length > 1 ? "Varios puntos" : item.puntoStockNombre}</td>
        <td className="px-3 py-2 text-right cc-mono">{fmt(item.dosisPorHa, 2)} {abrevUnidad(item.unidad)}</td>
        <td className="px-3 py-2 text-right cc-mono">{fmt(item.litrosCalculados, 1)} {abrevUnidad(item.unidad)}</td>
        <td className="px-3 py-2 text-right">
          {item.confirmado ? (
            <span className="cc-mono" style={{ color: "var(--soil-light)", fontWeight: 700 }}>{fmt(item.litrosReales, 1)} {abrevUnidad(item.unidad)} ✓</span>
          ) : !modoSplit ? (
            <>
              <input className="cc-input" style={{ padding: "5px 8px", fontSize: 12.5, width: 110, borderColor: excedeStock ? "var(--rust)" : undefined }} type="number" value={valor}
                placeholder={fmt(item.litrosCalculados, 1)} onChange={(e) => setValor(e.target.value)} onFocus={() => setEnfocado(true)} onBlur={() => setEnfocado(false)} />
              {stockDelItem && (enfocado || excedeStock) && (
                <div style={{ fontSize: 11, marginTop: 3, color: excedeStock ? "var(--rust)" : "#5A5647", whiteSpace: "nowrap" }}>
                  En stock: <b>{fmt(stockDelItem.disponible, 1)} {abrevUnidad(stockDelItem.unidad)}</b>{excedeStock ? " · te pasás" : ""}
                </div>
              )}
            </>
          ) : (
            <span style={{ fontSize: 11.5, color: "#8A8570" }}>Ver abajo</span>
          )}
        </td>
        <td className="px-3 py-2 text-right">
          {!item.confirmado && puedeEditar && !modoSplit && (
            <button className="cc-btn cc-btn-primary" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => onConfirmar(valor || item.litrosCalculados)} disabled={procesando}>
              {procesando ? <Loader2 size={14} className="animate-spin" /> : <CheckCircle2 size={14} />} Guardar
            </button>
          )}
        </td>
      </tr>
      {!item.confirmado && puedeEditar && !modoSplit && opcionesPunto.length > 1 && (
        <tr>
          <td colSpan={6} className="px-3" style={{ paddingBottom: 8, paddingTop: 0 }}>
            <button onClick={() => setModoSplit(true)} style={{ fontSize: 11.5, color: "var(--frost)" }}>¿Lo usaste de más de un punto de stock?</button>
          </td>
        </tr>
      )}
      {!item.confirmado && puedeEditar && modoSplit && (
        <tr>
          <td colSpan={6} className="px-3 py-2" style={{ background: "#F7F5EC" }}>
            <div style={{ fontSize: 11.5, color: "#8A8570", marginBottom: 6 }}>Repartí los {fmt(item.litrosCalculados, 1)} {abrevUnidad(item.unidad)} necesarios entre los puntos de stock que usaste:</div>
            <div className="space-y-2">
              {splits.map((s, i) => (
                <div key={i} className="flex gap-2 items-center flex-wrap">
                  <select className="cc-input" style={{ padding: "5px 8px", fontSize: 12, width: 220 }} value={s.puntoStockKey} onChange={(e) => setSplit(i, { ...s, puntoStockKey: e.target.value })}>
                    <option value="">Elegir punto de stock...</option>
                    {opcionesPunto.map((o) => (
                      <option key={o.puntoStockId || "sin_punto"} value={o.puntoStockId || "sin_punto"}>
                        {o.puntoStockNombre} ({fmt(o.disponible, 1)} {abrevUnidad(o.unidad)} disp.)
                      </option>
                    ))}
                  </select>
                  <input className="cc-input" style={{ padding: "5px 8px", fontSize: 12, width: 100 }} type="number" value={s.litros} onChange={(e) => setSplit(i, { ...s, litros: e.target.value })} placeholder="Litros" />
                  {splits.length > 1 && <button onClick={() => quitarSplit(i)}><X size={14} color="var(--rust)" /></button>}
                </div>
              ))}
            </div>
            <div className="flex items-center gap-2 mt-2 flex-wrap">
              <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 11.5 }} onClick={agregarSplit}><Plus size={13} /> Agregar otro punto</button>
              <span style={{ fontSize: 12, color: "#8A8570" }}>Total: <b style={{ color: "var(--ink)" }}>{fmt(totalSplit, 1)} {abrevUnidad(item.unidad)}</b></span>
              <button className="cc-btn cc-btn-primary" style={{ padding: "5px 10px", fontSize: 12 }} onClick={guardarSplit} disabled={procesando}>
                {procesando ? <Loader2 size={14} className="animate-spin" /> : <CheckCircle2 size={14} />} Guardar reparto
              </button>
              <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => setModoSplit(false)}>Cancelar</button>
            </div>
          </td>
        </tr>
      )}
      {item.confirmado && item.fuentes && item.fuentes.length > 1 && (
        <tr>
          <td colSpan={6} className="px-3" style={{ paddingBottom: 8, paddingTop: 0, fontSize: 11, color: "#8A8570" }}>
            Repartido: {item.fuentes.map((f) => `${fmt(f.litros, 1)} ${abrevUnidad(item.unidad)} de ${f.puntoStockNombre}`).join(" + ")}
          </td>
        </tr>
      )}
    </>
  );
}

function ResumenGeneralView({ campanias, cultivos, gastos, ventas, remitos, lotes, onOpenCultivo }) {
  const [filtroCategoria, setFiltroCategoria] = useState("todas");
  const [campaniaSel, setCampaniaSel] = useState("todas");

  const filas = cultivos.map((c) => {
    const campania = campanias.find((cp) => cp.id === c.campaniaId);
    const gastosCultivo = gastos.filter((g) => g.cultivoId === c.id);
    const ventasCultivo = ventas.filter((v) => v.cultivoId === c.id);
    const remitosDeLaCampania = remitos.filter((r) => r.campaniaId === c.campaniaId);
    const totalGastos = gastosCultivo.reduce((s, g) => s + Number(g.monto || 0), 0);
    const totalIngresos = ventasCultivo.reduce((s, v) => s + Number(v.toneladas || 0) * Number(v.dolaresPorTonelada || 0), 0);
    const tonVendidas = ventasCultivo.reduce((s, v) => s + Number(v.toneladas || 0), 0);
    const totalTon = (c.loteIds || []).reduce((s, loteId) => s + kgAtribuidoALote(remitosDeLaCampania, loteId, lotes), 0) / 1000;
    const superficie = lotes.filter((l) => (c.loteIds || []).includes(l.id)).reduce((s, l) => s + Number(l.hectareas || 0), 0);
    return {
      cultivoId: c.id, campaniaId: c.campaniaId, cultivoNombre: c.nombre, categoria: c.categoria, tipoCultivo: c.tipo || c.nombre, claveSociedad: claveSociedadDe(c), enSociedad: !!c.enSociedad, sociedadNombre: c.enSociedad ? (c.socios || "").trim() : "",
      campaniaNombre: campania ? (campania.nombre || campania.anio) : "—", anio: campania?.anio || 0,
      superficie, totalTon, tonVendidas, totalGastos, totalIngresos, margen: totalIngresos - totalGastos, rendimiento: superficie && totalTon ? totalTon / superficie : null,
    };
  }).sort((a, b) => b.anio - a.anio || a.cultivoNombre.localeCompare(b.cultivoNombre));

  const filasCampania = campaniaSel === "todas" ? filas : filas.filter((f) => f.campaniaId === campaniaSel);
  const filasFiltradas = filtroCategoria === "todas" ? filasCampania : filasCampania.filter((f) => f.categoria === filtroCategoria);

  const totalGastosGeneral = filasFiltradas.reduce((s, f) => s + f.totalGastos, 0);
  const totalIngresosGeneral = filasFiltradas.reduce((s, f) => s + f.totalIngresos, 0);
  const margenGeneral = totalIngresosGeneral - totalGastosGeneral;
  const rentabilidadGeneral = totalGastosGeneral ? (margenGeneral / totalGastosGeneral) * 100 : null;

  // Agrupa los cultivos por tipo (Soja 1 + Soja 2 = Soja) dentro de cada campaña, con sus totales
  const gruposMapa = {};
  filasFiltradas.forEach((f) => {
    const key = `${f.campaniaId}||${f.tipoCultivo}||${f.claveSociedad}`;
    if (!gruposMapa[key]) gruposMapa[key] = { key, tipo: f.tipoCultivo, clave: f.claveSociedad, enSociedad: f.enSociedad, sociedadNombre: f.sociedadNombre, categoria: f.categoria, campaniaNombre: f.campaniaNombre, anio: f.anio, filas: [] };
    gruposMapa[key].filas.push(f);
  });
  const grupos = Object.values(gruposMapa).map((g) => {
    const superficie = g.filas.reduce((s, f) => s + f.superficie, 0);
    const totalTon = g.filas.reduce((s, f) => s + f.totalTon, 0);
    const totalGastos = g.filas.reduce((s, f) => s + f.totalGastos, 0);
    const totalIngresos = g.filas.reduce((s, f) => s + f.totalIngresos, 0);
    const tonVendidas = g.filas.reduce((s, f) => s + f.tonVendidas, 0);
    return { ...g, filas: [...g.filas].sort((a, b) => a.cultivoNombre.localeCompare(b.cultivoNombre)), superficie, totalTon, tonVendidas, totalGastos, totalIngresos, margen: totalIngresos - totalGastos, rendimiento: superficie && totalTon ? totalTon / superficie : null };
  }).sort((a, b) => b.anio - a.anio || (a.categoria === b.categoria ? (a.tipo === b.tipo ? a.clave.localeCompare(b.clave) : a.tipo.localeCompare(b.tipo)) : a.categoria === "verano" ? -1 : 1));

  // Indicadores por hectárea y por tonelada de un cultivo, de un grupo (Soja 1 + Soja 2) o del total.
  // Rinde de equilibrio = gasto por hectárea / precio promedio de venta: las toneladas por hectárea que hacen falta para cubrir los gastos.
  const indicadores = (x) => {
    const porHa = (n) => (x.superficie > 0 ? n / x.superficie : null);
    const precioProm = x.tonVendidas > 0 ? x.totalIngresos / x.tonVendidas : null;
    const gastoHa = porHa(x.totalGastos);
    const rinde = x.superficie > 0 && x.totalTon > 0 ? x.totalTon / x.superficie : null;
    const rindeEquilibrio = gastoHa !== null && precioProm ? gastoHa / precioProm : null;
    return {
      gastoHa, ingresoHa: porHa(x.totalIngresos), margenHa: porHa(x.margen),
      costoTn: x.totalTon > 0 ? x.totalGastos / x.totalTon : null,
      precioProm, rinde, rindeEquilibrio,
      diferencia: rinde !== null && rindeEquilibrio !== null ? rinde - rindeEquilibrio : null,
    };
  };
  // Las toneladas solo se suman si todos los cultivos son del mismo tipo: promediar soja con maíz no tiene sentido
  const unSoloTipo = new Set(filasFiltradas.map((f) => f.tipoCultivo)).size <= 1;
  const totalGeneralInd = {
    superficie: filasFiltradas.reduce((s, f) => s + f.superficie, 0), totalTon: unSoloTipo ? filasFiltradas.reduce((s, f) => s + f.totalTon, 0) : 0,
    tonVendidas: unSoloTipo ? filasFiltradas.reduce((s, f) => s + f.tonVendidas, 0) : 0, totalGastos: totalGastosGeneral, totalIngresos: totalIngresosGeneral, margen: margenGeneral,
  };
  const celdasInd = (x, negrita) => {
    const d = indicadores(x);
    const usd = (n) => (n === null ? "-" : fmtUSD(n));
    const tn = (n) => (n === null ? "-" : fmt(n, 2));
    return (
      <>
        <td className="px-3 py-2 text-right cc-mono">{usd(d.gastoHa)}</td>
        <td className="px-3 py-2 text-right cc-mono">{usd(d.ingresoHa)}</td>
        <td className="px-3 py-2 text-right cc-mono" style={{ color: d.margenHa === null ? "var(--ink)" : d.margenHa >= 0 ? "var(--soil-light)" : "var(--rust)", fontWeight: 700 }}>{usd(d.margenHa)}</td>
        <td className="px-3 py-2 text-right cc-mono">{usd(d.costoTn)}</td>
        <td className="px-3 py-2 text-right cc-mono">{usd(d.precioProm)}</td>
        <td className="px-3 py-2 text-right cc-mono">{tn(d.rinde)}</td>
        <td className="px-3 py-2 text-right cc-mono">{tn(d.rindeEquilibrio)}</td>
        <td className="px-3 py-2 text-right cc-mono" style={{ color: d.diferencia === null ? "var(--ink)" : d.diferencia >= 0 ? "var(--soil-light)" : "var(--rust)", fontWeight: 700 }}>{d.diferencia === null ? "-" : `${d.diferencia >= 0 ? "+" : ""}${fmt(d.diferencia, 2)}`}</td>
      </>
    );
  };

  // Desglose de gastos por tipo (Insumo, Servicio, Renta...), solo de los cultivos que están en el filtro actual
  const cultivoIdsFiltrados = new Set(filasFiltradas.map((f) => f.cultivoId));
  const gastosFiltrados = gastos.filter((g) => cultivoIdsFiltrados.has(g.cultivoId));
  const gastosPorTipo = {};
  gastosFiltrados.forEach((g) => {
    const cat = catGasto(g);
    gastosPorTipo[cat] = (gastosPorTipo[cat] || 0) + Number(g.monto || 0);
  });
  const filasGastosPorTipo = Object.entries(gastosPorTipo).sort((a, b) => b[1] - a[1]);

  const campaniaElegida = campanias.find((c) => c.id === campaniaSel);
  const nombreZafra = campaniaElegida ? (campaniaElegida.nombre || campaniaElegida.anio) : "esta selección";

  const exportar = () => exportarExcel("resumen_general_campo_costo", [
    { nombre: "Por tipo de cultivo", filas: grupos.map((g) => ({ Campaña: g.campaniaNombre, Cultivo: g.tipo, Propiedad: g.enSociedad ? `Sociedad${g.sociedadNombre ? `: ${g.sociedadNombre}` : ""}` : "Propio", Categoría: g.categoria === "verano" ? "Verano" : "Invierno", "Cultivos incluidos": g.filas.map((f) => f.cultivoNombre).join(", "), "Superficie (ha)": g.superficie, "Rinde (tn/ha)": g.rendimiento, "Total gastos": g.totalGastos, "Total ingresos": g.totalIngresos, Margen: g.margen })) },
    { nombre: "Resumen", filas: filasFiltradas.map((f) => ({ Campaña: f.campaniaNombre, Cultivo: f.cultivoNombre, Categoría: f.categoria === "verano" ? "Verano" : "Invierno", "Superficie (ha)": f.superficie, "Rinde (tn/ha)": f.rendimiento, "Total gastos": f.totalGastos, "Total ingresos": f.totalIngresos, Margen: f.margen })) },
    { nombre: "Indicadores por ha y tn", filas: filasFiltradas.map((f) => { const d = indicadores(f); return { Campaña: f.campaniaNombre, Cultivo: f.cultivoNombre, Tipo: f.tipoCultivo, Propiedad: f.enSociedad ? `Sociedad${f.sociedadNombre ? `: ${f.sociedadNombre}` : ""}` : "Propio", "Superficie (ha)": f.superficie, "Gasto por ha": d.gastoHa, "Ingreso por ha": d.ingresoHa, "Margen por ha": d.margenHa, "Costo por tn cosechada": d.costoTn, "Precio promedio venta (U$S/tn)": d.precioProm, "Rinde (tn/ha)": d.rinde, "Rinde de equilibrio (tn/ha)": d.rindeEquilibrio, "Diferencia (tn/ha)": d.diferencia }; }) },
    { nombre: "Gastos por tipo", filas: [...filasGastosPorTipo.map(([cat, monto]) => ({ Tipo: cat, Monto: monto, "% del total": totalGastosGeneral ? (monto / totalGastosGeneral) * 100 : 0 })), { Tipo: "Rentabilidad (%)", Monto: rentabilidadGeneral, "% del total": "" }] },
  ]);

  // Resumen general en PDF (respeta la campaña y la categoría elegidas arriba)
  const exportarPDF = () => {
    const doc = new jsPDF();
    const verde = [44, 58, 36];
    const usd = (n, d = 0) => (n === null || n === undefined ? "-" : fmtUSD(n, d));
    const tn = (n) => (n === null || n === undefined ? "-" : fmt(n, 2));
    const etiquetaCampania = campaniaSel === "todas" ? "Todas las campañas" : nombreZafra;
    const etiquetaCategoria = filtroCategoria === "todas" ? "Verano e invierno" : filtroCategoria === "verano" ? "Verano" : "Invierno";
    const nombreGrupo = (g) => `${g.tipo}${g.enSociedad ? ` - Sociedad${g.sociedadNombre ? `: ${g.sociedadNombre}` : ""}` : ""} (${g.campaniaNombre})`;
    const seccion = (titulo) => {
      let y = doc.lastAutoTable.finalY + 10;
      if (y > 250) { doc.addPage(); y = 18; }
      doc.setFontSize(12); doc.setTextColor(...verde); doc.text(titulo, 14, y); doc.setTextColor(0, 0, 0);
      return y + 3;
    };
    const franja = (texto, cols) => [{ content: texto, colSpan: cols, styles: { fillColor: [232, 238, 229], fontStyle: "bold", textColor: [44, 58, 36] } }];
    const sub = { fontStyle: "bold", fillColor: [241, 238, 225] };

    doc.setFontSize(16); doc.setTextColor(...verde); doc.text("Resumen general", 14, 16);
    doc.setFontSize(9); doc.setTextColor(120, 120, 120); doc.text(`Emitido el ${new Date().toLocaleDateString("es-UY")}`, 196, 16, { align: "right" });
    doc.setTextColor(0, 0, 0);
    doc.setFontSize(10); doc.text(`${etiquetaCampania}  |  ${etiquetaCategoria}`, 14, 22);

    autoTable(doc, {
      startY: 26, theme: "grid", styles: { fontSize: 10, cellPadding: 2.4 },
      head: [["Indicador", "Valor"]], headStyles: { fillColor: verde },
      body: [
        ["Superficie", `${fmt(totalGeneralInd.superficie, 1)} ha`],
        ["Total gastos", fmtUSD(totalGastosGeneral, 2)],
        ["Total ingresos", fmtUSD(totalIngresosGeneral, 2)],
        [{ content: "Margen", styles: { fontStyle: "bold" } }, { content: fmtUSD(margenGeneral, 2), styles: { fontStyle: "bold" } }],
        ["Rentabilidad (margen / gastos)", rentabilidadGeneral !== null ? `${rentabilidadGeneral >= 0 ? "+" : ""}${fmt(rentabilidadGeneral, 1)}%` : "-"],
      ],
      columnStyles: { 0: { cellWidth: 100 }, 1: { cellWidth: 82, halign: "right" } },
    });

    // Resultados por cultivo, agrupados por tipo
    const filasRes = [];
    grupos.forEach((g) => {
      filasRes.push(franja(nombreGrupo(g), 6));
      g.filas.forEach((f) => filasRes.push([`   ${f.cultivoNombre}`, f.superficie ? fmt(f.superficie, 1) : "-", tn(f.rendimiento), usd(f.totalGastos), usd(f.totalIngresos), usd(f.margen)]));
      if (g.filas.length > 1) filasRes.push([{ content: `Total ${g.tipo}`, styles: sub }, { content: g.superficie ? fmt(g.superficie, 1) : "-", styles: sub }, { content: tn(g.rendimiento), styles: sub }, { content: usd(g.totalGastos), styles: sub }, { content: usd(g.totalIngresos), styles: sub }, { content: usd(g.margen), styles: sub }]);
    });
    const totalRes = { fontStyle: "bold", fillColor: [226, 232, 222] };
    filasRes.push([{ content: "TOTAL", styles: totalRes }, { content: fmt(totalGeneralInd.superficie, 1), styles: totalRes }, { content: tn(totalGeneralInd.superficie > 0 && totalGeneralInd.totalTon > 0 ? totalGeneralInd.totalTon / totalGeneralInd.superficie : null), styles: totalRes }, { content: usd(totalGastosGeneral), styles: totalRes }, { content: usd(totalIngresosGeneral), styles: totalRes }, { content: usd(margenGeneral), styles: totalRes }]);
    autoTable(doc, {
      startY: seccion("Resultados por cultivo"),
      head: [["Cultivo", "Ha", "Rinde tn/ha", "Gastos (U$S)", "Ingresos (U$S)", "Margen (U$S)"]], body: filasRes,
      headStyles: { fillColor: verde }, styles: { fontSize: 8.5, cellPadding: 1.8 },
      columnStyles: { 0: { cellWidth: 62 }, 1: { cellWidth: 18, halign: "right" }, 2: { cellWidth: 22, halign: "right" }, 3: { cellWidth: 26, halign: "right" }, 4: { cellWidth: 26, halign: "right" }, 5: { cellWidth: 28, halign: "right" } },
    });

    // Costos por hectárea y por tonelada
    const filaInd = (nombre, x, estilo = {}) => {
      const d = indicadores(x);
      const celda = (t) => ({ content: t, styles: estilo });
      return [celda(nombre), celda(usd(d.gastoHa)), celda(usd(d.ingresoHa)), celda(usd(d.margenHa)), celda(usd(d.costoTn)), celda(usd(d.precioProm)), celda(tn(d.rinde)), celda(tn(d.rindeEquilibrio)), celda(d.diferencia === null ? "-" : `${d.diferencia >= 0 ? "+" : ""}${fmt(d.diferencia, 2)}`)];
    };
    const filasInd = [];
    grupos.forEach((g) => {
      filasInd.push(franja(nombreGrupo(g), 9));
      g.filas.forEach((f) => filasInd.push(filaInd(`   ${f.cultivoNombre}`, f)));
      if (g.filas.length > 1) filasInd.push(filaInd(`Total ${g.tipo}`, g, sub));
    });
    filasInd.push(filaInd("TOTAL", totalGeneralInd, totalRes));
    autoTable(doc, {
      startY: seccion("Costos por hectárea y por tonelada"),
      head: [["Cultivo", "Gasto/ha", "Ingreso/ha", "Margen/ha", "Costo/tn", "Precio prom.", "Rinde", "R. equilib.", "Dif."]], body: filasInd,
      headStyles: { fillColor: verde }, styles: { fontSize: 8, cellPadding: 1.6 },
      columnStyles: { 0: { cellWidth: 34 }, 1: { cellWidth: 18.5, halign: "right" }, 2: { cellWidth: 18.5, halign: "right" }, 3: { cellWidth: 18.5, halign: "right" }, 4: { cellWidth: 18.5, halign: "right" }, 5: { cellWidth: 18.5, halign: "right" }, 6: { cellWidth: 18.5, halign: "right" }, 7: { cellWidth: 18.5, halign: "right" }, 8: { cellWidth: 18.5, halign: "right" } },
    });
    doc.setFontSize(8); doc.setTextColor(110, 110, 110);
    const nota = doc.splitTextToSize("Costo/tn = gastos / toneladas cosechadas. Precio prom. = ingresos / toneladas vendidas (U$S/tn). Rinde y Rinde de equilibrio en tn/ha: el equilibrio es el gasto por hectárea / precio promedio de venta, o sea las toneladas por hectárea necesarias para cubrir los gastos. Dif. = rinde real menos rinde de equilibrio.", 182);
    doc.text(nota, 14, doc.lastAutoTable.finalY + 5);
    doc.setTextColor(0, 0, 0);
    doc.lastAutoTable.finalY += 5 + nota.length * 3.5;

    // Gastos por tipo
    if (filasGastosPorTipo.length) {
      autoTable(doc, {
        startY: seccion("Gastos por tipo"),
        head: [["Tipo de gasto", "Monto (U$S)", "% del total"]],
        body: filasGastosPorTipo.map(([cat, monto]) => [cat, usd(monto, 2), `${fmt(totalGastosGeneral ? (monto / totalGastosGeneral) * 100 : 0, 1)}%`]),
        headStyles: { fillColor: verde }, styles: { fontSize: 9, cellPadding: 2 },
        columnStyles: { 0: { cellWidth: 92 }, 1: { cellWidth: 50, halign: "right" }, 2: { cellWidth: 40, halign: "right" } },
      });
    }

    const paginas = doc.internal.getNumberOfPages();
    for (let i = 1; i <= paginas; i++) {
      doc.setPage(i); doc.setFontSize(8); doc.setTextColor(140, 140, 140);
      doc.text("Resumen general", 14, 290);
      doc.text(`Página ${i} de ${paginas}`, 196, 290, { align: "right" });
    }
    doc.save(`resumen_general_${new Date().toISOString().slice(0, 10)}.pdf`);
  };

  if (!cultivos.length) {
    return <EmptyState icon={LayoutDashboard} title="Todavía no hay datos para resumir" text="Cuando crees campañas y cultivos con gastos e ingresos, acá vas a ver el resumen de todo junto." />;
  }

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Resumen general</div>
          <div style={{ fontSize: 12.5, color: "#8A8570" }}>Todos los cultivos juntos, de un vistazo.</div>
        </div>
        <div className="flex items-center gap-2">
          <button className="cc-btn cc-btn-ghost" onClick={exportarPDF}><FileDown size={17} /> Exportar PDF</button>
          <button className="cc-btn cc-btn-ghost" onClick={exportar}><Download size={17} /> Exportar Excel</button>
        </div>
      </div>

      <div className="flex items-center gap-3 flex-wrap">
        <div style={{ width: 220 }}>
          <label style={{ fontSize: 12, color: "#8A8570" }}>Campaña</label>
          <select className="cc-input" value={campaniaSel} onChange={(e) => setCampaniaSel(e.target.value)}>
            <option value="todas">Todas las campañas</option>
            {[...campanias].sort((a, b) => b.anio - a.anio).map((c) => <option key={c.id} value={c.id}>{c.nombre || c.anio}</option>)}
          </select>
        </div>
        <div className="flex items-end gap-2" style={{ paddingBottom: 1 }}>
          <button onClick={() => setFiltroCategoria("todas")} className="cc-btn" style={{ padding: "9px 14px", fontSize: 12.5, background: filtroCategoria === "todas" ? "var(--soil)" : "#fff", color: filtroCategoria === "todas" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Todas</button>
          <button onClick={() => setFiltroCategoria("verano")} className="cc-btn" style={{ padding: "9px 14px", fontSize: 12.5, background: filtroCategoria === "verano" ? "var(--gold)" : "#fff", color: filtroCategoria === "verano" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}><Sun size={14} /> Verano</button>
          <button onClick={() => setFiltroCategoria("invierno")} className="cc-btn" style={{ padding: "9px 14px", fontSize: 12.5, background: filtroCategoria === "invierno" ? "var(--frost)" : "#fff", color: filtroCategoria === "invierno" ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}><Snowflake size={14} /> Invierno</button>
        </div>
      </div>

      <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(200px,1fr))" }}>
        <StatCard label="Total gastos" value={fmtUSD(totalGastosGeneral)} icon={Receipt} color="var(--rust)" />
        <StatCard label="Total ingresos" value={fmtUSD(totalIngresosGeneral)} icon={DollarSign} color="var(--soil-light)" />
        <StatCard label="Margen" value={fmtUSD(margenGeneral)} icon={margenGeneral >= 0 ? TrendingUp : TrendingDown} color={margenGeneral >= 0 ? "var(--soil-light)" : "var(--rust)"} />
        <StatCard label="Rentabilidad" value={rentabilidadGeneral !== null ? `${rentabilidadGeneral >= 0 ? "+" : ""}${fmt(rentabilidadGeneral, 1)}%` : "-"} icon={rentabilidadGeneral >= 0 ? TrendingUp : TrendingDown} color={rentabilidadGeneral >= 0 ? "var(--soil-light)" : "var(--rust)"} />
      </div>
      <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: -12 }}>La rentabilidad es el margen como porcentaje de lo gastado (cuánto ganaste por cada dólar invertido).</div>

      <div className="cc-card overflow-hidden">
        <table className="w-full" style={{ fontSize: 13 }}>
          <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}>
            <th className="px-3 py-2">Campaña</th><th className="px-3 py-2">Cultivo</th><th className="px-3 py-2 text-right">Ha</th>
            <th className="px-3 py-2 text-right">Rinde tn/ha</th>
            <th className="px-3 py-2 text-right">Gastos</th><th className="px-3 py-2 text-right">Ingresos</th><th className="px-3 py-2 text-right">Margen</th>
          </tr></thead>
          <tbody>
            {grupos.map((g) => (
              <React.Fragment key={g.key}>
                <tr style={{ background: "#F7F5EC", borderTop: "1px solid var(--line)" }}>
                  <td className="px-3 py-1.5" colSpan={7} style={{ fontSize: 12, fontWeight: 700, color: "#5A5647" }}>
                    <span className="cc-chip" style={{ background: CAT_COLOR[g.categoria] + "22", color: CAT_COLOR[g.categoria], marginRight: 6 }}>{g.categoria === "verano" ? "V" : "I"}</span>
                    {g.tipo}{g.enSociedad && <span className="cc-chip" style={{ background: "#EDE7F6", color: "#5B4B8A", marginLeft: 6 }}>Sociedad{g.sociedadNombre ? `: ${g.sociedadNombre}` : ""}</span>} <span style={{ fontWeight: 400, color: "#8A8570" }}>· {g.campaniaNombre}</span>
                  </td>
                </tr>
                {g.filas.map((f) => (
                  <tr key={f.cultivoId} style={{ borderTop: "1px solid var(--line)", cursor: "pointer" }} onClick={() => onOpenCultivo(f.cultivoId, f.campaniaId)}>
                    <td className="px-3 py-2">{f.campaniaNombre}</td>
                    <td className="px-3 py-2" style={{ paddingLeft: 24 }}>{f.cultivoNombre}</td>
                    <td className="px-3 py-2 text-right cc-mono">{f.superficie ? fmt(f.superficie, 1) : "-"}</td>
                    <td className="px-3 py-2 text-right cc-mono">{f.rendimiento !== null ? fmt(f.rendimiento, 2) : "-"}</td>
                    <td className="px-3 py-2 text-right cc-mono">{fmtUSD(f.totalGastos)}</td>
                    <td className="px-3 py-2 text-right cc-mono">{fmtUSD(f.totalIngresos)}</td>
                    <td className="px-3 py-2 text-right cc-mono" style={{ color: f.margen >= 0 ? "var(--soil-light)" : "var(--rust)", fontWeight: 700 }}>{fmtUSD(f.margen)}</td>
                  </tr>
                ))}
                {g.filas.length > 1 && (
                  <tr style={{ background: "#F1EEE1", borderTop: "1px solid var(--line)", fontWeight: 700 }}>
                    <td className="px-3 py-2" colSpan={2}>Total {g.tipo}{g.enSociedad ? " (sociedad)" : ""}</td>
                    <td className="px-3 py-2 text-right cc-mono">{g.superficie ? fmt(g.superficie, 1) : "-"}</td>
                    <td className="px-3 py-2 text-right cc-mono">{g.rendimiento !== null ? fmt(g.rendimiento, 2) : "-"}</td>
                    <td className="px-3 py-2 text-right cc-mono">{fmtUSD(g.totalGastos)}</td>
                    <td className="px-3 py-2 text-right cc-mono">{fmtUSD(g.totalIngresos)}</td>
                    <td className="px-3 py-2 text-right cc-mono" style={{ color: g.margen >= 0 ? "var(--soil-light)" : "var(--rust)" }}>{fmtUSD(g.margen)}</td>
                  </tr>
                )}
              </React.Fragment>
            ))}
            {filasFiltradas.length === 0 && <tr><td className="px-3 py-4" colSpan={7} style={{ color: "#8A8570" }}>No hay cultivos en esa categoría.</td></tr>}
          </tbody>
          <tfoot><tr style={{ borderTop: "2px solid var(--line)", fontWeight: 700 }}>
            <td className="px-3 py-2" colSpan={4}>Total</td>
            <td className="px-3 py-2 text-right cc-mono">{fmtUSD(totalGastosGeneral)}</td>
            <td className="px-3 py-2 text-right cc-mono">{fmtUSD(totalIngresosGeneral)}</td>
            <td className="px-3 py-2 text-right cc-mono">{fmtUSD(margenGeneral)}</td>
          </tr></tfoot>
        </table>
      </div>

      {filasFiltradas.length > 0 && (
        <div className="cc-card overflow-hidden">
          <div className="px-4 py-3" style={{ background: "#F7F5EC", borderBottom: "1px solid var(--line)" }}>
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>Costos por hectárea y por tonelada</div>
            <div style={{ fontSize: 11.5, color: "#8A8570", marginTop: 2 }}>El rinde de equilibrio es cuántas toneladas por hectárea necesitás para cubrir los gastos (gasto por hectárea ÷ precio promedio de venta). La diferencia es lo que te sobra o te falta respecto del rinde real.</div>
          </div>
          <div style={{ overflowX: "auto" }}>
            <table className="w-full" style={{ fontSize: 12.5, minWidth: 860 }}>
              <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}>
                <th className="px-3 py-2">Cultivo</th><th className="px-3 py-2 text-right">Gasto/ha</th><th className="px-3 py-2 text-right">Ingreso/ha</th><th className="px-3 py-2 text-right">Margen/ha</th>
                <th className="px-3 py-2 text-right">Costo/tn</th><th className="px-3 py-2 text-right">Precio prom. venta</th><th className="px-3 py-2 text-right">Rinde tn/ha</th><th className="px-3 py-2 text-right">Rinde equilibrio</th><th className="px-3 py-2 text-right">Diferencia</th>
              </tr></thead>
              <tbody>
                {grupos.map((g) => (
                  <React.Fragment key={g.key}>
                    <tr style={{ background: "#F7F5EC", borderTop: "1px solid var(--line)" }}>
                      <td className="px-3 py-1.5" colSpan={9} style={{ fontSize: 12, fontWeight: 700, color: "#5A5647" }}>
                        <span className="cc-chip" style={{ background: CAT_COLOR[g.categoria] + "22", color: CAT_COLOR[g.categoria], marginRight: 6 }}>{g.categoria === "verano" ? "V" : "I"}</span>
                        {g.tipo}{g.enSociedad && <span className="cc-chip" style={{ background: "#EDE7F6", color: "#5B4B8A", marginLeft: 6 }}>Sociedad{g.sociedadNombre ? `: ${g.sociedadNombre}` : ""}</span>} <span style={{ fontWeight: 400, color: "#8A8570" }}>· {g.campaniaNombre}</span>
                      </td>
                    </tr>
                    {g.filas.map((f) => (
                      <tr key={f.cultivoId} style={{ borderTop: "1px solid var(--line)" }}>
                        <td className="px-3 py-2" style={{ paddingLeft: 24 }}>{f.cultivoNombre}</td>
                        {celdasInd(f)}
                      </tr>
                    ))}
                    {g.filas.length > 1 && (
                      <tr style={{ background: "#F1EEE1", borderTop: "1px solid var(--line)", fontWeight: 700 }}>
                        <td className="px-3 py-2">Total {g.tipo}{g.enSociedad ? " (sociedad)" : ""}</td>
                        {celdasInd(g)}
                      </tr>
                    )}
                  </React.Fragment>
                ))}
              </tbody>
              <tfoot><tr style={{ borderTop: "2px solid var(--line)", fontWeight: 700 }}>
                <td className="px-3 py-2">Total</td>
                {celdasInd(totalGeneralInd)}
              </tr></tfoot>
            </table>
          </div>
        </div>
      )}

      {filasGastosPorTipo.length > 0 && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Gastos por tipo</div>
          <div className="space-y-3">
            {filasGastosPorTipo.map(([cat, monto]) => {
              const pct = totalGastosGeneral ? (monto / totalGastosGeneral) * 100 : 0;
              const color = GASTO_CAT_COLOR[cat] || GASTO_CAT_COLOR.Otro;
              return (
                <div key={cat}>
                  <div className="flex items-center justify-between" style={{ fontSize: 13 }}>
                    <span style={{ fontWeight: 600, color: "#5A5647" }}>{cat}</span>
                    <span className="cc-mono">{fmtUSD(monto)} <span style={{ color: "#8A8570" }}>({fmt(pct, 1)}%)</span></span>
                  </div>
                  <div style={{ background: "#EEEADA", borderRadius: 99, height: 8, marginTop: 4, overflow: "hidden" }}>
                    <div style={{ width: `${Math.min(pct, 100)}%`, background: color, height: "100%", borderRadius: 99 }} />
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {campaniaSel === "todas" ? (
        <div className="cc-card p-4" style={{ background: "#FDF3E0", border: "1px solid var(--gold)" }}>
          <div style={{ fontSize: 13, color: "#7A5A1E" }}>Elegí una campaña arriba para ver los gráficos de Ingresos, Gastos y Margen neto de esa zafra.</div>
        </div>
      ) : filasFiltradas.length === 0 ? null : (
        <div className="space-y-4">
          <div className="cc-card p-4">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>General de {nombreZafra}</div>
            <div style={{ height: 220 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={[{ nombre: nombreZafra, Ingresos: Math.round(totalIngresosGeneral), Gastos: Math.round(totalGastosGeneral), "Margen neto": Math.round(margenGeneral) }]} margin={{ top: 4, right: 8, left: 0, bottom: 4 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="var(--line)" />
                  <XAxis dataKey="nombre" tick={{ fontSize: 11.5, fill: "#8A8570" }} />
                  <YAxis tick={{ fontSize: 10.5, fill: "#8A8570" }} />
                  <Tooltip formatter={(v) => fmtUSD(v)} contentStyle={{ fontSize: 12.5, borderRadius: 8 }} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                  <Bar dataKey="Ingresos" fill="#3E4F32" radius={[4, 4, 0, 0]} />
                  <Bar dataKey="Gastos" fill="#8C3D3D" radius={[4, 4, 0, 0]} />
                  <Bar dataKey="Margen neto" fill="#C68A2E" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="cc-card p-4">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Agrupado por tipo de cultivo, en {nombreZafra}</div>
            <div style={{ height: 260 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={grupos.map((g) => ({ nombre: g.tipo + (g.enSociedad ? " (soc.)" : ""), Ingresos: Math.round(g.totalIngresos), Gastos: Math.round(g.totalGastos), "Margen neto": Math.round(g.margen) }))} margin={{ top: 4, right: 8, left: 0, bottom: 4 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="var(--line)" />
                  <XAxis dataKey="nombre" interval={0} tick={{ fontSize: 11.5, fill: "#8A8570" }} />
                  <YAxis tick={{ fontSize: 10.5, fill: "#8A8570" }} />
                  <Tooltip formatter={(v) => fmtUSD(v)} contentStyle={{ fontSize: 12.5, borderRadius: 8 }} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                  <Bar dataKey="Ingresos" fill="#3E4F32" radius={[4, 4, 0, 0]} />
                  <Bar dataKey="Gastos" fill="#8C3D3D" radius={[4, 4, 0, 0]} />
                  <Bar dataKey="Margen neto" fill="#C68A2E" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>

          <div className="cc-card p-4">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Por cultivo (Soja 1, Soja 2...), en {nombreZafra}</div>
            <div style={{ width: "100%", overflowX: filasFiltradas.length > 6 ? "auto" : "visible" }}>
              <div style={{ minWidth: filasFiltradas.length > 6 ? filasFiltradas.length * 100 : "100%", height: 280 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={filasFiltradas.map((f) => ({ nombre: f.cultivoNombre, Ingresos: Math.round(f.totalIngresos), Gastos: Math.round(f.totalGastos), "Margen neto": Math.round(f.margen) }))} margin={{ top: 4, right: 8, left: 0, bottom: 40 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="var(--line)" />
                    <XAxis dataKey="nombre" angle={-35} textAnchor="end" interval={0} height={70} tick={{ fontSize: 10.5, fill: "#8A8570" }} />
                    <YAxis tick={{ fontSize: 10.5, fill: "#8A8570" }} />
                    <Tooltip formatter={(v) => fmtUSD(v)} contentStyle={{ fontSize: 12.5, borderRadius: 8 }} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="Ingresos" fill="#3E4F32" radius={[4, 4, 0, 0]} />
                    <Bar dataKey="Gastos" fill="#8C3D3D" radius={[4, 4, 0, 0]} />
                    <Bar dataKey="Margen neto" fill="#C68A2E" radius={[4, 4, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}


/* ------------------------------------------------------------------ */
/*  Sociedades: aporte de cada socio, cultivo por cultivo               */
/* ------------------------------------------------------------------ */
function SociedadesView({ campanias, cultivos, gastos, onOpenCultivo }) {
  const cultivosSociedad = cultivos.filter((c) => c.enSociedad);

  const filas = cultivosSociedad.map((c) => {
    const campania = campanias.find((cp) => cp.id === c.campaniaId);
    const gastosCultivo = gastos.filter((g) => g.cultivoId === c.id);
    const totalGastos = gastosCultivo.reduce((s, g) => s + Number(g.monto || 0), 0);
    const porSocio = {};
    gastosCultivo.forEach((g) => {
      const s = g.socio && g.socio.trim() ? g.socio.trim() : "Sin asignar";
      porSocio[s] = (porSocio[s] || 0) + Number(g.monto || 0);
    });
    return {
      cultivoId: c.id, campaniaId: c.campaniaId, cultivoNombre: c.nombre, categoria: c.categoria, socios: c.socios || "",
      campaniaNombre: campania ? (campania.nombre || campania.anio) : "—", anio: campania?.anio || 0,
      totalGastos, porSocio,
    };
  }).sort((a, b) => b.anio - a.anio || a.cultivoNombre.localeCompare(b.cultivoNombre));

  const aportesTotales = {};
  filas.forEach((f) => {
    Object.entries(f.porSocio).forEach(([s, monto]) => { aportesTotales[s] = (aportesTotales[s] || 0) + monto; });
  });
  const totalGeneral = Object.values(aportesTotales).reduce((s, v) => s + v, 0);

  const exportar = () => {
    const sociosGlobal = Array.from(new Set(filas.flatMap((f) => Object.keys(f.porSocio))));
    exportarExcel("sociedades_campo_costo", [
      { nombre: "Por cultivo", filas: filas.map((f) => { const fila = { Campaña: f.campaniaNombre, Cultivo: f.cultivoNombre, "Socios declarados": f.socios }; sociosGlobal.forEach((s) => { fila[s] = f.porSocio[s] || 0; }); fila["Total"] = f.totalGastos; return fila; }) },
      { nombre: "Total combinado", filas: Object.entries(aportesTotales).map(([s, monto]) => ({ Socio: s, Monto: monto, "% del total": totalGeneral ? (monto / totalGeneral) * 100 : 0 })) },
    ]);
  };

  if (!filas.length) {
    return <EmptyState icon={Users} title="No hay cultivos marcados en sociedad" text="Marcá un cultivo como 'En sociedad' desde su pestaña Resumen para que aparezca acá con el detalle de aportes." />;
  }

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Sociedades</div>
          <div style={{ fontSize: 12.5, color: "#8A8570" }}>Aporte de cada socio, cultivo por cultivo (en monto y porcentaje).</div>
        </div>
        <button className="cc-btn cc-btn-ghost" onClick={exportar}><Download size={17} /> Exportar Excel</button>
      </div>

      <div className="space-y-4">
        {filas.map((f) => (
          <div key={f.cultivoId} className="cc-card p-4">
            <div className="flex items-center justify-between flex-wrap gap-2 mb-3">
              <div className="cursor-pointer" onClick={() => onOpenCultivo(f.cultivoId, f.campaniaId)}>
                <div className="cc-h" style={{ fontSize: 16, fontWeight: 600 }}>
                  <span className="cc-chip" style={{ background: CAT_COLOR[f.categoria] + "22", color: CAT_COLOR[f.categoria], marginRight: 6 }}>{f.categoria === "verano" ? "V" : "I"}</span>
                  {f.cultivoNombre} <span style={{ color: "#8A8570", fontWeight: 400, fontSize: 13 }}>· {f.campaniaNombre}</span>
                </div>
                {f.socios && <div style={{ fontSize: 12, color: "#8A8570" }}>Socios: {f.socios}</div>}
              </div>
              <div className="cc-mono" style={{ fontSize: 14, fontWeight: 700 }}>{fmtUSD(f.totalGastos)} total</div>
            </div>
            {Object.keys(f.porSocio).length === 0 ? (
              <div style={{ fontSize: 13, color: "#8A8570" }}>Todavía no hay gastos cargados en este cultivo.</div>
            ) : (
              <div className="space-y-3">
                {Object.entries(f.porSocio).sort((a, b) => b[1] - a[1]).map(([socio, monto]) => {
                  const pct = f.totalGastos ? (monto / f.totalGastos) * 100 : 0;
                  const color = colorPorTexto(socio);
                  return (
                    <div key={socio}>
                      <div className="flex items-center justify-between" style={{ fontSize: 13 }}>
                        <span style={{ fontWeight: 600, color: socio === "Sin asignar" ? "#8A8570" : "#5A5647" }}>{socio}</span>
                        <span className="cc-mono">{fmtUSD(monto)} <span style={{ color: "#8A8570" }}>({fmt(pct, 1)}%)</span></span>
                      </div>
                      <div style={{ background: "#EEEADA", borderRadius: 99, height: 8, marginTop: 4, overflow: "hidden" }}>
                        <div style={{ width: `${Math.min(pct, 100)}%`, background: color, height: "100%", borderRadius: 99 }} />
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        ))}
      </div>

      {totalGeneral > 0 && (
        <div>
          <div className="cc-h" style={{ fontSize: 17, fontWeight: 600, marginBottom: 10 }}>Total combinado (todas las sociedades)</div>
          <div className="cc-card p-4 space-y-3">
            {Object.entries(aportesTotales).sort((a, b) => b[1] - a[1]).map(([socio, monto]) => {
              const pct = totalGeneral ? (monto / totalGeneral) * 100 : 0;
              const color = colorPorTexto(socio);
              return (
                <div key={socio}>
                  <div className="flex items-center justify-between" style={{ fontSize: 13 }}>
                    <span style={{ fontWeight: 600, color: socio === "Sin asignar" ? "#8A8570" : "#5A5647" }}>{socio}</span>
                    <span className="cc-mono">{fmtUSD(monto)} <span style={{ color: "#8A8570" }}>({fmt(pct, 1)}%)</span></span>
                  </div>
                  <div style={{ background: "#EEEADA", borderRadius: 99, height: 8, marginTop: 4, overflow: "hidden" }}>
                    <div style={{ width: `${Math.min(pct, 100)}%`, background: color, height: "100%", borderRadius: 99 }} />
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Historial: qué cultivo tuvo cada lote, año a año, con su rendimiento */
/* ------------------------------------------------------------------ */
/* ------------------------------------------------------------------ */
/*  Cosecha y ventas de un tipo de cultivo (pool compartido entre       */
/*  todos los cultivos de ese tipo en la misma campaña)                 */
/* ------------------------------------------------------------------ */
/* ------------------------------------------------------------------ */
/*  Remitos de un tipo de cultivo dentro de una campaña (único lugar    */
/*  para cargarlos — ya no se cargan adentro de cada cultivo puntual)   */
/* ------------------------------------------------------------------ */
function RemitosCampaniaSection({ campaniaId, tipoCultivo, categoria, sociedadClave = "", etiqueta, cultivosDelTipo, lotes, campos, remitos, remitosSinMigrar = [], remitosApiGlobal, puedeEditar = true }) {
  const [migrando, setMigrando] = useState(false);

  const migrarRemitosViejos = async () => {
    if (!confirm(`Se va a completar el campaña/tipo de cultivo de ${remitosSinMigrar.length} remito(s) viejo(s), usando el cultivo al que estaban asociados antes. ¿Continuar?`)) return;
    setMigrando(true);
    try {
      await Promise.all(remitosSinMigrar.map((r) => {
        const loteIds = r.loteIds && r.loteIds.length ? r.loteIds : (r.loteId ? [r.loteId] : []);
        return remitosApiGlobal.update(r.id, { campaniaId, tipoCultivo, categoria, sociedadClave, loteIds });
      }));
    } finally { setMigrando(false); }
  };

  const [form, setForm] = useState({ fecha: "", remito: "", campoId: "", loteId: "", destino: "", kgTolva: "", kgBrutos: "", kgSL: "", humedad: "" });
  const set = (k, v) => setForm({ ...form, [k]: v });
  const [mensaje, setMensaje] = useState("");
  const [compartido, setCompartido] = useState(false);
  const [loteIdsCompartido, setLoteIdsCompartido] = useState([]);
  const [kgPorLoteForm, setKgPorLoteForm] = useState({});
  const [editId, setEditId] = useState(null);
  const [mostrandoForm, setMostrandoForm] = useState(false);

  const loteIdsDelTipo = new Set(cultivosDelTipo.flatMap((c) => c.loteIds || []));
  const lotesDelTipo = lotes.filter((l) => loteIdsDelTipo.has(l.id));
  const camposConLotes = campos.filter((c) => lotesDelTipo.some((l) => l.campoId === c.id));
  const lotesDelCampo = form.campoId ? lotesDelTipo.filter((l) => l.campoId === form.campoId) : [];
  const gruposCampoLote = [...camposConLotes.map((c) => c.id), "__sin_campo__"];
  const nombreDeCampo = (id) => (id === "__sin_campo__" ? "Sin campo asignado" : (campos.find((c) => c.id === id)?.nombre || "Campo eliminado"));
  const toggleLoteCompartido = (id) => setLoteIdsCompartido((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);

  // Remito compartido: si se cargan los kilos de cada lote, el Kg SL del remito es la suma de esos kilos
  const lotesElegidosCompartido = lotes.filter((l) => loteIdsCompartido.includes(l.id));
  const usarKgPorLote = compartido && lotesElegidosCompartido.some((l) => String(kgPorLoteForm[l.id] ?? "").trim() !== "");
  const sumaKgLotes = lotesElegidosCompartido.reduce((s, l) => s + numLocal(kgPorLoteForm[l.id]), 0);

  const elegirCampo = (campoId) => setForm({ ...form, campoId, loteId: "" });

  const limpiarForm = () => {
    setForm({ fecha: "", remito: "", campoId: "", loteId: "", destino: "", kgTolva: "", kgBrutos: "", kgSL: "", humedad: "" });
    setCompartido(false); setLoteIdsCompartido([]); setKgPorLoteForm({}); setEditId(null);
  };

  const editar = (r) => {
    setEditId(r.id);
    setMostrandoForm(true);
    setForm({
      fecha: r.fecha || "", remito: r.remito || "", campoId: r.compartido ? "" : (r.campoId || ""), loteId: r.compartido ? "" : (r.loteId || ""),
      destino: r.destino || "", kgTolva: r.kgTolva ? String(r.kgTolva) : "", kgBrutos: r.kgBrutos ? String(r.kgBrutos) : "",
      kgSL: r.kgSL ? String(r.kgSL) : "", humedad: r.humedad ? String(r.humedad) : "",
    });
    setCompartido(!!r.compartido);
    setLoteIdsCompartido(r.compartido ? (r.loteIds || []) : []);
    setKgPorLoteForm(r.kgPorLote ? Object.fromEntries(Object.entries(r.kgPorLote).map(([k, v]) => [k, String(v)])) : {});
  };

  const guardar = () => {
    if (!form.fecha || !form.remito) { alert("Completá al menos fecha y N° de remito. Los Kg y la humedad los podés dejar para más adelante."); return; }
    if (form.kgSL && Number(form.kgSL) <= 0) { alert("Si cargás Kg SL, tiene que ser un número mayor a 0."); return; }
    if (form.humedad && (Number(form.humedad) < 0 || Number(form.humedad) > 100)) { alert("La humedad tiene que ser un porcentaje entre 0 y 100."); return; }
    if (compartido && loteIdsCompartido.length < 2) { alert("Para un remito compartido, elegí al menos 2 lotes."); return; }
    if (!compartido && !form.loteId) { alert("Elegí de qué lote sale este remito."); return; }

    // Kilos de cada lote (solo remitos compartidos): se cargan todos o ninguno
    let kgPorLote = null;
    if (compartido) {
      const cargados = loteIdsCompartido.filter((id) => String(kgPorLoteForm[id] ?? "").trim() !== "");
      if (cargados.length > 0) {
        if (cargados.length < loteIdsCompartido.length) { alert("Cargá los kilos de todos los lotes, o dejá todos vacíos para que se repartan por hectáreas."); return; }
        if (loteIdsCompartido.some((id) => !(numLocal(kgPorLoteForm[id]) > 0))) { alert("Los kilos de cada lote tienen que ser mayores a 0."); return; }
        kgPorLote = Object.fromEntries(loteIdsCompartido.map((id) => [id, numLocal(kgPorLoteForm[id])]));
      }
    }

    let loteIds, campoNombre, loteNombre;
    if (compartido) {
      loteIds = loteIdsCompartido;
      const lotesElegidos = lotes.filter((l) => loteIds.includes(l.id));
      loteNombre = lotesElegidos.map((l) => l.nombre).join(", ");
      const camposDistintos = Array.from(new Set(lotesElegidos.map((l) => (l.campoId ? nombreDeCampo(l.campoId) : "Sin campo asignado"))));
      campoNombre = camposDistintos.join(" / ");
    } else {
      loteIds = form.loteId ? [form.loteId] : [];
      campoNombre = campos.find((c) => c.id === form.campoId)?.nombre || "";
      loteNombre = lotes.find((l) => l.id === form.loteId)?.nombre || "";
    }

    const datos = {
      fecha: form.fecha, remito: form.remito,
      campoId: compartido ? null : (form.campoId || null), campo: campoNombre, loteId: compartido ? null : (form.loteId || null), lote: loteNombre,
      loteIds, compartido, campaniaId, tipoCultivo, categoria, sociedadClave,
      destino: form.destino,
      kgTolva: Number(form.kgTolva || 0), kgBrutos: Number(form.kgBrutos || 0), kgSL: kgPorLote ? Object.values(kgPorLote).reduce((s, v) => s + v, 0) : Number(form.kgSL || 0), humedad: Number(form.humedad || 0),
      kgPorLote,
    };

    if (editId) { remitosApiGlobal.update(editId, datos); } else { remitosApiGlobal.add(datos); }
    limpiarForm(); setMostrandoForm(false);
    setMensaje(editId ? "Remito actualizado ✓" : "Remito guardado ✓"); setTimeout(() => setMensaje(""), 2500);
  };
  const eliminar = (id) => { if (confirm("Este remito se moverá a la papelera. ¿Continuar?")) remitosApiGlobal.remove(id); };
  const totalKgSL = remitos.reduce((s, r) => s + Number(r.kgSL || 0), 0);
  const faltaValidar = (r) => !r.kgBrutos || !r.kgSL || !r.humedad;

  return (
    <div className="cc-card p-4">
      <div className="flex items-center justify-between mb-3 flex-wrap gap-2">
        <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>Remitos</div>
        <span className="cc-mono" style={{ fontSize: 13, color: "#8A8570" }}>{fmt(totalKgSL, 0)} kg totales</span>
      </div>

      {puedeEditar && remitosSinMigrar.length > 0 && (
        <div className="flex items-center justify-between flex-wrap gap-2 mb-3" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "8px 12px" }}>
          <span style={{ fontSize: 12.5, color: "#7A5A1E" }}>Tenés {remitosSinMigrar.length} remito(s) de "{etiqueta || tipoCultivo}" cargado(s) antes de esta actualización, sin migrar todavía.</span>
          <button className="cc-btn" style={{ padding: "6px 10px", fontSize: 12, background: "var(--gold)", color: "#fff" }} onClick={migrarRemitosViejos} disabled={migrando}>
            {migrando ? <Loader2 size={14} className="animate-spin" /> : <RotateCcw size={14} />} Migrarlos acá
          </button>
        </div>
      )}

      {lotesDelTipo.length === 0 ? (
        <div style={{ fontSize: 12.5, color: "#8A8570" }}>Ninguno de los cultivos de "{etiqueta || tipoCultivo}" tiene lotes asignados todavía — andá a la pestaña "Lotes" de cada cultivo primero.</div>
      ) : (
        <>
          {puedeEditar && !mostrandoForm && <button className="cc-btn cc-btn-ghost mb-3" onClick={() => setMostrandoForm(true)}><Plus size={16} /> Cargar remito</button>}

          {puedeEditar && mostrandoForm && (
            <div className="p-3 mb-3 space-y-3" style={{ background: "#F7F5EC", borderRadius: 8, border: "1px solid var(--line)" }}>
              {editId && (
                <div className="flex items-center gap-2" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "6px 10px", fontSize: 12, color: "#7A5A1E" }}>
                  <Pencil size={14} /> Editando un remito ya guardado.
                </div>
              )}
              <div className="flex gap-1">
                <button type="button" onClick={() => { setCompartido(false); setLoteIdsCompartido([]); }} className="cc-btn" style={{ padding: "6px 10px", fontSize: 12, background: !compartido ? "var(--soil)" : "#fff", color: !compartido ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Un solo lote</button>
                <button type="button" onClick={() => setCompartido(true)} className="cc-btn" style={{ padding: "6px 10px", fontSize: 12, background: compartido ? "var(--gold)" : "#fff", color: compartido ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>Remito compartido</button>
              </div>

              <div className="grid gap-2" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(120px,1fr))" }}>
                <div><label style={{ fontSize: 11, color: "#8A8570" }}>Fecha</label><input className="cc-input" style={{ padding: "8px 10px", fontSize: 13 }} type="date" value={form.fecha} onChange={(e) => set("fecha", e.target.value)} /></div>
                <div><label style={{ fontSize: 11, color: "#8A8570" }}>N° Remito</label><input className="cc-input" style={{ padding: "8px 10px", fontSize: 13 }} value={form.remito} onChange={(e) => set("remito", e.target.value)} /></div>
                {!compartido && (
                  <>
                    <div>
                      <label style={{ fontSize: 11, color: "#8A8570" }}>Campo</label>
                      <select className="cc-input" style={{ padding: "8px 10px", fontSize: 13 }} value={form.campoId} onChange={(e) => elegirCampo(e.target.value)}>
                        <option value="">Elegir...</option>
                        {camposConLotes.map((c) => <option key={c.id} value={c.id}>{c.nombre}</option>)}
                        {lotesDelTipo.some((l) => !l.campoId) && <option value="__sin_campo__">Sin campo asignado</option>}
                      </select>
                    </div>
                    <div>
                      <label style={{ fontSize: 11, color: "#8A8570" }}>Lote</label>
                      <select className="cc-input" style={{ padding: "8px 10px", fontSize: 13 }} value={form.loteId} onChange={(e) => set("loteId", e.target.value)} disabled={!form.campoId}>
                        <option value="">{form.campoId ? "Elegir..." : "Elegí un campo primero"}</option>
                        {(form.campoId === "__sin_campo__" ? lotesDelTipo.filter((l) => !l.campoId) : lotesDelCampo).map((l) => <option key={l.id} value={l.id}>{l.nombre}{l.hectareas ? ` (${fmt(l.hectareas, 1)} ha)` : ""}</option>)}
                      </select>
                    </div>
                  </>
                )}
                <div><label style={{ fontSize: 11, color: "#8A8570" }}>Destino</label><input className="cc-input" style={{ padding: "8px 10px", fontSize: 13 }} value={form.destino} onChange={(e) => set("destino", e.target.value)} placeholder="Silo / planta" /></div>
                <div><label style={{ fontSize: 11, color: "#8A8570" }}>Kg tolva</label><input className="cc-input" style={{ padding: "8px 10px", fontSize: 13 }} type="number" value={form.kgTolva} onChange={(e) => set("kgTolva", e.target.value)} /></div>
                <div><label style={{ fontSize: 11, color: "var(--rust)" }}>Kg brutos</label><input className="cc-input" style={{ padding: "8px 10px", fontSize: 13, borderColor: !form.kgBrutos ? "var(--rust)" : undefined }} type="number" value={form.kgBrutos} onChange={(e) => set("kgBrutos", e.target.value)} /></div>
                <div><label style={{ fontSize: 11, color: usarKgPorLote ? "#8A8570" : "var(--rust)" }}>Kg SL{usarKgPorLote ? " (suma de lotes)" : ""}</label><input className="cc-input" style={{ padding: "8px 10px", fontSize: 13, borderColor: !usarKgPorLote && !form.kgSL ? "var(--rust)" : undefined, background: usarKgPorLote ? "#F1EEE1" : undefined }} type="number" value={usarKgPorLote ? String(sumaKgLotes) : form.kgSL} readOnly={usarKgPorLote} onChange={(e) => set("kgSL", e.target.value)} /></div>
                <div><label style={{ fontSize: 11, color: "var(--rust)" }}>Humedad %</label><input className="cc-input" style={{ padding: "8px 10px", fontSize: 13, borderColor: !form.humedad ? "var(--rust)" : undefined }} type="number" value={form.humedad} onChange={(e) => set("humedad", e.target.value)} /></div>
              </div>
              <div style={{ fontSize: 11, color: "#8A8570" }}>Podés guardar con solo fecha, N° y lote — Kg brutos, Kg SL y Humedad los completás cuando tengas los datos de planta (quedan en rojo mientras falten).</div>

              {compartido && (
                <div>
                  <label style={{ fontSize: 11, color: "#8A8570" }}>¿De qué lotes sale este remito?</label>
                  <div className="space-y-2 mt-1">
                    {gruposCampoLote.map((campoId) => {
                      const lotesDeEsteGrupo = campoId === "__sin_campo__" ? lotesDelTipo.filter((l) => !l.campoId) : lotesDelTipo.filter((l) => l.campoId === campoId);
                      if (!lotesDeEsteGrupo.length) return null;
                      return (
                        <div key={campoId}>
                          <div style={{ fontSize: 10.5, fontWeight: 700, color: "#8A8570", textTransform: "uppercase", letterSpacing: ".03em", marginBottom: 3 }}>{nombreDeCampo(campoId)}</div>
                          <div className="flex flex-wrap gap-1">
                            {lotesDeEsteGrupo.map((l) => {
                              const sel = loteIdsCompartido.includes(l.id);
                              return (
                                <button key={l.id} type="button" onClick={() => toggleLoteCompartido(l.id)} className="cc-btn" style={{ padding: "5px 8px", fontSize: 11.5, background: sel ? "var(--soil)" : "#fff", color: sel ? "#fff" : "var(--ink)", border: "1px solid var(--line)" }}>
                                  {sel ? <CheckCircle2 size={12} /> : <MapPin size={12} />} {l.nombre}
                                </button>
                              );
                            })}
                          </div>
                        </div>
                      );
                    })}
                  </div>

                  {lotesElegidosCompartido.length > 0 && (
                    <div className="mt-3 p-2" style={{ background: "#fff", border: "1px solid var(--line)", borderRadius: 8 }}>
                      <div style={{ fontSize: 11.5, fontWeight: 700, color: "#5A5647" }}>Kilos de cada lote (Kg SL)</div>
                      <div style={{ fontSize: 11, color: "#8A8570", margin: "2px 0 6px" }}>Si los cargás, el Kg SL del remito es la suma. Si los dejás vacíos, se reparten por hectáreas.</div>
                      <div className="space-y-1">
                        {lotesElegidosCompartido.map((l) => (
                          <div key={l.id} className="flex items-center justify-between gap-2">
                            <span style={{ fontSize: 12.5 }}>{l.nombre} <span style={{ color: "#8A8570", fontSize: 11 }}>· {nombreDeCampo(l.campoId || "__sin_campo__")}{l.hectareas ? ` · ${fmt(l.hectareas, 1)} ha` : ""}</span></span>
                            <input className="cc-input" style={{ padding: "6px 8px", fontSize: 13, width: 110, textAlign: "right" }} type="text" inputMode="decimal" placeholder="kg"
                              value={kgPorLoteForm[l.id] ?? ""} onChange={(e) => setKgPorLoteForm({ ...kgPorLoteForm, [l.id]: e.target.value })} />
                          </div>
                        ))}
                      </div>
                      {usarKgPorLote && <div className="cc-mono" style={{ fontSize: 12.5, textAlign: "right", marginTop: 6, fontWeight: 700 }}>Total: {fmt(sumaKgLotes, 0)} kg</div>}
                    </div>
                  )}
                </div>
              )}

              <div className="flex items-center gap-2">
                <button className="cc-btn cc-btn-primary" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={guardar}>{editId ? <Pencil size={14} /> : <Plus size={14} />} {editId ? "Guardar cambios" : "Guardar remito"}</button>
                <button className="cc-btn cc-btn-ghost" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={() => { limpiarForm(); setMostrandoForm(false); }}>Cancelar</button>
                {mensaje && <span style={{ color: "var(--soil-light)", fontWeight: 700, fontSize: 12.5 }}>{mensaje}</span>}
              </div>
            </div>
          )}

          {remitos.length === 0 ? (
            <div style={{ fontSize: 12.5, color: "#8A8570" }}>Todavía no hay remitos cargados para "{etiqueta || tipoCultivo}" en esta campaña.</div>
          ) : (
            <div style={{ overflowX: "auto" }}>
              {remitos.some(faltaValidar) && (
                <div style={{ fontSize: 11.5, color: "var(--rust)", marginBottom: 6, display: "flex", alignItems: "center", gap: 4 }}><AlertCircle size={13} /> Hay remitos con datos pendientes de confirmar (en rojo).</div>
              )}
              <table className="w-full" style={{ fontSize: 12, minWidth: 560 }}>
                <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-2 py-1.5">Fecha</th><th className="px-2 py-1.5">Remito</th><th className="px-2 py-1.5">Lote</th><th className="px-2 py-1.5 text-right">Kg SL</th><th className="px-2 py-1.5 text-right">Hum.%</th><th className="px-2 py-1.5"></th></tr></thead>
                <tbody>
                  {[...remitos].sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")).map((r) => (
                    <tr key={r.id} style={{ borderTop: "1px solid var(--line)", background: editId === r.id ? "#FDF3E0" : "transparent" }}>
                      <td className="px-2 py-1.5 cc-mono">{r.fecha}</td>
                      <td className="px-2 py-1.5">{r.remito}</td>
                      <td className="px-2 py-1.5">
                        {r.lote || "-"}{r.compartido && <span className="cc-chip" style={{ background: "#EDE7F6", color: "#5B4B8A", marginLeft: 4, fontSize: 10 }}>Compartido</span>}
                        {r.kgPorLote && <div style={{ fontSize: 10.5, color: "#8A8570", lineHeight: 1.35 }}>{Object.entries(r.kgPorLote).map(([id, kg]) => `${lotes.find((l) => l.id === id)?.nombre || "lote"}: ${fmt(kg, 0)} kg`).join(" · ")}</div>}
                      </td>
                      <td className="px-2 py-1.5 text-right cc-mono" style={{ color: !r.kgSL ? "var(--rust)" : "var(--ink)", fontWeight: !r.kgSL ? 700 : 400 }}>{r.kgSL ? fmt(r.kgSL) : "A confirmar"}</td>
                      <td className="px-2 py-1.5 text-right cc-mono" style={{ color: !r.humedad ? "var(--rust)" : "var(--ink)", fontWeight: !r.humedad ? 700 : 400 }}>{r.humedad ? fmt(r.humedad, 1) : "A confirmar"}</td>
                      <td className="px-2 py-1.5 text-right">
                        {puedeEditar && (
                          <div className="flex gap-1 justify-end">
                            <button onClick={() => editar(r)} title="Editar"><Pencil size={14} color="var(--frost)" /></button>
                            <button onClick={() => eliminar(r.id)} title="Eliminar"><Trash2 size={14} color="var(--rust)" /></button>
                          </div>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </>
      )}
    </div>
  );
}

function CosechaVentaCard({ grupo, ventasPool, ventasPoolApi, ventasApiGlobal, puedeEditar }) {
  const [mostrandoForm, setMostrandoForm] = useState(false);
  const [fecha, setFecha] = useState("");
  const [origen, setOrigen] = useState("");
  const [toneladas, setToneladas] = useState("");
  const [precio, setPrecio] = useState("");
  const [guardando, setGuardando] = useState(false);
  const [mensaje, setMensaje] = useState("");

  const pct = grupo.cosechadoTon ? Math.min((grupo.vendidoTon / grupo.cosechadoTon) * 100, 100) : 0;
  const colorRestante = grupo.restanteTon < -0.01 ? "var(--rust)" : "var(--soil-light)";

  const registrarVenta = async () => {
    const ton = Number(toneladas), pre = Number(precio);
    if (!fecha || !ton || !pre) { alert("Completá fecha, toneladas y U$S/ton."); return; }
    if (ton <= 0 || pre <= 0) { alert("Toneladas y precio tienen que ser mayores a 0."); return; }
    const cultivosConSuperficie = grupo.cultivos.filter((c) => c.superficie > 0);
    if (!cultivosConSuperficie.length) { alert("Ninguno de estos cultivos tiene hectáreas cargadas todavía — andá a 'Lotes' en cada cultivo antes de repartir una venta."); return; }
    setGuardando(true);
    try {
      const superficieTotal = cultivosConSuperficie.reduce((s, c) => s + c.superficie, 0);
      const refs = await Promise.all(cultivosConSuperficie.map((c) => {
        const toneladasCultivo = ton * (c.superficie / superficieTotal);
        return ventasApiGlobal.add({ cultivoId: c.id, fecha, origen, toneladas: toneladasCultivo, dolaresPorTonelada: pre });
      }));
      await ventasPoolApi.add({
        campaniaId: grupo.campaniaId, tipoCultivo: grupo.tipoCultivo, categoria: grupo.categoria, sociedadClave: grupo.sociedadClave || "",
        fecha, origen, toneladas: ton, dolaresPorTonelada: pre, ventaIds: refs.map((r) => r.id),
      });
      setFecha(""); setOrigen(""); setToneladas(""); setPrecio(""); setMostrandoForm(false);
      setMensaje("Venta repartida ✓"); setTimeout(() => setMensaje(""), 2500);
    } finally { setGuardando(false); }
  };

  const eliminarVenta = async (pool) => {
    if (!confirm("Esto va a borrar la venta y los ingresos que se repartieron en cada cultivo. ¿Continuar?")) return;
    await Promise.all((pool.ventaIds || []).map((id) => ventasApiGlobal.remove(id)));
    await ventasPoolApi.remove(pool.id);
  };

  return (
    <div className="cc-card p-4">
      <div className="flex items-center justify-between mb-3">
        <div>
          <div className="cc-h" style={{ fontSize: 16, fontWeight: 600 }}>
            <span className="cc-chip" style={{ background: CAT_COLOR[grupo.categoria] + "22", color: CAT_COLOR[grupo.categoria], marginRight: 6 }}>{grupo.categoria === "verano" ? "V" : "I"}</span>
            {grupo.etiqueta || grupo.tipoCultivo}
          </div>
          <div style={{ fontSize: 12, color: "#8A8570" }}>{grupo.campaniaNombre} · {grupo.cultivos.length} cultivo{grupo.cultivos.length !== 1 ? "s" : ""} · {fmt(grupo.superficieTotal, 1)} ha</div>
        </div>
      </div>

      <div className="grid grid-cols-3 gap-2 mb-2">
        <MiniStat label="Cosechado" value={`${fmt(grupo.cosechadoTon, 2)} tn`} />
        <MiniStat label="Vendido" value={`${fmt(grupo.vendidoTon, 2)} tn`} />
        <MiniStat label="Resta vender" value={`${fmt(grupo.restanteTon, 2)} tn`} />
      </div>
      <div style={{ background: "#EEEADA", borderRadius: 99, height: 8, marginBottom: 10, overflow: "hidden" }}>
        <div style={{ width: `${pct}%`, background: colorRestante, height: "100%", borderRadius: 99 }} />
      </div>
      {grupo.restanteTon < -0.01 && <div style={{ fontSize: 11.5, color: "var(--rust)", marginBottom: 8 }}>Vendiste más de lo cosechado hasta ahora — revisá los números cuando tengas todos los remitos cargados.</div>}

      {ventasPool.length > 0 && (
        <div className="space-y-1 mb-3" style={{ fontSize: 12 }}>
          {[...ventasPool].sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")).map((v) => (
            <div key={v.id} className="flex items-center justify-between" style={{ borderTop: "1px solid var(--line)", paddingTop: 4 }}>
              <span>{v.fecha} · {v.origen || "sin origen"} · {fmt(v.toneladas, 2)} tn @ {fmtUSD(v.dolaresPorTonelada)}</span>
              {puedeEditar && <button onClick={() => eliminarVenta(v)}><Trash2 size={14} color="var(--rust)" /></button>}
            </div>
          ))}
        </div>
      )}

      {puedeEditar && (
        mostrandoForm ? (
          <div className="space-y-2" style={{ borderTop: "1px solid var(--line)", paddingTop: 10 }}>
            <div className="grid gap-2" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(110px,1fr))" }}>
              <input className="cc-input" type="date" value={fecha} onChange={(e) => setFecha(e.target.value)} />
              <input className="cc-input" value={origen} onChange={(e) => setOrigen(e.target.value)} placeholder="Origen" />
              <input className="cc-input" type="number" value={toneladas} onChange={(e) => setToneladas(e.target.value)} placeholder="Toneladas" />
              <input className="cc-input" type="number" value={precio} onChange={(e) => setPrecio(e.target.value)} placeholder="U$S/ton" />
            </div>
            <div className="flex items-center gap-2">
              <button className="cc-btn cc-btn-primary" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={registrarVenta} disabled={guardando}>
                {guardando ? <Loader2 size={15} className="animate-spin" /> : <Plus size={15} />} Registrar venta
              </button>
              <button className="cc-btn cc-btn-ghost" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={() => setMostrandoForm(false)}>Cancelar</button>
              {mensaje && <span style={{ color: "var(--soil-light)", fontWeight: 700, fontSize: 12.5 }}>{mensaje}</span>}
            </div>
          </div>
        ) : (
          <button className="cc-btn cc-btn-ghost" onClick={() => setMostrandoForm(true)}><Plus size={16} /> Cargar venta</button>
        )
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Fotos y asistente: ayudas compartidas                               */
/* ------------------------------------------------------------------ */
// Las fotos del celular pesan varios MB: se achican antes de subirlas (si algo falla, se sube la original)
async function comprimirImagen(file, maxLado = 1600, calidad = 0.8) {
  try {
    const url = URL.createObjectURL(file);
    const img = await new Promise((resolve, reject) => { const i = new Image(); i.onload = () => resolve(i); i.onerror = reject; i.src = url; });
    URL.revokeObjectURL(url);
    const escala = Math.min(1, maxLado / Math.max(img.width, img.height));
    const canvas = document.createElement("canvas");
    canvas.width = Math.round(img.width * escala);
    canvas.height = Math.round(img.height * escala);
    canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/jpeg", calidad));
    return blob || file;
  } catch (e) { return file; }
}

// Fecha de hoy según el reloj del celular (no en UTC, que de noche ya marca "mañana")
const hoyLocalISO = () => {
  const d = new Date();
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
};

// Igual que askClaudeJSON pero devuelve el texto de la respuesta tal cual (y con errores que explican qué pasó)
async function askClaudeTexto(content) {
  let res;
  try {
    res = await fetch("/api/ask-claude", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ content }),
    });
  } catch (e) {
    throw new Error(navigator.onLine === false ? "Tu celular no tiene conexión a internet." : "No se pudo conectar con el servidor de la app.");
  }
  let data = null;
  try { data = await res.json(); } catch (e) { /* la respuesta no era JSON */ }
  if (!res.ok) {
    const detalle = typeof data?.error === "string" ? data.error : data?.error?.message || "";
    if (res.status === 504 || res.status === 502) throw new Error(`El servidor tardó demasiado en responder (error ${res.status}). Probá con una pregunta más corta.`);
    if (res.status === 413) throw new Error("Hay demasiados datos para enviar (error 413).");
    if (res.status === 404) throw new Error("No se encontró el servicio de IA de la app (error 404).");
    throw new Error(`Error ${res.status}${detalle ? `: ${detalle}` : ""}`);
  }
  const texto = (data?.content || []).map((b) => b.text || "").join("\n").trim();
  if (!texto) throw new Error("La IA no devolvió ninguna respuesta.");
  return texto;
}

// Qué pasó cuando falla el dictado por voz
function mensajeErrorVoz(codigo) {
  if (codigo === "not-allowed" || codigo === "service-not-allowed") return "No hay permiso para usar el micrófono (o este navegador no lo permite en la app instalada). Probá con el micrófono del teclado del celular.";
  if (codigo === "network") return "El dictado por voz necesita internet y no pudo conectarse.";
  if (codigo === "no-speech") return "No se escuchó nada. Probá de nuevo.";
  if (codigo === "audio-capture") return "No se encontró un micrófono.";
  return `No se pudo usar el dictado por voz (${codigo || "error"}).`;
}

/* ------------------------------------------------------------------ */
/*  Cuaderno de campo: notas con fotos por lote                         */
/* ------------------------------------------------------------------ */
function CuadernoView({ lotes, campos, notas, notasApi, user, puedeEditar = true, loteInicial = null }) {
  const [filtroLote, setFiltroLote] = useState(loteInicial || "");
  const [busqueda, setBusqueda] = useState("");
  const [mostrandoForm, setMostrandoForm] = useState(false);
  const [editId, setEditId] = useState(null);
  const [form, setForm] = useState({ loteId: loteInicial || "", fecha: hoyLocalISO(), texto: "" });
  const [fotosNuevas, setFotosNuevas] = useState([]); // [{ file, preview }]
  const [fotosActuales, setFotosActuales] = useState([]); // fotos ya guardadas de la nota que se edita
  const [progreso, setProgreso] = useState("");
  const [error, setError] = useState("");
  const [visor, setVisor] = useState(null);
  const [grabando, setGrabando] = useState(false);
  const recRef = useRef(null);
  const [guardando, ejecutarGuardado] = useGuardadoUnico();

  useEffect(() => { if (loteInicial) { setFiltroLote(loteInicial); setForm((f) => ({ ...f, loteId: loteInicial })); } }, [loteInicial]);
  useEffect(() => () => { try { recRef.current?.stop(); } catch (e) { /* ya estaba detenido */ } }, []);

  const gruposLotes = [...campos.map((c) => ({ id: c.id, nombre: c.nombre })), { id: "__sin__", nombre: "Sin campo" }]
    .map((g) => ({ ...g, lotes: lotes.filter((l) => (g.id === "__sin__" ? !l.campoId : l.campoId === g.id)) }))
    .filter((g) => g.lotes.length > 0);

  const limpiarForm = () => {
    setEditId(null); setForm({ loteId: filtroLote || "", fecha: hoyLocalISO(), texto: "" });
    setFotosNuevas([]); setFotosActuales([]); setProgreso(""); setError(""); setMostrandoForm(false);
  };

  const agregarFotos = (e) => {
    const archivos = Array.from(e.target.files || []).filter((f) => f.type.startsWith("image/"));
    e.target.value = "";
    if (!archivos.length) return;
    const cupo = 10 - fotosNuevas.length - fotosActuales.length;
    if (cupo <= 0) { setError("Máximo 10 fotos por nota."); return; }
    setError("");
    setFotosNuevas((prev) => [...prev, ...archivos.slice(0, cupo).map((file) => ({ file, preview: URL.createObjectURL(file) }))]);
  };

  const dictar = () => {
    if (grabando) { try { recRef.current?.stop(); } catch (e) { /* nada */ } return; }
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) { setError("Este navegador no permite dictar por voz. Probá con el micrófono del teclado del celular."); return; }
    const base = form.texto ? `${form.texto.trim()} ` : "";
    const rec = new SR();
    rec.lang = "es-UY"; rec.continuous = true; rec.interimResults = true;
    rec.onresult = (ev) => { let t = ""; for (let i = 0; i < ev.results.length; i++) t += ev.results[i][0].transcript; setForm((f) => ({ ...f, texto: `${base}${t}`.trim() })); };
    rec.onerror = (ev) => { setGrabando(false); setError(mensajeErrorVoz(ev?.error)); };
    rec.onend = () => setGrabando(false);
    rec.start(); recRef.current = rec; setGrabando(true); setError("");
  };

  const guardar = () => ejecutarGuardado(async () => {
    setError("");
    if (!form.loteId) { setError("Elegí el lote."); return; }
    if (!form.texto.trim() && fotosNuevas.length === 0 && fotosActuales.length === 0) { setError("Escribí una nota o agregá al menos una foto."); return; }
    const lote = lotes.find((l) => l.id === form.loteId);
    const campo = campos.find((c) => c.id === lote?.campoId);
    try {
      const subidas = [];
      for (let i = 0; i < fotosNuevas.length; i++) {
        setProgreso(`Subiendo foto ${i + 1} de ${fotosNuevas.length}...`);
        const blob = await comprimirImagen(fotosNuevas[i].file);
        const path = `cuaderno/${form.loteId}/${Date.now()}_${i}.jpg`;
        const r = ref(storage, path);
        await uploadBytes(r, blob, { contentType: "image/jpeg" });
        subidas.push({ url: await getDownloadURL(r), path });
      }
      setProgreso("");
      const datos = { loteId: form.loteId, loteNombre: lote?.nombre || "", campoNombre: campo?.nombre || "", fecha: form.fecha || hoyLocalISO(), texto: form.texto.trim(), fotos: [...fotosActuales, ...subidas] };
      if (editId) await notasApi.update(editId, datos); else await notasApi.add(datos);
      limpiarForm();
    } catch (e) {
      console.error("Cuaderno: no se pudo guardar", e);
      setProgreso("");
      const sinRed = typeof navigator !== "undefined" && navigator.onLine === false;
      setError(`No se pudo guardar${sinRed ? ": no hay conexión a internet" : ""}. Lo que escribiste sigue acá, no se perdió. Detalle técnico: ${e?.code || e?.name || "error"}${e?.message ? ` - ${e.message}` : ""}`);
    }
  });

  const editar = (n) => {
    setEditId(n.id); setMostrandoForm(true); setError("");
    setForm({ loteId: n.loteId || "", fecha: n.fecha || hoyLocalISO(), texto: n.texto || "" });
    setFotosActuales(n.fotos || []); setFotosNuevas([]);
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const eliminar = (n) => { if (confirm("Esta nota se moverá a la papelera. ¿Continuar?")) notasApi.remove(n.id); };

  const q = busqueda.trim().toLowerCase();
  const visibles = [...notas]
    .filter((n) => (!filtroLote || n.loteId === filtroLote) && (!q || [n.texto, n.loteNombre, n.campoNombre].some((v) => (v || "").toLowerCase().includes(q))))
    .sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "") || (b.creadoEn || "").localeCompare(a.creadoEn || ""));

  return (
    <div className="space-y-5" style={{ maxWidth: 860 }}>
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Cuaderno de campo</div>
          <div style={{ fontSize: 12.5, color: "#8A8570" }}>Anotá lo que ves en cada lote, con fotos: plagas, estado del cultivo, lluvias, lo que sea. Queda guardado con la fecha.</div>
        </div>
        {puedeEditar && !mostrandoForm && <button className="cc-btn cc-btn-primary" onClick={() => { setMostrandoForm(true); setForm((f) => ({ ...f, loteId: f.loteId || filtroLote || "" })); }}><Plus size={18} /> Nueva nota</button>}
      </div>

      {puedeEditar && mostrandoForm && (
        <div className="cc-card p-4 space-y-3">
          {editId && <div className="flex items-center gap-2" style={{ background: "#FDF3E0", border: "1px solid var(--gold)", borderRadius: 8, padding: "6px 10px", fontSize: 12.5, color: "#7A5A1E" }}><Pencil size={16} /> Editando una nota ya guardada.</div>}
          <div className="grid gap-3" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(200px,1fr))" }}>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Lote</label>
              <select className="cc-input" value={form.loteId} onChange={(e) => setForm({ ...form, loteId: e.target.value })}>
                <option value="">Elegir lote...</option>
                {gruposLotes.map((g) => <optgroup key={g.id} label={g.nombre}>{g.lotes.map((l) => <option key={l.id} value={l.id}>{l.nombre}</option>)}</optgroup>)}
              </select>
            </div>
            <div>
              <label style={{ fontSize: 12, color: "#8A8570" }}>Fecha</label>
              <input className="cc-input" type="date" value={form.fecha} onChange={(e) => setForm({ ...form, fecha: e.target.value })} />
            </div>
          </div>
          <div>
            <div className="flex items-center justify-between">
              <label style={{ fontSize: 12, color: "#8A8570" }}>Nota</label>
              <button type="button" className="cc-btn cc-btn-ghost" style={{ padding: "4px 10px", fontSize: 12 }} onClick={dictar}>
                {grabando ? <MicOff size={14} color="var(--rust)" /> : <Mic size={14} />} {grabando ? "Detener" : "Dictar"}
              </button>
            </div>
            <textarea className="cc-input" rows={4} value={form.texto} onChange={(e) => setForm({ ...form, texto: e.target.value })} placeholder="Ej: Se ven manchas en hojas del tercio norte, empezando a aparecer chinches..." style={{ resize: "vertical" }} />
          </div>

          <div>
            <label style={{ fontSize: 12, color: "#8A8570" }}>Fotos (hasta 10)</label>
            <div className="flex flex-wrap gap-2 mt-1">
              {fotosActuales.map((f, i) => (
                <div key={f.path || f.url} style={{ position: "relative" }}>
                  <img src={f.url} alt="" style={{ width: 84, height: 84, objectFit: "cover", borderRadius: 8, border: "1px solid var(--line)" }} />
                  <button type="button" onClick={() => setFotosActuales(fotosActuales.filter((_, k) => k !== i))} title="Quitar foto" style={{ position: "absolute", top: -6, right: -6, background: "#fff", border: "1px solid var(--line)", borderRadius: "50%", width: 22, height: 22, display: "flex", alignItems: "center", justifyContent: "center" }}><X size={13} color="var(--rust)" /></button>
                </div>
              ))}
              {fotosNuevas.map((f, i) => (
                <div key={f.preview} style={{ position: "relative" }}>
                  <img src={f.preview} alt="" style={{ width: 84, height: 84, objectFit: "cover", borderRadius: 8, border: "2px solid var(--gold)" }} />
                  <button type="button" onClick={() => setFotosNuevas(fotosNuevas.filter((_, k) => k !== i))} title="Quitar foto" style={{ position: "absolute", top: -6, right: -6, background: "#fff", border: "1px solid var(--line)", borderRadius: "50%", width: 22, height: 22, display: "flex", alignItems: "center", justifyContent: "center" }}><X size={13} color="var(--rust)" /></button>
                </div>
              ))}
            </div>
            <div className="flex flex-wrap gap-2 mt-2">
              <label className="cc-btn cc-btn-ghost" style={{ cursor: "pointer" }}>
                <Camera size={17} /> Sacar foto
                <input type="file" accept="image/*" capture="environment" style={{ display: "none" }} onChange={agregarFotos} />
              </label>
              <label className="cc-btn cc-btn-ghost" style={{ cursor: "pointer" }}>
                <Plus size={17} /> Elegir de la galería
                <input type="file" accept="image/*" multiple style={{ display: "none" }} onChange={agregarFotos} />
              </label>
            </div>
          </div>

          {error && <div style={{ fontSize: 12.5, color: "var(--rust)" }}>{error}</div>}
          {progreso && <div style={{ fontSize: 12.5, color: "#8A8570" }}>{progreso}</div>}
          <div className="flex items-center gap-2">
            <button className="cc-btn cc-btn-primary" onClick={guardar} disabled={guardando}>
              {guardando ? <Loader2 size={18} className="animate-spin" /> : editId ? <Pencil size={18} /> : <Plus size={18} />} {guardando ? "Guardando..." : editId ? "Guardar cambios" : "Guardar nota"}
            </button>
            <button className="cc-btn cc-btn-ghost" onClick={limpiarForm} disabled={guardando}><X size={18} /> Cancelar</button>
          </div>
        </div>
      )}

      <div className="flex gap-3 flex-wrap">
        <div style={{ minWidth: 220 }}>
          <select className="cc-input" value={filtroLote} onChange={(e) => setFiltroLote(e.target.value)}>
            <option value="">Todos los lotes</option>
            {gruposLotes.map((g) => <optgroup key={g.id} label={g.nombre}>{g.lotes.map((l) => <option key={l.id} value={l.id}>{l.nombre}</option>)}</optgroup>)}
          </select>
        </div>
        <div style={{ position: "relative", flex: 1, minWidth: 200, maxWidth: 360 }}>
          <Search size={15} color="#8A8570" style={{ position: "absolute", left: 10, top: "50%", transform: "translateY(-50%)", pointerEvents: "none" }} />
          <input className="cc-input" style={{ paddingLeft: 32 }} value={busqueda} onChange={(e) => setBusqueda(e.target.value)} placeholder="Buscar en las notas..." />
        </div>
      </div>

      {notas.length === 0 ? (
        <EmptyState icon={BookOpen} title="Todavía no hay notas" text="Sacá una foto o anotá lo que ves en un lote y queda guardado acá, con la fecha, para consultarlo cuando haga falta." />
      ) : visibles.length === 0 ? (
        <div style={{ fontSize: 13, color: "#8A8570" }}>Ninguna nota coincide con el filtro.</div>
      ) : (
        <div className="space-y-3">
          {visibles.map((n) => (
            <div key={n.id} className="cc-card p-4">
              <div className="flex items-start justify-between gap-2 flex-wrap">
                <div>
                  <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>
                    <MapPin size={14} style={{ display: "inline", verticalAlign: "-1px", marginRight: 4 }} />{n.loteNombre || "Lote"}
                    {n.campoNombre && <span style={{ color: "#8A8570", fontWeight: 400, fontSize: 13 }}> · {n.campoNombre}</span>}
                  </div>
                  <div style={{ fontSize: 12, color: "#8A8570" }}>{n.fecha}{n.creadoPor ? ` · ${n.creadoPor}` : ""}</div>
                </div>
                {puedeEditar && (
                  <div className="flex gap-2">
                    <button onClick={() => editar(n)} title="Editar"><Pencil size={16} color="var(--frost)" /></button>
                    <button onClick={() => eliminar(n)} title="Eliminar"><Trash2 size={16} color="var(--rust)" /></button>
                  </div>
                )}
              </div>
              {n.texto && <div style={{ whiteSpace: "pre-wrap", fontSize: 13.5, marginTop: 8 }}>{n.texto}</div>}
              {(n.fotos || []).length > 0 && (
                <div className="flex flex-wrap gap-2 mt-3">
                  {n.fotos.map((f, i) => (
                    <button key={f.path || f.url} onClick={() => setVisor({ fotos: n.fotos, indice: i })} title="Ver foto" style={{ padding: 0, border: "none", background: "transparent" }}>
                      <img src={f.url} alt="" loading="lazy" style={{ width: 96, height: 96, objectFit: "cover", borderRadius: 8, border: "1px solid var(--line)" }} />
                    </button>
                  ))}
                </div>
              )}
            </div>
          ))}
        </div>
      )}

      {visor && (
        <div onClick={() => setVisor(null)} style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.88)", zIndex: 2000, display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column", padding: 12 }}>
          <img src={visor.fotos[visor.indice].url} alt="" onClick={(e) => e.stopPropagation()} style={{ maxWidth: "100%", maxHeight: "78vh", objectFit: "contain", borderRadius: 8 }} />
          <div className="flex items-center gap-4 mt-3" onClick={(e) => e.stopPropagation()} style={{ color: "#fff", fontSize: 13 }}>
            {visor.fotos.length > 1 && <button onClick={() => setVisor({ ...visor, indice: (visor.indice - 1 + visor.fotos.length) % visor.fotos.length })} title="Anterior" style={{ background: "transparent", border: "none" }}><ChevronLeft size={26} color="#fff" /></button>}
            <span>{visor.indice + 1} / {visor.fotos.length}</span>
            {visor.fotos.length > 1 && <button onClick={() => setVisor({ ...visor, indice: (visor.indice + 1) % visor.fotos.length })} title="Siguiente" style={{ background: "transparent", border: "none" }}><ChevronRight size={26} color="#fff" /></button>}
            <a href={visor.fotos[visor.indice].url} target="_blank" rel="noreferrer" style={{ color: "#fff", textDecoration: "underline" }}>Abrir original</a>
            <button onClick={() => setVisor(null)} title="Cerrar" style={{ background: "transparent", border: "none" }}><X size={24} color="#fff" /></button>
          </div>
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Asistente: preguntarle a la app por voz o escrito                   */
/* ------------------------------------------------------------------ */
// Resumen compacto de todos los datos para que la IA pueda responder preguntas
function armarContextoAsistente(d) {
  const r2 = (n) => Math.round(Number(n || 0) * 100) / 100;
  const nomCampania = (id) => { const x = d.campanias.find((k) => k.id === id); return x ? (x.nombre || x.anio) : ""; };
  const nomCultivo = (id) => d.cultivos.find((k) => k.id === id)?.nombre || "";
  const nomCampo = (l) => d.campos.find((c) => c.id === l.campoId)?.nombre || "Sin campo";
  const masNuevos = (lista, tope) => [...lista].sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")).slice(0, tope);

  const cultivos = d.cultivos.map((c) => {
    const lotesC = d.lotes.filter((l) => (c.loteIds || []).includes(l.id));
    const remitosCampania = d.remitosTodos.filter((r) => r.campaniaId === c.campaniaId);
    const tnCosechadas = (c.loteIds || []).reduce((s, id) => s + kgAtribuidoALote(remitosCampania, id, d.lotes), 0) / 1000;
    const gastosC = d.gastosTodos.filter((g) => g.cultivoId === c.id);
    const porCategoria = {};
    gastosC.forEach((g) => { const k = catGasto(g); porCategoria[k] = r2((porCategoria[k] || 0) + Number(g.monto || 0)); });
    const ventasC = d.ventasTodas.filter((v) => v.cultivoId === c.id);
    const gastosTotal = gastosC.reduce((s, g) => s + Number(g.monto || 0), 0);
    const ingresos = ventasC.reduce((s, v) => s + Number(v.toneladas || 0) * Number(v.dolaresPorTonelada || 0), 0);
    const ha = lotesC.reduce((s, l) => s + Number(l.hectareas || 0), 0);
    return {
      campania: nomCampania(c.campaniaId), cultivo: c.nombre, tipo: c.tipo || c.nombre, categoria: c.categoria,
      propiedad: c.enSociedad ? `sociedad${c.socios ? ` con ${c.socios}` : ""}` : "propio",
      hectareas: r2(ha), lotes: lotesC.map((l) => `${l.nombre} (${nomCampo(l)}, ${r2(l.hectareas)} ha)`),
      gastosTotalUSD: r2(gastosTotal), gastosPorCategoriaUSD: porCategoria, ingresosUSD: r2(ingresos), margenUSD: r2(ingresos - gastosTotal),
      toneladasCosechadas: r2(tnCosechadas), toneladasVendidas: r2(ventasC.reduce((s, v) => s + Number(v.toneladas || 0), 0)),
      rindeTnHa: ha > 0 && tnCosechadas > 0 ? r2(tnCosechadas / ha) : null,
    };
  });

  const ordenes = [...d.ordenesTodas].sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")).slice(0, 300).map((o) => ({
    n: o.numero, fecha: o.fecha, labor: o.detalle || "", cultivos: nombresCultivosDeOrden(o, d.cultivos), estado: estadoOrden(o.items || []),
    lotes: d.lotes.filter((l) => (o.loteIds || []).includes(l.id)).map((l) => etiquetaLoteDeOrden(o, l)), hectareas: r2(o.superficie), valorLaborUSDha: o.valorLaborPorHa ?? null,
    insumos: (o.items || []).map((it) => `${it.insumoNombre}: ${r2(it.dosisPorHa)}/ha -> ${r2(it.confirmado ? it.litrosReales : it.litrosCalculados)} ${abrevUnidad(it.unidad)}${it.confirmado ? "" : " (sin confirmar)"}`),
  }));

  return JSON.stringify({
    hoy: hoyLocalISO(),
    nota: "Montos en U$S. tn = toneladas. ha = hectareas.",
    cultivos,
    gastos: {
      columnas: ["fecha", "cultivo", "categoria", "origen_o_insumo", "cantidad_insumo", "orden_N", "monto_USD", "socio"],
      filas: masNuevos(d.gastosTodos, 1500).map((g) => [g.fecha, nomCultivo(g.cultivoId), catGasto(g), g.origen || "", g.insumoNombre ? r2(g.litrosUsados) : null, g.ordenNumero || null, r2(g.monto), g.socio || ""]),
    },
    ordenes,
    remitos: {
      columnas: ["fecha", "remito", "campania", "cultivo", "lotes", "kgSL", "humedad"],
      filas: masNuevos(d.remitosTodos, 600).map((r) => [r.fecha, r.remito, nomCampania(r.campaniaId), r.tipoCultivo || "", r.lote || "", r.kgSL || 0, r.humedad || 0]),
    },
    ventas: {
      columnas: ["fecha", "cultivo", "comprador", "toneladas", "USD_por_tn"],
      filas: masNuevos(d.ventasTodas, 600).map((v) => [v.fecha, nomCultivo(v.cultivoId), v.origen || "", r2(v.toneladas), r2(v.dolaresPorTonelada)]),
    },
    stockInsumos: d.stockInsumos.map((i) => ({ insumo: i.nombre, unidad: i.unidad, comprado: r2(i.litrosComprados), consumido: r2(i.litrosConsumidos), disponible: r2(i.disponible), costoPromedioUSD: r2(i.costoPromedioPorLitro) })),
    compras: {
      columnas: ["fecha", "proveedor", "insumo", "cantidad", "unidad", "precio_total_USD", "factura"],
      filas: masNuevos(d.insumosCompras, 800).map((x) => [x.fecha, x.origen || "", x.nombre, r2(x.litros), x.unidad || "", r2(x.precio), x.numeroFactura || ""]),
    },
    lotes: d.lotes.map((l) => [nomCampo(l), l.nombre, r2(l.hectareas)]),
    cuaderno: masNuevos(d.notas || [], 200).map((n) => [n.fecha, n.loteNombre || "", (n.texto || "").slice(0, 300), (n.fotos || []).length]),
  });
}

const INSTRUCCIONES_ASISTENTE = `Sos el asistente de AgroCosto, una app de gestión de costos agrícolas de un productor de Uruguay.
Respondé SOLO con los datos que te paso abajo (JSON). Si un dato no está, decilo claramente y no inventes nada.
Los montos están en dólares (U$S). Cuando hagas cuentas, mostrá la cuenta de forma breve (ej: "3.000 / 50 ha = U$S 60/ha").
Escribí en español rioplatense, claro y corto (hasta unos 12 renglones). Podés usar listas cortas y **negrita** para lo importante, pero no tablas.
Si la pregunta es ambigua, elegí la interpretación más razonable y aclará cuál usaste.
Los cultivos "propios" y los de "sociedad" se llevan por separado; si la pregunta no aclara, mencioná la diferencia.`;

function AsistenteView({ armarContexto }) {
  const [mensajes, setMensajes] = useState([]);
  const [entrada, setEntrada] = useState("");
  const [cargando, setCargando] = useState(false);
  const [grabando, setGrabando] = useState(false);
  const [error, setError] = useState("");
  const [leerEnVoz, setLeerEnVoz] = useState(() => { try { return localStorage.getItem("cc_asistente_voz") === "1"; } catch (e) { return false; } });
  const recRef = useRef(null);
  const finRef = useRef(null);

  useEffect(() => { finRef.current?.scrollIntoView({ behavior: "smooth", block: "end" }); }, [mensajes, cargando]);
  useEffect(() => () => { try { recRef.current?.stop(); } catch (e) { /* nada */ } window.speechSynthesis?.cancel(); }, []);

  const hablar = (texto) => {
    if (!window.speechSynthesis) return;
    window.speechSynthesis.cancel();
    const u = new SpeechSynthesisUtterance(texto.replace(/[*_#`]/g, ""));
    u.lang = "es-UY"; u.rate = 1;
    window.speechSynthesis.speak(u);
  };
  const alternarVoz = () => {
    const nuevo = !leerEnVoz;
    setLeerEnVoz(nuevo);
    try { localStorage.setItem("cc_asistente_voz", nuevo ? "1" : "0"); } catch (e) { /* nada */ }
    if (!nuevo) window.speechSynthesis?.cancel();
  };

  const preguntar = async (texto) => {
    const q = (texto ?? entrada).trim();
    if (!q || cargando) return;
    setError("");
    const previos = mensajes.slice(-6);
    setMensajes((ms) => [...ms, { rol: "usuario", texto: q }]);
    setEntrada(""); setCargando(true);
    try {
      const conversacion = previos.map((m) => `${m.rol === "usuario" ? "Productor" : "Asistente"}: ${m.texto}`).join("\n");
      let datos;
      try { datos = armarContexto(); } catch (e) { console.error("Asistente: no se pudieron preparar los datos", e); throw new Error(`No pude preparar tus datos para la consulta (error interno: ${e?.message || "desconocido"}).`); }
      const respuesta = await askClaudeTexto(`${INSTRUCCIONES_ASISTENTE}\n\nDATOS:\n${datos}\n\nCONVERSACIÓN ANTERIOR:\n${conversacion || "(ninguna)"}\n\nPREGUNTA DEL PRODUCTOR:\n${q}`);
      setMensajes((ms) => [...ms, { rol: "asistente", texto: respuesta || "No pude armar una respuesta. Probá preguntarlo de otra forma." }]);
      if (leerEnVoz && respuesta) hablar(respuesta);
    } catch (e) {
      console.error("Asistente: falló la consulta", e);
      setMensajes((ms) => [...ms, { rol: "asistente", texto: `No pude responder. ${e?.message || "Error desconocido."}`, error: true }]);
    } finally { setCargando(false); }
  };

  const dictar = () => {
    if (grabando) { try { recRef.current?.stop(); } catch (e) { /* nada */ } return; }
    const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SR) { setError("Este navegador no permite dictar por voz. Probá con el micrófono del teclado del celular."); return; }
    window.speechSynthesis?.cancel();
    const rec = new SR();
    rec.lang = "es-UY"; rec.continuous = false; rec.interimResults = true;
    let ultimo = "";
    rec.onresult = (ev) => { let t = ""; for (let i = 0; i < ev.results.length; i++) t += ev.results[i][0].transcript; ultimo = t; setEntrada(t); };
    rec.onerror = (ev) => { setGrabando(false); setError(mensajeErrorVoz(ev?.error)); };
    rec.onend = () => { setGrabando(false); if (ultimo.trim()) preguntar(ultimo); };
    rec.start(); recRef.current = rec; setGrabando(true); setError("");
  };

  // Negritas simples (**texto**) en las respuestas
  const conNegritas = (t) => t.split(/(\*\*[^*]+\*\*)/g).map((p, i) => (p.startsWith("**") && p.endsWith("**") ? <b key={i}>{p.slice(2, -2)}</b> : <React.Fragment key={i}>{p}</React.Fragment>));
  const ejemplos = ["¿Cuánto gasté en total en esta campaña?", "¿Qué cultivo tiene mejor margen por hectárea?", "¿Cuánta soja me falta vender?", "¿Cuánto gasté en glifosato?", "¿Qué insumos tengo en stock?"];

  return (
    <div className="space-y-4" style={{ maxWidth: 760 }}>
      <div className="flex items-start justify-between flex-wrap gap-2">
        <div>
          <div className="cc-h" style={{ fontSize: 20, fontWeight: 600, display: "flex", alignItems: "center", gap: 8 }}><Sparkles size={20} color="var(--gold)" /> Preguntale a la app</div>
          <div style={{ fontSize: 12.5, color: "#8A8570" }}>Preguntá en tus palabras, escribiendo o hablando, y responde con los datos que tenés cargados.</div>
        </div>
        <div className="flex gap-2">
          <button className="cc-btn cc-btn-ghost" style={{ padding: "6px 10px", fontSize: 12.5 }} onClick={alternarVoz} title="Leer las respuestas en voz alta">
            {leerEnVoz ? <Volume2 size={16} color="var(--soil-light)" /> : <VolumeX size={16} />} {leerEnVoz ? "Lee las respuestas" : "No lee"}
          </button>
          {mensajes.length > 0 && <button className="cc-btn cc-btn-ghost" style={{ padding: "6px 10px", fontSize: 12.5 }} onClick={() => { window.speechSynthesis?.cancel(); setMensajes([]); setError(""); }}><RotateCcw size={15} /> Nueva conversación</button>}
        </div>
      </div>

      {mensajes.length === 0 && (
        <div className="flex flex-wrap gap-2">
          {ejemplos.map((e) => <button key={e} className="cc-btn cc-btn-ghost" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={() => preguntar(e)}>{e}</button>)}
        </div>
      )}

      <div className="space-y-3">
        {mensajes.map((m, i) => (
          <div key={i} style={{ display: "flex", justifyContent: m.rol === "usuario" ? "flex-end" : "flex-start" }}>
            <div style={{
              maxWidth: "88%", padding: "9px 13px", borderRadius: 12, fontSize: 13.5, whiteSpace: "pre-wrap", lineHeight: 1.45,
              background: m.rol === "usuario" ? "var(--soil)" : m.error ? "#FBEAEA" : "#fff", color: m.rol === "usuario" ? "#fff" : "var(--ink)",
              border: m.rol === "usuario" ? "none" : "1px solid var(--line)",
            }}>{m.rol === "usuario" ? m.texto : conNegritas(m.texto)}</div>
          </div>
        ))}
        {cargando && <div style={{ fontSize: 13, color: "#8A8570", display: "flex", alignItems: "center", gap: 6 }}><Loader2 size={15} className="animate-spin" /> Pensando...</div>}
      </div>

      {error && <div style={{ fontSize: 12.5, color: "var(--rust)" }}>{error}</div>}

      <div className="cc-card p-3 flex items-end gap-2">
        <textarea
          className="cc-input" rows={1} value={entrada} onChange={(e) => setEntrada(e.target.value)} style={{ resize: "none", flex: 1 }}
          onKeyDown={(e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); preguntar(); } }}
          placeholder={grabando ? "Escuchando..." : "Escribí tu pregunta..."}
        />
        <button className="cc-btn cc-btn-ghost" onClick={dictar} title={grabando ? "Detener" : "Hablar"} style={{ padding: "9px 12px", borderColor: grabando ? "var(--rust)" : undefined }}>
          {grabando ? <MicOff size={18} color="var(--rust)" /> : <Mic size={18} />}
        </button>
        <button className="cc-btn cc-btn-primary" onClick={() => preguntar()} disabled={cargando || !entrada.trim()} title="Enviar" style={{ padding: "9px 12px" }}><Send size={18} /></button>
      </div>
      <div style={{ fontSize: 11.5, color: "#8A8570" }}>Para responder se envían tus datos de la app al mismo servicio de IA que lee las facturas. Las respuestas pueden tener errores: verificá los números importantes.</div>
      <div ref={finRef} />
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Revisión de datos: avisos de cosas que suelen ser errores de carga  */
/* ------------------------------------------------------------------ */
// Cantidad de letras que hay que cambiar para pasar de un texto a otro ("cletodim" -> "clethodim" = 1)
function distanciaTexto(a, b) {
  const m = a.length, n = b.length;
  let anterior = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const actual = [i];
    for (let j = 1; j <= n; j++) {
      actual[j] = Math.min(anterior[j] + 1, actual[j - 1] + 1, anterior[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    }
    anterior = actual;
  }
  return anterior[n];
}

function detectarProblemasDatos({ insumosCompras, gastosTodos, ordenesTodas, remitosTodos, ventasTodas, lotes, cultivos, campanias, stockInsumos }) {
  const problemas = [];
  const hoy = new Date();
  const nombreCampania = (id) => { const x = campanias.find((k) => k.id === id); return x ? (x.nombre || x.anio) : "—"; };
  const nombreCultivo = (id) => cultivos.find((k) => k.id === id)?.nombre || "cultivo eliminado";

  // 1) Insumos con nombres casi iguales (suelen ser el mismo producto escrito distinto)
  const usos = {};
  const sumarUso = (nombre, tipo) => {
    const k = normInsumo(nombre);
    if (!k) return;
    if (!usos[k]) usos[k] = { nombres: {}, compras: 0, usos: 0 };
    usos[k].nombres[nombre] = (usos[k].nombres[nombre] || 0) + 1;
    usos[k][tipo]++;
  };
  insumosCompras.forEach((x) => sumarUso(x.nombre, "compras"));
  gastosTodos.forEach((g) => g.insumoNombre && sumarUso(g.insumoNombre, "usos"));
  ordenesTodas.forEach((o) => (o.items || []).forEach((it) => it.insumoNombre && sumarUso(it.insumoNombre, "usos")));
  const claves = Object.keys(usos);
  const soloDigitos = (s) => s.replace(/\D/g, "");
  for (let i = 0; i < claves.length; i++) {
    for (let j = i + 1; j < claves.length; j++) {
      const a = claves[i], b = claves[j];
      const largo = Math.max(a.length, b.length);
      if (largo < 5 || Math.abs(a.length - b.length) > 2) continue;
      if (soloDigitos(a) !== soloDigitos(b)) continue; // si cambian los números (NK800 / NK842) son productos distintos
      const d = distanciaTexto(a, b);
      if (d > 2 || d / largo > 0.25) continue;
      const masUsado = (k) => Object.entries(usos[k].nombres).sort((x, y) => y[1] - x[1])[0][0];
      const nA = masUsado(a), nB = masUsado(b);
      problemas.push({
        id: `np:${[a, b].sort().join("|")}`, tipo: "nombres_parecidos",
        titulo: `¿"${nA}" y "${nB}" son el mismo insumo?`,
        detalle: `"${nA}": ${usos[a].compras} compra(s) y ${usos[a].usos} uso(s)  ·  "${nB}": ${usos[b].compras} compra(s) y ${usos[b].usos} uso(s). Con nombres distintos el stock se parte en dos filas.`,
        accion: { tipo: "unificar", claves: [a, b], nombres: [nA, nB] },
      });
    }
  }

  // 2) Remitos con el mismo número en la misma campaña
  const gruposRemito = {};
  remitosTodos.forEach((r) => {
    const n = normInsumo(r.remito);
    if (!n) return;
    const k = `${r.campaniaId}|${n}`;
    if (!gruposRemito[k]) gruposRemito[k] = [];
    gruposRemito[k].push(r);
  });
  Object.entries(gruposRemito).forEach(([k, lista]) => {
    if (lista.length < 2) return;
    problemas.push({
      id: `rr:${k}`, tipo: "remito_repetido",
      titulo: `El remito N° ${lista[0].remito} está cargado ${lista.length} veces`,
      detalle: `${nombreCampania(lista[0].campaniaId)}  ·  ${lista.map((r) => `${r.fecha || "sin fecha"} (${r.kgSL ? `${fmt(r.kgSL, 0)} kg` : "a confirmar"})`).join("  ·  ")}`,
      ir: { vista: "campania", campaniaId: lista[0].campaniaId },
    });
  });

  // 3) Lotes en uso sin hectáreas y cultivos sin lotes
  const lotesEnUso = new Set(cultivos.flatMap((x) => x.loteIds || []));
  lotes.filter((l) => lotesEnUso.has(l.id) && !(Number(l.hectareas) > 0)).forEach((l) => {
    problemas.push({
      id: `ls:${l.id}`, tipo: "lote_sin_ha", titulo: `El lote "${l.nombre}" no tiene hectáreas`,
      detalle: "Sin hectáreas no se pueden calcular los costos por hectárea ni repartir ventas, órdenes y kilos.", ir: { vista: "campos" },
    });
  });
  cultivos.filter((x) => !(x.loteIds || []).some((id) => lotes.some((l) => l.id === id))).forEach((x) => {
    problemas.push({
      id: `cs:${x.id}`, tipo: "cultivo_sin_lotes", titulo: `El cultivo "${x.nombre}" (${nombreCampania(x.campaniaId)}) no tiene lotes`,
      detalle: "Sin lotes no se le pueden repartir ventas, órdenes ni remitos.", ir: { vista: "cultivo", campaniaId: x.campaniaId, cultivoId: x.id },
    });
  });

  // 4) Ventas por encima de lo cosechado
  const gruposCosecha = {};
  cultivos.forEach((x) => {
    const k = `${x.campaniaId}|${x.tipo || x.nombre}|${claveSociedadDe(x)}`;
    if (!gruposCosecha[k]) gruposCosecha[k] = { campaniaId: x.campaniaId, tipo: x.tipo || x.nombre, enSociedad: !!x.enSociedad, socios: x.socios || "", cultivos: [] };
    gruposCosecha[k].cultivos.push(x);
  });
  Object.entries(gruposCosecha).forEach(([k, g]) => {
    const remitosCampania = remitosTodos.filter((r) => r.campaniaId === g.campaniaId);
    const cosechadoTn = g.cultivos.reduce((s, x) => s + (x.loteIds || []).reduce((s2, id) => s2 + kgAtribuidoALote(remitosCampania, id, lotes), 0), 0) / 1000;
    const idsCultivos = new Set(g.cultivos.map((x) => x.id));
    const vendidoTn = ventasTodas.filter((v) => idsCultivos.has(v.cultivoId)).reduce((s, v) => s + Number(v.toneladas || 0), 0);
    if (vendidoTn > cosechadoTn + 0.05) {
      const etiqueta = `${g.tipo}${g.enSociedad ? ` (sociedad${g.socios ? `: ${g.socios}` : ""})` : ""}`;
      problemas.push({
        id: `vc:${k}`, tipo: "venta_mayor_cosecha",
        titulo: cosechadoTn > 0 ? `Vendiste más ${etiqueta} de lo que cosechaste` : `Hay ventas de ${etiqueta} pero no hay remitos cargados`,
        detalle: `${nombreCampania(g.campaniaId)}  ·  vendido ${fmt(vendidoTn, 2)} tn  ·  remitos ${fmt(cosechadoTn, 2)} tn. Revisá si faltan remitos o si la venta está mal cargada.`,
        ir: { vista: "campania", campaniaId: g.campaniaId },
      });
    }
  });

  // 5) Fechas raras (año equivocado, por ejemplo 2062 en lugar de 2026)
  const fechaRara = (f, margenDias) => {
    if (!f) return false;
    const anio = Number(String(f).slice(0, 4));
    if (!anio || anio < 2020) return true;
    return (new Date(f) - hoy) / 86400000 > margenDias;
  };
  [
    ["gastos", gastosTodos.filter((g) => fechaRara(g.fecha, 548)), (g) => `${g.origen || "gasto"} (${nombreCultivo(g.cultivoId)})`],
    ["compras de insumos", insumosCompras.filter((x) => fechaRara(x.fecha, 60)), (x) => `${x.nombre} (${x.origen || "sin proveedor"})`],
    ["remitos", remitosTodos.filter((r) => fechaRara(r.fecha, 60)), (r) => `remito ${r.remito || "sin número"}`],
    ["ventas", ventasTodas.filter((v) => fechaRara(v.fecha, 60)), (v) => `${v.origen || "venta"} (${nombreCultivo(v.cultivoId)})`],
  ].forEach(([nombre, lista, describir]) => {
    if (!lista.length) return;
    problemas.push({
      id: `fr:${nombre}`, tipo: "fecha_rara", titulo: `${lista.length} ${nombre} con una fecha rara`,
      detalle: `Ejemplos: ${lista.slice(0, 3).map((x) => `${x.fecha} - ${describir(x)}`).join("  ·  ")}. Revisá que el año esté bien escrito.`,
    });
  });

  // 6) Remitos sin lote (sus kilos no llegan a ningún lote)
  const remitosSinLote = remitosTodos.filter((r) => !(r.loteIds || []).length && !r.loteId && Number(r.kgSL) > 0);
  if (remitosSinLote.length) {
    problemas.push({
      id: "rsl", tipo: "remito_sin_lote", titulo: `${remitosSinLote.length} remito(s) sin lote`,
      detalle: "Sus kilos se suman al total cosechado pero no aparecen en ningún lote ni en el rinde de ningún cultivo.", ir: { vista: "campania", campaniaId: remitosSinLote[0].campaniaId },
    });
  }

  // 7) Insumos comprados con unidades distintas
  stockInsumos.filter((i) => i.unidadesMezcladas).forEach((i) => {
    problemas.push({
      id: `um:${normInsumo(i.nombre)}`, tipo: "unidades_mezcladas", titulo: `"${i.nombre}" tiene compras en unidades distintas`,
      detalle: `Unidades: ${Array.from(i.unidades).join(", ")}. El total del stock mezcla unidades.`, ir: { vista: "insumos" },
    });
  });

  // 8) Gastos que parecen repetidos (mismo día, cultivo, origen, monto y detalle; los de órdenes no cuentan)
  const gruposGasto = {};
  gastosTodos.filter((g) => !g.ordenTrabajoId).forEach((g) => {
    const k = [g.cultivoId, g.fecha, normInsumo(g.origen), Number(g.monto || 0).toFixed(2), normInsumo(g.detalle), g.litrosUsados || ""].join("|");
    if (!gruposGasto[k]) gruposGasto[k] = [];
    gruposGasto[k].push(g);
  });
  Object.entries(gruposGasto).forEach(([k, lista]) => {
    if (lista.length < 2) return;
    const g = lista[0];
    problemas.push({
      id: `gr:${k}`, tipo: "gasto_repetido", titulo: `Gasto repetido: ${g.origen || "sin origen"} (${lista.length} veces)`,
      detalle: `${nombreCultivo(g.cultivoId)}  ·  ${g.fecha}  ·  ${fmtUSD(g.monto, 2)} cada uno. Si es un error, borrá el que sobra desde la pestaña Gastos.`,
      ir: { vista: "cultivo", campaniaId: cultivos.find((x) => x.id === g.cultivoId)?.campaniaId, cultivoId: g.cultivoId },
    });
  });

  return problemas;
}

/* ------------------------------------------------------------------ */
/*  Aviso cuando hay una versión nueva de la app                        */
/* ------------------------------------------------------------------ */
function AvisoVersionNueva() {
  const [hayNueva, setHayNueva] = useState(false);
  useEffect(() => {
    // El archivo principal que está corriendo (Vite le pone un código: /assets/index-AbC123.js)
    const actual = Array.from(document.scripts).map((s) => s.src).map((s) => s.match(/\/assets\/(index-[^/?#]+\.js)/)).find(Boolean);
    if (!actual) return undefined; // en desarrollo no aplica
    const nombreActual = actual[1];
    let activo = true;
    const revisar = async () => {
      try {
        const res = await fetch("/index.html", { cache: "no-store" });
        const html = await res.text();
        const m = html.match(/\/assets\/(index-[^"'/?#]+\.js)/);
        if (activo && m && m[1] !== nombreActual) setHayNueva(true);
      } catch (e) { /* sin conexión: no pasa nada */ }
    };
    const intervalo = setInterval(revisar, 5 * 60 * 1000);
    const alVolver = () => { if (document.visibilityState === "visible") revisar(); };
    document.addEventListener("visibilitychange", alVolver);
    const primera = setTimeout(revisar, 20000);
    return () => { activo = false; clearInterval(intervalo); clearTimeout(primera); document.removeEventListener("visibilitychange", alVolver); };
  }, []);
  if (!hayNueva) return null;
  return (
    <div style={{ position: "fixed", left: 0, right: 0, bottom: 16, display: "flex", justifyContent: "center", zIndex: 1000, padding: "0 12px" }}>
      <div className="flex items-center gap-3 flex-wrap justify-center" style={{ background: "var(--soil)", color: "#fff", borderRadius: 12, padding: "10px 14px", boxShadow: "0 6px 24px rgba(0,0,0,.25)", fontSize: 13.5 }}>
        <Sparkles size={17} color="var(--gold)" />
        <span>Hay una versión nueva de la app.</span>
        <button className="cc-btn" style={{ background: "var(--gold)", color: "#fff", padding: "6px 12px", fontSize: 13 }} onClick={() => window.location.reload()}>Actualizar ahora</button>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Pendientes: todo lo que necesita una acción tuya, en un solo lugar  */
/* ------------------------------------------------------------------ */
function PendientesView({ remitosTodos, stockInsumos, ordenesTodas, campanias, cultivos, onIrARemitos, onIrAInsumos, onIrAOrdenes, problemas = [], onDescartarProblema, onUnificarInsumo, onIrAProblema }) {
  const [unificando, setUnificando] = useState(null);
  const confirmarUnificar = async (p, nombreElegido) => {
    if (!confirm(`Se va a dejar el nombre "${nombreElegido}" en todas las compras, gastos y órdenes de este insumo, y se van a recalcular sus costos. ¿Continuar?`)) return;
    setUnificando(p.id);
    try { await onUnificarInsumo(p.accion.claves, nombreElegido); } finally { setUnificando(null); }
  };
  const nombreCampania = (id) => { const c = campanias.find((x) => x.id === id); return c ? (c.nombre || c.anio) : "—"; };
  const nombreCultivo = (id) => cultivos.find((x) => x.id === id)?.nombre || "Cultivo eliminado";

  const remitosPendientes = remitosTodos.filter((r) => !r.kgSL || !r.humedad);
  const insumosAgotados = stockInsumos.filter((i) => i.disponible < 0);

  const comprasPendientesMapa = {};
  ordenesTodas.forEach((o) => (o.items || []).forEach((it) => {
    if (!it.pendienteDeStock || it.confirmado) return;
    const k = `${it.insumoNombre}||${it.unidad || "Litros"}`;
    if (!comprasPendientesMapa[k]) comprasPendientesMapa[k] = { nombre: it.insumoNombre, unidad: it.unidad || "Litros", cantidad: 0 };
    comprasPendientesMapa[k].cantidad += Number(it.litrosCalculados || 0);
  }));
  const comprasPendientes = Object.values(comprasPendientesMapa);

  const ordenesParciales = ordenesTodas.filter((o) => estadoOrden(o.items || []) === "Parcial");
  const laboresSinConfirmar = ordenesTodas.filter((o) => o.valorLaborPorHa && !o.laborConfirmada);

  const nada = !remitosPendientes.length && !insumosAgotados.length && !comprasPendientes.length && !ordenesParciales.length && !laboresSinConfirmar.length && !problemas.length;

  if (nada) {
    return <EmptyState icon={CheckCircle2} title="No tenés nada pendiente" text="Remitos confirmados, stock en orden y órdenes al día. Cuando aparezca algo que necesite tu atención, lo vas a ver acá." />;
  }

  return (
    <div className="space-y-6">
      <div>
        <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Pendientes</div>
        <div style={{ fontSize: 12.5, color: "#8A8570" }}>Todo lo que te conviene revisar, junto en un solo lugar.</div>
      </div>

      {remitosPendientes.length > 0 && (
        <div className="cc-card p-4">
          <div className="flex items-center justify-between mb-2">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, display: "flex", alignItems: "center", gap: 6 }}><Truck size={17} color="var(--rust)" /> Remitos sin confirmar ({remitosPendientes.length})</div>
          </div>
          <div style={{ fontSize: 12.5, color: "#8A8570", marginBottom: 8 }}>Les falta Kg brutos, Kg SL o Humedad.</div>
          <div className="space-y-1">
            {remitosPendientes.slice(0, 6).map((r) => (
              <div key={r.id} className="flex items-center justify-between cursor-pointer" style={{ fontSize: 13, borderTop: "1px solid var(--line)", paddingTop: 5 }} onClick={() => onIrARemitos(r.campaniaId)}>
                <span>{r.fecha} · Remito {r.remito} · {r.tipoCultivo || "-"} ({nombreCampania(r.campaniaId)})</span>
                <ChevronRight size={15} color="#8A8570" />
              </div>
            ))}
            {remitosPendientes.length > 6 && <div style={{ fontSize: 12, color: "#8A8570", marginTop: 4 }}>+ {remitosPendientes.length - 6} más...</div>}
          </div>
        </div>
      )}

      {insumosAgotados.length > 0 && (
        <div className="cc-card p-4 cursor-pointer" onClick={onIrAInsumos}>
          <div className="flex items-center justify-between">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, display: "flex", alignItems: "center", gap: 6 }}><Boxes size={17} color="var(--rust)" /> Insumos con stock negativo ({insumosAgotados.length})</div>
            <ChevronRight size={16} color="#8A8570" />
          </div>
          <div style={{ fontSize: 12.5, color: "#8A8570", marginTop: 4 }}>{insumosAgotados.map((i) => i.nombre).join(", ")}</div>
        </div>
      )}

      {comprasPendientes.length > 0 && (
        <div className="cc-card p-4 cursor-pointer" onClick={onIrAInsumos}>
          <div className="flex items-center justify-between">
            <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, display: "flex", alignItems: "center", gap: 6 }}><Package size={17} color="var(--gold)" /> Insumos pendientes de comprar ({comprasPendientes.length})</div>
            <ChevronRight size={16} color="#8A8570" />
          </div>
          <div style={{ fontSize: 12.5, color: "#8A8570", marginTop: 4 }}>{comprasPendientes.map((p) => `${p.nombre} (${fmt(p.cantidad, 1)} ${abrevUnidad(p.unidad)})`).join(", ")}</div>
        </div>
      )}

      {ordenesParciales.length > 0 && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 8, display: "flex", alignItems: "center", gap: 6 }}><ClipboardList size={17} color="var(--frost)" /> Órdenes con insumos sin confirmar ({ordenesParciales.length})</div>
          <div className="space-y-1">
            {ordenesParciales.map((o) => (
              <div key={o.id} className="flex items-center justify-between cursor-pointer" style={{ fontSize: 13, borderTop: "1px solid var(--line)", paddingTop: 5 }} onClick={onIrAOrdenes}>
                <span>N° {o.numero} · {nombresCultivosDeOrden(o, cultivos) || "Cultivo eliminado"} · {o.detalle || "sin detalle"}</span>
                <ChevronRight size={15} color="#8A8570" />
              </div>
            ))}
          </div>
        </div>
      )}

      {laboresSinConfirmar.length > 0 && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 8, display: "flex", alignItems: "center", gap: 6 }}><CheckCircle2 size={17} color="var(--gold)" /> Labores sin confirmar ({laboresSinConfirmar.length})</div>
          <div className="space-y-1">
            {laboresSinConfirmar.map((o) => (
              <div key={o.id} className="flex items-center justify-between cursor-pointer" style={{ fontSize: 13, borderTop: "1px solid var(--line)", paddingTop: 5 }} onClick={onIrAOrdenes}>
                <span>N° {o.numero} · {nombresCultivosDeOrden(o, cultivos) || "Cultivo eliminado"} · {o.detalle || "sin detalle"}</span>
                <ChevronRight size={15} color="#8A8570" />
              </div>
            ))}
          </div>
        </div>
      )}

      {problemas.length > 0 && (
        <div className="cc-card p-4">
          <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 2, display: "flex", alignItems: "center", gap: 6 }}><AlertCircle size={17} color="var(--gold)" /> Posibles errores en los datos ({problemas.length})</div>
          <div style={{ fontSize: 12.5, color: "#8A8570", marginBottom: 8 }}>La app revisa lo que cargaste y te avisa de cosas que suelen ser errores. Si algo está bien así, tocá "Ignorar".</div>
          <div className="space-y-3">
            {problemas.map((p) => (
              <div key={p.id} style={{ borderTop: "1px solid var(--line)", paddingTop: 8 }}>
                <div style={{ fontSize: 13.5, fontWeight: 600 }}>{p.titulo}</div>
                <div style={{ fontSize: 12, color: "#5A5647", marginTop: 2 }}>{p.detalle}</div>
                <div className="flex flex-wrap gap-2 mt-2">
                  {p.accion?.tipo === "unificar" && p.accion.nombres.map((n) => (
                    <button key={n} className="cc-btn cc-btn-primary" style={{ padding: "5px 10px", fontSize: 12 }} disabled={unificando === p.id} onClick={() => confirmarUnificar(p, n)}>
                      {unificando === p.id ? <Loader2 size={14} className="animate-spin" /> : <CheckCircle2 size={14} />} Es el mismo: dejar "{n}"
                    </button>
                  ))}
                  {p.ir && <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => onIrAProblema(p.ir)}>Ver</button>}
                  <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => onDescartarProblema(p.id)}>{p.accion?.tipo === "unificar" ? "Son distintos" : "Ignorar"}</button>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

function HistorialView({ campos, lotes, cultivos, campanias, remitosTodos, gastosTodos = [], ventasTodas = [], notas = [], onVerCuaderno, onOpenCultivo }) {
  const [busqueda, setBusqueda] = useState("");

  // Rendimiento y superficie de cada cultivo (los remitos se cargan por lote, así que el
  // rendimiento de cada cultivo se arma sumando lo que le toca a cada uno de sus lotes)
  const datosCultivo = {};
  cultivos.forEach((c) => {
    const campania = campanias.find((cp) => cp.id === c.campaniaId);
    const superficie = lotes.filter((l) => (c.loteIds || []).includes(l.id)).reduce((s, l) => s + Number(l.hectareas || 0), 0);
    const remitosDeLaCampania = remitosTodos.filter((r) => r.campaniaId === c.campaniaId);
    const totalTon = (c.loteIds || []).reduce((s, loteId) => s + kgAtribuidoALote(remitosDeLaCampania, loteId, lotes), 0) / 1000;
    const totalGastosCultivo = gastosTodos.filter((g) => g.cultivoId === c.id).reduce((s, g) => s + Number(g.monto || 0), 0);
    const totalIngresosCultivo = ventasTodas.filter((v) => v.cultivoId === c.id).reduce((s, v) => s + Number(v.toneladas || 0) * Number(v.dolaresPorTonelada || 0), 0);
    datosCultivo[c.id] = {
      anio: campania?.anio || 0, campaniaId: c.campaniaId, campaniaNombre: campania ? (campania.nombre || campania.anio) : "—",
      nombre: c.nombre, categoria: c.categoria,
      rendimiento: superficie && totalTon ? totalTon / superficie : null,
      superficieCultivo: superficie, margenCultivo: totalIngresosCultivo - totalGastosCultivo,
    };
  });

  // El margen de cada lote se calcula proporcional a su superficie dentro del cultivo (no se
  // llevan gastos/ventas lote por lote, así que se reparte el resultado del cultivo por área)
  const historialDeLote = (loteId) => {
    const loteHectareas = Number(lotes.find((l) => l.id === loteId)?.hectareas || 0);
    return cultivos.filter((c) => (c.loteIds || []).includes(loteId))
      .map((c) => {
        const remitosDeLaCampania = remitosTodos.filter((r) => r.campaniaId === c.campaniaId);
        const kgLote = kgAtribuidoALote(remitosDeLaCampania, loteId, lotes);
        const d = datosCultivo[c.id];
        const proporcion = d.superficieCultivo > 0 ? loteHectareas / d.superficieCultivo : 0;
        const margenLote = d.superficieCultivo > 0 ? d.margenCultivo * proporcion : null;
        const margenPorHa = margenLote !== null && loteHectareas ? margenLote / loteHectareas : null;
        return { cultivoId: c.id, ...d, kgLote, margenLote, margenPorHa };
      })
      .sort((a, b) => b.anio - a.anio);
  };

  const q = busqueda.trim().toLowerCase();
  const lotesFiltrados = q ? lotes.filter((l) => l.nombre.toLowerCase().includes(q)) : lotes;

  const gruposCampo = [...campos.map((c) => ({ id: c.id, nombre: c.nombre })), { id: "__sin_campo__", nombre: "Sin campo asignado" }];

  if (!lotes.length) {
    return <EmptyState icon={History} title="Todavía no hay lotes cargados" text="Cuando cargues lotes y los uses en distintos cultivos, acá vas a ver qué se sembró en cada uno, año a año." />;
  }

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Historial</div>
          <div style={{ fontSize: 12.5, color: "#8A8570" }}>Qué cultivo tuvo cada lote, año a año, y el rendimiento que dio.</div>
        </div>
        <div style={{ maxWidth: 260 }}>
          <input className="cc-input" value={busqueda} onChange={(e) => setBusqueda(e.target.value)} placeholder="Buscar lote..." />
        </div>
      </div>

      <div className="space-y-6">
        {gruposCampo.map((campo) => {
          const lotesDeEsteCampo = lotesFiltrados.filter((l) => (campo.id === "__sin_campo__" ? !l.campoId : l.campoId === campo.id));
          if (!lotesDeEsteCampo.length) return null;
          return (
            <div key={campo.id}>
              <div className="cc-h" style={{ fontSize: 16, fontWeight: 600, marginBottom: 10, color: campo.id === "__sin_campo__" ? "#8A8570" : "var(--ink)" }}>{campo.nombre}</div>
              <div className="grid gap-4" style={{ gridTemplateColumns: "repeat(auto-fit, minmax(280px,1fr))" }}>
                {lotesDeEsteCampo.map((lote) => {
                  const historial = historialDeLote(lote.id);
                  const totalKgLote = historial.reduce((s, h) => s + (h.kgLote || 0), 0);
                  return (
                    <div key={lote.id} className="cc-card p-4">
                      <div className="flex items-center justify-between mb-2">
                        <div className="cc-h" style={{ fontSize: 15, fontWeight: 600 }}>{lote.nombre}</div>
                        <div className="flex items-center gap-2">
                          {onVerCuaderno && (() => {
                            const cantNotas = notas.filter((n) => n.loteId === lote.id).length;
                            return <button onClick={() => onVerCuaderno(lote.id)} title="Ver el cuaderno de campo de este lote" style={{ fontSize: 11.5, color: cantNotas ? "#5C7A4E" : "#8A8570", display: "flex", alignItems: "center", gap: 3 }}><BookOpen size={13} /> Cuaderno{cantNotas ? ` (${cantNotas})` : ""}</button>;
                          })()}
                          <span style={{ fontSize: 12, color: "#8A8570" }}>{lote.hectareas ? `${fmt(lote.hectareas, 1)} ha` : ""}</span>
                        </div>
                      </div>
                      {historial.length === 0 ? (
                        <div style={{ fontSize: 12.5, color: "#8A8570" }}>Sin historial todavía — no se usó en ningún cultivo.</div>
                      ) : (
                        <>
                          {totalKgLote > 0 && <div style={{ fontSize: 12, color: "#8A8570", marginBottom: 6 }}>Total histórico: <b className="cc-mono" style={{ color: "var(--ink)" }}>{fmt(totalKgLote, 0)} kg</b> ({fmt(totalKgLote / 1000, 2)} tn)</div>}
                          <div className="space-y-2">
                            {historial.map((h) => (
                              <div key={h.cultivoId} className="flex items-center justify-between cursor-pointer" style={{ fontSize: 13, borderTop: "1px solid var(--line)", paddingTop: 6 }} onClick={() => onOpenCultivo(h.cultivoId, h.campaniaId)}>
                                <div>
                                  <span className="cc-chip" style={{ background: CAT_COLOR[h.categoria] + "22", color: CAT_COLOR[h.categoria], marginRight: 6 }}>{h.categoria === "verano" ? "V" : "I"}</span>
                                  <b>{h.nombre}</b> <span style={{ color: "#8A8570" }}>· {h.campaniaNombre}</span>
                                </div>
                                <div style={{ textAlign: "right" }}>
                                  <div className="cc-mono" style={{ color: h.rendimiento !== null ? "var(--ink)" : "#C9C3AC" }}>{h.rendimiento !== null ? `${fmt(h.rendimiento, 2)} tn/ha` : "sin rinde"}</div>
                                  {h.kgLote > 0 && <div className="cc-mono" style={{ fontSize: 11, color: "#8A8570" }}>{fmt(h.kgLote, 0)} kg</div>}
                                  {h.margenLote !== null && <div className="cc-mono" style={{ fontSize: 11.5, fontWeight: 700, color: h.margenLote >= 0 ? "var(--soil-light)" : "var(--rust)" }}>{fmtUSD(h.margenLote)}{h.margenPorHa !== null ? ` (${fmtUSD(h.margenPorHa)}/ha)` : ""}</div>}
                                </div>
                              </div>
                            ))}
                          </div>
                        </>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })}
        {lotesFiltrados.length === 0 && <div style={{ color: "#8A8570", fontSize: 13 }}>No hay lotes que coincidan con la búsqueda.</div>}
      </div>
    </div>
  );
}


/* ------------------------------------------------------------------ */
/*  Papelera                                                            */
/* ------------------------------------------------------------------ */
function PapeleraView({ grupos, puedeEditar = true }) {
  const hayAlgo = grupos.some((g) => g.items.length > 0);
  if (!hayAlgo) {
    return <EmptyState icon={Trash} title="La papelera está vacía" text="Todo lo que borres desde cualquier parte de la app va a aparecer acá antes de eliminarse para siempre." />;
  }
  return (
    <div className="space-y-6">
      <div>
        <div className="cc-h" style={{ fontSize: 20, fontWeight: 600 }}>Papelera</div>
        <div style={{ fontSize: 12.5, color: "#8A8570" }}>Lo que borres queda acá. Podés restaurarlo o eliminarlo para siempre.</div>
      </div>
      {grupos.filter((g) => g.items.length > 0).map((g) => (
        <div key={g.titulo}>
          <div className="cc-h" style={{ fontSize: 15, fontWeight: 600, marginBottom: 8 }}>{g.titulo} ({g.items.length})</div>
          <div className="cc-card overflow-hidden">
            <table className="w-full" style={{ fontSize: 13 }}>
              <thead><tr style={{ background: "#EEEADA", textAlign: "left" }}><th className="px-3 py-2">Detalle</th><th className="px-3 py-2">Eliminado por</th><th className="px-3 py-2">Cuándo</th><th className="px-3 py-2"></th></tr></thead>
              <tbody>
                {g.items.map((it) => (
                  <tr key={it.id} style={{ borderTop: "1px solid var(--line)" }}>
                    <td className="px-3 py-2">{g.campo(it)}</td>
                    <td className="px-3 py-2" style={{ color: "#8A8570", fontSize: 12 }}>{it.eliminadoPor || "-"}</td>
                    <td className="px-3 py-2 cc-mono" style={{ fontSize: 12 }}>{it.eliminadoEn ? new Date(it.eliminadoEn).toLocaleString("es-UY") : "-"}</td>
                    <td className="px-3 py-2 text-right">
                      {puedeEditar ? (
                        <div className="flex gap-2 justify-end">
                          <button className="cc-btn cc-btn-ghost" style={{ padding: "5px 10px", fontSize: 12 }} onClick={() => g.api.restaurar(it.id)}><RotateCcw size={15} /> Restaurar</button>
                          <button className="cc-btn" style={{ padding: "5px 10px", fontSize: 12, background: "var(--rust)", color: "#fff" }}
                            onClick={() => { if (confirm("Esto lo borra para siempre, sin poder recuperarlo. ¿Continuar?")) g.api.eliminarDefinitivo(it.id); }}>
                            <Trash2 size={15} /> Eliminar para siempre
                          </button>
                        </div>
                      ) : null}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      ))}
    </div>
  );
}
