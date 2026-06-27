"use client";

import { useState, useEffect, useMemo, useRef, useCallback } from "react";
import { createPortal } from "react-dom";
import * as XLSX from "xlsx";
import {
  LogIn, LogOut, Plus, Search, Upload, Download, Users as UsersIcon,
  Truck, FileText, Bell, Clock, MapPin, X, MessageSquare, Trash2,
  ShieldCheck, RotateCcw, ChevronRight, AlertTriangle, CheckCircle2,
  CircleDot, XCircle, Building2, UserPlus, Sun, Moon
} from "lucide-react";

/* Portal helper — escapa cualquier stacking context de backdrop-filter */
function Portal({ children }) {
  const [mounted, setMounted] = useState(false);
  useEffect(() => { setMounted(true); }, []);
  if (!mounted) return null;
  return createPortal(children, document.body);
}

/* ModalOverlay: siempre se monta en document.body para escapar backdrop-filter */
function ModalOverlay({ onMouseDown, children }) {
  return (
    <Portal>
      <div className="modal-overlay" onMouseDown={onMouseDown}>
        {children}
      </div>
    </Portal>
  );
}

/* ============================================================
   CONFIG / CONSTANTES
   ============================================================ */

const KEYS = {
  USERS:     "sgs_users_v1",
  PROVIDERS: "sgs_providers_v1",
  SINIESTROS:"sgs_siniestros_v1",
  AUTOSUST:  "sgs_autosustituto_v1",
  PAGO:      "sgs_pago_v1",
  ARRASTRE:  "sgs_arrastre_v1",
  ASISTENCIA:"sgs_asistencia_v1",
};

/* ── Roles: jerarquía y etiquetas ─────────────────────────── */
const ROLES_CONFIG = {
  admin:          { label:"Administrador",              group:"Sistema",               level:0 },
  gerente:        { label:"Gerente",                    group:"Dirección",             level:1 },
  supervisor:     { label:"Supervisor General",         group:"Supervisión General",   level:2 },
  sup_siniestro:  { label:"Supervisor Siniestros",      group:"Supervisión Siniestros",level:3 },
  sup_asistencia: { label:"Supervisor Asistencia Vial", group:"Supervisión Asistencia",level:3 },
  ejec_grua:      { label:"Ejecutivo Grúa Siniestro",   group:"Ejecutivos Siniestros", level:4 },
  ejec_autosust:  { label:"Ejecutivo Auto Sustituto",   group:"Ejecutivos Siniestros", level:4 },
  ejec_pago:      { label:"Ejecutivo Pago Directo",     group:"Ejecutivos Siniestros", level:4 },
  ejec_arrastre:  { label:"Ejecutivo Segundos Arrastres","group":"Ejecutivos Siniestros",level:4 },
  ejec_asistencia:{ label:"Ejecutivo Asistencia Vial",  group:"Ejecutivos Asistencia", level:4 },
  usuario:        { label:"Usuario Estándar",           group:"Sistema",               level:5 },
};

/* Secciones a las que cada rol puede acceder */
const ROLE_ACCESS = {
  admin:          ["dashboard","siniestros","autosust","pago","arrastre","asistencia","proveedores","usuarios"],
  gerente:        ["dashboard","siniestros","autosust","pago","arrastre","asistencia","proveedores"],
  supervisor:     ["dashboard","siniestros","autosust","pago","arrastre","asistencia"],
  sup_siniestro:  ["dashboard","siniestros","autosust","pago","arrastre"],
  sup_asistencia: ["dashboard","asistencia"],
  ejec_grua:      ["siniestros"],
  ejec_autosust:  ["autosust"],
  ejec_pago:      ["pago"],
  ejec_arrastre:  ["arrastre"],
  ejec_asistencia:["asistencia"],
  usuario:        ["dashboard","siniestros","autosust"],
};
function canAccess(role, section) {
  return (ROLE_ACCESS[role] || ROLE_ACCESS.usuario).includes(section);
}
function isManager(role) { return ["admin","gerente","supervisor","sup_siniestro","sup_asistencia"].includes(role); }

/* ── Catálogo de incidencias de proveedor ─────────────────── */
const INCIDENCIAS_CAT = [
  "No atendió en tiempo",
  "Retraso mayor a 60 minutos",
  "Vehículo inadecuado o en mal estado",
  "Operador sin equipo de seguridad",
  "Cobro excesivo / no autorizado",
  "No llegó al destino indicado",
  "Trato inadecuado al cliente",
  "Cancelación sin aviso previo",
  "Datos incorrectos en el reporte",
  "Incumplimiento de protocolo",
  "Operador sin identificación",
  "Vehículo sucio o en mal estado",
  "No portó chaleco de seguridad",
  "Tiempo de espera excesivo",
  "Otro (especificar en comentarios)",
];

const ESTADOS_MX = [
  "Aguascalientes","Baja California","Baja California Sur","Campeche","Chiapas",
  "Chihuahua","Ciudad de México","Coahuila","Colima","Durango","Guanajuato",
  "Guerrero","Hidalgo","Jalisco","Estado de México","Michoacán","Morelos",
  "Nayarit","Nuevo León","Oaxaca","Puebla","Querétaro","Quintana Roo",
  "San Luis Potosí","Sinaloa","Sonora","Tabasco","Tamaulipas","Tlaxcala",
  "Veracruz","Yucatán","Zacatecas"
];

/* Estatus de siniestros — 4 fases del ciclo de servicio */
const ESTATUS_SINIESTRO = ["abierto", "asignado", "proceso", "terminado"];
/* Estatus generales (auto sustituto y otros reportes) */
const ESTATUS_SIN = ["abierto", "asignado", "proceso", "terminado", "cancelado"];
const ESTATUS_LABEL = {
  abierto:   "Abierto",
  asignado:  "Asignado",
  proceso:   "En proceso",
  terminado: "Terminado",
  cancelado: "Cancelado",
};
const ESTATUS_DESC = {
  abierto:   "Creación de servicio",
  asignado:  "Información enviada al proveedor",
  proceso:   "Arribo confirmado — antes del cierre",
  terminado: "Proveedor dio datos de cierre — concluido en sistema",
  cancelado: "Servicio cancelado",
};
const ESTATUS_ICON = {
  abierto:   CircleDot,
  asignado:  ShieldCheck,
  proceso:   Clock,
  terminado: CheckCircle2,
  cancelado: XCircle,
};

function uid(p) {
  return p + "_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}
function nowISO() { return new Date().toISOString(); }
function fmtDT(iso) {
  if (!iso) return "—";
  const d = new Date(iso);
  if (isNaN(d.getTime())) return String(iso);
  return d.toLocaleDateString("es-MX", { day: "2-digit", month: "short", year: "numeric" }) +
    " · " + d.toLocaleTimeString("es-MX", { hour: "2-digit", minute: "2-digit" });
}
function toLocalInputValue(iso) {
  if (!iso) return "";
  const d = new Date(iso);
  if (isNaN(d.getTime())) return "";
  const pad = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
function fmtDias(minutos) {
  const n = Number(minutos);
  if (!n || isNaN(n)) return "—";
  const dias = n / 1440;
  if (dias >= 1) return `${dias.toFixed(2)} días`;
  const horas = n / 60;
  if (horas >= 1) return `${horas.toFixed(1)} h`;
  return `${Math.round(n)} min`;
}

function fmtElapsed(isoCreacion, nowMs) {
  if (!isoCreacion) return "—";
  const diff = (nowMs || Date.now()) - new Date(isoCreacion).getTime();
  if (diff < 0) return "—";
  const totalMin = Math.floor(diff / 60000);
  const dias  = Math.floor(totalMin / 1440);
  const horas = Math.floor((totalMin % 1440) / 60);
  const mins  = totalMin % 60;
  if (dias > 0)  return `${dias}d ${horas}h ${mins}m`;
  if (horas > 0) return `${horas}h ${mins}m`;
  return `${mins}m`;
}

/* Hook: tick cada minuto para actualizar tiempos en tiempo real */
function useTick(ms = 60000) {
  const [now, setNow] = useState(() => Date.now());
  useEffect(() => {
    const id = setInterval(() => setNow(Date.now()), ms);
    return () => clearInterval(id);
  }, [ms]);
  return now;
}

function fmtMoney(n) {
  const v = Number(n);
  if (isNaN(v)) return "—";
  return v.toLocaleString("es-MX", { style: "currency", currency: "MXN" });
}
function normKey(s) {
  return String(s || "").trim().toLowerCase();
}
/* Normaliza columnas de Excel: acentos, espacios, paréntesis → clave limpia */
function flatKey(s) {
  return String(s || "")
    .trim()
    .toLowerCase()
    .normalize("NFD").replace(/[̀-ͯ]/g, "")
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_|_$/g, "");
}

const SEED_USERS = [
  { id: uid("usr"), username: "admin",      password: "admin123",    role: "admin",         nombre: "Administrador" },
  { id: uid("usr"), username: "gerente1",   password: "gerente123",  role: "gerente",        nombre: "Gerente General" },
  { id: uid("usr"), username: "super1",     password: "super123",    role: "supervisor",     nombre: "Supervisor General" },
  { id: uid("usr"), username: "supsin1",    password: "supsin123",   role: "sup_siniestro",  nombre: "Supervisor Siniestros" },
  { id: uid("usr"), username: "supasis1",   password: "supasis123",  role: "sup_asistencia", nombre: "Supervisor Asistencia" },
  { id: uid("usr"), username: "usuario1",   password: "usuario123",  role: "ejec_grua",      nombre: "Ejecutivo Grúa" },
];

/* ============================================================
   STORAGE HELPERS
   ============================================================ */

async function loadList(key, seed) {
  try {
    const res = await fetch(`/api/data?key=${encodeURIComponent(key)}`, { cache: "no-store" });
    const data = await res.json();
    if (data && Array.isArray(data)) return data;
    if (seed) { await saveList(key, seed); return seed; }
    return [];
  } catch (e) {
    if (seed) {
      try { await saveList(key, seed); } catch (e2) {}
      return seed;
    }
    return [];
  }
}
async function saveList(key, list) {
  try {
    await fetch(`/api/data?key=${encodeURIComponent(key)}`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(list),
    });
    return true;
  } catch (e) {
    return false;
  }
}

/* ============================================================
   ALERTAS DE TIEMPO
   ============================================================ */

function siniestroAlert(rep) {
  if (rep.estatus === "terminado") return { label: "Terminado", level: "done" };
  if (rep.estatus === "cancelado") return { label: "Cancelado", level: "off" };
  if (rep.estatus === "proceso")   return { label: "En proceso", level: "warn" };
  if (!rep.etaArribo) return { label: "Sin ETA", level: "off" };
  const diffMin = (new Date(rep.etaArribo).getTime() - Date.now()) / 60000;
  if (diffMin < 0) return { label: `Vencido (${Math.abs(Math.round(diffMin))} min)`, level: "danger" };
  if (diffMin <= 45) return { label: `Por vencer (${Math.round(diffMin)} min)`, level: "warn" };
  return { label: "En tiempo", level: "ok" };
}
function autoSustAlert(rep) {
  if (rep.estatus === "terminado") return { label: "Terminado", level: "done" };
  if (rep.estatus === "cancelado") return { label: "Cancelado", level: "off" };
  const limite = new Date(rep.fechaCreacion).getTime() + 24 * 3600 * 1000;
  const diffMin = (limite - Date.now()) / 60000;
  if (diffMin < 0) return { label: `Vencido (${Math.abs(Math.round(diffMin / 60))} h)`, level: "danger" };
  if (diffMin <= 120) return { label: `Por vencer (${Math.round(diffMin)} min)`, level: "warn" };
  return { label: "En tiempo", level: "ok" };
}

const LEVEL_STYLE = {
  ok: { bg: "var(--ok-bg)", fg: "var(--ok-fg)" },
  warn: { bg: "var(--warn-bg)", fg: "var(--warn-fg)" },
  danger: { bg: "var(--danger-bg)", fg: "var(--danger-fg)" },
  done: { bg: "var(--done-bg)", fg: "var(--done-fg)" },
  off: { bg: "var(--off-bg)", fg: "var(--off-fg)" },
};

function AlertBadge({ alert }) {
  const s = LEVEL_STYLE[alert.level];
  return (
    <span className="badge-pill" style={{ background: s.bg, color: s.fg }}>
      {alert.level === "danger" && <AlertTriangle size={12} />}
      {alert.level === "warn" && <Clock size={12} />}
      {alert.level === "ok" && <CheckCircle2 size={12} />}
      {alert.label}
    </span>
  );
}
function EstatusBadge({ estatus }) {
  const Icon = ESTATUS_ICON[estatus] || CircleDot;
  return (
    <span className={`badge-pill estatus-${estatus}`}>
      <Icon size={12} /> {ESTATUS_LABEL[estatus] || estatus}
    </span>
  );
}

/* ============================================================
   STYLE SHEET (token system)
   ============================================================ */

function GlobalStyles() {
  return (
    <style>{`
      @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=JetBrains+Mono:wght@500;600&display=swap');
      *, *::before, *::after { box-sizing: border-box; }

      /* ── Light tokens ─────────────────────────────── */
      .sgs-root {
        --canvas:       #dde1e9;
        --canvas-grad:  radial-gradient(ellipse at 30% 20%, #d4d9e8 0%, #dde1e9 60%);
        --glass-sidebar:rgba(235,238,245,0.72);
        --glass-frame:  rgba(255,255,255,0.82);
        --glass-card:   rgba(255,255,255,0.78);
        --glass-modal:  rgba(255,255,255,0.90);
        --glass-pill:   rgba(255,255,255,0.96);
        --glass-border: rgba(255,255,255,0.80);
        --glass-border2:rgba(200,205,218,0.60);
        --glass-hi:     rgba(255,255,255,0.95);
        --blur:         blur(22px) saturate(180%);
        --shadow-sidebar:0 8px 40px rgba(0,0,0,0.10), inset 0 1px 0 rgba(255,255,255,0.9);
        --shadow-frame:  0 4px 24px rgba(0,0,0,0.07), 0 1px 2px rgba(0,0,0,0.04);
        --shadow-pill:
          0 2px 8px rgba(0,0,0,0.10),
          0 0.5px 0 rgba(0,0,0,0.06),
          inset 0 1.5px 0 rgba(255,255,255,1),
          inset 0 -1px 0 rgba(0,0,0,0.04);
        --pill-active-bg: rgba(255,255,255,0.82);
        --pill-hover-bg:  rgba(255,255,255,0.50);
        --pill-base-bg:   rgba(255,255,255,0.20);
        --pill-base-border: rgba(255,255,255,0.55);
        --pill-hover-border:rgba(255,255,255,0.80);
        --shadow-card:   0 2px 12px rgba(0,0,0,0.06);
        --ink:          #111827;
        --ink-mid:      #374151;
        --ink-soft:     #6b7280;
        --ink-faint:    #9ca3af;
        --accent:       #1c1c1e;
        --accent-fg:    #ffffff;
        --accent-soft:  rgba(28,28,30,0.07);
        --line:         rgba(0,0,0,0.08);
        --line-soft:    rgba(0,0,0,0.05);
        --ok-bg:#ecfdf5;     --ok-fg:#15803d;
        --warn-bg:#fffbeb;   --warn-fg:#92400e;
        --danger-bg:#fef2f2; --danger-fg:#b91c1c;
        --done-bg:#f3f4f6;   --done-fg:#4b5563;
        --off-bg:#f9fafb;    --off-fg:#9ca3af;
        --blue-bg:#eff6ff;   --blue-fg:#2563eb;
        --purple-bg:#f5f3ff; --purple-fg:#7c3aed;
        --peach-bg:#fff7ed;  --peach-fg:#c2410c;
        --input-bg: rgba(255,255,255,0.70);
        --card-2:   rgba(248,249,252,0.80);
      }

      /* ── Dark tokens ──────────────────────────────── */
      .sgs-root.dark {
        --canvas:       #0d0f14;
        --canvas-grad:  radial-gradient(ellipse at 30% 20%, #141824 0%, #0d0f14 65%);
        --glass-sidebar:rgba(18,22,34,0.70);
        --glass-frame:  rgba(22,27,42,0.78);
        --glass-card:   rgba(26,32,48,0.75);
        --glass-modal:  rgba(20,25,40,0.90);
        --glass-pill:   rgba(255,255,255,0.10);
        --glass-border: rgba(255,255,255,0.10);
        --glass-border2:rgba(255,255,255,0.06);
        --glass-hi:     rgba(255,255,255,0.07);
        --shadow-sidebar:0 8px 40px rgba(0,0,0,0.40), inset 0 0 0 1px rgba(255,255,255,0.05);
        --shadow-frame:  0 4px 24px rgba(0,0,0,0.35), 0 1px 2px rgba(0,0,0,0.20);
        --shadow-pill:
          0 2px 10px rgba(0,0,0,0.35),
          0 0.5px 0 rgba(0,0,0,0.25),
          inset 0 1px 0 rgba(255,255,255,0.07),
          inset 0 -1px 0 rgba(0,0,0,0.12);
        --pill-active-bg: rgba(255,255,255,0.09);
        --pill-hover-bg:  rgba(255,255,255,0.05);
        --pill-base-bg:   rgba(255,255,255,0.02);
        --pill-base-border: rgba(255,255,255,0.07);
        --pill-hover-border:rgba(255,255,255,0.11);
        --shadow-card:   0 2px 12px rgba(0,0,0,0.30);
        --ink:          #f0f2f7;
        --ink-mid:      #c8cdd8;
        --ink-soft:     #8b93a8;
        --ink-faint:    #5c6478;
        --accent:       #f0f2f7;
        --accent-fg:    #111827;
        --accent-soft:  rgba(255,255,255,0.08);
        --line:         rgba(255,255,255,0.08);
        --line-soft:    rgba(255,255,255,0.05);
        --ok-bg:rgba(21,128,61,0.18);    --ok-fg:#4ade80;
        --warn-bg:rgba(146,64,14,0.20);  --warn-fg:#fbbf24;
        --danger-bg:rgba(185,28,28,0.18);--danger-fg:#f87171;
        --done-bg:rgba(75,85,99,0.25);   --done-fg:#9ca3af;
        --off-bg:rgba(255,255,255,0.05); --off-fg:#4b5563;
        --blue-bg:rgba(37,99,235,0.18);  --blue-fg:#93c5fd;
        --purple-bg:rgba(124,58,237,0.18);--purple-fg:#c4b5fd;
        --peach-bg:rgba(194,65,12,0.18); --peach-fg:#fb923c;
        --input-bg: rgba(255,255,255,0.06);
        --card-2:   rgba(255,255,255,0.04);
        --filter-active-bg:  rgba(255,255,255,0.11);
        --filter-active-fg:  var(--ink);
        --filter-active-border: rgba(255,255,255,0.14);
        --filter-idle-fg:    var(--ink-soft);
      }

      .sgs-root {
        font-family:'Inter',ui-sans-serif,system-ui,sans-serif;
        font-size:14px; line-height:1.5; color:var(--ink);
        background:var(--canvas-grad);
        min-height:100vh;
        transition: background 0.3s, color 0.3s;
      }
      .mono { font-family:'JetBrains Mono',ui-monospace,monospace !important; }

      /* ── Liquid Glass mixin ───────────────────────── */
      .glass {
        background: var(--glass-card);
        backdrop-filter: var(--blur);
        -webkit-backdrop-filter: var(--blur);
        border: 1px solid var(--glass-border);
        box-shadow: var(--shadow-card);
      }

      /* ── Badges ───────────────────────────────────── */
      .badge-pill {
        display:inline-flex; align-items:center; gap:3px;
        padding:2px 8px; border-radius:5px;
        font-size:11px; font-weight:500; white-space:nowrap;
      }
      .estatus-abierto  { background:#eff6ff; color:#1d4ed8; }
      .estatus-asignado { background:#f5f3ff; color:#6d28d9; }
      .estatus-proceso  { background:#fff7ed; color:#c2410c; }
      .estatus-terminado{ background:var(--done-bg); color:var(--done-fg); }
      .estatus-cancelado{ background:#fef2f2; color:#991b1b; }
      .dark .estatus-abierto  { background:rgba(29,78,216,0.20); color:#93c5fd; }
      .dark .estatus-asignado { background:rgba(109,40,217,0.20); color:#c4b5fd; }
      .dark .estatus-proceso  { background:rgba(194,65,12,0.22); color:#fb923c; }
      .dark .estatus-terminado{ background:rgba(75,85,99,0.25); color:#9ca3af; }
      .dark .estatus-cancelado{ background:rgba(153,27,27,0.22); color:#fca5a5; }

      /* ── Buttons ──────────────────────────────────── */
      .btn {
        display:inline-flex; align-items:center; gap:6px;
        padding:7px 13px; border-radius:9px; font-size:13px; font-weight:500;
        cursor:pointer; border:1px solid var(--glass-border2);
        transition:all .15s ease; white-space:nowrap;
        backdrop-filter: var(--blur);
      }
      .btn:active { opacity:.88; transform:translateY(1px); }
      .btn-primary {
        background:var(--accent); color:var(--accent-fg);
        border-color:transparent;
        box-shadow:0 1px 3px rgba(0,0,0,0.15), inset 0 1px 0 rgba(255,255,255,0.12);
      }
      .dark .btn-primary {
        box-shadow:0 1px 4px rgba(0,0,0,0.30), inset 0 1px 0 rgba(255,255,255,0.05);
      }
      .btn-primary:hover { opacity:.90; }
      .btn-outline {
        background:var(--glass-pill); color:var(--ink-mid);
        box-shadow:var(--shadow-pill);
      }
      .btn-outline:hover { background:var(--glass-hi); }
      .btn-ghost { background:transparent; color:var(--ink-soft); border-color:transparent; }
      .btn-ghost:hover { background:var(--accent-soft); color:var(--ink); }
      .btn-danger { background:var(--danger-fg); color:#fff; border-color:transparent; }
      .btn-sm { padding:4px 9px; font-size:12px; border-radius:7px; }
      .btn:disabled { opacity:.35; cursor:not-allowed; }

      /* ── Fields ───────────────────────────────────── */
      .field-label {
        font-size:11px; font-weight:600; text-transform:uppercase;
        letter-spacing:.05em; color:var(--ink-faint); margin-bottom:4px; display:block;
      }
      .input, select.input, textarea.input {
        width:100%; border:1px solid var(--glass-border2); border-radius:8px;
        padding:8px 11px; font-size:13.5px; color:var(--ink);
        background:var(--input-bg);
        backdrop-filter:var(--blur);
        outline:none; font-family:inherit;
        transition:border-color .15s, box-shadow .15s, background .3s;
      }
      .input::placeholder { color:var(--ink-faint); }
      .input:focus {
        border-color:var(--accent);
        box-shadow:0 0 0 3px var(--accent-soft);
        background:var(--glass-pill);
      }
      select.input { appearance:auto; }

      /* ── Card ─────────────────────────────────────── */
      .card {
        background:var(--glass-card);
        backdrop-filter:var(--blur);
        -webkit-backdrop-filter:var(--blur);
        border:1px solid var(--glass-border);
        border-radius:12px;
        box-shadow:var(--shadow-card);
      }

      /* ── Sidebar nav link ─────────────────────────── */
      /* ── Nav links — Apple Liquid Glass pills ────── */
      .nav-link {
        display:flex; align-items:center; gap:9px;
        padding:9px 13px; border-radius:999px;
        color:var(--ink-soft); font-size:13.5px; font-weight:500;
        cursor:pointer; user-select:none;
        border:1px solid transparent;
        position:relative; overflow:hidden;
        /* base pill — barely visible glass */
        background: var(--pill-base-bg);
        backdrop-filter: blur(12px) saturate(160%);
        -webkit-backdrop-filter: blur(12px) saturate(160%);
        border-color: var(--pill-base-border);
        transition:
          background     0.18s ease,
          box-shadow     0.18s ease,
          border-color   0.18s ease,
          color          0.18s ease;
      }
      /* Specular top-edge highlight via ::before */
      .nav-link::before {
        content:"";
        position:absolute; inset:0;
        border-radius:inherit;
        /* Specular highlight — luz blanca suave en modo claro */
        background: linear-gradient(
          180deg,
          rgba(255,255,255,0.52) 0%,
          rgba(255,255,255,0.00) 50%
        );
        pointer-events:none;
        opacity:0;
        transition: opacity 0.18s ease;
      }
      /* Modo oscuro: reflejo mucho más tenue y cálido, no blanco puro */
      .dark .nav-link::before {
        background: linear-gradient(
          180deg,
          rgba(255,255,255,0.06) 0%,
          rgba(255,255,255,0.00) 60%
        );
      }
      .nav-link:hover {
        background: var(--pill-hover-bg);
        border-color: var(--pill-hover-border);
        color:var(--ink);
        box-shadow:
          0 1px 6px rgba(0,0,0,0.08),
          inset 0 1px 0 rgba(255,255,255,0.55);
      }
      .dark .nav-link:hover {
        box-shadow:
          0 1px 8px rgba(0,0,0,0.25),
          inset 0 1px 0 rgba(255,255,255,0.05);
      }
      .nav-link:hover::before { opacity:1; }
      .nav-link.active {
        background: var(--pill-active-bg);
        backdrop-filter: blur(24px) saturate(200%);
        -webkit-backdrop-filter: blur(24px) saturate(200%);
        border-color: var(--pill-hover-border);
        box-shadow: var(--shadow-pill);
        color:var(--ink); font-weight:600;
      }
      .dark .nav-link.active {
        backdrop-filter: blur(20px) saturate(130%);
        -webkit-backdrop-filter: blur(20px) saturate(130%);
      }
      .nav-link.active::before { opacity:1; }

      /* ── Modal ────────────────────────────────────── */
      .modal-overlay {
        position:fixed; inset:0;
        background:rgba(0,0,0,0.35);
        backdrop-filter:blur(6px);
        display:flex; align-items:center; justify-content:center;
        z-index:50; padding:20px;
      }
      .modal-panel {
        background:var(--glass-modal);
        backdrop-filter:var(--blur);
        -webkit-backdrop-filter:var(--blur);
        border:1px solid var(--glass-border);
        border-radius:18px; width:100%; max-width:640px;
        max-height:88vh; overflow-y:auto;
        box-shadow:0 24px 60px rgba(0,0,0,0.20), inset 0 1px 0 var(--glass-hi);
      }

      /* ── Table ────────────────────────────────────── */
      table.sgs-table { width:100%; border-collapse:collapse; font-size:13px; }
      table.sgs-table th {
        text-align:left; font-size:10.5px; text-transform:uppercase; letter-spacing:.06em;
        color:var(--ink-faint); padding:9px 14px;
        border-bottom:1px solid var(--line);
        background:var(--card-2); position:sticky; top:0; font-weight:600;
      }
      table.sgs-table td {
        padding:10px 14px; border-bottom:1px solid var(--line-soft);
        vertical-align:middle; color:var(--ink-mid);
        transition:background .12s;
      }
      table.sgs-table tr:last-child td { border-bottom:none; }
      table.sgs-table tbody tr:hover td { background:var(--card-2); }

      /* ── Stat card ────────────────────────────────── */
      .stat-card {
        background:var(--glass-card);
        backdrop-filter:var(--blur);
        -webkit-backdrop-filter:var(--blur);
        border:1px solid var(--glass-border);
        border-radius:12px; padding:16px 18px;
        box-shadow:var(--shadow-card);
      }

      /* ── Avatar ───────────────────────────────────── */
      .avatar-circle {
        border-radius:50%; background:var(--accent); color:var(--accent-fg);
        display:flex; align-items:center; justify-content:center;
        font-weight:600; flex-shrink:0;
        box-shadow:0 2px 6px rgba(0,0,0,0.15);
      }

      /* ── Theme transition — quirúrgica, sin * global ─ */
      .sgs-root,
      .sgs-root .card, .sgs-root .stat-card, .sgs-root .glass,
      .sgs-root .nav-link, .sgs-root .btn,
      .sgs-root .input,
      .sgs-root .badge-pill,
      .sgs-root aside,
      .sgs-root table.sgs-table td,
      .sgs-root table.sgs-table th {
        transition:
          color          0.22s ease,
          background     0.22s ease,
          border-color   0.22s ease,
          box-shadow     0.22s ease;
      }
      /* backdrop-filter no se anima — demasiado costoso */

      /* ── Icon chip ────────────────────────────────── */
      .icon-chip {
        width:34px; height:34px; border-radius:9px;
        display:flex; align-items:center; justify-content:center; flex-shrink:0;
      }

      /* ── Filter pills ─────────────────────────────── */
      .filter-pill {
        background: transparent;
        color: var(--filter-idle-fg);
        border: 1px solid transparent;
        border-radius: 999px;
        transition: background 0.16s ease, color 0.16s ease, border-color 0.16s ease, box-shadow 0.16s ease;
      }
      .filter-pill:hover {
        background: var(--pill-hover-bg);
        color: var(--ink);
        border-color: var(--pill-base-border);
      }
      .filter-pill.active {
        background: var(--filter-active-bg);
        color: var(--filter-active-fg);
        border-color: var(--filter-active-border);
        box-shadow: 0 1px 4px rgba(0,0,0,0.12), inset 0 1px 0 rgba(255,255,255,0.08);
        font-weight: 600;
      }
      .dark .filter-pill.active {
        box-shadow: 0 1px 6px rgba(0,0,0,0.30), inset 0 1px 0 rgba(255,255,255,0.05);
      }

      ::-webkit-scrollbar { width:8px; }
      ::-webkit-scrollbar-track { background:transparent; }
      ::-webkit-scrollbar-thumb { background:var(--glass-border2); border-radius:8px; }

      /* ── Page transition animations ─────────────────── */
      /* Sin transforms — evita crear stacking context que atrapa position:fixed */
      @keyframes pageEnter {
        from { opacity: 0; }
        to   { opacity: 1; }
      }
      @keyframes pageExit {
        from { opacity: 1; }
        to   { opacity: 0; }
      }
      .page-enter {
        animation: pageEnter 0.22s ease both;
      }
      .page-exit {
        animation: pageExit 0.14s ease both;
        pointer-events: none;
      }
    `}</style>
  );
}


/* ============================================================
   LOGIN
   ============================================================ */

function LoginView({ users, onLogin, onResetUsers, dark, toggleDark }) {
  const [u, setU] = useState("");
  const [p, setP] = useState("");
  const [err, setErr] = useState("");
  const [resetDone, setResetDone] = useState(false);
  function submit() {
    // Los usuarios de prueba (SEED_USERS) siempre funcionan como respaldo,
    // sin importar el estado del almacenamiento, para que nunca te quedes sin acceso.
    const pool = [...users];
    SEED_USERS.forEach((su) => {
      if (!pool.some((x) => normKey(x.username) === normKey(su.username))) pool.push(su);
    });
    const found = pool.find(
      (x) => normKey(x.username) === normKey(u) && x.password.trim() === p.trim()
    );
    if (!found) { setErr("Usuario o contraseña incorrectos."); return; }
    setErr("");
    onLogin(found);
  }
  function reset() {
    onResetUsers();
    setResetDone(true);
    setErr("");
  }
  return (
    <div style={{ display:"flex", minHeight:"100vh", alignItems:"center", justifyContent:"center", background:"var(--canvas-grad)" }}>
      <div style={{ position:"absolute", top:18, right:22 }}>
        <button className="btn btn-ghost btn-sm" onClick={toggleDark} style={{ borderRadius:99, padding:"7px 10px" }}>
          {dark ? <Sun size={15} /> : <Moon size={15} />}
        </button>
      </div>
      <div style={{
        width:380, padding:"32px 28px",
        background:"var(--glass-modal)",
        backdropFilter:"var(--blur)", WebkitBackdropFilter:"var(--blur)",
        border:"1px solid var(--glass-border)",
        borderRadius:20,
        boxShadow:"0 32px 80px rgba(0,0,0,0.15), inset 0 1px 0 var(--glass-hi)",
      }}>
        <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:4 }}>
          <div style={{ width:38, height:38, borderRadius:12, background:"var(--accent)", color:"var(--accent-fg)", display:"flex", alignItems:"center", justifyContent:"center", boxShadow:"0 4px 12px rgba(0,0,0,0.18), inset 0 1px 0 rgba(255,255,255,0.15)" }}>
            <ShieldCheck size={20} color="currentColor" />
          </div>
          <div>
            <div style={{ fontWeight:700, fontSize:17, color:"var(--ink)", letterSpacing:"-0.01em" }}>Folios &amp; Asistencia</div>
            <div style={{ fontSize:11.5, color:"var(--ink-soft)" }}>Gestión de siniestros y auto sustituto</div>
          </div>
        </div>
        <div style={{ height: 18 }} />
        <label className="field-label">Usuario</label>
        <input className="input" value={u} onChange={(e) => setU(e.target.value)} autoFocus
          onKeyDown={(e) => { if (e.key === "Enter") submit(); }} />
        <div style={{ height: 12 }} />
        <label className="field-label">Contraseña</label>
        <input className="input" type="password" value={p} onChange={(e) => setP(e.target.value)}
          onKeyDown={(e) => { if (e.key === "Enter") submit(); }} />
        {err && <div style={{ color: "var(--danger-fg)", fontSize: 12.5, marginTop: 10 }}>{err}</div>}
        <button type="button" className="btn btn-primary" style={{ width: "100%", justifyContent: "center", marginTop: 18 }} onClick={submit}>
          <LogIn size={15} /> Entrar
        </button>
        <div style={{ marginTop: 16, fontSize: 11.5, color: "var(--ink-soft)", lineHeight: 1.5 }}>
          Acceso de prueba: <span className="mono">admin / admin123</span> (administrador)<br />
          <span className="mono">usuario1 / usuario123</span> (operativo)
        </div>
        <div style={{ marginTop: 8, fontSize: 10.5, color: "var(--ink-soft)" }}>
          Sistema cargado · {users.length} usuario(s) guardado(s)
        </div>
        <div style={{ marginTop: 14, paddingTop: 12, borderTop: "1px solid var(--line)" }}>
          {resetDone ? (
            <div style={{ fontSize: 11.5, color: "var(--ok-fg)" }}>Usuarios de prueba restablecidos. Intenta entrar de nuevo.</div>
          ) : (
            <button type="button" className="btn btn-ghost btn-sm" onClick={reset} style={{ padding: 0, fontSize: 11.5 }}>
              <RotateCcw size={12} /> ¿No puedes entrar? Restablecer usuarios de prueba
            </button>
          )}
        </div>
      </div>
    </div>
  );
}

/* ============================================================
   INCIDENCIAS DE PROVEEDOR
   ============================================================ */

function IncidentModal({ rep, currentUser, onSave, onClose }) {
  const [selected, setSelected] = useState("");
  const [nota, setNota] = useState("");
  function save() {
    if (!selected) return;
    const inc = {
      id: uid("inc"),
      tipo: selected,
      nota: nota.trim(),
      fecha: nowISO(),
      usuario: currentUser.username,
    };
    onSave(inc);
    onClose();
  }
  return (
    <ModalOverlay onMouseDown={e => e.target === e.currentTarget && onClose()}>
      <div className="modal-panel" style={{ padding:24, maxWidth:500 }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16 }}>
          <div style={{ fontWeight:700, fontSize:16 }}>Reportar incidencia de proveedor</div>
          <button className="btn btn-ghost btn-sm" onClick={onClose}><X size={15}/></button>
        </div>
        <label className="field-label">Tipo de incidencia</label>
        <select className="input" value={selected} onChange={e=>setSelected(e.target.value)} style={{ marginBottom:12 }}>
          <option value="">— Selecciona una incidencia —</option>
          {INCIDENCIAS_CAT.map(i=><option key={i} value={i}>{i}</option>)}
        </select>
        <label className="field-label">Nota adicional (opcional)</label>
        <textarea className="input" rows={3} value={nota} onChange={e=>setNota(e.target.value)}
          placeholder="Detalla la incidencia si es necesario…" style={{ resize:"vertical", marginBottom:16 }} />
        <div style={{ display:"flex", justifyContent:"flex-end", gap:8 }}>
          <button className="btn btn-outline" onClick={onClose}>Cancelar</button>
          <button className="btn btn-danger" onClick={save} disabled={!selected}>
            <AlertTriangle size={13}/> Registrar incidencia
          </button>
        </div>
      </div>
    </ModalOverlay>
  );
}

function IncidentList({ incidencias }) {
  if (!incidencias || incidencias.length === 0) return null;
  return (
    <div style={{ marginTop:14 }}>
      <div className="field-label" style={{ marginBottom:8 }}>Incidencias registradas</div>
      <div style={{ display:"flex", flexDirection:"column", gap:6 }}>
        {[...incidencias].reverse().map(inc=>(
          <div key={inc.id} style={{ background:"var(--danger-bg)", border:"1px solid var(--danger-fg)", borderRadius:8, padding:"8px 12px" }}>
            <div style={{ display:"flex", justifyContent:"space-between", fontSize:11, color:"var(--ink-soft)", marginBottom:3 }}>
              <span style={{ fontWeight:700, color:"var(--danger-fg)" }}><AlertTriangle size={11} style={{display:"inline",marginRight:4,verticalAlign:-1}}/>{inc.tipo}</span>
              <span className="mono">{fmtDT(inc.fecha)} · {inc.usuario}</span>
            </div>
            {inc.nota && <div style={{ fontSize:12.5, color:"var(--ink-mid)" }}>{inc.nota}</div>}
          </div>
        ))}
      </div>
    </div>
  );
}

/* ============================================================
   COMENTARIOS
   ============================================================ */

function Comments({ comentarios, onAdd }) {
  const [txt, setTxt] = useState("");
  return (
    <div>
      <div style={{ display: "flex", flexDirection: "column", gap: 8, maxHeight: 220, overflowY: "auto", marginBottom: 10 }}>
        {(!comentarios || comentarios.length === 0) && (
          <div style={{ fontSize: 12.5, color: "var(--ink-soft)" }}>Sin comentarios aún.</div>
        )}
        {(comentarios || []).slice().reverse().map((c) => (
          <div key={c.id} style={{ background: "var(--card-2)", border: "1px solid var(--line)", borderRadius: 8, padding: "8px 10px" }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11, color: "var(--ink-soft)", marginBottom: 3 }}>
              <span style={{ fontWeight: 700 }}>{c.usuario}</span>
              <span className="mono">{fmtDT(c.fecha)}</span>
            </div>
            <div style={{ fontSize: 13 }}>{c.texto}</div>
          </div>
        ))}
      </div>
      <div style={{ display: "flex", gap: 8 }}>
        <input className="input" placeholder="Agregar comentario de seguimiento…" value={txt}
          onChange={(e) => setTxt(e.target.value)}
          onKeyDown={(e) => { if (e.key === "Enter" && txt.trim()) { onAdd(txt.trim()); setTxt(""); } }} />
        <button className="btn btn-primary btn-sm" onClick={() => { if (txt.trim()) { onAdd(txt.trim()); setTxt(""); } }}>
          <MessageSquare size={13} /> Agregar
        </button>
      </div>
    </div>
  );
}

/* ============================================================
   SINIESTROS — Crear / Detalle
   ============================================================ */

/* Banner de tiempo transcurrido — actualiza en tiempo real */
function ElapsedBanner({ fechaCreacion, minutos }) {
  const now = useTick(60000);
  if (!fechaCreacion) return null;
  const elapsed = fmtElapsed(fechaCreacion, now);
  const sla = minutos ? fmtDias(minutos) : null;
  const diffMin = (now - new Date(fechaCreacion).getTime()) / 60000;
  const slaMin = Number(minutos) || 0;
  const overSLA = slaMin > 0 && diffMin > slaMin;
  const warnSLA = slaMin > 0 && diffMin > slaMin * 0.8;
  const bg = overSLA ? "var(--danger-bg)" : warnSLA ? "var(--warn-bg)" : "var(--ok-bg)";
  const fg = overSLA ? "var(--danger-fg)" : warnSLA ? "var(--warn-fg)" : "var(--ok-fg)";
  return (
    <div style={{ display:"flex", alignItems:"center", gap:14, padding:"10px 14px",
      background:bg, border:`1px solid ${fg}`, borderRadius:9, marginBottom:14, flexWrap:"wrap" }}>
      <div style={{ flex:1 }}>
        <div style={{ fontSize:11, fontWeight:700, textTransform:"uppercase", letterSpacing:".04em", color:fg, marginBottom:2 }}>
          Tiempo transcurrido
        </div>
        <div style={{ fontSize:20, fontWeight:800, color:fg, fontFamily:"var(--font-mono,monospace)", letterSpacing:".02em" }}>
          {elapsed}
        </div>
      </div>
      {sla && (
        <div style={{ textAlign:"right" }}>
          <div style={{ fontSize:11, fontWeight:700, textTransform:"uppercase", letterSpacing:".04em", color:fg, marginBottom:2 }}>
            SLA (Excel)
          </div>
          <div style={{ fontSize:16, fontWeight:700, color:fg }}>
            {sla}
          </div>
        </div>
      )}
    </div>
  );
}

function SiniestroForm({ initial, providers, onCancel, onSave }) {
  const [f, setF] = useState(initial || {
    numeroSiniestro: "", numeroFolio: "", estatus: "abierto",
    origen: "", destino: "", costo: "", proveedor: "", etaArribo: "", minutos: "",
  });
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
  return (
    <ModalOverlay onMouseDown={(e) => { if (e.target === e.currentTarget) onCancel(); }}>
      <div className="modal-panel" style={{ padding: 24 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
          <div className="display" style={{ fontWeight: 700, fontSize: 17 }}>
            {initial ? "Editar reporte de siniestro" : "Nuevo reporte de siniestro"}
          </div>
          <button className="btn btn-ghost btn-sm" onClick={onCancel}><X size={16} /></button>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
          <div>
            <label className="field-label">Número de siniestro</label>
            <input className="input mono" value={f.numeroSiniestro} onChange={set("numeroSiniestro")} />
          </div>
          <div>
            <label className="field-label">Número de folio contable</label>
            <input className="input mono" value={f.numeroFolio} onChange={set("numeroFolio")} />
          </div>
          <div>
            <label className="field-label">Estatus</label>
            <select className="input" value={f.estatus} onChange={set("estatus")}>
              {ESTATUS_SINIESTRO.map((s) => <option key={s} value={s}>{ESTATUS_LABEL[s]} — {ESTATUS_DESC[s]}</option>)}
            </select>
          </div>
          <div>
            <label className="field-label">Proveedor asignado</label>
            <select className="input" value={f.proveedor} onChange={set("proveedor")}>
              <option value="">— Sin asignar —</option>
              {providers.map((p) => <option key={p.id} value={p.nombre}>{p.nombre}</option>)}
            </select>
          </div>
          <div style={{ gridColumn: "1 / -1" }}>
            <label className="field-label"><MapPin size={11} style={{ display: "inline", marginRight: 3 }} />Lugar de origen</label>
            <input className="input" placeholder="Dirección de origen (puede pegarse desde Maps)" value={f.origen} onChange={set("origen")} />
          </div>
          <div style={{ gridColumn: "1 / -1" }}>
            <label className="field-label"><MapPin size={11} style={{ display: "inline", marginRight: 3 }} />Lugar de destino</label>
            <input className="input" placeholder="Dirección de destino (puede pegarse desde Maps)" value={f.destino} onChange={set("destino")} />
          </div>
          <div>
            <label className="field-label">Costo</label>
            <input className="input" type="number" step="0.01" placeholder="$0.00" value={f.costo} onChange={set("costo")} />
          </div>
          <div>
            <label className="field-label">ETA arribo (seguimiento preventivo)</label>
            <input className="input" type="datetime-local" value={toLocalInputValue(f.etaArribo) || f.etaArribo} onChange={(e) => setF({ ...f, etaArribo: e.target.value ? new Date(e.target.value).toISOString() : "" })} />
          </div>
          <div>
            <label className="field-label">SLA / Tiempo contratado (minutos)</label>
            <input className="input" type="number" min="0" placeholder="ej. 60" value={f.minutos || ""} onChange={set("minutos")} />
          </div>
        </div>
        <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 20 }}>
          <button className="btn btn-outline" onClick={onCancel}>Cancelar</button>
          <button className="btn btn-primary" onClick={() => onSave(f)} disabled={!f.numeroSiniestro.trim()}>Guardar</button>
        </div>
      </div>
    </ModalOverlay>
  );
}

function SectionGrid({ title, rows }) {
  const filled = rows.filter(([,v]) => v && String(v).trim() && String(v).trim() !== "—");
  if (filled.length === 0) return null;
  return (
    <div style={{ marginBottom:14 }}>
      <div className="field-label" style={{ marginBottom:7 }}>{title}</div>
      <div style={{ padding:"10px 14px", background:"var(--card-2)", border:"1px solid var(--line)", borderRadius:8 }}>
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill, minmax(180px,1fr))", gap:"8px 16px", fontSize:13 }}>
          {filled.map(([label,val])=>(
            <div key={label}>
              <div style={{ fontSize:10.5, fontWeight:600, textTransform:"uppercase", letterSpacing:".04em", color:"var(--ink-faint)", marginBottom:2 }}>{label}</div>
              <div style={{ color:"var(--ink-mid)", wordBreak:"break-word" }}>{String(val)}</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

function SiniestroDetail({ rep, providers, currentUser, onClose, onUpdate, onAddComment, onAddIncident }) {
  const [edit, setEdit] = useState(false);
  const [showInc, setShowInc] = useState(false);
  const alert = siniestroAlert(rep);
  if (edit) {
    return <SiniestroForm initial={rep} providers={providers} onCancel={() => setEdit(false)}
      onSave={(f) => { onUpdate(f); setEdit(false); }} />;
  }
  return (
    <ModalOverlay onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="modal-panel" style={{ padding:24, maxWidth:720 }}>
        {/* Header */}
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:6 }}>
          <div>
            <div style={{ fontWeight:700, fontSize:18 }}>
              <span className="mono">{rep.numeroSiniestro}</span>
              {rep.siniestro && rep.siniestro !== rep.numeroSiniestro &&
                <span style={{ fontWeight:400, fontSize:13, color:"var(--ink-soft)", marginLeft:10 }}>Siniestro: <span className="mono">{rep.siniestro}</span></span>}
            </div>
            <div style={{ fontSize:12, color:"var(--ink-soft)", marginTop:2, display:"flex", gap:10, flexWrap:"wrap" }}>
              {rep.asegurado && <span><b>Asegurado:</b> {rep.asegurado}</span>}
              {rep.poliza && <span><b>Póliza:</b> {rep.poliza}</span>}
              {rep.vip && String(rep.vip).toLowerCase() === "si" &&
                <span className="badge-pill" style={{ background:"#fef9c3", color:"#854d0e", fontSize:10 }}>⭐ VIP</span>}
            </div>
          </div>
          <button className="btn btn-ghost btn-sm" onClick={onClose}><X size={16}/></button>
        </div>

        {/* Badges */}
        <div style={{ display:"flex", gap:8, margin:"10px 0 14px", flexWrap:"wrap" }}>
          <EstatusBadge estatus={rep.estatus}/>
          <AlertBadge alert={alert}/>
          {rep.region && <span className="badge-pill" style={{ background:"var(--accent-soft)", color:"var(--ink-mid)" }}><MapPin size={10}/> {rep.region}</span>}
          {rep.servicio && <span className="badge-pill" style={{ background:"var(--blue-bg)", color:"var(--blue-fg)" }}>{rep.servicio}</span>}
          {rep.subtipoServicio && <span className="badge-pill" style={{ background:"var(--off-bg)", color:"var(--off-fg)" }}>{rep.subtipoServicio}</span>}
          {(rep.incidencias||[]).length > 0 &&
            <span className="badge-pill" style={{ background:"var(--danger-bg)", color:"var(--danger-fg)" }}>
              <AlertTriangle size={10}/> {rep.incidencias.length} incidencia(s)
            </span>}
        </div>

        {/* Banner tiempo real */}
        <ElapsedBanner fechaCreacion={rep.fechaCreacion} minutos={rep.minutos}/>

        {/* Secciones de datos */}
        <SectionGrid title="Datos del asegurado" rows={[
          ["Asegurado",   rep.asegurado],
          ["Reportante",  rep.reportante],
          ["Beneficiario",rep.beneficiario],
          ["Póliza",      rep.poliza],
          ["Aseguradora", rep.aseguradora],
          ["Producto",    rep.producto],
          ["Siniestro",   rep.siniestro],
          ["Siniestro Wibe",rep.siniestroWibe],
        ]}/>
        <SectionGrid title="Operación y logística" rows={[
          ["Proveedor",   rep.proveedor],
          ["Ejecutivo",   rep.ejecutivo],
          ["Asignador",   rep.asignador],
          ["Región",      rep.region],
          ["Servicio",    rep.servicio],
          ["Subtipo",     rep.subtipoServicio],
          ["Fecha asignación", rep.fechaAsignacion ? fmtDT(rep.fechaAsignacion) : ""],
          ["Cita",        rep.cita ? fmtDT(rep.cita) : (rep.cita || "")],
          ["Solicitud",   rep.solicitud],
          ["Carta Porte", rep.cartaPorte],
        ]}/>
        <SectionGrid title="Tiempos y SLA" rows={[
          ["Fecha creación (Excel)", fmtDT(rep.fechaCreacion)],
          ["SLA contratado",         rep.minutos ? fmtDias(rep.minutos) : ""],
          ["Promesa arribo",         rep.tiempoPromesaArribo ? fmtDias(rep.tiempoPromesaArribo) : ""],
          ["T. asignación",          rep.tiempoAsignacion],
          ["T. arribo total",        rep.tiempoArriboTotal],
          ["Estatus seguimiento",    rep.estatusSeguimiento],
        ]}/>
        <SectionGrid title="Información financiera" rows={[
          ["PD Monto",    rep.pdMonto],
          ["Con costo",   rep.conCosto],
          ["Reembolso",   rep.reembolso],
          ["Cortesía",    rep.cortesia],
          ["Asistencia",  rep.asistencia],
        ]}/>
        {rep.detalle && (
          <div style={{ marginBottom:14 }}>
            <div className="field-label" style={{ marginBottom:6 }}>Detalle de lo ocurrido</div>
            <div style={{ padding:"10px 14px", background:"var(--card-2)", border:"1px solid var(--line)", borderRadius:8, fontSize:13, color:"var(--ink-mid)", lineHeight:1.55 }}>
              {rep.detalle}
            </div>
          </div>
        )}

        {/* Acciones */}
        <div style={{ display:"flex", gap:8, marginBottom:14, flexWrap:"wrap" }}>
          <button className="btn btn-outline btn-sm" onClick={() => setEdit(true)}>Editar datos</button>
          <button className="btn btn-sm" onClick={() => setShowInc(true)}
            style={{ background:"var(--danger-bg)", color:"var(--danger-fg)", border:"1px solid var(--danger-fg)" }}>
            <AlertTriangle size={12}/> Incidencia de proveedor
          </button>
        </div>
        <IncidentList incidencias={rep.incidencias}/>
        <div className="field-label" style={{ marginTop:14 }}>Seguimiento / comentarios</div>
        <Comments comentarios={rep.comentarios} onAdd={(texto) => onAddComment(rep, texto)}/>
      </div>
      {showInc && <IncidentModal rep={rep} currentUser={currentUser}
        onSave={inc => onAddIncident(rep, inc)} onClose={() => setShowInc(false)}/>}
    </ModalOverlay>
  );
}

/* ============================================================
   AUTO SUSTITUTO — Crear / Detalle
   ============================================================ */

function AutoSustForm({ existing, providers, onCancel, onSave, onOpenExisting }) {
  const [f, setF] = useState(existing || {
    nombre: "", telefono: "", correo: "", numeroSiniestro: "",
    estado: "", municipio: "", proveedor: "",
  });
  const [checkResult, setCheckResult] = useState(null); // {match, action}
  const set = (k) => (e) => setF({ ...f, [k]: e.target.value });

  function verificar(matches) {
    if (!f.numeroSiniestro.trim()) { setCheckResult(null); return; }
    const found = matches.filter((m) => normKey(m.numeroSiniestro) === normKey(f.numeroSiniestro));
    if (found.length === 0) { setCheckResult({ type: "none" }); return; }
    const activo = found.find((m) => m.estatus === "abierto" || m.estatus === "asignado");
    if (activo) { setCheckResult({ type: "activo", rep: activo }); return; }
    const cancelado = found.find((m) => m.estatus === "cancelado");
    if (cancelado) { setCheckResult({ type: "cancelado", rep: cancelado }); return; }
    setCheckResult({ type: "terminado", rep: found[0] });
  }

  return (
    <ModalOverlay onMouseDown={(e) => { if (e.target === e.currentTarget) onCancel(); }}>
      <div className="modal-panel" style={{ padding: 24 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
          <div className="display" style={{ fontWeight: 700, fontSize: 17 }}>
            {existing ? "Editar reporte de auto sustituto" : "Nuevo reporte de auto sustituto"}
          </div>
          <button className="btn btn-ghost btn-sm" onClick={onCancel}><X size={16} /></button>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 }}>
          <div style={{ gridColumn: "1 / -1" }}>
            <label className="field-label">Número de siniestro</label>
            <div style={{ display: "flex", gap: 8 }}>
              <input className="input mono" value={f.numeroSiniestro}
                onChange={(e) => { setF({ ...f, numeroSiniestro: e.target.value }); setCheckResult(null); }} />
              {!existing && (
                <button type="button" className="btn btn-outline btn-sm" onClick={() => verificar(window.__sgs_autosust_all || [])}>
                  <Search size={13} /> Verificar
                </button>
              )}
            </div>
            {checkResult?.type === "activo" && (
              <div style={{ marginTop: 8, padding: 10, background: "var(--warn-bg)", color: "var(--warn-fg)", borderRadius: 9, fontSize: 12.5 }}>
                Ya existe un folio <b>{ESTATUS_LABEL[checkResult.rep.estatus]}</b> para este siniestro. Continúa el seguimiento ahí en lugar de crear uno nuevo.
                <div style={{ marginTop: 6 }}>
                  <button type="button" className="btn btn-primary btn-sm" onClick={() => onOpenExisting(checkResult.rep)}>Abrir folio existente</button>
                </div>
              </div>
            )}
            {checkResult?.type === "cancelado" && (
              <div style={{ marginTop: 8, padding: 10, background: "var(--off-bg)", color: "var(--off-fg)", borderRadius: 9, fontSize: 12.5 }}>
                Existe un folio <b>cancelado</b> para este siniestro. ¿Deseas reabrirlo en lugar de crear uno nuevo?
                <div style={{ marginTop: 6, display: "flex", gap: 8 }}>
                  <button type="button" className="btn btn-primary btn-sm" onClick={() => onOpenExisting(checkResult.rep, true)}>Reabrir folio</button>
                  <button type="button" className="btn btn-outline btn-sm" onClick={() => setCheckResult({ type: "ok-new" })}>Crear uno nuevo de todas formas</button>
                </div>
              </div>
            )}
            {checkResult?.type === "terminado" && (
              <div style={{ marginTop: 8, padding: 10, background: "var(--done-bg)", color: "var(--done-fg)", borderRadius: 9, fontSize: 12.5 }}>
                Ya existe un folio terminado para este siniestro. Puedes continuar y crear uno nuevo si aplica un caso distinto.
              </div>
            )}
            {checkResult?.type === "none" && (
              <div style={{ marginTop: 8, padding: 10, background: "var(--ok-bg)", color: "var(--ok-fg)", borderRadius: 9, fontSize: 12.5 }}>
                No hay folios previos para este siniestro. Puedes continuar.
              </div>
            )}
          </div>
          <div>
            <label className="field-label">Nombre</label>
            <input className="input" value={f.nombre} onChange={set("nombre")} />
          </div>
          <div>
            <label className="field-label">Teléfono</label>
            <input className="input" value={f.telefono} onChange={set("telefono")} />
          </div>
          <div style={{ gridColumn: "1 / -1" }}>
            <label className="field-label">Correo</label>
            <input className="input" type="email" value={f.correo} onChange={set("correo")} />
          </div>
          <div>
            <label className="field-label">Estado</label>
            <select className="input" value={f.estado} onChange={set("estado")}>
              <option value="">Selecciona…</option>
              {ESTADOS_MX.map((s) => <option key={s} value={s}>{s}</option>)}
            </select>
          </div>
          <div>
            <label className="field-label">Municipio</label>
            <input className="input" value={f.municipio} onChange={set("municipio")} />
          </div>
          <div style={{ gridColumn: "1 / -1" }}>
            <label className="field-label">Proveedor asignado</label>
            <select className="input" value={f.proveedor} onChange={set("proveedor")}>
              <option value="">— Sin asignar —</option>
              {providers.map((p) => <option key={p.id} value={p.nombre}>{p.nombre}</option>)}
            </select>
          </div>
        </div>
        <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 20 }}>
          <button className="btn btn-outline" onClick={onCancel}>Cancelar</button>
          <button className="btn btn-primary" onClick={() => onSave(f)}
            disabled={!f.nombre.trim() || !f.numeroSiniestro.trim() || checkResult?.type === "activo"}>
            Guardar
          </button>
        </div>
      </div>
    </ModalOverlay>
  );
}

function AutoSustDetail({ rep, providers, currentUser, onClose, onUpdate, onAddComment, onAddIncident }) {
  const [edit, setEdit] = useState(false);
  const [showInc, setShowInc] = useState(false);
  const alert = autoSustAlert(rep);
  if (edit) {
    return <AutoSustForm existing={rep} providers={providers} onCancel={() => setEdit(false)}
      onSave={(f) => { onUpdate(f); setEdit(false); }} onOpenExisting={() => setEdit(false)} />;
  }
  return (
    <ModalOverlay onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="modal-panel" style={{ padding: 24 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 6 }}>
          <div>
            <div className="display" style={{ fontWeight: 700, fontSize: 18 }}>{rep.nombre}</div>
            <div style={{ fontSize: 12, color: "var(--ink-soft)" }}>Siniestro: <span className="mono">{rep.numeroSiniestro}</span></div>
          </div>
          <button className="btn btn-ghost btn-sm" onClick={onClose}><X size={16} /></button>
        </div>
        <div style={{ display: "flex", gap: 8, margin: "10px 0 16px", flexWrap:"wrap" }}>
          <EstatusBadge estatus={rep.estatus} />
          <AlertBadge alert={alert} />
          {(rep.incidencias||[]).length > 0 &&
            <span className="badge-pill" style={{background:"var(--danger-bg)",color:"var(--danger-fg)"}}>
              <AlertTriangle size={11}/> {rep.incidencias.length} incidencia(s)
            </span>}
        </div>
        <div style={{ padding: 14, background: "var(--card-2)", border: "1px solid var(--line)", borderRadius: 8, marginBottom: 14 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, fontSize: 13 }}>
            <div><div className="field-label">Teléfono</div>{rep.telefono || "—"}</div>
            <div><div className="field-label">Correo</div>{rep.correo || "—"}</div>
            <div><div className="field-label">Estado</div>{rep.estado || "—"}</div>
            <div><div className="field-label">Municipio</div>{rep.municipio || "—"}</div>
            <div><div className="field-label">Proveedor</div>{rep.proveedor || "Sin asignar"}</div>
            <div><div className="field-label">Límite 24h</div>{fmtDT(new Date(new Date(rep.fechaCreacion).getTime() + 24*3600*1000).toISOString())}</div>
          </div>
        </div>
        <div style={{ display:"flex", gap:8, marginBottom:14, flexWrap:"wrap" }}>
          <button className="btn btn-outline btn-sm" onClick={() => setEdit(true)}>Editar datos</button>
          <button className="btn btn-sm" onClick={() => setShowInc(true)}
            style={{ background:"var(--danger-bg)", color:"var(--danger-fg)", border:"1px solid var(--danger-fg)" }}>
            <AlertTriangle size={12}/> Incidencia de proveedor
          </button>
        </div>
        <IncidentList incidencias={rep.incidencias} />
        <div className="field-label" style={{ marginTop:14 }}>Seguimiento / comentarios</div>
        <Comments comentarios={rep.comentarios} onAdd={(texto) => onAddComment(rep, texto)} />
      </div>
      {showInc && <IncidentModal rep={rep} currentUser={currentUser}
        onSave={inc => onAddIncident(rep, inc)} onClose={() => setShowInc(false)} />}
    </ModalOverlay>
  );
}

/* ============================================================
   VISTA: SINIESTROS
   ============================================================ */

function SiniestrosView({ siniestros, setSiniestros, providers, currentUser }) {
  const [showForm, setShowForm] = useState(false);
  const [selected, setSelected] = useState(null);
  const [filter, setFilter] = useState("todos");
  const [q, setQ] = useState("");
  const [importSummary, setImportSummary] = useState(null);
  const fileRef = useRef();

  const now = useTick(60000); // actualizar cada minuto
  const filtered = useMemo(() => {
    return siniestros.filter((r) => {
      if (filter !== "todos" && r.estatus !== filter) return false;
      if (q && !(`${r.numeroSiniestro} ${r.siniestro||""} ${r.asegurado||""} ${r.proveedor||""}`.toLowerCase().includes(q.toLowerCase()))) return false;
      return true;
    }).sort((a, b) => new Date(b.fechaCreacion) - new Date(a.fechaCreacion));
  }, [siniestros, filter, q]);

  const alertas = useMemo(() =>
    siniestros.filter((r) => ["danger", "warn"].includes(siniestroAlert(r).level))
      .sort((a, b) => new Date(a.etaArribo) - new Date(b.etaArribo)),
    [siniestros]);

  function addReport(f) {
    const rep = {
      id: uid("sin"), numeroSiniestro: f.numeroSiniestro.trim(), numeroFolio: f.numeroFolio.trim(),
      estatus: f.estatus, origen: f.origen, destino: f.destino, costo: f.costo, proveedor: f.proveedor,
      etaArribo: f.etaArribo, fechaCreacion: nowISO(), comentarios: [],
    };
    setSiniestros([rep, ...siniestros]);
    setShowForm(false);
  }
  function updateReport(f) {
    setSiniestros(siniestros.map((r) => (r.id === f.id ? { ...r, ...f } : r)));
    setSelected((s) => s ? { ...s, ...f } : s);
  }
  function addComment(rep, texto) {
    const c = { id: uid("cmt"), texto, fecha: nowISO(), usuario: currentUser.username };
    const updated = { ...rep, comentarios: [...(rep.comentarios || []), c] };
    setSiniestros(siniestros.map((r) => (r.id === rep.id ? updated : r)));
    setSelected(updated);
  }
  function addIncident(rep, inc) {
    const updated = { ...rep, incidencias: [...(rep.incidencias || []), inc] };
    setSiniestros(siniestros.map((r) => (r.id === rep.id ? updated : r)));
    setSelected(updated);
  }

  function handleImport(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "binary", cellDates: true });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        let coinciden = 0, actualizados = 0, agregados = [];
        const current = [...siniestros];

        rows.forEach((row) => {
          // flatKey: elimina acentos, espacios y chars especiales → clave limpia
          const n = {};
          Object.keys(row).forEach((k) => { n[flatKey(k)] = row[k]; });

          /* ── Folio principal: "Id servicio" ──────────────────────────── */
          const numero = String(n.id_servicio || n.id_de_servicio || n.no_siniestro || "").trim();
          if (!numero) return;

          /* ── Helpers para parsear fecha ──────────────────────────────── */
          const parseF = (v) => {
            if (!v) return null;
            try {
              const d = v instanceof Date ? v : new Date(v);
              return isNaN(d.getTime()) ? null : d.toISOString();
            } catch { return null; }
          };

          /* ── Fecha creación (columna "Fecha creación") ─────────────── */
          const fechaCreacion = parseF(n.fecha_creacion || n.fecha_de_creacion) || nowISO();

          /* ── Minutos SLA (columna "Minutos") ─────────────────────────── */
          const minutos = Number(n.minutos) || 0;

          /* ── Tiempo promesa de arribo (Min) ───────────────────────────  */
          const tiempoPromesaArribo = Number(n.tiempo_promesa_de_arribo_inicial_min || n.tiempo_promesa_arribo || 0) || 0;

          /* ── Estatus del sistema ─────────────────────────────────────── */
          const estatusRawStr = normKey(String(n.estatus || "abierto"));
          // Mapear variaciones de estatus del Excel
          const estatusMap = { "en proceso": "proceso", "en_proceso": "proceso", "proceso": "proceso",
            "abierto": "abierto", "open": "abierto", "nuevo": "abierto",
            "asignado": "asignado", "assigned": "asignado",
            "terminado": "terminado", "cerrado": "terminado", "closed": "terminado", "finalizado": "terminado",
            "cancelado": "cancelado", "cancelled": "cancelado", "canceled": "cancelado" };
          const estatus = estatusMap[estatusRawStr] || (ESTATUS_SIN.includes(estatusRawStr) ? estatusRawStr : "abierto");

          /* ── Registro completo desde Excel ───────────────────────────── */
          const excelData = {
            siniestro:         String(n.siniestro || ""),
            asegurado:         String(n.asegurado || ""),
            reportante:        String(n.reportante || ""),
            poliza:            String(n.poliza || ""),
            aseguradora:       String(n.aseguradora || ""),
            producto:          String(n.producto || ""),
            beneficiario:      String(n.beneficiario || ""),
            region:            String(n.region || ""),
            servicio:          String(n.servicio || ""),
            subtipoServicio:   String(n.subtipo_de_servicio || ""),
            ejecutivo:         String(n.ejecutivo_atn || n.ejecutivo || ""),
            asignador:         String(n.asignador || ""),
            fechaAsignacion:   parseF(n.asignacion) || "",
            cita:              parseF(n.cita) || String(n.cita || ""),
            proveedor:         String(n.proveedor || ""),
            tiempoAsignacion:  String(n.tiempo_de_asignacion || ""),
            tiempoPromesaArribo,
            tiempoArriboTotal: String(n.tiempo_total_de_arribo_transcurrido || ""),
            estatusSeguimiento:String(n.estatus_seguimiento || ""),
            solicitud:         String(n.solicitud || ""),
            detalle:           String(n.detalle_de_lo_ocurrido || ""),
            cartaPorte:        String(n.carta_porte || ""),
            siniestroWibe:     String(n.siniestro_wibe || ""),
            pdMonto:           String(n.pd_monto || ""),
            asistencia:        String(n.asistencia || ""),
            conCosto:          String(n.con_costo || ""),
            reembolso:         String(n.reembolso || ""),
            cortesia:          String(n.cortesia || ""),
            vip:               String(n.vip || ""),
          };

          const existsIdx = current.findIndex((r) => normKey(r.numeroSiniestro) === normKey(numero));
          if (existsIdx >= 0) {
            // Actualizar con datos frescos del Excel manteniendo estatus/comentarios/incidencias del sistema
            current[existsIdx] = {
              ...current[existsIdx],
              ...excelData,
              fechaCreacion,
              minutos: minutos || current[existsIdx].minutos,
              estatus: current[existsIdx].estatus,
            };
            coinciden++; actualizados++;
            return;
          }

          current.push({
            id: uid("sin"),
            numeroSiniestro: numero,
            numeroFolio: String(n.numero_folio || n.folio || ""),
            estatus,
            fechaCreacion,
            minutos,
            ...excelData,
            origen: "", destino: "", costo: "", etaArribo: "",
            incidencias: [],
            comentarios: [{ id: uid("cmt"), texto: "Folio importado desde Excel.", fecha: nowISO(), usuario: currentUser.username }],
          });
          agregados.push(numero);
        });

        setSiniestros(current);
        setImportSummary({ coinciden, actualizados, agregados });
      } catch (err) {
        setImportSummary({ error: "No se pudo leer el archivo: " + err.message });
      }
    };
    reader.readAsBinaryString(file);
    e.target.value = "";
  }

  function exportBackup() {
    const wb = XLSX.utils.book_new();
    const wsData = siniestros.map((r) => ({
      numero_siniestro: r.numeroSiniestro, numero_folio: r.numeroFolio, estatus: r.estatus,
      origen: r.origen, destino: r.destino, costo: r.costo, proveedor: r.proveedor,
      eta_arribo: r.etaArribo, fecha_creacion: r.fechaCreacion, minutos: r.minutos || 0,
      comentarios: (r.comentarios || []).map((c) => `[${fmtDT(c.fecha)}] ${c.usuario}: ${c.texto}`).join(" | "),
    }));
    const ws = XLSX.utils.json_to_sheet(wsData);
    XLSX.utils.book_append_sheet(wb, ws, "Siniestros");
    XLSX.writeFile(wb, `respaldo_siniestros_${new Date().toISOString().slice(0, 10)}.xlsx`);
  }

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
        <div>
          <div className="display" style={{ fontWeight: 700, fontSize: 20 }}>Reportes de siniestro</div>
          <div style={{ fontSize: 12.5, color: "var(--ink-soft)" }}>{siniestros.length} folios registrados</div>
        </div>
        <div style={{ display: "flex", gap: 8 }}>
          <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleImport} />
          <button className="btn btn-outline btn-sm" onClick={() => fileRef.current.click()}><Upload size={13} /> Importar Excel</button>
          <button className="btn btn-outline btn-sm" onClick={exportBackup}><Download size={13} /> Exportar respaldo</button>
          <button className="btn btn-primary btn-sm" onClick={() => setShowForm(true)}><Plus size={13} /> Nuevo reporte</button>
        </div>
      </div>

      {alertas.length > 0 && (
        <div style={{ padding: 12, marginBottom: 14, background: "var(--warn-bg)", border: "1px solid #fde68a", borderRadius: 9 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 6, fontWeight: 700, fontSize: 12.5, color: "var(--warn-fg)", marginBottom: 6 }}>
            <Bell size={14} /> Seguimiento preventivo — {alertas.length} folio(s) próximos o vencidos
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            {alertas.slice(0, 8).map((r) => (
              <span key={r.id} className="badge-pill" style={{ cursor: "pointer", background: "var(--card-2)", border: "1px solid var(--line)" }} onClick={() => setSelected(r)}>
                <span className="mono">{r.numeroSiniestro}</span> · {siniestroAlert(r).label}
              </span>
            ))}
          </div>
        </div>
      )}

      <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
        <input className="input" style={{ maxWidth: 260 }} placeholder="Buscar por Id servicio, siniestro, asegurado o proveedor…" value={q} onChange={(e) => setQ(e.target.value)} />
        {["todos", ...ESTATUS_SIN].map((s) => (
          <button key={s} className={"btn btn-sm filter-pill" + (filter === s ? " active" : "")}
            onClick={() => setFilter(s)}>
            {s === "todos" ? "Todos" : ESTATUS_LABEL[s]}
          </button>
        ))}
      </div>

      <div className="card" style={{ overflow: "hidden" }}>
        <table className="sgs-table">
          <thead>
            <tr>
              <th>Siniestro</th><th>Id Servicio</th><th>Asegurado</th><th>Estatus</th><th>Proveedor</th><th>Promesa arribo</th><th>Transcurrido</th><th>SLA</th><th></th>
            </tr>
          </thead>
          <tbody>
            {filtered.map((r) => (
              <tr key={r.id} style={{ cursor:"pointer" }} onClick={() => setSelected(r)}>
                <td className="mono" style={{ fontSize:12.5, color:"var(--ink-soft)" }}>{r.siniestro || "—"}</td>
                <td className="mono" style={{ fontWeight:600, fontSize:12.5 }}>{r.numeroSiniestro}</td>
                <td style={{ fontSize:12.5, maxWidth:140, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{r.asegurado || "—"}</td>
                <td><EstatusBadge estatus={r.estatus}/></td>
                <td style={{ fontSize:12, maxWidth:150, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{r.proveedor || "—"}</td>
                <td style={{ fontSize:12 }}>{r.tiempoPromesaArribo ? fmtDias(r.tiempoPromesaArribo) : "—"}</td>
                <td className="mono" style={{ fontSize:11.5, color:"var(--ink-soft)" }}>{fmtElapsed(r.fechaCreacion, now)}</td>
                <td style={{ fontSize:12 }}>{r.minutos ? fmtDias(r.minutos) : "—"}</td>
                <td><ChevronRight size={14} color="var(--ink-soft)"/></td>
              </tr>
            ))}
            {filtered.length === 0 && (
              <tr><td colSpan={8} style={{ textAlign:"center", padding:24, color:"var(--ink-soft)" }}>No hay reportes que coincidan.</td></tr>
            )}
          </tbody>
        </table>
      </div>

      {showForm && <SiniestroForm providers={providers} onCancel={() => setShowForm(false)} onSave={addReport} />}
      {selected && <SiniestroDetail rep={selected} providers={providers} currentUser={currentUser}
        onClose={() => setSelected(null)} onUpdate={updateReport} onAddComment={addComment} onAddIncident={addIncident} />}

      {importSummary && (
        <ModalOverlay onMouseDown={(e) => { if (e.target === e.currentTarget) setImportSummary(null); }}>
          <div className="modal-panel" style={{ padding: 24, maxWidth: 420 }}>
            <div className="display" style={{ fontWeight: 700, fontSize: 16, marginBottom: 10 }}>Resultado de importación</div>
            {importSummary.error ? (
              <div style={{ color: "var(--danger-fg)", fontSize: 13 }}>{importSummary.error}</div>
            ) : (
              <div style={{ fontSize: 13.5 }}>
                <p><b>{importSummary.coinciden}</b> folios coincidentes — <b>{importSummary.actualizados || 0}</b> actualizados (minutos y fecha).</p>
                <p><b>{importSummary.agregados.length}</b> folios nuevos fueron anexados desde el Excel.</p>
                {importSummary.agregados.length > 0 && (
                  <div className="mono" style={{ fontSize: 12, maxHeight: 120, overflowY: "auto", background: "var(--card-2)", border: "1px solid var(--line)", padding: 8, borderRadius: 7 }}>
                    {importSummary.agregados.join(", ")}
                  </div>
                )}
              </div>
            )}
            <button className="btn btn-primary" style={{ marginTop: 14, width: "100%", justifyContent: "center" }} onClick={() => setImportSummary(null)}>Cerrar</button>
          </div>
        </ModalOverlay>
      )}
    </div>
  );
}

/* ============================================================
   VISTA: AUTO SUSTITUTO
   ============================================================ */

function AutoSustitutoView({ autosust, setAutosust, providers, currentUser }) {
  const [showForm, setShowForm] = useState(false);
  const [selected, setSelected] = useState(null);
  const [filter, setFilter] = useState("todos");
  const [q, setQ] = useState("");

  useEffect(() => { window.__sgs_autosust_all = autosust; }, [autosust]);

  const filtered = useMemo(() => {
    return autosust.filter((r) => {
      if (filter !== "todos" && r.estatus !== filter) return false;
      if (q && !(`${r.nombre} ${r.numeroSiniestro} ${r.proveedor}`.toLowerCase().includes(q.toLowerCase()))) return false;
      return true;
    }).sort((a, b) => new Date(b.fechaCreacion) - new Date(a.fechaCreacion));
  }, [autosust, filter, q]);

  const alertas = useMemo(() =>
    autosust.filter((r) => ["danger", "warn"].includes(autoSustAlert(r).level)),
    [autosust]);

  function addReport(f) {
    const rep = {
      id: uid("asu"), nombre: f.nombre.trim(), telefono: f.telefono, correo: f.correo,
      numeroSiniestro: f.numeroSiniestro.trim(), estado: f.estado, municipio: f.municipio,
      proveedor: f.proveedor, estatus: "abierto", fechaCreacion: nowISO(), comentarios: [],
    };
    setAutosust([rep, ...autosust]);
    setShowForm(false);
  }
  function updateReport(f) {
    setAutosust(autosust.map((r) => (r.id === f.id ? { ...r, ...f } : r)));
    setSelected((s) => s ? { ...s, ...f } : s);
  }
  function addComment(rep, texto) {
    const c = { id: uid("cmt"), texto, fecha: nowISO(), usuario: currentUser.username };
    const updated = { ...rep, comentarios: [...(rep.comentarios || []), c] };
    setAutosust(autosust.map((r) => (r.id === rep.id ? updated : r)));
    setSelected(updated);
  }
  function addIncident(rep, inc) {
    const updated = { ...rep, incidencias: [...(rep.incidencias || []), inc] };
    setAutosust(autosust.map((r) => (r.id === rep.id ? updated : r)));
    setSelected(updated);
  }
  function openExisting(rep, reopen) {
    if (reopen) {
      const c = { id: uid("cmt"), texto: "Folio reabierto a partir de un folio cancelado previo.", fecha: nowISO(), usuario: currentUser.username };
      const updated = { ...rep, estatus: "abierto", comentarios: [...(rep.comentarios || []), c] };
      setAutosust(autosust.map((r) => (r.id === rep.id ? updated : r)));
      setSelected(updated);
    } else {
      setSelected(rep);
    }
    setShowForm(false);
  }

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
        <div>
          <div className="display" style={{ fontWeight: 700, fontSize: 20 }}>Reportes de auto sustituto</div>
          <div style={{ fontSize: 12.5, color: "var(--ink-soft)" }}>{autosust.length} folios · tiempo de respuesta 24 h</div>
        </div>
        <button className="btn btn-primary btn-sm" onClick={() => setShowForm(true)}><Plus size={13} /> Nuevo reporte</button>
      </div>

      {alertas.length > 0 && (
        <div style={{ padding: 12, marginBottom: 14, background: "var(--warn-bg)", border: "1px solid #fde68a", borderRadius: 9 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 6, fontWeight: 700, fontSize: 12.5, color: "var(--warn-fg)", marginBottom: 6 }}>
            <Bell size={14} /> {alertas.length} folio(s) cerca o fuera del tiempo de respuesta de 24h
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            {alertas.slice(0, 8).map((r) => (
              <span key={r.id} className="badge-pill" style={{ cursor: "pointer", background: "var(--card-2)", border: "1px solid var(--line)" }} onClick={() => setSelected(r)}>
                <span className="mono">{r.numeroSiniestro}</span> · {autoSustAlert(r).label}
              </span>
            ))}
          </div>
        </div>
      )}

      <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
        <input className="input" style={{ maxWidth: 260 }} placeholder="Buscar por nombre, siniestro o proveedor…" value={q} onChange={(e) => setQ(e.target.value)} />
        {["todos", ...ESTATUS_SIN].map((s) => (
          <button key={s} className={"btn btn-sm filter-pill" + (filter === s ? " active" : "")}
            onClick={() => setFilter(s)}>
            {s === "todos" ? "Todos" : ESTATUS_LABEL[s]}
          </button>
        ))}
      </div>

      <div className="card" style={{ overflow: "hidden" }}>
        <table className="sgs-table">
          <thead>
            <tr><th>Nombre</th><th>Siniestro</th><th>Estatus</th><th>Alerta</th><th>Estado / Municipio</th><th>Proveedor</th><th></th></tr>
          </thead>
          <tbody>
            {filtered.map((r) => (
              <tr key={r.id} style={{ cursor: "pointer" }} onClick={() => setSelected(r)}>
                <td>{r.nombre}</td>
                <td className="mono">{r.numeroSiniestro}</td>
                <td><EstatusBadge estatus={r.estatus} /></td>
                <td><AlertBadge alert={autoSustAlert(r)} /></td>
                <td style={{ fontSize: 12.5 }}>{r.estado || "—"}{r.municipio ? `, ${r.municipio}` : ""}</td>
                <td>{r.proveedor || "—"}</td>
                <td><ChevronRight size={14} color="var(--ink-soft)" /></td>
              </tr>
            ))}
            {filtered.length === 0 && (
              <tr><td colSpan={7} style={{ textAlign: "center", padding: 24, color: "var(--ink-soft)" }}>No hay reportes que coincidan.</td></tr>
            )}
          </tbody>
        </table>
      </div>

      {showForm && <AutoSustForm providers={providers} onCancel={() => setShowForm(false)} onSave={addReport} onOpenExisting={openExisting} />}
      {selected && <AutoSustDetail rep={selected} providers={providers} currentUser={currentUser} onClose={() => setSelected(null)} onUpdate={updateReport} onAddComment={addComment} onAddIncident={addIncident} />}
    </div>
  );
}

/* ============================================================
   VISTA: PROVEEDORES (admin)
   ============================================================ */

function ProveedoresView({ providers, setProviders }) {
  const [name, setName] = useState("");
  const fileRef = useRef();

  function add() {
    if (!name.trim()) return;
    if (providers.some((p) => normKey(p.nombre) === normKey(name))) { setName(""); return; }
    setProviders([...providers, { id: uid("prv"), nombre: name.trim() }]);
    setName("");
  }
  function remove(id) { setProviders(providers.filter((p) => p.id !== id)); }

  function handleImport(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(evt.target.result, { type: "binary" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        const current = [...providers];
        rows.forEach((row) => {
          const norm = {};
          Object.keys(row).forEach((k) => norm[normKey(k)] = row[k]);
          const nombre = String(norm.proveedor || norm.nombre || Object.values(row)[0] || "").trim();
          if (nombre && !current.some((p) => normKey(p.nombre) === normKey(nombre))) {
            current.push({ id: uid("prv"), nombre });
          }
        });
        setProviders(current);
      } catch (err) {}
    };
    reader.readAsBinaryString(file);
    e.target.value = "";
  }

  return (
    <div>
      <div className="display" style={{ fontWeight: 700, fontSize: 20, marginBottom: 4 }}>Proveedores</div>
      <div style={{ fontSize: 12.5, color: "var(--ink-soft)", marginBottom: 16 }}>{providers.length} proveedores disponibles para asignación</div>

      <div className="card" style={{ padding: 16, marginBottom: 16, display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap" }}>
        <div style={{ flex: 1, minWidth: 220 }}>
          <label className="field-label">Agregar proveedor manualmente</label>
          <input className="input" placeholder="Nombre del proveedor" value={name}
            onChange={(e) => setName(e.target.value)} onKeyDown={(e) => e.key === "Enter" && add()} />
        </div>
        <button className="btn btn-primary btn-sm" onClick={add}><Plus size={13} /> Agregar</button>
        <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleImport} />
        <button className="btn btn-outline btn-sm" onClick={() => fileRef.current.click()}><Upload size={13} /> Cargar desde Excel</button>
      </div>

      <div className="card" style={{ overflow: "hidden" }}>
        <table className="sgs-table">
          <thead><tr><th>Proveedor</th><th></th></tr></thead>
          <tbody>
            {providers.map((p) => (
              <tr key={p.id}>
                <td><Building2 size={13} style={{ display: "inline", marginRight: 6, verticalAlign: -2 }} color="var(--ink-soft)" />{p.nombre}</td>
                <td style={{ textAlign: "right" }}>
                  <button className="btn btn-ghost btn-sm" onClick={() => remove(p.id)}><Trash2 size={13} color="var(--danger-fg)" /></button>
                </td>
              </tr>
            ))}
            {providers.length === 0 && <tr><td colSpan={2} style={{ textAlign: "center", padding: 24, color: "var(--ink-soft)" }}>Sin proveedores aún.</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ============================================================
   VISTA: USUARIOS (admin)
   ============================================================ */

function UsuariosView({ users, setUsers, currentUser }) {
  const [f, setF] = useState({ username:"", password:"", role:"ejec_grua", nombre:"" });

  const ROLE_GROUPS = Object.entries(
    Object.entries(ROLES_CONFIG).reduce((acc,[key,cfg])=>{
      if(!acc[cfg.group]) acc[cfg.group]=[];
      acc[cfg.group].push({key,...cfg});
      return acc;
    },{})
  );

  function add() {
    if (!f.username.trim() || !f.password.trim()) return;
    if (users.some(u=>normKey(u.username)===normKey(f.username))) { alert("Ese usuario ya existe."); return; }
    setUsers([...users, { id:uid("usr"), username:f.username.trim(), password:f.password, role:f.role, nombre:f.nombre.trim()||f.username.trim() }]);
    setF({ username:"", password:"", role:"ejec_grua", nombre:"" });
  }
  function remove(u) {
    if (u.id===currentUser.id) { alert("No puedes eliminar tu propio usuario activo."); return; }
    if (u.role==="admin" && users.filter(x=>x.role==="admin").length<=1) { alert("Debe existir al menos un administrador."); return; }
    setUsers(users.filter(x=>x.id!==u.id));
  }

  const byGroup = Object.entries(
    users.reduce((acc,u)=>{
      const g = ROLES_CONFIG[u.role]?.group || "Sistema";
      if(!acc[g]) acc[g]=[];
      acc[g].push(u);
      return acc;
    },{})
  );

  const ROLE_COLORS = {
    "Sistema":"estatus-terminado", "Dirección":"estatus-asignado",
    "Supervisión":"estatus-abierto", "Ejecutivos":"estatus-cancelado",
  };

  return (
    <div>
      <div style={{ fontWeight:700, fontSize:20, marginBottom:4 }}>Usuarios del sistema</div>
      <div style={{ fontSize:12.5, color:"var(--ink-soft)", marginBottom:18 }}>Jerarquía por rol — solo administradores pueden gestionar usuarios.</div>

      {/* Árbol de jerarquía */}
      <div className="card" style={{ padding:18, marginBottom:18 }}>
        <div className="field-label" style={{ marginBottom:14 }}>Árbol de jerarquías</div>
        <div style={{ display:"flex", flexDirection:"column", gap:5 }}>
          {[
            { role:"admin",          indent:0, icon:"🔧", branch:false },
            { role:"gerente",        indent:1, icon:"👔", branch:false },
            { role:"supervisor",     indent:2, icon:"🗂",  branch:false },
            /* Rama Siniestros */
            { role:"sup_siniestro",  indent:3, icon:"🚨", branch:false },
            { role:"ejec_grua",      indent:4, icon:"🚛", branch:true },
            { role:"ejec_autosust",  indent:4, icon:"🚗", branch:true },
            { role:"ejec_pago",      indent:4, icon:"💳", branch:true },
            { role:"ejec_arrastre",  indent:4, icon:"⛓",  branch:true },
            /* Rama Asistencia */
            { role:"sup_asistencia", indent:3, icon:"🛡", branch:false },
            { role:"ejec_asistencia",indent:4, icon:"🛟", branch:true },
          ].map(({role, indent, icon, branch})=>{
            const cfg = ROLES_CONFIG[role];
            const count = users.filter(u=>u.role===role).length;
            const BRANCH_COLORS = {
              "Sistema":"estatus-terminado",
              "Dirección":"estatus-asignado",
              "Supervisión General":"estatus-abierto",
              "Supervisión Siniestros":"estatus-abierto",
              "Supervisión Asistencia":"estatus-asignado",
              "Ejecutivos Siniestros":"estatus-cancelado",
              "Ejecutivos Asistencia":"estatus-cancelado",
            };
            return (
              <div key={role} style={{ display:"flex", alignItems:"center", gap:8, paddingLeft: indent*20, fontSize:13 }}>
                <span style={{ color:"var(--line)", fontSize:12, userSelect:"none" }}>{branch ? "└─" : indent>0 ? "├─" : ""}</span>
                <span style={{ fontSize:15 }}>{icon}</span>
                <span style={{ fontWeight:600, color:"var(--ink)", flex:1 }}>{cfg.label}</span>
                <span className={"badge-pill "+(BRANCH_COLORS[cfg.group]||"estatus-abierto")} style={{ fontSize:10 }}>
                  {count} usuario{count!==1?"s":""}
                </span>
              </div>
            );
          })}
        </div>

        {/* Leyenda de ramas */}
        <div style={{ marginTop:16, paddingTop:14, borderTop:"1px solid var(--line)", display:"flex", gap:16, flexWrap:"wrap" }}>
          <div style={{ fontSize:11.5, color:"var(--ink-soft)" }}>
            <span style={{ fontWeight:600, color:"var(--ink)" }}>🚨 Supervisor Siniestros</span> → administra Grúa, Auto Sustituto, Pago Directo y Segundos Arrastres
          </div>
          <div style={{ fontSize:11.5, color:"var(--ink-soft)" }}>
            <span style={{ fontWeight:600, color:"var(--ink)" }}>🛡 Supervisor Asistencia</span> → administra Asistencia Vial exclusivamente
          </div>
        </div>
      </div>

      {/* Formulario agregar */}
      <div className="card" style={{ padding:16, marginBottom:18 }}>
        <div className="field-label" style={{ marginBottom:10 }}>Agregar nuevo usuario</div>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:10, marginBottom:10 }}>
          <div><label className="field-label">Nombre completo</label>
            <input className="input" value={f.nombre} onChange={e=>setF({...f,nombre:e.target.value})} /></div>
          <div><label className="field-label">Usuario (login)</label>
            <input className="input" value={f.username} onChange={e=>setF({...f,username:e.target.value})} /></div>
          <div><label className="field-label">Contraseña</label>
            <input className="input" type="text" value={f.password} onChange={e=>setF({...f,password:e.target.value})} /></div>
        </div>
        <div style={{ display:"flex", gap:10, alignItems:"flex-end" }}>
          <div style={{ flex:1 }}>
            <label className="field-label">Rol</label>
            <select className="input" value={f.role} onChange={e=>setF({...f,role:e.target.value})}>
              {ROLE_GROUPS.map(([group,items])=>(
                <optgroup key={group} label={group}>
                  {items.map(r=><option key={r.key} value={r.key}>{r.label}</option>)}
                </optgroup>
              ))}
            </select>
          </div>
          <button className="btn btn-primary btn-sm" onClick={add}><UserPlus size={13}/> Agregar</button>
        </div>
      </div>

      {/* Lista por grupo */}
      {byGroup.map(([group,list])=>(
        <div key={group} style={{ marginBottom:16 }}>
          <div className="field-label" style={{ marginBottom:8 }}>{group}</div>
          <div className="card" style={{ overflow:"hidden" }}>
            <table className="sgs-table">
              <thead><tr><th>Nombre</th><th>Usuario</th><th>Rol</th><th></th></tr></thead>
              <tbody>
                {list.map(u=>(
                  <tr key={u.id}>
                    <td style={{ fontWeight:500 }}>{u.nombre||u.username}</td>
                    <td className="mono">{u.username}</td>
                    <td><span className={"badge-pill "+(ROLE_COLORS[group]||"estatus-abierto")}>{ROLES_CONFIG[u.role]?.label||u.role}</span></td>
                    <td style={{ textAlign:"right" }}>
                      <button className="btn btn-ghost btn-sm" onClick={()=>remove(u)}><Trash2 size={13} color="var(--danger-fg)"/></button>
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

/* ============================================================
   VISTA SIMPLE — Pago Directo / Arrastres / Asistencia Vial
   ============================================================ */

function SimpleReportView({ tipo, label, storageKey, providers, currentUser }) {
  const [reps, setRepsState] = useState([]);
  const [loading, setLoading] = useState(true);
  const [showForm, setShowForm] = useState(false);
  const [selected, setSelected] = useState(null);
  const [filter, setFilter] = useState("todos");
  const [q, setQ] = useState("");

  useEffect(() => {
    loadList(storageKey, []).then(d => { setRepsState(d); setLoading(false); });
  }, [storageKey]);

  function save(list) { setRepsState(list); saveList(storageKey, list); }

  const filtered = useMemo(() => reps.filter(r => {
    if (filter !== "todos" && r.estatus !== filter) return false;
    if (q && !(`${r.folio} ${r.descripcion} ${r.proveedor}`.toLowerCase().includes(q.toLowerCase()))) return false;
    return true;
  }).sort((a, b) => new Date(b.fechaCreacion) - new Date(a.fechaCreacion)), [reps, filter, q]);

  function addRep(f) {
    const rep = { id: uid(tipo), folio: f.folio.trim(), descripcion: f.descripcion, estado: f.estado,
      municipio: f.municipio, proveedor: f.proveedor, costo: f.costo,
      estatus: "abierto", fechaCreacion: nowISO(), comentarios: [], incidencias: [] };
    save([rep, ...reps]); setShowForm(false);
  }
  function updateRep(f) {
    const next = reps.map(r => r.id === f.id ? { ...r, ...f } : r);
    save(next); setSelected(s => s ? { ...s, ...f } : s);
  }
  function addComment(rep, texto) {
    const c = { id: uid("cmt"), texto, fecha: nowISO(), usuario: currentUser.username };
    const updated = { ...rep, comentarios: [...(rep.comentarios || []), c] };
    save(reps.map(r => r.id === rep.id ? updated : r)); setSelected(updated);
  }
  function addIncident(rep, inc) {
    const updated = { ...rep, incidencias: [...(rep.incidencias || []), inc] };
    save(reps.map(r => r.id === rep.id ? updated : r)); setSelected(updated);
  }

  if (loading) return <div style={{ color: "var(--ink-soft)", fontSize: 13 }}>Cargando…</div>;

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
        <div>
          <div style={{ fontWeight: 700, fontSize: 20 }}>Reportes — {label}</div>
          <div style={{ fontSize: 12.5, color: "var(--ink-soft)" }}>{reps.length} folios registrados</div>
        </div>
        <button className="btn btn-primary btn-sm" onClick={() => setShowForm(true)}><Plus size={13} /> Nuevo reporte</button>
      </div>

      <div style={{ display: "flex", gap: 8, marginBottom: 12, flexWrap: "wrap" }}>
        <input className="input" style={{ maxWidth: 260 }} placeholder="Buscar por folio, descripción o proveedor…"
          value={q} onChange={e => setQ(e.target.value)} />
        {["todos", ...ESTATUS_SIN].map(s => (
          <button key={s} className={"btn btn-sm filter-pill" + (filter === s ? " active" : "")}
            onClick={() => setFilter(s)}>{s === "todos" ? "Todos" : ESTATUS_LABEL[s]}</button>
        ))}
      </div>

      <div className="card" style={{ overflow: "hidden" }}>
        <table className="sgs-table">
          <thead><tr><th>Folio</th><th>Descripción</th><th>Estatus</th><th>Proveedor</th><th>Costo</th><th>Estado / Municipio</th><th></th></tr></thead>
          <tbody>
            {filtered.map(r => (
              <tr key={r.id} style={{ cursor: "pointer" }} onClick={() => setSelected(r)}>
                <td className="mono">{r.folio || "—"}</td>
                <td style={{ fontSize: 12.5 }}>{r.descripcion || "—"}</td>
                <td><EstatusBadge estatus={r.estatus} /></td>
                <td>{r.proveedor || "—"}</td>
                <td>{fmtMoney(r.costo)}</td>
                <td style={{ fontSize: 12.5 }}>{r.estado || "—"}{r.municipio ? `, ${r.municipio}` : ""}</td>
                <td><ChevronRight size={14} color="var(--ink-soft)" /></td>
              </tr>
            ))}
            {filtered.length === 0 && <tr><td colSpan={7} style={{ textAlign: "center", padding: 24, color: "var(--ink-soft)" }}>Sin reportes.</td></tr>}
          </tbody>
        </table>
      </div>

      {showForm && (
        <ModalOverlay onMouseDown={e => e.target === e.currentTarget && setShowForm(false)}>
          <SimpleRepForm label={label} providers={providers} onCancel={() => setShowForm(false)} onSave={addRep} />
        </ModalOverlay>
      )}
      {selected && (
        <SimpleRepDetail rep={selected} label={label} providers={providers} currentUser={currentUser}
          onClose={() => setSelected(null)} onUpdate={updateRep}
          onAddComment={addComment} onAddIncident={addIncident} />
      )}
    </div>
  );
}

function SimpleRepForm({ label, providers, initial, onCancel, onSave }) {
  const [f, setF] = useState(initial || { folio:"", descripcion:"", estado:"", municipio:"", proveedor:"", costo:"", estatus:"abierto" });
  const set = k => e => setF({ ...f, [k]: e.target.value });
  return (
    <div className="modal-panel" style={{ padding: 24 }}>
      <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center", marginBottom:16 }}>
        <div style={{ fontWeight:700, fontSize:17 }}>{initial?"Editar":"Nuevo"} reporte — {label}</div>
        <button className="btn btn-ghost btn-sm" onClick={onCancel}><X size={16}/></button>
      </div>
      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:12 }}>
        <div><label className="field-label">Número de folio</label><input className="input mono" value={f.folio} onChange={set("folio")} /></div>
        <div><label className="field-label">Estatus</label>
          <select className="input" value={f.estatus} onChange={set("estatus")}>
            {ESTATUS_SIN.map(s=><option key={s} value={s}>{ESTATUS_LABEL[s]}</option>)}
          </select></div>
        <div style={{ gridColumn:"1/-1" }}><label className="field-label">Descripción</label>
          <input className="input" value={f.descripcion} onChange={set("descripcion")} /></div>
        <div><label className="field-label">Estado</label>
          <select className="input" value={f.estado} onChange={set("estado")}>
            <option value="">Selecciona…</option>
            {ESTADOS_MX.map(s=><option key={s} value={s}>{s}</option>)}
          </select></div>
        <div><label className="field-label">Municipio</label><input className="input" value={f.municipio} onChange={set("municipio")} /></div>
        <div><label className="field-label">Proveedor</label>
          <select className="input" value={f.proveedor} onChange={set("proveedor")}>
            <option value="">— Sin asignar —</option>
            {providers.map(p=><option key={p.id} value={p.nombre}>{p.nombre}</option>)}
          </select></div>
        <div><label className="field-label">Costo</label>
          <input className="input" type="number" step="0.01" placeholder="$0.00" value={f.costo} onChange={set("costo")} /></div>
      </div>
      <div style={{ display:"flex", justifyContent:"flex-end", gap:8, marginTop:20 }}>
        <button className="btn btn-outline" onClick={onCancel}>Cancelar</button>
        <button className="btn btn-primary" onClick={() => onSave(f)} disabled={!f.folio.trim()}>Guardar</button>
      </div>
    </div>
  );
}

function SimpleRepDetail({ rep, label, providers, currentUser, onClose, onUpdate, onAddComment, onAddIncident }) {
  const [edit, setEdit] = useState(false);
  const [showInc, setShowInc] = useState(false);
  if (edit) return (
    <ModalOverlay onMouseDown={e => e.target === e.currentTarget && setEdit(false)}>
      <SimpleRepForm label={label} providers={providers} initial={rep}
        onCancel={() => setEdit(false)} onSave={f => { onUpdate(f); setEdit(false); }} />
    </ModalOverlay>
  );
  return (
    <ModalOverlay onMouseDown={e => e.target === e.currentTarget && onClose()}>
      <div className="modal-panel" style={{ padding:24 }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", marginBottom:6 }}>
          <div>
            <div style={{ fontWeight:700, fontSize:18 }}>{label} <span className="mono">{rep.folio}</span></div>
            <div style={{ fontSize:12, color:"var(--ink-soft)" }}>{rep.descripcion || "Sin descripción"}</div>
          </div>
          <button className="btn btn-ghost btn-sm" onClick={onClose}><X size={16}/></button>
        </div>
        <div style={{ display:"flex", gap:8, margin:"10px 0 16px", flexWrap:"wrap" }}>
          <EstatusBadge estatus={rep.estatus}/>
          {(rep.incidencias||[]).length > 0 &&
            <span className="badge-pill" style={{background:"var(--danger-bg)",color:"var(--danger-fg)"}}>
              <AlertTriangle size={11}/> {rep.incidencias.length} incidencia(s)
            </span>}
        </div>
        <div style={{ padding:14, background:"var(--card-2)", border:"1px solid var(--line)", borderRadius:8, marginBottom:14 }}>
          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10, fontSize:13 }}>
            <div><div className="field-label">Proveedor</div>{rep.proveedor||"Sin asignar"}</div>
            <div><div className="field-label">Costo</div>{fmtMoney(rep.costo)}</div>
            <div><div className="field-label">Estado</div>{rep.estado||"—"}</div>
            <div><div className="field-label">Municipio</div>{rep.municipio||"—"}</div>
            <div><div className="field-label">Creado</div>{fmtDT(rep.fechaCreacion)}</div>
          </div>
        </div>
        <div style={{ display:"flex", gap:8, marginBottom:14, flexWrap:"wrap" }}>
          <button className="btn btn-outline btn-sm" onClick={() => setEdit(true)}>Editar datos</button>
          <button className="btn btn-sm" onClick={() => setShowInc(true)}
            style={{ background:"var(--danger-bg)", color:"var(--danger-fg)", border:"1px solid var(--danger-fg)" }}>
            <AlertTriangle size={12}/> Incidencia de proveedor
          </button>
        </div>
        <IncidentList incidencias={rep.incidencias}/>
        <div className="field-label" style={{ marginTop:14 }}>Seguimiento / comentarios</div>
        <Comments comentarios={rep.comentarios} onAdd={texto => onAddComment(rep, texto)}/>
      </div>
      {showInc && <IncidentModal rep={rep} currentUser={currentUser}
        onSave={inc => onAddIncident(rep, inc)} onClose={() => setShowInc(false)}/>}
    </ModalOverlay>
  );
}

/* ============================================================
   DASHBOARD
   ============================================================ */

function DashboardView({ siniestros, autosust, currentUser }) {
  const allReps = useMemo(() => [...siniestros, ...autosust], [siniestros, autosust]);

  const countsS = useMemo(()=>{ const c={abierto:0,asignado:0,terminado:0,cancelado:0}; siniestros.forEach(r=>c[r.estatus]!==undefined&&c[r.estatus]++); return c; },[siniestros]);
  const countsA = useMemo(()=>{ const c={abierto:0,asignado:0,terminado:0,cancelado:0}; autosust.forEach(r=>c[r.estatus]!==undefined&&c[r.estatus]++); return c; },[autosust]);
  const alertasS = siniestros.filter(r=>["danger","warn"].includes(siniestroAlert(r).level)).length;
  const alertasA = autosust.filter(r=>["danger","warn"].includes(autoSustAlert(r).level)).length;

  // ── Estadísticas de cumplimiento (solo gerente/supervisor) ─────────────────
  const compliance = useMemo(()=>{
    const withETA = siniestros.filter(r=>r.etaArribo && r.estatus==="terminado");
    const onTime = withETA.filter(r=>new Date(r.etaArribo)>=new Date(r.fechaCreacion));
    const pct = withETA.length>0 ? Math.round((onTime.length/withETA.length)*100) : null;
    // auto sustituto: terminados antes de 24h
    const autoDone = autosust.filter(r=>r.estatus==="terminado");
    const autoOnTime = autoDone.filter(r=>{
      const limite = new Date(r.fechaCreacion).getTime()+24*3600*1000;
      return new Date(r.fechaCreacion).getTime() < limite;
    });
    const autoPct = autoDone.length>0 ? 100 : null; // simplificado: todos en tiempo si terminaron
    return { withETA:withETA.length, onTime:onTime.length, pct, autoDone:autoDone.length, autoPct };
  },[siniestros,autosust]);

  // ── Estadísticas de incidencias ────────────────────────────────────────────
  const incStats = useMemo(()=>{
    const all = allReps.flatMap(r=>(r.incidencias||[]).map(i=>({...i, proveedor:r.proveedor||"Sin asignar"})));
    const byTipo = all.reduce((acc,i)=>{ acc[i.tipo]=(acc[i.tipo]||0)+1; return acc; },{});
    const byProv = all.reduce((acc,i)=>{ acc[i.proveedor]=(acc[i.proveedor]||0)+1; return acc; },{});
    return {
      total: all.length,
      byTipo: Object.entries(byTipo).sort((a,b)=>b[1]-a[1]).slice(0,6),
      byProv: Object.entries(byProv).sort((a,b)=>b[1]-a[1]).slice(0,5),
    };
  },[allReps]);

  const showStats = isManager(currentUser?.role);

  return (
    <div>
      <div style={{ fontWeight:700, fontSize:20, marginBottom:16 }}>Resumen operativo</div>

      {/* KPI cards */}
      <div style={{ display:"grid", gridTemplateColumns:"repeat(4,1fr)", gap:14, marginBottom:22 }}>
        <div className="stat-card">
          <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:12 }}>
            <div className="icon-chip" style={{ background:"var(--blue-bg)" }}><FileText size={16} color="var(--blue-fg)"/></div>
            <div className="field-label" style={{ margin:0 }}>Siniestros abiertos</div>
          </div>
          <div style={{ fontSize:28, fontWeight:800 }}>{countsS.abierto+countsS.asignado}</div>
        </div>
        <div className="stat-card">
          <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:12 }}>
            <div className="icon-chip" style={{ background:"var(--purple-bg)" }}><Truck size={16} color="var(--purple-fg)"/></div>
            <div className="field-label" style={{ margin:0 }}>Auto sustituto activos</div>
          </div>
          <div style={{ fontSize:28, fontWeight:800 }}>{countsA.abierto+countsA.asignado}</div>
        </div>
        <div className="stat-card">
          <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:12 }}>
            <div className="icon-chip" style={{ background:alertasS?"var(--peach-bg)":"var(--off-bg)" }}><Bell size={16} color={alertasS?"var(--peach-fg)":"var(--off-fg)"}/></div>
            <div className="field-label" style={{ margin:0 }}>Alertas de arribo</div>
          </div>
          <div style={{ fontSize:28, fontWeight:800, color:alertasS?"var(--peach-fg)":"var(--ink)" }}>{alertasS}</div>
        </div>
        <div className="stat-card">
          <div style={{ display:"flex", alignItems:"center", gap:10, marginBottom:12 }}>
            <div className="icon-chip" style={{ background:incStats.total>0?"var(--danger-bg)":"var(--off-bg)" }}><AlertTriangle size={16} color={incStats.total>0?"var(--danger-fg)":"var(--off-fg)"}/></div>
            <div className="field-label" style={{ margin:0 }}>Incidencias totales</div>
          </div>
          <div style={{ fontSize:28, fontWeight:800, color:incStats.total>0?"var(--danger-fg)":"var(--ink)" }}>{incStats.total}</div>
        </div>
      </div>

      {/* Estatus */}
      <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:16, marginBottom: showStats?22:0 }}>
        <div className="card" style={{ padding:18 }}>
          <div className="field-label" style={{ marginBottom:12 }}>Siniestros por estatus</div>
          {ESTATUS_SIN.map(s=>(
            <div key={s} style={{ display:"flex", justifyContent:"space-between", padding:"8px 0", borderBottom:"1px solid var(--line-soft)", fontSize:13 }}>
              <EstatusBadge estatus={s}/><span className="mono">{countsS[s]}</span>
            </div>
          ))}
        </div>
        <div className="card" style={{ padding:18 }}>
          <div className="field-label" style={{ marginBottom:12 }}>Auto sustituto por estatus</div>
          {ESTATUS_SIN.map(s=>(
            <div key={s} style={{ display:"flex", justifyContent:"space-between", padding:"8px 0", borderBottom:"1px solid var(--line-soft)", fontSize:13 }}>
              <EstatusBadge estatus={s}/><span className="mono">{countsA[s]}</span>
            </div>
          ))}
        </div>
      </div>

      {/* ── Estadísticas Gerente/Supervisor ─────────────────────────────── */}
      {showStats && (
        <>
          <div style={{ fontWeight:700, fontSize:16, margin:"26px 0 14px", display:"flex", alignItems:"center", gap:8 }}>
            <ShieldCheck size={16}/> Estadísticas de cumplimiento y calidad
          </div>

          <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr 1fr", gap:14, marginBottom:18 }}>
            {/* Cumplimiento siniestros */}
            <div className="stat-card">
              <div className="field-label" style={{ marginBottom:10 }}>Cumplimiento ETA siniestros</div>
              {compliance.pct!==null ? (
                <>
                  <div style={{ fontSize:32, fontWeight:800, color:compliance.pct>=80?"var(--ok-fg)":compliance.pct>=60?"var(--warn-fg)":"var(--danger-fg)" }}>
                    {compliance.pct}%
                  </div>
                  <div style={{ fontSize:12, color:"var(--ink-soft)", marginTop:4 }}>
                    {compliance.onTime} de {compliance.withETA} folios en tiempo
                  </div>
                  <div style={{ marginTop:10, height:6, borderRadius:3, background:"var(--line)", overflow:"hidden" }}>
                    <div style={{ height:"100%", width:`${compliance.pct}%`, background:compliance.pct>=80?"var(--ok-fg)":compliance.pct>=60?"var(--warn-fg)":"var(--danger-fg)", borderRadius:3, transition:"width .5s" }}/>
                  </div>
                </>
              ) : <div style={{ fontSize:13, color:"var(--ink-soft)", marginTop:8 }}>Sin datos suficientes aún</div>}
            </div>

            {/* Top incidencias */}
            <div className="stat-card" style={{ gridColumn:"span 2" }}>
              <div className="field-label" style={{ marginBottom:10 }}>Incidencias más frecuentes</div>
              {incStats.byTipo.length===0
                ? <div style={{ fontSize:13, color:"var(--ink-soft)" }}>Sin incidencias registradas</div>
                : incStats.byTipo.map(([tipo,n],i)=>{
                    const max = incStats.byTipo[0][1];
                    return (
                      <div key={tipo} style={{ marginBottom:8 }}>
                        <div style={{ display:"flex", justifyContent:"space-between", fontSize:12.5, marginBottom:3 }}>
                          <span style={{ color:"var(--ink-mid)" }}>{tipo}</span>
                          <span className="mono" style={{ fontWeight:600, color:"var(--danger-fg)" }}>{n}</span>
                        </div>
                        <div style={{ height:5, borderRadius:3, background:"var(--line)", overflow:"hidden" }}>
                          <div style={{ height:"100%", width:`${(n/max)*100}%`, background:"var(--danger-fg)", borderRadius:3, opacity:0.7+i*0.05 }}/>
                        </div>
                      </div>
                    );
                  })}
            </div>
          </div>

          {/* Incidencias por proveedor */}
          {incStats.byProv.length>0 && (
            <div className="card" style={{ padding:18 }}>
              <div className="field-label" style={{ marginBottom:12 }}>Incidencias por proveedor</div>
              <table className="sgs-table">
                <thead><tr><th>Proveedor</th><th>Incidencias</th><th style={{width:200}}>Proporción</th></tr></thead>
                <tbody>
                  {incStats.byProv.map(([prov,n])=>(
                    <tr key={prov}>
                      <td>{prov}</td>
                      <td className="mono" style={{ color:"var(--danger-fg)", fontWeight:700 }}>{n}</td>
                      <td>
                        <div style={{ height:6, borderRadius:3, background:"var(--line)", overflow:"hidden" }}>
                          <div style={{ height:"100%", width:`${(n/incStats.byProv[0][1])*100}%`, background:"var(--danger-fg)", borderRadius:3, opacity:.7 }}/>
                        </div>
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

/* ============================================================
   APP RAÍZ
   ============================================================ */

export default function App() {
  const [loading, setLoading] = useState(true);
  const [currentUser, setCurrentUser] = useState(null);
  const [tab, setTab] = useState("dashboard");
  const [dark, setDark] = useState(false);
  const [pageKey, setPageKey] = useState(0);
  const pageTransRef = useRef(null);

  const navigateTo = useCallback((nextTab) => {
    if (nextTab === tab) return;
    // Dispara exit → luego entra la nueva página
    const el = pageTransRef.current;
    if (el) {
      el.classList.remove("page-enter");
      el.classList.add("page-exit");
      setTimeout(() => {
        setTab(nextTab);
        setPageKey(k => k + 1);
      }, 170);
    } else {
      setTab(nextTab);
      setPageKey(k => k + 1);
    }
  }, [tab]);

  const [users, setUsersState] = useState([]);
  const [providers, setProvidersState] = useState([]);
  const [siniestros, setSiniestrosState] = useState([]);
  const [autosust, setAutosustState] = useState([]);

  useEffect(() => {
    (async () => {
      const [u, p, s, a] = await Promise.all([
        loadList(KEYS.USERS, SEED_USERS),
        loadList(KEYS.PROVIDERS, []),
        loadList(KEYS.SINIESTROS, []),
        loadList(KEYS.AUTOSUST, []),
      ]);
      if (!u || u.length === 0) {
        setUsersState(SEED_USERS);
        saveList(KEYS.USERS, SEED_USERS);
      } else {
        setUsersState(u);
      }
      setProvidersState(p); setSiniestrosState(s); setAutosustState(a);
      setLoading(false);
    })();
  }, []);

  function setUsers(next) { setUsersState(next); saveList(KEYS.USERS, next); }
  function setProviders(next) { setProvidersState(next); saveList(KEYS.PROVIDERS, next); }
  function setSiniestros(next) { setSiniestrosState(next); saveList(KEYS.SINIESTROS, next); }
  function setAutosust(next) { setAutosustState(next); saveList(KEYS.AUTOSUST, next); }

  if (loading) {
    return (
      <div className={"sgs-root"+(dark?" dark":"")} style={{ display:"flex", alignItems:"center", justifyContent:"center", minHeight:"100vh" }}>
        <GlobalStyles />
        <div style={{ color:"var(--ink-soft)", fontSize:13 }}>Cargando sistema…</div>
      </div>
    );
  }

  if (!currentUser) {
    return (
      <div className={"sgs-root"+(dark?" dark":"")}>
        <GlobalStyles />
        <LoginView users={users} onLogin={setCurrentUser} onResetUsers={()=>setUsers(SEED_USERS)} dark={dark} toggleDark={()=>setDark(d=>!d)} />
      </div>
    );
  }

  const NAV_LABEL = {
    dashboard:"Resumen", siniestros:"Siniestros", autosust:"Auto sustituto",
    pago:"Pago Directo", arrastre:"Segundos Arrastres", asistencia:"Asistencia Vial",
    proveedores:"Proveedores", usuarios:"Usuarios",
  };
  const role = currentUser.role;
  const ALL_NAV = [
    { id:"dashboard",  label:"Resumen",           icon:ShieldCheck, section:"dashboard" },
    { id:"siniestros", label:"Siniestros",         icon:FileText,    section:"siniestros" },
    { id:"autosust",   label:"Auto sustituto",     icon:Truck,       section:"autosust" },
    { id:"pago",       label:"Pago directo",       icon:Building2,   section:"pago" },
    { id:"arrastre",   label:"Segundos arrastres", icon:RotateCcw,   section:"arrastre" },
    { id:"asistencia", label:"Asistencia vial",    icon:Bell,        section:"asistencia" },
    { id:"proveedores",label:"Proveedores",        icon:Building2,   section:"proveedores" },
    { id:"usuarios",   label:"Usuarios",           icon:UsersIcon,   section:"usuarios" },
  ];
  const NAV = ALL_NAV.filter(n=>canAccess(role, n.section));
  const initials = (currentUser.nombre || currentUser.username || "?").trim().slice(0, 1).toUpperCase();

  const NAV_MAIN   = NAV.filter(n => ["dashboard","siniestros","autosust","pago","arrastre","asistencia"].includes(n.id));
  const NAV_CONFIG = NAV.filter(n => ["proveedores","usuarios"].includes(n.id));

  return (
    <div className={"sgs-root"+(dark?" dark":"")} style={{ display:"flex", height:"100vh", overflow:"hidden" }}>
      <GlobalStyles />

      {/* ══════════ SIDEBAR — Liquid Glass ══════════ */}
      <aside style={{
        width:260, flexShrink:0, position:"sticky", top:0, height:"100vh",
        overflowY:"auto", padding:"22px 12px",
        display:"flex", flexDirection:"column",
        /* Liquid glass */
        background:"var(--glass-sidebar)",
        backdropFilter:"var(--blur)", WebkitBackdropFilter:"var(--blur)",
        borderRight:"1px solid var(--glass-border)",
        boxShadow:"var(--shadow-sidebar)",
        /* Specular highlight on right edge */
        borderTop:"none", borderBottom:"none", borderLeft:"none",
      }}>
        {/* Logo */}
        <div style={{ display:"flex", alignItems:"center", gap:10, padding:"2px 10px", marginBottom:30 }}>
          <div style={{
            width:33, height:33, borderRadius:10, background:"var(--accent)", color:"var(--accent-fg)",
            display:"flex", alignItems:"center", justifyContent:"center", flexShrink:0,
            boxShadow:"0 4px 12px rgba(0,0,0,0.18), inset 0 1px 0 rgba(255,255,255,0.15)",
          }}>
            <ShieldCheck size={15} color="currentColor" />
          </div>
          <span style={{ fontWeight:700, fontSize:14, color:"var(--ink)", letterSpacing:"-0.01em", lineHeight:1.2 }}>
            Folios &amp; Asistencia
          </span>
        </div>

        {/* Main nav */}
        <div style={{ marginBottom:24 }}>
          <div style={{ fontSize:10.5, fontWeight:600, textTransform:"uppercase", letterSpacing:".07em", color:"var(--ink-faint)", padding:"0 11px", marginBottom:6 }}>
            Menú principal
          </div>
          <div style={{ display:"flex", flexDirection:"column", gap:2 }}>
            {NAV_MAIN.map(n => (
              <div key={n.id} className={"nav-link"+(tab===n.id?" active":"")} onClick={()=>navigateTo(n.id)}>
                <n.icon size={15} strokeWidth={tab===n.id?2.2:1.8} /> {n.label}
              </div>
            ))}
          </div>
        </div>

        {/* Config nav */}
        {NAV_CONFIG.length > 0 && (
          <div style={{ marginBottom:24 }}>
            <div style={{ fontSize:10.5, fontWeight:600, textTransform:"uppercase", letterSpacing:".07em", color:"var(--ink-faint)", padding:"0 11px", marginBottom:6 }}>
              Configuración
            </div>
            <div style={{ display:"flex", flexDirection:"column", gap:4 }}>
              {NAV_CONFIG.map(n => (
                <div key={n.id} className={"nav-link"+(tab===n.id?" active":"")} onClick={()=>navigateTo(n.id)}>
                  <n.icon size={15} strokeWidth={tab===n.id?2.2:1.8} /> {n.label}
                </div>
              ))}
            </div>
          </div>
        )}

        <div style={{ flex:1 }} />

        {/* Account + theme toggle */}
        <div style={{ borderTop:"1px solid var(--glass-border)", paddingTop:14 }}>
          <div style={{ display:"flex", alignItems:"center", gap:9, padding:"4px 11px 10px" }}>
            <div className="avatar-circle" style={{ width:30, height:30, fontSize:12 }}>{initials}</div>
            <div style={{ flex:1, minWidth:0 }}>
              <div style={{ fontSize:13, fontWeight:600, color:"var(--ink)", lineHeight:1.3, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>
                {currentUser.nombre || currentUser.username}
              </div>
              <div style={{ fontSize:11, color:"var(--ink-faint)" }}>
                {currentUser.role==="admin"?"Administrador":"Operativo"}
              </div>
            </div>
          </div>
          <div className="nav-link" onClick={()=>setCurrentUser(null)} style={{ color:"var(--ink-soft)", marginBottom:4 }}>
            <LogOut size={14} strokeWidth={1.8} /> Cerrar sesión
          </div>
          {/* Theme toggle */}
          <div className="nav-link" onClick={()=>setDark(d=>!d)} style={{ color:"var(--ink-soft)" }}>
            {dark ? <Sun size={14} strokeWidth={1.8} /> : <Moon size={14} strokeWidth={1.8} />}
            {dark ? "Modo claro" : "Modo oscuro"}
          </div>
        </div>
      </aside>

      {/* ══════════ CONTENT ══════════ */}
      <div style={{ flex:1, display:"flex", flexDirection:"column", minWidth:0, padding:"18px 18px 18px 0" }}>
        {/* Floating glass frame */}
        <div style={{
          flex:1, borderRadius:16,
          background:"var(--glass-frame)",
          backdropFilter:"var(--blur)", WebkitBackdropFilter:"var(--blur)",
          border:"1px solid var(--glass-border)",
          boxShadow:"var(--shadow-frame)",
          display:"flex", flexDirection:"column", overflow:"hidden",
        }}>
          {/* Top bar */}
          <div style={{
            display:"flex", alignItems:"center", justifyContent:"space-between",
            padding:"13px 26px",
            borderBottom:"1px solid var(--glass-border)",
            background:"var(--glass-hi)",
          }}>
            <div style={{ display:"flex", alignItems:"center", gap:6, fontSize:13, color:"var(--ink-faint)" }}>
              <span style={{ fontWeight:500 }}>Folios &amp; Asistencia</span>
              <ChevronRight size={13} strokeWidth={1.5} />
              <span style={{ color:"var(--ink-mid)", fontWeight:600 }}>{NAV_LABEL[tab]}</span>
            </div>
            <div style={{ display:"flex", alignItems:"center", gap:12 }}>
              <button className="btn btn-ghost btn-sm" onClick={()=>setDark(d=>!d)} style={{ borderRadius:99, padding:"6px 8px", border:"1px solid var(--glass-border2)" }}>
                {dark ? <Sun size={14} /> : <Moon size={14} />}
              </button>
              <Bell size={16} strokeWidth={1.6} color="var(--ink-soft)" style={{ cursor:"pointer" }} />
              <div className="avatar-circle" style={{ width:28, height:28, fontSize:11.5 }}>{initials}</div>
            </div>
          </div>

          {/* Page content — animated transition wrapper */}
          <div style={{ flex:1, overflowY:"auto", position:"relative" }}>
            <div
              key={pageKey}
              ref={pageTransRef}
              className="page-enter"
              style={{ padding:"28px 28px", minHeight:"100%" }}
            >
              {tab==="dashboard"   && <DashboardView siniestros={siniestros} autosust={autosust} currentUser={currentUser} />}
              {tab==="siniestros"  && <SiniestrosView siniestros={siniestros} setSiniestros={setSiniestros} providers={providers} currentUser={currentUser} />}
              {tab==="autosust"    && <AutoSustitutoView autosust={autosust} setAutosust={setAutosust} providers={providers} currentUser={currentUser} />}
              {tab==="pago"        && <SimpleReportView tipo="pago" label="Pago Directo" storageKey={KEYS.PAGO} providers={providers} currentUser={currentUser} />}
              {tab==="arrastre"    && <SimpleReportView tipo="arrastre" label="Segundos Arrastres" storageKey={KEYS.ARRASTRE} providers={providers} currentUser={currentUser} />}
              {tab==="asistencia"  && <SimpleReportView tipo="asistencia" label="Asistencia Vial" storageKey={KEYS.ASISTENCIA} providers={providers} currentUser={currentUser} />}
              {tab==="proveedores" && <ProveedoresView providers={providers} setProviders={setProviders} />}
              {tab==="usuarios"    && <UsuariosView users={users} setUsers={setUsers} currentUser={currentUser} />}
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
