import { createClient } from 'https://esm.sh/@supabase/supabase-js@2.49.4';
import {
  ESTADOS, esc, limpiarIban, ibanValido, ibanBonito, mascara, idAcreedor, eur, fecha, fechaHora, hoyIso, sello,
  xmlSepa, csv, urlWhatsapp, siguienteTemporada, nombrePila,
} from './util.js?v=36';

const SUPABASE_URL = 'https://ejxdgyrffengmkmpuvjh.supabase.co';
const SUPABASE_KEY = 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6ImVqeGRneXJmZmVuZ21rbXB1dmpoIiwicm9sZSI6ImFub24iLCJpYXQiOjE3OTYyODA0NjEsImV4cCI6MjExMTg1NjQ2MX0.m6wO0dhs46PGZoP1Ho21FmxE-enRTH2XTrC2AMUcwIQ';
const sb = createClient(SUPABASE_URL, SUPABASE_KEY);

const $ = (s) => document.querySelector(s);
const app = $('#app');
const S = {
  session: null, yo: null, admin: false,
  socios: [], priv: {}, temporadas: [], cuotas: [], bancos: [], config: {}, abonos: [], pins: {}, perfiles: [],
  historial: [], remesas: [], solicitudes: [],
  temporadaVista: null, filtroSocios: 'activos', busca: '', verPin: {}, filtroEstado: 'Todos', buscaTemp: '', futbol: null, noticias: null, ajustes: {}, altas: [], gestiones: [], seleccion: new Set(), pestPartidos: 'calendario', partidosPena: [], asignaciones: [], partidoSel: null, tempPases: null, grupos: [],
};

// ======================================================================= utilidades de interfaz
function aviso(txt, error = false, deshacer = null) {
  const a = $('#aviso');
  a.innerHTML = '';
  const t = document.createElement('span'); t.textContent = txt; a.appendChild(t);
  if (deshacer) {
    const b = document.createElement('button'); b.textContent = 'Deshacer';
    b.addEventListener('click', async () => { a.classList.add('oculto'); await deshacer(); });
    a.appendChild(b);
  }
  a.className = 'aviso' + (error ? ' error' : '');
  clearTimeout(aviso.t);
  aviso.t = setTimeout(() => a.classList.add('oculto'), error ? 6000 : deshacer ? 7000 : 3000);
}
function abrirModal(html, clase = '') {
  $('#modal').className = 'modal ' + clase;
  $('#modal-caja').innerHTML = (clase === 'cajon' ? '<button class="cerrar-x" data-acc="cerrar" aria-label="Cerrar">×</button>' : '') + html;
  const f = $('#modal-caja').querySelector('input,select,textarea');
  if (f && clase !== 'cajon') f.focus();
}
function cerrarModal() { $('#modal').className = 'modal oculto'; $('#modal-caja').innerHTML = ''; }
// Ventana de confirmación propia (en lugar de la del navegador)
function confirmar(texto, { si = 'Aceptar', no = 'Cancelar', peligro = false } = {}) {
  return new Promise((resolve) => {
    const d = $('#dialogo'), c = $('#dialogo-caja');
    c.innerHTML = `<p></p><div class="acciones"><button class="btn gris" data-r="0"></button><button class="btn ${peligro ? 'rojo' : ''}" data-r="1"></button></div>`;
    c.querySelector('p').textContent = texto;
    c.querySelector('[data-r="0"]').textContent = no;
    c.querySelector('[data-r="1"]').textContent = si;
    d.classList.remove('oculto');
    const fin = (v) => { d.classList.add('oculto'); c.innerHTML = ''; document.removeEventListener('keydown', tecla, true); resolve(v); };
    const tecla = (e) => { if (e.key === 'Escape') { e.stopPropagation(); fin(false); } if (e.key === 'Enter') { e.preventDefault(); fin(true); } };
    document.addEventListener('keydown', tecla, true);
    c.querySelectorAll('button').forEach((b) => b.addEventListener('click', () => fin(b.dataset.r === '1')));
    c.querySelector('[data-r="1"]').focus();
  });
}
$('#modal').addEventListener('mousedown', (e) => { if (e.target.id === 'modal') cerrarModal(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape') cerrarModal(); });
const val = (id) => { const el = document.getElementById(id); return el ? el.value.trim() : ''; };
function descargar(nombre, contenido, tipo) {
  const blob = contenido instanceof Blob ? contenido : new Blob([contenido], { type: tipo });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = nombre;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
let XLSX = null;
async function xlsx() {
  if (!XLSX) XLSX = await import('https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs');
  return XLSX;
}
function imprimir(html) {
  $('#imprimir').innerHTML = html;
  setTimeout(() => window.print(), 50);
}
async function errorDe(r) {
  if (!r.error) return null;
  try { const j = await r.error.context.json(); return j.error || r.error.message; } catch { return r.error.message; }
}
function fallo(error) {
  if (!error) return false;
  console.error(error);
  aviso('Error: ' + (error.message || error), true);
  return true;
}
async function registrar(tipo, socio = null, antes = null, despues = null) {
  await sb.from('historial').insert({ usuario: S.yo?.nombre || S.yo?.email, tipo, socio, antes, despues });
}
const volver = '';

// ======================================================================= datos
async function cargar() {
  if (S.bus) {
    const ab = await sb.from('abonos').select('id,titular,num_abonado,sector,en_reparto,es_pena').range(0, 999);
    S.abonos = (ab.data || []).sort((a, b) => a.id - b.id);
    [S.socios, S.temporadas, S.cuotas, S.bancos, S.perfiles, S.historial, S.remesas, S.solicitudes] = [[], [], [], [], [], [], [], []];
    S.config = {}; S.priv = {}; S.pins = {};
    await Promise.all([cargarPases(), cargarAjustes()]); pintarCabecera(); return;
  }
  const q = (t, sel = '*') => sb.from(t).select(sel).range(0, 9999);
  const peticiones = [q('socios'), q('temporadas'), q('cuotas'), q('bancos'), sb.from('config').select('*').eq('id', 1).maybeSingle(),
    q('abonos'), q('perfiles'), sb.from('historial').select('*').order('fecha', { ascending: false }).limit(500),
    sb.from('remesas').select('*').order('fecha', { ascending: false }).limit(200), q('censo'), q('pagos_metalico')];
  if (S.admin) peticiones.push(q('socios_privado'), q('abonos_privado'), sb.from('solicitudes').select('*').eq('estado', 'pendiente').order('fecha'));
  const r = await Promise.all(peticiones);
  const err = r.find((x) => x.error);
  if (err) throw err.error;
  [S.socios, S.temporadas, S.cuotas, S.bancos] = [r[0].data, r[1].data, r[2].data, r[3].data];
  S.config = r[4].data || {};
  S.abonos = r[5].data; S.perfiles = r[6].data; S.historial = r[7].data; S.remesas = r[8].data;
  S.censo = (r[9].data || []).sort((a, b) => a.num - b.num);
  S.pagosMet = r[10].data || [];
  S.socios.sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
  S.temporadas.sort((a, b) => a.nombre.localeCompare(b.nombre));
  S.abonos.sort((a, b) => a.id - b.id);
  S.priv = {}; S.pins = {};
  if (S.admin) {
    for (const p of r[11].data) S.priv[p.num] = p;
    for (const p of r[12].data) S.pins[p.abono_id] = p.pin;
    S.solicitudes = r[13].data || [];
    const al = await sb.from('solicitudes_alta').select('*').eq('estado', 'pendiente').order('creado');
    S.altas = al.data || [];
    const ge = await sb.from('solicitudes_gestion').select('*').eq('estado', 'pendiente').order('creado');
    S.gestiones = ge.data || [];
    await cargarAdmin();
  }
  await Promise.all([cargarPases(), cargarAjustes()]);
  pintarCabecera();
}
async function cargarAjustes() {
  const r = await sb.from('ajustes_publicos').select('*');
  S.ajustes = Object.fromEntries((r.data || []).map((x) => [x.clave, x.valor]));
}
async function cargarNoticias() {
  const r = await sb.functions.invoke('noticias', { body: {} });
  S.noticias = r.error || r.data?.error ? { error: true } : r.data;
  if ((location.hash.slice(1) || 'inicio') === 'inicio') pintar();
}
async function cargarPases() {
  const [pp, aa, gg] = await Promise.all([sb.from('partidos_pena').select('*').order('fecha').range(0, 9999), sb.from('asignaciones').select('*').range(0, 99999),
    sb.from('grupos').select('*').order('num')]);
  if (pp.error || aa.error || gg.error) { S.partidosPena = []; S.asignaciones = []; S.grupos = []; return; }
  S.partidosPena = pp.data; S.asignaciones = aa.data; S.grupos = gg.data;
  S.partidosPena.sort((a, b) => new Date(a.fecha) - new Date(b.fecha));
}
const activa = () => S.temporadas.find((t) => t.activa) || S.temporadas[S.temporadas.length - 1];
const temp = (n) => S.temporadas.find((t) => t.nombre === n);
const socio = (num) => S.socios.find((s) => s.num === num);
const banco = (cod) => S.bancos.find((b) => b.codigo === cod);
const cuotasDe = (t) => S.cuotas.filter((c) => c.temporada === t);
const importe = (c) => c.personas * Number(temp(c.temporada)?.precio || 0);
function ibanDe(s) { return S.admin ? (S.priv[s.num]?.iban || '') : ''; }
function stats(t) {
  const cs = cuotasDe(t);
  const suma = (f) => cs.filter(f).reduce((a, c) => a + importe(c), 0);
  return {
    socios: cs.filter((c) => c.personas > 0).length,
    personas: cs.reduce((a, c) => a + c.personas, 0),
    total: suma(() => true),
    cobrado: suma((c) => c.estado === 'Cobrado' || c.estado === 'Pagado en mano'),
    devuelto: suma((c) => c.estado === 'Devuelto'),
    pendiente: suma((c) => c.estado === 'Pendiente'),
    sinMarcar: suma((c) => c.estado === 'Sin marcar'),
    nDevueltos: cs.filter((c) => c.estado === 'Devuelto' && c.personas > 0).length,
    nPendientes: cs.filter((c) => c.estado === 'Pendiente' && c.personas > 0).length,
  };
}
const ICO_ESTADO = { 'Pendiente': '⏳', 'Cobrado': '✓', 'Devuelto': '↺', 'Pagado en mano': '✓', 'No paga': '–', 'Sin marcar': '?' };
const etq = (e) => `<span class="etq e-${esc(String(e).split(' ')[0])}">${ICO_ESTADO[e] || ''} ${esc(e)}</span>`;

function pintarCabecera() {
  $('#titulo').textContent = 'Peña Valencianista de Muro';
  const e = $('#escudo');
  const url = S.config.escudo_url && S.config.escudo_url.startsWith('https://') ? S.config.escudo_url.replace(/"/g, '') : 'escudo.png';
  e.style.backgroundImage = `url("${url}")`;
  e.classList.add('con-imagen'); e.textContent = '';
  $('#quien').textContent = `${S.yo.nombre || verUsuario(S.yo.email)} · ${S.admin ? 'Administrador' : S.bus ? 'Autobús y pases' : 'Consulta'}`;
}

// ======================================================================= navegación
const VISTAS = {};
function ir(v) { if (location.hash !== '#' + v) location.hash = v; else pintar(); }
window.addEventListener('hashchange', () => pintar());
const ICONOS = {
  inicio: '<path d="M3 10.5 12 3l9 7.5V20a1 1 0 0 1-1 1h-5v-6h-6v6H4a1 1 0 0 1-1-1z"/>',
  censo: '<path d="M8 6h13M8 12h13M8 18h13"/><circle cx="4" cy="6" r="1.2"/><circle cx="4" cy="12" r="1.2"/><circle cx="4" cy="18" r="1.2"/>',
  socios: '<circle cx="9" cy="8" r="3.5"/><path d="M2.5 20c.8-3.6 3.4-5.5 6.5-5.5s5.7 1.9 6.5 5.5"/><path d="M16 4.5a3.5 3.5 0 0 1 0 7M18.5 14.8c1.6.8 2.7 2.5 3 5.2"/>',
  temporada: '<rect x="3" y="4.5" width="18" height="16" rx="2"/><path d="M3 9.5h18M8 2.5v4M16 2.5v4"/><path d="m8.5 14.5 2.2 2.2 4.8-4.7"/>',
  partidos: '<circle cx="12" cy="12" r="9"/><path d="m12 7 4 3-1.5 4.6h-5L8 10z"/><path d="M12 7V3M16 10l3.8-1.3M14.5 14.6l2.4 3.4M9.5 14.6 7.1 18M8 10 4.2 8.7"/>',
  devueltos: '<path d="M3 12a9 9 0 1 0 3-6.7"/><path d="M3 4v4.5h4.5"/><path d="M12 8v4.5l3 1.8"/>',
  remesa: '<rect x="2.5" y="5.5" width="19" height="13" rx="2"/><path d="M2.5 10h19M6.5 14.5h4"/>',
  abonos: '<path d="M3 8.5a2 2 0 0 0 0 4v4.5a1 1 0 0 0 1 1h16a1 1 0 0 0 1-1v-4.5a2 2 0 0 1 0-4V4a1 1 0 0 0-1-1H4a1 1 0 0 0-1 1z" transform="translate(0 1.5)"/><path d="M14 5v15" stroke-dasharray="2 2.5"/>',
  resumen: '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
  informes: '<path d="M7 3h8l4 4v14H7z"/><path d="M15 3v4h4M10 12h6M10 16h6"/>',
  historial: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3.5 2"/>',
  config: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>',
  pases: '<path d="M3 7a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v2a2 2 0 0 0 0 4v2a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-2a2 2 0 0 0 0-4z" transform="translate(0 1)"/><path d="m9.5 12.5 1.8 1.8 3.4-3.6"/>',
  economico: '<path d="M17.5 6.5A7 7 0 1 0 17.5 17.5"/><path d="M4 10.5h9M4 13.5h9"/>',
  baja: '<circle cx="10" cy="8" r="3.5"/><path d="M3.5 20c.8-3.6 3.4-5.5 6.5-5.5 1.4 0 2.6.4 3.6 1M15 17h6"/>',
  usuarios: '<rect x="4" y="10.5" width="16" height="10.5" rx="2"/><path d="M8 10.5V7a4 4 0 0 1 8 0v3.5"/>',
  alta: '<circle cx="10" cy="8" r="3.5"/><path d="M3.5 20c.8-3.6 3.4-5.5 6.5-5.5 1.4 0 2.6.4 3.6 1M18 14v6M15 17h6"/>',
  descarga: '<path d="M12 3v12M7 10l5 5 5-5M4 20h16"/>',
  cierre: '<rect x="4" y="10.5" width="16" height="10.5" rx="2"/><path d="M8 10.5V7a4 4 0 0 1 8 0v3.5M12 15v2"/>',
  check: '<path d="m4 12.5 5 5L20 6.5"/>',
  panel: '<rect x="3" y="3" width="7.5" height="7.5" rx="1.5"/><rect x="13.5" y="3" width="7.5" height="7.5" rx="1.5"/><rect x="3" y="13.5" width="7.5" height="7.5" rx="1.5"/><rect x="13.5" y="13.5" width="7.5" height="7.5" rx="1.5"/>',
  caja: '<rect x="2.5" y="7" width="19" height="13" rx="2"/><path d="M6 7V5a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v2"/><circle cx="12" cy="13.5" r="2.5"/>',
  cierre: '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/>',
  extracto: '<path d="M4 4h16v16H4z"/><path d="M8 9h8M8 13h5M15 15l2 2 3-4"/>',
  mensajes: '<path d="M4 5h16v11H9l-5 4z"/><path d="M8 9.5h8M8 12.5h5"/>',
  registro: '<circle cx="12" cy="8" r="3.5"/><path d="M5 20c1-3.5 3.8-5.5 7-5.5s6 2 7 5.5"/><path d="M19 4.5v3M17.5 6h3"/>',
  seguridad: '<path d="M12 3 4.5 6v5.5c0 4.5 3.2 8.3 7.5 9.5 4.3-1.2 7.5-5 7.5-9.5V6z"/><path d="m9 12 2.2 2.2L15.5 10"/>',
};
const svg = (n) => `<svg viewBox="0 0 24 24" aria-hidden="true">${ICONOS[n] || ''}</svg>`;
function seccionesMenu() {
  const devs = S.cuotas.filter((c) => c.estado === 'Devuelto' && c.personas > 0).length;
  if (S.bus) return [
    { id: 'inicio', txt: 'Inicio', ico: 'inicio', vistas: [['inicio', 'Inicio']] },
    { id: 'futbol', txt: 'Pases y partidos', ico: 'partidos', vistas: [['pases', 'Pases'], ['partidos', 'Partidos']] }];
  return [
    { id: 'inicio', txt: 'Inicio', ico: 'inicio', vistas: [['inicio', 'Inicio']] },
    { id: 'socios', txt: 'Socios', ico: 'socios', chapa: S.admin ? S.altas.length + S.gestiones.length : 0, vistas: [['censo', 'Lista de socios'], ['socios', 'Domiciliados', S.admin ? S.altas.length + S.gestiones.length : 0]] },
    { id: 'cuotas', txt: 'Cuotas', ico: 'temporada', chapa: devs, vistas: [['temporada', 'Temporada'], ['devueltos', 'Devueltos', devs], ...(S.admin ? [['remesa', 'Remesa al banco']] : [])] },
    { id: 'futbol', txt: 'Pases y partidos', ico: 'partidos', chapa: pasesPendientes(), vistas: [['pases', 'Pases', pasesPendientes()], ['partidos', 'Partidos'], ['abonos', 'Abonos']] },
    { id: 'informes', txt: 'Informes', ico: 'resumen', vistas: [['economico', 'Económico'], ['informes', 'Justificantes'], ['historial', 'Historial']] },
    ...(S.admin ? [{ id: 'admin', txt: 'Administración', ico: 'seguridad', candado: true, chapa: S.solicitudes.length,
      vistas: [['panel', 'Panel'], ['caja', 'Caja'], ['cierre', 'Cierre de mes'], ['extracto', 'Extracto'], ['mensajes', 'Mensajes'], ['vistamipena', 'Ver Mi peña'], ['registro', 'Registro'], ['seguridad', 'Seguridad'], ['config', 'Configuración'], ['usuarios', 'Usuarios', S.solicitudes.length]] }] : []),
  ];
}
const seccionDe = (v) => seccionesMenu().find((x) => x.vistas.some((w) => w[0] === v)) || seccionesMenu()[0];
function pintarMenu(v) {
  const sec = seccionDe(v);
  $('#menu').innerHTML = seccionesMenu().map((x) => `<a href="#${x.vistas[0][0]}" class="${x.id === sec.id ? 'activo' : ''} ${x.candado ? 'm-admin' : ''}">${svg(x.ico)}<span>${x.txt}</span>${x.candado ? '<span class="m-candado">🔒</span>' : ''}${x.chapa ? `<span class="chapa">${x.chapa}</span>` : ''}</a>`).join('');
}
function pestanas(v) {
  const sec = seccionDe(v);
  if (sec.vistas.length < 2) return '';
  return `<nav class="pestanas ${sec.candado ? 'p-admin' : ''}">${sec.candado ? '<span class="p-tit">🔒 Solo tú</span>' : ''}${sec.vistas.map(([id, t, n]) => `<a href="#${id}" class="${id === v ? 'activa' : ''}">${t}${n ? ` <span class="chapa">${n}</span>` : ''}</a>`).join('')}</nav>`;
}
function ajustarAltoCabecera() {
  const h = $('#cabecera').offsetHeight;
  if (h) document.documentElement.style.setProperty('--alto-cab', h + 'px');
}
window.addEventListener('resize', ajustarAltoCabecera);
// los importes y números grandes «cuentan» hasta su valor al entrar en una pantalla
function contarNumeros() {
  try { if (window.matchMedia('(prefers-reduced-motion: reduce)').matches) return; } catch { /* nada */ }
  app.querySelectorAll('.kpi .val, .grande').forEach((el) => {
    const txt = el.textContent.trim();
    const m = txt.match(/^(-?[\d.]+(?:,\d+)?)(.*)$/);
    if (!m) return;
    const objetivo = Number(m[1].replace(/\./g, '').replace(',', '.'));
    if (!isFinite(objetivo) || objetivo === 0) return;
    const dec = (m[1].split(',')[1] || '').length, resto = m[2];
    const fmt = (n) => n.toLocaleString('es-ES', { minimumFractionDigits: dec, maximumFractionDigits: dec, useGrouping: false }) + resto;
    const t0 = performance.now(), dur = 700;
    const paso = (t) => { const k = Math.min(1, (t - t0) / dur); const e = 1 - Math.pow(1 - k, 3); el.textContent = fmt(objetivo * e); if (k < 1) requestAnimationFrame(paso); else el.textContent = txt; };
    requestAnimationFrame(paso);
  });
}
function pintar() {
  if (!S.yo) return;
  const v = location.hash.slice(1) || 'inicio';
  const f = VISTAS[v] || VISTAS.inicio;
  const soloAdmin = ['remesa', 'config', 'usuarios', ...ADMIN_VISTAS];
  if (soloAdmin.includes(v) && !S.admin) { location.hash = 'inicio'; return; }
  if (S.bus && !['inicio', 'pases', 'partidos'].includes(v)) { location.hash = 'inicio'; return; }
  app.innerHTML = pestanas(VISTAS[v] ? v : 'inicio') + f();
  document.querySelector('.pestanas a.activa')?.scrollIntoView({ block: 'nearest', inline: 'center' });
  const clave = v + '|' + (S.partidoSel || '');
  if (clave !== S._ultimaVista) {
    S._ultimaVista = clave;
    app.classList.remove('anim'); void app.offsetWidth; app.classList.add('anim');
    clearTimeout(pintar.t); pintar.t = setTimeout(() => app.classList.remove('anim'), 1600);
    contarNumeros();
  }
  pintarMenu(VISTAS[v] ? v : 'inicio');
  $('#menu').classList.remove('abierto');
  ajustarAltoCabecera();
  window.scrollTo(0, 0);
}
// Tablas ordenables: pulsar la cabecera de una columna
function ordenarTabla(th) {
  const tabla = th.closest('table'), tb = tabla.tBodies[0];
  const idx = [...th.parentNode.children].indexOf(th);
  const asc = !th.classList.contains('asc');
  tabla.querySelectorAll('th').forEach((x) => x.classList.remove('asc', 'desc'));
  th.classList.add(asc ? 'asc' : 'desc');
  const valor = (tr) => {
    const td = tr.children[idx];
    if (!td) return '';
    const inp = td.querySelector('input,select');
    const t = (inp ? inp.value : td.textContent).trim();
    const n = t.replace(/[€\s.]/g, '').replace(',', '.');
    return /^-?\d+(\.\d+)?$/.test(n) ? Number(n) : t.toLowerCase();
  };
  const filas = [...tb.rows];
  filas.sort((a, b) => { const x = valor(a), y = valor(b); const r = typeof x === 'number' && typeof y === 'number' ? x - y : String(x).localeCompare(String(y), 'es'); return asc ? r : -r; });
  filas.forEach((r) => tb.appendChild(r));
}
document.addEventListener('click', async (e) => {
  const th = e.target.closest('th[data-orden]');
  if (th) { ordenarTabla(th); return; }
  if (!e.target.closest('.buscador-global')) $('#busca-res').classList.add('oculto');
  const n = e.target.closest('[data-ir]');
  if (n) { e.preventDefault(); ir(n.dataset.ir); return; }
  const a = e.target.closest('[data-acc]');
  if (a && ACC[a.dataset.acc]) { e.preventDefault(); await ACC[a.dataset.acc](a); }
});
document.addEventListener('change', async (e) => {
  const a = e.target.closest('[data-cambio]');
  if (a && CAMBIO[a.dataset.cambio]) await CAMBIO[a.dataset.cambio](a);
});
document.addEventListener('input', (e) => {
  const a = e.target.closest('[data-tecleo]');
  if (a && TECLEO[a.dataset.tecleo]) TECLEO[a.dataset.tecleo](a);
});
const ACC = {}, CAMBIO = {}, TECLEO = {};

// ======================================================================= acceso
const DOMINIO_USUARIOS = '@pvmuro.local';
const aCorreo = (u) => { const t = String(u || '').trim().toLowerCase(); return t.includes('@') ? t : t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9._-]/g, '') + DOMINIO_USUARIOS; };
const verUsuario = (e) => String(e || '').endsWith(DOMINIO_USUARIOS) ? String(e).slice(0, -DOMINIO_USUARIOS.length) : e;
// ---------- actualización automática: si hay versión nueva publicada, recarga sola
const VERSION_APP = 36;
(async () => {
  try {
    const v = Number((await fetch('version.txt?t=' + Date.now(), { cache: 'no-store' }).then((r) => r.text())).trim());
    let ya = null; try { ya = sessionStorage.getItem('recargado'); } catch { /* nada */ }
    if (v > VERSION_APP && ya !== String(v)) {
      try { sessionStorage.setItem('recargado', String(v)); } catch { /* nada */ }
      await Promise.all([fetch(location.pathname, { cache: 'reload' }), fetch('index.html', { cache: 'reload' })]).catch(() => {});
      location.reload();
    }
  } catch { /* sin conexión: seguimos con la que hay */ }
})();
async function arrancar() {
  const { data } = await sb.auth.getSession();
  S.session = data.session;
  if (!S.session) return pantallaLogin();
  const { data: p, error } = await sb.from('perfiles').select('*').eq('user_id', S.session.user.id).maybeSingle();
  if (error || !p) {
    $('#cabecera').classList.add('oculto');
    app.innerHTML = `<div class="login"><h1>Sin acceso</h1><p>Tu usuario (${esc(S.session.user.email)}) no tiene permiso para ver la tesorería. Pide acceso al administrador.</p>
      <button class="btn negro" data-acc="salir">Salir</button></div>`;
    return;
  }
  if (p.bloqueado) { $('#cabecera').classList.add('oculto'); app.innerHTML = `<div class="login"><h1>Acceso bloqueado</h1><p>Tu usuario está bloqueado. Habla con el tesorero.</p><button class="btn negro" data-acc="salir">Salir</button></div>`; return; }
  S.yo = p; S.admin = p.rol === 'admin'; S.bus = p.rol === 'autobus';
  apuntarAcceso();
  document.body.classList.toggle('rol-bus', S.bus);
  document.body.classList.remove('modo-acceso', 'con-foto');
  $('#cabecera').classList.remove('oculto');
  $('#menu').classList.remove('oculto');
  try { await cargar(); } catch (err) { app.innerHTML = `<div class="tarjeta"><h1>Error</h1><p>${esc(err.message)}</p></div>`; return; }
  pintar();
  cargarFutbol();
  cargarNoticias();
}
const ESCUDO_PUBLICO = `${SUPABASE_URL}/storage/v1/object/public/publico/escudo`;
function marcoAcceso(tarjeta, sub = 'Gestión de socios, cuotas y abonos') {
  document.body.classList.add('modo-acceso', 'con-foto');
  app.innerHTML = `<div class="acceso">
    <div class="acc-logo"><img id="acc-escudo" alt="Escudo"><span id="acc-iniciales" class="oculto">PV</span></div>
    <div class="acc-titulo">TESORERÍA PEÑA VALENCIANISTA <span>DE MURO</span></div>
    <div class="acc-sub">${sub}</div>
    <div class="acc-card">${tarjeta}</div></div>`;
  const img = $('#acc-escudo');
  img.addEventListener('error', () => {
    if (img.dataset.local) { img.remove(); $('#acc-iniciales').classList.remove('oculto'); return; }
    img.dataset.local = '1'; img.src = 'escudo.png';
  });
  img.src = ESCUDO_PUBLICO + '?v=' + Math.floor(Date.now() / 3600000);
}
async function pantallaLogin() {
  $('#cabecera').classList.add('oculto');
  $('#menu').classList.add('oculto');
  const { data: hay } = await sb.rpc('hay_admin');
  if (hay === false) {
    marcoAcceso(`<p class="acc-nota">Primera vez: crea tu usuario de administrador. Solo se puede hacer una vez.</p>
      <div class="campo"><label>Tu nombre</label><input id="b-nombre" autocomplete="name"></div>
      <div class="campo"><label>Correo</label><input id="b-email" type="email" autocomplete="email"></div>
      <div class="campo"><label>Contraseña (mínimo 8 caracteres)</label><input id="b-pass" type="password" autocomplete="new-password"></div>
      <div class="campo"><label>Repite la contraseña</label><input id="b-pass2" type="password" autocomplete="new-password"></div>
      <button class="btn acc-btn" data-acc="bootstrap">Crear administrador y entrar</button><div id="l-err" class="error-txt"></div>`, 'Configuración inicial');
    return;
  }
  marcoAcceso(`<form id="f-login">
      <div class="campo"><label>Usuario</label><input id="l-email" type="text" autocomplete="username" placeholder="tu correo o usuario" required></div>
      <div class="campo"><label>Contraseña</label><input id="l-pass" type="password" autocomplete="current-password" required></div>
      <div class="acc-olvido"><button type="button" class="enlace" data-acc="olvido">¿Has olvidado tu contraseña?</button></div>
      <button class="btn acc-btn" type="submit">Entrar</button>
    </form>
    <div id="l-err" class="error-txt"></div>
    ${(() => { try { if (sessionStorage.getItem('cerrada_inactividad')) { sessionStorage.removeItem('cerrada_inactividad'); return '<p class="acc-nota">⏱ Se cerró la sesión porque llevaba un rato sin usarse. Vuelve a entrar.</p>'; } } catch { /* nada */ } return ''; })()}
    <p class="acc-pie">¿No tienes cuenta? <button class="enlace" data-acc="pantallaSolicitud">Solicita acceso</button></p>`);
  $('#f-login').addEventListener('submit', async (e) => {
    e.preventDefault();
    $('#l-err').textContent = '';
    const { error } = await sb.auth.signInWithPassword({ email: aCorreo(val('l-email')), password: $('#l-pass').value });
    if (error) { $('#l-err').textContent = 'Usuario o contraseña incorrectos.'; return; }
    arrancar();
  });
}
ACC.pantallaSolicitud = () => {
  marcoAcceso(`<p class="acc-nota">Deja tus datos y el tesorero te dará acceso. Te llegarán tu usuario y contraseña.</p>
    <div class="campo"><label>Nombre y apellidos</label><input id="s-nombre" autocomplete="name" maxlength="80"></div>
    <div class="campo"><label>Correo</label><input id="s-email" type="email" autocomplete="email" maxlength="120"></div>
    <div class="campo"><label>Mensaje (opcional)</label><input id="s-msg" maxlength="300" placeholder="p. ej. soy socio nº 12"></div>
    <button class="btn acc-btn" data-acc="enviarSolicitud">Enviar solicitud</button><div id="l-err" class="error-txt"></div>
    <p class="acc-pie"><button class="enlace" data-acc="volverLogin">◄ Volver a entrar</button></p>`, 'Solicitud de acceso');
};
ACC.volverLogin = () => pantallaLogin();
ACC.enviarSolicitud = async (b) => {
  const nombre = val('s-nombre'), email = val('s-email').toLowerCase();
  if (nombre.length < 2) { $('#l-err').textContent = 'Escribe tu nombre.'; return; }
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { $('#l-err').textContent = 'El correo no es válido.'; return; }
  b.disabled = true;
  const { error } = await sb.from('solicitudes').insert({ nombre, email, mensaje: val('s-msg') || null });
  if (error) { b.disabled = false; $('#l-err').textContent = 'No se pudo enviar. Inténtalo de nuevo.'; return; }
  marcoAcceso(`<p style="margin:0">Solicitud enviada. Cuando el tesorero te dé acceso recibirás tu usuario y contraseña.</p>
    <p class="acc-pie"><button class="enlace" data-acc="volverLogin">◄ Volver a entrar</button></p>`, 'Solicitud de acceso');
};
ACC.bootstrap = async () => {
  const email = val('b-email'), password = $('#b-pass').value, nombre = val('b-nombre');
  if (password !== $('#b-pass2').value) { $('#l-err').textContent = 'Las contraseñas no coinciden.'; return; }
  const r = await sb.functions.invoke('usuarios', { body: { accion: 'bootstrap', email, password, nombre } });
  const err = await errorDe(r);
  if (err) { $('#l-err').textContent = err; return; }
  const { error } = await sb.auth.signInWithPassword({ email, password });
  if (error) { $('#l-err').textContent = error.message; return; }
  arrancar();
};
ACC.olvido = async () => {
  const email = val('l-email');
  if (!email) { $('#l-err').textContent = 'Escribe primero tu correo.'; return; }
  const { error } = await sb.auth.resetPasswordForEmail(email, { redirectTo: location.origin + location.pathname });
  $('#l-err').textContent = error ? error.message : 'Si el correo existe, te llegará un enlace para cambiar la contraseña. Si no llega, pide al administrador que te la cambie.';
};
sb.auth.onAuthStateChange((ev) => {
  if (ev === 'PASSWORD_RECOVERY') {
    abrirModal(`<h2>Nueva contraseña</h2><div class="campo"><label>Contraseña nueva (mínimo 8)</label><input id="r-pass" type="password"></div>
      <div class="acciones"><button class="btn" data-acc="guardarPassPropia">Guardar</button></div>`);
  }
});
ACC.salir = async () => { await sb.auth.signOut(); location.hash = ''; location.reload(); };
$('#btn-salir').addEventListener('click', () => ACC.salir());
$('#btn-cuenta').addEventListener('click', () => {
  abrirModal(`<h2>Mi cuenta</h2><p class="nota">${esc(S.yo.email)} · ${S.admin ? 'Administrador' : 'Consulta'}</p>
    <div class="campo"><label>Contraseña nueva (mínimo 8 caracteres)</label><input id="r-pass" type="password" autocomplete="new-password"></div>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarPassPropia">Cambiar contraseña</button></div>`);
});
ACC.guardarPassPropia = async () => {
  const p = $('#r-pass').value;
  if (p.length < 8) { aviso('Mínimo 8 caracteres.', true); return; }
  const { error } = await sb.auth.updateUser({ password: p });
  if (fallo(error)) return;
  cerrarModal(); aviso('Contraseña cambiada.');
  if (!S.yo) arrancar();
};
ACC.cerrar = () => cerrarModal();

// ---------- tema claro / oscuro
function aplicarTema(oscuro) {
  document.body.classList.toggle('oscuro', oscuro);
  try { localStorage.setItem('tema', oscuro ? 'oscuro' : 'claro'); } catch { /* sin almacenamiento */ }
}
try { if (localStorage.getItem('tema') === 'oscuro') document.body.classList.add('oscuro'); } catch { /* nada */ }
$('#btn-tema').addEventListener('click', () => aplicarTema(!document.body.classList.contains('oscuro')));
$('#btn-menu').addEventListener('click', () => $('#menu').classList.toggle('abierto'));

// ---------- buscador global
const busca = $('#busca-global'), buscaRes = $('#busca-res');
let buscaSel = 0;
function pintarBusqueda() {
  const q = busca.value.trim().toLowerCase();
  if (!q) { buscaRes.classList.add('oculto'); return; }
  const r = S.socios.filter((s) => s.nombre.toLowerCase().includes(q) || String(s.num) === q).slice(0, 8);
  buscaSel = Math.min(buscaSel, Math.max(0, r.length - 1));
  buscaRes.innerHTML = r.length ? r.map((s, i) => `<button class="${i === buscaSel ? 'sel' : ''}" data-acc="abrirFicha" data-num="${s.num}"><span>${esc(s.nombre)}</span><small>nº ${s.num}${s.activo ? '' : ' · baja'}</small></button>`).join('')
    : '<button disabled><span>Ningún socio coincide</span></button>';
  buscaRes.classList.remove('oculto');
}
busca.addEventListener('input', () => { buscaSel = 0; pintarBusqueda(); });
busca.addEventListener('focus', pintarBusqueda);
busca.addEventListener('keydown', (e) => {
  const bs = [...buscaRes.querySelectorAll('button[data-num]')];
  if (e.key === 'ArrowDown') { e.preventDefault(); buscaSel = Math.min(buscaSel + 1, bs.length - 1); pintarBusqueda(); }
  if (e.key === 'ArrowUp') { e.preventDefault(); buscaSel = Math.max(buscaSel - 1, 0); pintarBusqueda(); }
  if (e.key === 'Enter' && bs[buscaSel]) { e.preventDefault(); bs[buscaSel].click(); }
  if (e.key === 'Escape') { busca.value = ''; buscaRes.classList.add('oculto'); }
});
ACC.abrirFicha = (b) => { busca.value = ''; buscaRes.classList.add('oculto'); busca.blur(); ACC.editarSocio(b); };

// ---------- app instalable
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});

// ---------- partidos del Valencia (football-data.org a través del servidor)
async function cargarFutbol(forzar = false) {
  const r = await sb.functions.invoke('futbol', { body: { forzar } });
  if (r.error) { S.futbol = { error: (await errorDe(r)) || 'error' }; }
  else S.futbol = r.data;
  if (S.admin && !S.futbol.error) await importarPartidosCasa();
  const v = location.hash.slice(1) || 'inicio';
  if (['inicio', 'partidos', 'pases'].includes(v)) pintar();
}

// ======================================================================= INICIO
const vcfId = () => S.futbol?.equipo?.id;
const esVcf = (e) => e && vcfId() && e.id === vcfId();
function resultadoVcf(m) {
  if (m.gl === null || m.gv === null) return null;
  const casa = esVcf(m.local);
  const a = casa ? m.gl : m.gv, b = casa ? m.gv : m.gl;
  return a > b ? 'V' : a === b ? 'E' : 'D';
}
const imgEq = (e) => e?.crest && /^https:\/\//.test(e.crest) ? `<img src="${esc(e.crest)}" alt="" loading="lazy">` : '';
function cuentaAtras(fecha) {
  const ms = new Date(fecha) - Date.now();
  if (ms < 0) return 'en juego o pendiente de resultado';
  const d = Math.floor(ms / 86400000), h = Math.floor((ms % 86400000) / 3600000);
  return d > 0 ? `faltan ${d} día${d > 1 ? 's' : ''} y ${h} h` : h > 0 ? `faltan ${h} h` : 'empieza en menos de una hora';
}
const sinHora = (f) => /T00:00:00/.test(f);
const fechaPartido = (f) => sinHora(f) ? new Date(f).toLocaleDateString('es-ES', { weekday: 'short', day: 'numeric', month: 'short' }) + ' · hora por confirmar'
  : new Date(f).toLocaleString('es-ES', { weekday: 'short', day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' });
function tarjetaPartido() {
  const F = S.futbol;
  if (!F) return `<div class="tarjeta"><h2>Próximo partido</h2><p class="nota">Cargando partidos…</p></div>`;
  if (F.error) return `<div class="tarjeta"><h2>Próximo partido</h2><p class="nota">${F.error === 'sin_clave' ? 'Falta configurar la clave de football-data.org.' : 'No se han podido cargar los partidos ahora mismo.'}</p></div>`;
  const ps = [...(F.partidos || [])].sort((a, b) => new Date(a.fecha) - new Date(b.fecha));
  const prox = ps.find((m) => ['SCHEDULED', 'TIMED', 'IN_PLAY', 'PAUSED'].includes(m.estado));
  const jugados = ps.filter((m) => m.estado === 'FINISHED');
  const ult = jugados[jugados.length - 1];
  const racha = jugados.slice(-5).map((m) => `<span class="resultado r-${resultadoVcf(m)}">${resultadoVcf(m)}</span>`).join(' ');
  const fila = (F.clasificacion || []).find((f) => esVcf(f.equipo));
  return `<div class="tarjeta">
    <div class="barra" style="margin-bottom:8px"><h2 style="margin:0;flex:1">${prox ? 'Próximo partido' : 'Partidos'}</h2>
      ${fila ? `<span class="etq e-Pendiente">${fila.pos}º · ${fila.pts} pts</span>` : ''}<button class="enlace" data-ir="partidos">Ver todo</button></div>
    ${prox ? `<div class="partido">
      <div class="eq">${imgEq(prox.local)}${esc(prox.local?.nombre || '')}</div>
      <div class="centro"><div class="nota">${esc(prox.competicion || '')}${prox.jornada ? ' · J' + prox.jornada : ''}</div>
        <div class="cuando">${esc(fechaPartido(prox.fecha))}</div><div class="cuenta">${cuentaAtras(prox.fecha)}</div></div>
      <div class="eq">${imgEq(prox.visitante)}${esc(prox.visitante?.nombre || '')}</div></div>
      ${esVcf(prox.local) ? `<div style="text-align:center;margin-top:10px"><button class="btn gris mini" data-acc="avisoBus" data-l="${esc(prox.local?.nombre || '')}" data-v="${esc(prox.visitante?.nombre || '')}" data-f="${esc(prox.fecha)}">🚌 Aviso autobús</button></div>` : '<p class="nota peq" style="text-align:center;margin-top:8px">Partido fuera de casa: sin autobús de la peña.</p>'}` : '<p class="nota">No hay partidos programados.</p>'}
    ${lineaPasesProx(prox)}
    ${ult ? `<div class="barra" style="margin:14px 0 0;border-top:1px solid var(--borde);padding-top:12px">
      <span class="nota" style="flex:1">Último: <b>${esc(ult.local?.nombre)} ${ult.gl}-${ult.gv} ${esc(ult.visitante?.nombre)}</b></span>
      <span class="nota">Racha</span> ${racha}</div>` : ''}
  </div>`;
}
function hace(f) {
  const m = Math.round((Date.now() - new Date(f)) / 60000);
  return m < 60 ? `hace ${Math.max(1, m)} min` : m < 1440 ? `hace ${Math.round(m / 60)} h` : `hace ${Math.round(m / 1440)} d`;
}
function tarjetaNoticias() {
  const N = S.noticias;
  const lista = !N ? '<p class="nota">Cargando noticias…</p>' : N.error || !N.noticias?.length ? '<p class="nota">No se han podido cargar las noticias ahora mismo.</p>'
    : N.noticias.slice(0, 6).map((n) => `<a class="noticia" href="${esc(n.enlace)}" target="_blank" rel="noopener noreferrer"><b>${esc(n.titulo)}</b><small>${esc(n.fuente || '')} · ${hace(n.fecha)}</small></a>`).join('');
  return `<div class="tarjeta"><h2>📰 Noticias del Valencia CF</h2>${lista}</div>`;
}
function tarjetaProximos() {
  const F = S.futbol;
  if (!F || F.error) return '';
  const ps = (F.partidos || []).filter((m) => ['SCHEDULED', 'TIMED'].includes(m.estado)).sort((a, b) => new Date(a.fecha) - new Date(b.fecha)).slice(1, 5);
  if (!ps.length) return '';
  return `<div class="tarjeta"><h2>Próximos partidos</h2>${ps.map((m) => {
    const casa = esVcf(m.local), rival = casa ? m.visitante : m.local;
    const pp = casa ? S.partidosPena.find((x) => x.fd_id === m.id) : null;
    const info = pp ? (pp.tipo === 'venta' ? 'venta' : pp.grupo ? 'grupo ' + pp.grupo : '<span class="mal">sin grupo</span>') : '';
    return `<div class="prox-fila"><span class="etq ${casa ? 'e-Cobrado' : 'e-Baja'}">${casa ? 'Casa' : 'Fuera'}</span>
      <span class="prox-rival">${imgEq(rival)}${esc(rival?.nombre || '')}</span><small>${esc(fechaPartido(m.fecha).replace(' · hora por confirmar', ''))}${info ? ' · ' + info : ''}</small></div>`;
  }).join('')}</div>`;
}
function tarjetaClasificacion() {
  const c = S.futbol?.clasificacion || [];
  const i = c.findIndex((f) => esVcf(f.equipo));
  if (i < 0) return '';
  const desde = Math.max(0, Math.min(i - 2, c.length - 5));
  return `<div class="tarjeta"><div class="barra" style="margin:0 0 6px"><h2 style="margin:0;flex:1">Clasificación</h2><button class="enlace" data-acc="verClasif">Completa</button></div>
    <table class="mini"><tbody>${c.slice(desde, desde + 5).map((f) => `<tr class="${esVcf(f.equipo) ? 'vcf' : ''}"><td class="num">${f.pos}</td><td>${esc(f.equipo?.nombre || '')}</td><td class="num">${f.pj} PJ</td><td class="num"><b>${f.pts}</b></td></tr>`).join('')}</tbody></table></div>`;
}
ACC.verClasif = () => { S.pestPartidos = 'clasificacion'; location.hash = 'partidos'; };
function proxPartidoVcf() {
  const ps = [...(S.futbol?.partidos || [])].sort((a, b) => new Date(a.fecha) - new Date(b.fecha));
  return ps.find((m) => ['SCHEDULED', 'TIMED', 'IN_PLAY', 'PAUSED'].includes(m.estado)) || null;
}
function heroInicio() {
  const hora = new Date().getHours();
  const saludo = hora < 6 ? 'Buenas noches' : hora < 14 ? 'Buenos días' : hora < 21 ? 'Buenas tardes' : 'Buenas noches';
  const hoy = new Date().toLocaleDateString('es-ES', { weekday: 'long', day: 'numeric', month: 'long' });
  const prox = proxPartidoVcf(), casa = prox && esVcf(prox.local);
  const fila = (S.futbol?.clasificacion || []).find((f) => esVcf(f.equipo));
  return `<section class="hero-ini">
    <div class="hi-izq">
      <div class="hi-fecha">${esc(hoy[0].toUpperCase() + hoy.slice(1))}${S.bus ? '' : ` · Temporada ${esc(activa()?.nombre || '')}`}</div>
      <h1>${saludo}, ${esc(nombrePila(S.yo.nombre || verUsuario(S.yo.email)))} 👋</h1>
      <div class="hi-chips">
        ${!S.bus ? `<span>👥 <b>${S.censo.filter((c) => !c.baja).length || S.socios.filter((x) => x.activo).length}</b> socios</span>` : ''}
        ${fila ? `<span>🏆 <b>${fila.pos}º</b> en Liga · ${fila.pts} pts</span>` : ''}
        <span>🦇 Amunt Valencia</span></div>
    </div>
    ${prox ? `<div class="hi-partido">
      <div class="hp-tit">${casa ? '🏟️ Próximo en Mestalla' : '✈️ Próximo partido (fuera)'}</div>
      <div class="hp-eqs"><div>${imgEq(prox.local)}<span>${esc(prox.local?.nombre || '')}</span></div><b>vs</b><div>${imgEq(prox.visitante)}<span>${esc(prox.visitante?.nombre || '')}</span></div></div>
      <div class="hp-cuando">${esc(fechaPartido(prox.fecha))}</div><div class="hp-cuenta">${cuentaAtras(prox.fecha)}</div>
      ${casa && (S.admin || S.bus) ? `<button class="btn mini" data-acc="avisoBus" data-l="${esc(prox.local?.nombre || '')}" data-v="${esc(prox.visitante?.nombre || '')}" data-f="${esc(prox.fecha)}">🚌 Aviso del autobús</button>` : ''}
    </div>` : ''}
  </section>`;
}
function pendientesInicio() {
  const t = activa();
  const it = [];
  const add = (ico, txt, boton, attrs, tono = '') => it.push(`<div class="pd-item ${tono}"><span class="pd-ico">${ico}</span><span class="pd-txt">${txt}</span><button class="btn mini ${tono === 'rojo' ? '' : 'gris'}" ${attrs}>${boton}</button></div>`);
  if (S.admin && S.altas.length) add('📝', `<b>${S.altas.length}</b> ${S.altas.length === 1 ? 'persona quiere' : 'personas quieren'} hacerse socio`, 'Revisar', 'data-acc="verAltas"', 'naranja');
  if (S.admin && S.gestiones.length) add('⚙️', `<b>${S.gestiones.length}</b> ${S.gestiones.length === 1 ? 'petición' : 'peticiones'} de socios (cuenta, personas o baja)`, 'Revisar', 'data-acc="verGestiones"', 'naranja');
  if (S.admin && S.solicitudes.length) add('🔑', `<b>${S.solicitudes.length}</b> ${S.solicitudes.length === 1 ? 'persona pide' : 'personas piden'} acceso a la web`, 'Ver', 'data-ir="usuarios"');
  const devs = S.cuotas.filter((c) => c.estado === 'Devuelto' && c.personas > 0).length;
  if (devs) add('↺', `<b>${devs}</b> ${devs === 1 ? 'recibo devuelto' : 'recibos devueltos'} sin resolver`, 'Ver', 'data-ir="devueltos"', 'rojo');
  const malos = S.socios.filter((x) => x.activo && !x.iban_ok).length;
  if (malos) add('⚠️', `<b>${malos}</b> ${malos === 1 ? 'socio tiene' : 'socios tienen'} el IBAN mal`, 'Ver', 'data-ir="panel"', 'rojo');
  const sinPagarMano = S.censo.filter((c) => !c.baja && !c.nino && pagoCenso(c) === 'metalico' && !pagoMetDe(c.num)).length;
  if (sinPagarMano && !t?.cerrada) add('💶', `<b>${sinPagarMano}</b> socios que pagan en mano aún no han pagado la cuota`, 'Ver', 'data-acc="verSinPagar"');
  const pp = pasesPendientes();
  if (pp) add('🎟️', `<b>${pp}</b> ${pp === 1 ? 'partido' : 'partidos'} sin grupo de pases asignado`, 'Asignar', 'data-ir="pases"');
  if (t?.cerrada) add('📅', `La temporada ${esc(t.nombre)} está cerrada: crea la siguiente`, 'Ir', 'data-ir="temporada"');
  if (S.admin && (!S.config.nombre_pena || !S.config.iban_pena || !S.config.acreedor_id)) add('🏦', 'Faltan datos de la peña para el fichero del banco', 'Completar', 'data-ir="config"');
  if (S.admin) {
    const ult = (() => { try { return localStorage.getItem('ultima_copia') || ''; } catch { return ''; } })();
    if (!ult || Date.now() - new Date(ult) > 30 * 86400000) add('💾', ult ? 'Hace más de un mes que no haces copia de seguridad' : 'Aún no has hecho ninguna copia de seguridad', 'Hacer copia', 'data-ir="seguridad"');
  }
  return `<div class="tarjeta pd"><h2>${it.length ? '📋 Tienes pendiente' : '✅ Todo al día'}</h2>${it.join('') || '<p class="nota">No hay nada pendiente. ¡Buen trabajo!</p>'}</div>`;
}
function accionesInicio() {
  const prox = proxPartidoVcf(), casa = prox && esVcf(prox.local);
  const a = (ico, color, txt, sub, attrs) => `<button class="ac-tile c-${color}" ${attrs}><span class="ac-ico">${ico}</span><b>${txt}</b><small>${sub}</small></button>`;
  const l = [];
  if (S.bus) {
    l.push(a('🎟️', 'naranja', 'Pases', 'quién va a cada partido', 'data-ir="pases"'));
    l.push(a('📅', 'azul', 'Partidos', 'calendario', 'data-ir="partidos"'));
    if (casa) l.push(a('🚌', 'verde', 'Aviso del autobús', 'para el próximo partido', `data-acc="avisoBus" data-l="${esc(prox.local?.nombre || '')}" data-v="${esc(prox.visitante?.nombre || '')}" data-f="${esc(prox.fecha)}"`));
    return l.join('');
  }
  l.push(a('🔎', 'negro', 'Buscar socio', 'por nombre o número', 'data-acc="enfocarBusca"'));
  if (S.admin) {
    l.push(a('➕', 'verde', 'Alta de socio', 'meter uno nuevo', 'data-acc="altaSocio"'));
    l.push(a('📝', 'azul', 'Formulario de alta', 'mandarlo por WhatsApp', 'data-acc="formularioAlta"'));
    if (casa) l.push(a('🚌', 'naranja', 'Aviso del autobús', `${esc(prox.visitante?.nombre || '')}`, `data-acc="avisoBus" data-l="${esc(prox.local?.nombre || '')}" data-v="${esc(prox.visitante?.nombre || '')}" data-f="${esc(prox.fecha)}"`));
    l.push(a('🎟️', 'naranja', 'Pases', 'grupos de cada partido', 'data-ir="pases"'));
    l.push(a('💬', 'verde', 'Mensajes', 'WhatsApp y avisos', 'data-ir="mensajes"'));
    l.push(a('🏦', 'azul', 'Remesa', 'fichero para el banco', 'data-ir="remesa"'));
    l.push(a('📲', 'morado', 'Mi peña', 'mandar a los socios', 'data-acc="enviarMiPena"'));
    l.push(a('👁', 'azul', 'Ver Mi peña', 'cómo la ven los socios', 'data-ir="vistamipena"'));
    l.push(a('👋', 'rojo', 'Baja de socio', 'dar de baja', 'data-acc="elegirBaja"'));
  } else {
    l.push(a('📋', 'azul', 'Lista de socios', 'todos los socios', 'data-ir="censo"'));
    l.push(a('📅', 'verde', 'Temporada', 'estado de las cuotas', 'data-ir="temporada"'));
    l.push(a('🎟️', 'naranja', 'Pases', 'grupos de cada partido', 'data-ir="pases"'));
    l.push(a('🧾', 'morado', 'Justificantes', 'imprimir o PDF', 'data-ir="informes"'));
  }
  return l.join('');
}
ACC.verSinPagar = () => { S.filtroCenso = 'sinpagar'; ir('censo'); };
ACC.enfocarBusca = () => { const i = $('#busca-global'); i.focus(); i.scrollIntoView({ block: 'center' }); };
VISTAS.inicio = () => `${heroInicio()}
  <div class="rejilla ini-rej">
    <div class="c-7">
      <h2 class="ini-tit">¿Qué quieres hacer?</h2>
      <div class="ac-grid">${accionesInicio()}</div>
      ${S.bus ? '' : pendientesInicio()}
      ${tarjetaNoticias()}
    </div>
    <div class="c-5">
      ${tarjetaProximos()}
      ${tarjetaClasificacion()}
    </div>
  </div>`;

// ======================================================================= PASES (por grupos)
const NUM_PASES = 13;
const esVenta = (rival) => /bar[çc]a|barcelona|real madrid/i.test(rival || '');
function temporadaDe(f) { const d = new Date(f); const y = d.getFullYear(); return d.getMonth() >= 6 ? `${y}-${y + 1}` : `${y - 1}-${y}`; }
const partidoPena = (id) => S.partidosPena.find((p) => p.id === id);
const asigDe = (pid) => S.asignaciones.filter((a) => a.partido_id === pid);
const abonosReparto = () => S.abonos.filter((a) => a.en_reparto);
const grupo = (n) => S.grupos.find((g) => g.num === n);
const norm = (t) => String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[.ª]/g, ' ').toUpperCase().split(/\s+/).filter(Boolean);
function mismoNombre(a, b) {
  const x = norm(a), y = norm(b);
  if (x.join(' ') === y.join(' ')) return true;
  if (x.length < 3 || y.length < 3) return false;
  return x.slice(-2).join(' ') === y.slice(-2).join(' ') && x[0][0] === y[0][0];
}
const socioPorNombre = (n) => S.socios.find((x) => x.activo && mismoNombre(x.nombre, n));
const partidoDeGrupo = (num, temporada) => S.partidosPena.find((p) => p.grupo === num && p.temporada === temporada && p.tipo === 'reparto');
function lineaGrupoSocio(so) {
  const t = temporadaDe(new Date().toISOString());
  const g = S.grupos.find((x) => (x.personas || []).some((n) => mismoNombre(n, so.nombre)));
  if (!g) return '';
  const p = partidoDeGrupo(g.num, t);
  return `<p class="nota">Pases: <b>grupo ${g.num}</b>${p ? ` · Valencia - ${esc(p.rival)} (${esc(fechaPartido(p.fecha))})` : ' · sin partido asignado esta temporada'}</p>`;
}
function proximoPartidoPena() {
  const ahora = Date.now() - 3 * 3600000;
  return S.partidosPena.find((p) => new Date(p.fecha) >= ahora && p.tipo !== 'sin_pases');
}
function pasesPendientes() {
  const ahora = Date.now(), mes = ahora + 35 * 86400000;
  return S.partidosPena.filter((p) => p.tipo === 'reparto' && !p.grupo && new Date(p.fecha) >= ahora && new Date(p.fecha) <= mes).length;
}
function lineaPasesProx(prox) {
  if (!prox) return '';
  const p = S.partidosPena.find((x) => x.fd_id === prox.id);
  if (!p) return '';
  if (p.tipo === 'venta') return `<div class="nota" style="margin-top:10px">🎟 Partido de <b>venta</b>, no hay reparto. <button class="enlace" data-acc="abrirPartido" data-id="${p.id}">Ver ventas</button></div>`;
  if (p.tipo !== 'reparto') return '';
  const g = p.grupo ? grupo(p.grupo) : null;
  return `<div class="nota" style="margin-top:10px">🎟 Pases: ${g ? `<b>grupo ${g.num}</b> (${(g.personas || []).length} personas)` : '<b class="mal">sin grupo asignado</b>'}. <button class="enlace" data-acc="abrirPartido" data-id="${p.id}">Ver</button></div>`;
}
async function importarPartidosCasa() {
  const casa = (S.futbol.partidos || []).filter((m) => esVcf(m.local));
  const existentes = new Map(S.partidosPena.filter((p) => p.fd_id).map((p) => [p.fd_id, p]));
  const nuevos = [], cambios = [];
  for (const m of casa) {
    const rival = m.visitante?.nombre || '¿?';
    const e = existentes.get(m.id);
    if (!e) nuevos.push({ fd_id: m.id, fecha: m.fecha, rival, competicion: m.competicion || null, temporada: temporadaDe(m.fecha), tipo: esVenta(rival) ? 'venta' : 'reparto' });
    else if (new Date(e.fecha).getTime() !== new Date(m.fecha).getTime()) cambios.push({ id: e.id, fecha: m.fecha });
  }
  if (nuevos.length) await sb.from('partidos_pena').insert(nuevos);
  for (const c of cambios) await sb.from('partidos_pena').update({ fecha: c.fecha }).eq('id', c.id);
  if (nuevos.length || cambios.length) await cargarPases();
}
function temporadasPases() {
  const ts = [...new Set(S.partidosPena.map((p) => p.temporada).filter(Boolean))].sort();
  return ts.length ? ts : [temporadaDe(new Date().toISOString())];
}
const ETQ_TIPO = { reparto: '<span class="etq e-Cobrado">Reparto</span>', venta: '<span class="etq e-Devuelto">Venta</span>', sin_pases: '<span class="etq e-Baja">Sin pases</span>' };
const tempSel = () => {
  const ts = temporadasPases(), hoy = temporadaDe(new Date().toISOString());
  return S.tempPases && ts.includes(S.tempPases) ? S.tempPases : ts.includes(hoy) ? hoy : ts[ts.length - 1];
};

VISTAS.pases = () => {
  if (S.partidoSel && partidoPena(S.partidoSel)) return vistaPartidoPena(partidoPena(S.partidoSel));
  const ts = temporadasPases(), tSel = tempSel();
  const ps = S.partidosPena.filter((p) => p.temporada === tSel);
  const prox = proximoPartidoPena();
  const sinGrupo = ps.filter((p) => p.tipo === 'reparto' && !p.grupo && new Date(p.fecha) >= Date.now() - 3 * 3600000);
  const usados = new Set(ps.filter((p) => p.tipo === 'reparto' && p.grupo).map((p) => p.grupo));
  const filas = ps.map((p) => {
    const g = p.grupo ? grupo(p.grupo) : null;
    const pasado = new Date(p.fecha) < Date.now() - 3 * 3600000;
    const as = asigDe(p.id);
    const col = p.tipo === 'reparto' ? (g ? `<b>Grupo ${g.num}</b> <span class="nota">· ${(g.personas || []).length} pers.</span>` : `<span class="${pasado ? 'nota' : 'mal'}">sin grupo</span>`)
      : p.tipo === 'venta' ? (S.bus ? 'venta' : `${as.filter((a) => a.comprador || a.precio).length} vendidas · ${eur(as.reduce((x, a) => x + Number(a.precio || 0), 0))}`) : '—';
    return `<tr class="clic ${p === prox ? 'vcf' : ''}" data-acc="abrirPartido" data-id="${p.id}" style="${pasado ? 'opacity:.55' : ''}">
      <td>${esc(fechaPartido(p.fecha))}</td><td><b>Valencia - ${esc(p.rival)}</b></td><td>${ETQ_TIPO[p.tipo]}</td><td>${col}</td></tr>`;
  }).join('');
  const tarjetasGrupos = S.grupos.map((g) => {
    const p = partidoDeGrupo(g.num, tSel);
    return `<button class="grupo-c ${p ? 'usado' : ''}" data-acc="verGrupo" data-n="${g.num}"><b>Grupo ${g.num}</b>
      <small>${(g.personas || []).length ? (g.personas || []).length + ' personas' : 'sin personas'}</small>
      <small>${p ? 'Valencia - ' + esc(p.rival) : 'sin partido'}</small></button>`;
  }).join('');
  return `<div class="barra"><h1>Pases de partido</h1>
    <select data-cambio="tempPases">${ts.map((t) => `<option ${t === tSel ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select>
    ${S.admin ? '<button class="btn gris" data-acc="nuevoPartidoPena">+ Partido a mano</button>' : ''}</div>
  <div class="kpis">
    <div class="kpi acento"><div class="et">Pases por partido</div><div class="val">${Math.min(NUM_PASES, abonosReparto().length)}</div><div class="sub">${S.bus ? 'por partido' : (S.abonos.length - abonosReparto().length) + ' abonos personales fuera'}</div></div>
    <div class="kpi"><div class="et">Partidos en casa</div><div class="val">${ps.length}</div><div class="sub">${ps.filter((p) => p.tipo === 'reparto').length} de reparto · ${ps.filter((p) => p.tipo === 'venta').length} de venta</div></div>
    <div class="kpi"><div class="et">Grupos</div><div class="val">${usados.size} / ${S.grupos.length}</div><div class="sub">con partido asignado</div></div>
    <div class="kpi"><div class="et">Próximo</div><div class="val" style="font-size:16px">${prox ? 'Valencia - ' + esc(prox.rival) : '—'}</div><div class="sub">${prox ? esc(fechaPartido(prox.fecha)) + (prox.grupo ? ' · grupo ' + prox.grupo : '') : ''}</div></div>
  </div>
  <p class="nota">Cada partido de reparto es para un grupo. Barça y Real Madrid son de <b>venta</b>. Los partidos en casa se añaden solos desde el calendario.</p>
  ${S.admin && sinGrupo.length ? `<div class="alerta">${sinGrupo.length} partido(s) por jugar sin grupo. <button class="enlace" data-acc="asignarGruposLibres">Asignar grupos libres automáticamente</button></div>` : ''}
  <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Partido</th><th>Tipo</th><th>Grupo / ventas</th></tr></thead><tbody>${filas || '<tr><td colspan="4">Todavía no hay partidos.</td></tr>'}</tbody></table></div>
  <div class="tarjeta"><h2>Grupos</h2><p class="nota">Pulsa un grupo para ver ${S.admin ? 'o cambiar ' : ''}sus personas.</p><div class="grupos-c">${tarjetasGrupos}</div>
  ${S.admin ? '<button class="btn gris" style="margin-top:10px" data-acc="nuevoGrupo">+ Añadir grupo</button>' : ''}</div>`;
};
CAMBIO.tempPases = (el) => { S.tempPases = el.value; pintar(); };
ACC.abrirPartido = (b) => { S.partidoSel = Number(b.dataset.id); if (location.hash !== '#pases') location.hash = 'pases'; else pintar(); };
ACC.volverPases = () => { S.partidoSel = null; pintar(); };

function vistaPartidoPena(p) {
  const ed = S.admin;
  const as = asigDe(p.id);
  const cab = `<div class="barra"><button class="btn gris" data-acc="volverPases">← Partidos</button>
    <h1 style="flex:1">Valencia - ${esc(p.rival)}</h1>
    ${ed ? `<select data-cambio="tipoPartido" data-id="${p.id}">${['reparto', 'venta', 'sin_pases'].map((t) => `<option value="${t}" ${p.tipo === t ? 'selected' : ''}>${{ reparto: 'Reparto a grupo', venta: 'Venta', sin_pases: 'Sin pases' }[t]}</option>`).join('')}</select>` : ETQ_TIPO[p.tipo]}</div>
    <p class="nota">${esc(fechaPartido(p.fecha))} · ${esc(p.competicion || '')} · temporada ${esc(p.temporada || '')}</p>`;
  const borrar = ed && !p.fd_id ? `<button class="btn rojo" data-acc="borrarPartidoPena" data-id="${p.id}">Borrar partido</button>` : '';
  if (p.tipo === 'sin_pases') return cab + `<div class="tarjeta"><p>Este partido no tiene pases.</p>${borrar}</div>`;
  const abs = abonosReparto().slice(0, NUM_PASES);
  if (p.tipo === 'venta' && S.bus) return cab + '<div class="tarjeta"><p>Partido de <b>venta</b>: no hay reparto de pases.</p></div>';
  if (p.tipo === 'venta') {
    const total = as.reduce((x, a) => x + Number(a.precio || 0), 0);
    const filas = abs.map((ab) => {
      const a = as.find((x) => x.abono_id === ab.id) || {};
      return `<tr><td><b>${esc(ab.titular)}</b><div class="nota peq">nº ${esc(ab.num_abonado || '')} · sector ${esc(ab.sector || '')}</div></td>
        <td>${ed ? `<input value="${esc(a.comprador || '')}" placeholder="Comprador" data-cambio="venta" data-campo="comprador" data-p="${p.id}" data-ab="${ab.id}">` : esc(a.comprador || '—')}</td>
        <td class="num">${ed ? `<input type="number" step="0.01" min="0" style="width:100px" value="${a.precio ?? ''}" data-cambio="venta" data-campo="precio" data-p="${p.id}" data-ab="${ab.id}">` : (a.precio != null ? eur(a.precio) : '—')}</td>
        <td>${ed ? `<select data-cambio="estadoVenta" data-p="${p.id}" data-ab="${ab.id}">${[['asignado', 'Reservada'], ['entregado', 'Pagada'], ['no_va', 'No vendida']].map(([v, t]) => `<option value="${v}" ${(a.estado || 'asignado') === v ? 'selected' : ''}>${t}</option>`).join('')}</select>` : ({ asignado: 'Reservada', entregado: 'Pagada', no_va: 'No vendida' }[a.estado] || '—')}</td></tr>`;
    }).join('');
    return cab + `<div class="kpis"><div class="kpi acento"><div class="et">Vendidas</div><div class="val">${as.filter((a) => a.comprador || a.precio).length} / ${abs.length}</div></div>
      <div class="kpi"><div class="et">Recaudado</div><div class="val ok">${eur(total)}</div><div class="sub">${eur(as.filter((a) => a.estado === 'entregado').reduce((x, a) => x + Number(a.precio || 0), 0))} ya pagado</div></div></div>
      <p class="nota">Partido de venta: no se reparte. Anota quién compra cada entrada y el precio.</p>
      <div class="tabla-env"><table><thead><tr><th>Abono</th><th>Comprador</th><th class="num">Precio</th><th>Estado</th></tr></thead><tbody>${filas}</tbody></table></div>${borrar}`;
  }
  // reparto a un grupo
  const g = p.grupo ? grupo(p.grupo) : null;
  const usados = new Map(S.partidosPena.filter((x) => x.temporada === p.temporada && x.tipo === 'reparto' && x.grupo && x.id !== p.id).map((x) => [x.grupo, x]));
  const selGrupo = ed ? `<select data-cambio="grupoPartido" data-id="${p.id}"><option value="">— elegir grupo —</option>${S.grupos.map((x) =>
    `<option value="${x.num}" ${p.grupo === x.num ? 'selected' : ''}>Grupo ${x.num}${usados.has(x.num) ? ' (ya va al ' + esc(usados.get(x.num).rival) + ')' : ''}</option>`).join('')}</select>` : '';
  const personas = g ? (g.personas || []) : [];
  const libres = Math.max(0, abs.length - personas.length);
  const extras = abs.slice(personas.length);
  const filas = personas.map((n, i) => {
    const so = socioPorNombre(n);
    const tel = so ? S.priv[so.num]?.telefono : '';
    const wa = ed && tel ? urlWhatsapp(tel, `Hola ${nombrePila(n)}, este partido te toca pase de la peña: Valencia - ${p.rival} (${fechaPartido(p.fecha)}). ¡Amunt!`) : '';
    return `<tr><td class="num">${i + 1}</td><td><b>${esc(n)}</b>${so ? ' <span class="nota peq">socio nº ' + so.num + '</span>' : ''}</td>
      <td>${wa ? `<a class="btn mini gris" href="${esc(wa)}" target="_blank" rel="noopener">WhatsApp</a>` : ''}</td></tr>`;
  }).join('');
  const filasExtra = extras.map((ab, i) => {
    const a = as.find((x) => x.abono_id === ab.id) || {};
    return `<tr><td class="num">${personas.length + i + 1}</td><td>${ed ? `<input value="${esc(a.persona || '')}" placeholder="Pase libre: ¿para quién?" style="width:100%" data-cambio="paseLibre" data-p="${p.id}" data-ab="${ab.id}">` : esc(a.persona || 'libre')}</td><td></td></tr>`;
  }).join('');
  return cab + `<div class="barra">${selGrupo}${g && ed ? `<button class="btn gris" data-acc="verGrupo" data-n="${g.num}">Editar personas del grupo ${g.num}</button>` : ''}</div>
    ${!g ? `<div class="tarjeta"><p>${ed ? 'Elige qué grupo va a este partido.' : 'Todavía no hay grupo asignado.'}</p>${borrar}</div>` : `
    <div class="kpis"><div class="kpi acento"><div class="et">Grupo</div><div class="val">${g.num}</div><div class="sub">${esc(g.nombre || '')}</div></div>
      <div class="kpi"><div class="et">Personas</div><div class="val">${personas.length}</div><div class="sub">de ${abs.length} pases</div></div>
      <div class="kpi"><div class="et">Pases libres</div><div class="val">${libres}</div><div class="sub">${libres ? 'puedes darlos a quien quieras' : 'no sobra ninguno'}</div></div></div>
    ${personas.length > abs.length ? `<div class="alerta roja">El grupo tiene ${personas.length} personas y solo hay ${abs.length} pases.</div>` : ''}
    <div class="barra"><button class="btn" data-acc="copiarPases" data-id="${p.id}">💬 Enviar lista por WhatsApp</button>
      <button class="btn gris" data-acc="avisoBus" data-l="Valencia" data-v="${esc(p.rival)}" data-f="${esc(p.fecha)}">🚌 Aviso autobús</button>${borrar}</div>
    <div class="tabla-env"><table><thead><tr><th class="num">#</th><th>Persona</th><th></th></tr></thead><tbody>${filas}${filasExtra}</tbody></table></div>`}`;
}
async function recargarPases(txt) { await cargarPases(); pintar(); if (txt) aviso(txt); }
CAMBIO.tipoPartido = async (el) => {
  const r = await sb.from('partidos_pena').update({ tipo: el.value }).eq('id', Number(el.dataset.id));
  if (fallo(r.error)) return; await registrar('Pases: tipo de partido', null, null, el.value); recargarPases('Guardado.');
};
CAMBIO.grupoPartido = async (el) => {
  const p = partidoPena(Number(el.dataset.id)), n = el.value ? Number(el.value) : null;
  const otro = n && S.partidosPena.find((x) => x.temporada === p.temporada && x.tipo === 'reparto' && x.grupo === n && x.id !== p.id);
  if (otro && !(await confirmar(`El grupo ${n} ya va al Valencia - ${otro.rival}. ¿Asignarlo también a este partido?`, { si: 'Sí, asignar' }))) { pintar(); return; }
  const r = await sb.from('partidos_pena').update({ grupo: n }).eq('id', p.id);
  if (fallo(r.error)) return;
  await registrar('Pases: grupo asignado', null, p.grupo ? 'Grupo ' + p.grupo : null, `${n ? 'Grupo ' + n : 'sin grupo'} · Valencia - ${p.rival}`);
  recargarPases(n ? `Grupo ${n} para el Valencia - ${p.rival}.` : 'Grupo quitado.');
};
ACC.asignarGruposLibres = async () => {
  const t = tempSel();
  const ahora = Date.now() - 3 * 3600000;
  const sinGrupo = S.partidosPena.filter((p) => p.temporada === t && p.tipo === 'reparto' && !p.grupo && new Date(p.fecha) >= ahora);
  const usados = new Set(S.partidosPena.filter((p) => p.temporada === t && p.tipo === 'reparto' && p.grupo).map((p) => p.grupo));
  const libres = S.grupos.filter((g) => !usados.has(g.num)).map((g) => g.num);
  if (!sinGrupo.length) return aviso('Los partidos que quedan ya tienen grupo.');
  if (!libres.length) return aviso('No quedan grupos libres esta temporada.', true);
  const plan = sinGrupo.slice(0, libres.length).map((p, i) => ({ p, n: libres[i] }));
  if (!(await confirmar(plan.map((x) => `Valencia - ${x.p.rival} → grupo ${x.n}`).join('\n'), { si: 'Asignar' }))) return;
  for (const x of plan) { const r = await sb.from('partidos_pena').update({ grupo: x.n }).eq('id', x.p.id); if (fallo(r.error)) return; }
  await registrar('Pases: grupos asignados', null, null, plan.map((x) => `${x.p.rival}=G${x.n}`).join(', '));
  recargarPases(`${plan.length} partido(s) con grupo.`);
};
CAMBIO.paseLibre = async (el) => {
  const pid = Number(el.dataset.p), ab = Number(el.dataset.ab), v = el.value.trim();
  const previo = S.asignaciones.find((a) => a.partido_id === pid && a.abono_id === ab);
  const r = !v ? (previo ? await sb.from('asignaciones').delete().eq('id', previo.id) : { error: null })
    : await sb.from('asignaciones').upsert({ partido_id: pid, abono_id: ab, persona: v, socio_num: null, estado: 'asignado' }, { onConflict: 'partido_id,abono_id' });
  if (fallo(r.error)) return; recargarPases('Guardado.');
};
ACC.copiarPases = async (b) => {
  const p = partidoPena(Number(b.dataset.id));
  const g = grupo(p.grupo);
  const extra = asigDe(p.id).filter((a) => a.persona).map((a) => a.persona);
  const lista = [...(g?.personas || []), ...extra].map((n, i) => `${i + 1}. ${n}`);
  const txt = `${WA_CABECERA}\n` +
    `🎟️ *PASES · GRUPO ${p.grupo}*\n\n` +
    `⚽ *VALENCIA CF* 🆚 *${mayus(p.rival)}*\n📅 ${fechaPartido(p.fecha)}\n\n` +
    `👥 *Van al partido:*\n${lista.join('\n')}\n\n` +
    (p.bus_salida ? `🚌 Autobús: *${p.bus_salida} h* · ${p.bus_lugar || LUGAR_BUS}\n\n` : '') +
    `${WA_PIE}`;
  enviarWhatsApp(txt);
};
ACC.verGrupo = (b) => {
  const g = grupo(Number(b.dataset.n));
  const ps = S.partidosPena.filter((p) => p.grupo === g.num && p.tipo === 'reparto');
  const partidos = ps.length ? ps.map((p) => `Valencia - ${esc(p.rival)} (${esc(fechaPartido(p.fecha))})`).join('<br>') : 'Sin partido asignado';
  if (!S.admin) return abrirModal(`<h2>Grupo ${g.num}</h2><p class="nota">${partidos}</p><ol>${(g.personas || []).map((n) => `<li>${esc(n)}</li>`).join('')}</ol>`, 'cajon');
  abrirModal(`<h2>Grupo ${g.num}</h2><p class="nota">${partidos}</p><div class="form">
    <div class="campo ancho"><label>Nombre o nota del grupo (opcional)</label><input id="g-nom" value="${esc(g.nombre || '')}"></div>
    <div class="campo ancho"><label>Personas: una por línea (máximo ${Math.min(NUM_PASES, abonosReparto().length)})</label>
      <textarea id="g-per" rows="14">${esc((g.personas || []).join('\n'))}</textarea></div></div>
    ${panelFamiliasGrupo(g)}
    <div class="acciones"><button class="btn rojo" data-acc="borrarGrupo" data-n="${g.num}">Borrar grupo</button><span style="flex:1"></span>
      <button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarGrupo" data-n="${g.num}">Guardar</button></div>`, 'cajon');
};
ACC.addFamiliaGrupo = (b) => {
  const fam = familiaDe(S.censo.find((c) => c.num === Number(b.dataset.num)));
  const ta = $('#g-per'), ya = ta.value.split('\n').map((x) => x.trim()).filter(Boolean);
  const faltan = fam.filter((c) => !ya.some((n) => mismaPersona(n, c.nombre))).map((c) => c.nombre);
  ta.value = [...ya, ...faltan].join('\n'); b.closest('.fam-g')?.classList.add('ok'); b.remove();
  aviso(faltan.length ? `Añadidos: ${faltan.join(', ')}. Pulsa Guardar.` : 'Ya estaban todos.');
};
ACC.guardarGrupo = async (b) => {
  const n = Number(b.dataset.n);
  const personas = val('g-per').split('\n').map((x) => x.trim().toUpperCase()).filter(Boolean);
  const r = await sb.from('grupos').update({ nombre: val('g-nom') || null, personas }).eq('num', n);
  if (fallo(r.error)) return;
  await registrar('Pases: grupo modificado', null, null, `Grupo ${n}: ${personas.length} personas`);
  cerrarModal(); recargarPases(`Grupo ${n} guardado.`);
};
ACC.nuevoGrupo = async () => {
  const n = Math.max(0, ...S.grupos.map((g) => g.num)) + 1;
  const r = await sb.from('grupos').insert({ num: n, personas: [] });
  if (fallo(r.error)) return; await cargarPases(); pintar(); ACC.verGrupo({ dataset: { n } });
};
ACC.borrarGrupo = async (b) => {
  const n = Number(b.dataset.n);
  if (!(await confirmar(`¿Borrar el grupo ${n}? Los partidos que lo tengan se quedarán sin grupo.`, { si: 'Borrar', peligro: true }))) return;
  const r = await sb.from('grupos').delete().eq('num', n);
  if (fallo(r.error)) return; cerrarModal(); recargarPases('Grupo borrado.');
};
async function guardarVenta(pid, ab, cambios) {
  const previo = S.asignaciones.find((a) => a.partido_id === pid && a.abono_id === ab) || {};
  const fila = { partido_id: pid, abono_id: ab, socio_num: null, comprador: previo.comprador ?? null, precio: previo.precio ?? null, estado: previo.estado || 'asignado', ...cambios };
  const r = (!fila.comprador && (fila.precio === null || fila.precio === '') && previo.id)
    ? await sb.from('asignaciones').delete().eq('id', previo.id)
    : await sb.from('asignaciones').upsert(fila, { onConflict: 'partido_id,abono_id' });
  if (fallo(r.error)) return; recargarPases('Guardado.');
}
CAMBIO.venta = (el) => guardarVenta(Number(el.dataset.p), Number(el.dataset.ab),
  { [el.dataset.campo]: el.dataset.campo === 'precio' ? (el.value === '' ? null : Number(el.value)) : (el.value.trim() || null) });
CAMBIO.estadoVenta = (el) => guardarVenta(Number(el.dataset.p), Number(el.dataset.ab), { estado: el.value });
ACC.nuevoPartidoPena = () => abrirModal(`<h2>Partido a mano</h2><p class="nota">Para Copa, amistosos o partidos que no salgan en el calendario.</p><div class="form">
  <div class="campo"><label>Fecha y hora</label><input id="pp-fecha" type="datetime-local"></div>
  <div class="campo"><label>Rival</label><input id="pp-rival"></div>
  <div class="campo"><label>Competición</label><input id="pp-comp" value="Copa del Rey"></div>
  <div class="campo"><label>Tipo</label><select id="pp-tipo"><option value="reparto">Reparto a grupo</option><option value="venta">Venta</option><option value="sin_pases">Sin pases</option></select></div></div>
  <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarPartidoPena">Guardar</button></div>`);
ACC.guardarPartidoPena = async () => {
  const f = val('pp-fecha'), rival = val('pp-rival');
  if (!f || !rival) return aviso('Pon la fecha y el rival.', true);
  const fecha = new Date(f).toISOString();
  const r = await sb.from('partidos_pena').insert({ fecha, rival, competicion: val('pp-comp') || null, temporada: temporadaDe(fecha), tipo: $('#pp-tipo').value }).select('id').single();
  if (fallo(r.error)) return;
  cerrarModal(); S.partidoSel = r.data.id; recargarPases('Partido añadido.');
};
ACC.borrarPartidoPena = async (b) => {
  if (!(await confirmar('¿Borrar este partido?', { si: 'Borrar', peligro: true }))) return;
  const r = await sb.from('partidos_pena').delete().eq('id', Number(b.dataset.id));
  if (fallo(r.error)) return; S.partidoSel = null; recargarPases('Partido borrado.');
};

// ======================================================================= PARTIDOS
VISTAS.partidos = () => {
  const F = S.futbol;
  if (!F) return `<div class="barra"><h1>Partidos del Valencia</h1></div><div class="tarjeta"><p class="nota">Cargando…</p></div>`;
  if (F.error) return `<div class="barra"><h1>Partidos del Valencia</h1></div><div class="tarjeta"><p>${F.error === 'sin_clave'
    ? 'Falta configurar la clave de football-data.org en el servidor.' : 'No se han podido cargar los partidos. Inténtalo más tarde.'}</p>
    ${S.admin ? '<button class="btn" data-acc="refrescarFutbol">Reintentar</button>' : ''}</div>`;
  const ps = [...(F.partidos || [])].sort((a, b) => new Date(a.fecha) - new Date(b.fecha));
  const prox = ps.find((m) => ['SCHEDULED', 'TIMED', 'IN_PLAY', 'PAUSED'].includes(m.estado));
  const jug = ps.filter((m) => m.estado === 'FINISHED');
  const v = jug.filter((m) => resultadoVcf(m) === 'V').length, e = jug.filter((m) => resultadoVcf(m) === 'E').length, d = jug.filter((m) => resultadoVcf(m) === 'D').length;
  const fila = (F.clasificacion || []).find((f) => esVcf(f.equipo));
  const nom = (eq) => `<span class="${esVcf(eq) ? 'vcf' : ''}">${esc(eq?.nombre || '')}</span>`;
  const cal = ps.map((m) => {
    const r = resultadoVcf(m);
    return `<div class="fila ${m === prox ? 'proximo' : ''}">
      <div class="fec">${new Date(m.fecha).toLocaleDateString('es-ES', { day: 'numeric', month: 'short' })}<br>${m.jornada ? 'J' + m.jornada : esc(m.competicion || '')}</div>
      <div class="loc">${nom(m.local)} ${imgEq(m.local)}</div>
      <div class="res">${m.gl !== null && m.gv !== null ? `${m.gl} - ${m.gv}` : `<span class="nota">${sinHora(m.fecha) ? 'por conf.' : new Date(m.fecha).toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })}</span>`}</div>
      <div class="vis">${imgEq(m.visitante)} ${nom(m.visitante)}</div>
      <div>${r ? `<span class="resultado r-${r}">${r}</span>` : m.estado === 'POSTPONED' ? '<span class="nota peq">apl.</span>'
        : !esVcf(m.local) ? '' : `<button class="bus-mini" title="Aviso autobús" data-acc="avisoBus" data-l="${esc(m.local?.nombre || '')}" data-v="${esc(m.visitante?.nombre || '')}" data-f="${esc(m.fecha)}">🚌</button>`}</div></div>`;
  }).join('');
  const tabla = (F.clasificacion || []).map((f) => `<tr class="${esVcf(f.equipo) ? 'vcf' : ''}"><td class="num">${f.pos}</td>
    <td><span style="display:inline-flex;align-items:center;gap:8px">${f.equipo?.crest ? `<img src="${esc(f.equipo.crest)}" alt="" style="width:20px;height:20px;object-fit:contain" loading="lazy">` : ''}${esc(f.equipo?.nombre || '')}</span></td>
    <td class="num">${f.pj}</td><td class="num">${f.g}</td><td class="num">${f.e}</td><td class="num">${f.p}</td><td class="num">${f.gf}:${f.gc}</td><td class="num">${f.dg > 0 ? '+' : ''}${f.dg}</td><td class="num"><b>${f.pts}</b></td></tr>`).join('');
  return `<div class="barra"><h1>Partidos del Valencia</h1>
    <div class="pestanas"><button class="${S.pestPartidos === 'calendario' ? 'activo' : ''}" data-acc="pestPartidos" data-p="calendario">Calendario</button>
      <button class="${S.pestPartidos === 'clasificacion' ? 'activo' : ''}" data-acc="pestPartidos" data-p="clasificacion">Clasificación</button></div></div>
  <div class="kpis">
    <div class="kpi acento"><div class="et">${esc(F.competicion?.nombre || 'Liga')}</div><div class="val">${fila ? fila.pos + 'º' : '—'}</div><div class="sub">${fila ? fila.pts + ' puntos' : F.enPrimera === false ? 'no está en la tabla' : ''}</div></div>
    <div class="kpi"><div class="et">Jugados</div><div class="val">${jug.length}</div><div class="sub">${v}V · ${e}E · ${d}D</div></div>
    <div class="kpi"><div class="et">Goles</div><div class="val">${fila ? fila.gf + ' : ' + fila.gc : '—'}</div><div class="sub">a favor : en contra</div></div>
    <div class="kpi"><div class="et">Próximo</div><div class="val" style="font-size:16px">${prox ? esc(esVcf(prox.local) ? prox.visitante?.nombre : prox.local?.nombre) : '—'}</div><div class="sub">${prox ? esc(fechaPartido(prox.fecha)) + (esVcf(prox.local) ? ' · en casa' : ' · fuera') : ''}</div></div>
  </div>
  ${S.pestPartidos === 'clasificacion'
    ? `<div class="tabla-env"><table><thead><tr><th class="num">#</th><th>Equipo</th><th class="num">PJ</th><th class="num">G</th><th class="num">E</th><th class="num">P</th><th class="num">Goles</th><th class="num">Dif</th><th class="num">Pts</th></tr></thead><tbody>${tabla}</tbody></table></div>`
    : `<div class="tarjeta lista-partidos">${cal || '<p class="nota">Sin partidos.</p>'}</div>`}
  <p class="nota">Datos de football-data.org · actualizado ${fechaHora(F.actualizado)}. Los resultados llegan con algo de retraso y solo incluye la liga.
    ${S.admin ? '<button class="enlace" data-acc="refrescarFutbol">Actualizar ahora</button>' : ''}</p>`;
};
// ---------- aviso de autobús por WhatsApp
const LUGAR_BUS = 'la Estación (Muro de Alcoy)';
// ---------- plantillas de WhatsApp
const WA_LINEA = '━━━━━━━━━━━━━━━━';
const WA_CABECERA = `🦇🧡🖤 *PEÑA VALENCIANISTA DE MURO* 🖤🧡🦇\n${WA_LINEA}`;
const WA_PIE = `${WA_LINEA}\n🔥 *¡AMUNT VALENCIA!* 🔥`;
const mayus = (t) => String(t || '').toUpperCase();
const precioBonito = (n) => { const v = Number(n); return Number.isInteger(v) ? v + ' €' : v.toFixed(2).replace('.', ',') + ' €'; };
const precioBusHabitual = () => { const v = Number(S.ajustes.precio_bus); return isFinite(v) && S.ajustes.precio_bus != null ? v : 15; };
function textoBus(d) {
  const f = new Date(d.fecha);
  const dia = f.toLocaleDateString('es-ES', { weekday: 'long', day: 'numeric', month: 'long' });
  const horaPartido = d.horaPartido || (sinHora(d.fecha) ? 'por confirmar' : f.toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' }));
  const local = /^valencia/i.test(d.local) ? 'VALENCIA CF' : mayus(d.local), visit = /^valencia/i.test(d.visitante) ? 'VALENCIA CF' : mayus(d.visitante);
  return `${WA_CABECERA}\n` +
    `🚌 *¡NOS VAMOS A MESTALLA!* 🏟️\n\n` +
    `⚽ *${local}* 🆚 *${visit}*\n` +
    `📅 ${dia.charAt(0).toUpperCase() + dia.slice(1)}\n` +
    `⏰ Partido: *${horaPartido}${/\d/.test(horaPartido) ? ' h' : ''}*\n\n` +
    `🚏 *SALIDA DEL AUTOBÚS*\n` +
    `👉 *${d.salida || '--:--'} h* · ${d.lugar}\n` +
    (d.precio !== '' && d.precio != null ? `💶 Precio: *${precioBonito(d.precio)}* ida y vuelta\n` : '') +
    (d.extra ? `\n📌 ${d.extra}\n` : '') +
    `\n⏱️ _¡Puntualidad, que el autobús no espera!_\n` +
    `${WA_PIE}`;
}
ACC.avisoBus = (b) => {
  const d = { local: b.dataset.l, visitante: b.dataset.v, fecha: b.dataset.f };
  S._bus = d;
  const conHora = !sinHora(d.fecha);
  abrirModal(`<h2>🚌 Aviso de autobús</h2><p class="nota">${esc(d.local)} - ${esc(d.visitante)} · ${esc(fechaPartido(d.fecha))}</p>
    <div class="form">
      <div class="campo"><label>Hora de salida del autobús</label><input id="bus-salida" type="time" step="300"></div>
      ${conHora ? '' : '<div class="campo"><label>Hora del partido (aún sin confirmar)</label><input id="bus-hpart" type="time" step="300"></div>'}
      <div class="campo ancho"><label>Lugar de salida</label><input id="bus-lugar" value="${esc(LUGAR_BUS)}"></div>
      <div class="campo ancho"><label>Precio del viaje (ida y vuelta)</label>
        <div class="precio-bus"><b id="bus-precio-txt">${esc(precioBonito(precioBusHabitual()))}</b>
          <details id="bus-precio-det"><summary>✏️ Modificar precio del viaje</summary>
            <div class="precio-edit"><input id="bus-precio" type="number" min="0" step="0.5" value="${precioBusHabitual()}" inputmode="decimal"> €
              <label class="chk"><input type="checkbox" id="bus-precio-fijo"> Guardar como precio habitual</label>
              <label class="chk"><input type="checkbox" id="bus-precio-no"> No poner precio en el mensaje</label></div>
          </details></div></div>
      <div class="campo ancho"><label>Algo más (opcional: plazas, hasta cuándo apuntarse…)</label><input id="bus-extra" placeholder="Ej.: Apuntaos antes del jueves en el bar."></div>
      <div class="campo ancho"><label>Así quedará el mensaje</label><textarea id="bus-txt" rows="17" readonly></textarea></div>
    </div>
    <p class="nota">«Enviar por WhatsApp» abre WhatsApp con el mensaje <b>ya escrito</b>: eliges el grupo de la peña y pulsas enviar ➤.</p>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cerrar</button><button class="btn gris" data-acc="copiarBus">Copiar</button>
      <button class="btn" data-acc="enviarBus">💬 Enviar por WhatsApp</button></div>`);
  const pintarTxt = () => {
    const sinPrecio = $('#bus-precio-no').checked, pv = $('#bus-precio').value;
    $('#bus-precio-txt').textContent = sinPrecio ? 'Sin precio en el mensaje' : (pv === '' ? '—' : precioBonito(pv));
    $('#bus-txt').value = textoBus({ ...d, salida: $('#bus-salida').value, horaPartido: $('#bus-hpart')?.value || '', lugar: $('#bus-lugar').value.trim() || LUGAR_BUS, extra: $('#bus-extra').value.trim(), precio: sinPrecio || pv === '' ? null : Number(pv) });
  };
  ['#bus-salida', '#bus-hpart', '#bus-lugar', '#bus-extra', '#bus-precio'].forEach((q) => $(q)?.addEventListener('input', pintarTxt));
  $('#bus-precio-no').addEventListener('change', pintarTxt);
  pintarTxt();
  $('#bus-salida').focus();
};
function busListo() {
  if (!$('#bus-salida').value) { aviso('Pon la hora de salida del autobús.', true); $('#bus-salida').focus(); return false; }
  const d = S._bus;
  const pv = $('#bus-precio').value, precio = $('#bus-precio-no').checked || pv === '' ? null : Number(pv);
  if (precio != null && (!(precio >= 0) || precio > 500)) { aviso('El precio del viaje no es válido.', true); return false; }
  if (d && esVcfNombre(d.local)) sb.rpc('guardar_bus', { p_fecha: d.fecha, p_rival: d.visitante, p_salida: $('#bus-salida').value, p_lugar: $('#bus-lugar').value.trim() || LUGAR_BUS, p_precio: precio }).then(() => {});
  if ($('#bus-precio-fijo').checked && precio != null && precio !== precioBusHabitual()) {
    sb.rpc('guardar_precio_bus', { p_precio: precio }).then(({ error }) => { if (!error) { S.ajustes.precio_bus = String(precio); aviso(`Precio habitual del viaje: ${precioBonito(precio)}.`); } });
  }
  return true;
}
// Abre WhatsApp con el mensaje ya escrito: solo hay que elegir el grupo y pulsar enviar
function enviarWhatsApp(txt) {
  window.open('https://api.whatsapp.com/send?text=' + encodeURIComponent(txt), '_blank', 'noopener');
  aviso('Elige el grupo de la peña y pulsa enviar ➤. El mensaje ya va escrito.');
}
const esVcfNombre = (n) => /^valencia/i.test(String(n || '').trim());
ACC.copiarBus = async () => {
  if (!busListo()) return;
  try { await navigator.clipboard.writeText($('#bus-txt').value); aviso('Mensaje copiado. Pégalo en el grupo de WhatsApp.'); }
  catch { $('#bus-txt').select(); aviso('Selecciona el texto y cópialo (Ctrl+C).'); }
};
async function guardarGrupoWa() {
  const el = $('#bus-grupo');
  if (!el) return;
  const v = el.value.trim();
  if (v && !/^https:\/\/chat\.whatsapp\.com\/[A-Za-z0-9]+/.test(v)) { aviso('El enlace del grupo debe empezar por https://chat.whatsapp.com/', true); throw new Error('enlace'); }
  if (v === (S.ajustes.grupo_whatsapp || '')) return;
  const r = await sb.from('ajustes_publicos').upsert({ clave: 'grupo_whatsapp', valor: v || null });
  if (!r.error) S.ajustes.grupo_whatsapp = v || null;
}
ACC.enviarBus = async () => {
  if (!busListo()) return;
  enviarWhatsApp($('#bus-txt').value);
};
ACC.pestPartidos = (b) => { S.pestPartidos = b.dataset.p; pintar(); };
ACC.refrescarFutbol = async () => { aviso('Actualizando partidos…'); await cargarFutbol(true); aviso('Partidos actualizados.'); };

// ======================================================================= SOCIOS
VISTAS.socios = () => {
  const b = S.busca.toLowerCase();
  const lista = S.socios.filter((s) =>
    (S.filtroSocios === 'todos' || (S.filtroSocios === 'activos') === s.activo) &&
    (!b || s.nombre.toLowerCase().includes(b) || String(s.num) === b));
  const cuentas = {};
  if (S.admin) for (const p of Object.values(S.priv)) if (p.iban) cuentas[p.iban] = (cuentas[p.iban] || 0) + 1;
  const filas = lista.map((s) => {
    const ib = ibanDe(s);
    const bc = banco(s.entidad);
    return `<tr class="clic ${s.activo ? '' : 'baja'}" data-acc="editarSocio" data-num="${s.num}">
      <td class="num">${s.num}</td><td><b>${esc(s.nombre)}</b>${s.observaciones ? `<div class="nota peq">${esc(s.observaciones)}</div>` : ''}</td>
      <td class="mono">${esc(S.admin ? ibanBonito(ib) : s.iban_mask || '')}${S.admin && cuentas[ib] > 1 ? ' <span class="etq e-Pendiente">compartida</span>' : ''}</td>
      <td>${esc(bc ? bc.banco : s.entidad || '')}</td>
      <td class="cen">${s.iban_ok ? '<span class="ok">✓</span>' : '<span class="mal">✗</span>'}</td>
      <td class="mono">${esc(s.mandato_ref || '')}</td><td>${fecha(s.mandato_fecha)}</td>
      <td>${s.activo ? 'Activo' : 'Baja ' + esc(s.baja_temporada || '')}</td>
      ${S.admin ? `<td>${esc(S.priv[s.num]?.telefono || '')}</td>` : ''}
    </tr>`;
  }).join('');
  return `${S.admin ? `<div class="alerta" style="display:flex;flex-wrap:wrap;gap:8px;align-items:center">📝 <span style="flex:1">${S.altas.length ? `<b>${S.altas.length} solicitud(es) de alta</b> esperando revisión.` : 'Los nuevos socios pueden darse de alta ellos mismos con el formulario.'}</span>
      ${S.altas.length ? '<button class="btn mini" data-acc="verAltas">Revisar solicitudes</button>' : ''}
      ${S.gestiones.length ? `<button class="btn mini" data-acc="verGestiones">Revisar ${S.gestiones.length} petición(es)</button>` : ''}<button class="btn mini gris" data-acc="formularioAlta">Enviar formulario por WhatsApp</button><button class="btn mini" data-acc="enviarMiPena">📲 Enviar «Mi peña» al grupo</button></div>` : ''}
  <div class="barra">${volver}<h1>Socios domiciliados</h1>
    <input type="search" class="buscador" placeholder="Buscar por nombre o nº" value="${esc(S.busca)}" data-tecleo="buscar">
    <div class="segm">${['activos', 'bajas', 'todos'].map((f) => `<button class="${S.filtroSocios === f ? 'activo' : ''}" data-acc="filtroSociosB" data-f="${f}">${f[0].toUpperCase() + f.slice(1)}</button>`).join('')}</div>
    ${S.admin ? '<button class="btn" data-acc="altaSocio">+ Alta de socio</button>' : ''}</div>
    <p class="nota">${S.admin ? 'Pulsa en un socio para ver su ficha, cambiar datos o darle de baja.' : 'Pulsa en un socio para ver su ficha. Los IBAN aparecen ocultos.'} Pulsa en una columna para ordenar.</p>
    <div class="tabla-env"><table><thead><tr><th class="num" data-orden>Nº</th><th data-orden>Nombre</th><th>IBAN</th><th data-orden>Banco</th><th class="cen" data-orden>IBAN</th><th data-orden>Mandato</th><th>Firma</th><th data-orden>Estado</th>${S.admin ? '<th>Teléfono</th>' : ''}</tr></thead>
    <tbody>${filas || '<tr><td colspan="9">Ningún socio coincide.</td></tr>'}</tbody></table></div>`;
};
TECLEO.buscar = (el) => {
  S.busca = el.value;
  const pos = el.selectionStart;
  app.innerHTML = VISTAS.socios();
  const n = app.querySelector('input[type=search]');
  n.focus(); n.setSelectionRange(pos, pos);
};
CAMBIO.filtroSocios = (el) => { S.filtroSocios = el.value; pintar(); };
ACC.filtroSociosB = (b) => { S.filtroSocios = b.dataset.f; pintar(); };
TECLEO.ibanForm = (el) => {
  const s = limpiarIban(el.value), out = $('#iban-check');
  if (!out) return;
  if (!s) { out.textContent = ''; return; }
  const bc = banco(s.slice(4, 8));
  const otro = S.socios.find((x) => S.priv[x.num]?.iban === s && String(x.num) !== el.dataset.num);
  out.innerHTML = (ibanValido(s) ? '<span class="ok">IBAN correcto</span>' : '<span class="mal">IBAN incorrecto</span>') +
    (bc ? ` · ${esc(bc.banco)} (${esc(bc.bic || 'sin BIC')})` : s.length >= 8 ? ' · <span class="mal">banco no está en la lista</span>' : '') +
    (otro ? ` · <span class="mal">ya lo usa ${esc(otro.nombre)}</span>` : '');
};
function formSocio(s = null) {
  const p = s ? S.priv[s.num] || {} : {};
  const t = activa();
  const cuotaAct = s ? S.cuotas.find((c) => c.socio_num === s.num && c.temporada === t.nombre) : null;
  return `<div class="form">
    <div class="campo ancho"><label>Nombre y apellidos</label><input id="f-nombre" value="${esc(s?.nombre || '')}"></div>
    <div class="campo ancho"><label>IBAN</label><input id="f-iban" class="mono" value="${esc(ibanBonito(p.iban || ''))}" data-tecleo="ibanForm" data-num="${s?.num || ''}">
      <div class="ayuda" id="iban-check"></div></div>
    <div class="campo"><label>Teléfono</label><input id="f-tel" value="${esc(p.telefono || '')}" inputmode="tel"></div>
    <div class="campo"><label>Email</label><input id="f-email" type="email" value="${esc(p.email || '')}"></div>
    <div class="campo"><label>Fecha firma del mandato</label><input id="f-firma" type="date" value="${esc(s?.mandato_fecha || hoyIso())}"></div>
    ${s ? '' : `<div class="campo"><label>Personas (temporada ${esc(t.nombre)})</label><input id="f-pers" type="number" min="0" max="20" value="1"></div>`}
    <div class="campo ancho"><label>Observaciones</label><textarea id="f-obs" rows="2">${esc(s?.observaciones || '')}</textarea></div>
    ${s && cuotaAct ? `<div class="campo ancho nota">Cuota ${esc(t.nombre)}: ${cuotaAct.personas} persona(s) · ${etq(cuotaAct.estado)}</div>` : ''}
  </div>`;
}
ACC.altaSocio = () => {
  const n = Math.max(0, ...S.socios.map((s) => s.num)) + 1;
  const m = Math.max(0, ...S.socios.map((s) => Number(String(s.mandato_ref || '').replace(/\D/g, '')) || 0)) + 1;
  abrirModal(`<h2>Alta de socio</h2><p class="nota">Se le asignará el nº ${n} y la referencia de mandato CL${String(m).padStart(3, '0')}.</p>
    ${formSocio()}<div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarAlta">Guardar alta</button></div>`);
};
ACC.guardarAlta = async (b) => {
  const nombre = val('f-nombre').toUpperCase().replace(/\s+/g, ' ');
  const iban = limpiarIban(val('f-iban'));
  const pers = Number(val('f-pers') || 1);
  if (!nombre) return aviso('Falta el nombre.', true);
  if (S.socios.some((s) => s.nombre === nombre)) return aviso('Ya hay un socio con ese nombre.', true);
  if (!ibanValido(iban)) return aviso('El IBAN no es correcto.', true);
  const otro = S.socios.find((x) => S.priv[x.num]?.iban === iban);
  if (otro && !(await confirmar(`Ese IBAN ya lo usa ${otro.nombre}. ¿Pagan desde la misma cuenta?`))) return;
  b.disabled = true;
  const num = Math.max(0, ...S.socios.map((s) => s.num)) + 1;
  const mand = 'CL' + String(Math.max(0, ...S.socios.map((s) => Number(String(s.mandato_ref || '').replace(/\D/g, '')) || 0)) + 1).padStart(3, '0');
  const t = activa();
  let r = await sb.from('socios').insert({ num, nombre, mandato_ref: mand, mandato_fecha: val('f-firma') || hoyIso(), alta_temporada: t.nombre, activo: true, observaciones: val('f-obs') || null });
  if (fallo(r.error)) { b.disabled = false; return; }
  r = await sb.from('socios_privado').insert({ num, iban, telefono: val('f-tel') || null, email: val('f-email') || null });
  if (fallo(r.error)) { b.disabled = false; return; }
  if (pers > 0 && !t.cerrada) await sb.from('cuotas').insert({ temporada: t.nombre, socio_num: num, personas: pers, estado: 'Pendiente' });
  await registrar('Alta', nombre, null, `Nº ${num} · ${mand}`);
  cerrarModal(); await cargar(); pintar();
  aviso(`Alta guardada: ${nombre} (nº ${num}, mandato ${mand}). Recuerda guardar la orden de domiciliación firmada.`);
};
ACC.editarSocio = (el) => {
  const s = socio(Number(el.dataset.num));
  if (!S.admin) return fichaLectura(s);
  const hist = S.cuotas.filter((c) => c.socio_num === s.num).sort((a, b) => a.temporada.localeCompare(b.temporada));
  const ab = S.abonos.filter((a) => a.socio_num === s.num);
  abrirModal(`<h2>Nº ${s.num} · ${esc(s.nombre)}</h2>
    <p class="nota">Mandato ${esc(s.mandato_ref || '')} · alta ${esc(s.alta_temporada || '')} · ${s.activo ? 'Activo' : 'De baja desde ' + esc(s.baja_temporada || '')}</p>
    ${formSocio(s)}
    <h2>Cuotas</h2><div class="tabla-env"><table><thead><tr><th>Temporada</th><th class="cen">Personas</th><th class="num">Importe</th><th>Estado</th></tr></thead><tbody>
    ${hist.map((c) => `<tr><td>${esc(c.temporada)}</td><td class="cen">${c.personas}</td><td class="num">${eur(importe(c))}</td><td>${etq(c.estado)}</td></tr>`).join('') || '<tr><td colspan="4">Sin cuotas</td></tr>'}
    </tbody></table></div>
    ${lineaGrupoSocio(s)}
    ${ab.length ? `<p class="nota">Abonos a su nombre: ${ab.map((a) => esc(a.titular) + ' (' + esc(a.num_abonado) + ')').join(', ')}</p>` : ''}
    ${bloqueNota('s:' + s.num)}
    <div class="acciones">
      ${s.activo ? `<button class="btn rojo" data-acc="bajaSocio" data-num="${s.num}">Dar de baja</button>` : `<button class="btn negro" data-acc="reactivarSocio" data-num="${s.num}">Reactivar</button>`}
      <button class="btn gris" data-acc="enlaceGestion" data-num="${s.num}">📲 Enviar su enlace de gestiones</button>
      <button class="btn gris" data-acc="verMiPena" data-num="${s.num}">👁 Ver su Mi peña</button>
      <button class="btn gris" data-acc="bloqueoMiPena" data-num="${s.num}">${S.bloqueos.has(s.num) ? '✅ Activar su Mi peña' : '🚫 Desactivar su Mi peña'}</button>
      <button class="btn gris" style="color:#b3261e" data-acc="borrarSocio" data-num="${s.num}">🗑 Borrar definitivamente</button>
      <span style="flex:1"></span>
      <button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarSocio" data-num="${s.num}">Guardar cambios</button></div>`, 'cajon');
  TECLEO.ibanForm($('#f-iban'));
};
function fichaLectura(s) {
  const hist = S.cuotas.filter((c) => c.socio_num === s.num).sort((a, b) => a.temporada.localeCompare(b.temporada));
  const ab = S.abonos.filter((a) => a.socio_num === s.num);
  abrirModal(`<h2>Nº ${s.num} · ${esc(s.nombre)}</h2>
    <p class="nota">${s.activo ? 'Activo' : 'De baja desde ' + esc(s.baja_temporada || '')} · alta ${esc(s.alta_temporada || '')} · IBAN ${esc(s.iban_mask || '—')} ${s.iban_ok ? '<span class="ok">✓</span>' : '<span class="mal">✗</span>'}</p>
    ${s.observaciones ? `<p class="nota">${esc(s.observaciones)}</p>` : ''}
    <h2>Cuotas</h2><div class="tabla-env"><table><thead><tr><th>Temporada</th><th class="cen">Personas</th><th class="num">Importe</th><th>Estado</th></tr></thead><tbody>
    ${hist.map((c) => `<tr><td>${esc(c.temporada)}</td><td class="cen">${c.personas}</td><td class="num">${eur(importe(c))}</td><td>${etq(c.estado)}</td></tr>`).join('') || '<tr><td colspan="4">Sin cuotas</td></tr>'}
    </tbody></table></div>
    ${lineaGrupoSocio(s)}
    ${ab.length ? `<p class="nota">Abonos a su nombre: ${ab.map((a) => esc(a.titular) + ' (' + esc(a.num_abonado) + ')').join(', ')}</p>` : ''}`, 'cajon');
}
ACC.guardarSocio = async (b) => {
  const s = socio(Number(b.dataset.num)), p = S.priv[s.num] || {};
  const nombre = val('f-nombre').toUpperCase().replace(/\s+/g, ' ');
  const iban = limpiarIban(val('f-iban'));
  if (!nombre) return aviso('Falta el nombre.', true);
  if (nombre !== s.nombre && S.socios.some((x) => x.nombre === nombre)) return aviso('Ya hay un socio con ese nombre.', true);
  if (iban && !ibanValido(iban) && !(await confirmar('El IBAN no es correcto. ¿Guardarlo igualmente? No entrará en la remesa.'))) return;
  b.disabled = true;
  let r = await sb.from('socios').update({ nombre, mandato_fecha: val('f-firma') || null, observaciones: val('f-obs') || null }).eq('num', s.num);
  if (fallo(r.error)) { b.disabled = false; return; }
  r = await sb.from('socios_privado').upsert({ num: s.num, iban, telefono: val('f-tel') || null, email: val('f-email') || null });
  if (fallo(r.error)) { b.disabled = false; return; }
  if (nombre !== s.nombre) await registrar('Cambio de nombre', nombre, s.nombre, nombre);
  if (iban !== (p.iban || '')) await registrar('Cambio de IBAN', nombre, mascara(p.iban), mascara(iban));
  cerrarModal(); await cargar(); pintar(); aviso('Cambios guardados.');
};
// ======================================================================= ALTAS POR FORMULARIO
const urlAlta = () => location.origin + location.pathname.replace(/[^/]*$/, '') + 'alta.html';
ACC.formularioAlta = () => {
  const msg = `${WA_CABECERA}\n` +
    `🙌 *¡HAZTE SOCIO DE LA PEÑA!*\n\n` +
    `Rellena el formulario desde el móvil, solo son *2 minutos* ⏱️\n\n` +
    `👉 ${urlAlta()}\n\n` +
    `📝 Tus datos y los de tu familia\n` +
    `🏦 La cuenta para domiciliar la cuota (*${eur(activa().precio)}* por persona y temporada)\n` +
    `✍️ Firma con el dedo… ¡y listo!\n\n` +
    `🎟️ Pases para Mestalla · 🚌 Autobús · 🍻 Comidas y buen ambiente\n` +
    `${WA_PIE}`;
  abrirModal(`<h2>📲 Formulario de alta</h2>
    <p>El nuevo socio rellena sus datos, su IBAN y firma la orden de domiciliación desde el móvil. A ti te llega aquí para revisarlo y aprobarlo con un botón.</p>
    <div class="form"><div class="campo ancho"><label>Enlace del formulario</label><input readonly value="${esc(urlAlta())}" onclick="this.select()"></div>
    <div class="campo ancho"><label>Mensaje para enviar</label><textarea id="alta-msg" rows="15">${esc(msg)}</textarea></div></div>
    <div class="acciones" style="flex-wrap:wrap">
      <button class="btn gris" data-acc="condicionesAlta">Condiciones y altas abiertas/cerradas</button><span style="flex:1"></span>
      <a class="btn gris" href="${esc(urlAlta())}" target="_blank" rel="noopener">Ver formulario</a>
      <button class="btn gris" data-acc="copiarAlta">Copiar</button>
      <button class="btn" data-acc="whatsappAlta">Enviar por WhatsApp</button></div>`);
};
ACC.copiarAlta = async () => { try { await navigator.clipboard.writeText($('#alta-msg').value); aviso('Mensaje copiado.'); } catch { $('#alta-msg').select(); } };
ACC.whatsappAlta = () => enviarWhatsApp($('#alta-msg').value);
ACC.condicionesAlta = () => {
  const abiertas = S.ajustes.altas_abiertas !== 'no';
  abrirModal(`<h2>Condiciones del formulario de alta</h2>
    <div class="form"><div class="campo ancho"><label><input type="checkbox" id="alta-abiertas" ${abiertas ? 'checked' : ''}> Formulario abierto (se aceptan altas)</label></div>
    <div class="campo ancho"><label>Texto de condiciones <span class="nota">(déjalo vacío para usar el texto por defecto: ${eur(activa().precio)} por persona y temporada, cobro anual domiciliado…)</span></label>
    <textarea id="alta-cond" rows="8" placeholder="Texto por defecto">${esc(S.ajustes.condiciones_alta || '')}</textarea></div></div>
    <p class="nota">El texto legal de la orden de domiciliación SEPA (derecho a devolución en 8 semanas) se añade siempre automáticamente. El precio sale de la temporada activa.</p>
    <div class="acciones"><button class="btn gris" data-acc="formularioAlta">Volver</button><button class="btn" data-acc="guardarCondAlta">Guardar</button></div>`);
};
ACC.guardarCondAlta = async () => {
  const filas = [{ clave: 'altas_abiertas', valor: $('#alta-abiertas').checked ? 'si' : 'no' }, { clave: 'condiciones_alta', valor: val('alta-cond') || null }];
  const r = await sb.from('ajustes_publicos').upsert(filas);
  if (fallo(r.error)) return;
  await cargarAjustes(); aviso('Guardado.'); ACC.formularioAlta();
};
ACC.verAltas = () => {
  if (!S.altas.length) return aviso('No hay solicitudes pendientes.');
  abrirModal(`<h2>Solicitudes de alta (${S.altas.length})</h2>
    <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Nombre</th><th class="cen">Personas</th><th>Teléfono</th><th class="cen">IBAN</th><th></th></tr></thead><tbody>
    ${S.altas.map((a) => `<tr class="clic" data-acc="verAlta" data-id="${a.id}"><td>${fechaHora(a.creado)}</td><td><b>${esc(a.nombre)}</b></td><td class="cen">${a.personas}</td>
      <td>${esc(a.telefono || '')}</td><td class="cen">${ibanValido(a.iban) ? '<span class="ok">✓</span>' : '<span class="mal">✗</span>'}</td><td><button class="btn mini">Revisar</button></td></tr>`).join('')}
    </tbody></table></div>`, 'cajon');
};
const altaPorId = (id) => S.altas.find((a) => a.id === Number(id));
ACC.verAlta = (b) => {
  const a = altaPorId(b.dataset.id);
  const parecido = S.socios.find((x) => mismoNombre(x.nombre, a.nombre));
  const otraCuenta = S.socios.find((x) => S.priv[x.num]?.iban === limpiarIban(a.iban));
  abrirModal(`<h2>${esc(a.nombre)}</h2><p class="nota">Solicitud del ${fechaHora(a.creado)}</p>
    ${parecido ? `<div class="alerta">Ya hay un socio con un nombre parecido: <b>${esc(parecido.nombre)}</b> (nº ${parecido.num}${parecido.activo ? '' : ', de baja'}).</div>` : ''}
    ${otraCuenta ? `<div class="alerta">Esa cuenta ya la usa <b>${esc(otraCuenta.nombre)}</b>.</div>` : ''}
    <div class="form">
      <div class="campo ancho"><label>Nombre y apellidos</label><input id="al-nombre" value="${esc(a.nombre)}"></div>
      <div class="campo"><label>Teléfono</label><input id="al-tel" value="${esc(a.telefono || '')}"></div>
      <div class="campo"><label>Correo</label><input id="al-email" value="${esc(a.email || '')}"></div>
      <div class="campo"><label>DNI</label><input id="al-dni" value="${esc(a.dni || '')}"></div>
      <div class="campo"><label>Dirección</label><input id="al-dir" value="${esc([a.direccion, a.poblacion].filter(Boolean).join(', '))}"></div>
      <div class="campo"><label>Personas</label><input id="al-pers" type="number" min="1" max="20" value="${a.personas}"></div>
      <div class="campo"><label>IBAN ${ibanValido(a.iban) ? '<span class="ok">✓</span>' : '<span class="mal">✗ revisar</span>'}</label><input id="al-iban" class="mono" value="${esc(ibanBonito(a.iban))}"></div>
      <div class="campo ancho"><label>Titular de la cuenta</label><input id="al-titular" value="${esc(a.titular || '')}"></div>
      ${acompAlta(a).map((x, i) => `<div class="campo ancho acomp-al"><label>👤 Acompañante ${i + 1}</label><div class="fila-ac">
        <input class="al-ac-nom" value="${esc(x.nombre || '')}" placeholder="Nombre y apellidos"><input class="al-ac-dni" value="${esc(x.dni || '')}" placeholder="DNI">
        <label class="chk"><input type="checkbox" class="al-ac-nino" ${x.nino ? 'checked' : ''}> menor</label></div></div>`).join('')}
    </div>
    <p style="margin:10px 0 4px"><b>Firma</b> · aceptó las condiciones (${eur(Number(a.precio || 0))} por persona)</p>
    <img src="${esc(a.firma)}" alt="Firma" style="max-width:100%;height:110px;border:1px solid var(--borde);border-radius:8px;background:#fff">
    <div class="acciones" style="flex-wrap:wrap"><button class="btn rojo" data-acc="rechazarAlta" data-id="${a.id}">Rechazar</button>
      <button class="btn gris" data-acc="imprimirMandato" data-id="${a.id}">Imprimir / PDF de la orden firmada</button><span style="flex:1"></span>
      <button class="btn gris" data-acc="verAltas">Volver</button><button class="btn" data-acc="aprobarAlta" data-id="${a.id}">✓ Aprobar y dar de alta</button></div>`, 'cajon');
};
function htmlMandato(a, num, mand) {
  return `<div style="font-family:Arial,sans-serif;font-size:12px;line-height:1.5;max-width:720px;margin:0 auto;color:#000">
    <h2 style="font-size:16px;margin:0 0 4px">Orden de domiciliación de adeudo directo SEPA</h2>
    <p style="margin:0 0 10px">Referencia de la orden: <b>${esc(mand || 'pendiente')}</b>${num ? ` · Socio nº ${num}` : ''} · Tipo de pago: recurrente</p>
    <p style="white-space:pre-line;border:1px solid #999;padding:8px">${esc(a.texto_condiciones || '')}</p>
    <table style="width:100%;border-collapse:collapse;margin-top:8px" border="1" cellpadding="5">
      <tr><td style="width:35%">Nombre del deudor</td><td><b>${esc(a.nombre)}</b></td></tr>
      <tr><td>Titular de la cuenta</td><td>${esc(a.titular || a.nombre)}</td></tr>
      <tr><td>DNI</td><td>${esc(a.dni || '')}</td></tr>
      <tr><td>Dirección</td><td>${esc([a.direccion, a.poblacion].filter(Boolean).join(', '))}</td></tr>
      <tr><td>Teléfono / correo</td><td>${esc([a.telefono, a.email].filter(Boolean).join(' · '))}</td></tr>
      <tr><td>IBAN</td><td style="font-family:monospace">${esc(ibanBonito(a.iban))}</td></tr>
      <tr><td>Personas · cuota</td><td>${a.personas} × ${eur(Number(a.precio || 0))} por temporada</td></tr>
      ${acompAlta(a).length ? `<tr><td>Acompañantes</td><td>${acompAlta(a).map((x) => esc(x.nombre) + (x.dni ? ' · ' + esc(x.dni) : '') + (x.nino ? ' (menor)' : '')).join('<br>')}</td></tr>` : ''}
      <tr><td>Fecha y lugar de firma</td><td>${fechaHora(a.creado)} · firmado electrónicamente en el formulario web</td></tr>
      <tr><td>Firma del deudor</td><td><img src="${esc(a.firma)}" style="height:90px"></td></tr>
    </table></div>`;
}
ACC.imprimirMandato = (b) => { const a = altaPorId(b.dataset.id); imprimir(htmlMandato(a, a.socio_num, null)); };
ACC.rechazarAlta = async (b) => {
  const a = altaPorId(b.dataset.id);
  if (!(await confirmar(`¿Rechazar la solicitud de ${a.nombre}? Se borrarán sus datos bancarios y su firma.`, { si: 'Rechazar', peligro: true }))) return;
  const r = await sb.from('solicitudes_alta').update({ estado: 'rechazada', revisado: new Date().toISOString(), iban: '-', firma: '-' }).eq('id', a.id);
  if (fallo(r.error)) return;
  await registrar('Alta rechazada', a.nombre);
  await cargar(); pintar(); S.altas.length ? ACC.verAltas() : cerrarModal(); aviso('Solicitud rechazada.');
};
ACC.aprobarAlta = async (b) => {
  const a = altaPorId(b.dataset.id);
  const nombre = val('al-nombre').toUpperCase(), iban = limpiarIban(val('al-iban')), pers = Math.max(0, Number(val('al-pers')) || 1);
  if (!nombre) return aviso('Falta el nombre.', true);
  if (!ibanValido(iban)) return aviso('El IBAN no es correcto. Corrígelo antes de aprobar.', true);
  if (S.socios.some((x) => x.nombre === nombre)) return aviso('Ya hay un socio con ese nombre exacto.', true);
  b.disabled = true;
  const t = activa();
  const num = Math.max(0, ...S.socios.map((x) => x.num)) + 1;
  const mand = 'CL' + String(Math.max(0, ...S.socios.map((x) => Number(String(x.mandato_ref || '').replace(/\D/g, '')) || 0)) + 1).padStart(3, '0');
  const acompL = [...document.querySelectorAll('.acomp-al')].map((el) => ({ nombre: el.querySelector('.al-ac-nom').value.trim().toUpperCase().replace(/\s+/g, ' '), dni: el.querySelector('.al-ac-dni').value.trim().toUpperCase(), nino: el.querySelector('.al-ac-nino').checked })).filter((x) => x.nombre);
  const acomp = acompL.map((x) => x.nombre).join(', ');
  const obs = [acomp ? 'Con: ' + acomp.replace(/\n+/g, ', ') : '', val('al-dni') ? 'DNI ' + val('al-dni') : '', val('al-dir'), 'Alta por formulario web'].filter(Boolean).join(' · ');
  let r = await sb.from('socios').insert({ num, nombre, mandato_ref: mand, mandato_fecha: a.creado.slice(0, 10), alta_temporada: t.nombre, activo: true, observaciones: obs.slice(0, 500) });
  if (fallo(r.error)) { b.disabled = false; return; }
  r = await sb.from('socios_privado').insert({ num, iban, telefono: val('al-tel') || null, email: val('al-email') || null });
  if (fallo(r.error)) { b.disabled = false; return; }
  if (pers > 0 && !t.cerrada) await sb.from('cuotas').insert({ temporada: t.nombre, socio_num: num, personas: pers, estado: 'Pendiente' });
  await sb.from('solicitudes_alta').update({ estado: 'aprobada', revisado: new Date().toISOString(), socio_num: num }).eq('id', a.id);
  const numLista = Math.max(0, ...S.censo.map((c) => c.num)) + 1;
  await sb.from('censo').insert({ num: numLista, alta_temporada: activa()?.nombre || null, antiguedad: Math.max(0, ...S.censo.map((c) => c.antiguedad || 0)) + 1, nombre, dni: (val('al-dni') || a.dni || '').toUpperCase() || null,
    direccion: (a.direccion || val('al-dir') || '').toUpperCase() || null, poblacion: (a.poblacion || '').toUpperCase() || null, telefono: val('al-tel') || a.telefono || null, socio_num: num });
  const antig = Math.max(0, ...S.censo.map((c) => c.antiguedad || 0)) + 1;
  for (const [i, x] of acompL.entries()) {
    await sb.from('censo').insert({ num: numLista + 1 + i, alta_temporada: activa()?.nombre || null, antiguedad: antig + 1 + i, nombre: x.nombre, dni: x.dni || null, nino: !!x.nino,
      direccion: (a.direccion || '').toUpperCase() || null, poblacion: (a.poblacion || '').toUpperCase() || null, titular_num: numLista, notas: 'Acompañante de ' + nombre });
  }
  await registrar('Alta', nombre, null, `Nº ${numLista} en la lista · ${mand} · formulario web`);
  const tel = val('al-tel');
  await cargar(); pintar();
  abrirModal(`<h2>✅ ${esc(nombre)} es socio nº ${numLista}</h2>${acompL.length ? `<p>👥 Y sus acompañantes ya están en la Lista de socios: ${acompL.map((x, i) => `<b>${esc(x.nombre)}</b> (nº ${numLista + 1 + i})`).join(', ')}.</p>` : ''}<p>Mandato <b>${esc(mand)}</b>. Su cuota de ${esc(t.nombre)} (${pers} persona/s) ya está en «Pendiente».</p>
    <p class="nota">Guarda la orden firmada en PDF para tus archivos.</p>
    <div class="acciones" style="flex-wrap:wrap"><button class="btn gris" data-acc="imprimirMandatoSocio" data-id="${a.id}" data-num="${num}" data-m="${esc(mand)}">Guardar orden firmada (PDF)</button>
      ${tel ? `<a class="btn gris" target="_blank" rel="noopener" href="${esc(urlWhatsapp(tel, `¡Hola ${nombrePila(nombre)}! Ya eres socio nº ${numLista} de la Peña Valencianista de Muro. Entra en «Mi peña» con tu DNI y tu primer apellido: ${urlMiPena()} ¡Bienvenido y Amunt Valencia! 🦇`))}">Darle la bienvenida por WhatsApp</a>` : ''}
      <span style="flex:1"></span>${S.altas.length ? '<button class="btn" data-acc="verAltas">Siguiente solicitud</button>' : '<button class="btn" data-acc="cerrar">Hecho</button>'}</div>`);
  S._altaAprobada = { ...a, nombre, iban, personas: pers, socio_num: num };
};
ACC.imprimirMandatoSocio = (b) => { imprimir(htmlMandato(S._altaAprobada, Number(b.dataset.num), b.dataset.m)); };
// ======================================================================= GESTIONES DEL SOCIO POR ENLACE
const TIPO_GESTION = { cuenta: 'cambio de cuenta', personas: 'cambio de personas', baja: 'baja' };
const urlGestion = (t) => location.origin + location.pathname.replace(/[^/]*$/, '') + 'mipena.html#' + t;
const urlMiPena = () => location.origin + location.pathname.replace(/[^/]*$/, '') + 'mipena.html';
function tokenNuevo() { const a = new Uint8Array(24); crypto.getRandomValues(a); return btoa(String.fromCharCode(...a)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
ACC.enlaceGestion = async (b) => {
  const so = socio(Number(b.dataset.num));
  const token = tokenNuevo();
  const r = await sb.from('enlaces_socio').insert({ token, socio_num: so.num });
  if (fallo(r.error)) return;
  const url = urlGestion(token);
  const tel = S.priv[so.num]?.telefono;
  const msg = `${WA_CABECERA}\n` +
    `👋 ¡Hola, *${nombrePila(so.nombre)}*!\n\n` +
    `📲 Este es tu acceso directo a *Mi peña*:\n👉 ${url}\n\n` +
    `🧾 Tu cuota y el justificante\n🎟️ Tu pase y tu grupo\n🚌 El autobús de cada partido\n⚙️ Cambiar tu cuenta o el nº de personas\n\n` +
    `🔒 _Es personal: no lo compartas con nadie._\n` +
    `${WA_PIE}`;
  abrirModal(`<h2>📲 Enlace de gestiones de ${esc(so.nombre)}</h2>
    <p>Con este enlace personal, ${esc(nombrePila(so.nombre))} puede cambiar su cuenta, el número de personas o pedir la baja. Te llegará aquí para aprobarlo.</p>
    <div class="form"><div class="campo ancho"><label>Mensaje</label><textarea id="ges-msg" rows="8">${esc(msg)}</textarea></div></div>
    <div class="acciones"><button class="btn gris" data-acc="copiarGes">Copiar</button>
      ${tel ? `<a class="btn" target="_blank" rel="noopener" href="${esc(urlWhatsapp(tel, msg))}">Enviar a su WhatsApp</a>` : `<button class="btn" data-acc="waGes">Enviar por WhatsApp</button>`}</div>
    ${tel ? '' : '<p class="nota">Este socio no tiene teléfono guardado: elige el contacto en WhatsApp.</p>'}`);
};
ACC.enviarMiPena = () => {
  const msg = `${WA_CABECERA}\n` +
    `📲 *¡YA TENÉIS «MI PEÑA»!* 🎉\n` +
    `Vuestra página de socio, siempre en el móvil 👇\n\n` +
    `👉 ${urlMiPena()}\n\n` +
    `🔐 *¿CÓMO ENTRO?*\n` +
    `1️⃣ Tu *DNI*\n` +
    `2️⃣ Tu *primer apellido*\n` +
    `_Solo la primera vez: después el móvil te recuerda._\n\n` +
    `✨ *¿QUÉ VAS A ENCONTRAR?*\n` +
    `🧾 Tu cuota y el justificante de pago\n` +
    `🎟️ El partido que le toca a tu grupo\n` +
    `🚌 La hora del autobús\n` +
    `📊 Cómo va el Valencia y las noticias\n` +
    `📷 ¡Y puedes poner tu foto!\n\n` +
    `💡 _Truco: guárdala en la pantalla de inicio y tendrás la app de la peña._\n` +
    `${WA_PIE}`;
  abrirModal(`<h2>📲 «Mi peña» para todos los socios</h2>
    <p>Un solo mensaje al grupo de WhatsApp. Cada socio entra con su DNI y su primer apellido (si la peña no tiene su DNI, con las 4 últimas cifras de su cuenta). La primera vez deja su móvil.</p>
    <div class="form"><div class="campo ancho"><label>Mensaje</label><textarea id="ges-msg" rows="20">${esc(msg)}</textarea></div></div>
    <div class="acciones"><a class="btn gris" href="${esc(urlMiPena())}" target="_blank" rel="noopener">Ver la página</a><span style="flex:1"></span>
      <button class="btn gris" data-acc="copiarGes">Copiar</button>
      <button class="btn" data-acc="waGes">💬 Enviar por WhatsApp</button></div>`);
};
ACC.miPenaGrupo = async () => {
  try { await navigator.clipboard.writeText($('#ges-msg').value); } catch { /* nada */ }
  window.open(S.ajustes.grupo_whatsapp, '_blank', 'noopener'); aviso('Mensaje copiado. En el grupo pulsa Pegar y envía.');
};
ACC.copiarGes = async () => { try { await navigator.clipboard.writeText($('#ges-msg').value); aviso('Mensaje copiado.'); } catch { $('#ges-msg').select(); } };
ACC.waGes = () => enviarWhatsApp($('#ges-msg').value);
const gestionPorId = (id) => S.gestiones.find((g) => g.id === Number(id));
ACC.verGestiones = () => {
  if (!S.gestiones.length) { cerrarModal(); return aviso('No hay peticiones pendientes.'); }
  abrirModal(`<h2>Peticiones de socios (${S.gestiones.length})</h2>
    <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Socio</th><th>Petición</th><th></th></tr></thead><tbody>
    ${S.gestiones.map((g) => `<tr class="clic" data-acc="verGestion" data-id="${g.id}"><td>${fechaHora(g.creado)}</td><td><b>${esc(socio(g.socio_num)?.nombre || '¿?')}</b></td>
      <td>${g.tipo === 'cuenta' ? '🏦 Cambio de cuenta' : g.tipo === 'personas' ? `👨‍👩‍👧 ${g.datos.antes ?? '?'} → ${g.datos.personas} personas` : '👋 Baja'}</td><td><button class="btn mini">Revisar</button></td></tr>`).join('')}
    </tbody></table></div>`, 'cajon');
};
ACC.verGestion = (b) => {
  const g = gestionPorId(b.dataset.id), so = socio(g.socio_num);
  const d = g.datos || {};
  let cuerpo = '';
  if (g.tipo === 'cuenta') {
    cuerpo = `<p>Cuenta actual: <span class="mono">${esc(ibanBonito(S.priv[so.num]?.iban || '') || '—')}</span></p>
      <p>Cuenta nueva: <b class="mono">${esc(ibanBonito(d.iban))}</b> ${ibanValido(d.iban) ? '<span class="ok">✓</span>' : '<span class="mal">✗</span>'}</p>
      <p>Titular: ${esc(d.titular || so.nombre)}</p>
      <p style="margin:10px 0 4px"><b>Firma de la nueva orden de domiciliación</b></p><img src="${esc(g.firma || '')}" alt="Firma" style="max-width:100%;height:100px;border:1px solid var(--borde);border-radius:8px;background:#fff">`;
  } else if (g.tipo === 'personas') {
    const c = S.cuotas.find((x) => x.socio_num === so.num && x.temporada === d.temporada);
    cuerpo = `<p>Temporada ${esc(d.temporada)}: de <b>${d.antes ?? '—'}</b> a <b>${d.personas}</b> persona(s) (${eur(d.personas * (temp(d.temporada)?.precio || 0))}).</p>
      ${c && c.estado !== 'Pendiente' ? `<div class="alerta">Su recibo de ${esc(d.temporada)} ya está en «${esc(c.estado)}»: cambiar las personas no cambia lo ya cobrado.</div>` : ''}
      ${d.nombres ? `<p class="nota" style="white-space:pre-line">${esc(d.nombres)}</p>` : ''}`;
  } else {
    cuerpo = `<p>Pide darse de <b>baja</b> como socio.</p>${d.motivo ? `<p class="nota">Motivo: ${esc(d.motivo)}</p>` : ''}`;
  }
  abrirModal(`<h2>${esc(so?.nombre || '')} <span class="nota">nº ${g.socio_num}</span></h2><p class="nota">${esc(TIPO_GESTION[g.tipo])} · ${fechaHora(g.creado)}</p>
    ${cuerpo}${d.comentario ? `<p class="nota">Comentario: ${esc(d.comentario)}</p>` : ''}
    <div class="acciones" style="flex-wrap:wrap"><button class="btn rojo" data-acc="rechazarGestion" data-id="${g.id}">Rechazar</button>
      ${g.tipo === 'cuenta' ? `<button class="btn gris" data-acc="imprimirCambioCuenta" data-id="${g.id}">PDF de la orden firmada</button>` : ''}
      <span style="flex:1"></span><button class="btn gris" data-acc="verGestiones">Volver</button>
      <button class="btn" data-acc="aprobarGestion" data-id="${g.id}">✓ Aprobar</button></div>`, 'cajon');
};
ACC.imprimirCambioCuenta = (b) => {
  const g = gestionPorId(b.dataset.id), so = socio(g.socio_num), d = g.datos;
  imprimir(`<div style="font-family:Arial,sans-serif;font-size:12px;line-height:1.5;max-width:720px;margin:0 auto;color:#000">
    <h2 style="font-size:16px;margin:0 0 4px">Orden de domiciliación de adeudo directo SEPA · cambio de cuenta</h2>
    <p>Referencia de la orden: <b>${esc(so.mandato_ref || '')}</b> · Socio nº ${so.num} · Tipo de pago: recurrente</p>
    <p style="border:1px solid #999;padding:8px">${esc(d.mandato || '')}</p>
    <table style="width:100%;border-collapse:collapse" border="1" cellpadding="5">
      <tr><td style="width:35%">Deudor</td><td><b>${esc(so.nombre)}</b></td></tr><tr><td>Titular</td><td>${esc(d.titular || so.nombre)}</td></tr>
      <tr><td>IBAN nuevo</td><td style="font-family:monospace">${esc(ibanBonito(d.iban))}</td></tr>
      <tr><td>Fecha de firma</td><td>${fechaHora(g.creado)} · firmado electrónicamente en el enlace personal del socio</td></tr>
      <tr><td>Firma</td><td><img src="${esc(g.firma || '')}" style="height:90px"></td></tr></table></div>`);
};
async function cerrarGestion(g, estado) {
  await sb.from('solicitudes_gestion').update({ estado, revisado: new Date().toISOString() }).eq('id', g.id);
}
ACC.rechazarGestion = async (b) => {
  const g = gestionPorId(b.dataset.id);
  if (!(await confirmar(`¿Rechazar la petición de ${socio(g.socio_num)?.nombre}?`, { si: 'Rechazar', peligro: true }))) return;
  await cerrarGestion(g, 'rechazada');
  await registrar('Petición rechazada', socio(g.socio_num)?.nombre, null, TIPO_GESTION[g.tipo]);
  await cargar(); pintar(); ACC.verGestiones();
};
ACC.aprobarGestion = async (b) => {
  const g = gestionPorId(b.dataset.id), so = socio(g.socio_num), d = g.datos || {};
  if (g.tipo === 'cuenta') {
    if (!ibanValido(d.iban)) return aviso('El IBAN nuevo no es correcto.', true);
    const antes = S.priv[so.num]?.iban || '';
    const r = await sb.from('socios_privado').upsert({ num: so.num, iban: limpiarIban(d.iban), telefono: S.priv[so.num]?.telefono || null, email: S.priv[so.num]?.email || null });
    if (fallo(r.error)) return;
    await sb.from('socios').update({ mandato_fecha: g.creado.slice(0, 10) }).eq('num', so.num);
    await registrar('Cambio de cuenta (enlace)', so.nombre, mascara(antes), mascara(d.iban));
  } else if (g.tipo === 'personas') {
    const t = temp(d.temporada) || activa();
    if (t.cerrada) return aviso(`La temporada ${t.nombre} está cerrada.`, true);
    const c = S.cuotas.find((x) => x.socio_num === so.num && x.temporada === t.nombre);
    const r = c ? await sb.from('cuotas').update({ personas: d.personas }).eq('id', c.id)
      : await sb.from('cuotas').insert({ temporada: t.nombre, socio_num: so.num, personas: d.personas, estado: 'Pendiente' });
    if (fallo(r.error)) return;
    await registrar('Cambio de personas (enlace)', so.nombre, String(c?.personas ?? 0), String(d.personas));
  } else {
    await cerrarGestion(g, 'aprobada');
    await ACC.bajaSocio({ dataset: { num: so.num } });
    await cargar(); pintar(); if (S.gestiones.length) ACC.verGestiones();
    return;
  }
  await cerrarGestion(g, 'aprobada');
  await cargar(); pintar();
  const tel = S.priv[so.num]?.telefono;
  const txtOk = g.tipo === 'cuenta' ? 'ya hemos cambiado tu cuenta para la domiciliación de la cuota' : `ya hemos puesto ${d.personas} persona(s) en tu cuota de ${d.temporada}`;
  abrirModal(`<h2>✅ Aprobado</h2><p>${esc(so.nombre)}: ${esc(txtOk)}.</p>
    <div class="acciones">${tel ? `<a class="btn gris" target="_blank" rel="noopener" href="${esc(urlWhatsapp(tel, `Hola ${nombrePila(so.nombre)}, ${txtOk}. ¡Amunt! 🦇`))}">Avisarle por WhatsApp</a>` : ''}
      <span style="flex:1"></span>${S.gestiones.length ? '<button class="btn" data-acc="verGestiones">Siguiente</button>' : '<button class="btn" data-acc="cerrar">Hecho</button>'}</div>`);
};
ACC.elegirBaja = () => {
  const act = S.socios.filter((x) => x.activo);
  abrirModal(`<h2>Baja de socio</h2><div class="form"><div class="campo ancho"><label>Socio</label>
    <input id="baja-busca" placeholder="Escribe para buscar…" autocomplete="off"></div>
    <div class="campo ancho"><select id="baja-sel" size="8" style="width:100%">${act.map((x) => `<option value="${x.num}">${esc(x.nombre)} · nº ${x.num}</option>`).join('')}</select></div></div>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn rojo" data-acc="confirmarBaja">Dar de baja</button></div>`);
  $('#baja-busca').addEventListener('input', (e) => {
    const q = e.target.value.toLowerCase();
    [...$('#baja-sel').options].forEach((o) => { o.hidden = !o.text.toLowerCase().includes(q); });
    const v = [...$('#baja-sel').options].find((o) => !o.hidden); if (v) $('#baja-sel').value = v.value;
  });
  $('#baja-busca').focus();
};
ACC.confirmarBaja = () => {
  const n = $('#baja-sel').value;
  if (!n) return aviso('Elige un socio.', true);
  ACC.bajaSocio({ dataset: { num: n } });
};
ACC.bajaSocio = async (b) => {
  const s = socio(Number(b.dataset.num)), t = activa();
  if (!(await confirmar(`¿Dar de baja a ${s.nombre}? Se conserva su ficha y su histórico.`))) return;
  let r = await sb.from('socios').update({ activo: false, baja_temporada: t.nombre }).eq('num', s.num);
  if (fallo(r.error)) return;
  const c = S.cuotas.find((x) => x.socio_num === s.num && x.temporada === t.nombre);
  if (c && c.estado === 'Pendiente' && !t.cerrada && (await confirmar(`Tiene la cuota de ${t.nombre} pendiente. ¿Se la quito para que no se le cobre?`)))
    await sb.from('cuotas').update({ personas: 0, estado: 'No paga' }).eq('id', c.id);
  await registrar('Baja', s.nombre, 'Activo', 'Baja ' + t.nombre);
  cerrarModal(); await cargar(); pintar(); aviso(`${s.nombre} dado de baja.`);
};
ACC.borrarSocio = async (b) => {
  const s = socio(Number(b.dataset.num));
  const cs = S.cuotas.filter((c) => c.socio_num === s.num);
  const cerradas = cs.filter((c) => temp(c.temporada)?.cerrada).length;
  if (!(await confirmar(`¿Borrar DEFINITIVAMENTE a ${s.nombre} (nº ${s.num})?\n\nSe eliminan su ficha, su IBAN y teléfono y sus ${cs.length} cuota(s)${cerradas ? ` (${cerradas} de temporadas ya cerradas; los totales guardados al cerrarlas no cambian)` : ''}, y desaparece de los movimientos del historial. No se puede deshacer.\n\nSi solo deja la peña, mejor «Dar de baja».`, { si: 'Borrar para siempre', peligro: true }))) return;
  const { error } = await sb.rpc('borrar_socio', { p_num: s.num, p_historial: true });
  if (fallo(error)) return;
  cerrarModal(); await cargar(); pintar(); aviso(`${s.nombre} borrado definitivamente.`);
};
ACC.reactivarSocio = async (b) => {
  const s = socio(Number(b.dataset.num)), t = activa();
  let r = await sb.from('socios').update({ activo: true, baja_temporada: null }).eq('num', s.num);
  if (fallo(r.error)) return;
  if (!t.cerrada) {
    const c = S.cuotas.find((x) => x.socio_num === s.num && x.temporada === t.nombre);
    if (c) await sb.from('cuotas').update({ personas: Math.max(1, c.personas), estado: 'Pendiente' }).eq('id', c.id);
    else await sb.from('cuotas').insert({ temporada: t.nombre, socio_num: s.num, personas: 1, estado: 'Pendiente' });
  }
  await registrar('Reactivación', s.nombre, 'Baja', 'Activo');
  cerrarModal(); await cargar(); pintar(); aviso(`${s.nombre} vuelve a estar activo.`);
};

// ======================================================================= TEMPORADA
VISTAS.temporada = () => {
  const tn = S.temporadaVista && temp(S.temporadaVista) ? S.temporadaVista : activa().nombre;
  const t = temp(tn), st = stats(tn), edit = S.admin && !t.cerrada;
  const todas = cuotasDe(tn).map((c) => ({ ...c, s: socio(c.socio_num) })).sort((a, b) => a.s.nombre.localeCompare(b.s.nombre, 'es'));
  const cuenta = (e) => todas.filter((c) => c.estado === e).length;
  const qb = S.buscaTemp.toLowerCase();
  const cs = todas.filter((c) => (S.filtroEstado === 'Todos' || c.estado === S.filtroEstado) && (!qb || c.s.nombre.toLowerCase().includes(qb)));
  const chips = ['Todos', ...ESTADOS.filter((e) => cuenta(e))].map((e) =>
    `<button class="chip ${S.filtroEstado === e ? 'activo' : ''}" data-acc="filtroEstado" data-e="${esc(e)}">${e === 'Todos' ? 'Todos' : (ICO_ESTADO[e] || '') + ' ' + esc(e)}<b>${e === 'Todos' ? todas.length : cuenta(e)}</b></button>`).join('');
  const sel = S.seleccion;
  const filas = cs.map((c) => `<tr class="${sel.has(c.id) ? 'sel' : ''}">
    ${edit ? `<td class="cen"><input type="checkbox" data-cambio="selCuota" data-id="${c.id}" ${sel.has(c.id) ? 'checked' : ''}></td>` : ''}
    <td><button class="enlace" style="color:inherit;text-align:left" data-acc="editarSocio" data-num="${c.s.num}"><b>${esc(c.s.nombre)}</b></button> <span class="nota">nº ${c.s.num}</span></td>
    <td class="cen">${edit ? `<input class="celda n" type="number" min="0" max="20" value="${c.personas}" data-cambio="personas" data-id="${c.id}">` : c.personas}</td>
    <td class="num">${eur(importe(c))}</td>
    <td>${edit ? `<select class="celda" data-cambio="estado" data-id="${c.id}">${ESTADOS.map((e) => `<option ${e === c.estado ? 'selected' : ''}>${e}</option>`).join('')}</select>` : etq(c.estado)}</td>
    <td>${edit ? `<input class="celda" style="width:100%" value="${esc(c.observaciones || '')}" data-cambio="obsCuota" data-id="${c.id}">` : esc(c.observaciones || '')}</td>
    <td class="cen">${c.s.iban_ok ? '<span class="ok">✓</span>' : '<span class="mal">✗</span>'}</td>
    ${edit ? `<td class="cen"><button class="btn gris chico" title="Quitar de la temporada" data-acc="quitarCuota" data-id="${c.id}">✕</button></td>` : ''}
  </tr>`).join('');
  return `<div class="barra">${volver}<h1>Temporada</h1>
    <select class="celda" data-cambio="verTemporada">${S.temporadas.map((x) => `<option ${x.nombre === tn ? 'selected' : ''}>${esc(x.nombre)}</option>`).join('')}</select>
    ${t.activa ? '<span class="etq e-Cobrado">activa</span>' : ''}${t.cerrada ? '<span class="etq e-No">cerrada</span>' : ''}</div>
  <div class="kpis">
    <div class="kpi"><div class="et">Precio / persona</div><div class="val">${eur(t.precio)}</div></div>
    <div class="kpi"><div class="et">Socios · personas</div><div class="val">${st.socios} · ${st.personas}</div></div>
    <div class="kpi"><div class="et">Total</div><div class="val">${eur(st.total)}</div></div>
    <div class="kpi"><div class="et">Cobrado</div><div class="val">${eur(st.cobrado)}</div></div>
    <div class="kpi"><div class="et">Pendiente</div><div class="val">${eur(st.pendiente)}</div></div>
    <div class="kpi"><div class="et">Devuelto</div><div class="val">${eur(st.devuelto)}</div></div>
  </div>
  ${S.admin ? `<div class="barra">
    ${edit ? '<button class="btn negro" data-acc="anadirCuota">+ Añadir socio</button>' : ''}
    ${edit ? `<button class="btn" data-acc="todosPagados" data-t="${esc(tn)}">✓ Todos pagados</button>` : ''}
    ${!t.cerrada ? `<button class="btn" data-acc="cerrarTemporada" data-t="${esc(tn)}">Cerrar temporada</button>` : `<button class="btn gris" data-acc="reabrir" data-t="${esc(tn)}">Reabrir temporada</button>`}
  </div>` : ''}
  ${t.cerrada ? `<p class="nota">Temporada cerrada el ${fechaHora(t.cerrada_en)}: solo lectura.</p>` : S.admin ? '<p class="nota">Los cambios se guardan solos (y se pueden deshacer). Solo van a la remesa los recibos en «Pendiente».</p>' : ''}
  ${edit ? `<div class="sel-rapida">Seleccionar: <button class="enlace" data-acc="selRapida" data-q="todos">todos</button> · <button class="enlace" data-acc="selRapida" data-q="Pendiente">pendientes</button> · <button class="enlace" data-acc="selRapida" data-q="Devuelto">devueltos</button> · <button class="enlace" data-acc="selRapida" data-q="ninguno">ninguno</button></div>` : ''}
  <div class="barra"><div class="chips" style="flex:1">${chips}</div><input type="search" class="buscador" placeholder="Filtrar por nombre" value="${esc(S.buscaTemp)}" data-tecleo="buscaTemp"></div>
  ${edit && sel.size ? `<div class="barra-sel"><b>${sel.size} seleccionado(s)</b> · Cambiar a:
    ${ESTADOS.map((e) => `<button class="btn mini ${e === 'Cobrado' ? '' : 'gris'}" data-acc="estadoSel" data-e="${esc(e)}">${esc(e)}</button>`).join('')}
    <button class="enlace" data-acc="limpiarSel">Quitar selección</button></div>` : ''}
  <div class="tabla-env"><table><thead><tr>${edit ? `<th class="cen"><input type="checkbox" data-cambio="selTodas" title="Seleccionar todos los que se ven" ${cs.length && cs.every((c) => sel.has(c.id)) ? 'checked' : ''}></th>` : ''}<th data-orden>Socio</th><th class="cen" data-orden>Personas</th><th class="num" data-orden>Importe</th><th data-orden>Estado</th><th>Observaciones</th><th class="cen" data-orden>IBAN</th>${edit ? '<th></th>' : ''}</tr></thead>
  <tbody>${filas || '<tr><td colspan="7">Sin socios en esta temporada.</td></tr>'}</tbody></table></div>`;
};
CAMBIO.verTemporada = (el) => { S.temporadaVista = el.value; S.filtroEstado = 'Todos'; S.seleccion.clear(); pintar(); };
CAMBIO.selCuota = (el) => { const id = Number(el.dataset.id); el.checked ? S.seleccion.add(id) : S.seleccion.delete(id); pintar(); };
CAMBIO.selTodas = (el) => {
  const ids = [...app.querySelectorAll('input[data-cambio="selCuota"]')].map((x) => Number(x.dataset.id));
  ids.forEach((id) => (el.checked ? S.seleccion.add(id) : S.seleccion.delete(id))); pintar();
};
ACC.limpiarSel = () => { S.seleccion.clear(); pintar(); };
ACC.estadoSel = async (b) => {
  const ids = [...S.seleccion], e = b.dataset.e;
  if (!(await confirmar(`¿Poner ${ids.length} recibo(s) en «${e}»?`, { si: 'Cambiar' }))) return;
  const antes = ids.map((id) => ({ id, estado: S.cuotas.find((c) => c.id === id)?.estado }));
  const { error } = await sb.from('cuotas').update({ estado: e }).in('id', ids);
  if (fallo(error)) return;
  await registrar('Cambio múltiple de estado', null, null, `${ids.length} recibos → ${e}`);
  S.seleccion.clear(); await cargar(); pintar();
  aviso(`${ids.length} recibo(s) en «${e}».`, false, async () => {
    for (const a of antes) await sb.from('cuotas').update({ estado: a.estado }).eq('id', a.id);
    await cargar(); pintar(); aviso('Cambio deshecho.');
  });
};
ACC.filtroEstado = (b) => { S.filtroEstado = b.dataset.e; pintar(); };
TECLEO.buscaTemp = (el) => {
  S.buscaTemp = el.value; const pos = el.selectionStart; pintar();
  const n = app.querySelector('input[data-tecleo="buscaTemp"]'); n.focus(); n.setSelectionRange(pos, pos);
};
async function actualizarCuota(id, cambios) {
  const { error } = await sb.from('cuotas').update(cambios).eq('id', id);
  if (fallo(error)) return false;
  Object.assign(S.cuotas.find((c) => c.id === id), cambios);
  return true;
}
function conDeshacer(id, cambios, texto) {
  const c = S.cuotas.find((x) => x.id === id);
  const antes = Object.fromEntries(Object.keys(cambios).map((k) => [k, c[k]]));
  return async () => {
    if (await actualizarCuota(id, cambios)) {
      pintar();
      aviso(texto, false, async () => { if (await actualizarCuota(id, antes)) { pintar(); aviso('Cambio deshecho.'); } });
    }
  };
}
CAMBIO.personas = async (el) => { const n = Math.max(0, Math.min(20, Number(el.value) || 0)); const id = Number(el.dataset.id); await conDeshacer(id, { personas: n }, `${socio(S.cuotas.find((x) => x.id === id).socio_num).nombre}: ${n} persona(s).`)(); };
CAMBIO.estado = async (el) => { const id = Number(el.dataset.id); await conDeshacer(id, { estado: el.value }, `${socio(S.cuotas.find((x) => x.id === id).socio_num).nombre}: ${el.value}.`)(); };
CAMBIO.obsCuota = async (el) => { if (await actualizarCuota(Number(el.dataset.id), { observaciones: el.value.trim() || null })) aviso('Guardado.'); };
ACC.quitarCuota = async (el) => {
  const c = S.cuotas.find((x) => x.id === Number(el.dataset.id));
  if (!(await confirmar(`¿Quitar a ${socio(c.socio_num).nombre} de la temporada ${c.temporada}?`))) return;
  const { error } = await sb.from('cuotas').delete().eq('id', c.id);
  if (fallo(error)) return;
  await registrar('Quitado de temporada', socio(c.socio_num).nombre, c.temporada);
  await cargar(); pintar();
};
ACC.anadirCuota = () => {
  const tn = S.temporadaVista || activa().nombre;
  const dentro = new Set(cuotasDe(tn).map((c) => c.socio_num));
  const libres = S.socios.filter((s) => s.activo && !dentro.has(s.num));
  if (!libres.length) return aviso('Todos los socios activos ya están en esta temporada. Para uno nuevo usa «Alta de socio».');
  abrirModal(`<h2>Añadir socio a ${esc(tn)}</h2><div class="form">
    <div class="campo ancho"><label>Socio</label><select id="a-socio">${libres.map((s) => `<option value="${s.num}">${esc(s.nombre)}</option>`).join('')}</select></div>
    <div class="campo"><label>Personas</label><input id="a-pers" type="number" min="0" max="20" value="1"></div></div>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarCuota" data-t="${esc(tn)}">Añadir</button></div>`);
};
ACC.guardarCuota = async (b) => {
  const { error } = await sb.from('cuotas').insert({ temporada: b.dataset.t, socio_num: Number(val('a-socio')), personas: Number(val('a-pers') || 1), estado: 'Pendiente' });
  if (fallo(error)) return;
  cerrarModal(); await cargar(); pintar(); aviso('Socio añadido.');
};
ACC.todosPagados = (b) => {
  const tn = b.dataset.t, cs = cuotasDe(tn).filter((c) => c.personas > 0);
  const pendOk = cs.filter((c) => c.estado === 'Pendiente' && socio(c.socio_num)?.iban_ok).length;
  const pend = cs.filter((c) => c.estado === 'Pendiente').length;
  const noCob = cs.filter((c) => c.estado !== 'Cobrado' && c.estado !== 'No paga').length;
  abrirModal(`<h2>✓ Marcar como pagados · ${esc(tn)}</h2>
    <div class="opciones-pago">
      <label><input type="radio" name="tp" value="ok" checked> <span><b>Los pendientes con IBAN correcto (${pendOk})</b><small>Lo normal cuando el banco ya ha cobrado la remesa.</small></span></label>
      <label><input type="radio" name="tp" value="pend"> <span><b>Todos los pendientes (${pend})</b><small>También los de IBAN erróneo, si te han pagado de otra forma.</small></span></label>
      <label><input type="radio" name="tp" value="todo"> <span><b>Todos los que no están cobrados (${noCob})</b><small>Incluye los devueltos: todo el mundo ha pagado.</small></span></label>
    </div>
    <p class="nota">Se puede deshacer justo después. Si quieres elegir socio a socio, usa las casillas de la tabla.</p>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="aplicarPagados" data-t="${esc(tn)}">Marcar como cobrados</button></div>`);
};
ACC.aplicarPagados = async (b) => {
  const tn = b.dataset.t, modo = (document.querySelector('input[name="tp"]:checked') || {}).value || 'ok';
  const cs = cuotasDe(tn).filter((c) => c.personas > 0 && (modo === 'ok' ? c.estado === 'Pendiente' && socio(c.socio_num)?.iban_ok
    : modo === 'pend' ? c.estado === 'Pendiente' : c.estado !== 'Cobrado' && c.estado !== 'No paga'));
  if (!cs.length) { cerrarModal(); return aviso('No hay recibos que marcar.'); }
  const antes = cs.map((c) => ({ id: c.id, estado: c.estado }));
  const { error } = await sb.from('cuotas').update({ estado: 'Cobrado' }).in('id', cs.map((c) => c.id));
  if (fallo(error)) return;
  await registrar('Marcados como cobrados', null, tn, `${cs.length} recibos`);
  cerrarModal(); await cargar(); pintar();
  aviso(`${cs.length} recibo(s) marcados como cobrados.`, false, async () => {
    for (const a of antes) await sb.from('cuotas').update({ estado: a.estado }).eq('id', a.id);
    await cargar(); pintar(); aviso('Cambio deshecho.');
  });
};
ACC.selRapida = (b) => {
  const tn = S.temporadaVista && temp(S.temporadaVista) ? S.temporadaVista : activa().nombre;
  const q = b.dataset.q;
  S.seleccion.clear();
  if (q !== 'ninguno') cuotasDe(tn).filter((c) => q === 'todos' || c.estado === q).forEach((c) => S.seleccion.add(c.id));
  pintar();
};
ACC.marcarCobrada = async (b) => {
  const t = (b?.dataset?.t && temp(b.dataset.t)) || activa(), st = stats(t.nombre);
  if (!st.nPendientes) return aviso('No hay recibos pendientes.');
  if (!(await confirmar(`Se marcarán como «Cobrado» los ${st.nPendientes} recibos pendientes de ${t.nombre} (${eur(st.pendiente)}), salvo los que tengan el IBAN mal.\n\nHazlo cuando el banco haya cargado la remesa. Después marca los devueltos.`))) return;
  const { data, error } = await sb.rpc('marcar_cobrada', { p_temp: t.nombre });
  if (fallo(error)) return;
  await cargar(); pintar(); aviso(`${data} recibos marcados como cobrados.`);
};
ACC.nuevaTemporada = () => {
  const ult = S.temporadas[S.temporadas.length - 1];
  const nueva = siguienteTemporada(ult.nombre);
  abrirModal(`<h2>Nueva temporada ${esc(nueva)}</h2>
    <p>Se crea con todos los socios activos (${S.socios.filter((s) => s.activo).length}), con las personas de ${esc(ult.nombre)} y en «Pendiente». Pasará a ser la temporada activa.</p>
    <div class="form"><div class="campo"><label>Precio por persona (€)</label><input id="n-precio" type="number" step="0.01" min="0" value="${Number(ult.precio)}"></div></div>
    ${!ult.cerrada ? `<p class="nota">Consejo: cierra antes la temporada ${esc(ult.nombre)} para guardar su resumen y bloquearla.</p>` : ''}
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="crearTemporada">Crear temporada</button></div>`);
};
ACC.crearTemporada = async (b) => {
  const precio = Number(val('n-precio'));
  if (!(precio >= 0)) return aviso('Precio no válido.', true);
  b.disabled = true;
  const { data, error } = await sb.rpc('nueva_temporada', { p_precio: precio });
  if (fallo(error)) { b.disabled = false; return; }
  cerrarModal(); S.temporadaVista = data; await cargar(); ir('temporada'); aviso(`Temporada ${data} creada.`);
};

// ---------- 55. Cierre de temporada
ACC.cerrarTemporada = async (el) => {
  const tn = el.dataset.t || activa().nombre;
  const st = stats(tn), t = temp(tn);
  const esUltima = S.temporadas[S.temporadas.length - 1].nombre === tn;
  abrirModal(`<h2>Cerrar la temporada ${esc(tn)}</h2>
    <div class="kpis"><div class="kpi"><div class="et">Total</div><div class="val">${eur(st.total)}</div></div>
      <div class="kpi"><div class="et">Cobrado</div><div class="val">${eur(st.cobrado)}</div></div>
      <div class="kpi"><div class="et">Devuelto</div><div class="val">${eur(st.devuelto)}</div></div>
      <div class="kpi"><div class="et">Pendiente</div><div class="val">${eur(st.pendiente)}</div></div></div>
    ${st.nPendientes ? `<div class="alerta">Quedan ${st.nPendientes} recibos en «Pendiente».</div>` : ''}
    ${st.nDevueltos ? `<div class="alerta">Hay ${st.nDevueltos} devueltos sin cobrar: seguirán apareciendo en Devueltos.</div>` : ''}
    <p>Al cerrarla se guarda el resumen, la temporada queda <b>bloqueada</b> (solo lectura) y se descargan el Excel de la temporada y el informe de cierre para imprimir o guardar en PDF.</p>
    ${esUltima ? `<label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="c-nueva" checked> Crear a continuación la temporada ${esc(siguienteTemporada(tn))} con precio
      <input id="c-precio" type="number" step="0.01" class="celda n" style="width:80px" value="${Number(t.precio)}"> €</label>` : ''}
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="confirmarCierre" data-t="${esc(tn)}">Cerrar temporada</button></div>`);
};
ACC.confirmarCierre = async (b) => {
  const tn = b.dataset.t;
  const crear = $('#c-nueva')?.checked, precio = Number(val('c-precio'));
  b.disabled = true;
  const { error } = await sb.rpc('cerrar_temporada', { p_temp: tn });
  if (fallo(error)) { b.disabled = false; return; }
  await cargar();
  await excelTemporada(tn);
  let nueva = null;
  if (crear) {
    const r = await sb.rpc('nueva_temporada', { p_precio: precio });
    if (!fallo(r.error)) nueva = r.data;
    await cargar();
  }
  cerrarModal();
  S.temporadaVista = nueva || tn; ir('temporada');
  aviso(`Temporada ${tn} cerrada.` + (nueva ? ` Creada la ${nueva}.` : ''));
  imprimir(informeCierre(tn));
};
ACC.reabrir = async (el) => {
  if (!(await confirmar(`¿Reabrir la temporada ${el.dataset.t}? Se podrá volver a modificar.`))) return;
  const { error } = await sb.rpc('reabrir_temporada', { p_temp: el.dataset.t });
  if (fallo(error)) return;
  await cargar(); pintar();
};
async function excelTemporada(tn) {
  const X = await xlsx();
  const t = temp(tn), st = stats(tn);
  const filas = [['Nº', 'Socio', 'Personas', 'Importe', 'Estado', 'Observaciones']];
  cuotasDe(tn).map((c) => ({ ...c, s: socio(c.socio_num) })).sort((a, b) => a.s.nombre.localeCompare(b.s.nombre, 'es'))
    .forEach((c) => filas.push([c.s.num, c.s.nombre, c.personas, importe(c), c.estado, c.observaciones || '']));
  const res = [['Temporada', tn], ['Precio por persona', Number(t.precio)], ['Socios con cuota', st.socios], ['Personas', st.personas],
    ['Total', st.total], ['Cobrado', st.cobrado], ['Devuelto', st.devuelto], ['Pendiente', st.pendiente], ['Sin marcar', st.sinMarcar],
    ['Cerrada', t.cerrada ? fechaHora(t.cerrada_en) : 'No']];
  const wb = X.utils.book_new();
  X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(res), 'Resumen');
  X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(filas), 'Cuotas');
  X.writeFile(wb, `Temporada_${tn}.xlsx`);
}
function informeCierre(tn) {
  const t = temp(tn), st = stats(tn);
  const cs = cuotasDe(tn).map((c) => ({ ...c, s: socio(c.socio_num) })).sort((a, b) => a.s.nombre.localeCompare(b.s.nombre, 'es'));
  const pend = cs.filter((c) => ['Devuelto', 'Pendiente'].includes(c.estado) && c.personas > 0);
  return `<div class="doc"><h1>INFORME DE CIERRE · TEMPORADA ${esc(tn)}</h1><div class="sub">${esc(S.config.nombre_pena || 'Peña Valencianista de Muro')}</div>
    <table><tbody>
      <tr><td>Precio por persona</td><td class="num">${eur(t.precio)}</td></tr>
      <tr><td>Socios con cuota · personas</td><td class="num">${st.socios} · ${st.personas}</td></tr>
      <tr><td><b>Total a cobrar</b></td><td class="num"><b>${eur(st.total)}</b></td></tr>
      <tr><td>Cobrado (incluye pagos en mano)</td><td class="num">${eur(st.cobrado)}</td></tr>
      <tr><td>Devuelto</td><td class="num">${eur(st.devuelto)}</td></tr>
      <tr><td>Pendiente</td><td class="num">${eur(st.pendiente)}</td></tr>
      ${st.sinMarcar ? `<tr><td>Sin marcar</td><td class="num">${eur(st.sinMarcar)}</td></tr>` : ''}
    </tbody></table>
    ${pend.length ? `<h2>Recibos sin cobrar</h2><table><thead><tr><th>Socio</th><th>Estado</th><th class="num">Importe</th></tr></thead><tbody>
      ${pend.map((c) => `<tr><td>${esc(c.s.nombre)}</td><td>${esc(c.estado)}</td><td class="num">${eur(importe(c))}</td></tr>`).join('')}</tbody></table>` : '<p>Todas las cuotas de la temporada están cobradas.</p>'}
    <p class="firma">${t.cerrada ? 'Cerrada el ' + fechaHora(t.cerrada_en) : 'Generado el ' + fechaHora(new Date().toISOString())}<br><br>El tesorero${S.config.tesorero ? ': ' + esc(S.config.tesorero) : ''}</p></div>`;
}

// ======================================================================= REMESA
function recibosRemesa() {
  const t = activa();
  return cuotasDe(t.nombre).filter((c) => c.estado === 'Pendiente' && c.personas > 0).map((c) => {
    const s = socio(c.socio_num), iban = S.priv[s.num]?.iban || '', bc = banco(iban.slice(4, 8));
    let problema = '';
    if (!ibanValido(iban)) problema = 'IBAN erróneo';
    else if (!bc?.bic) problema = 'Falta BIC (añade el banco en Configuración)';
    else if (!s.mandato_fecha) problema = 'Falta fecha de mandato';
    else if (!s.mandato_ref) problema = 'Falta referencia de mandato';
    return { s, nombre: s.nombre, iban, bic: bc?.bic || '', importe: importe(c), mandato: s.mandato_ref || '', firma: s.mandato_fecha || '', concepto: t.concepto || `CUOTA ANUAL ${t.nombre}`, problema };
  }).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
}
VISTAS.remesa = () => {
  const t = activa(), rs = recibosRemesa(), malos = rs.filter((r) => r.problema);
  const total = rs.reduce((a, r) => a + r.importe, 0);
  const faltan = [];
  if (!S.config.nombre_pena) faltan.push('nombre de la peña');
  if (!ibanValido(S.config.iban_pena)) faltan.push('IBAN de la peña');
  if (!S.config.acreedor_id) faltan.push('identificador de acreedor');
  if (!S.config.fecha_cobro || S.config.fecha_cobro <= hoyIso()) faltan.push('fecha de cobro (posterior a hoy)');
  return `<div class="barra">${volver}<h1>Remesa · ${esc(t.nombre)}</h1></div>
  <div class="kpis"><div class="kpi"><div class="et">Recibos</div><div class="val">${rs.length}</div></div>
    <div class="kpi"><div class="et">Total</div><div class="val">${eur(total)}</div></div>
    <div class="kpi"><div class="et">Con problemas</div><div class="val ${malos.length ? 'mal' : ''}">${malos.length}</div></div>
    <div class="kpi"><div class="et">Fecha de cobro</div><div class="val">${S.config.fecha_cobro ? fecha(S.config.fecha_cobro) : '—'}</div></div></div>
  ${malos.length ? `<div class="alerta roja">No se puede exportar hasta corregir: ${malos.map((r) => esc(r.nombre) + ' (' + esc(r.problema) + ')').join('; ')}. Corrígelo en Socios o marca ese recibo como «Pagado en mano».</div>` : ''}
  <div class="barra">
    <button class="btn negro" data-acc="exportar" data-f="xlsx" ${malos.length || !rs.length ? 'disabled' : ''}>Exportar a Excel</button>
    <button class="btn negro" data-acc="exportar" data-f="csv" ${malos.length || !rs.length ? 'disabled' : ''}>Exportar a CSV</button>
    <button class="btn" data-acc="exportar" data-f="xml" ${malos.length || !rs.length || faltan.length ? 'disabled' : ''}>⬇ Fichero para el Sabadell (XML)</button>
    <button class="btn gris" data-acc="marcarCobrada">Marcar como cobrada</button>
  </div>
  ${faltan.length ? `<div class="alerta">Para generar el fichero del Sabadell falta rellenar en <button class="enlace" data-ir="config">Configuración</button>: <b>${faltan.join(', ')}</b>. Solo hay que hacerlo una vez (la fecha de cobro, en cada remesa).</div>` : ''}
  <details class="tarjeta sabadell"><summary><b>Cómo subir la remesa al Banco Sabadell</b> <span class="nota">(3 minutos)</span></summary>
    <ol>
      <li>Pulsa <b>«Fichero para el Sabadell (XML)»</b> aquí arriba. Se descarga a tu ordenador.</li>
      <li>Entra en <a href="https://www.bancsabadell.com" target="_blank" rel="noopener">BS Online Empresas</a> con el usuario de la peña.</li>
      <li>Menú <b>«Ficheros»</b> → <b>«Envío de ficheros»</b>, y elige el tipo <b>Adeudos directos SEPA (Norma 19 / XML)</b>.</li>
      <li>Selecciona el fichero descargado, revisa el número de recibos y el total (deben coincidir con los de esta pantalla) y pulsa <b>Enviar</b>.</li>
      <li><b>Firma</b> el envío con tu tarjeta de coordenadas o la app Sabadell. Puedes pedir que te avisen por correo o SMS del resultado.</li>
      <li>Cuando el banco cargue los recibos, vuelve aquí y pulsa <b>«Marcar como cobrada»</b>. Las devoluciones las marcas en «Temporada» o «Devueltos».</li>
    </ol>
    <p class="nota">El banco no permite que una web externa envíe y firme la remesa por ti: el envío y la firma se hacen siempre en BS Online. Los nombres de los menús pueden variar un poco según tu contrato; si no ves «Ficheros», pídele a tu oficina que te activen el «Envío de ficheros de adeudos SEPA».</p>
  </details>
  <div class="tabla-env"><table><thead><tr><th>Nombre</th><th>IBAN</th><th>BIC</th><th class="num">Importe</th><th>Mandato</th><th>Firma</th><th>Concepto</th><th>Comprobación</th></tr></thead><tbody>
  ${rs.map((r) => `<tr><td>${esc(r.nombre)}</td><td class="mono">${esc(r.iban)}</td><td class="mono">${esc(r.bic)}</td><td class="num">${eur(r.importe)}</td>
    <td class="mono">${esc(r.mandato)}</td><td>${fecha(r.firma)}</td><td class="peq">${esc(r.concepto)}</td>
    <td>${r.problema ? `<span class="mal">${esc(r.problema)}</span>` : '<span class="ok">OK</span>'}</td></tr>`).join('') || '<tr><td colspan="8">No hay recibos pendientes.</td></tr>'}
  </tbody></table></div>
  <h2>Remesas exportadas</h2>
  <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Temporada</th><th>Formato</th><th class="num">Recibos</th><th class="num">Total</th><th>Por</th></tr></thead><tbody>
  ${S.remesas.map((r) => `<tr><td>${fechaHora(r.fecha)}</td><td>${esc(r.temporada)}</td><td>${esc(r.formato)}</td><td class="num">${r.recibos}</td><td class="num">${eur(r.total)}</td><td>${esc(r.usuario || '')}</td></tr>`).join('') || '<tr><td colspan="6">Todavía no hay ninguna.</td></tr>'}
  </tbody></table></div>`;
};
ACC.exportar = async (b) => {
  const t = activa(), rs = recibosRemesa();
  if (!rs.length || rs.some((r) => r.problema)) return;
  const total = rs.reduce((a, r) => a + r.importe, 0);
  const f = b.dataset.f;
  const firmaNum = (d) => Number(String(d).replace(/-/g, ''));
  const cab = ['Nombre del Cliente', 'IBAN (sin espacios)', 'BIC/SWIFT', 'Importe', 'Referencia Mandato (ID Único)', 'Fecha Firma Mandato (AAAAMMDD)', 'Concepto del Recibo'];
  const filas = rs.map((r) => [r.nombre, r.iban, r.bic, r.importe, r.mandato, firmaNum(r.firma), r.concepto]);
  let formato;
  if (f === 'xlsx') {
    const X = await xlsx();
    const ws = X.utils.aoa_to_sheet([cab, ...filas]);
    ws['!cols'] = [{ wch: 36 }, { wch: 26 }, { wch: 13 }, { wch: 9 }, { wch: 14 }, { wch: 14 }, { wch: 44 }];
    const wb = X.utils.book_new(); X.utils.book_append_sheet(wb, ws, 'Remesa');
    X.writeFile(wb, `Remesa_${t.nombre}_${sello()}.xlsx`); formato = 'Excel';
  } else if (f === 'csv') {
    descargar(`Remesa_${t.nombre}_${sello()}.csv`, csv([cab, ...filas]), 'text/csv;charset=utf-8'); formato = 'CSV';
  } else {
    const c = S.config;
    if (!(await confirmar(`Generar el fichero SEPA: ${rs.length} recibos, ${eur(total)}, cobro el ${fecha(c.fecha_cobro)}.\n\n¿Continuar?`))) return;
    const x = xmlSepa({ nombrePena: c.nombre_pena, ibanPena: c.iban_pena, bicPena: banco(limpiarIban(c.iban_pena).slice(4, 8))?.bic || '',
      acreedor: String(c.acreedor_id).toUpperCase().replace(/\s/g, ''), fechaCobro: c.fecha_cobro, version: c.formato_xml || 'pain.008.001.08',
      temporada: t.nombre, recibos: rs });
    descargar(`Remesa_Sabadell_${t.nombre}_${sello()}.xml`, x, 'application/xml'); formato = `SEPA XML (${c.formato_xml})`;
  }
  await sb.from('remesas').insert({ temporada: t.nombre, formato, recibos: rs.length, total, usuario: S.yo.nombre || S.yo.email });
  await registrar('Remesa exportada', null, formato, `${rs.length} recibos · ${eur(total)}`);
  await cargar(); pintar(); aviso('Remesa descargada.');
};

// ======================================================================= DEVUELTOS
VISTAS.devueltos = () => {
  const ds = S.cuotas.filter((c) => c.estado === 'Devuelto' && c.personas > 0).map((c) => ({ ...c, s: socio(c.socio_num), t: temp(c.temporada) }))
    .sort((a, b) => a.temporada.localeCompare(b.temporada) || a.s.nombre.localeCompare(b.s.nombre, 'es'));
  const total = ds.reduce((a, c) => a + importe(c), 0);
  const pena = S.config.nombre_pena || 'la peña';
  const filas = ds.map((c) => {
    const p = S.priv[c.s.num] || {};
    const msg = `Hola ${nombrePila(c.s.nombre)}, el banco nos ha devuelto el recibo de la cuota de ${pena} de la temporada ${c.temporada} (${eur(importe(c))}). ` +
      (S.config.iban_pena ? `¿Puedes hacer una transferencia a la cuenta ${ibanBonito(S.config.iban_pena)} o pagarlo en mano? Gracias.` : '¿Puedes pagarlo en mano o por transferencia? Gracias.');
    const wa = urlWhatsapp(p.telefono, msg);
    const mail = p.email ? `mailto:${encodeURIComponent(p.email)}?subject=${encodeURIComponent('Recibo devuelto - cuota ' + c.temporada)}&body=${encodeURIComponent(msg)}` : '';
    const edit = S.admin && !c.t.cerrada;
    return `<tr><td>${esc(c.temporada)}</td><td><b>${esc(c.s.nombre)}</b></td><td class="num">${eur(importe(c))}</td>
      ${S.admin ? `<td>${wa ? `<a class="btn chico" href="${esc(wa)}" target="_blank" rel="noopener">WhatsApp</a>` : '<span class="nota">sin teléfono</span>'}
        ${mail ? `<a class="btn negro chico" href="${esc(mail)}">Email</a>` : ''}</td>
      <td>${edit ? `<button class="btn gris chico" data-acc="resolverDev" data-id="${c.id}" data-e="Pagado en mano">Pagado en mano</button>
        <button class="btn gris chico" data-acc="resolverDev" data-id="${c.id}" data-e="Pendiente">Volver a pasar</button>` : c.t.cerrada ? '<span class="nota">temporada cerrada</span>' : ''}</td>` : ''}</tr>`;
  }).join('');
  return `<div class="barra">${volver}<h1>Devueltos y morosos</h1></div>
    <div class="kpis"><div class="kpi"><div class="et">Recibos devueltos</div><div class="val">${ds.length}</div></div>
      <div class="kpi"><div class="et">Importe</div><div class="val">${eur(total)}</div></div></div>
    ${S.admin ? '<p class="nota">«Volver a pasar» lo pone en Pendiente para que entre en la próxima remesa. Para que salga el botón de WhatsApp, añade el teléfono en la ficha del socio.</p>' : ''}
    <div class="tabla-env"><table><thead><tr><th>Temporada</th><th>Socio</th><th class="num">Importe</th>${S.admin ? '<th>Avisar</th><th>Resolver</th>' : ''}</tr></thead>
    <tbody>${filas || '<tr><td colspan="5">No hay recibos devueltos. 👍</td></tr>'}</tbody></table></div>`;
};
ACC.resolverDev = async (b) => {
  const id = Number(b.dataset.id), c = S.cuotas.find((x) => x.id === id);
  if (await actualizarCuota(id, { estado: b.dataset.e })) {
    await registrar('Devuelto resuelto', socio(c.socio_num).nombre, 'Devuelto', b.dataset.e);
    await cargar(); pintar(); aviso('Guardado.');
  }
};

// ======================================================================= ABONOS
VISTAS.abonos = () => {
  const filas = S.abonos.map((a) => {
    const s = a.socio_num ? socio(a.socio_num) : null;
    const pin = S.pins[a.id];
    return `<tr class="${S.admin ? 'clic' : ''}" ${S.admin ? `data-acc="editarAbono" data-id="${a.id}"` : ''}>
      <td><b>${esc(a.titular)}</b>${a.es_pena ? ' <span class="etq e-Pendiente">de la peña</span>' : ''}</td>
      <td class="mono">${esc(a.num_abonado || '')}</td><td>${esc(a.sector || '')}</td><td>${esc(a.envio || '')}</td>
      <td>${s ? esc(s.nombre) : '<span class="nota">—</span>'}</td>
      <td class="cen">${a.en_reparto ? '<span class="ok">✓</span>' : ''}</td>
      ${S.admin ? `<td class="mono">${S.verPin[a.id] ? esc(pin || '') : '••••'} <button class="enlace" data-acc="verPin" data-id="${a.id}">${S.verPin[a.id] ? 'ocultar' : 'ver'}</button></td>` : ''}
      <td class="peq">${esc(a.nota || '')}</td></tr>`;
  }).join('');
  return `<div class="barra">${volver}<h1>Abonos del Valencia CF</h1>${S.admin ? '<button class="btn" data-acc="nuevoAbono">+ Añadir abono</button>' : ''}</div>
    ${mapaNouMestalla()}
    <p class="nota">${S.admin ? 'Pulsa en un abono para editarlo. Los PIN solo los ve el administrador.' : 'Abonos que gestiona la peña.'}</p>
    <div class="tabla-env"><table><thead><tr><th>Titular</th><th>Nº abonado</th><th>Sector</th><th>Envío</th><th>Socio de la peña</th><th class="cen">Reparto</th>${S.admin ? '<th>PIN</th>' : ''}<th>Nota</th></tr></thead>
    <tbody>${filas}</tbody></table></div>`;
};
// ---------- Mapa del Nou Mestalla (calcado del plano oficial «Sectores y precios abonos 2027-28»)
// Oeste arriba, Este abajo, Norte a la derecha, Sur a la izquierda. Numeración en sentido horario.
const NM_C = [604, 378];
// posiciones de los sectores de Grada Baja y Media medidas sobre el plano oficial (x, y)
const NM_BAJA = {100:[500,280],101:[527,268],102:[552,268],103:[571,268],107:[636,268],108:[657,268],109:[681,270],110:[706,280],111:[722,296],112:[735,304],113:[745,322],114:[750,342],115:[752,365],116:[752,388],117:[750,410],118:[744,432],119:[738,452],120:[723,469],121:[707,478],122:[681,485],123:[657,485],124:[633,485],128:[572,486],129:[549,485],130:[525,485],131:[502,480],132:[483,468],133:[471,452],134:[464,432],135:[460,410],136:[457,388],137:[457,366],138:[459,342],139:[464,322],140:[472,302],141:[484,287]};
const NM_MEDIA = {200:[472,236],201:[494,226],202:[517,224],213:[690,224],214:[712,228],215:[733,236],216:[748,240],217:[766,255],218:[783,273],219:[795,295],220:[805,317],221:[812,340],222:[816,365],223:[818,389],224:[815,413],225:[808,437],226:[797,460],227:[785,481],228:[768,500],229:[748,514],230:[736,521],231:[713,529],232:[692,531],242:[514,532],243:[494,528],244:[473,521],245:[459,514],246:[443,500],247:[425,481],248:[412,460],249:[403,437],250:[397,413],251:[393,389],252:[393,365],253:[397,340],254:[404,317],255:[414,295],256:[426,273],257:[443,255],258:[460,240]};
const NM_ANILLOS = [
  { id: 'baja', nom: 'Grada Baja', i: [116, 80], o: [150, 110], col: '#f5c518', med: [148, 108], pos: NM_BAJA },
  { id: 'media', nom: 'Grada Media', i: [156, 116], o: [188, 146], col: '#29a3d8', med: [212, 153], pos: NM_MEDIA },
  { id: 'alta', nom: 'Grada Alta', i: [200, 158], o: [234, 190], col: '#e8462b', desde: 300, n: 53 },
  { id: 'sup', nom: 'Grada Superior', i: [238, 194], o: [270, 224], col: '#f2846a', desde: 400, n: 53 },
];
const NM_PROPIOS = [317, 330];
const nmR = (a, b, t) => Math.pow(Math.pow(Math.abs(Math.cos(t) / a), 4) + Math.pow(Math.abs(Math.sin(t) / b), 4), -0.25);
const nmPt = (ab, t) => { const r = nmR(ab[0], ab[1], t); return [(r * Math.cos(t)).toFixed(1), (r * Math.sin(t)).toFixed(1)]; };
function nmSector(an, t0, t1) {
  const pts = []; const n = 8;
  for (let k = 0; k <= n; k++) pts.push(nmPt(an.o, t0 + (t1 - t0) * k / n));
  for (let k = n; k >= 0; k--) pts.push(nmPt(an.i, t0 + (t1 - t0) * k / n));
  return 'M' + pts.map((p) => p.join(',')).join('L') + 'Z';
}
// ángulo (0 = Norte/derecha, 90° = Este/abajo) de cada sector y su anchura
let NM_SECTORES = null;
function nmSectores() {
  if (NM_SECTORES) return NM_SECTORES;
  const out = [];
  for (const an of NM_ANILLOS) {
    let lista;
    if (an.pos) lista = Object.entries(an.pos).map(([n, [x, y]]) => ({ n: +n, t: Math.atan2((y - NM_C[1]) / an.med[1], (x - NM_C[0]) / an.med[0]) }));
    else lista = Array.from({ length: an.n }, (_, k) => ({ n: an.desde + k, t: (an.desde + k - (an.desde + 17)) * 2 * Math.PI / an.n }));
    lista.forEach((o) => { o.t = (o.t + 4 * Math.PI) % (2 * Math.PI); });
    lista.sort((a, b) => a.t - b.t);
    const L = lista.length;
    const dif = (a, b) => (b - a + 2 * Math.PI) % (2 * Math.PI);
    const pasos = lista.map((o, k) => dif(o.t, lista[(k + 1) % L].t)).sort((a, b) => a - b);
    const tip = pasos[Math.floor(L / 2)];
    lista.forEach((o, k) => {
      const prev = lista[(k - 1 + L) % L], next = lista[(k + 1) % L];
      const dP = dif(prev.t, o.t), dN = dif(o.t, next.t);
      const contig = (m, d) => Math.abs(m - o.n) === 1 || d < tip * 1.5;
      const t0 = o.t - (contig(prev.n, dP) && dP < tip * 1.8 ? dP / 2 : tip / 2);
      const t1 = o.t + (contig(next.n, dN) && dN < tip * 1.8 ? dN / 2 : tip / 2);
      out.push({ ...o, t0, t1, an });
    });
  }
  return (NM_SECTORES = out);
}
function zonaSector(sec) {
  const o = nmSectores().find((x) => x.n === sec); if (!o) return '';
  const x = Math.cos(o.t), y = Math.sin(o.t);
  const grada = o.an.nom + (sec >= 116 && sec <= 119 ? ' · Grada de animación' : '');
  let z;
  if (Math.abs(y) > 0.8) z = `Lateral ${y < 0 ? 'Oeste (Corts Valencianes)' : 'Este (Benicalap)'}${Math.abs(x) < 0.2 ? ', centro' : ''}`;
  else if (Math.abs(x) > 0.8) z = `Fondo ${x > 0 ? 'Norte (Palau de Congressos)' : 'Sur (Nuevo Centro)'}${Math.abs(y) < 0.2 ? ', centro' : ''}`;
  else z = `Esquina ${x > 0 ? 'Norte' : 'Sur'}-${y < 0 ? 'Oeste' : 'Este'}`;
  return `${grada} · ${z}`;
}
const abonosSector = (sec) => S.abonos.filter((a) => String(a.sector || '').trim() === String(sec));
function mapaNouMestalla() {
  const sel = S.secSel || null;
  const hueco = 0.004;
  let svg = '';
  // fondos grises (palcos, túneles, hospitality)
  svg += `<path d="${nmSector({ o: [190, 148], i: [112, 76] }, 0, Math.PI)}" fill="#d6d9dd"/><path d="${nmSector({ o: [190, 148], i: [112, 76] }, Math.PI, 2 * Math.PI)}" fill="#d6d9dd"/>`;
  for (const o of nmSectores()) {
    const nuestro = NM_PROPIOS.includes(o.n);
    const nAb = abonosSector(o.n).length;
    const col = o.n >= 116 && o.n <= 119 ? '#d7a6d8' : o.an.col;
    const c = (o.t0 + o.t1) / 2;
    const lp = nmPt([(o.an.i[0] + o.an.o[0]) / 2, (o.an.i[1] + o.an.o[1]) / 2], c);
    const fs = o.an.id === 'baja' ? 6.2 : o.an.id === 'media' ? 6.4 : 6.8;
    svg += `<g class="nm-sec${sel === o.n ? ' sel' : ''}${nuestro ? ' nuestro' : ''}${nAb ? ' con' : ''}" data-acc="selSector" data-sec="${o.n}"><title>Sector ${o.n}${nAb ? ` · ${nAb} abono${nAb > 1 ? 's' : ''} de la peña` : ''}</title>
      <path d="${nmSector(o.an, o.t0 + hueco, o.t1 - hueco)}" fill="${nuestro ? '#111' : col}"/><text x="${lp[0]}" y="${lp[1]}" font-size="${nuestro ? 9 : fs}">${o.n}</text></g>`;
  }
  // campo
  svg += `<rect x="-104" y="-68" width="208" height="136" rx="3" fill="#f4f4f4" stroke="#c9ccd0"/>
    <g stroke="#b9bdc2" stroke-width="1" fill="none"><rect x="-98" y="-62" width="196" height="124"/><line x1="0" y1="-62" x2="0" y2="62"/><circle r="15"/>
    <rect x="-98" y="-26" width="26" height="52"/><rect x="72" y="-26" width="26" height="52"/></g>`;
  // globos con nº de abonos en nuestros sectores
  for (const n of NM_PROPIOS) {
    const o = nmSectores().find((x) => x.n === n); const c = (o.t0 + o.t1) / 2;
    const p = nmPt([o.an.o[0] + 34, o.an.o[1] + 40], c);
    svg += `<g class="nm-globo" data-acc="selSector" data-sec="${n}"><rect x="${p[0] - 26}" y="${p[1] - 10}" width="52" height="20" rx="10"/><text x="${p[0]}" y="${p[1]}">${abonosSector(n).length} abonos</text></g>`;
  }
  svg += `<g class="nm-card"><text x="0" y="-262">OESTE</text><text x="0" y="272">ESTE</text>
    <text x="-318" y="0" transform="rotate(-90 -318 0)">SUR</text><text x="324" y="0" transform="rotate(90 324 0)">NORTE</text></g>`;
  const info = (sec) => {
    const ab = abonosSector(sec);
    return `<div class="nm-info" style="--c:${NM_PROPIOS.includes(sec) ? '#111' : (nmSectores().find((x) => x.n === sec)?.an.col || '#999')}"><div class="nm-num">${sec}</div><div><b>Sector ${sec}</b><div class="nota">${zonaSector(sec)}${sec >= 338 && sec <= 340 ? ' · zona visitante en Liga y Copa' : ''}</div>
      ${ab.length ? `<div class="nm-lista">${ab.map((a) => `<span>${esc(a.titular)}</span>`).join('')}</div>` : '<div class="nota">Ningún abono de la peña en este sector.</div>'}</div></div>`;
  };
  const resumen = sel ? info(sel) : NM_PROPIOS.map(info).join('');
  const ley = NM_ANILLOS.map((a) => `<span><i style="background:${a.col}"></i>${a.nom}</span>`).join('') + '<span><i style="background:#d7a6d8"></i>Animación</span><span><i style="background:#111"></i>Nuestros</span>';
  return `<div class="tarjeta nm-tarj"><div class="nm-cab"><h2>🏟 Nou Mestalla · sectores 2027-28</h2>${sel ? '<button class="enlace" data-acc="selSector" data-sec="">Ver nuestros sectores</button>' : ''}</div>
    <div class="nm-ley">${ley}</div>
    <div class="nm-wrap"><svg viewBox="-336 -282 672 566" class="nm-svg" role="img" aria-label="Plano de sectores del Nou Mestalla">${svg}</svg>
    <div class="nm-lado">${resumen}<p class="nota peq">Toca cualquier sector para ver en qué grada y zona está y si hay abonos de la peña.</p></div></div></div>`;
}
ACC.selSector = (el) => { const v = Number(el.dataset.sec); S.secSel = v && S.secSel !== v ? v : null; pintar(); };
ACC.verPin = (b) => { S.verPin[b.dataset.id] = !S.verPin[b.dataset.id]; pintar(); };
function formAbono(a = {}) {
  return `<div class="form">
    <div class="campo"><label>Titular</label><input id="b-tit" value="${esc(a.titular || '')}"></div>
    <div class="campo"><label>Nº de abonado</label><input id="b-num" value="${esc(a.num_abonado || '')}"></div>
    <div class="campo"><label>PIN</label><input id="b-pin" value="${esc(a.id ? S.pins[a.id] || '' : '')}"></div>
    <div class="campo"><label>Propuesta de sector</label><input id="b-sec" value="${esc(a.sector || '')}"></div>
    <div class="campo"><label>Envío</label><input id="b-env" value="${esc(a.envio || '')}"></div>
    <div class="campo"><label>Socio de la peña</label><select id="b-soc"><option value="">—</option>
      ${S.socios.map((s) => `<option value="${s.num}" ${a.socio_num === s.num ? 'selected' : ''}>${esc(s.nombre)}</option>`).join('')}</select></div>
    <div class="campo"><label><input type="checkbox" id="b-pena" ${a.es_pena ? 'checked' : ''}> Abono de la peña</label></div>
    <div class="campo"><label><input type="checkbox" id="b-rep" ${a.en_reparto ? 'checked' : ''}> Entra en el reparto de pases</label></div>
    <div class="campo ancho"><label>Nota</label><input id="b-nota" value="${esc(a.nota || '')}"></div></div>`;
}
ACC.nuevoAbono = () => abrirModal(`<h2>Nuevo abono</h2>${formAbono()}<div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarAbono">Guardar</button></div>`);
ACC.editarAbono = (el) => {
  const a = S.abonos.find((x) => x.id === Number(el.dataset.id));
  abrirModal(`<h2>Abono · ${esc(a.titular)}</h2>${formAbono(a)}<div class="acciones">
    <button class="btn rojo" data-acc="borrarAbono" data-id="${a.id}">Borrar</button><span style="flex:1"></span>
    <button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarAbono" data-id="${a.id}">Guardar</button></div>`);
};
ACC.guardarAbono = async (b) => {
  const datos = { titular: val('b-tit').toUpperCase(), num_abonado: val('b-num') || null, sector: val('b-sec') || null, envio: val('b-env') || null,
    socio_num: val('b-soc') ? Number(val('b-soc')) : null, es_pena: $('#b-pena').checked, en_reparto: $('#b-rep').checked, nota: val('b-nota') || null };
  if (!datos.titular) return aviso('Falta el titular.', true);
  let id = Number(b.dataset.id) || null, r;
  if (id) r = await sb.from('abonos').update(datos).eq('id', id);
  else { r = await sb.from('abonos').insert(datos).select('id').single(); id = r.data?.id; }
  if (fallo(r.error)) return;
  const r2 = await sb.from('abonos_privado').upsert({ abono_id: id, pin: val('b-pin') || null });
  if (fallo(r2.error)) return;
  await registrar(b.dataset.id ? 'Abono modificado' : 'Abono nuevo', datos.titular);
  cerrarModal(); await cargar(); pintar(); aviso('Abono guardado.');
};
ACC.borrarAbono = async (b) => {
  const a = S.abonos.find((x) => x.id === Number(b.dataset.id));
  if (!(await confirmar(`¿Borrar el abono de ${a.titular}?`))) return;
  const { error } = await sb.from('abonos').delete().eq('id', a.id);
  if (fallo(error)) return;
  await registrar('Abono borrado', a.titular, a.num_abonado);
  cerrarModal(); await cargar(); pintar();
};

// ======================================================================= RESUMEN
VISTAS.economico = () => {
  const t = activa(), st = stats(t.nombre);
  const pct = (x) => (st.total ? (x / st.total) * 100 : 0);
  const ventas = S.partidosPena.filter((p) => p.tipo === 'venta' && p.temporada === temporadaDe(new Date().toISOString()));
  const totVentas = ventas.reduce((x, p) => x + asigDe(p.id).reduce((y, a) => y + Number(a.precio || 0), 0), 0);
  return `<div class="barra"><h1>Económico</h1><span class="nota">Temporada ${esc(t.nombre)}</span></div>
  <div class="tarjeta">
    <div class="barra" style="margin-bottom:4px"><h2 style="margin:0;flex:1">Cuotas ${esc(t.nombre)}</h2><button class="enlace" data-ir="temporada">Abrir temporada</button></div>
    <div class="kpis" style="margin:10px 0 4px">
      <div class="kpi acento"><div class="et">Total</div><div class="val">${eur(st.total)}</div><div class="sub">${st.socios} socios · ${st.personas} personas</div></div>
      <div class="kpi"><div class="et">Cobrado</div><div class="val ok">${eur(st.cobrado)}</div><div class="sub">${Math.round(pct(st.cobrado))}%</div></div>
      <div class="kpi"><div class="et">Pendiente</div><div class="val">${eur(st.pendiente)}</div><div class="sub">${st.nPendientes} recibos</div></div>
      <div class="kpi"><div class="et">Devuelto</div><div class="val ${st.devuelto ? 'mal' : ''}">${eur(st.devuelto)}</div><div class="sub">${st.nDevueltos} recibos</div></div>
      <div class="kpi"><div class="et">Venta de entradas</div><div class="val">${eur(totVentas)}</div><div class="sub">${ventas.map((p) => esc(p.rival)).join(' y ') || 'sin partidos de venta'}</div></div>
    </div>
    <div class="progreso"><span style="width:${pct(st.cobrado)}%;background:#1e9e50"></span><span style="width:${pct(st.devuelto)}%;background:#c0392b"></span><span style="width:${pct(st.pendiente)}%;background:#f0b429"></span></div>
    <div class="leyenda"><span style="--c:#1e9e50">Cobrado</span><span style="--c:#c0392b">Devuelto</span><span style="--c:#f0b429">Pendiente</span><span style="--c:var(--borde)">Sin marcar</span></div>
  </div>
  ${VISTAS.resumen().replace('<h1>Resumen por temporada</h1>', '<h2 style="margin:0">Resumen por temporada</h2>')}`;
};
VISTAS.resumen = () => {
  const ts = S.temporadas.map((t) => ({ t, st: stats(t.nombre) }));
  const max = Math.max(1, ...ts.map((x) => x.st.total));
  const activos = S.socios.filter((s) => s.activo);
  return `<div class="barra">${volver}<h1>Resumen por temporada</h1></div>
  <div class="tabla-env"><table><thead><tr><th>Temporada</th><th class="num">Socios</th><th class="num">Personas</th><th class="num">Total</th><th class="num">Cobrado</th><th class="num">Devuelto</th><th class="num">Pendiente</th><th class="num">Sin marcar</th><th>Estado</th></tr></thead><tbody>
  ${ts.map(({ t, st }) => `<tr class="clic" data-acc="abrirTemp" data-t="${esc(t.nombre)}"><td><b>${esc(t.nombre)}</b></td><td class="num">${st.socios}</td><td class="num">${st.personas}</td>
    <td class="num">${eur(st.total)}</td><td class="num">${eur(st.cobrado)}</td><td class="num">${eur(st.devuelto)}</td><td class="num">${eur(st.pendiente)}</td><td class="num">${eur(st.sinMarcar)}</td>
    <td>${t.activa ? '<span class="etq e-Cobrado">activa</span> ' : ''}${t.cerrada ? '<span class="etq e-No">cerrada</span>' : ''}</td></tr>`).join('')}
  </tbody></table></div>
  <p class="nota">«Cobrado» incluye lo pagado en mano. «Sin marcar»: temporadas del Excel antiguo en las que no estaba marcado el pago.</p>
  <div class="tarjeta"><h2 style="margin-top:0">Cuotas por temporada</h2>
    <div class="grafico">${ts.map(({ t, st }) => `<div class="grupo"><div class="barras">
      <div class="barra-g" style="height:${(st.total / max) * 180}px;background:#0d0d0d" title="Total ${eur(st.total)}"></div>
      <div class="barra-g" style="height:${(st.cobrado / max) * 180}px;background:#ee7f00" title="Cobrado ${eur(st.cobrado)}"></div></div>
      <div class="peq">${esc(t.nombre)}</div></div>`).join('')}</div>
    <div class="leyenda"><span style="--c:#0d0d0d">Total</span><span style="--c:#ee7f00">Cobrado</span></div></div>
  <div class="kpis">
    <div class="kpi"><div class="et">Socios activos</div><div class="val">${activos.length}</div></div>
    <div class="kpi"><div class="et">De baja</div><div class="val">${S.socios.length - activos.length}</div></div>
    <div class="kpi"><div class="et">IBAN erróneos</div><div class="val">${activos.filter((s) => !s.iban_ok).length}</div></div>
    <div class="kpi"><div class="et">Abonos</div><div class="val">${S.abonos.length}</div></div>
  </div>`;
};
ACC.abrirTemp = (el) => { S.temporadaVista = el.dataset.t; ir('temporada'); };

// ======================================================================= INFORMES
VISTAS.informes = () => {
  const ts = S.temporadas;
  return `<div class="barra">${volver}<h1>Justificantes y listados</h1></div>
  <div class="tarjeta"><h2 style="margin-top:0">Justificante de pago</h2><div class="form">
    <div class="campo"><label>Socio</label><select id="j-socio">${S.socios.map((s) => `<option value="${s.num}">${esc(s.nombre)}</option>`).join('')}</select></div>
    <div class="campo"><label>Temporada</label><select id="j-temp">${ts.map((t) => `<option ${t.activa ? 'selected' : ''}>${esc(t.nombre)}</option>`).join('')}</select></div></div>
    <div class="acciones"><button class="btn" data-acc="justificante">Ver e imprimir / guardar PDF</button></div></div>
  <div class="tarjeta"><h2 style="margin-top:0">Listado de socios de una temporada</h2><div class="form">
    <div class="campo"><label>Temporada</label><select id="l-temp">${ts.map((t) => `<option ${t.activa ? 'selected' : ''}>${esc(t.nombre)}</option>`).join('')}</select></div></div>
    <div class="acciones"><button class="btn" data-acc="listado">Imprimir / guardar PDF</button></div></div>
  <div class="tarjeta"><h2 style="margin-top:0">Informe de cierre de temporada</h2><div class="form">
    <div class="campo"><label>Temporada</label><select id="c-temp">${ts.map((t) => `<option ${t.activa ? 'selected' : ''}>${esc(t.nombre)}</option>`).join('')}</select></div></div>
    <div class="acciones"><button class="btn" data-acc="informeCierre">Imprimir / guardar PDF</button></div></div>
  <p class="nota">Al imprimir, elige «Guardar como PDF» como impresora para obtener el archivo.</p>`;
};
ACC.justificante = async () => {
  const s = socio(Number(val('j-socio'))), tn = val('j-temp');
  const c = S.cuotas.find((x) => x.socio_num === s.num && x.temporada === tn);
  if (!c || !c.personas) return aviso(`${s.nombre} no tiene cuota en ${tn}.`, true);
  if (!['Cobrado', 'Pagado en mano'].includes(c.estado) && !(await confirmar(`En ${tn} la cuota figura como «${c.estado}», no como pagada. ¿Generar igualmente?`))) return;
  const pena = S.config.nombre_pena || 'La peña';
  const d = new Date(), mes = d.toLocaleDateString('es-ES', { month: 'long' });
  imprimir(`<div class="doc"><h1>JUSTIFICANTE DE PAGO DE CUOTA</h1><div class="sub">${esc(S.config.nombre_pena || 'Peña Valencianista de Muro')}</div>
    <p>${esc(pena)} certifica que D./Dña. <b>${esc(s.nombre)}</b> (socio nº ${s.num}) ha abonado la cuota de socio correspondiente a la temporada
    <b>${esc(tn)}</b>, por un importe de <b>${eur(importe(c))}</b>, ${c.estado === 'Pagado en mano' ? 'en efectivo' : 'mediante recibo domiciliado'}.</p>
    <p class="firma">En ${esc(S.config.localidad || '__________')}, a ${d.getDate()} de ${mes} de ${d.getFullYear()}.<br><br><br>El tesorero${S.config.tesorero ? ': ' + esc(S.config.tesorero) : ''}</p></div>`);
};
ACC.listado = () => {
  const tn = val('l-temp');
  const cs = cuotasDe(tn).map((c) => ({ ...c, s: socio(c.socio_num) })).sort((a, b) => a.s.nombre.localeCompare(b.s.nombre, 'es'));
  imprimir(`<div class="doc"><h1>LISTADO DE SOCIOS · ${esc(tn)}</h1><div class="sub">${esc(S.config.nombre_pena || 'Peña Valencianista de Muro')} · ${new Date().toLocaleDateString('es-ES')}</div>
    <table><thead><tr><th>#</th><th>Nº</th><th>Socio</th><th>Personas</th><th>Estado</th><th style="width:30%">Firma / observaciones</th></tr></thead><tbody>
    ${cs.map((c, i) => `<tr><td>${i + 1}</td><td>${c.s.num}</td><td>${esc(c.s.nombre)}</td><td>${c.personas}</td><td>${esc(c.estado)}</td><td></td></tr>`).join('')}</tbody></table></div>`);
};
ACC.informeCierre = () => imprimir(informeCierre(val('c-temp')));

// ======================================================================= HISTORIAL
VISTAS.historial = () => `<div class="barra">${volver}<h1>Historial</h1></div>
  <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Usuario</th><th>Tipo</th><th>Socio</th><th>Antes</th><th>Después</th></tr></thead><tbody>
  ${S.historial.map((h) => `<tr><td>${fechaHora(h.fecha)}</td><td>${esc(h.usuario || '')}</td><td>${esc(h.tipo)}</td><td>${esc(h.socio || '')}</td><td>${esc(h.antes || '')}</td><td>${esc(h.despues || '')}</td></tr>`).join('')}
  </tbody></table></div>`;

// ======================================================================= CONFIGURACIÓN
VISTAS.config = () => {
  const c = S.config;
  return `<div class="barra">${volver}<h1>Configuración</h1></div>
  <div class="tarjeta"><h2 style="margin-top:0">Datos de la peña</h2><div class="form">
    <div class="campo"><label>Nombre de la peña</label><input id="c-nombre" value="${esc(c.nombre_pena || '')}"></div>
    <div class="campo"><label>CIF</label><input id="c-cif" value="${esc(c.cif || '')}"></div>
    <div class="campo"><label>IBAN de la cuenta de la peña</label><input id="c-iban" class="mono" value="${esc(ibanBonito(c.iban_pena || ''))}" data-tecleo="ibanForm" data-num="pena">
      <div class="ayuda" id="iban-check"></div><div class="ayuda">La cuenta donde se cobran los recibos.</div></div>
    <div class="campo"><label>Identificador de acreedor SEPA</label><input id="c-acr" class="mono" value="${esc(c.acreedor_id || '')}">
      <div class="ayuda">Te lo da el banco. <button class="enlace" data-acc="calcAcreedor">Calcular desde el CIF</button></div></div>
    <div class="campo"><label>Fecha de cobro de la próxima remesa</label><input id="c-fecha" type="date" value="${esc(c.fecha_cobro || '')}"></div>
    <div class="campo"><label>Formato del fichero XML</label><select id="c-fmt">${['pain.008.001.08', 'pain.008.001.02'].map((f) => `<option ${c.formato_xml === f ? 'selected' : ''}>${f}</option>`).join('')}</select>
      <div class="ayuda">Si el banco rechaza el .08, prueba con el .02.</div></div>
    <div class="campo"><label>Nombre del tesorero (justificantes)</label><input id="c-tes" value="${esc(c.tesorero || '')}"></div>
    <div class="campo"><label>Localidad (justificantes)</label><input id="c-loc" value="${esc(c.localidad || '')}"></div>
  </div><div class="acciones"><button class="btn" data-acc="guardarConfig">Guardar datos</button></div></div>

  <div class="tarjeta"><h2 style="margin-top:0">Escudo de la peña</h2>
    <p class="nota">Ahora se muestra el escudo del Valencia CF. Si subes otra imagen (PNG o JPG), se usará esa en la cabecera y en la pantalla de acceso; con «Quitar» vuelve el del Valencia.</p>
    <input type="file" id="c-escudo" accept="image/png,image/jpeg,image/webp,image/svg+xml">
    <div class="acciones"><button class="btn" data-acc="subirEscudo">Subir escudo</button>${c.escudo_url ? '<button class="btn gris" data-acc="quitarEscudo">Quitar</button>' : ''}</div></div>

  <div class="tarjeta"><h2 style="margin-top:0">Temporadas</h2>
    <div class="tabla-env"><table><thead><tr><th>Temporada</th><th>Precio</th><th>Concepto del recibo</th><th></th></tr></thead><tbody>
    ${S.temporadas.map((t) => `<tr><td><b>${esc(t.nombre)}</b> ${t.activa ? '<span class="etq e-Cobrado">activa</span>' : ''} ${t.cerrada ? '<span class="etq e-No">cerrada</span>' : ''}</td>
      <td><input class="celda" style="width:80px" type="number" step="0.01" value="${Number(t.precio)}" data-cambio="tempPrecio" data-t="${esc(t.nombre)}" ${t.cerrada ? 'disabled' : ''}></td>
      <td><input class="celda" style="width:100%" value="${esc(t.concepto || '')}" data-cambio="tempConcepto" data-t="${esc(t.nombre)}"></td>
      <td>${t.activa ? '' : `<button class="btn gris chico" data-acc="activarTemp" data-t="${esc(t.nombre)}">Hacer activa</button>`}</td></tr>`).join('')}
    </tbody></table></div></div>

  <div class="tarjeta"><h2 style="margin-top:0">Bancos (código de entidad → BIC)</h2>
    <p class="nota">El BIC de cada socio sale de esta tabla con las cifras 5 a 8 de su IBAN.</p>
    <div class="tabla-env"><table><thead><tr><th>Código</th><th>Banco</th><th>BIC</th><th>Nota</th><th></th></tr></thead><tbody>
    ${S.bancos.sort((a, b) => a.codigo.localeCompare(b.codigo)).map((b) => `<tr><td class="mono">${esc(b.codigo)}</td>
      <td><input class="celda" value="${esc(b.banco)}" data-cambio="banco" data-c="${esc(b.codigo)}" data-k="banco"></td>
      <td><input class="celda mono" value="${esc(b.bic || '')}" data-cambio="banco" data-c="${esc(b.codigo)}" data-k="bic"></td>
      <td><input class="celda" style="width:100%" value="${esc(b.nota || '')}" data-cambio="banco" data-c="${esc(b.codigo)}" data-k="nota"></td>
      <td><button class="btn gris chico" data-acc="borrarBanco" data-c="${esc(b.codigo)}">✕</button></td></tr>`).join('')}
    <tr><td><input class="celda mono" id="nb-cod" placeholder="0000" style="width:70px" maxlength="4"></td><td><input class="celda" id="nb-ban" placeholder="Banco"></td>
      <td><input class="celda mono" id="nb-bic" placeholder="BIC"></td><td></td><td><button class="btn chico" data-acc="nuevoBanco">Añadir</button></td></tr>
    </tbody></table></div></div>`;
};
ACC.calcAcreedor = () => {
  const id = idAcreedor(val('c-cif'));
  if (!id) return aviso('Escribe primero el CIF.', true);
  $('#c-acr').value = id;
  aviso('Calculado con sufijo 000. Compruébalo con el banco y pulsa Guardar.');
};
ACC.guardarConfig = async () => {
  const iban = limpiarIban(val('c-iban'));
  if (iban && !ibanValido(iban)) return aviso('El IBAN de la peña no es correcto.', true);
  const datos = { nombre_pena: val('c-nombre') || null, cif: val('c-cif').toUpperCase() || null, iban_pena: iban || null,
    acreedor_id: val('c-acr').toUpperCase().replace(/\s/g, '') || null, fecha_cobro: val('c-fecha') || null, formato_xml: val('c-fmt'),
    tesorero: val('c-tes') || null, localidad: val('c-loc') || null };
  const { error } = await sb.from('config').update(datos).eq('id', 1);
  if (fallo(error)) return;
  await registrar('Configuración', null, null, 'Datos de la peña actualizados');
  await cargar(); pintar(); aviso('Datos guardados.');
};
ACC.subirEscudo = async () => {
  const f = $('#c-escudo').files[0];
  if (!f) return aviso('Elige primero una imagen.', true);
  if (f.size > 3 * 1024 * 1024) return aviso('La imagen pesa más de 3 MB.', true);
  const { error } = await sb.storage.from('publico').upload('escudo', f, { upsert: true, contentType: f.type });
  if (fallo(error)) return;
  const url = sb.storage.from('publico').getPublicUrl('escudo').data.publicUrl + '?v=' + Date.now();
  const r = await sb.from('config').update({ escudo_url: url }).eq('id', 1);
  if (fallo(r.error)) return;
  await cargar(); pintar(); aviso('Escudo actualizado.');
};
ACC.quitarEscudo = async () => {
  await sb.storage.from('publico').remove(['escudo']);
  await sb.from('config').update({ escudo_url: null }).eq('id', 1);
  await cargar(); pintar();
};
CAMBIO.tempPrecio = async (el) => {
  const { error } = await sb.from('temporadas').update({ precio: Number(el.value) }).eq('nombre', el.dataset.t);
  if (!fallo(error)) { await registrar('Precio de temporada', null, el.dataset.t, el.value + ' €'); await cargar(); aviso('Precio guardado.'); }
};
CAMBIO.tempConcepto = async (el) => {
  const { error } = await sb.from('temporadas').update({ concepto: el.value.trim() }).eq('nombre', el.dataset.t);
  if (!fallo(error)) { await cargar(); aviso('Concepto guardado.'); }
};
ACC.activarTemp = async (el) => {
  if (!(await confirmar(`¿Hacer activa la temporada ${el.dataset.t}? La remesa y la portada pasarán a usarla.`))) return;
  let r = await sb.from('temporadas').update({ activa: false }).eq('activa', true);
  if (fallo(r.error)) return;
  r = await sb.from('temporadas').update({ activa: true }).eq('nombre', el.dataset.t);
  if (fallo(r.error)) return;
  await registrar('Temporada activa', null, null, el.dataset.t);
  await cargar(); pintar();
};
CAMBIO.banco = async (el) => {
  const { error } = await sb.from('bancos').update({ [el.dataset.k]: el.value.trim().toUpperCase() === '' ? null : (el.dataset.k === 'bic' ? el.value.trim().toUpperCase() : el.value.trim()) }).eq('codigo', el.dataset.c);
  if (!fallo(error)) { await cargar(); aviso('Guardado.'); }
};
ACC.nuevoBanco = async () => {
  const codigo = val('nb-cod');
  if (!/^\d{4}$/.test(codigo)) return aviso('El código son 4 cifras.', true);
  const { error } = await sb.from('bancos').insert({ codigo, banco: val('nb-ban') || codigo, bic: val('nb-bic').toUpperCase() || null });
  if (fallo(error)) return;
  await cargar(); pintar(); aviso('Banco añadido.');
};
ACC.borrarBanco = async (el) => {
  if (!(await confirmar(`¿Borrar el banco ${el.dataset.c}?`))) return;
  const { error } = await sb.from('bancos').delete().eq('codigo', el.dataset.c);
  if (!fallo(error)) { await cargar(); pintar(); }
};

// ======================================================================= USUARIOS
VISTAS.usuarios = () => `<div class="barra">${volver}<h1>Usuarios</h1><button class="btn gris" data-acc="verComo" data-rol="autobus">👁 Ver como Autobús</button><button class="btn gris" data-acc="verComo" data-rol="lector">👁 Ver como Consulta</button><button class="btn" data-acc="nuevoUsuario">+ Nuevo usuario</button></div>
  ${S.solicitudes.length ? `<h2>Solicitudes de acceso</h2><div class="tabla-env" style="margin-bottom:18px"><table><thead><tr><th>Fecha</th><th>Nombre</th><th>Correo</th><th>Mensaje</th><th></th></tr></thead><tbody>
    ${S.solicitudes.map((q) => `<tr><td>${fechaHora(q.fecha)}</td><td><b>${esc(q.nombre)}</b></td><td>${esc(q.email)}</td><td class="peq">${esc(q.mensaje || '')}</td>
      <td><button class="btn chico" data-acc="nuevoUsuario" data-sol="${q.id}">Dar acceso</button> <button class="btn gris chico" data-acc="descartarSolicitud" data-sol="${q.id}">Descartar</button></td></tr>`).join('')}
    </tbody></table></div><h2>Con acceso</h2>` : ''}
  <p class="nota">Los usuarios de «Autobús y pases» solo ven partidos, pases y el aviso del autobús: nada de cuotas, socios ni dinero. Los de consulta ven socios, temporadas, devueltos, abonos y resúmenes, pero no pueden cambiar nada ni ver IBAN completos, teléfonos ni PIN. Solo tú eres administrador.</p>
  <div class="tabla-env"><table><thead><tr><th>Nombre</th><th>Correo</th><th>Rol</th><th>Desde</th><th></th></tr></thead><tbody>
  ${S.perfiles.map((p) => `<tr><td>${esc(p.nombre || '')}</td><td>${esc(verUsuario(p.email))}</td><td>${p.rol === 'admin' ? '<b>Administrador</b>' : p.rol === 'autobus' ? 'Autobús y pases' : 'Consulta'}${p.bloqueado ? ' <span class="etq e-Devuelto">Bloqueado</span>' : ''}</td><td>${fecha(p.creado)}</td>
    <td>${p.user_id === S.yo.user_id ? '<span class="nota">tú</span>' : `<button class="btn gris chico" data-acc="passUsuario" data-id="${p.user_id}">Cambiar contraseña</button>
      <button class="btn gris chico" data-acc="bloquearUsuario" data-id="${p.user_id}">${p.bloqueado ? '🔓 Desbloquear' : '🚫 Bloquear'}</button>
      <button class="btn rojo chico" data-acc="borrarUsuario" data-id="${p.user_id}">Quitar acceso</button>`}</td></tr>`).join('')}
  </tbody></table></div>`;
ACC.nuevoUsuario = (b) => { const sol = S.solicitudes.find((q) => String(q.id) === b?.dataset?.sol) || {}; abrirModal(`<h2>Nuevo usuario</h2><div class="form">
  <div class="campo ancho"><label>Tipo de usuario</label><select id="u-rol">
    <option value="lector">Consulta: ve socios, temporadas y resúmenes (sin cambiar nada)</option>
    <option value="autobus">Autobús y pases: solo partidos, pases y avisos (nada económico)</option></select></div>
  <div class="campo"><label>Nombre</label><input id="u-nombre" value="${esc(sol.nombre || '')}"></div>
  <div class="campo"><label>Correo o nombre de usuario</label><input id="u-email" type="text" value="${esc(sol.email || '')}" placeholder="ej.: autobus"></div>
  <div class="campo"><label>Contraseña provisional (mínimo 8)</label><input id="u-pass" value="${Math.random().toString(36).slice(2, 7)}-${Math.random().toString(36).slice(2, 7)}"></div></div>
  <p class="nota">Pásale la dirección de la web, su correo y esta contraseña. Podrá cambiarla en «Mi cuenta».</p>
  <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="crearUsuario" data-sol="${sol.id || ''}">Crear usuario</button></div>`); };
ACC.crearUsuario = async (b) => {
  b.disabled = true;
  const r = await sb.functions.invoke('usuarios', { body: { accion: 'crear', email: aCorreo(val('u-email')), password: val('u-pass'), nombre: val('u-nombre'), rol: $('#u-rol').value } });
  const err = await errorDe(r);
  if (err) { b.disabled = false; return aviso(err, true); }
  if (b.dataset.sol) await sb.from('solicitudes').update({ estado: 'aceptada' }).eq('id', Number(b.dataset.sol));
  await registrar('Acceso concedido', val('u-nombre') || val('u-email'));
  const datos = `Web: ${location.origin}${location.pathname}\nUsuario: ${verUsuario(aCorreo(val('u-email')))}\nContraseña: ${val('u-pass')}`;
  cerrarModal(); await cargar(); pintar();
  abrirModal(`<h2>Usuario creado</h2><p>Envíale estos datos:</p><textarea rows="4" style="width:100%" readonly>${esc(datos)}</textarea>
    <div class="acciones"><button class="btn" data-acc="cerrar">Hecho</button></div>`);
};
ACC.descartarSolicitud = async (b) => {
  const { error } = await sb.from('solicitudes').update({ estado: 'descartada' }).eq('id', Number(b.dataset.sol));
  if (fallo(error)) return;
  await cargar(); pintar();
};
ACC.passUsuario = (el) => {
  const p = S.perfiles.find((x) => x.user_id === el.dataset.id);
  abrirModal(`<h2>Contraseña de ${esc(p.nombre || p.email)}</h2><div class="campo"><label>Nueva contraseña (mínimo 8)</label><input id="u-pass"></div>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarPassUsuario" data-id="${p.user_id}">Guardar</button></div>`);
};
ACC.guardarPassUsuario = async (b) => {
  const r = await sb.functions.invoke('usuarios', { body: { accion: 'password', user_id: b.dataset.id, password: val('u-pass') } });
  const err = await errorDe(r);
  if (err) return aviso(err, true);
  cerrarModal(); aviso('Contraseña cambiada.');
};
ACC.borrarUsuario = async (el) => {
  const p = S.perfiles.find((x) => x.user_id === el.dataset.id);
  if (!(await confirmar(`¿Quitar el acceso a ${p.nombre || p.email}?`))) return;
  const r = await sb.functions.invoke('usuarios', { body: { accion: 'borrar', user_id: p.user_id } });
  const err = await errorDe(r);
  if (err) return aviso(err, true);
  await cargar(); pintar(); aviso('Acceso quitado.');
};

// ======================================================================= COPIA EN EXCEL
ACC.copiaExcel = async () => {
  const X = await xlsx();
  const wb = X.utils.book_new();
  const hoja = (nombre, filas) => X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(filas), nombre);
  hoja('Socios', [['Nº', 'Nombre', 'IBAN', 'Teléfono', 'Email', 'Ref. mandato', 'Fecha firma', 'Alta', 'Activo', 'Baja', 'Observaciones'],
    ...S.socios.map((s) => { const p = S.priv[s.num] || {}; return [s.num, s.nombre, p.iban || '', p.telefono || '', p.email || '', s.mandato_ref || '', s.mandato_fecha || '', s.alta_temporada || '', s.activo ? 'Sí' : 'No', s.baja_temporada || '', s.observaciones || '']; })]);
  hoja('Lista de socios', [['Nº', 'Antigüedad', 'Nombre', 'Nuevo', 'Va con', 'DNI', 'Dirección', 'Población', 'Teléfono', 'Niño', 'Pago', 'Baja', 'Notas'],
    ...ordenFamilias(S.censo).map((c) => [c.num, c.antiguedad ?? '', c.nombre, esNuevo(c) ? 'NUEVO ' + c.alta_temporada : '', titularDe(c) ? `nº ${titularDe(c).num} ${titularDe(c).nombre}` : '', c.dni || '', c.direccion || '', c.poblacion || '', c.telefono || '', c.nino ? 'Sí' : '', pagoCenso(c) === 'banco' ? 'Banco' : 'Metálico', c.baja ? 'Sí' : '', c.notas || ''])]);
  hoja('Cobros en mano', [['Nº', 'Socio', 'Temporada', 'Importe', 'Fecha', 'Nota', 'Cobrado por'], ...S.pagosMet.map((p) => { const c = S.censo.find((x) => x.num === p.censo_num); return [p.censo_num, c?.nombre || '', p.temporada, Number(p.importe), p.fecha, p.nota || '', p.usuario || '']; })]);
  for (const t of S.temporadas) {
    hoja(t.nombre, [['Nº', 'Socio', 'Personas', 'Importe', 'Estado', 'Observaciones'],
      ...cuotasDe(t.nombre).map((c) => { const s = socio(c.socio_num); return [s.num, s.nombre, c.personas, importe(c), c.estado, c.observaciones || '']; })
        .sort((a, b) => a[1].localeCompare(b[1], 'es'))]);
  }
  hoja('Abonos', [['Titular', 'Nº abonado', 'PIN', 'Sector', 'Envío', 'Socio', 'De la peña', 'Nota'],
    ...S.abonos.map((a) => [a.titular, a.num_abonado || '', S.pins[a.id] || '', a.sector || '', a.envio || '', a.socio_num ? socio(a.socio_num)?.nombre : '', a.es_pena ? 'Sí' : '', a.nota || ''])]);
  hoja('Bancos', [['Código', 'Banco', 'BIC', 'Nota'], ...S.bancos.map((b) => [b.codigo, b.banco, b.bic || '', b.nota || ''])]);
  hoja('Historial', [['Fecha', 'Usuario', 'Tipo', 'Socio', 'Antes', 'Después'], ...S.historial.map((h) => [fechaHora(h.fecha), h.usuario || '', h.tipo, h.socio || '', h.antes || '', h.despues || ''])]);
  X.writeFile(wb, `Copia_tesoreria_${sello()}.xlsx`);
  aviso('Copia descargada. Contiene IBAN y PIN: guárdala en un sitio seguro.');
};

arrancar();

// ======================================================================= LISTA COMPLETA DE SOCIOS (censo)
S.censo = S.censo || []; S.buscaCenso = ''; S.filtroCenso = 'todos'; S.pobCenso = '';
const titularDe = (c) => (c?.titular_num ? S.censo.find((x) => x.num === c.titular_num && x.num !== c.num) || null : null);
const acompDe = (c) => S.censo.filter((x) => x.titular_num === c.num && !x.baja);
const pagoCenso = (c, prof = 0) => { const t = prof < 3 ? titularDe(c) : null; if (t) return pagoCenso(t, prof + 1); const s = c.socio_num ? socio(c.socio_num) : null; return s && s.activo ? 'banco' : 'metalico'; };
const telLimpio = (t) => String(t || '').replace(/\D/g, '');
const esMovil = (t) => /^[67]\d{8}$/.test(telLimpio(t));
function filasCenso() {
  const b = S.buscaCenso.toLowerCase().trim(), bn = b.replace(/\s/g, '');
  return S.censo.filter((c) => {
    if (c.baja && S.filtroCenso !== 'bajas') return false;
    if (S.filtroCenso === 'bajas' && !c.baja) return false;
    if (S.filtroCenso === 'banco' && pagoCenso(c) !== 'banco') return false;
    if (S.filtroCenso === 'metalico' && pagoCenso(c) !== 'metalico') return false;
    if (S.filtroCenso === 'ninos' && !c.nino) return false;
    if (S.filtroCenso === 'sintel' && c.telefono) return false;
    if (S.filtroCenso === 'sinpagar' && estadoCuotaCenso(c).pagada) return false;
    if (S.filtroCenso === 'nuevos' && !esNuevo(c)) return false;
    if (S.filtroCenso === 'familias' && familiaDe(c).length < 2) return false;
    if (S.pobCenso && c.poblacion !== S.pobCenso) return false;
    if (!b) return true;
    return c.nombre.toLowerCase().includes(b) || String(c.num) === b || String(c.antiguedad) === b ||
      (bn.length > 2 && (telLimpio(c.telefono).includes(bn) || String(c.dni || '').toLowerCase().replace(/\W/g, '').includes(bn.replace(/\W/g, '')))) ||
      String(c.direccion || '').toLowerCase().includes(b) || String(c.poblacion || '').toLowerCase().includes(b);
  });
}
function tablaCenso() {
  const lista = ordenFamilias(filasCenso());
  const filas = lista.map((c) => {
    const pg = pagoCenso(c);
    const fam = familiaDe(c);
    return `<tr class="clic ${c.baja ? 'baja' : ''} ${esNuevo(c) ? 'fila-nueva' : ''} ${fam.length > 1 ? 'fila-fam' : ''}" ${fam.length > 1 ? `style="--fam:${colorFamilia(fam[0].num)}"` : ''} data-acc="verCenso" data-num="${c.num}">
      <td class="num"><b>${c.num}</b></td><td class="num">${c.antiguedad ?? ''}</td>
      <td><b>${esc(c.nombre)}</b>${S.admin && S.notas[claveNotaCenso(c)] ? ' <span title="Tiene nota privada">🔒</span>' : ''}${c.nino ? ' <span class="etq e-Pendiente">niño</span>' : ''}${esNuevo(c) ? ` <span class="etq e-nuevo">🆕 Nuevo ${esc(c.alta_temporada)}</span>` : ''}${familiaDe(c).length > 1 ? ` <span class="etq-fam" style="--fam:${colorFamilia(familiaDe(c)[0].num)}">Juntos ${familiaDe(c)[0].num}</span>` : ''}${titularDe(c) ? `<div class="va-con">👥 va con <b>${esc(titularDe(c).nombre)}</b> (nº ${titularDe(c).num})</div>` : ''}${acompDe(c).length ? `<div class="va-con">👥 +${acompDe(c).length} acompañante${acompDe(c).length > 1 ? 's' : ''}: ${acompDe(c).map((x) => esc(nombrePila(x.nombre))).join(', ')}</div>` : ''}${c.notas ? `<div class="nota peq">${esc(c.notas)}</div>` : ''}</td>
      <td class="mono">${esc(c.dni || '')}</td><td>${esc(c.direccion || '')}</td><td>${esc(c.poblacion || '')}</td>
      <td class="mono">${esc(c.telefono || '')}</td>
      <td>${pg === 'banco' ? '<span class="etq e-Cobrado">🏦 Banco</span>' : '<span class="etq e-Metal">💶 Metálico</span>'}</td>
      <td>${celdaCuotaCenso(c)}</td></tr>`;
  }).join('');
  return `<div class="nota" style="margin:6px 0">${lista.length} de ${S.censo.filter((c) => !c.baja).length} socios</div>
    <div class="tabla-env"><table><thead><tr><th class="num" data-orden>Nº</th><th class="num" data-orden title="Número por antigüedad">Antig.</th><th data-orden>Nombre</th><th>DNI</th><th>Dirección</th><th data-orden>Población</th><th>Teléfono</th><th data-orden>Pago</th><th data-orden>Cuota ${esc(activa()?.nombre || '')}</th></tr></thead>
    <tbody>${filas || '<tr><td colspan="9">Nadie coincide con la búsqueda.</td></tr>'}</tbody></table></div>`;
}
VISTAS.censo = () => {
  const vivos = S.censo.filter((c) => !c.baja);
  const banco = vivos.filter((c) => pagoCenso(c) === 'banco').length;
  const ninos = vivos.filter((c) => c.nino).length;
  const enLista = new Set(S.censo.map((c) => c.socio_num).filter(Boolean));
  const fuera = S.socios.filter((s) => s.activo && !enLista.has(s.num));
  const pobs = [...new Set(vivos.map((c) => c.poblacion).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'es'));
  const huecos = [];
  const max = Math.max(0, ...S.censo.map((c) => c.num));
  for (let i = 1; i <= max; i++) if (!S.censo.some((c) => c.num === i)) huecos.push(i);
  const filtros = [['todos', 'Todos'], ['nuevos', `🆕 Nuevos (${S.censo.filter((c) => !c.baja && esNuevo(c)).length})`], ['familias', '👥 Van juntos'], ['sinpagar', '⏳ Sin pagar'], ['banco', '🏦 Banco'], ['metalico', '💶 Metálico'], ['ninos', 'Niños'], ['sintel', 'Sin teléfono'], ['bajas', 'Bajas']];
  return `<div class="barra">${volver}<h1>Lista de socios</h1>
    <input type="search" class="buscador" id="busca-censo" placeholder="Buscar nombre, nº, DNI, teléfono, calle…" value="${esc(S.buscaCenso)}" data-tecleo="buscaCenso">
    ${S.admin ? '<button class="btn" data-acc="nuevoCenso">+ Añadir socio</button>' : ''}
    <button class="btn gris" data-acc="excelCenso">⬇ Excel</button><button class="btn gris" data-acc="pdfCenso">⬇ PDF</button><button class="btn gris" data-acc="imprimirCenso">🖨 Imprimir</button></div>
  <div class="kpis">
    <div class="kpi"><div class="et">Socios</div><div class="val">${vivos.length}</div></div>
    <div class="kpi"><div class="et">🏦 Por banco</div><div class="val">${banco}</div></div>
    <div class="kpi"><div class="et">💶 En metálico</div><div class="val">${vivos.length - banco}</div><div class="sub">${vivos.filter((c) => pagoCenso(c) === 'metalico' && pagoMetDe(c.num)).length} ya han pagado la cuota</div></div>
    <div class="kpi"><div class="et">Niños</div><div class="val">${ninos}</div></div>
  </div>
  ${fuera.length ? `<details class="alerta fuera-lista"><summary>⚠️ <b>${fuera.length} domiciliado(s) pagan por banco pero no están en la lista</b> (pulsa para verlos)</summary><div style="margin-top:6px">${fuera.map((s) => esc(s.nombre)).join(' · ')}</div>${S.admin ? '<div class="nota" style="margin-top:6px">Si siguen siendo socios, añádelos con «+ Añadir socio» y elige su nombre en «Domiciliado».</div>' : ''}</details>` : ''}
  ${huecos.length ? `<p class="nota">Números sin nadie en la lista: ${huecos.join(', ')}.</p>` : ''}
  <div class="chips">${filtros.map(([k, t]) => `<button class="chip ${S.filtroCenso === k ? 'activo' : ''}" data-acc="filtroCenso" data-f="${k}">${t}</button>`).join('')}</div>
  <div class="chips desliza"><span class="nota">📍</span><button class="chip ${!S.pobCenso ? 'activo' : ''}" data-acc="pobCensoB" data-p="">Todos los pueblos</button>${pobs.map((p) => `<button class="chip ${S.pobCenso === p ? 'activo' : ''}" data-acc="pobCensoB" data-p="${esc(p)}">${esc(p[0] + p.slice(1).toLowerCase())}</button>`).join('')}</div>
  <p class="nota">«Banco» = paga por remesa (está en Socios domiciliados). El resto paga en metálico. Pulsa en un socio para ver su ficha.</p>
  <div id="censo-tabla">${tablaCenso()}</div>`;
};
TECLEO.buscaCenso = (el) => { S.buscaCenso = el.value; $('#censo-tabla').innerHTML = tablaCenso(); };
CAMBIO.pobCenso = (el) => { S.pobCenso = el.value; pintar(); };
ACC.pobCensoB = (b) => { S.pobCenso = b.dataset.p; pintar(); };
ACC.filtroCenso = (el) => { S.filtroCenso = el.dataset.f; pintar(); };
function formCenso(c = {}) {
  const opts = S.socios.slice().sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'))
    .map((s) => `<option value="${s.num}" ${c.socio_num === s.num ? 'selected' : ''}>${esc(s.nombre)}${s.activo ? '' : ' (baja banco)'}</option>`).join('');
  const sig = Math.max(0, ...S.censo.map((x) => x.num)) + 1, sigA = Math.max(0, ...S.censo.map((x) => x.antiguedad || 0)) + 1;
  return `<div class="form">
    <div class="campo"><label>Nº de socio</label><input id="c-num" type="number" min="1" value="${c.num ?? sig}" ${c.num ? 'disabled' : ''}></div>
    <div class="campo"><label>Nº por antigüedad</label><input id="c-ant" type="number" min="1" value="${c.antiguedad ?? sigA}"></div>
    <div class="campo ancho"><label>Nombre y apellidos</label><input id="c-nom" value="${esc(c.nombre || '')}"></div>
    <div class="campo"><label>DNI</label><input id="c-dni" value="${esc(c.dni || '')}"></div>
    <div class="campo"><label>Teléfono</label><input id="c-tel" inputmode="tel" value="${esc(c.telefono || '')}"></div>
    <div class="campo ancho"><label>Dirección</label><input id="c-dir" value="${esc(c.direccion || '')}"></div>
    <div class="campo"><label>Población</label><input id="c-pob" value="${esc(c.poblacion || 'MURO')}"></div>
    <div class="campo"><label class="chk"><input type="checkbox" id="c-nino" ${c.nino ? 'checked' : ''}> Es niño</label></div>
    <div class="campo ancho"><label>¿Su cuota va con la de otro socio? <span class="nota">(acompañante: hijo, pareja…)</span></label><select id="c-tit"><option value="">— No, paga la suya —</option>${S.censo.filter((x) => x.num !== c.num && !x.titular_num && !x.baja).map((x) => `<option value="${x.num}" ${c.titular_num === x.num ? 'selected' : ''}>${x.num} · ${esc(x.nombre)}</option>`).join('')}</select></div>
    <div class="campo ancho"><label>Domiciliado (paga por banco)</label><select id="c-soc"><option value="">— No, paga en metálico —</option>${opts}</select></div>
    <div class="campo ancho"><label>Notas</label><textarea id="c-notas" rows="2">${esc(c.notas || '')}</textarea></div>
  </div>`;
}
ACC.verCenso = (el) => {
  const c = S.censo.find((x) => x.num === Number(el.dataset.num));
  if (!c) return;
  const s = c.socio_num ? socio(c.socio_num) : null, pg = pagoCenso(c), t = telLimpio(c.telefono);
  const lectura = `<div class="ficha-c">
    <div class="fc-cab"><div class="fc-num">${c.num}</div><div><h2 style="margin:0">${esc(c.nombre)}</h2>
      <div class="nota">Nº ${c.antiguedad ?? '—'} por antigüedad${c.nino ? ' · niño' : ''}${c.baja ? ' · <b>de baja</b>' : ''}</div></div></div>
    <dl class="fc-datos"><dt>DNI</dt><dd class="mono">${esc(c.dni || '—')}</dd><dt>Dirección</dt><dd>${esc(c.direccion || '—')}</dd>
      <dt>Población</dt><dd>${esc(c.poblacion || '—')}</dd><dt>Teléfono</dt><dd class="mono">${esc(c.telefono || '—')}</dd>
      ${titularDe(c) ? `<dt>Va con</dt><dd><a href="#" data-acc="verCenso" data-num="${titularDe(c).num}">👥 ${esc(titularDe(c).nombre)} (nº ${titularDe(c).num})</a> · su cuota va con la de él</dd>` : ''}
      ${acompDe(c).length ? `<dt>Acompañantes</dt><dd>${acompDe(c).map((x) => `<a href="#" data-acc="verCenso" data-num="${x.num}">${esc(x.nombre)} (nº ${x.num})</a>`).join('<br>')}</dd>` : ''}
      <dt>Pago</dt><dd>${pg === 'banco' ? `🏦 Banco${titularDe(c) ? ' (con su titular)' : s ? ` (domiciliado nº ${s.num})` : ''}` : '💶 Metálico'}${s && !s.activo ? ' · domiciliación de baja' : ''}</dd>
      ${c.notas ? `<dt>Notas</dt><dd>${esc(c.notas)}</dd>` : ''}</dl>
    <div class="acciones" style="justify-content:flex-start">
      ${t ? `<a class="btn gris" href="tel:${t}">📞 Llamar</a>` : ''}
      ${esMovil(t) ? `<a class="btn gris" href="https://api.whatsapp.com/send?phone=34${t}" target="_blank" rel="noopener">💬 WhatsApp</a>` : ''}
      ${s ? `<button class="btn gris" data-acc="editarSocio" data-num="${s.num}">Ver ficha bancaria</button>` : ''}
      ${S.admin ? `<button class="btn gris" data-acc="verMiPenaCenso" data-num="${c.num}">👁 Ver su Mi peña</button>` : ''}
      ${S.admin && pg === 'metalico' ? `<button class="btn gris" data-acc="bloqueoMiPenaCenso" data-num="${c.num}">${S.bloqueosCenso.has(c.num) ? '✅ Activar su Mi peña' : '🚫 Desactivar su Mi peña'}</button>` : ''}</div>
    ${bloqueCuotaFicha(c)}${bloqueNota(claveNotaCenso(c))}</div>`;
  abrirModal(`${lectura}${S.admin ? `<details class="fc-edit"><summary>✏️ Modificar datos</summary>${formCenso(c)}
    <div class="acciones">${c.baja ? `<button class="btn gris" data-acc="bajaCenso" data-num="${c.num}" data-v="0">Volver a dar de alta</button>` : `<button class="btn gris" data-acc="bajaCenso" data-num="${c.num}" data-v="1">Dar de baja</button>`}
    <button class="btn" data-acc="guardarCenso" data-num="${c.num}">Guardar cambios</button></div></details>` : ''}
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cerrar</button></div>`);
};
ACC.nuevoCenso = () => abrirModal(`<h2>Añadir socio a la lista</h2>${formCenso()}
  <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarCenso">Guardar</button></div>`);
ACC.guardarCenso = async (b) => {
  const nuevo = !b.dataset.num;
  const num = Number(nuevo ? val('c-num') : b.dataset.num);
  const nombre = val('c-nom').toUpperCase().replace(/\s+/g, ' ').trim();
  if (!num || num < 1) return aviso('Pon un nº de socio.', true);
  if (!nombre) return aviso('Falta el nombre.', true);
  if (nuevo && S.censo.some((c) => c.num === num)) return aviso(`El nº ${num} ya lo tiene ${S.censo.find((c) => c.num === num).nombre}.`, true);
  const fila = { num, antiguedad: Number(val('c-ant')) || null, nombre, dni: val('c-dni').toUpperCase() || null, telefono: val('c-tel') || null,
    direccion: val('c-dir').toUpperCase() || null, poblacion: val('c-pob').toUpperCase() || null, nino: $('#c-nino').checked,
    socio_num: Number(val('c-soc')) || null, notas: val('c-notas') || null, titular_num: Number(val('c-tit')) || null };
  if (nuevo) fila.alta_temporada = activa()?.nombre || null;
  if (fila.titular_num === num) return aviso('No puede ir con él mismo.', true);
  b.disabled = true;
  const r = nuevo ? await sb.from('censo').insert(fila) : await sb.from('censo').update(fila).eq('num', num);
  b.disabled = false;
  if (r.error) return fallo(r.error);
  const i = S.censo.findIndex((c) => c.num === num);
  if (i >= 0) S.censo[i] = { ...S.censo[i], ...fila }; else { S.censo.push(fila); S.censo.sort((a, c) => a.num - c.num); }
  cerrarModal(); pintar(); aviso(nuevo ? `${nombre} añadido con el nº ${num}.` : 'Datos guardados.');
};
ACC.bajaCenso = async (b) => {
  const num = Number(b.dataset.num), v = b.dataset.v === '1';
  const c = S.censo.find((x) => x.num === num);
  if (v && !(await confirmar(`¿Dar de baja a ${c.nombre} de la lista? (Si paga por banco, dale de baja también en Domiciliados.)`))) return;
  const r = await sb.from('censo').update({ baja: v }).eq('num', num);
  if (r.error) return fallo(r.error);
  c.baja = v; cerrarModal(); pintar(); aviso(v ? 'Dado de baja.' : 'Vuelve a estar de alta.');
};
ACC.imprimirCenso = () => {
  const lista = ordenFamilias(filasCenso());
  imprimir(`<style>tr.nuevo td{background:#fff2cc;font-weight:700}tr.fam td:first-child{border-left:4px solid #f39200}</style><div class="doc"><h1>LISTA DE SOCIOS</h1><div class="sub">${esc(S.config.nombre_pena || 'Peña Valencianista de Muro')} · ${new Date().toLocaleDateString('es-ES')} · ${lista.length} socios</div>
    <table><thead><tr><th>Nº</th><th>Antig.</th><th>Nombre y apellidos</th><th>DNI</th><th>Dirección</th><th>Teléfono</th><th>Población</th><th>Pago</th></tr></thead><tbody>
    ${lista.map((c) => `<tr class="${esNuevo(c) ? 'nuevo' : ''}"><td style="${familiaDe(c).length > 1 ? `border-left:5px solid ${colorFamilia(familiaDe(c)[0].num)}` : ''}">${c.num}</td><td>${c.antiguedad ?? ''}</td><td>${esc(c.nombre)}${c.nino ? ' (niño)' : ''}${esNuevo(c) ? ' · NUEVO' : ''}${titularDe(c) ? ` · va con nº ${titularDe(c).num}` : ''}</td><td>${esc(c.dni || '')}</td><td>${esc(c.direccion || '')}</td><td>${esc(c.telefono || '')}</td><td>${esc(c.poblacion || '')}</td><td>${pagoCenso(c) === 'banco' ? '<span style="background:#ddebf7;color:#1f4e79;font-weight:700;padding:2px 6px;border-radius:4px">Banco</span>' : '<span style="background:#fce4d6;color:#9c4a00;font-weight:700;padding:2px 6px;border-radius:4px">Metálico</span>'}</td></tr>`).join('')}</tbody></table>
    <p style="font-size:11px">Fondo amarillo = socio nuevo esta temporada (${esc(activa()?.nombre || '')}). Raya de color = van juntos (titular y acompañantes); cada grupo tiene su color.</p></div>`);
};

// ======================================================================= HERRAMIENTAS SOLO DEL ADMINISTRADOR
Object.assign(S, { caja: [], notas: {}, accesos: [], movs: [], bloqueos: new Set(), enlaces: [], verComo: null, mesCaja: '', catCaja: '', mesCierre: '', ext: null, msg: { dest: 'deben', pob: '', grupo: '', texto: '', enviados: {} } });
const ADMIN_VISTAS = ['panel', 'caja', 'cierre', 'extracto', 'mensajes', 'registro', 'seguridad', 'vistamipena'];
async function cargarAdmin() {
  if (!S.admin && !S.verComo) return;
  const q = (t, sel = '*') => sb.from(t).select(sel).range(0, 9999);
  const r = await Promise.all([q('caja'), q('notas_socio'), sb.from('accesos').select('*').order('fecha', { ascending: false }).limit(400),
    sb.from('movimientos_cuota').select('*').order('fecha', { ascending: false }).limit(5000), q('mipena_bloqueo'), q('enlaces_socio', 'socio_num,censo_num,creado,ultimo_uso,vista'), q('mipena_bloqueo_censo')]);
  S.bloqueosCenso = new Set((r[6].data || []).map((b) => b.censo_num));
  S.caja = (r[0].data || []).sort((a, b) => (b.fecha + b.id).localeCompare(a.fecha + a.id));
  S.notas = Object.fromEntries((r[1].data || []).map((n) => [n.clave, n.texto]));
  S.accesos = r[2].data || []; S.movs = r[3].data || [];
  S.bloqueos = new Set((r[4].data || []).map((b) => b.socio_num));
  S.enlaces = (r[5].data || []).filter((e) => !e.vista);
}
const mesDe = (f) => String(f || '').slice(0, 7);
const nombreMes = (m) => { if (!m) return ''; const [a, mm] = m.split('-'); const s = new Date(+a, +mm - 1, 1).toLocaleDateString('es-ES', { month: 'long', year: 'numeric' }); return s[0].toUpperCase() + s.slice(1); };
const mesActual = () => new Date().toISOString().slice(0, 7);
const signo = (n) => `<span class="${n < 0 ? 'mal' : 'ok'}">${n < 0 ? '−' : '+'}${eur(Math.abs(n))}</span>`;
// ---------- comprobaciones de datos
function letraDni(d) {
  const s = String(d || '').toUpperCase().replace(/[^0-9A-Z]/g, '');
  let m = s.match(/^([XYZ]?)(\d{7,8})([A-Z])$/);
  if (!m) return /^\d{7,8}$/.test(s) ? 'sin letra' : (s ? 'formato raro' : null);
  const n = Number(({ X: '0', Y: '1', Z: '2' }[m[1]] || '') + m[2]);
  return 'TRWAGMYFPDXBNJZSQVHLCKE'[n % 23] === m[3] ? 'ok' : 'letra mal';
}
function problemasDatos() {
  const out = [];
  const vivos = S.censo.filter((c) => !c.baja);
  for (const c of vivos) {
    const l = letraDni(c.dni);
    if (!c.nino && l && l !== 'ok') out.push({ tipo: 'DNI', txt: `DNI ${c.dni}: ${l}`, c });
    if (!c.nino && !c.telefono && !c.titular_num) out.push({ tipo: 'Teléfono', txt: 'Sin teléfono', c });
    else if (c.telefono && !esMovil(c.telefono) && !c.nino) out.push({ tipo: 'Teléfono', txt: `${c.telefono} no es un móvil (no sirve para WhatsApp)`, c });
  }
  const porDni = {}, porNom = {};
  for (const c of vivos) { const d = String(c.dni || '').replace(/\W/g, ''); if (d.length > 6) (porDni[d] ||= []).push(c); (porNom[c.nombre] ||= []).push(c); }
  for (const g of [...Object.values(porDni), ...Object.values(porNom)]) if (g.length > 1) out.push({ tipo: 'Repetido', txt: `Aparece ${g.length} veces: nº ${g.map((x) => x.num).join(' y ')}`, c: g[0] });
  const enLista = new Set(S.censo.map((c) => c.socio_num).filter(Boolean));
  for (const s of S.socios.filter((x) => x.activo)) {
    if (!enLista.has(s.num)) out.push({ tipo: 'Fuera de la lista', txt: 'Domiciliado que no está en la lista de socios', s });
    if (!s.iban_ok) out.push({ tipo: 'IBAN', txt: 'IBAN incorrecto: no entrará en la remesa', s });
  }
  const vistos = new Set();
  return out.filter((p) => { const k = p.tipo + p.txt + (p.c?.num || '') + (p.s?.num || ''); if (vistos.has(k)) return false; vistos.add(k); return true; });
}
// ---------- 1. PANEL
VISTAS.panel = () => {
  const t = activa();
  const cs = cuotasDe(t.nombre).filter((c) => c.personas > 0);
  const pend = cs.filter((c) => c.estado === 'Pendiente'), devs = S.cuotas.filter((c) => c.estado === 'Devuelto' && c.personas > 0);
  const probs = problemasDatos();
  const saldo = S.caja.reduce((a, m) => a + Number(m.importe), 0);
  const ultCopia = (() => { try { return localStorage.getItem('ultima_copia') || ''; } catch { return ''; } })();
  const diasCopia = ultCopia ? Math.floor((Date.now() - new Date(ultCopia)) / 86400000) : null;
  const tarjeta = (ico, n, txt, acc, extra = '') => `<button class="p-tarj ${n ? 'hay' : ''}" ${acc}>${extra}<div class="p-ico">${ico}</div><div class="p-n">${n}</div><div class="p-t">${txt}</div></button>`;
  const porTipo = {};
  for (const p of probs) (porTipo[p.tipo] ||= []).push(p);
  return `<div class="barra">${volver}<h1>Panel del administrador</h1><span class="etq e-Cobrado">🔒 Solo tú</span></div>
  <p class="nota">Lo que tienes pendiente, de un vistazo. Pulsa en cada tarjeta para ir.</p>
  <div class="p-grid">
    ${tarjeta('📝', S.altas.length, 'Altas por revisar', 'data-acc="verAltas"')}
    ${tarjeta('⚙️', S.gestiones.length, 'Cambios de cuenta, personas o bajas', 'data-acc="verGestiones"')}
    ${tarjeta('🔑', S.solicitudes.length, 'Peticiones de acceso', 'data-acc="irA" data-v="usuarios"')}
    ${tarjeta('↺', devs.length, 'Recibos devueltos', 'data-acc="irA" data-v="devueltos"')}
    ${tarjeta('⏳', pend.length, `Cuotas sin cobrar (${esc(t.nombre)})`, 'data-acc="irA" data-v="temporada"')}
    ${tarjeta('🧹', probs.length, 'Datos a revisar', 'data-acc="irA" data-v="panel" data-ancla="p-revision"')}
  </div>
  <div class="p-fila">
    <div class="tarjeta p-mini"><div class="et">💰 Saldo de caja</div><div class="grande">${eur(saldo)}</div><a href="#caja" class="nota">Ir a la caja →</a></div>
    <div class="tarjeta p-mini"><div class="et">💾 Última copia de seguridad</div><div class="grande" style="font-size:1.2rem">${ultCopia ? (diasCopia === 0 ? 'Hoy' : `Hace ${diasCopia} día(s)`) : 'Nunca'}</div>
      ${diasCopia === null || diasCopia > 30 ? '<a href="#seguridad" class="mal">Haz una copia ahora →</a>' : '<a href="#seguridad" class="nota">Seguridad →</a>'}</div>
    <div class="tarjeta p-mini"><div class="et">👥 Últimas entradas</div>${S.accesos.slice(0, 4).map((a) => `<div class="peq">${fechaHora(a.fecha)} · <b>${esc(a.usuario || '')}</b> ${a.rol === 'socio' ? '(Mi peña)' : ''}</div>`).join('') || '<div class="nota">Todavía nada</div>'}<a href="#registro" class="nota">Ver registro →</a></div>
  </div>
  <h2 id="p-revision">🧹 Revisión de datos</h2>
  ${probs.length ? `<div class="chips">${Object.entries(porTipo).map(([k, v]) => `<span class="chip">${esc(k)}: <b>${v.length}</b></span>`).join('')}</div>
  <div class="tabla-env"><table><thead><tr><th>Tipo</th><th>Socio</th><th>Qué pasa</th></tr></thead><tbody>
  ${probs.map((p) => `<tr class="clic" ${p.c ? `data-acc="verCenso" data-num="${p.c.num}"` : `data-acc="editarSocio" data-num="${p.s.num}"`}><td><span class="etq e-Pendiente">${esc(p.tipo)}</span></td>
    <td><b>${esc(p.c ? p.c.nombre : p.s.nombre)}</b> <span class="nota">${p.c ? 'nº ' + p.c.num : 'domiciliado nº ' + p.s.num}</span></td><td>${esc(p.txt)}</td></tr>`).join('')}
  </tbody></table></div>` : '<p class="ok">✓ Todo en orden.</p>'}`;
};
ACC.irA = (b) => { const a = b.dataset.ancla; if (location.hash.slice(1) !== b.dataset.v) location.hash = b.dataset.v; if (a) setTimeout(() => document.getElementById(a)?.scrollIntoView({ behavior: 'smooth' }), 80); };
// ---------- 2. REGISTRO
S.filtroReg = 'todos';
VISTAS.registro = () => {
  const lst = S.accesos.filter((a) => S.filtroReg === 'todos' || (S.filtroReg === 'socios' ? a.rol === 'socio' : a.rol !== 'socio'));
  const ult = {};
  for (const e of S.enlaces) { const f = e.ultimo_uso || e.creado; if (!ult[e.socio_num] || f > ult[e.socio_num]) ult[e.socio_num] = f; }
  const activos = S.socios.filter((s) => s.activo);
  const entran = activos.filter((s) => ult[s.num]).length;
  return `<div class="barra">${volver}<h1>Registro de accesos</h1></div>
  <div class="kpis"><div class="kpi"><div class="et">Entradas registradas</div><div class="val">${S.accesos.length}</div></div>
    <div class="kpi"><div class="et">Socios que usan Mi peña</div><div class="val">${entran} / ${activos.length}</div></div>
    <div class="kpi"><div class="et">Mi peña desactivada</div><div class="val">${S.bloqueos.size}</div></div></div>
  <div class="chips">${[['todos', 'Todo'], ['equipo', 'Tesorería'], ['socios', 'Mi peña']].map(([k, t]) => `<button class="chip ${S.filtroReg === k ? 'activo' : ''}" data-acc="filtroReg" data-f="${k}">${t}</button>`).join('')}
    <a class="chip" href="#historial">Ver cambios hechos (Historial) →</a></div>
  <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Quién</th><th>Tipo</th><th>Qué</th></tr></thead><tbody>
  ${lst.map((a) => `<tr><td>${fechaHora(a.fecha)}</td><td><b>${esc(a.usuario || '')}</b></td><td>${a.rol === 'socio' ? 'Socio' : a.rol === 'admin' ? 'Administrador' : a.rol === 'autobus' ? 'Autobús' : 'Consulta'}</td><td>${esc(a.que)}${a.detalle ? ` <span class="nota">${esc(a.detalle)}</span>` : ''}</td></tr>`).join('') || '<tr><td colspan="4">Aún no hay entradas. Se apuntan desde hoy.</td></tr>'}
  </tbody></table></div>
  <h2>Mi peña: último uso de cada socio</h2>
  <div class="tabla-env"><table><thead><tr><th>Socio</th><th>Última vez</th><th>Acceso</th><th></th></tr></thead><tbody>
  ${activos.map((s) => `<tr><td>${esc(s.nombre)}</td><td>${ult[s.num] ? fechaHora(ult[s.num]) : '<span class="nota">nunca</span>'}</td>
    <td>${S.bloqueos.has(s.num) ? '<span class="etq e-Devuelto">Desactivado</span>' : '<span class="etq e-Cobrado">Activo</span>'}</td>
    <td><button class="btn gris chico" data-acc="bloqueoMiPena" data-num="${s.num}">${S.bloqueos.has(s.num) ? 'Activar' : 'Desactivar'}</button>
    <button class="btn gris chico" data-acc="verMiPena" data-num="${s.num}">👁 Ver</button></td></tr>`).join('')}
  </tbody></table></div>`;
};
ACC.filtroReg = (b) => { S.filtroReg = b.dataset.f; pintar(); };
async function apuntarAcceso() {
  try { if (sessionStorage.getItem('acceso_apuntado') === S.yo.user_id) return; sessionStorage.setItem('acceso_apuntado', S.yo.user_id); } catch { /* nada */ }
  sb.from('accesos').insert({ usuario: S.yo.nombre || verUsuario(S.yo.email), rol: S.yo.rol, que: 'Entra en la tesorería', detalle: /Mobi|Android|iPhone/i.test(navigator.userAgent) ? 'móvil' : 'ordenador' }).then(() => {});
}
// ---------- 3. VER COMO OTRO USUARIO
ACC.verComo = (b) => {
  S.verComo = b.dataset.rol;
  S.admin = false; S.bus = S.verComo === 'autobus';
  document.body.classList.toggle('rol-bus', S.bus);
  pintarBandaVerComo(); location.hash = 'inicio'; pintar();
};
ACC.dejarVerComo = () => {
  S.verComo = null; S.admin = true; S.bus = false;
  document.body.classList.remove('rol-bus'); pintarBandaVerComo(); location.hash = 'usuarios'; pintar();
};
function pintarBandaVerComo() {
  $('#banda-vercomo')?.remove();
  if (!S.verComo) return;
  document.body.insertAdjacentHTML('afterbegin', `<div id="banda-vercomo">👁 Estás viendo la web como <b>${S.verComo === 'autobus' ? 'Autobús y pases' : 'Consulta'}</b>. <button class="btn chico" data-acc="dejarVerComo">Volver a administrador</button></div>`);
}
ACC.verMiPena = async (b) => {
  const num = Number(b.dataset.num), token = tokenNuevo();
  const w = window.open('about:blank', '_blank');
  const r = await sb.from('enlaces_socio').insert({ token, socio_num: num, vista: true, caduca: new Date(Date.now() + 3600000).toISOString() });
  if (r.error) { w?.close(); return fallo(r.error); }
  const url = urlMiPena() + '#ver:' + token;
  if (w) w.location.href = url; else window.open(url, '_blank');
};
// ---------- 4. BLOQUEOS
ACC.bloqueoMiPena = async (b) => {
  const num = Number(b.dataset.num), s = socio(num), bloq = S.bloqueos.has(num);
  if (!bloq && !(await confirmar(`¿Desactivar «Mi peña» para ${s.nombre}? Se le cierra al momento en todos sus móviles y no podrá volver a entrar hasta que lo actives.`, { si: 'Desactivar', peligro: true }))) return;
  if (bloq) { const r = await sb.from('mipena_bloqueo').delete().eq('socio_num', num); if (fallo(r.error)) return; S.bloqueos.delete(num); }
  else {
    const r = await sb.from('mipena_bloqueo').insert({ socio_num: num }); if (fallo(r.error)) return;
    await sb.from('enlaces_socio').delete().eq('socio_num', num).eq('vista', false);
    S.bloqueos.add(num); S.enlaces = S.enlaces.filter((e) => e.socio_num !== num);
  }
  await registrar(bloq ? 'Mi peña activada' : 'Mi peña desactivada', s.nombre);
  cerrarModal(); pintar(); aviso(bloq ? `«Mi peña» activada para ${s.nombre}.` : `«Mi peña» desactivada para ${s.nombre}.`);
};
ACC.bloquearUsuario = async (b) => {
  const p = S.perfiles.find((x) => x.user_id === b.dataset.id), bl = !p.bloqueado;
  if (bl && !(await confirmar(`¿Bloquear a ${p.nombre || verUsuario(p.email)}? Deja de ver los datos al momento y no podrá volver a entrar hasta que lo desbloquees.`, { si: 'Bloquear', peligro: true }))) return;
  const r = await sb.functions.invoke('usuarios', { body: { accion: bl ? 'bloquear' : 'desbloquear', user_id: p.user_id } });
  const err = await errorDe(r);
  if (err) return aviso(err, true);
  p.bloqueado = bl; pintar(); aviso(bl ? 'Usuario bloqueado.' : 'Usuario desbloqueado.');
};
// ---------- 5. NOTAS PRIVADAS
const claveNotaCenso = (c) => (c.socio_num ? 's:' + c.socio_num : 'c:' + c.num);
const bloqueNota = (clave) => !S.admin ? '' : `<div class="nota-priv"><label>🔒 Nota privada <span class="nota">(solo la ves tú)</span></label>
  <textarea id="nota-priv" rows="2" placeholder="Ej.: paga siempre tarde, llamar antes del día 10…">${esc(S.notas[clave] || '')}</textarea>
  <button class="btn gris chico" data-acc="guardarNota" data-k="${esc(clave)}">Guardar nota</button></div>`;
ACC.guardarNota = async (b) => {
  const k = b.dataset.k, t = val('nota-priv');
  const r = t ? await sb.from('notas_socio').upsert({ clave: k, texto: t, actualizado: new Date().toISOString() }) : await sb.from('notas_socio').delete().eq('clave', k);
  if (fallo(r.error)) return;
  if (t) S.notas[k] = t; else delete S.notas[k];
  aviso(t ? 'Nota guardada.' : 'Nota borrada.');
};
// ---------- 6. CAJA
const CATS_CAJA = ['Saldo inicial', 'Cuotas en metálico', 'Autobús', 'Lotería', 'Comidas y cenas', 'Bar', 'Entradas', 'Material', 'Patrocinio', 'Comisiones del banco', 'Otros'];
VISTAS.caja = () => {
  const meses = [...new Set(S.caja.map((m) => mesDe(m.fecha)))].sort().reverse();
  const lst = S.caja.filter((m) => (!S.mesCaja || mesDe(m.fecha) === S.mesCaja) && (!S.catCaja || m.categoria === S.catCaja));
  const saldo = S.caja.reduce((a, m) => a + Number(m.importe), 0);
  const ing = lst.filter((m) => m.importe > 0).reduce((a, m) => a + Number(m.importe), 0), gas = lst.filter((m) => m.importe < 0).reduce((a, m) => a + Number(m.importe), 0);
  const porCat = {};
  for (const m of lst) porCat[m.categoria || 'Otros'] = (porCat[m.categoria || 'Otros'] || 0) + Number(m.importe);
  return `<div class="barra">${volver}<h1>Caja de la peña</h1><span class="etq e-Cobrado">🔒 Solo tú</span>
    <button class="btn" data-acc="movCaja" data-t="in">+ Ingreso</button><button class="btn negro" data-acc="movCaja" data-t="out">− Gasto</button>
    <button class="btn gris" data-acc="excelCaja">⬇ Excel</button></div>
  <div class="kpis"><div class="kpi"><div class="et">💰 Saldo actual</div><div class="val">${eur(saldo)}</div><div class="sub">todo lo apuntado</div></div>
    <div class="kpi"><div class="et">Ingresos ${S.mesCaja ? 'del mes' : ''}</div><div class="val ok">${eur(ing)}</div></div>
    <div class="kpi"><div class="et">Gastos ${S.mesCaja ? 'del mes' : ''}</div><div class="val mal">${eur(-gas)}</div></div>
    <div class="kpi"><div class="et">Resultado</div><div class="val">${eur(ing + gas)}</div></div></div>
  ${!S.caja.length ? '<div class="alerta">👋 Empieza apuntando el <b>saldo inicial</b> (lo que hay ahora en caja) con «+ Ingreso» y la categoría «Saldo inicial». Después ve apuntando cada ingreso y gasto.</div>' : ''}
  <div class="filtros-l">${navMes(S.mesCaja, 'mesCajaB', true)}
    ${S.caja.length ? `<div class="chips desliza"><button class="chip ${!S.catCaja ? 'activo' : ''}" data-acc="catCajaB" data-c="">Todo</button>${[...new Set(S.caja.map((m) => m.categoria || 'Otros'))].map((k) => `<button class="chip ${S.catCaja === k ? 'activo' : ''}" data-acc="catCajaB" data-c="${esc(k)}">${esc(k)}${porCat[k] != null ? ` <b>${signo(porCat[k])}</b>` : ''}</button>`).join('')}</div>` : ''}</div>
  <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Concepto</th><th>Categoría</th><th class="num">Importe</th></tr></thead><tbody>
  ${lst.map((m) => `<tr class="clic" data-acc="movCaja" data-id="${m.id}"><td>${fecha(m.fecha)}</td><td><b>${esc(m.concepto)}</b>${m.nota ? `<div class="nota peq">${esc(m.nota)}</div>` : ''}</td><td>${esc(m.categoria || '')}</td><td class="num">${signo(Number(m.importe))}</td></tr>`).join('') || '<tr><td colspan="4">No hay movimientos.</td></tr>'}
  </tbody></table></div>`;
};
CAMBIO.mesCaja = (el) => { S.mesCaja = el.value; pintar(); };
CAMBIO.catCaja = (el) => { S.catCaja = el.value; pintar(); };
ACC.catCajaB = (b) => { S.catCaja = b.dataset.c; pintar(); };
const mesMas = (m, n) => { const [a, b] = m.split('-').map(Number); const d = new Date(a, b - 1 + n, 1); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0'); };
function navMes(m, acc, conTodo = false) {
  const actual = m || mesActual();
  return `<div class="navmes">${conTodo ? `<button class="nm-todo ${!m ? 'activo' : ''}" data-acc="${acc}" data-m="">Todo</button>` : ''}
    <button data-acc="${acc}" data-m="${mesMas(actual, -1)}" aria-label="Mes anterior">‹</button><b class="${m || !conTodo ? '' : 'apagado'}">${nombreMes(actual)}</b>
    <button data-acc="${acc}" data-m="${mesMas(actual, 1)}" ${actual >= mesActual() ? 'disabled' : ''} aria-label="Mes siguiente">›</button></div>`;
}
ACC.mesCajaB = (b) => { S.mesCaja = b.dataset.m; pintar(); };
ACC.mesCierreB = (b) => { S.mesCierre = b.dataset.m; pintar(); };
ACC.movCaja = (b) => {
  const m = b.dataset.id ? S.caja.find((x) => String(x.id) === b.dataset.id) : null;
  const gasto = m ? m.importe < 0 : b.dataset.t === 'out';
  abrirModal(`<h2>${m ? 'Movimiento de caja' : gasto ? '− Nuevo gasto' : '+ Nuevo ingreso'}</h2><div class="form">
    <div class="campo"><label>Tipo</label><select id="cj-tipo"><option value="in" ${!gasto ? 'selected' : ''}>Ingreso (entra dinero)</option><option value="out" ${gasto ? 'selected' : ''}>Gasto (sale dinero)</option></select></div>
    <div class="campo"><label>Fecha</label><input id="cj-fecha" type="date" value="${esc(m?.fecha || hoyIso())}"></div>
    <div class="campo ancho"><label>Concepto</label><input id="cj-con" value="${esc(m?.concepto || '')}" placeholder="Ej.: Autobús Valencia–Sevilla"></div>
    <div class="campo"><label>Importe (€)</label><input id="cj-imp" type="number" step="0.01" min="0" inputmode="decimal" value="${m ? Math.abs(m.importe) : ''}"></div>
    <div class="campo"><label>Categoría</label><select id="cj-cat">${CATS_CAJA.map((c) => `<option ${(m?.categoria || (gasto ? 'Otros' : 'Cuotas en metálico')) === c ? 'selected' : ''}>${c}</option>`).join('')}</select></div>
    <div class="campo ancho"><label>Nota (opcional)</label><input id="cj-nota" value="${esc(m?.nota || '')}"></div></div>
    <div class="acciones">${m ? `<button class="btn gris" style="color:#b3261e" data-acc="borrarCaja" data-id="${m.id}">🗑 Borrar</button><span style="flex:1"></span>` : ''}
    <button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarCaja" data-id="${m?.id || ''}">Guardar</button></div>`);
  $('#cj-con').focus();
};
ACC.guardarCaja = async (b) => {
  const imp = Number(val('cj-imp').replace(',', '.'));
  if (!val('cj-con')) return aviso('Pon un concepto.', true);
  if (!(imp > 0)) return aviso('Pon el importe.', true);
  const fila = { fecha: val('cj-fecha') || hoyIso(), concepto: val('cj-con'), categoria: val('cj-cat'), importe: $('#cj-tipo').value === 'out' ? -imp : imp, nota: val('cj-nota') || null, usuario: S.yo.nombre || S.yo.email };
  b.disabled = true;
  const r = b.dataset.id ? await sb.from('caja').update(fila).eq('id', Number(b.dataset.id)).select().single() : await sb.from('caja').insert(fila).select().single();
  b.disabled = false;
  if (fallo(r.error)) return;
  S.caja = [r.data, ...S.caja.filter((x) => x.id !== r.data.id)].sort((a, c) => (c.fecha + c.id).localeCompare(a.fecha + a.id));
  cerrarModal(); pintar(); aviso('Movimiento guardado.');
};
ACC.borrarCaja = async (b) => {
  if (!(await confirmar('¿Borrar este movimiento de caja?', { si: 'Borrar', peligro: true }))) return;
  const r = await sb.from('caja').delete().eq('id', Number(b.dataset.id));
  if (fallo(r.error)) return;
  S.caja = S.caja.filter((x) => String(x.id) !== b.dataset.id); cerrarModal(); pintar(); aviso('Borrado.');
};
ACC.excelCaja = async () => {
  const X = await xlsx(); const wb = X.utils.book_new();
  X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet([['Fecha', 'Concepto', 'Categoría', 'Importe', 'Nota', 'Apuntado por'], ...S.caja.slice().reverse().map((m) => [m.fecha, m.concepto, m.categoria || '', Number(m.importe), m.nota || '', m.usuario || ''])]), 'Caja');
  X.writeFile(wb, `Caja_peña_${hoyIso()}.xlsx`);
};
// ---------- 7. CIERRE DE MES
VISTAS.cierre = () => {
  const m = S.mesCierre || mesActual();
  const meses = [...new Set([mesActual(), ...S.caja.map((x) => mesDe(x.fecha)), ...S.remesas.map((x) => mesDe(x.fecha)), ...S.movs.map((x) => mesDe(x.fecha))])].sort().reverse();
  const d = datosCierre(m);
  return `<div class="barra">${volver}<h1>Cierre de mes</h1><span class="etq e-Cobrado">🔒 Solo tú</span>
    ${navMes(m, 'mesCierreB')}
    <button class="btn" data-acc="imprimirCierre">🖨 Imprimir / PDF</button></div>
  ${htmlCierre(d)}
  <p class="nota">Los cobros y devoluciones de cuotas se apuntan solos desde el 9 de diciembre de 2026; lo anterior no sale aquí.</p>`;
};
CAMBIO.mesCierre = (el) => { S.mesCierre = el.value; pintar(); };
function datosCierre(m) {
  const movs = S.movs.filter((x) => mesDe(new Date(x.fecha).toISOString()) === m);
  const suma = (f) => movs.filter(f).reduce((a, x) => a + Number(x.importe || 0), 0);
  const cuenta = (f) => movs.filter(f).length;
  const rem = S.remesas.filter((x) => mesDe(new Date(x.fecha).toISOString()) === m);
  const cj = S.caja.filter((x) => mesDe(x.fecha) === m);
  const porCat = {};
  for (const x of cj) porCat[x.categoria || 'Otros'] = (porCat[x.categoria || 'Otros'] || 0) + Number(x.importe);
  const t = activa();
  const cs = cuotasDe(t.nombre).filter((c) => c.personas > 0);
  const falta = cs.filter((c) => ['Pendiente', 'Devuelto'].includes(c.estado));
  const faltaMano = S.censo.filter((c) => !c.baja && !c.nino && pagoCenso(c) === 'metalico' && !pagoMetDe(c.num, t.nombre));
  return { nFaltaMano: faltaMano.length, faltaMano: faltaMano.length * Number(t.precio || 0), m, rem, remTotal: rem.reduce((a, x) => a + Number(x.total || 0), 0), remRec: rem.reduce((a, x) => a + (x.recibos || 0), 0),
    banco: suma((x) => x.despues === 'Cobrado'), nBanco: cuenta((x) => x.despues === 'Cobrado'),
    mano: suma((x) => x.despues === 'Pagado en mano') + S.pagosMet.filter((p) => mesDe(p.fecha) === m).reduce((a, p) => a + Number(p.importe), 0),
    nMano: cuenta((x) => x.despues === 'Pagado en mano') + S.pagosMet.filter((p) => mesDe(p.fecha) === m).length,
    dev: suma((x) => x.despues === 'Devuelto'), nDev: cuenta((x) => x.despues === 'Devuelto'),
    ing: cj.filter((x) => x.importe > 0).reduce((a, x) => a + Number(x.importe), 0), gas: cj.filter((x) => x.importe < 0).reduce((a, x) => a + Number(x.importe), 0),
    porCat, saldoFin: S.caja.filter((x) => mesDe(x.fecha) <= m).reduce((a, x) => a + Number(x.importe), 0),
    falta: falta.reduce((a, c) => a + importe(c), 0), nFalta: falta.length, temp: t.nombre };
}
function htmlCierre(d) {
  const fila = (a, b, c = '') => `<tr><td>${a}</td><td class="num">${c}</td><td class="num"><b>${b}</b></td></tr>`;
  return `<div class="tabla-env"><table class="cierre"><thead><tr><th>${esc(nombreMes(d.m))}</th><th class="num">Nº</th><th class="num">Importe</th></tr></thead><tbody>
    <tr class="sep"><td colspan="3">🏦 Banco</td></tr>
    ${fila('Remesas enviadas', eur(d.remTotal), d.remRec ? d.remRec + ' recibos' : '—')}
    ${fila('Cuotas marcadas como cobradas', eur(d.banco), d.nBanco)}
    ${fila('Recibos devueltos', `<span class="mal">${eur(d.dev)}</span>`, d.nDev)}
    <tr class="sep"><td colspan="3">💶 En mano</td></tr>
    ${fila('Cuotas pagadas en mano', eur(d.mano), d.nMano)}
    <tr class="sep"><td colspan="3">💰 Caja</td></tr>
    ${Object.entries(d.porCat).map(([k, v]) => fila(esc(k), signo(v))).join('') || '<tr><td colspan="3" class="nota">Sin movimientos de caja este mes</td></tr>'}
    ${fila('Total ingresos', `<span class="ok">${eur(d.ing)}</span>`)}${fila('Total gastos', `<span class="mal">${eur(-d.gas)}</span>`)}
    ${fila('Saldo de caja a final de mes', eur(d.saldoFin))}
    <tr class="sep"><td colspan="3">⏳ Lo que falta por cobrar (${esc(d.temp)}, a día de hoy)</td></tr>
    ${fila('Por banco: pendientes o devueltas', `<span class="mal">${eur(d.falta)}</span>`, d.nFalta)}
    ${fila('En mano: sin pagar (aprox.)', `<span class="mal">${eur(d.faltaMano)}</span>`, d.nFaltaMano)}
  </tbody></table></div>`;
}
ACC.imprimirCierre = () => {
  const d = datosCierre(S.mesCierre || mesActual());
  imprimir(`<div class="doc"><h1>CIERRE DE MES · ${esc(nombreMes(d.m).toUpperCase())}</h1><div class="sub">${esc(S.config.nombre_pena || 'Peña Valencianista de Muro')} · generado el ${new Date().toLocaleDateString('es-ES')}</div>
    ${htmlCierre(d).replace(/<span class="(ok|mal)">/g, '<span>')}
    <p class="firma">El tesorero${S.config.tesorero ? ': ' + esc(S.config.tesorero) : ''}</p></div>`);
};
// ---------- 8. EXTRACTO DEL BANCO
const normTxt = (t) => String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase();
VISTAS.extracto = () => {
  const e = S.ext;
  const t = activa();
  return `<div class="barra">${volver}<h1>Comprobar el extracto del banco</h1><span class="etq e-Cobrado">🔒 Solo tú</span></div>
  <div class="tarjeta"><p>Descarga el extracto de la cuenta en <b>BS Online</b> (Cuentas → Movimientos → <b>Exportar a Excel</b>) y súbelo aquí.
    La web busca en él las <b>devoluciones de recibos</b> y los <b>cobros</b> de cada socio y te propone qué marcar. No se cambia nada hasta que pulses «Aplicar».</p>
    <input type="file" id="ext-file" accept=".xlsx,.xls,.csv,.txt" data-cambio="leerExtracto"> <span class="nota">El archivo no se sube a ningún sitio: se lee en tu ordenador.</span></div>
  ${e ? `<div class="kpis"><div class="kpi"><div class="et">Movimientos leídos</div><div class="val">${e.filas}</div></div>
    <div class="kpi"><div class="et">↺ Devoluciones encontradas</div><div class="val">${e.props.filter((p) => p.nuevo === 'Devuelto').length}</div></div>
    <div class="kpi"><div class="et">✓ Cobros encontrados</div><div class="val">${e.props.filter((p) => p.nuevo === 'Cobrado').length}</div></div>
    <div class="kpi"><div class="et">Remesas en el extracto</div><div class="val">${e.remesas.length}</div><div class="sub">${e.remesas.map((r) => eur(r.imp)).join(' · ')}</div></div></div>
  ${e.props.length ? `<h2>Propuesta de cambios (temporada ${esc(t.nombre)})</h2>
  <div class="tabla-env"><table><thead><tr><th><input type="checkbox" checked data-cambio="extTodos"></th><th>Fecha</th><th>Movimiento del banco</th><th class="num">Importe</th><th>Socio</th><th>Ahora</th><th>Pasará a</th></tr></thead><tbody>
  ${e.props.map((p, i) => `<tr><td><input type="checkbox" class="ext-chk" data-i="${i}" ${p.ok ? 'checked' : 'disabled'}></td><td>${esc(p.fecha)}</td><td class="peq">${esc(p.texto.slice(0, 90))}</td><td class="num">${signo(p.imp)}</td>
    <td><b>${esc(p.socio.nombre)}</b> <span class="nota">(${esc(p.por)})</span></td><td>${p.cuota ? etq(p.cuota.estado) : '<span class="nota">sin cuota</span>'}</td><td>${p.ok ? etq(p.nuevo) : '<span class="nota">ya está así</span>'}</td></tr>`).join('')}
  </tbody></table></div>
  <div class="acciones" style="justify-content:flex-start"><button class="btn" data-acc="aplicarExtracto">✓ Aplicar los marcados</button></div>` : '<p class="nota">No he encontrado ningún recibo de socio en el extracto.</p>'}
  ${e.remesas.length ? `<div class="alerta">🏦 El extracto tiene ${e.remesas.length} abono(s) de remesa. Si ya ha pasado el plazo de devoluciones, puedes marcar como <b>cobradas</b> todas las cuotas que siguen «Pendientes» con IBAN correcto.
    <button class="btn mini" data-acc="cobrarPendientesExt">Marcar pendientes como cobradas</button></div>` : ''}
  ${e.sinSocio.length ? `<h2>Devoluciones que no sé de quién son (${e.sinSocio.length})</h2><p class="nota">Elige el socio y se añadirán a la propuesta.</p>
  <div class="tabla-env"><table><thead><tr><th>Fecha</th><th>Movimiento</th><th class="num">Importe</th><th>¿De quién es?</th></tr></thead><tbody>
  ${e.sinSocio.map((p, i) => `<tr><td>${esc(p.fecha)}</td><td class="peq">${esc(p.texto.slice(0, 100))}</td><td class="num">${signo(p.imp)}</td>
    <td><select data-cambio="extAsignar" data-i="${i}"><option value="">—</option>${S.socios.filter((s) => s.activo).map((s) => `<option value="${s.num}">${esc(s.nombre)}</option>`).join('')}</select></td></tr>`).join('')}
  </tbody></table></div>` : ''}` : ''}`;
};
CAMBIO.leerExtracto = async (el) => {
  const f = el.files[0]; if (!f) return;
  try {
    const X = await xlsx();
    const wb = X.read(await f.arrayBuffer(), { type: 'array', cellDates: true });
    const filas = X.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
    S.ext = analizarExtracto(filas); pintar();
    aviso(`Extracto leído: ${S.ext.filas} movimientos.`);
  } catch (e) { aviso('No he podido leer el archivo: ' + e.message, true); }
};
function analizarExtracto(filas) {
  let cab = filas.findIndex((r) => r.some((c) => /concepto/i.test(String(c))) && r.some((c) => /importe/i.test(String(c))));
  let iCon = -1, iImp = -1, iFec = -1, extra = [];
  if (cab >= 0) {
    const h = filas[cab].map((c) => String(c).toLowerCase());
    iCon = h.findIndex((c) => c.includes('concepto')); iImp = h.findIndex((c) => c.includes('importe'));
    iFec = h.findIndex((c) => c.includes('fecha') || c.startsWith('f.') || c.includes('f. operativa'));
    extra = h.map((c, i) => (/refer|observ|descrip|benefic|ordenante|mas datos|más datos/.test(c) ? i : -1)).filter((i) => i >= 0);
  }
  const datos = filas.slice(cab + 1).filter((r) => r.some((c) => c !== ''));
  const t = activa(), cuotas = cuotasDe(t.nombre);
  const nombres = S.socios.map((s) => ({ s, w: normTxt(s.nombre).split(/\s+/).filter((x) => x.length > 2) }));
  const movs = [];
  for (const r of datos) {
    let imp = iImp >= 0 ? r[iImp] : r.find((c) => typeof c === 'number');
    if (typeof imp === 'string') imp = Number(imp.replace(/\./g, '').replace(',', '.'));
    if (!isFinite(imp) || imp === 0) continue;
    const texto = (iCon >= 0 ? [r[iCon], ...extra.map((i) => r[i])] : r.filter((c) => typeof c === 'string')).join(' ').replace(/\s+/g, ' ').trim();
    const fv = iFec >= 0 ? r[iFec] : r.find((c) => c instanceof Date);
    const fecha = fv instanceof Date ? fv.toLocaleDateString('es-ES') : String(fv || '');
    movs.push({ imp: Number(imp), texto, fecha });
  }
  const props = [], sinSocio = [], remesas = [];
  for (const m of movs) {
    const T = normTxt(m.texto);
    const esDev = /DEVOLUC|DEVOL\.|IMPAGAD|RECHAZ|RETROCES|REEMBOLSO/.test(T) || (m.imp < 0 && /RECIBO|ADEUDO|SEPA/.test(T));
    if (!esDev && m.imp > 0 && /REMESA|ADEUDOS|PRESENTAC|COBRO DE RECIBOS/.test(T)) { remesas.push(m); continue; }
    let so = null, por = '';
    const ref = T.match(/\bCL\s?(\d{3,4})\b/);
    if (ref) { so = S.socios.find((s) => normTxt(s.mandato_ref).replace(/\s/g, '') === 'CL' + ref[1]); por = 'referencia ' + 'CL' + ref[1]; }
    if (!so) {
      const cand = nombres.filter((n) => n.w.length >= 2 && n.w.slice(-2).every((x) => T.includes(x)));
      if (cand.length === 1) { so = cand[0].s; por = 'nombre'; }
      else if (cand.length > 1) { const c2 = cand.filter((n) => n.w.every((x) => T.includes(x))); if (c2.length === 1) { so = c2[0].s; por = 'nombre'; } }
    }
    if (!so) { if (esDev) sinSocio.push(m); continue; }
    const cuota = cuotas.find((c) => c.socio_num === so.num) || null;
    const nuevo = esDev ? 'Devuelto' : 'Cobrado';
    props.push({ ...m, socio: so, por, cuota, nuevo, ok: !!cuota && cuota.estado !== nuevo && !(nuevo === 'Cobrado' && cuota.estado === 'Pagado en mano') });
  }
  return { filas: movs.length, props, sinSocio, remesas };
}
CAMBIO.extTodos = (el) => document.querySelectorAll('.ext-chk:not(:disabled)').forEach((c) => { c.checked = el.checked; });
CAMBIO.extAsignar = (el) => {
  const i = Number(el.dataset.i), m = S.ext.sinSocio[i], so = socio(Number(el.value)); if (!so) return;
  const cuota = cuotasDe(activa().nombre).find((c) => c.socio_num === so.num) || null;
  S.ext.props.push({ ...m, socio: so, por: 'elegido por ti', cuota, nuevo: 'Devuelto', ok: !!cuota && cuota.estado !== 'Devuelto' });
  S.ext.sinSocio.splice(i, 1); pintar();
};
ACC.aplicarExtracto = async (b) => {
  const sel = [...document.querySelectorAll('.ext-chk:checked')].map((c) => S.ext.props[Number(c.dataset.i)]).filter((p) => p.ok && p.cuota);
  if (!sel.length) return aviso('No hay nada marcado.', true);
  if (!(await confirmar(`¿Aplicar ${sel.length} cambio(s)? ${sel.filter((p) => p.nuevo === 'Devuelto').length} devueltos y ${sel.filter((p) => p.nuevo === 'Cobrado').length} cobrados.`))) return;
  b.disabled = true;
  let n = 0;
  for (const p of sel) {
    const r = await sb.from('cuotas').update({ estado: p.nuevo }).eq('id', p.cuota.id);
    if (!r.error) { n++; await registrar('Extracto del banco: ' + p.nuevo.toLowerCase(), p.socio.nombre, p.cuota.estado, p.nuevo); }
  }
  await cargar(); await cargarAdmin();
  S.ext = null; pintar(); aviso(`${n} cuota(s) actualizadas desde el extracto.`);
};
ACC.cobrarPendientesExt = async () => {
  const t = activa();
  if (!(await confirmar(`¿Marcar como COBRADAS todas las cuotas de ${t.nombre} que siguen «Pendientes» y tienen el IBAN correcto? Las devueltas no se tocan.`))) return;
  const r = await sb.rpc('marcar_cobrada', { p_temp: t.nombre });
  if (fallo(r.error)) return;
  await registrar('Cuotas marcadas como cobradas (extracto)', null, null, String(r.data));
  await cargar(); await cargarAdmin(); pintar(); aviso(`${r.data} cuota(s) marcadas como cobradas.`);
};
// ---------- 9 y 10. MENSAJES A UN GRUPO Y AVISO EN MI PEÑA
function destinatarios() {
  const t = activa(), cs = cuotasDe(t.nombre);
  const telSocio = (num) => S.priv[num]?.telefono || S.censo.find((c) => c.socio_num === num)?.telefono || '';
  const deSocio = (s, extra = {}) => ({ nombre: s.nombre, tel: telLimpio(telSocio(s.num)), ...extra });
  const deCenso = (c) => ({ nombre: c.nombre, tel: telLimpio(c.telefono || (c.socio_num ? S.priv[c.socio_num]?.telefono : '')) });
  const vivos = S.censo.filter((c) => !c.baja && !c.nino);
  const d = S.msg.dest;
  let l = [];
  if (d === 'deben' || d === 'devueltos') l = cs.filter((c) => c.personas > 0 && (d === 'deben' ? ['Pendiente', 'Devuelto'] : ['Devuelto']).includes(c.estado)).map((c) => deSocio(socio(c.socio_num), { importe: eur(importe(c)) }));
  if (d === 'domiciliados') l = S.socios.filter((s) => s.activo).map((s) => deSocio(s));
  if (d === 'metalico') l = vivos.filter((c) => pagoCenso(c) === 'metalico').map(deCenso);
  if (d === 'metalsinpagar') l = vivos.filter((c) => pagoCenso(c) === 'metalico' && !pagoMetDe(c.num)).map((c) => ({ ...deCenso(c), importe: eur(activa()?.precio || 45) }));
  if (d === 'todos') l = vivos.map(deCenso);
  if (d === 'poblacion') l = vivos.filter((c) => c.poblacion === S.msg.pob).map(deCenso);
  if (d === 'grupo') {
    const g = S.grupos.find((x) => String(x.num) === String(S.msg.grupo));
    const w = (n) => normTxt(n).split(/\s+/).filter(Boolean);
    l = (g?.personas || []).map((n) => { const a = w(n); const c = vivos.find((x) => { const b = w(x.nombre); return b.join(' ') === a.join(' ') || (a.length >= 2 && b.length >= 2 && a.slice(-2).join(' ') === b.slice(-2).join(' ') && a[0][0] === b[0][0]); }); return c ? deCenso(c) : { nombre: n, tel: '' }; });
  }
  const vistos = new Set();
  return l.filter((x) => { const k = x.tel || x.nombre; if (vistos.has(k)) return false; vistos.add(k); return true; });
}
const PLANTILLAS = {
  deben: `Hola {nombre} 👋\n\nTe escribo de la *Peña Valencianista de Muro*. Nos consta pendiente la cuota de la temporada {temporada} ({importe}).\n\nCuando puedas, me dices cómo prefieres pagarla. ¡Gracias! 🦇🧡🖤`,
  bus: `Hola {nombre} 👋\n\n🚌 Este domingo sale el autobús de la peña. ¿Te apunto?\n\nContéstame por aquí. ¡Amunt! 🦇`,
  general: `Hola {nombre} 👋\n\n`,
};
VISTAS.mensajes = () => {
  const lst = destinatarios(), con = lst.filter((x) => esMovil(x.tel)), sin = lst.filter((x) => !esMovil(x.tel));
  const pobs = [...new Set(S.censo.map((c) => c.poblacion).filter(Boolean))].sort();
  if (!S.msg.texto) S.msg.texto = PLANTILLAS[['deben', 'devueltos', 'metalsinpagar'].includes(S.msg.dest) ? 'deben' : 'general'];
  const env = S.msg.enviados;
  const av = (() => { try { return JSON.parse(S.ajustes.aviso_mipena || 'null'); } catch { return null; } })();
  const dests = [['deben', 'Deben (banco)'], ['metalsinpagar', 'Deben (en mano)'], ['devueltos', 'Recibo devuelto'], ['metalico', 'Pagan en metálico'], ['domiciliados', 'Pagan por banco'], ['todos', 'Todos los socios'], ['poblacion', 'De un pueblo'], ['grupo', 'Un grupo de pases']];
  return `<div class="barra">${volver}<h1>Mensajes</h1><span class="etq e-Cobrado">🔒 Solo tú</span></div>
  <div class="tarjeta"><h2 style="margin-top:0">📌 Aviso fijado en «Mi peña»</h2>
    <p class="nota">Les sale a todos los socios arriba del todo al entrar en «Mi peña».</p>
    ${av?.texto ? `<div class="aviso-prev ${av.tipo === 'urgente' ? 'urgente' : ''}"><b>${av.tipo === 'urgente' ? '⚠️ Aviso importante' : '📌 Aviso de la peña'}</b><br>${esc(av.texto).replace(/\n/g, '<br>')}<div class="nota">Puesto el ${fecha(av.fecha)}${av.hasta ? ` · se quita solo el ${fecha(av.hasta)}` : ''}</div></div>` : '<p class="nota"><i>Ahora no hay ningún aviso puesto.</i></p>'}
    <div class="form"><div class="campo ancho"><label>Texto del aviso</label><textarea id="av-txt" rows="3" maxlength="1000" placeholder="Ej.: El sábado 20 cena de Navidad de la peña en el bar. Apuntaos antes del jueves.">${esc(av?.texto || '')}</textarea></div>
      <div class="campo"><label>Tipo</label><select id="av-tipo"><option value="info">📌 Normal</option><option value="urgente" ${av?.tipo === 'urgente' ? 'selected' : ''}>⚠️ Importante (en rojo)</option></select></div>
      <div class="campo"><label>Quitarlo solo el día (opcional)</label><input type="date" id="av-hasta" value="${esc(av?.hasta?.slice(0, 10) || '')}"></div></div>
    <div class="acciones" style="justify-content:flex-start"><button class="btn" data-acc="guardarAviso">Publicar aviso</button>${av?.texto ? '<button class="btn gris" data-acc="quitarAviso">Quitar aviso</button>' : ''}</div></div>
  <div class="tarjeta"><h2 style="margin-top:0">💬 WhatsApp a un grupo de socios</h2>
    <p class="nota">Eliges a quién, escribes el mensaje una vez y te sale un botón por persona: pulsas, se abre su chat con el mensaje ya escrito y le das a enviar. <b>{nombre}</b>, <b>{importe}</b> y <b>{temporada}</b> se cambian solos.</p>
    <div class="chips">${dests.map(([k, t]) => `<button class="chip ${S.msg.dest === k ? 'activo' : ''}" data-acc="msgDest" data-d="${k}">${t}</button>`).join('')}</div>
    ${S.msg.dest === 'poblacion' ? `<div class="chips desliza">${pobs.map((p) => `<button class="chip ${S.msg.pob === p ? 'activo' : ''}" data-acc="msgPobB" data-p="${esc(p)}">${esc(p[0] + p.slice(1).toLowerCase())}</button>`).join('')}</div>` : ''}
    ${S.msg.dest === 'grupo' ? `<div class="chips desliza">${S.grupos.map((g) => `<button class="chip ${String(S.msg.grupo) === String(g.num) ? 'activo' : ''}" data-acc="msgGrupoB" data-g="${g.num}">Grupo ${g.num}</button>`).join('')}</div>` : ''}
    <div class="form"><div class="campo ancho"><label>Mensaje <span class="nota">· plantillas: <a href="#" data-acc="msgPlantilla" data-p="deben">cuota</a> · <a href="#" data-acc="msgPlantilla" data-p="bus">autobús</a> · <a href="#" data-acc="msgPlantilla" data-p="general">en blanco</a></span></label>
      <textarea id="msg-txt" rows="7" data-tecleo="msgTxt">${esc(S.msg.texto)}</textarea></div></div>
    <p><b>${con.length}</b> con móvil · ${Object.keys(env).filter((k) => con.some((x) => x.tel === k)).length} enviados${sin.length ? ` · <span class="mal">${sin.length} sin móvil</span>` : ''}</p>
    <div class="msg-lista">${con.map((x) => `<div class="msg-p ${env[x.tel] ? 'hecho' : ''}"><div><b>${esc(x.nombre)}</b><div class="nota mono">${esc(x.tel)}${x.importe ? ' · ' + x.importe : ''}</div></div>
      <button class="btn ${env[x.tel] ? 'gris' : ''} chico" data-acc="msgEnviar" data-tel="${x.tel}">${env[x.tel] ? '✓ Enviado' : '💬 Enviar'}</button></div>`).join('') || '<p class="nota">Nadie en este grupo.</p>'}</div>
    ${sin.length ? `<details><summary class="nota">Sin móvil (${sin.length})</summary><p class="peq">${sin.map((x) => esc(x.nombre)).join(' · ')}</p></details>` : ''}
    ${Object.keys(env).length ? '<button class="btn gris chico" data-acc="msgReset">Empezar de nuevo</button>' : ''}</div>`;
};
ACC.msgDest = (b) => { S.msg.dest = b.dataset.d; S.msg.enviados = {}; if (Object.values(PLANTILLAS).includes(S.msg.texto)) S.msg.texto = PLANTILLAS[['deben', 'devueltos', 'metalsinpagar'].includes(b.dataset.d) ? 'deben' : 'general']; pintar(); };
CAMBIO.msgPob = (el) => { S.msg.pob = el.value; pintar(); };
ACC.msgPobB = (b) => { S.msg.pob = b.dataset.p; S.msg.enviados = {}; pintar(); };
ACC.msgGrupoB = (b) => { S.msg.grupo = b.dataset.g; S.msg.enviados = {}; pintar(); };
CAMBIO.msgGrupo = (el) => { S.msg.grupo = el.value; pintar(); };
TECLEO.msgTxt = (el) => { S.msg.texto = el.value; };
ACC.msgPlantilla = (b, e) => { e?.preventDefault?.(); S.msg.texto = PLANTILLAS[b.dataset.p]; pintar(); };
ACC.msgReset = () => { S.msg.enviados = {}; pintar(); };
ACC.msgEnviar = (b) => {
  const x = destinatarios().find((d) => d.tel === b.dataset.tel); if (!x) return;
  const txt = S.msg.texto.replaceAll('{nombre}', nombrePila(x.nombre)).replaceAll('{importe}', x.importe || '').replaceAll('{temporada}', activa().nombre);
  window.open(`https://api.whatsapp.com/send?phone=34${x.tel}&text=${encodeURIComponent(txt)}`, '_blank', 'noopener');
  S.msg.enviados[x.tel] = true;
  b.textContent = '✓ Enviado'; b.classList.add('gris'); b.closest('.msg-p')?.classList.add('hecho');
};
ACC.guardarAviso = async () => {
  const texto = val('av-txt');
  if (!texto) return aviso('Escribe el aviso.', true);
  const v = JSON.stringify({ texto, tipo: $('#av-tipo').value, fecha: new Date().toISOString(), hasta: val('av-hasta') ? val('av-hasta') + 'T23:59:59' : null });
  const r = await sb.from('ajustes_publicos').upsert({ clave: 'aviso_mipena', valor: v });
  if (fallo(r.error)) return;
  S.ajustes.aviso_mipena = v; await registrar('Aviso en Mi peña', null, null, texto.slice(0, 200));
  pintar(); aviso('Aviso publicado en «Mi peña».');
};
ACC.quitarAviso = async () => {
  const r = await sb.from('ajustes_publicos').upsert({ clave: 'aviso_mipena', valor: null });
  if (fallo(r.error)) return;
  S.ajustes.aviso_mipena = null; pintar(); aviso('Aviso quitado.');
};
// ---------- 11. COPIA DE SEGURIDAD CIFRADA Y RESTAURAR
const TABLAS_COPIA = ['temporadas', 'bancos', 'config', 'socios', 'socios_privado', 'cuotas', 'censo', 'abonos', 'abonos_privado', 'grupos', 'partidos_pena', 'asignaciones', 'caja', 'pagos_metalico', 'notas_socio', 'remesas', 'ajustes_publicos', 'historial'];
const CLAVE_TABLA = { socios_privado: 'num', abonos_privado: 'abono_id', bancos: 'codigo', temporadas: 'nombre', config: 'id', ajustes_publicos: 'clave', notas_socio: 'clave', censo: 'num', socios: 'num' };
const b64 = (u8) => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
async function claveDe(pass, salt) {
  const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(pass), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: 250000, hash: 'SHA-256' }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}
VISTAS.seguridad = () => {
  const min = minutosInactividad();
  const ult = (() => { try { return localStorage.getItem('ultima_copia') || ''; } catch { return ''; } })();
  return `<div class="barra">${volver}<h1>Seguridad y copias</h1><span class="etq e-Cobrado">🔒 Solo tú</span></div>
  <div class="tarjeta"><h2 style="margin-top:0">💾 Copia de seguridad con contraseña</h2>
    <p>Descarga <b>todo</b> (socios, IBAN, cuotas, lista, abonos, pases, caja, notas…) en un archivo cifrado. Sin la contraseña nadie puede abrirlo, ni aunque lo encuentre.</p>
    <p class="nota">Última copia desde este ordenador: <b>${ult ? fechaHora(ult) : 'nunca'}</b>. Guárdala en un pendrive o en tu nube. <b>Si olvidas la contraseña, la copia no se puede abrir.</b></p>
    <div class="form"><div class="campo"><label>Contraseña (mínimo 8)</label><input type="password" id="cp-p1" autocomplete="new-password"></div>
      <div class="campo"><label>Repítela</label><input type="password" id="cp-p2" autocomplete="new-password"></div></div>
    <div class="acciones" style="justify-content:flex-start"><button class="btn" data-acc="hacerCopia">⬇ Descargar copia cifrada</button><button class="btn gris" data-acc="copiaExcel">⬇ Copia en Excel (sin cifrar)</button></div></div>
  <div class="tarjeta"><h2 style="margin-top:0">♻️ Restaurar una copia</h2>
    <p>Si algo se rompe o se borra por error, recupera los datos de una copia. Lo que había en la copia vuelve a su sitio; lo que hayas creado después se mantiene.</p>
    <div class="form"><div class="campo ancho"><label>Archivo de copia (.pvm)</label><input type="file" id="rs-file" accept=".pvm,.json"></div>
      <div class="campo"><label>Contraseña de la copia</label><input type="password" id="rs-p" autocomplete="off"></div></div>
    <div class="acciones" style="justify-content:flex-start"><button class="btn negro" data-acc="leerCopia">Abrir la copia</button></div></div>
  <div class="tarjeta"><h2 style="margin-top:0">⏱ Cerrar la sesión sola</h2>
    <p>Si dejas la web abierta sin usarla, se cierra sola pasado este tiempo (te avisa 1 minuto antes). Vale para todos los usuarios de este ordenador.</p>
    <select class="celda" data-cambio="minInact">${[[10, '10 minutos'], [20, '20 minutos'], [30, '30 minutos'], [60, '1 hora'], [0, 'Nunca']].map(([v, t]) => `<option value="${v}" ${min === v ? 'selected' : ''}>${t}</option>`).join('')}</select></div>
  <div class="tarjeta"><h2 style="margin-top:0">🔑 Accesos</h2>
    <p>Para bloquear a un usuario o ver la web como él, ve a <a href="#usuarios">Usuarios</a>. Para desactivar «Mi peña» de un socio o ver quién entra, ve al <a href="#registro">Registro</a>.</p></div>`;
};
ACC.hacerCopia = async (b) => {
  const p1 = $('#cp-p1').value, p2 = $('#cp-p2').value;
  if (p1.length < 8) return aviso('La contraseña debe tener al menos 8 caracteres.', true);
  if (p1 !== p2) return aviso('Las contraseñas no coinciden.', true);
  b.disabled = true; aviso('Preparando la copia…');
  try {
    const datos = {};
    for (const t of TABLAS_COPIA) { const r = await sb.from(t).select('*').range(0, 49999); if (r.error) throw r.error; datos[t] = r.data; }
    const plano = new TextEncoder().encode(JSON.stringify({ app: 'tesoreria-pvm', creada: new Date().toISOString(), por: S.yo.nombre || S.yo.email, datos }));
    const salt = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12));
    const cif = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await claveDe(p1, salt), plano));
    const blob = new Blob([JSON.stringify({ formato: 'pvm-cifrado', v: 1, salt: b64(salt), iv: b64(iv), datos: b64(cif) })], { type: 'application/octet-stream' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `copia_peña_${sello()}.pvm`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    try { localStorage.setItem('ultima_copia', new Date().toISOString()); } catch { /* nada */ }
    $('#cp-p1').value = ''; $('#cp-p2').value = '';
    await registrar('Copia de seguridad cifrada');
    aviso('Copia descargada. Guárdala bien y no olvides la contraseña.'); pintar();
  } catch (e) { aviso('No se ha podido hacer la copia: ' + (e.message || e), true); }
  b.disabled = false;
};
ACC.leerCopia = async () => {
  const f = $('#rs-file').files[0]; if (!f) return aviso('Elige el archivo de la copia.', true);
  let c;
  try {
    const env = JSON.parse(await f.text());
    if (env.formato !== 'pvm-cifrado') throw new Error('formato');
    const plano = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(env.iv) }, await claveDe($('#rs-p').value, unb64(env.salt)), unb64(env.datos));
    c = JSON.parse(new TextDecoder().decode(plano));
  } catch { return aviso('No se puede abrir: la contraseña no es correcta o el archivo no es una copia de la peña.', true); }
  S._copia = c;
  abrirModal(`<h2>♻️ Restaurar copia</h2><p>Copia del <b>${fechaHora(c.creada)}</b>${c.por ? ' hecha por ' + esc(c.por) : ''}. Contiene:</p>
    <div class="tabla-env"><table><tbody>${TABLAS_COPIA.filter((t) => c.datos[t]).map((t) => `<tr><td>${esc(t)}</td><td class="num">${c.datos[t].length}</td></tr>`).join('')}</tbody></table></div>
    <p class="mal">Lo que hay ahora en la web y también está en la copia se sustituirá por la versión de la copia. Antes de seguir, te recomiendo hacer una copia de lo que hay ahora.</p>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn rojo" data-acc="restaurarCopia">Restaurar</button></div>`);
};
ACC.restaurarCopia = async (b) => {
  const c = S._copia; if (!c) return;
  if (!(await confirmar('¿Seguro? Se sustituirán los datos por los de la copia.', { si: 'Sí, restaurar', peligro: true }))) return;
  b.disabled = true; const fallos = [];
  for (const t of TABLAS_COPIA) {
    if (t === 'historial') continue;
    const filas = c.datos[t] || []; if (!filas.length) continue;
    for (let i = 0; i < filas.length; i += 500) {
      const r = await sb.from(t).upsert(filas.slice(i, i + 500), CLAVE_TABLA[t] ? { onConflict: CLAVE_TABLA[t] } : undefined);
      if (r.error) { fallos.push(`${t}: ${r.error.message}`); break; }
    }
  }
  await registrar('Copia restaurada', null, null, c.creada);
  S._copia = null; cerrarModal(); await cargar(); await cargarAdmin(); pintar();
  if (fallos.length) abrirModal(`<h2>Restaurada con avisos</h2><p>Algunas partes no se pudieron recuperar (normalmente porque son de temporadas ya cerradas, que no se pueden tocar):</p><ul>${fallos.map((x) => `<li class="peq">${esc(x)}</li>`).join('')}</ul><div class="acciones"><button class="btn" data-acc="cerrar">Vale</button></div>`);
  else aviso('Copia restaurada.');
};
// ---------- 12. CERRAR SESIÓN POR INACTIVIDAD
function minutosInactividad() { try { const v = localStorage.getItem('min_inactividad'); return v === null ? 20 : Number(v); } catch { return 20; } }
CAMBIO.minInact = (el) => { try { localStorage.setItem('min_inactividad', el.value); } catch { /* nada */ } ultimoUso = Date.now(); aviso(Number(el.value) ? `La sesión se cerrará tras ${el.value} minutos sin usarla.` : 'La sesión ya no se cerrará sola.'); };
let ultimoUso = Date.now(), avisadoCierre = false;
['click', 'keydown', 'mousemove', 'touchstart', 'scroll'].forEach((ev) => window.addEventListener(ev, () => { ultimoUso = Date.now(); if (avisadoCierre) { avisadoCierre = false; $('#aviso-cierre')?.remove(); } }, { passive: true }));
setInterval(async () => {
  const min = minutosInactividad();
  if (!S.yo || !min) return;
  const parado = (Date.now() - ultimoUso) / 60000;
  if (parado >= min) { try { sessionStorage.setItem('cerrada_inactividad', '1'); } catch { /* nada */ } await sb.auth.signOut(); location.hash = ''; location.reload(); return; }
  if (parado >= min - 1 && !avisadoCierre) { avisadoCierre = true; document.body.insertAdjacentHTML('beforeend', '<div id="aviso-cierre">⏱ La sesión se cerrará en 1 minuto por inactividad. Mueve el ratón o toca la pantalla para seguir.</div>'); }
}, 15000);

// ======================================================================= COBRO DE CUOTAS EN METÁLICO
S.pagosMet = S.pagosMet || []; S.bloqueosCenso = S.bloqueosCenso || new Set();
const pagoMetDe = (num, temp = activa()?.nombre) => S.pagosMet.find((p) => p.censo_num === num && p.temporada === temp) || null;
function estadoCuotaCenso(c) {
  const tit = titularDe(c);
  if (tit) return { ...estadoCuotaCenso(tit), incluido: tit };
  if (pagoCenso(c) === 'banco') {
    const cu = S.cuotas.find((x) => x.socio_num === c.socio_num && x.temporada === activa()?.nombre);
    return { banco: true, cuota: cu, pagada: !!cu && ['Cobrado', 'Pagado en mano', 'No paga'].includes(cu.estado) };
  }
  const p = pagoMetDe(c.num);
  return { banco: false, pago: p, pagada: !!p };
}
function celdaCuotaCenso(c) {
  const e = estadoCuotaCenso(c);
  if (e.incluido) return `<span class="etq ${e.pagada ? 'e-Cobrado' : 'e-Pendiente'}" title="Su cuota va con la de ${esc(e.incluido.nombre)}">${e.pagada ? '✓' : '⏳'} con nº ${e.incluido.num}</span>`;
  if (e.banco) return e.cuota ? etq(e.cuota.estado) : '<span class="nota">sin cuota</span>';
  if (e.pago) return `<span class="etq e-Cobrado">✓ Pagada ${new Date(e.pago.fecha).toLocaleDateString('es-ES', { day: 'numeric', month: 'numeric' })}</span>`;
  return S.admin ? `<button class="btn chico cobrar-b" data-acc="cobrarMetal" data-num="${c.num}">💶 Cobrar</button>` : '<span class="etq e-Pendiente">Pendiente</span>';
}
ACC.cobrarMetal = (b) => {
  const c = S.censo.find((x) => x.num === Number(b.dataset.num)), t = activa();
  abrirModal(`<h2>💶 Cobrar cuota en mano</h2>
    <p><b>${esc(c.nombre)}</b> · nº ${c.num} · temporada <b>${esc(t.nombre)}</b></p>
    ${acompDe(c).length ? `<p class="nota">Incluye a sus ${acompDe(c).length} acompañante(s): ${acompDe(c).map((x) => esc(x.nombre)).join(', ')}.</p>` : ''}
    <div class="form"><div class="campo"><label>Importe (€)</label><input id="pm-imp" type="number" step="0.01" min="0" inputmode="decimal" value="${Number(t.precio || 45) * (1 + acompDe(c).length)}"></div>
      <div class="campo"><label>Fecha</label><input id="pm-fecha" type="date" value="${hoyIso()}"></div>
      <div class="campo ancho"><label class="chk"><input type="checkbox" id="pm-caja" checked> Apuntar el dinero en la Caja</label></div>
      <div class="campo ancho"><label>Nota (opcional)</label><input id="pm-nota" placeholder="Ej.: pagado en el bar"></div></div>
    <div class="acciones"><button class="btn gris" data-acc="cerrar">Cancelar</button><button class="btn" data-acc="guardarCobroMetal" data-num="${c.num}">✓ Cobrado</button></div>`);
  $('#pm-imp').select();
};
ACC.guardarCobroMetal = async (b) => {
  const c = S.censo.find((x) => x.num === Number(b.dataset.num)), t = activa();
  const imp = Number(val('pm-imp').replace(',', '.'));
  if (!(imp >= 0)) return aviso('El importe no es válido.', true);
  b.disabled = true;
  let caja = null;
  if ($('#pm-caja').checked && imp > 0) {
    const r = await sb.from('caja').insert({ fecha: val('pm-fecha') || hoyIso(), concepto: `Cuota ${t.nombre} · ${c.nombre}`, categoria: 'Cuotas en metálico', importe: imp, usuario: S.yo.nombre || S.yo.email }).select().single();
    if (fallo(r.error)) { b.disabled = false; return; }
    caja = r.data; S.caja = [caja, ...S.caja];
  }
  const r = await sb.from('pagos_metalico').insert({ censo_num: c.num, temporada: t.nombre, importe: imp, fecha: val('pm-fecha') || hoyIso(), nota: val('pm-nota') || null, usuario: S.yo.nombre || S.yo.email, caja_id: caja?.id || null }).select().single();
  if (r.error) { if (caja) { await sb.from('caja').delete().eq('id', caja.id); S.caja = S.caja.filter((x) => x.id !== caja.id); } b.disabled = false; return fallo(r.error); }
  S.pagosMet.push(r.data);
  await registrar('Cuota cobrada en mano', c.nombre, null, `${t.nombre} · ${eur(imp)}`);
  pintar();
  const tel = telLimpio(c.telefono);
  abrirModal(`<div class="cobro-ok"><div class="co-ico">✅</div><h2>Cuota cobrada</h2><p><b>${esc(c.nombre)}</b> · ${esc(t.nombre)} · <b>${eur(imp)}</b></p></div>
    <div class="acciones" style="justify-content:center"><button class="btn gris" data-acc="reciboMetal" data-num="${c.num}">🧾 Imprimir recibo</button>
    ${esMovil(tel) ? `<button class="btn" data-acc="reciboMetalWa" data-num="${c.num}">💬 Mandarle el recibo por WhatsApp</button>` : ''}
    <button class="btn gris" data-acc="cerrar">Hecho</button></div>`);
};
ACC.anularCobroMetal = async (b) => {
  const c = S.censo.find((x) => x.num === Number(b.dataset.num)), p = pagoMetDe(c.num);
  if (!p || !(await confirmar(`¿Anular el cobro de la cuota de ${c.nombre}? ${p.caja_id ? 'También se quitará de la Caja.' : ''}`, { si: 'Anular', peligro: true }))) return;
  const r = await sb.from('pagos_metalico').delete().eq('id', p.id);
  if (fallo(r.error)) return;
  if (p.caja_id) { await sb.from('caja').delete().eq('id', p.caja_id); S.caja = S.caja.filter((x) => x.id !== p.caja_id); }
  S.pagosMet = S.pagosMet.filter((x) => x.id !== p.id);
  await registrar('Cobro en mano anulado', c.nombre);
  cerrarModal(); pintar(); aviso('Cobro anulado.');
};
const textoReciboMetal = (c, p) => `${WA_CABECERA}\n🧾 *RECIBO DE CUOTA*\n\n👤 ${c.nombre}\n🔢 Socio nº ${c.num}\n📅 Temporada ${p.temporada}\n💶 Importe: *${eur(p.importe)}* (pagado en mano el ${fecha(p.fecha)})\n\n¡Gracias por seguir con nosotros! 🧡🖤\n${WA_PIE}`;
ACC.reciboMetal = (b) => {
  const c = S.censo.find((x) => x.num === Number(b.dataset.num)), p = pagoMetDe(c.num); if (!p) return;
  const d = new Date(p.fecha), mes = d.toLocaleDateString('es-ES', { month: 'long' });
  imprimir(`<div class="doc"><h1>RECIBO DE CUOTA DE SOCIO</h1><div class="sub">${esc(S.config.nombre_pena || 'Peña Valencianista de Muro')}</div>
    <p>He recibido de <b>${esc(c.nombre)}</b>${c.dni ? ` (DNI ${esc(c.dni)})` : ''}, socio nº <b>${c.num}</b>, la cantidad de <b>${eur(p.importe)}</b> en efectivo,
    en concepto de cuota de socio de la temporada <b>${esc(p.temporada)}</b>.</p>
    <p class="firma">En ${esc(S.config.localidad || 'Muro de Alcoy')}, a ${d.getDate()} de ${mes} de ${d.getFullYear()}.<br><br><br>El tesorero${S.config.tesorero ? ': ' + esc(S.config.tesorero) : ''}</p></div>`);
};
ACC.reciboMetalWa = (b) => {
  const c = S.censo.find((x) => x.num === Number(b.dataset.num)), p = pagoMetDe(c.num); if (!p) return;
  window.open(`https://api.whatsapp.com/send?phone=34${telLimpio(c.telefono)}&text=${encodeURIComponent(textoReciboMetal(c, p))}`, '_blank', 'noopener');
};
function bloqueCuotaFicha(c) {
  const e = estadoCuotaCenso(c), t = activa();
  if (e.incluido) return `<div class="cuota-f ${e.pagada ? 'ok' : 'pend'}"><b>Cuota ${esc(t.nombre)}:</b> va incluida con la de <b>${esc(e.incluido.nombre)}</b> (nº ${e.incluido.num}) · ${e.pagada ? '<span class="etq e-Cobrado">✓ Pagada</span>' : '<span class="etq e-Pendiente">⏳ Sin pagar</span>'}</div>`;
  if (e.banco) return `<div class="cuota-f"><b>Cuota ${esc(t.nombre)}:</b> ${e.cuota ? etq(e.cuota.estado) : 'sin cuota'} <span class="nota">(por banco)</span></div>`;
  if (e.pago) return `<div class="cuota-f ok"><b>Cuota ${esc(t.nombre)}:</b> <span class="etq e-Cobrado">✓ Pagada en mano</span> el ${fecha(e.pago.fecha)} · ${eur(e.pago.importe)}
    <div class="acciones" style="justify-content:flex-start;margin-top:6px"><button class="btn gris chico" data-acc="reciboMetal" data-num="${c.num}">🧾 Recibo</button>
    ${esMovil(c.telefono) ? `<button class="btn gris chico" data-acc="reciboMetalWa" data-num="${c.num}">💬 Recibo por WhatsApp</button>` : ''}
    ${S.admin ? `<button class="btn gris chico" style="color:#b3261e" data-acc="anularCobroMetal" data-num="${c.num}">Anular cobro</button>` : ''}</div></div>`;
  return `<div class="cuota-f pend"><b>Cuota ${esc(t.nombre)}:</b> <span class="etq e-Pendiente">⏳ Sin pagar</span> ${S.admin ? `<button class="btn chico" data-acc="cobrarMetal" data-num="${c.num}">💶 Cobrar ahora</button>` : ''}</div>`;
}

// ======================================================================= VER «MI PEÑA» COMO UN SOCIO (administrador)
S.vmp = { busca: '', num: null, url: '' };
VISTAS.vistamipena = () => {
  const b = normTxt(S.vmp.busca).trim();
  const lista = S.censo.filter((c) => !c.baja && (!b || normTxt(c.nombre).includes(b) || String(c.num) === b)).slice(0, b ? 30 : 12);
  const sel = S.censo.find((c) => c.num === S.vmp.num);
  if (!S.vmp.url && !S.vmp.cargando && S.censo.length) setTimeout(() => abrirVistaMiPena(S.vmp.num || (S.censo.find((c) => !c.baja && pagoCenso(c) === 'banco') || S.censo[0]).num), 0);
  return `<div class="barra">${volver}<h1>Así ven los socios «Mi peña»</h1></div>
  <div class="vmp">
    <div class="vmp-lado">
      <p class="nota">Elige un socio para ver su «Mi peña» exactamente como la ve él en el móvil. Es solo para mirar: no se puede cambiar nada.</p>
      <input type="search" class="buscador" id="vmp-busca" placeholder="Buscar socio por nombre o nº…" value="${esc(S.vmp.busca)}" data-tecleo="vmpBusca">
      <div class="vmp-lista" id="vmp-lista">${listaVmp(lista)}</div>
      ${sel ? `<div class="tarjeta vmp-info"><b>${esc(sel.nombre)}</b><div class="nota">nº ${sel.num} · ${pagoCenso(sel) === 'banco' ? '🏦 paga por banco' : '💶 paga en mano'}</div>
        <div class="acciones" style="justify-content:flex-start"><a class="btn gris chico" href="${esc(S.vmp.url)}" target="_blank" rel="noopener">↗ Abrir en otra pestaña</a>
        <button class="btn gris chico" data-acc="irA" data-v="mensajes">📌 Poner un aviso</button></div></div>` : ''}
    </div>
    <div class="vmp-movil"><div class="vmp-marco">
      ${S.vmp.url ? `<iframe src="${esc(S.vmp.url)}" title="Vista de Mi peña"></iframe>` : '<div class="vmp-carga">Cargando…</div>'}</div></div>
  </div>`;
};
const listaVmp = (lista) => lista.map((c) => `<button class="vmp-p ${c.num === S.vmp.num ? 'activo' : ''}" data-acc="vmpElegir" data-num="${c.num}"><span class="vmp-n">${c.num}</span><span>${esc(c.nombre)}</span><span class="vmp-pg">${pagoCenso(c) === 'banco' ? '🏦' : '💶'}</span></button>`).join('') || '<p class="nota">Nadie coincide.</p>';
TECLEO.vmpBusca = (el) => {
  S.vmp.busca = el.value; const b = normTxt(el.value).trim();
  $('#vmp-lista').innerHTML = listaVmp(S.censo.filter((c) => !c.baja && (!b || normTxt(c.nombre).includes(b) || String(c.num) === b)).slice(0, 30));
};
ACC.vmpElegir = (b) => abrirVistaMiPena(Number(b.dataset.num));
async function abrirVistaMiPena(num) {
  const c = S.censo.find((x) => x.num === num); if (!c) return;
  S.vmp.cargando = true;
  const so = c.socio_num ? socio(c.socio_num) : null;
  const token = tokenNuevo();
  const fila = so && so.activo ? { token, socio_num: so.num, vista: true } : { token, censo_num: c.num, vista: true };
  const r = await sb.from('enlaces_socio').insert({ ...fila, caduca: new Date(Date.now() + 3600000).toISOString() });
  S.vmp.cargando = false;
  if (fallo(r.error)) return;
  S.vmp.num = num; S.vmp.url = urlMiPena() + '?v=' + Date.now() + '#ver:' + token;
  if (location.hash.slice(1) === 'vistamipena') pintar();
}
ACC.verMiPenaCenso = async (b) => {
  const c = S.censo.find((x) => x.num === Number(b.dataset.num)); if (!c) return;
  const w = window.open('about:blank', '_blank');
  const so = c.socio_num ? socio(c.socio_num) : null, token = tokenNuevo();
  const r = await sb.from('enlaces_socio').insert({ ...(so && so.activo ? { socio_num: so.num } : { censo_num: c.num }), token, vista: true, caduca: new Date(Date.now() + 3600000).toISOString() });
  if (r.error) { w?.close(); return fallo(r.error); }
  const url = urlMiPena() + '#ver:' + token; if (w) w.location.href = url; else window.open(url, '_blank');
};
ACC.bloqueoMiPenaCenso = async (b) => {
  const num = Number(b.dataset.num), c = S.censo.find((x) => x.num === num), bl = S.bloqueosCenso.has(num);
  if (!bl && !(await confirmar(`¿Desactivar «Mi peña» para ${c.nombre}?`, { si: 'Desactivar', peligro: true }))) return;
  if (bl) { const r = await sb.from('mipena_bloqueo_censo').delete().eq('censo_num', num); if (fallo(r.error)) return; S.bloqueosCenso.delete(num); }
  else { const r = await sb.from('mipena_bloqueo_censo').insert({ censo_num: num }); if (fallo(r.error)) return; await sb.from('enlaces_socio').delete().eq('censo_num', num).eq('vista', false); S.bloqueosCenso.add(num); }
  cerrarModal(); pintar(); aviso(bl ? 'Mi peña activada.' : 'Mi peña desactivada.');
};

// Acompañantes de una solicitud de alta (nuevo formato: lista; antiguo: texto, uno por línea)
function acompAlta(a) {
  const v = a?.acompanantes; if (!v) return [];
  try { const j = JSON.parse(v); if (Array.isArray(j)) return j.filter((x) => x && x.nombre); } catch { /* texto */ }
  return String(v).split(/\n|,/).map((x) => x.trim()).filter(Boolean).map((nombre) => ({ nombre }));
}

// ======================================================================= VAN JUNTOS (titular + acompañantes) Y SOCIOS NUEVOS
const esNuevo = (c) => !!c?.alta_temporada && c.alta_temporada === activa()?.nombre;
function familiaDe(c) {
  if (!c) return [];
  const raiz = titularDe(c) || c;
  return [raiz, ...acompDe(raiz)];
}
function ordenFamilias(lista) {
  const en = new Set(lista.map((c) => c.num)), out = [], vistos = new Set();
  for (const c of lista) {
    if (vistos.has(c.num)) continue;
    const t = titularDe(c);
    if (t && en.has(t.num) && !vistos.has(t.num)) continue; // saldrá detrás de su titular
    out.push(c); vistos.add(c.num);
    for (const a of acompDe(c)) if (en.has(a.num) && !vistos.has(a.num)) { out.push(a); vistos.add(a.num); }
  }
  for (const c of lista) if (!vistos.has(c.num)) out.push(c);
  return out;
}
// Cada grupo de «van juntos» tiene un color de una paleta fija; dos grupos seguidos nunca se parecen
const PALETA_FAM = [[230, 81, 0], [21, 101, 192], [46, 125, 50], [142, 36, 170], [198, 40, 40], [0, 131, 143], [158, 105, 0], [173, 20, 87], [69, 90, 100], [93, 64, 55]];
function rgbFamilia(n) {
  const raices = S.censo.filter((c) => !c.titular_num && S.censo.some((x) => x.titular_num === c.num)).map((c) => c.num).sort((a, b) => a - b);
  const i = raices.indexOf(n);
  return PALETA_FAM[(i < 0 ? n : i) % PALETA_FAM.length];
}
const colorFamilia = (n) => `rgb(${rgbFamilia(n).join(',')})`;
const hexFamilia = (n) => 'FF' + rgbFamilia(n).map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase();
const etiquetaFamilia = (c) => { const f = familiaDe(c); return f.length > 1 ? `Juntos ${f[0].num}` : ''; };
function mismaPersona(a, b) {
  const x = normTxt(a).split(/\s+/).filter(Boolean), y = normTxt(b).split(/\s+/).filter(Boolean);
  if (x.join(' ') === y.join(' ')) return true;
  return x.length >= 2 && y.length >= 2 && x.slice(-2).join(' ') === y.slice(-2).join(' ') && x[0] === y[0];
}
const grupoDePersona = (nombre) => S.grupos.find((g) => (g.personas || []).some((n) => mismaPersona(n, nombre)))?.num ?? null;
function panelFamiliasGrupo(g) {
  const familias = S.censo.filter((c) => !c.baja && !c.titular_num && acompDe(c).length).map((c) => familiaDe(c));
  if (!familias.length) return '';
  const filas = familias.map((fam) => {
    const gs = fam.map((c) => grupoDePersona(c.nombre));
    const enEste = gs.filter((x) => x === g.num).length;
    const partida = new Set(gs.map((x) => x ?? 'sin')).size > 1;
    if (!enEste && !partida && gs[0] !== null) return '';
    return `<div class="fam-g ${enEste === fam.length ? 'ok' : partida ? 'mal' : ''}" style="--fam:${colorFamilia(fam[0].num)}">
      <div>${fam.map((c, i) => `<b>${esc(c.nombre)}</b> <span class="nota">${gs[i] ? 'grupo ' + gs[i] : 'sin grupo'}</span>`).join('<br>')}</div>
      ${enEste === fam.length ? '<span class="ok">✓ juntos aquí</span>' : `<button class="btn chico" data-acc="addFamiliaGrupo" data-num="${fam[0].num}">+ Añadir ${enEste ? 'los que faltan' : 'a este grupo'}</button>`}</div>`;
  }).join('');
  return filas ? `<div class="fam-panel"><h3>👥 Van juntos</h3><p class="nota">Socios que se apuntaron con acompañantes. Si están en grupos distintos sale en rojo.</p>${filas}</div>` : '';
}
let ExcelJSmod = null;
async function cargarExcelJS() {
  if (window.ExcelJS) return window.ExcelJS;
  if (!ExcelJSmod) ExcelJSmod = new Promise((ok, ko) => { const sc = document.createElement('script'); sc.src = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'; sc.onload = () => ok(window.ExcelJS); sc.onerror = () => ko(new Error('No se pudo cargar el generador de Excel')); document.head.appendChild(sc); });
  return ExcelJSmod;
}
ACC.excelCenso = async (b) => {
  b.disabled = true;
  try {
    const EJ = await cargarExcelJS();
    const wb = new EJ.Workbook(), ws = wb.addWorksheet('Lista de socios', { views: [{ state: 'frozen', ySplit: 1 }] });
    const t = activa()?.nombre || '';
    ws.columns = [
      { header: 'Nº', key: 'num', width: 6 }, { header: 'Antig.', key: 'ant', width: 7 }, { header: 'Nombre y apellidos', key: 'nom', width: 34 },
      { header: 'Nuevo', key: 'nuevo', width: 18 }, { header: 'Juntos', key: 'jun', width: 11 }, { header: 'Va con', key: 'con', width: 30 }, { header: 'DNI', key: 'dni', width: 13 },
      { header: 'Dirección', key: 'dir', width: 28 }, { header: 'Población', key: 'pob', width: 16 }, { header: 'Teléfono', key: 'tel', width: 14 },
      { header: 'Niño', key: 'nino', width: 6 }, { header: 'Pago', key: 'pago', width: 10 }, { header: `Cuota ${t}`, key: 'cuota', width: 16 }, { header: 'Notas', key: 'notas', width: 30 },
    ];
    const cab = ws.getRow(1);
    cab.eachCell((c) => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF111111' } }; });
    const lista = ordenFamilias(filasCenso());
    for (const c of lista) {
      const e = estadoCuotaCenso(c), tit = titularDe(c), fam = familiaDe(c);
      const row = ws.addRow({ num: c.num, ant: c.antiguedad ?? '', nom: c.nombre, nuevo: esNuevo(c) ? 'NUEVO ' + c.alta_temporada : '', jun: etiquetaFamilia(c), con: tit ? `nº ${tit.num} · ${tit.nombre}` : fam.length > 1 ? `+${fam.length - 1} acompañante(s)` : '',
        dni: c.dni || '', dir: c.direccion || '', pob: c.poblacion || '', tel: c.telefono || '', nino: c.nino ? 'Sí' : '', pago: pagoCenso(c) === 'banco' ? 'Banco' : 'Metálico',
        cuota: e.incluido ? `Con nº ${e.incluido.num}` : e.pagada ? 'Pagada' : 'Pendiente', notas: c.notas || '' });
      if (esNuevo(c)) row.eachCell({ includeEmpty: true }, (x) => { x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } }; x.font = { bold: true }; });
      if (fam.length > 1) {
        const col = hexFamilia(fam[0].num);
        row.getCell(1).border = { left: { style: 'thick', color: { argb: col } } };
        const cj = row.getCell('jun'); cj.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: col } }; cj.font = { bold: true, color: { argb: 'FFFFFFFF' } }; cj.alignment = { horizontal: 'center' };
      }
      const cp = row.getCell('pago'), banco = pagoCenso(c) === 'banco';
      cp.value = banco ? '🏦 Banco' : '💶 Metálico';
      cp.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: banco ? 'FFDDEBF7' : 'FFFCE4D6' } };
      cp.font = { bold: true, color: { argb: banco ? 'FF1F4E79' : 'FF9C4A00' } };
      cp.alignment = { horizontal: 'center' };
    }
    ws.autoFilter = { from: 'A1', to: 'N1' };
    const nB = lista.filter((c) => pagoCenso(c) === 'banco').length;
    ws.addRow([]);
    const r1 = ws.addRow(['', '', `🏦 Domiciliación (banco): ${nB}`]); r1.getCell(3).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDEBF7' } }; r1.getCell(3).font = { bold: true, color: { argb: 'FF1F4E79' } };
    const r2 = ws.addRow(['', '', `💶 Metálico (en mano): ${lista.length - nB}`]); r2.getCell(3).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFCE4D6' } }; r2.getCell(3).font = { bold: true, color: { argb: 'FF9C4A00' } };
    ws.addRow(['', '', `Fondo amarillo = nuevo esta temporada (${t}). «Juntos 177» y el mismo color = van juntos (titular nº 177 y sus acompañantes); cada grupo tiene su color.`]).getCell(3).font = { italic: true, color: { argb: 'FF777777' } };
    const buf = await wb.xlsx.writeBuffer();
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.download = `Lista_socios_${hoyIso()}.xlsx`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  } catch (e) { aviso('No se ha podido crear el Excel: ' + (e.message || e), true); }
  b.disabled = false;
};

// ---------- PDF de la lista de socios
function cargarScript(src) { return new Promise((ok, ko) => { if (document.querySelector(`script[src="${src}"]`)) return ok(); const sc = document.createElement('script'); sc.src = src; sc.onload = ok; sc.onerror = () => ko(new Error('No se pudo cargar ' + src)); document.head.appendChild(sc); }); }
ACC.pdfCenso = async (b) => {
  b.disabled = true;
  try {
    await cargarScript('https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js');
    await cargarScript('https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js');
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    const t = activa()?.nombre || '', lista = ordenFamilias(filasCenso());
    const nB = lista.filter((c) => pagoCenso(c) === 'banco').length;
    doc.setFontSize(15); doc.setFont('helvetica', 'bold');
    doc.text(`LISTA DE SOCIOS · ${S.config.nombre_pena || 'Peña Valencianista de Muro'}`, 12, 14);
    doc.setFontSize(9); doc.setFont('helvetica', 'normal');
    doc.text(`${new Date().toLocaleDateString('es-ES')} · ${lista.length} socios · Banco: ${nB} · Metálico: ${lista.length - nB} · Temporada ${t}`, 12, 20);
    const filas = lista.map((c) => {
      const e = estadoCuotaCenso(c), tit = titularDe(c);
      return [c.num, c.antiguedad ?? '', c.nombre + (c.nino ? ' (niño)' : '') + (esNuevo(c) ? '  · NUEVO' : ''), c.dni || '', c.telefono || '', c.poblacion || '',
        pagoCenso(c) === 'banco' ? 'Banco' : 'Metálico', e.incluido ? `Con nº ${e.incluido.num}` : e.pagada ? 'Pagada' : 'Pendiente', etiquetaFamilia(c)];
    });
    doc.autoTable({
      startY: 24, head: [['Nº', 'Antig.', 'Nombre y apellidos', 'DNI', 'Teléfono', 'Población', 'Pago', `Cuota ${t}`, 'Juntos']], body: filas,
      styles: { fontSize: 8, cellPadding: 1.6 }, headStyles: { fillColor: [17, 17, 17], textColor: 255 },
      columnStyles: { 0: { cellWidth: 11, halign: 'right' }, 1: { cellWidth: 13, halign: 'right' }, 2: { cellWidth: 78 }, 6: { cellWidth: 22, halign: 'center', fontStyle: 'bold' } },
      didParseCell: (d) => {
        if (d.section !== 'body') return;
        const c = lista[d.row.index];
        if (esNuevo(c)) { d.cell.styles.fillColor = [255, 242, 204]; d.cell.styles.fontStyle = 'bold'; }
        const fm = familiaDe(c);
        if (d.column.index === 8 && fm.length > 1) { d.cell.styles.fillColor = rgbFamilia(fm[0].num); d.cell.styles.textColor = 255; d.cell.styles.fontStyle = 'bold'; d.cell.styles.halign = 'center'; }
        if (d.column.index === 6) {
          const banco = pagoCenso(c) === 'banco';
          d.cell.styles.fillColor = banco ? [221, 235, 247] : [252, 228, 214];
          d.cell.styles.textColor = banco ? [31, 78, 121] : [156, 74, 0];
        }
      },
      didDrawCell: (d) => {
        const fam = d.section === 'body' ? familiaDe(lista[d.row.index]) : [];
        if (d.column.index === 0 && fam.length > 1) { doc.setFillColor(...rgbFamilia(fam[0].num)); doc.rect(d.cell.x, d.cell.y, 1.6, d.cell.height, 'F'); }
      },
      didDrawPage: () => {
        const h = doc.internal.pageSize.getHeight();
        doc.setFontSize(7.5); doc.setTextColor(110);
        doc.text('Pago: azul = Banco (domiciliación) · naranja = Metálico (en mano). Fondo amarillo = nuevo esta temporada. Mismo color y «Juntos N» = van juntos (cada grupo su color).', 12, h - 6);
        doc.text(`Página ${doc.internal.getNumberOfPages()}`, doc.internal.pageSize.getWidth() - 30, h - 6);
        doc.setTextColor(0);
      },
    });
    doc.save(`Lista_socios_${hoyIso()}.pdf`);
  } catch (e) { aviso('No se ha podido crear el PDF: ' + (e.message || e), true); }
  b.disabled = false;
};
