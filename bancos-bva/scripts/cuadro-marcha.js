#!/usr/bin/env node
/**
 * cuadro-marcha.js — baja el cuadro de marcha (cronograma de cuotas) de los
 * prestamos vigentes de todas las sociedades, banco por banco, con login automatico.
 *
 *   node scripts/cuadro-marcha.js                              todos los bancos, todas las sociedades
 *   node scripts/cuadro-marcha.js --banco=NACION,MACRO
 *   node scripts/cuadro-marcha.js --banco=MACRO --nombre="<sociedad>"
 *   node scripts/cuadro-marcha.js --banco=NACION --relevar     guarda la pantalla de prestamos de cada empresa
 *
 * Argumentos:
 *   --banco       Uno o varios separados por coma, o "todos" (default): los que tienen
 *                 navegacion de prestamos en lib/prestamos/.
 *   --cuit / --nombre   Solo esas sociedades: una o varias separadas por coma (CUIT o
 *                 nombre de la carpeta de la unidad). Sirve para reprocesar las que fallaron.
 *   --entrar-con  Galicia: sociedad cuyo usuario ve a todas (o GALICIA_ENTRAR_CON en el .env).
 *   --salida      Carpeta destino (default ~/Documents/BVA-salidas/cuadro-marcha,
 *                 o $BVA_SALIDAS_PATH/cuadro-marcha).
 *   --unidad      Archiva en la unidad: [Sociedad]/03-Bancos y Conciliaciones/[BANCO]/Prestamos/.
 *   --pendientes[=N]  Solo lo que falta: saltea las sociedades ya leidas bien en los
 *                 ultimos N dias (default 15) y suma esos datos a la planilla.
 *   --cierre=AAAA-MM-DD  Ademas calcula capital e intereses pagados a esa fecha, en el
 *                 formato "prestamos" del config de armar-balance (un JSON por sociedad,
 *                 para revisar: nunca se escribe en los Balances).
 *   --solo-extractos  No entra a ningun banco: control de extractos (y --cierre) con lo
 *                 ultimo leido.
 *   --sin-extractos   Saltea el control contra los extractos depurados.
 *   --relevar     Ademas guarda texto + captura de la pantalla de prestamos de cada
 *                 empresa en ~/bva-inspeccion/cuadro-marcha-<fecha>/ (para ajustar la
 *                 navegacion de un banco). Quedan en la PC, no en la unidad.
 *   --ver         Navegador visible (solo si el usuario lo pide). Por defecto, oculto.
 *
 * Por cada banco: entra con Claves_Bancos.xlsx (una vez, o una por empresa si el
 * banco no deja cambiar de empresa adentro), recorre las empresas que muestra el
 * banco, las empareja con las carpetas de la unidad (lib/prestamos/sociedades.js),
 * entra a Prestamos y baja el cuadro de marcha de cada prestamo vigente:
 *   [salida]/[N] - [Sociedad] - [CUIT]/[BANCO]/[sociedad]_[banco]_prestamo-[nro]_cuadro-marcha_[AAAA-MM-DD].[ext]
 * Nunca pisa: si ya hay uno igual lo saltea; si hay otro distinto agrega _2.
 * Siempre cierra la sesion del banco al terminar (Macro bloquea 10 minutos si no).
 *
 * Si se corta (navegador, internet, sesion vencida) vuelve a entrar y sigue desde la
 * misma empresa; lo leido se guarda despues de cada una. Cada sociedad queda con un
 * estado: "sin_prestamos" solo si el banco lo dijo; si no se pudo leer, "no_leida".
 *
 * Control con los extractos (lib/prestamos/movimientos.js): acreditaciones y debitos de
 * cuota de TODOS los bancos, para detectar prestamos que el home banking no muestra.
 *
 * Salida: JSON por stdout con prestamos y archivos por banco/sociedad; progreso por
 * stderr. Nunca imprime claves.
 */

const fs     = require('fs');
const os     = require('os');
const path   = require('path');
const crypto = require('crypto');
const { chromium } = require('playwright');

const { parseArgs, fail } = require('../lib/args');
const { loadEnv } = require('../lib/env');
const cb     = require('../lib/claves-bancos');
const bancos = require('../lib/bancos');
const ex     = require('../lib/extractos');
const prest  = require('../lib/prestamos');
const socs   = require('../lib/prestamos/sociedades');
const cierre = require('../lib/prestamos/cierre');
const movs   = require('../lib/prestamos/movimientos');
const { recorrer, motivoDeCorte } = require('../lib/prestamos/recorrido');

loadEnv();
const args = parseArgs();
const VER = 'ver' in args;
const UNIDAD = 'unidad' in args;
const RELEVAR = 'relevar' in args;
const { launchOptions, HEADLESS: HEADLESS_ENV } = require('../lib/launch');
const VISIBLE = VER || !HEADLESS_ENV;
const SALIDA = args['salida'] || path.join(process.env.BVA_SALIDAS_PATH ||
  path.join(os.homedir(), 'Documents', 'BVA-salidas'), 'cuadro-marcha');
const HOY = new Date().toLocaleDateString('sv-SE', { timeZone: 'America/Argentina/Buenos_Aires' });
const PENDIENTES = 'pendientes' in args ? Number(args['pendientes'] || 15) : null;
const SOLO_EXTRACTOS = 'solo-extractos' in args;
const CONTROL_EXTRACTOS = !('sin-extractos' in args);
const CIERRE = args['cierre'] || null;
const DIAS_LECTURA = 30;   // hasta cuando sirve una lectura anterior si hoy no se pudo leer
const SELLO = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
const DIR_RELEVAR = path.join(os.homedir(), 'bva-inspeccion', `cuadro-marcha-${SELLO}`);

const QUE_HACER = {
  credenciales_invalidas: 'Verifica la fila del banco en Claves_Bancos.xlsx. No reintentes enseguida: el banco bloquea el usuario.',
  bloqueado: 'El usuario esta bloqueado: hay que desbloquearlo desde el banco. No reintentar.',
  segundo_factor: 'El banco pidio token o codigo: correr con --ver (si el usuario lo pide) para ingresarlo.',
  captcha: 'El banco pidio captcha: correr con --ver (si el usuario lo pide) para resolverlo.',
  sin_credenciales: 'Completa usuario y clave de ese banco en Claves_Bancos.xlsx.',
  sesion_activa: 'Quedo una sesion abierta en el banco: esperar 10 minutos y volver a correr ese banco.',
  clave_vencida: 'La clave esta vencida: hay que cambiarla entrando al banco a mano y actualizar Claves_Bancos.xlsx.',
  antibots: 'El banco no deja entrar al navegador automatizado. Probar la clave a mano en Chrome.',
  sin_funcionalidad: 'El banco no habilita la consulta de prestamos para esa empresa en el home banking: pedirlo al administrador del banco o pedir el cuadro al oficial de cuenta.',
  banco_sin_servicio: 'El banco no respondio en ese momento (pasa de noche en Macro): volver a correr solo esas sociedades con --nombre=A,B,... mas tarde.',
  sin_conexion: 'Se corto internet o la PC se suspendio: volver a correr ese banco (con la PC despierta). Si quedo una sesion abierta en Macro, esperar 10 minutos.',
  sin_navegacion: 'Ese banco todavia no tiene la navegacion de prestamos (lib/prestamos/).',
  empresa_equivocada: 'No se pudo confirmar que el banco abrio esa empresa: no se leyo nada para no mezclar sociedades. Volver a correr con --pendientes.',
  navegador_cerrado: 'Se cerro el navegador en el medio: volver a correr con --pendientes.',
  sesion_vencida: 'La sesion del banco vencio en el medio: volver a correr con --pendientes.',
  pantalla_perdida: 'El banco dejo de responder en el medio: volver a correr con --pendientes mas tarde.',
  no_figura: 'La sociedad no esta entre las empresas que muestra el banco con este usuario.',
  banco_no_cubierto: 'El script no entra a ese banco: leer la pantalla de prestamos a mano (Claude in Chrome).',
  clave_vencida_empresa: 'El usuario general tiene la clave vencida en esa empresa: cambiarla entrando a mano.',
  sin_entrar_con: 'Galicia tiene un usuario por sociedad: indicar cual ve a todas con --entrar-con o GALICIA_ENTRAR_CON.',
  sin_relevar: 'Hay prestamos pero la pantalla todavia no se sabe leer: correr con --relevar y ajustar lib/prestamos/<banco>.js.',
};
const conQueHacer = (code, mensaje) => ({ code, mensaje, ...(QUE_HACER[code] ? { que_hacer: QUE_HACER[code] } : {}) });
const codigoDe = (e) => e.code || (/net::ERR_/.test(e.message) ? 'sitio_rechazo' : 'error');
const log = (m) => process.stderr.write(`[cuadro-marcha] ${m}\n`);
const slugArchivo = (s) => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '')
  .replace(/[^A-Za-z0-9]+/g, '-').replace(/^-|-$/g, '').toLowerCase();

// ── destino y archivado ─────────────────────────────────────────────────────
function dirDestino(soc, banco) {
  if (!soc) return path.join(SALIDA, '_sin_sociedad', banco);
  if (!UNIDAD) return path.join(SALIDA, path.basename(soc.dir), banco);
  const c = ex.carpetaBanco(soc, banco);
  if (c.candidatas) throw Object.assign(new Error(`Hay varias carpetas de ${banco} en ${soc.nombre}: ${c.candidatas.join(' | ')}`), { code: 'sin_carpeta' });
  return path.join(c.dir, 'Prestamos');
}

const sha = (b) => crypto.createHash('sha256').update(b).digest('hex');
function archivar(buf, dir, nombre, { sinCambios } = {}) {
  if (!buf || !buf.length) throw new Error(`archivo vacio: ${nombre}`);
  if (/\.pdf$/i.test(nombre) && buf.slice(0, 1024).indexOf('%PDF') < 0) throw new Error(`${nombre} no es un PDF valido`);
  fs.mkdirSync(dir, { recursive: true });
  const h = sha(buf);
  for (const f of fs.readdirSync(dir)) {
    const p = path.join(dir, f);
    try { if (fs.statSync(p).isFile() && sha(fs.readFileSync(p)) === h) return { estado: 'ya_estaba', destino: p }; } catch { /* en uso */ }
  }
  const ext = path.extname(nombre), raiz = nombre.slice(0, -ext.length || undefined);
  let destino = path.join(dir, nombre);
  // El PDF de una pantalla nunca es identico (lleva la hora): si el plan no cambio y ya
  // hay uno de hoy, no se guarda otro.
  if (sinCambios && fs.existsSync(destino)) return { estado: 'ya_estaba', destino };
  for (let n = 2; fs.existsSync(destino); n++) destino = path.join(dir, `${raiz}_${n}${ext}`);
  fs.writeFileSync(destino, buf, { flag: 'wx' });
  return { estado: 'guardado', destino };
}

// Sin --relevar igual se guarda cuando hay algo que el script no sabe leer.
async function relevar(page, banco, empresa, extra = '', forzar = false) {
  if (!RELEVAR && !forzar) return null;
  const dir = path.join(DIR_RELEVAR, banco);
  fs.mkdirSync(dir, { recursive: true });
  const base = path.join(dir, slugArchivo(empresa) + extra);
  await page.screenshot({ path: `${base}.png`, fullPage: true }).catch(() => {});
  fs.writeFileSync(`${base}.txt`, `${page.url()}\n\n${await page.innerText('body').catch(() => '')}`);
  fs.writeFileSync(`${base}.html`, await page.content().catch(() => ''));
  return `${base}.png`;
}

// ── navegador ───────────────────────────────────────────────────────────────
async function abrirNavegador() {
  const extra = { headless: !VISIBLE, slowMo: VISIBLE ? 250 : 0 };
  try { return await chromium.launch(launchOptions({ channel: 'chrome', ...extra })); }
  catch { log('Chrome no disponible, uso Chromium de Playwright.'); return chromium.launch(launchOptions(extra)); }
}

let _browser = null;
// soc: entrar con el usuario propio de esa sociedad (Galicia), solo si esta en la lista vigente.
async function entrarAlBanco(banco, soc = null) {
  if (!_browser || !_browser.isConnected()) _browser = await abrirNavegador();
  const context = await _browser.newContext({ locale: 'es-AR', acceptDownloads: true });
  const page = await context.newPage();
  const { entrarCon } = prest.MODULOS[banco];   // Galicia: login de una sociedad que ve a todas
  let cred;
  if (soc) {
    try { cred = await cb.buscar({ banco: bancos.nombreEnClaves(banco), cuit: soc.cuit, sociedad: soc.nombre }); }
    catch (e) { throw Object.assign(e, { code: 'sin_credenciales' }); }
    if (cred.lista && cred.lista !== 'A-C') throw Object.assign(new Error(`${banco}: ${soc.nombre} no esta en la lista vigente de claves (columnas A-C).`), { code: 'sin_credenciales' });
  } else cred = await cb.buscar({ banco: bancos.nombreEnClaves(banco), ...(entrarCon ? { sociedad: entrarCon(args) } : {}) });
  try { await bancos.adaptador(banco).login(page, cred, {}); }
  catch (e) { await context.close().catch(() => {}); throw e; }
  finally { cred = null; }
  return { context, page };
}

// ── una empresa ─────────────────────────────────────────────────────────────
const ficha = (o) => ({ empresa: o.empresa, sociedad: o.soc ? `${o.soc.nombre} (${o.soc.cuit})` : null, cuit: o.soc ? o.soc.cuit : null });

// Vigentes y, aparte, los ya terminados: "sin_prestamos" solo habla de los vigentes.
async function procesarEmpresa(page, mod, banco, o) {
  const r = await leerVigentes(page, mod, banco, o);
  if (typeof mod.finalizados !== 'function') {
    r.terminados = mod.sinTerminados
      ? { estado: 'no_lo_muestra', motivo: `${banco}: ${mod.sinTerminados}` }
      : { estado: 'sin_leer', motivo: `${banco}: el script solo lee los préstamos vigentes.` };
    return r;
  }
  try { r.terminados = await mod.finalizados(page); }
  catch (e) { r.terminados = { estado: 'sin_leer', motivo: e.message.split('\n')[0] }; }
  if (r.terminados.estado !== 'ninguno') r.terminados.captura = await relevar(page, banco, o.empresa, '-finalizados', true).catch(() => null);
  log(`  terminados: ${r.terminados.estado}${r.terminados.estado === 'hay' ? ` (${r.terminados.datos.length})` : ''}`);
  return r;
}

async function leerVigentes(page, mod, banco, { empresa, soc }) {
  const r = { ...ficha({ empresa, soc }), estado: 'no_leida', prestamos: [], guardados: [], ya_estaban: [], error: null };
  await mod.entrar(page, empresa);
  const lst = await mod.listar(page);
  r.relevado = await relevar(page, banco, empresa);
  if (lst.prestamos === null) {
    r.estado = 'incompleta';
    r.error = conQueHacer('sin_relevar', 'La pantalla de prestamos muestra algo que el script todavia no sabe leer.');
    if (!RELEVAR) r.relevado = await relevar(page, banco, empresa, '', true);
    return r;
  }
  if (!lst.prestamos.length) { r.estado = 'sin_prestamos'; return r; }
  if (typeof mod.cuadro !== 'function') {
    r.estado = 'incompleta';
    r.prestamos = lst.prestamos.map(p => ({ id: p.id, descripcion: p.descripcion }));
    r.error = conQueHacer('sin_relevar', `${lst.prestamos.length} prestamo(s): falta la descarga del cuadro de marcha en lib/prestamos/${banco.toLowerCase()}.js.`);
    return r;
  }
  const dir = dirDestino(soc, banco);
  const nombreSoc = soc ? ex.slug(soc.nombre) : slugArchivo(empresa).replace(/-/g, '_');
  const errores = [];
  for (const p of lst.prestamos) {
    const avisos = [], archivos = [];
    let sinCambios = false;
    const guardar = (buf, sugerido, tipo = 'cuadro-marcha') => {
      const ext = (path.extname(sugerido || '') || '.pdf').toLowerCase();
      const res = archivar(buf, dir, `${nombreSoc}_${banco.toLowerCase()}_prestamo-${slugArchivo(p.id)}_${tipo}_${HOY}${ext}`, { sinCambios });
      (res.estado === 'guardado' ? r.guardados : r.ya_estaban).push(res.destino);
      archivos.push(res.destino);
      log(`  ${res.estado === 'guardado' ? 'guardado' : 'ya estaba'}: ${res.destino}`);
      return res;
    };
    const aviso = (t) => { avisos.push(t); log(`  aviso: ${t}`); };
    // La tabla del cuadro (cuota, vencimiento, capital, intereses...) va ademas como planilla.
    const tabla = (encabezado, filas) => {
      const res = guardar(Buffer.from(aCsv([encabezado, ...filas]), 'utf8'), 'plan.csv');
      sinCambios = res.estado === 'ya_estaba';
    };
    let error = null;
    try {
      await mod.cuadro(page, p, { guardar, aviso, tabla });
      if (p.plan) {
        const a = cierre.analizar(p.plan, { hoy: HOY, ...(p.control || {}) });
        p.datos = { ...p.datos, importe: p.datos.importe || `$ ${cierre.pesos(a.importe)}`, cuotas_vencidas: a.cuotas_vencidas };
        a.avisos.forEach(aviso);
      }
    } catch (e) {
      // Si se corto la sesion, que lo resuelva el recorrido (vuelve a entrar y rehace la empresa).
      if (await cortado(page, e, mod)) throw e;
      error = conQueHacer(codigoDe(e), `prestamo ${p.id}: ${e.message.split('\n')[0]}`);
      errores.push(error);
    }
    r.prestamos.push({ id: p.id, descripcion: p.descripcion, ...(p.datos ? { datos: p.datos } : {}), ...(p.plan ? { plan: p.plan } : {}),
      archivos, ...(avisos.length ? { avisos } : {}), ...(error ? { error } : {}) });
  }
  r.estado = errores.length ? 'incompleta' : 'con_prestamos';
  if (errores.length) r.error = { ...errores[0], mensaje: errores.map(e => e.mensaje).join(' | ') };
  return r;
}

const csvCampo = (v) => `"${String(v == null ? '' : v).replace(/"/g, '""')}"`;
const aCsv = (filas) => '﻿' + filas.map(f => f.map(csvCampo).join(';')).join('\r\n');
const cortado = async (page, e, mod) => !!(await motivoDeCorte(page, e, mod));

// ── un banco ────────────────────────────────────────────────────────────────
const sinLeer = (o, estado, code, mensaje) => ({ ...ficha(o), estado, prestamos: [], error: conQueHacer(code, mensaje) });
const figuraEnMaestro = (soc, banco) => { try { return ex.bancosDelMaestro(soc.cuit).includes(banco); } catch { return false; } };

async function procesarBanco(banco, alcance, filtro, previas, avance) {
  const mod = prest.MODULOS[banco];
  const out = { banco, empresas: [], sin_sociedad: [], error: null };
  if (!mod) { out.error = conQueHacer('sin_navegacion', `${banco}: sin navegacion de prestamos.`); return out; }

  const previaDe = (soc) => (soc && PENDIENTES != null ? previas.get(`${banco}|${soc.cuit}`) : null);
  const guardadas = new Map();
  if (PENDIENTES != null) {
    // Si no queda nada pendiente ni se entra al banco.
    const deEsteBanco = alcance.filter(s => figuraEnMaestro(s, banco));
    for (const s of deEsteBanco) if (previaDe(s)) guardadas.set(s.cuit, previaDe(s));
    if (deEsteBanco.length && guardadas.size === deEsteBanco.length) {
      log(`${banco}: nada pendiente.`);
      out.empresas = [...guardadas.values()];
      return out;
    }
  }

  log(`${banco}: entrando…`);
  const io = {
    log: (t) => log(`${banco} ${t}`),
    esperar: (ms) => new Promise(r => setTimeout(r, ms)),
    entrar: () => entrarAlBanco(banco),
    cerrar: async (ctx, m) => {
      if (!ctx || ctx.cerrado) return;
      ctx.cerrado = true;
      if (!ctx.page.isClosed()) await m.salir(ctx.page).catch(() => {});
      await ctx.context.close().catch(() => {});
    },
    procesar: async (page, o) => {
      const r = await procesarEmpresa(page, mod, banco, o);
      log(`  ${r.estado}${r.prestamos.length ? ` (${r.prestamos.length})` : ''}${r.error ? ` · ${r.error.code}` : ''}`);
      return r;
    },
    fallo: async (page, o, e) => {
      const r = sinLeer(o, 'no_leida', codigoDe(e), e.message.split('\n')[0]);
      if (page && !page.isClosed()) r.relevado = await relevar(page, banco, o.empresa, '-error', true).catch(() => null);
      if (page) log(`  ERROR ${r.error.code} — ${r.error.mensaje}`);
      return r;
    },
    avance: (r) => { out.empresas.push(r); avance(out); },
  };
  const enBanco = new Set();
  const objetivoDe = async (page) => {
    const lista = (await mod.empresas(page)).map(e => (typeof e === 'string' ? { nombre: e } : e))
      .map(e => ({ empresa: e.nombre, soc: socs.emparejar(e.nombre, { cuit: e.cuit }) }));
    log(`${banco}: ${lista.length} empresas.`);
    lista.forEach(x => x.soc && enBanco.add(x.soc.cuit));
    out.sin_sociedad = lista.filter(x => !x.soc).map(x => x.empresa);
    if (filtro && out.sin_sociedad.length) log(`${banco}: empresas sin emparejar (revisar si alguna es la pedida): ${out.sin_sociedad.join(' | ')}`);
    return lista.filter(x => !filtro || (x.soc && filtro.cuits.has(x.soc.cuit)))
      .filter(x => { const p = previaDe(x.soc); if (p) guardadas.set(x.soc.cuit, p); return !p; });
  };
  try {
    const res = await recorrer(io, mod, objetivoDe);
    if (res.error) out.error = conQueHacer(codigoDe(res.error), res.error.message.split('\n')[0]);
    out.reingresos = res.reingresos;
    if (mod.claveDeSociedad) await conClavePropia(banco, mod, io, out, res.objetivo, avance);
    // Sociedades que deberian estar en el banco (pedidas, o "Si" en el Maestro) y no figuran.
    for (const s of alcance) {
      if (!enBanco.has(s.cuit) && figuraEnMaestro(s, banco)) {
        out.empresas.push(sinLeer({ empresa: '', soc: s }, 'no_figura', 'no_figura', `No figura entre las empresas de ${banco}.`));
      }
    }
  } catch (e) {
    out.error = conQueHacer(codigoDe(e), e.message.split('\n')[0]);
    log(`${banco}: ERROR ${out.error.code} — ${out.error.mensaje}`);
    for (const s of alcance) {
      if (!guardadas.has(s.cuit) && figuraEnMaestro(s, banco)) out.empresas.push(sinLeer({ empresa: '', soc: s }, 'no_leida', codigoDe(e), e.message.split('\n')[0]));
    }
  }
  out.empresas.push(...guardadas.values());
  avance(out);
  return out;
}

// Empresas donde el usuario general tiene la clave vencida: se entra con el usuario propio
// de la sociedad, UN intento por sociedad (si lo rechaza, queda no_leida y no se insiste).
const DE_CLAVE = new Set(['credenciales_invalidas', 'bloqueado', 'clave_vencida']);
// Claves que ya fallaron y siguen igual: la planilla no se modifico despues de esa corrida.
function clavesYaProbadas(banco) {
  const out = new Map();
  const cambio = fs.statSync(cb.filePath()).mtimeMs;
  for (const f of fs.readdirSync(SALIDA).filter(n => /^cuadro-marcha-\d{4}.*\.json$/.test(n)).sort()) {
    const p = path.join(SALIDA, f);
    if (fs.statSync(p).mtimeMs < cambio) continue;
    let j; try { j = JSON.parse(fs.readFileSync(p, 'utf8')); } catch { continue; }
    for (const b of (j.resultados || []).filter(x => x.banco === banco)) for (const e of b.empresas || []) {
      if (e.cuit && e.error && DE_CLAVE.has(e.error.code)) out.set(e.cuit, e.error);
    }
  }
  return out;
}

async function conClavePropia(banco, mod, io, out, objetivo, avance) {
  const probadas = clavesYaProbadas(banco);
  const faltan = out.empresas.filter(e => e.error && e.error.code === 'clave_vencida_empresa' && e.cuit);
  const repetidas = faltan.filter(e => probadas.has(e.cuit));
  if (repetidas.length) log(`${banco}: ${repetidas.length} claves propias ya fallaron y la planilla no cambió: no se prueban de nuevo.`);
  for (const [i, e] of faltan.entries()) {
    if (probadas.has(e.cuit)) { e.error = { ...probadas.get(e.cuit) }; continue; }
    const o = objetivo.find(x => x.empresa === e.empresa);
    log(`${banco} clave propia [${i + 1}/${faltan.length}] ${o.soc.nombre}`);
    let ctx = null, r;
    try { ctx = await entrarAlBanco(banco, o.soc); r = await io.procesar(ctx.page, o); }
    catch (x) { r = await io.fallo(ctx && ctx.page, o, x); if (!ctx) log(`  ERROR ${r.error.code} — ${r.error.mensaje}`); }
    finally { await io.cerrar(ctx, mod); }
    out.empresas[out.empresas.indexOf(e)] = r;
    avance(out);
  }
}

// ── lecturas anteriores ─────────────────────────────────────────────────────
// Ultima lectura BUENA de cada banco+sociedad en los JSON de corridas anteriores.
function lecturasPrevias(dias) {
  const out = new Map();
  if (!fs.existsSync(SALIDA)) return out;
  const desde = Date.now() - dias * 864e5;
  for (const f of fs.readdirSync(SALIDA).filter(n => /^cuadro-marcha-\d{4}.*\.json$/.test(n)).sort()) {
    let j; try { j = JSON.parse(fs.readFileSync(path.join(SALIDA, f), 'utf8')); } catch { continue; }
    if (!j.fecha || Date.parse(j.fecha) < desde) continue;
    for (const b of j.resultados || []) for (const e of b.empresas || []) {
      const cuit = e.cuit || (String(e.sociedad).match(/\((\d{11})\)/) || [])[1];
      const buena = e.estado ? ['con_prestamos', 'sin_prestamos'].includes(e.estado) : !e.error && Array.isArray(e.prestamos);
      if (!cuit || !buena) continue;
      const archivos = [...(e.guardados || []), ...(e.ya_estaban || [])];
      const prestamos = e.prestamos.map(p => {
        const suyos = p.archivos || archivos.filter(a => a.includes(slugArchivo(p.id)));
        let plan = p.plan;
        const csv = suyos.find(a => /cuadro-marcha.*\.csv$/.test(a));
        if (!plan && csv && fs.existsSync(csv)) {
          const filas = fs.readFileSync(csv, 'utf8').replace(/^﻿/, '').split('\r\n').filter(Boolean).map(l => l.slice(1, -1).split('";"'));
          plan = { encabezado: filas[0], filas: filas.slice(1) };
        }
        return { ...p, archivos: suyos, ...(plan ? { plan } : {}) };
      });
      out.set(`${b.banco}|${cuit}`, { ...e, cuit, prestamos, estado: prestamos.length ? 'con_prestamos' : 'sin_prestamos', error: null, leida_el: e.leida_el || j.fecha });
    }
  }
  return out;
}

// ── control con extractos y cierre ──────────────────────────────────────────
function controlar(resultados, alcance) {
  const filas = [], cierres = [];
  // Si hoy no se pudo leer, vale la ultima lectura buena (con su fecha), no un vacio.
  const buenas = lecturasPrevias(DIAS_LECTURA);
  for (const s of alcance) {
    const leidos = {}, viejas = [];
    for (const b of resultados) {
      let e = (b.empresas || []).find(x => x.cuit === s.cuit);
      const antes = e && e.estado === 'no_leida' ? buenas.get(`${b.banco}|${s.cuit}`) : null;
      if (antes) { viejas.push(`${b.banco}: no se pudo leer en esta corrida; se usa la lectura del ${cierre.ddmm(antes.leida_el)}`); e = antes; }
      if (e) leidos[b.banco] = { leido: ['con_prestamos', 'sin_prestamos'].includes(e.estado), leida_el: e.leida_el || HOY, prestamos: e.prestamos || [] };
    }
    const ext = movs.leer(s.dir);
    const cruce = movs.cruzar(movs.agrupar(ext), leidos);
    for (const e of ext.errores) filas.push({ soc: s, banco: '', prestamo: '', situacion: 'extracto_ilegible', accion: e });
    for (const c of cruce) filas.push({ soc: s, ...c });
    if (!CIERRE) continue;

    const p = { corte: CIERRE, vigentes: [], cuotas: [], revisar: [...viejas] };
    const inicio = `${+CIERRE.slice(0, 4) - 1}${CIERRE.slice(4)}`;
    for (const c of cruce) {
      const g = c.grupo;
      const acr = g && g.acreditaciones.length === 1 ? g.acreditaciones[0] : null;
      if (acr && acr.fecha > CIERRE) continue;   // otorgado despues del cierre
      const leido = ((leidos[c.banco] || {}).prestamos || []).find(x => x.id === c.prestamo);
      const d = (leido && leido.datos) || {};
      const otorgado = cierre.iso(d.fecha_otorgamiento) || (acr ? acr.fecha : null);
      if (otorgado && otorgado > CIERRE) continue;
      const tna = /%/.test(d.tna || '') ? cierre.r2(cierre.num(d.tna) * 100) / 10000 : null;
      const base = { banco: c.banco, nro: c.prestamo, otorgado };
      if (leido && leido.plan) {
        const a = cierre.alCierre(leido.plan, { cierre: CIERRE, hoy: leidos[c.banco].leida_el,
          pagos: g && !c.compartido ? g.pagos : null, extractosHasta: g && !c.compartido ? ext.hasta[c.banco] : null });
        p.vigentes.push({ ...base, importe: cierre.analizar(leido.plan).importe, tna, capital: a.capital, provisorio: a.provisorio, pagas: a.pagas, obs: ['Plan de cuotas del banco', ...a.avisos].join('. ') });
        p.cuotas.push(...a.cuotas.filter(q => q.fecha > inicio).map(({ n, ...q }) => ({ banco: c.banco, nro: c.prestamo, ...q })));
        continue;
      }
      // Banco sin plan de cuotas pero con el saldo despues de cada pago (BBVA y Santander, leidos por Chrome).
      if (leido && leido.saldos && leido.saldos.length) {
        const al = cierre.saldosAlCierre(leido.saldos, CIERRE);
        if (!al) continue;
        const temprano = leidos[c.banco].leida_el.slice(0, 10) < CIERRE;
        p.vigentes.push({ ...base, importe: leido.saldos[0].saldo, tna, capital: al.capital, provisorio: temprano, pagas: String(al.cuotas.length),
          obs: temprano ? 'Leído antes del cierre: pueden faltar pagos' : 'Pagos y saldo según la pantalla del banco' });
        p.cuotas.push(...al.cuotas.filter(q => q.fecha > inicio).map(q => ({ banco: c.banco, nro: c.prestamo, ...q })));
        continue;
      }
      const pagos = g ? g.pagos.filter(x => x.fecha <= CIERRE) : [];
      const enPlazo = pagos.filter(x => x.fecha > inicio);
      // Sin pantalla del banco solo se conoce el capital si todavia no se pago ninguna cuota.
      const capital = acr && !pagos.length && c.situacion !== 'sin_debitos_recientes' ? acr.importe : null;
      p.vigentes.push({ ...base, importe: acr ? acr.importe : null, tna: null, capital, provisorio: true, pagas: String(pagos.length),
        obs: capital != null ? 'FALTA EL DETALLE DEL BANCO. Provisorio según extracto, sin cuotas pagadas al cierre: capital = importe acreditado'
          : `FALTA EL CAPITAL AL CIERRE: ${c.accion || 'leer el detalle del préstamo en el banco'}` });
      p.cuotas.push(...enPlazo.map(x => ({ banco: c.banco, nro: c.prestamo, fecha: x.fecha, pagado: x.importe, capital: null, interes: null, saldo: null,
        obs: 'Según extracto: falta separar capital e interés con el banco' })));
    }
    for (const [b, l] of Object.entries(leidos)) if (!l.leido) p.revisar.push(`${b}: no se pudo leer`);
    p.revisar.push(...p.vigentes.filter(v => v.capital == null || v.provisorio).map(v => `${v.banco} ${v.nro}: ${v.obs}`));
    // Solo hay total si no falta ningun capital: un 0 o un parcial se leeria como la deuda real.
    p.capital = p.vigentes.some(v => v.capital == null) || Object.values(leidos).some(l => !l.leido) ? null : cierre.r2(p.vigentes.reduce((t, v) => t + v.capital, 0));
    p.capital_conocido = cierre.r2(p.vigentes.reduce((t, v) => t + (v.capital || 0), 0));
    cierres.push({ sociedad: s.nombre, cuit: s.cuit, prestamos: p });
  }
  return { filas, cierres };
}

// ── main ────────────────────────────────────────────────────────────────────
const COLS = ['sociedad', 'cuit', 'banco', 'estado', 'terminados', 'leida_el', 'empresa_en_banco', 'prestamo', 'producto', 'fecha_otorgamiento', 'importe', 'tna',
  'capital_adeudado / deuda', 'proxima_cuota', 'proximo_pago', 'vencimiento', 'cuotas', 'cuotas_pagas', 'cuotas_vencidas', 'ultima_cuota_paga', 'archivos', 'avisos_o_error'];

function planilla(todas) {
  const filas = [];
  for (const e of todas) {
    const nombre = e.sociedad ? String(e.sociedad).replace(/ \(\d{11}\)$/, '') : `(sin emparejar) ${e.empresa}`;
    const base = [nombre, e.cuit, e.banco, e.estado, (e.terminados || {}).estado || 'sin_leer', e.leida_el || (e.estado.endsWith('_prestamos') ? HOY : ''), e.empresa];
    const err = e.error ? `${e.error.code}: ${e.error.mensaje}` : '';
    if (!e.prestamos.length) { filas.push([...base, ...Array(COLS.length - base.length - 1).fill(''), err]); continue; }
    for (const p of e.prestamos) {
      const d = p.datos || {};
      filas.push([...base, p.id, d.producto, d.fecha_otorgamiento, d.importe, d.tna, d.capital_adeudado || d.deuda_a_la_fecha,
        d.proxima_cuota, d.proximo_pago, d.vencimiento, d.cuotas, d.cuotas_pagas, d.cuotas_vencidas, d.ultima_cuota_paga,
        (p.archivos || []).map(f => path.basename(f)).join(' | '), [...(p.avisos || []), p.error ? p.error.mensaje : ''].filter(Boolean).join(' | ')]);
    }
  }
  return filas.sort((a, b) => String(a[0]).localeCompare(String(b[0]), 'es', { numeric: true }) || String(a[2]).localeCompare(String(b[2])));
}

(async () => {
  let filtro = null, lista, alcance;
  const todosLosBancos = !args['banco'] || /^todos$/i.test(args['banco']);
  try {
    if (CIERRE && (!/^\d{4}-\d{2}-\d{2}$/.test(CIERRE) || isNaN(Date.parse(CIERRE)))) throw new Error('--cierre va como AAAA-MM-DD.');
    if (PENDIENTES != null && !(PENDIENTES > 0)) throw new Error('--pendientes va con una cantidad de dias, por ejemplo --pendientes=15.');
    if (CIERRE && !CONTROL_EXTRACTOS) throw new Error('--cierre necesita los extractos: no va con --sin-extractos.');
    if (args['cuit'] || args['nombre']) {
      const pedidas = [...String(args['cuit'] || '').split(',').filter(Boolean).map(c => ex.sociedad({ cuit: c.trim() })),
                       ...String(args['nombre'] || '').split(',').filter(Boolean).map(n => ex.sociedad({ nombre: n.trim() }))];
      filtro = { nombre: pedidas.map(s => s.nombre).join(', '), cuits: new Set(pedidas.map(s => s.cuit)) };
      alcance = [...new Map(pedidas.map(s => [s.cuit, s])).values()];
    } else alcance = [...socs.sociedades().carpetas.values()];
    lista = todosLosBancos ? prest.bancos : args['banco'].split(',').map(b => {
      const c = bancos.canonico(b);
      if (!c) throw new Error(`Banco desconocido: "${b}".`);
      return c;
    });
  } catch (e) { fail(e.message, { code: e.code || 'parametros' }); }

  log(`bancos: ${SOLO_EXTRACTOS ? 'ninguno (solo extractos)' : lista.join(', ')}${filtro ? ` · sociedades: ${filtro.nombre}` : ' · todas las sociedades'}`);
  log(`salida: ${UNIDAD ? '[Sociedad]/03-Bancos y Conciliaciones/[BANCO]/Prestamos (unidad)' : SALIDA}`);
  if (!SOLO_EXTRACTOS) log(`navegador: ${VISIBLE ? 'visible (pedido por el usuario)' : 'oculto'}${RELEVAR ? ` · relevando en ${DIR_RELEVAR}` : ''}.`);

  fs.mkdirSync(SALIDA, { recursive: true });
  const archivoJson = path.join(SALIDA, `cuadro-marcha-${SELLO}.json`);
  const previas = PENDIENTES != null || SOLO_EXTRACTOS ? lecturasPrevias(PENDIENTES || 60) : new Map();
  const resultados = [];
  const parcial = (b) => fs.writeFileSync(archivoJson, JSON.stringify({ ok: false, en_curso: true, fecha: HOY, resultados: [...resultados, b] }, null, 2));

  for (const banco of lista) {
    if (SOLO_EXTRACTOS) {
      resultados.push({ banco, error: null, empresas: alcance.map(s => previas.get(`${banco}|${s.cuit}`)
        || (figuraEnMaestro(s, banco) ? sinLeer({ empresa: '', soc: s }, 'no_leida', 'no_leida', 'Sin lectura del banco en las corridas guardadas.') : null)).filter(Boolean) });
    } else resultados.push(await procesarBanco(banco, alcance, filtro, previas, parcial));
  }
  if (_browser) await _browser.close().catch(() => {});

  // Bancos donde el script no entra: vale lo leido por Chrome (JSON con el mismo formato en la
  // carpeta de salida); lo que no se leyo, que la planilla lo diga en vez de no nombrarlo.
  if (todosLosBancos) {
    const aMano = lecturasPrevias(DIAS_LECTURA);
    for (const banco of bancos.bancos.map(b => bancos.canonico(b)).filter(b => b && !prest.MODULOS[b])) {
      const faltan = alcance.filter(s => figuraEnMaestro(s, banco) || aMano.has(`${banco}|${s.cuit}`));
      if (faltan.length) resultados.push({ banco, error: null, empresas: faltan.map(s => aMano.get(`${banco}|${s.cuit}`) || sinLeer({ empresa: '', soc: s }, 'banco_no_cubierto', 'banco_no_cubierto', `El script no lee préstamos de ${banco}.`)) });
    }
  }

  const todas = resultados.flatMap(r => (r.empresas || []).map(e => ({ banco: r.banco, ...e })));
  let control = { filas: [], cierres: [] };
  if (CONTROL_EXTRACTOS) { log('control contra los extractos depurados…'); control = controlar(resultados, alcance); }

  const cuenta = {};
  for (const e of todas) cuenta[e.estado] = (cuenta[e.estado] || 0) + 1;
  const deCual = (e) => e.sociedad || e.empresa;
  const porBanco = (f) => [...new Set(todas.filter(f).map(e => e.banco))].map(b => ({ banco: b, sociedades: todas.filter(e => e.banco === b && f(e)).map(deCual) }));
  const alerta = control.filas.filter(f => !['en_banco_y_extractos', 'sin_debitos_recientes'].includes(f.situacion));
  const resumen = {
    estados: cuenta,
    con_prestamos: todas.filter(e => e.prestamos.length).map(e => ({ banco: e.banco, sociedad: deCual(e), prestamos: e.prestamos.length })),
    cuotas_vencidas: todas.flatMap(e => e.prestamos.flatMap(p => (p.avisos || []).filter(a => /^CUOTA VENCIDA/.test(a)).map(a => ({ banco: e.banco, sociedad: deCual(e), prestamo: p.id, aviso: a })))),
    sin_leer: todas.filter(e => ['no_leida', 'incompleta', 'no_figura'].includes(e.estado)).map(e => ({ banco: e.banco, sociedad: deCual(e), estado: e.estado, ...e.error })),
    terminados: {
      falta_el_detalle: todas.filter(e => (e.terminados || {}).estado === 'hay').map(e => ({ banco: e.banco, sociedad: deCual(e), cantidad: e.terminados.datos.length, captura: e.terminados.captura })),
      el_banco_no_los_muestra: porBanco(e => (e.terminados || {}).estado === 'no_lo_muestra'),
      sin_leer: porBanco(e => e.estado !== 'no_figura' && !['ninguno', 'hay', 'no_lo_muestra'].includes((e.terminados || {}).estado)),
      segun_extractos: control.filas.filter(f => f.situacion === 'sin_debitos_recientes').map(f => ({ sociedad: f.soc.nombre, banco: f.banco, prestamo: f.prestamo, accion: f.accion })),
    },
    errores_banco: resultados.filter(r => r.error).map(r => ({ banco: r.banco, ...r.error })),
    control_extractos: alerta.map(f => ({ sociedad: f.soc.nombre, banco: f.banco, prestamo: f.prestamo, situacion: f.situacion, accion: f.accion })),
  };
  const ok = !resumen.errores_banco.length && !todas.some(e => ['no_leida', 'incompleta'].includes(e.estado));
  const salida = { ok, fecha: HOY, salida: UNIDAD ? 'unidad' : SALIDA, ...(RELEVAR ? { relevado: DIR_RELEVAR } : {}), resumen };
  const escribir = (nombre, contenido) => { const p = path.join(SALIDA, nombre); fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, contenido); return p; };
  salida.planilla = escribir(`cuadro-marcha-${SELLO}.csv`, aCsv([COLS, ...planilla(todas)]));
  if (CONTROL_EXTRACTOS) {
    const suma = (l) => (l && l.length ? cierre.pesos(l.reduce((t, x) => t + x.importe, 0)) : '');
    salida.control = escribir(`cuadro-marcha-${SELLO}-control-extractos.csv`, aCsv([
      ['sociedad', 'cuit', 'banco', 'prestamo', 'situacion', 'acreditado_el', 'importe_acreditado', 'cuotas_debitadas', 'total_debitado', 'ultimo_movimiento', 'extractos_hasta', 'que_hacer'],
      ...control.filas.map(f => [f.soc.nombre, f.soc.cuit, f.banco, f.prestamo, f.situacion, f.grupo ? f.grupo.acreditaciones.map(a => cierre.ddmm(a.fecha)).join(' | ') : '',
        f.grupo ? suma(f.grupo.acreditaciones) : '', f.grupo ? f.grupo.pagos.length : '', f.grupo ? suma(f.grupo.pagos) : '', f.grupo ? cierre.ddmm(f.grupo.ultimo) : '', f.grupo ? cierre.ddmm(f.grupo.hasta) : '', f.accion])]));
  }
  if (CIERRE) {
    salida.cierre = control.cierres.filter(c => c.prestamos.vigentes.length || c.prestamos.revisar.length).map(c => ({ sociedad: c.sociedad,
      capital: c.prestamos.capital, capital_conocido: c.prestamos.capital_conocido, revisar: c.prestamos.revisar.length,
      archivo: escribir(path.join(`cierre-${CIERRE}`, `prestamos-${ex.slug(c.sociedad)}.json`), JSON.stringify(c, null, 2)) }));
  }
  fs.writeFileSync(archivoJson, JSON.stringify({ ...salida, resultados }, null, 2));
  console.log(JSON.stringify(salida, null, 2));
  process.exit(ok ? 0 : 1);
})();
