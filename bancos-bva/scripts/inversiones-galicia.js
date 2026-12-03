#!/usr/bin/env node
/**
 * inversiones-galicia.js — baja de Galicia Office Banking los extractos mensuales de
 * INVERSIONES (fondos FIMA): posicion de fin de mes por fondo + suscripciones y rescates.
 *
 *   node scripts/inversiones-galicia.js --cuit=<CUIT> --desde=202508 --hasta=202607 --unidad
 *   node scripts/inversiones-galicia.js --cuit=<CUIT1>,<CUIT2> --desde=202601 --hasta=202606
 *
 * Ruta en el banco (relevada el 03/12/2026):
 *   empresa -> Cuentas -> "Resúmenes y extractos" -> solapa "Inversiones" ->
 *   Período (calendario por meses, dentro de un mismo año) -> "Consultar" ->
 *   un boton Download por mes y cuenta comitente (Extracto_Inversiones_Galicia_AAAA_MM_DD.pdf).
 *
 * Argumentos:
 *   --cuit / --nombre   Una o varias sociedades (CUIT separados por coma). Con el mismo usuario
 *                       de Galicia se entra una sola vez y se cambia de empresa.
 *   --desde / --hasta   AAAAMM o MM/AAAA (o --periodo). Maximo 24 meses.
 *   --sociedad-claves   Nombre de la sociedad en el bloque Galicia de Claves_Bancos.xlsx, si difiere.
 *   --unidad            Archiva en 03-Bancos y Conciliaciones/GALICIA/Inversiones/[AAAA]/.
 *                       Sin --unidad: ~/Documents/BVA-salidas/extractos/[soc]/GALICIA/Inversiones/[AAAA]/.
 *   --entrar-con        Sociedad del bloque Galicia de Claves_Bancos.xlsx cuyo usuario se usa para
 *                       entrar a TODAS (un usuario multiempresa vigente cambia de empresa sin volver
 *                       a loguear). Sin esto se usa la fila de cada sociedad.
 *   --reemplazar        Vuelve a bajar los meses que ya tienen archivo (por defecto se saltean).
 *   --ver               Navegador visible (por defecto SIEMPRE oculto).
 *
 * Nombre: [sociedad]_galicia_inversiones_[AAAA-MM].pdf (con _[comitente] si el mes trae mas de uno).
 * Si el mes ya tiene archivo con ese nombre no se baja de nuevo (el banco genera el PDF en cada
 * descarga y el contenido cambia apenas); --reemplazar lo vuelve a bajar y lo reemplaza.
 * Salida: JSON por sociedad con lo guardado, lo que ya estaba y los meses sin resumen. Nunca imprime claves.
 */

const fs   = require('fs');
const os   = require('os');
const path = require('path');
const { chromium } = require('playwright');

const { parseArgs, fail } = require('../lib/args');
const { loadEnv } = require('../lib/env');
const cb = require('../lib/claves-bancos');
const bancos = require('../lib/bancos');
const seccion = require('../lib/bancos/seccion-extractos');
const ex = require('../lib/extractos');
const { launchOptions, HEADLESS: HEADLESS_ENV } = require('../lib/launch');

loadEnv();
const args = parseArgs();
const VISIBLE = 'ver' in args || !HEADLESS_ENV;
const UNIDAD = 'unidad' in args;
const REEMPLAZAR = 'reemplazar' in args;
const log = (m) => process.stderr.write(`[inversiones-galicia] ${m}\n`);
const error = (code, msg) => Object.assign(new Error(msg), { code });
const espera = (page, ms) => page.waitForTimeout(ms);

const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
               'septiembre', 'octubre', 'noviembre', 'diciembre'];

const QUE_HACER = {
  credenciales_invalidas: 'Verifica la fila de Galicia en Claves_Bancos.xlsx. No reintentes enseguida: el banco bloquea el usuario.',
  bloqueado: 'El usuario esta bloqueado: hay que desbloquearlo desde el banco.',
  segundo_factor: 'Galicia pidio token o codigo: volve a correr con --ver para ingresarlo.',
  captcha: 'Galicia pidio captcha: volve a correr con --ver.',
  antibots: 'Galicia no termino de validar el ingreso (antifraude contra el navegador automatizado). Probar con --ver.',
  clave_vencida: 'La clave esta vencida: cambiarla entrando a mano y actualizar Claves_Bancos.xlsx.',
  empresa_no_encontrada: 'El usuario de Galicia no tiene esa sociedad (o el nombre no se pudo emparejar).',
  seccion_no_encontrada: 'No se llego a Resúmenes y extractos > Inversiones: puede haber cambiado la pagina del banco.',
  sin_credenciales: 'Completa usuario y clave de esa sociedad en el bloque Galicia de Claves_Bancos.xlsx.',
};

// ── navegador ───────────────────────────────────────────────────────────────
async function abrirNavegador() {
  const extra = { headless: !VISIBLE, slowMo: VISIBLE ? 250 : 0 };
  try { return await chromium.launch(launchOptions({ channel: 'chrome', ...extra })); }
  catch { log('Chrome no disponible, uso Chromium de Playwright.'); return chromium.launch(launchOptions(extra)); }
}

async function credenciales(soc) {
  if (args['entrar-con']) return cb.buscar({ banco: 'GALICIA', sociedad: args['entrar-con'] });
  try { return await cb.buscar({ banco: 'GALICIA', cuit: soc.cuit, sociedad: args['sociedad-claves'] || soc.nombre }); }
  catch (e) {
    if (args['sociedad-claves']) throw Object.assign(e, { code: 'sin_credenciales' });
    try { return await cb.buscar({ banco: 'GALICIA' }); }
    catch { throw Object.assign(e, { code: 'sin_credenciales' }); }
  }
}

// ── solapa Inversiones ──────────────────────────────────────────────────────
// Todo por JS: en este sitio los clics de Playwright se quedan esperando.
// El panel es el ancestro de "Resúmenes de inversiones" que tiene la tabla y el período.
const PANEL_JS = `(() => {
  const h = [...document.querySelectorAll('h1,h2,h3,h4,h5,p,span')]
    .find(e => e.textContent.trim() === 'Resúmenes de inversiones' && e.getBoundingClientRect().width > 0);
  let p = h;
  while (p && !(p.querySelector('table') && p.querySelector('input[aria-label="date-input-range"]'))) p = p.parentElement;
  return p;
})()`;

async function abrirInversiones(page) {
  await seccion.RUTAS.GALICIA.ir(page);           // Cuentas -> Resúmenes y extractos
  const ok = await page.evaluate(() => { const t = document.getElementById('tabInvestments'); if (t) t.click(); return !!t; });
  if (!ok) throw error('seccion_no_encontrada', 'GALICIA: no encuentro la solapa "Inversiones" en Resúmenes y extractos.');
  for (let i = 0; i < 30; i++) {
    await espera(page, 700);
    if (await page.evaluate(`!!${PANEL_JS}`)) return;
  }
  throw error('seccion_no_encontrada', 'GALICIA: la solapa Inversiones no mostró "Resúmenes de inversiones".');
}

const valorPeriodo = (page) => page.evaluate(`(${PANEL_JS} || {querySelector: () => null}).querySelector('input[aria-label="date-input-range"]')?.value || ''`);

// Elige en el calendario de meses el rango [mesIni, mesFin] del año `anio` (1..12).
async function elegirPeriodo(page, anio, mesIni, mesFin) {
  const esperado = (v) => v.startsWith(`01/${String(mesIni).padStart(2, '0')}/${anio}`) &&
                          v.includes(`/${String(mesFin).padStart(2, '0')}/${anio}`);
  for (let intento = 0; intento < 3; intento++) {
    // abrir el calendario: marca el input del panel y lo clickea (mousedown + click, como una persona)
    await page.evaluate(`(() => { const p = ${PANEL_JS}; const i = p && p.querySelector('input[aria-label="date-input-range"]');
      document.querySelectorAll('[data-bva-periodo]').forEach(x => x.removeAttribute('data-bva-periodo'));
      if (i) i.setAttribute('data-bva-periodo', '1'); })()`);
    await page.locator('[data-bva-periodo]').click({ timeout: 8000, noWaitAfter: true }).catch(async () => {
      await page.evaluate(() => { const i = document.querySelector('[data-bva-periodo]'); if (!i) return;
        i.focus(); for (const t of ['mousedown', 'mouseup', 'click']) i.dispatchEvent(new MouseEvent(t, { bubbles: true })); });
    });
    const abierto = await page.locator('[role=option][aria-label^="Choose "]').first()
      .waitFor({ state: 'attached', timeout: 8000 }).then(() => true).catch(() => false);
    if (!abierto) continue;
    // año: flechas arrowback / arrowfoward hasta que las opciones sean del año pedido
    for (let k = 0; k < 15; k++) {
      const visto = await page.evaluate(() => {
        const o = document.querySelector('[role=option][aria-label^="Choose "]');
        const m = o && o.getAttribute('aria-label').match(/(\d{4})$/);
        return m ? +m[1] : null;
      });
      if (visto === anio || visto == null) break;
      await page.evaluate((atras) => {
        const b = document.querySelector(`button[aria-label="${atras ? 'arrowback' : 'arrowfoward'}"]`);
        if (b) b.click();
      }, visto > anio);
      await espera(page, 400);
    }
    for (const mes of [mesIni, mesFin]) {
      const ok = await page.evaluate((lbl) => {
        const o = document.querySelector(`[role=option][aria-label="${lbl}"]`);
        if (o) o.click();
        return !!o;
      }, `Choose ${MESES[mes - 1]} ${anio}`);
      if (!ok) throw error('seccion_no_encontrada', `GALICIA: el calendario no tiene "${MESES[mes - 1]} ${anio}".`);
      await espera(page, 400);
    }
    await page.keyboard.press('Escape').catch(() => {});
    await espera(page, 400);
    if (esperado(await valorPeriodo(page))) return;
  }
  throw error('seccion_no_encontrada', `GALICIA: no pude poner el período ${MESES[mesIni - 1]}–${MESES[mesFin - 1]} ${anio} (quedó "${await valorPeriodo(page)}").`);
}

// Filas del listado del panel: [{ i, fecha: 'dd/mm/aaaa', comitente }]
const leerFilas = (page) => page.evaluate(`(() => { const p = ${PANEL_JS}; if (!p) return [];
  return [...p.querySelectorAll('tbody tr')].map((tr, i) => { const c = [...tr.querySelectorAll('td')].map(td => td.textContent.trim());
    return { i, fecha: c[0] || '', comitente: c[1] || '', boton: !!tr.querySelector('button[aria-label="Download"]') }; }); })()`);

const periodoDeFecha = (f) => { const m = f.match(/^(\d{2})\/(\d{2})\/(\d{4})$/); return m ? m[3] + m[2] : null; };

// "Consultar" a veces no refresca la primera vez: se reintenta hasta que la lista sea del año pedido.
async function consultar(page, anio) {
  for (let intento = 0; intento < 4; intento++) {
    await page.evaluate(`(() => { const p = ${PANEL_JS}; const b = p && [...p.querySelectorAll('button')].find(x => x.textContent.trim() === 'Consultar');
      if (b) b.click(); })()`);
    for (let t = 0; t < 12; t++) {
      await espera(page, 800);
      const filas = await leerFilas(page);
      if (filas.length && filas.every(f => f.fecha.endsWith(`/${anio}`))) return filas;
      const vacio = await page.evaluate(`(() => { const p = ${PANEL_JS}; return !!p && /no (hay|encontramos|tenes|tenés)|sin resultados/i.test(p.innerText); })()`);
      if (vacio && !filas.length) return [];
    }
  }
  const filas = await leerFilas(page);
  return filas.filter(f => f.fecha.endsWith(`/${anio}`));
}

async function bajarFila(page, fila, tmp) {
  // A veces el banco no responde al primer clic: hasta 3 intentos.
  let dl = null;
  for (let intento = 1; intento <= 3 && !dl; intento++) {
    [dl] = await Promise.all([
      page.waitForEvent('download', { timeout: 25000 }).catch(() => null),
      page.evaluate(`(() => { const p = ${PANEL_JS}; const tr = p && p.querySelectorAll('tbody tr')[${fila.i}];
        const b = tr && tr.querySelector('button[aria-label="Download"]'); if (b) b.click(); })()`),
    ]);
    if (!dl) { log(`  ${fila.fecha}: la descarga no llegó (intento ${intento}/3).`); await espera(page, 3000); }
  }
  if (!dl) throw error('descarga_fallida', `GALICIA: no se pudo bajar el resumen del ${fila.fecha} después de 3 intentos.`);
  const sugerido = dl.suggestedFilename() || `inversiones_${fila.fecha.replace(/\//g, '-')}.pdf`;
  const destino = path.join(tmp, `${Date.now()}-${sugerido}`);
  await dl.saveAs(destino);
  return destino;
}

// ── una sociedad ────────────────────────────────────────────────────────────
async function procesar(page, soc, periodos, tmp) {
  const r = { sociedad: soc.nombre, cuit: soc.cuit, guardados: [], ya_estaban: [], sin_resumen: [] };
  r.empresa_en_banco = await seccion.RUTAS.GALICIA.elegir(page, soc);
  log(`${soc.nombre}: empresa "${r.empresa_en_banco}".`);
  await abrirInversiones(page);

  let dirBanco;
  if (UNIDAD) {
    const c = ex.carpetaBanco(soc, 'GALICIA');
    if (c.candidatas) throw error('sin_carpeta', `Hay varias carpetas de Galicia: ${c.candidatas.join(' | ')}.`);
    dirBanco = path.join(c.dir, 'Inversiones');
  } else {
    dirBanco = path.join(ex.carpetaSalida(ex.salidaBase(args['salida']), soc, 'GALICIA').dir, 'Inversiones');
  }
  const baseSoc = UNIDAD ? soc.dir : ex.salidaBase(args['salida']);

  const porAnio = {};
  for (const p of periodos) (porAnio[p.slice(0, 4)] = porAnio[p.slice(0, 4)] || []).push(+p.slice(4));
  const conArchivo = new Set();
  for (const [anio, meses] of Object.entries(porAnio)) {
    // Siempre el año completo: con un rango parcial (ej. ene-jul) Galicia devuelve menos meses (visto 03/12/2026).
    await elegirPeriodo(page, +anio, 1, 12);
    const filas = (await consultar(page, anio)).filter(f => f.boton && periodos.includes(periodoDeFecha(f.fecha)));
    log(`${soc.nombre}: ${anio} → ${filas.length} resumen(es) en el período.`);
    const porMes = {};
    for (const f of filas) (porMes[periodoDeFecha(f.fecha)] = porMes[periodoDeFecha(f.fecha)] || []).push(f);
    for (const f of filas) {
      const p = periodoDeFecha(f.fecha);
      const varios = porMes[p].length > 1;
      const nombre = `${ex.slug(soc.nombre)}_galicia_inversiones_${p.slice(0, 4)}-${p.slice(4)}` +
                     `${varios ? `_${f.comitente.replace(/\D/g, '')}` : ''}.pdf`;
      // El banco arma el PDF de nuevo en cada descarga (cambia la marca de generacion): si ese mes
      // ya tiene archivo con este nombre no se baja otra vez, salvo --reemplazar.
      const existente = path.join(dirBanco, p.slice(0, 4), nombre);
      if (fs.existsSync(existente) && !REEMPLAZAR) {
        conArchivo.add(p);
        r.ya_estaban.push(path.relative(baseSoc, existente));
        continue;
      }
      const origen = await bajarFila(page, f, tmp);
      if (fs.existsSync(existente)) fs.rmSync(existente);
      const res = ex.archivar({ origen, dirBanco, periodo: p, nombre });
      conArchivo.add(p);
      const rel = path.relative(baseSoc, res.destino);
      if (res.estado === 'guardado') { r.guardados.push(rel); log(`guardado: ${rel}`); }
      else { r.ya_estaban.push(rel); log(`ya estaba: ${rel}`); }
      await espera(page, 800);
    }
  }
  r.sin_resumen = periodos.filter(p => !conArchivo.has(p));
  return r;
}

// ── main ────────────────────────────────────────────────────────────────────
(async () => {
  let socs, periodos;
  try {
    const cuits = String(args.cuit || '').split(/[,;\s]+/).map(c => c.replace(/\D/g, '')).filter(Boolean);
    socs = cuits.length ? cuits.map(c => ex.sociedad({ cuit: c })) : [ex.sociedad({ nombre: args.nombre })];
    periodos = ex.rango(args.desde || args.periodo, args.hasta || args.periodo);
  } catch (e) { fail(e.message); }

  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'bva-inv-galicia-'));
  const browser = await abrirNavegador();
  const context = await browser.newContext({ locale: 'es-AR', acceptDownloads: true });
  const page = await context.newPage();
  const adaptador = bancos.adaptador('GALICIA');
  const resultados = [];
  let usuario = null;
  try {
    for (const soc of socs) {
      try {
        let cred = await credenciales(soc);
        if (usuario !== cred.usuario) {
          if (usuario) { await seccion.salir('GALICIA', page).catch(() => {}); usuario = null; }
          log(`entrando a Galicia (${VISIBLE ? 'visible' : 'oculto'})…`);
          await adaptador.login(page, cred, { pedirAccion: null });
          usuario = cred.usuario;
          log('adentro.');
        }
        cred = null;
        resultados.push(await procesar(page, soc, periodos, tmp));
      } catch (e) {
        const code = e.code || 'error';
        log(`${soc.nombre}: ${code} — ${e.message}`);
        resultados.push({ sociedad: soc.nombre, cuit: soc.cuit, error: code, mensaje: e.message,
                          ...(QUE_HACER[code] ? { que_hacer: QUE_HACER[code] } : {}) });
        if (['credenciales_invalidas', 'bloqueado', 'antibots', 'clave_vencida', 'segundo_factor', 'captcha'].includes(code)) usuario = null;
      }
    }
  } finally {
    if (usuario) await Promise.race([seccion.salir('GALICIA', page).catch(() => {}), new Promise(r => setTimeout(r, 20000))]);
    await browser.close().catch(() => {});
    fs.rmSync(tmp, { recursive: true, force: true });
  }
  console.log(JSON.stringify({ banco: 'GALICIA', seccion: 'Resúmenes y extractos > Inversiones', periodos: [periodos[0], periodos[periodos.length - 1]],
                               destino: UNIDAD ? '03-Bancos y Conciliaciones/GALICIA/Inversiones/[AAAA]' : ex.salidaBase(args['salida']),
                               resultados }, null, 2));
  process.exit(resultados.some(r => r.error) ? 1 : 0);
})();
