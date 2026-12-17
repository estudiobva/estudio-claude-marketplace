// prestamos/galicia.js — Galicia Office Banking. Un usuario multiempresa ve casi todas
// las sociedades en "Elegir otra empresa": un solo login para todas (cual usar:
// --entrar-con="<sociedad>" o GALICIA_ENTRAR_CON en el .env).
//
// Relevado el 16/12/2026:
//   - /financiaciones/spa-info-prestamos ("Estos son tus préstamos activos"). Se puede
//     entrar por URL sin perder la sesion. La pagina pide al banco datos en JSON y de
//     ahi se lee (no del texto):
//       /bff/debt-consolidator          prestamos activos ([] = sin prestamos)
//       /bff/loan-detail/<id>           saldo de capital, tasa, cuotas
//       /bff/installments?id_loan=<id>  plan completo con capital, interes e IVA
//       /bff/loan-details-pdf-generator PDF de "Descargar detalle"
//   - "Ir a préstamos finalizados" -> /bff/loan-history: los terminados de pagar, hasta 12
//     meses despues del ultimo pago ([] = ninguno). Relevado el 17/12/2026, sin ver una fila real.
//   - El detalle se abre con el menu de la tarjeta -> "Mostrar detalle". El mismo menu
//     tiene "Pagar": NUNCA se toca otra opcion.
//   - La clave vence POR EMPRESA: al elegir una, /auth/switch-customer puede contestar 400
//     ("La password se encuentra vencida"). Ahi sirve el usuario propio de la sociedad
//     (lista A-C de Claves_Bancos.xlsx): lo intenta cuadro-marcha.js, una sola vez.
//   - Los clics de Playwright se quedan esperando en este sitio: todo por JS.

const { pesos } = require('./cierre');

const URL_PRESTAMOS = 'https://empresas.bancogalicia.com.ar/financiaciones/spa-info-prestamos';
const MAS_OPCIONES = 'Elegir otra empresa';
const err = (code, m) => Object.assign(new Error(`GALICIA: ${m}`), { code });
const menu = (page, t) => require('../bancos/seccion-extractos').GALICIA.menu(page, t);   // al usarlo: evita el require circular
const activa = (page) => require('../bancos/seccion-extractos').GALICIA.activa(page);
const norm = (x) => String(x || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z0-9…]+/g, (s) => (s.includes('...') ? '…' : ' ')).replace(/\s*…\s*/g, '…').trim();

// El encabezado corta los nombres largos en el medio ("SOY EJEM...COMANDITA SIMPLE").
function esLaMisma(encabezado, nombre) {
  const n = norm(nombre), p = norm(encabezado).split('…');
  if (p.length === 1) return p[0] === n;
  return p.length === 2 && p[0].length >= 6 && n.startsWith(p[0]) && n.endsWith(p[1]);
}

function entrarCon(args = {}) {
  const s = args['entrar-con'] || process.env.GALICIA_ENTRAR_CON;
  if (!s) throw err('sin_entrar_con', 'falta decir con qué usuario entrar (--entrar-con="<sociedad>" o GALICIA_ENTRAR_CON en el .env).');
  return s;
}

async function esperarActiva(page) {
  for (let i = 0; i < 30; i++) { const a = await activa(page); if (a) return a; await page.waitForTimeout(700); }
  throw new Error('GALICIA: no aparece el nombre de la empresa.');
}

const nombres = (page) => page.evaluate(() => [...document.querySelectorAll('td > div')].map(e => e.textContent.trim()).filter(Boolean));
async function abrirSelector(page) {
  await esperarActiva(page);
  if (!(await menu(page, MAS_OPCIONES))) throw new Error(`GALICIA: no encuentro "${MAS_OPCIONES}".`);
  let n = 0;
  for (let i = 0; i < 25; i++) {   // la lista carga de a partes: se espera a que deje de crecer
    await page.waitForTimeout(700);
    const l = (await nombres(page)).length;
    if (l && l === n) return;
    n = l;
  }
}

async function empresas(page) {
  await abrirSelector(page);
  const l = [...new Set(await nombres(page))];
  await page.evaluate(() => { const c = [...document.querySelectorAll('span')].find(e => e.textContent.trim() === 'Cancelar' && e.offsetParent); if (c) c.click(); });
  await page.waitForTimeout(800);
  if (!l.length) throw new Error('GALICIA: la lista de empresas vino vacía.');
  return l;
}

async function entrar(page, nombre) {
  if (esLaMisma(await esperarActiva(page), nombre)) return;
  await abrirSelector(page);
  let rechazo = null;
  const oir = async (r) => {
    if (!/\/auth\/switch-customer/.test(r.url()) || r.status() < 400) return;
    const j = await r.json().catch(() => null);
    rechazo = (j && j.errors && j.errors[0] && j.errors[0].reason) || `respuesta ${r.status()}`;
  };
  page.on('response', oir);
  try { await elegir(page, nombre, () => rechazo); } finally { page.off('response', oir); }
}

async function elegir(page, nombre, rechazo) {
  const ok = await page.evaluate((n) => {
    const e = [...document.querySelectorAll('td > div')].find(x => x.textContent.trim() === n);
    if (e) e.click();
    return !!e;
  }, nombre);
  if (!ok) throw new Error(`GALICIA: "${nombre}" no está en la lista de empresas.`);
  for (let i = 0; i < 40; i++) {
    await page.waitForTimeout(700);
    if (rechazo()) {
      const vencida = /vencid/i.test(rechazo());
      await page.goto(URL_PRESTAMOS, { waitUntil: 'domcontentloaded', timeout: 60000 }).catch(() => {});   // cierra el cartel
      await esperarActiva(page).catch(() => {});
      throw err(vencida ? 'clave_vencida_empresa' : 'empresa_rechazada', `el banco no dejó abrir "${nombre}": ${rechazo()}.`);
    }
    const a = await activa(page);
    if (a && esLaMisma(a, nombre)) { await page.waitForTimeout(1500); return; }
  }
  throw err('empresa_equivocada', `se pidió "${nombre}" y el banco no cambió de empresa.`);
}

// Respuesta JSON del banco a lo que dispara `accion`.
async function pedir(page, rx, accion, que, ms = 40000) {
  const [r] = await Promise.all([
    page.waitForResponse(x => rx.test(x.url()) && x.request().method() !== 'OPTIONS', { timeout: ms }).catch(() => null),
    accion(),
  ]);
  const j = r ? await r.json().catch(() => null) : null;
  if (!r || !r.ok() || !j || j.data == null) throw err('banco_sin_servicio', `el banco no devolvió ${que} (${r ? r.status() : 'sin respuesta'}).`);
  return j.data;
}

const $ = (n) => `$ ${pesos(n || 0)}`;
const ddmm = (f) => String(f || '').slice(0, 10).split('-').reverse().join('/');

async function listar(page) {
  const abrir = () => page.goto(URL_PRESTAMOS, { waitUntil: 'domcontentloaded', timeout: 60000 });
  let d;
  try { d = await pedir(page, /\/bff\/debt-consolidator/, abrir, 'la lista de préstamos'); }
  catch (e) { if (e.code !== 'banco_sin_servicio') throw e; await page.waitForTimeout(6000); d = await pedir(page, /\/bff\/debt-consolidator/, abrir, 'la lista de préstamos'); }
  await page.waitForTimeout(2500);
  const texto = await page.innerText('body').catch(() => '');
  if (!Array.isArray(d)) return { texto, prestamos: null };
  if (!d.length && !/todav[ií]a no ten[eé]s pr[eé]stamos/i.test(texto)) return { texto, prestamos: null };
  return { texto, prestamos: d.map(p => ({ id: String(p.loanId), descripcion: p.type || '', datos: {
    producto: p.type || '', importe: $(p.totalAmount), proxima_cuota: $(p.amount), proximo_pago: ddmm(p.dueDate) } })) };
}

// Plan en el mismo formato que Macro (lo usa cierre.js).
const ENCABEZADO = ['Num. de cuota', 'Vencimiento', 'Total a pagar', 'Capital', 'Intereses', 'IVA', 'Otros rubros', 'Estado'];
function planDe(cuotas) {
  const filas = cuotas.map(c => {
    const s = { capital: 0, interes: 0, iva: 0, otros: 0 };
    for (const x of (c.installment_amounts || {}).installment_amount || []) {
      const v = (x.amount_currency || {}).value || 0;
      s[/^AMORTIZACION/i.test(x.description) ? 'capital' : /^INTERES (NOMINAL|COMPENSATORIO)/i.test(x.description) ? 'interes'
        : /^IVA /i.test(x.description) ? 'iva' : 'otros'] += v;
    }
    const vence = ddmm(c.end_of_term), st = String(c.status_of_instalment);
    const estado = c.is_partial_payment ? 'Pago parcial' : st === '00' ? 'Pagada' : st === '02' ? `Vence el ${vence}` : st === '03' ? 'Próxima a vencer' : `Estado ${st}`;
    return [String(c.installment_number), vence, $((c.total_intallments_amount || {}).value), $(s.capital), $(s.interes), $(s.iva), $(s.otros), estado];
  }).sort((a, b) => a[0] - b[0]);
  return { encabezado: ENCABEZADO, filas };
}

async function cuadro(page, prestamo, { guardar, tabla, aviso }) {
  const { id } = prestamo;
  let detalle = null;
  page.waitForResponse(x => x.url().includes(`/bff/loan-detail/${id}`) && x.request().method() !== 'OPTIONS', { timeout: 40000 })
    .then(r => r.json()).then(j => { detalle = j.data; }).catch(() => {});
  const cuotas = (await pedir(page, new RegExp(`/bff/installments\\?.*${id}`), async () => {
    const ok = await page.evaluate((n) => {
      const c = [...document.querySelectorAll('[data-component="Card"]')].find(x => x.innerText.includes(n));
      const a = c && c.querySelector('a[title="Mostrar detalle"]');
      if (a) a.click();
      return !!a;
    }, id);
    if (!ok) throw new Error(`GALICIA: no encuentro "Mostrar detalle" del préstamo ${id}.`);
  }, `el plan del préstamo ${id}`)).installments || [];
  for (let i = 0; i < 20 && !detalle; i++) await page.waitForTimeout(500);
  if (!cuotas.length) throw new Error(`GALICIA: el plan del préstamo ${id} vino vacío.`);
  const plan = planDe(cuotas);
  prestamo.plan = plan;
  const pagas = plan.filas.filter(f => f[7] === 'Pagada').length;
  prestamo.datos = { ...prestamo.datos, cuotas: plan.filas.length, cuotas_pagas: `${pagas}/${plan.filas.length}`, vencimiento: plan.filas[plan.filas.length - 1][1] };
  prestamo.control = {};
  if (detalle && String(detalle.id_holding) === id) {
    const { amount = {}, rate = {}, installments = {} } = detalle;
    Object.assign(prestamo.datos, { producto: detalle.purpose_description || prestamo.datos.producto, capital_adeudado: $(amount.remaining),
      tna: rate.value != null ? `${pesos(rate.value)} %` : undefined, tipo_tasa: rate.interest_rate_type, monto_vencido: $(amount.expired_debt) });
    prestamo.control = { adeudado: amount.remaining, cuotasBanco: installments.total };
  } else aviso('no se pudo leer el saldo y la tasa (detalle del préstamo)');
  tabla(plan.encabezado, plan.filas);
  await page.waitForTimeout(1500);
  try {
    const pdf = await pedir(page, /\/bff\/loan-details-pdf-generator/, () => page.evaluate(() => {
      const b = [...document.querySelectorAll('button, a, span')].filter(e => e.textContent.trim() === 'Descargar detalle' && e.offsetParent).pop();
      if (b) b.click();
    }), 'el PDF');
    await guardar(Buffer.from(pdf.base64, 'base64'), 'detalle.pdf', 'cuadro-marcha');
  } catch (e) { aviso(`PDF del plan no disponible: ${e.message}`); }
  // Para el proximo prestamo: lista limpia, sin el modal.
  await page.goto(URL_PRESTAMOS, { waitUntil: 'domcontentloaded', timeout: 60000 });
  await page.locator('a[title="Mostrar detalle"]').first().waitFor({ state: 'attached', timeout: 40000 });
  await page.waitForTimeout(1500);
}

// Prestamos ya terminados de pagar. Puede tardar mas que la pantalla: vale la respuesta del
// banco, nunca una lista que todavia esta cargando. datos = lo que mando el banco, sin interpretar.
async function finalizados(page) {
  try { const r = await leerFinalizados(page); if (r.estado !== 'sin_leer') return r; }
  catch (e) { if (page.isClosed()) throw e; }
  await page.waitForTimeout(6000);   // a veces no contesta a la primera: una vez mas
  return leerFinalizados(page);
}
async function leerFinalizados(page) {
  await page.goto(URL_PRESTAMOS, { waitUntil: 'domcontentloaded', timeout: 60000 });
  const boton = 'button[aria-label="Ir a préstamos finalizados"]';
  await page.locator(boton).first().waitFor({ state: 'attached', timeout: 40000 });
  const d = await pedir(page, /\/bff\/loan-history/, () => page.evaluate((b) => document.querySelector(b).click(), boton), 'los préstamos finalizados', 90000);
  let texto = '';
  for (let i = 0; i < 20; i++) {
    await page.waitForTimeout(1000);
    texto = await page.innerText('body').catch(() => '');
    if (!/estamos cargando/i.test(texto)) break;
  }
  return interpretarFinalizados(d, texto);
}
function interpretarFinalizados(d, texto) {
  const pantalla = 'Préstamos finalizados (12 meses desde el último pago)';
  if (Array.isArray(d) && !d.length && /todav[ií]a no ten[eé]s pr[eé]stamos finalizados/i.test(texto)) return { estado: 'ninguno', pantalla, datos: [] };
  if (Array.isArray(d) && d.length) return { estado: 'hay', pantalla, datos: d };
  return { estado: 'sin_leer', pantalla, datos: d, motivo: 'La pantalla muestra algo que el script todavía no sabe leer.' };
}

const viva = (page) => esperarActiva(page).then(() => true, () => false);
const salir = (page) => menu(page, 'Cerrar sesión').then(() => page.waitForTimeout(3000));

module.exports = { banco: 'GALICIA', sesion: 'unica', entrarCon, claveDeSociedad: true, empresas, entrar, listar, cuadro, finalizados, interpretarFinalizados, salir, viva, planDe, esLaMisma };
