// node --test test/*.test.js   — datos ficticios, sin bancos ni unidad.
const { test } = require('node:test');
const assert = require('node:assert');
const c = require('../lib/prestamos/cierre');
const m = require('../lib/prestamos/movimientos');
const { recorrer } = require('../lib/prestamos/recorrido');

const ENC = ['Num. de cuota', 'Vencimiento', 'Total a pagar', 'Capital', 'Otro capital', 'Intereses', 'Estado'];
const plan = (e1, e2, e3) => ({ encabezado: ENC, filas: [
  ['1', '20/10/2026', '$ 130,00', '$ 100,00', '$ 0,00', '$ 30,00', e1],
  ['2', '20/11/2026', '$ 120,00', '$ 100,00', '$ 0,00', '$ 20,00', e2],
  ['3', '20/12/2026', '$ 110,00', '$ 100,00', '$ 0,00', '$ 10,00', e3]] });

test('cuota vencida: avisa y dice cuanto falta', () => {
  const a = c.analizar(plan('Pagada', 'Vencida', 'Próxima a vencer'), { hoy: '2026-11-28', adeudado: 105, proxima: 5.5 });
  assert.equal(a.cuotas_vencidas, 1);
  assert.match(a.avisos[0], /CUOTA VENCIDA: la 2 .*falta pagar \$ 5,50/);
  assert.equal(a.importe, 300);
});
test('plan al dia sin avisos; si no cierra o esta incompleto avisa', () => {
  assert.deepEqual(c.analizar(plan('Pagada', 'Pagada', 'Vence el 20/12/2026'), { hoy: '2026-12-03', adeudado: 100, cuotasBanco: 3 }).avisos, []);
  assert.match(c.analizar(plan('Pagada', 'Pagada', 'x'), { hoy: '2026-12-03', adeudado: 250 }).avisos[0], /NO CIERRA/);
  assert.match(c.analizar(plan('Pagada', 'Pagada', 'x'), { hoy: '2026-12-03', cuotasBanco: 12 }).avisos[0], /INCOMPLETO/);
});
test('cierre: cuota pagada despues del cierre no baja el capital', () => {
  const r = c.alCierre(plan('Pagada', 'Pagada', 'Pagada'), { cierre: '2026-11-30', hoy: '2026-12-28', extractosHasta: '2026-11-30',
    pagos: [{ fecha: '2026-10-20', importe: 130 }, { fecha: '2026-11-24', importe: 70 }, { fecha: '2026-11-25', importe: 50 }] });
  assert.equal(r.capital, 100); assert.equal(r.provisorio, false);
  assert.deepEqual(r.cuotas.map(q => [q.fecha, q.interes, q.saldo]), [['2026-10-20', 30, 200], ['2026-11-25', 20, 100]]);
});
test('cierre: pago parcial, sin extracto y cierre futuro quedan avisados', () => {
  const p = plan('Pagada', 'Pagada', 'x');
  const a = c.alCierre(p, { cierre: '2026-11-30', hoy: '2026-12-03', extractosHasta: '2026-11-30', pagos: [{ fecha: '2026-10-20', importe: 130 }, { fecha: '2026-11-24', importe: 100 }] });
  assert.equal(a.provisorio, true); assert.match(a.avisos[0], /20,00 menos/);
  assert.match(c.alCierre(p, { cierre: '2026-11-30', hoy: '2026-12-03' }).avisos[0], /Sin extracto/);
  assert.equal(c.alCierre(p, { cierre: '2026-12-31', hoy: '2026-12-03' }).provisorio, true);
});
test('extractos: BBVA une acreditacion, debito y numero de pantalla; detecta el que falta', () => {
  const filas = [['fecha', 'descripcion', 'importe', 'saldo', 'tipo', 'fuente', 'imputacion'],
    ['01/10/26', '500 ACRED.PRESTAMO NRO: 100-04-96-00123454', '1000', '1', '', 'a.pdf', 'Prestamo'],
    ['02/11/26', 'D 511 DEBITO CUOTA 100-96-00123454', '-90', '1', '', 'a.pdf', 'Prestamo'],
    ['05/11/26', '500 ACRED.PRESTAMO NRO: 100-99-96-00777771', '500', '1', '', 'a.pdf', 'Prestamo'],
    ['05/11/26', 'IVA ALICUOTA', '-5', '1', '', 'a.pdf', 'IVA']];
  const g = m.agrupar({ movimientos: m.deFilas(filas, 'BBVA'), hasta: { BBVA: '2026-11-30' } });
  assert.equal(g.length, 2);
  const x = m.cruzar(g, { BBVA: { leido: true, prestamos: [{ id: '100-012345/4' }] } });
  assert.deepEqual(x.map(v => v.situacion), ['en_banco_y_extractos', 'el_banco_no_lo_muestra']);
  assert.equal(x[1].prestamo, '100-077777/1');
  assert.ok(m.cruzar(g, {}).every(v => v.situacion === 'banco_sin_leer'));
});

test('Macro: lee la solapa Detalle de préstamos', () => {
  const d = require('../lib/prestamos/macro').datosDetalle('General\nEstado\tNORMAL\nMonto original\t\n$ 300,00\nFecha de alta\t21/09/2026\nTasas\nTasa nominal anual (T.N.A.)\t\n\n33,71 %\nCFT\t\n44,37 %\n');
  assert.deepEqual(d, { estado_banco: 'NORMAL', importe: '$ 300,00', fecha_otorgamiento: '21/09/2026', tna: '33,71 %', cft: '44,37 %' });
});

// Banco simulado: `falla(n, empresa)` decide que pasa en el intento n.
function banco({ falla = () => null, ingreso = () => null } = {}) {
  let n = 0, ing = 0;
  const reg = { esperas: [], ingresos: 0, avances: 0 };
  const io = {
    log() {}, esperar: async (ms) => { reg.esperas.push(ms); }, avance: () => { reg.avances++; },
    entrar: async () => { const e = ingreso(++ing); reg.ingresos = ing; if (e) throw e; return { page: { isClosed: () => false, url: () => 'https://x', innerText: async () => '' } }; },
    cerrar: async () => {},
    procesar: async (_p, o) => { const e = falla(++n, o.empresa); if (e) throw e; return { empresa: o.empresa, estado: 'sin_prestamos' }; },
    fallo: async (_p, o, e) => ({ empresa: o.empresa, estado: 'no_leida', code: e.code }),
  };
  return { io, reg };
}
const OBJ = async () => ['A', 'B', 'C', 'D'].map(empresa => ({ empresa }));
const cerrado = () => new Error('page.evaluate: Target page, context or browser has been closed');
const cod = (code) => Object.assign(new Error(code), { code });
const MOD = { sesion: 'unica' };

test('se cierra el navegador: vuelve a entrar y no pierde ninguna', async () => {
  const { io, reg } = banco({ falla: (n) => (n === 2 ? cerrado() : null) });
  const r = await recorrer(io, MOD, OBJ);
  assert.deepEqual(r.resultados.map(x => x.empresa + x.estado), ['A', 'B', 'C', 'D'].map(e => e + 'sin_prestamos'));
  assert.equal(reg.ingresos, 2); assert.equal(reg.avances, 4);
});
test('sesion anterior abierta: espera una vez y sigue', async () => {
  const { io, reg } = banco({ falla: (n) => (n === 2 ? cerrado() : null), ingreso: (i) => (i === 2 ? cod('sesion_activa') : null) });
  const r = await recorrer(io, MOD, OBJ);
  assert.equal(reg.ingresos, 3); assert.ok(reg.esperas[0] > 600000);
  assert.ok(r.resultados.every(x => x.estado === 'sin_prestamos'));
});
test('clave rechazada al reingresar: no insiste y conserva lo leido', async () => {
  const { io, reg } = banco({ falla: (n) => (n === 2 ? cerrado() : null), ingreso: (i) => (i === 2 ? cod('credenciales_invalidas') : null) });
  const r = await recorrer(io, MOD, OBJ);
  assert.equal(reg.ingresos, 2);
  assert.deepEqual(r.resultados.map(x => x.estado), ['sin_prestamos', 'no_leida', 'no_leida', 'no_leida']);
});
test('se corta siempre: frena en el maximo de reingresos', async () => {
  const { io, reg } = banco({ falla: () => cerrado() });
  const r = await recorrer(io, MOD, OBJ);
  assert.equal(reg.ingresos, 3); assert.equal(r.error.code, 'navegador_cerrado');
  assert.equal(r.resultados.length, 4);
});
test('el banco pierde la pantalla: lo trata como corte, no como error de cada empresa', async () => {
  let caida = false;
  const { io, reg } = banco({ falla: (n) => { caida = n === 2; return caida ? new Error('no encuentro el boton SALIR') : null; } });
  const r = await recorrer(io, { ...MOD, viva: async () => !caida }, OBJ);
  assert.equal(reg.ingresos, 2);
  assert.ok(r.resultados.every(x => x.estado === 'sin_prestamos'));
});
test('error de una sola empresa: sigue con la proxima sin reingresar', async () => {
  const { io, reg } = banco({ falla: (_n, e) => (e === 'B' ? cod('empresa_equivocada') : null) });
  const r = await recorrer(io, MOD, OBJ);
  assert.equal(reg.ingresos, 1);
  assert.deepEqual(r.resultados.map(x => x.estado), ['sin_prestamos', 'no_leida', 'sin_prestamos', 'sin_prestamos']);
});
test('Galicia: plan desde el JSON del banco, con capital, interes e IVA', () => {
  const g = require('../lib/prestamos/galicia');
  const q = (n, f, st, xs) => ({ installment_number: n, end_of_term: `${f}T00:00:00.000-03`, status_of_instalment: st, is_partial_payment: false,
    total_intallments_amount: { value: xs.reduce((t, x) => t + x[1], 0) }, installment_amounts: { installment_amount: xs.map(([description, value]) => ({ description, amount_currency: { value } })) } });
  const p = g.planDe([q(2, '2026-12-21', '02', [['AMORTIZACION', 100], ['INTERES NOMINAL', 10], ['IVA INTERES NOMINAL', 1.05], ['IVAP INTERES NOMINAL', 0.15]]),
    q(1, '2026-11-19', '00', [['INTERES NOMINAL', 10]])]);
  assert.deepEqual(p.filas[0], ['1', '19/11/2026', '$ 10,00', '$ 0,00', '$ 10,00', '$ 0,00', '$ 0,00', 'Pagada']);
  assert.deepEqual(p.filas[1].slice(2), ['$ 111,20', '$ 100,00', '$ 10,00', '$ 1,05', '$ 0,15', 'Vence el 21/12/2026']);
  assert.deepEqual(c.analizar(p, { hoy: '2026-12-01', adeudado: 100, cuotasBanco: 2 }).avisos, []);
  assert.ok(g.esLaMisma('SOY EJEM...COMANDITA SIMPLE', 'Soy Ejemplo Uno Sociedad En Comandita Simple'));
  assert.ok(g.esLaMisma('SOY EJEMPLO 7 S. C. S.', 'Soy Ejemplo 7 S. C. S.'));
  assert.ok(!g.esLaMisma('SOY EJEMPLO 7 S. C. S.', 'Soy Ejemplo 8 S. C. S.'));
});
test('saldo al cierre con los pagos del banco, sin plan de cuotas', () => {
  const s = [{ fecha: '2026-09-10', saldo: 100 }, { fecha: '2026-10-10', pagado: 30, saldo: 80 }, { fecha: '2026-12-01', pagado: 30, saldo: 59 }];
  assert.equal(c.saldosAlCierre(s, '2026-11-30').capital, 80);
  assert.equal(c.saldosAlCierre(s, '2026-11-30').cuotas[0].capital, 20);
  assert.equal(c.saldosAlCierre(s, '2026-12-31').capital, 59);
  assert.equal(c.saldosAlCierre(s, '2026-08-31'), null);
});

// Excel en formato Macro: datos inventados.
test('cuadro-marcha-excel.py: calcula el plan que el banco no muestra y controla el capital', (t) => {
  const fs = require('fs'), os = require('os'), path = require('path');
  const { spawnSync } = require('child_process');
  if (spawnSync('python3', ['-c', 'import openpyxl']).status !== 0) return t.skip('sin openpyxl');
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'marcha-'));
  const r = (n) => Math.round(n * 100) / 100;
  const i = 36 / 1200, P = 1200000, A = r(P * i / (1 - (1 + i) ** -12));
  const saldos = [{ fecha: '2026-01-10', saldo: P }];
  for (const f of ['2026-02-10', '2026-03-10', '2026-04-10']) {
    const s = saldos[saldos.length - 1].saldo, it = r(s * i);
    saldos.push({ fecha: f, pagado: r(A + it * 0.2), saldo: r(s - (A - it)) });
  }
  const ultimo = saldos[saldos.length - 1].saldo;
  const correr = (adeudado) => {
    fs.writeFileSync(path.join(dir, 'cuadro-marcha-2026-04-11.json'), JSON.stringify({ fecha: '2026-04-11', resultados: [{ banco: 'BBVA', empresas: [
      { sociedad: 'Prueba (30000000007)', cuit: '30000000007', estado: 'con_prestamos', leida_el: '2026-04-11',
        prestamos: [{ id: '1', saldos, datos: { importe: '$ 1.200.000,00', fecha_otorgamiento: '10/01/2026', capital_adeudado: adeudado } }] }] }] }));
    const x = spawnSync('python3', [path.join(__dirname, '..', 'scripts', 'cuadro-marcha-excel.py'), '--cierre=2026-03-31', `--carpeta=${dir}`], { encoding: 'utf8' });
    return { status: x.status, ...JSON.parse(x.stdout) };
  };
  const bien = correr(ultimo);
  assert.equal(bien.status, 0);
  assert.equal(bien.cuotas, 12);
  assert.equal(bien.capital_cierre, saldos[2].saldo);
  assert.equal(correr(ultimo - 500).status, 1);   // el banco dice otro capital
  assert.equal(fs.readdirSync(dir).filter(f => f.endsWith('.xlsx')).length, 2);   // no pisa
  fs.rmSync(dir, { recursive: true, force: true });
});

test('Galicia: finalizados solo dice "ninguno" si el banco lo dijo', () => {
  const { interpretarFinalizados: f } = require('../lib/prestamos/galicia');
  assert.equal(f([], 'Todavía no tenés préstamos finalizados').estado, 'ninguno');
  assert.equal(f([], 'Estamos cargando los préstamos finalizados').estado, 'sin_leer');
  assert.equal(f({}, 'otra cosa').estado, 'sin_leer');
  assert.equal(f([{ loanId: 1 }], '').estado, 'hay');
});

test('terminados: los bancos que no los muestran lo dicen, sin darlos por inexistentes', () => {
  const { MODULOS } = require('../lib/prestamos');
  for (const b of ['MACRO', 'NACION', 'PROVINCIA']) { assert.ok(MODULOS[b].sinTerminados); assert.ok(!MODULOS[b].finalizados); }
  assert.ok(!MODULOS.PATAGONIA.sinTerminados);   // sin relevar: sigue en 'sin_leer'
  assert.ok(MODULOS.GALICIA.finalizados);
});
