// prestamos/cierre.js — cuentas sobre el plan de cuotas, sin navegador.
//
// Un plan es { encabezado: [...], filas: [[...]] } tal como lo muestra el banco
// (Macro: Num. de cuota | Vencimiento | Total a pagar | Capital | ... | Estado).

const num = (v) => {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).replace(/[^\d,.-]/g, '');
  if (!/\d/.test(s)) return null;
  return Number(s.replace(/\./g, '').replace(',', '.'));
};
const r2 = (n) => Math.round(n * 100) / 100;
const pesos = (n) => Number(n).toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const iso = (v) => {
  const m = String(v || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4}|\d{2})\b/);
  return m ? `${m[3].length === 2 ? '20' + m[3] : m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : null;
};
const ddmm = (f) => (f ? f.split('-').reverse().join('/') : '');

// Filas del plan como objetos. Lanza si falta una columna necesaria.
function cuotasDe(plan) {
  const col = (rx) => plan.encabezado.findIndex(c => rx.test(String(c).trim()));
  const c = { n: col(/^num/i), vence: col(/^vencimiento/i), total: col(/^total/i), capital: col(/^capital$/i),
    otro: col(/^otro capital/i), interes: col(/^inter[eé]s/i), estado: col(/^estado/i) };
  for (const k of ['n', 'vence', 'total', 'capital', 'interes', 'estado']) {
    if (c[k] < 0) throw new Error(`el plan de cuotas no trae la columna "${k}"`);
  }
  return plan.filas.map(f => ({
    n: Number(f[c.n]), vence: iso(f[c.vence]), total: num(f[c.total]),
    capital: r2((num(f[c.capital]) || 0) + (c.otro >= 0 ? num(f[c.otro]) || 0 : 0)),
    interes: num(f[c.interes]), estado: String(f[c.estado] || '').trim(),
    pagada: /^pagad/i.test(String(f[c.estado] || '').trim()),
  }));
}

// Datos que se deducen del plan + avisos (cuotas vencidas, plan incompleto).
//   hoy: AAAA-MM-DD · adeudado: capital adeudado que informa el banco (opcional)
function analizar(plan, { hoy, adeudado, proxima, cuotasBanco } = {}) {
  const cs = cuotasDe(plan);
  const avisos = [];
  const pend = cs.filter(c => !c.pagada);
  const vencidas = pend.filter(c => /^vencida/i.test(c.estado) || (hoy && c.vence && c.vence < hoy));
  for (const v of vencidas) {
    const resto = proxima != null && v === vencidas[0] && proxima < v.total ? ` (falta pagar $ ${pesos(proxima)})` : '';
    avisos.push(`CUOTA VENCIDA: la ${v.n} venció el ${ddmm(v.vence)} y figura impaga${resto}`);
  }
  const faltan = cs.filter((c, i) => c.n !== i + 1);
  if (faltan.length || (cuotasBanco && cuotasBanco !== cs.length)) {
    avisos.push(`PLAN INCOMPLETO: se leyeron ${cs.length} cuotas${cuotasBanco ? ` de ${cuotasBanco}` : ''}`);
  }
  const capitalPendiente = r2(pend.reduce((s, c) => s + c.capital, 0));
  if (adeudado != null && !vencidas.length && Math.abs(capitalPendiente - adeudado) > 1) {
    avisos.push(`NO CIERRA: el capital pendiente del plan ($ ${pesos(capitalPendiente)}) no es el capital adeudado del banco ($ ${pesos(adeudado)})`);
  }
  return { importe: r2(cs.reduce((s, c) => s + c.capital, 0)), capital_pendiente: capitalPendiente,
    cuotas_vencidas: vencidas.length, avisos };
}

// Capital e intereses a una fecha de cierre.
//   pagos: debitos de ese prestamo en los extractos [{ fecha, importe }] (positivos)
//   extractosHasta: ultimo dia cubierto por extractos (AAAA-MM-DD) o null
// Cuota pagada al cierre = vencida hasta el cierre y "Pagada" en el banco. Como el
// plan no dice CUANDO se pago, se controla contra los debitos del extracto.
function alCierre(plan, { cierre, hoy, pagos = null, extractosHasta = null }) {
  const cs = cuotasDe(plan);
  const avisos = [];
  let provisorio = false;
  if (hoy && hoy < cierre) { avisos.push(`El cierre (${ddmm(cierre)}) todavía no llegó: pueden pagarse más cuotas`); provisorio = true; }
  const pagadas = cs.filter(c => c.pagada && c.vence <= cierre);
  const anticipadas = cs.filter(c => c.pagada && c.vence > cierre && (!hoy || c.vence > hoy));
  if (anticipadas.length) { avisos.push(`Cuotas pagadas antes de vencer (${anticipadas.map(c => c.n).join(', ')}): ver en qué fecha`); provisorio = true; }
  const impagas = cs.filter(c => !c.pagada && c.vence <= cierre);
  if (impagas.length) avisos.push(`Cuotas vencidas e impagas al cierre: ${impagas.map(c => c.n).join(', ')}`);

  const hasta = (pagos || []).filter(p => p.fecha <= cierre).sort((a, b) => (a.fecha < b.fecha ? -1 : 1));
  const cubierto = extractosHasta && extractosHasta >= cierre;
  if (pagadas.length && !cubierto) avisos.push('Sin extracto hasta el cierre: no se controló la fecha de pago de las cuotas');
  else if (pagadas.length) {
    const dif = r2(pagadas.reduce((s, c) => s + c.total, 0) - hasta.reduce((s, p) => s + p.importe, 0));
    if (Math.abs(dif) > 1) {
      provisorio = true;
      avisos.push(dif > 0
        ? `El extracto muestra $ ${pesos(dif)} menos que las cuotas pagadas: al cierre podía quedar ese resto impago`
        : `El extracto muestra $ ${pesos(-dif)} más que las cuotas pagadas: revisar los débitos`);
    }
  }
  // Fecha de pago: el dia en que los debitos acumulados completan cada cuota.
  let acumCuotas = 0, saldo = r2(cs.reduce((s, c) => s + c.capital, 0));
  const cuotas = pagadas.map(c => {
    acumCuotas += c.total;
    let acum = 0, fecha = null;
    for (const p of hasta) { acum += p.importe; if (acum >= acumCuotas - 1) { fecha = p.fecha; break; } }
    const exacta = !!fecha;
    if (!fecha && hasta.length) fecha = [...hasta].reverse().find(p => p.fecha >= c.vence)?.fecha || null;
    saldo = r2(saldo - c.capital);
    return { n: c.n, fecha: fecha || c.vence, pagado: c.total, capital: c.capital, interes: c.interes, saldo,
      obs: exacta ? 'Plan de cuotas del banco; fecha según extracto'
        : fecha ? 'Plan de cuotas del banco; el extracto muestra un pago parcial' : 'Plan de cuotas del banco; fecha = vencimiento' };
  });
  return { capital: saldo, pagas: `${pagadas.length} de ${cs.length}`, cuotas, provisorio, avisos };
}

// Capital al cierre desde el saldo que deja cada pago, sin plan de cuotas.
//   saldos: [{ fecha, pagado, saldo, interes? }]; el primero es el alta (saldo = importe otorgado)
function saldosAlCierre(saldos, cierre) {
  const orden = [...saldos].sort((a, b) => (a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0)).filter(x => x.fecha <= cierre);
  if (!orden.length) return null;   // otorgado despues del cierre
  const cuotas = orden.slice(1).map((x, i) => ({ fecha: x.fecha, pagado: x.pagado, capital: r2(orden[i].saldo - x.saldo),
    interes: x.interes == null ? null : x.interes, saldo: x.saldo, obs: x.interes == null ? 'Según el banco; interés e impuestos sin separar' : 'Según el banco' }));
  return { capital: orden[orden.length - 1].saldo, cuotas };
}

module.exports = { saldosAlCierre, num, iso, ddmm, pesos, r2, cuotasDe, analizar, alCierre };
