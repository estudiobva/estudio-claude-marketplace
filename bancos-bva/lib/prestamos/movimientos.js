// prestamos/movimientos.js — prestamos que se ven en los extractos depurados
// (extractico-bva) de una sociedad: acreditaciones y debitos de cuota.
//
// Sirve para detectar prestamos que el home banking no muestra (pasa en BBVA) o
// de bancos que el script no lee. El extracto NO trae el saldo de la deuda.
//
// Como identifica cada banco el prestamo en el extracto:
//   BBVA       "ACRED.PRESTAMO NRO: 100-49-96-00123454" / "DEBITO CUOTA 100-96-00123454"
//              = 100-012345/4 en la pantalla de prestamos
//   SANTANDER  "0043-039101234567" (cobro) y referencia 1234567 (otorgamiento)
//   GALICIA    numero de 12 digitos · PROVINCIA "5100-330-01234567/8" = 5100-1234567/8
//   MACRO y COMAFI no dan un numero propio: van todos juntos.

const fs = require('fs');
const path = require('path');
const { readWorkbook } = require('../xlsx-min');
const { canonico } = require('../bancos');
const { r2, iso } = require('./cierre');

const ARCHIVO = /^extractos_([a-z]+)_.*depurados\.xlsx$/i;
const DIAS_SIN_DEBITO = 45;   // sin cuota en ese plazo: puede estar cancelado

function clave(banco, texto) {
  const t = String(texto || '');
  let m;
  switch (banco) {
    case 'BBVA':
      if ((m = t.match(/(\d{3})-(?:\d{2}-)?\d{2}-(\d{8})\b/))) return `${m[1]}-${Number(m[2])}`;
      if ((m = t.match(/(\d{3})-(\d{6})\/(\d)/))) return `${m[1]}-${Number(m[2] + m[3])}`;
      return null;
    case 'SANTANDER':
      m = t.match(/\b(?:0043-)?(\d{12})\b/) || t.match(/\b(\d{7})\b/);
      return m ? m[1].slice(-7) : null;
    case 'GALICIA': return (t.match(/\b(\d{12})\b/) || [])[1] || null;
    case 'PROVINCIA':
      m = t.match(/(\d{4})-(?:\d{3}-)?0*(\d{5,})\/(\d)/);
      return m ? `${m[1]}-${m[2]}/${m[3]}` : null;
    case 'MACRO': case 'COMAFI': return null;
    default: return null;
  }
}

// Numero tal como lo muestra la pantalla del banco (BBVA: 100-123454 -> 100-012345/4).
function numeroVisible(banco, k) {
  if (banco !== 'BBVA' || !k) return k;
  const [suc, n] = k.split('-'), d = n.padStart(7, '0');
  return `${suc}-${d.slice(0, 6)}/${d.slice(6)}`;
}

const fecha = (v) => {
  if (iso(v)) return iso(v);
  if (/^\d{4}-\d{2}-\d{2}/.test(String(v))) return String(v).slice(0, 10);
  const n = Number(v);   // numero de serie de Excel
  return n > 40000 && n < 60000 ? new Date(Math.round((n - 25569) * 864e5)).toISOString().slice(0, 10) : null;
};
const finDeMes = (aaaamm) => new Date(Date.UTC(+aaaamm.slice(0, 4), +aaaamm.slice(4), 0)).toISOString().slice(0, 10);

// Movimientos de prestamo de una hoja Extractos (filas crudas).
function deFilas(filas, banco) {
  const enc = (filas[0] || []).map(c => String(c).trim().toLowerCase());
  const c = Object.fromEntries(['fecha', 'descripcion', 'referencia', 'detalle', 'importe', 'saldo', 'imputacion'].map(k => [k, enc.indexOf(k)]));
  if (c.fecha < 0 || c.descripcion < 0 || c.importe < 0) throw new Error('la hoja Extractos no tiene las columnas esperadas');
  const out = [];
  for (const f of filas.slice(1)) {
    const desc = String(f[c.descripcion] || '');
    const imp = c.imputacion >= 0 ? String(f[c.imputacion] || '') : '';
    if (!/^pr[eé]stamo/i.test(imp.trim())) continue;
    if (/^liquidacion de prestamos/i.test(desc)) continue;   // gasto de otorgamiento (Provincia)
    const importe = Number(f[c.importe]);
    const d = fecha(f[c.fecha]);
    if (!d || !importe) continue;
    // Referencia y detalle cambian de lugar segun el banco: se busca el numero en toda la fila de texto.
    const texto = enc.map((k, i) => (['importe', 'saldo', 'fuente', 'fecha', 'saldo_calculado', 'dif_saldo', 'saldo_cierre_banco'].includes(k) ? '' : String(f[i] == null ? '' : f[i]))).join(' ');
    out.push({ banco, fecha: d, importe: r2(importe), descripcion: desc, clave: clave(banco, texto), saldo: c.saldo >= 0 ? String(f[c.saldo]) : '' });
  }
  return out;
}

// Lee todos los extractos depurados de la sociedad.
//   -> { movimientos, hasta: { BANCO: AAAA-MM-DD }, errores: [] }
function leer(dirSociedad) {
  const base = path.join(dirSociedad, '03-Bancos y Conciliaciones');
  const archivos = [];
  const recorrer = (d, n) => {
    for (const e of fs.readdirSync(d, { withFileTypes: true })) {
      const p = path.join(d, e.name);
      if (e.isDirectory()) { if (n < 3) recorrer(p, n + 1); }
      else if (ARCHIVO.test(e.name)) archivos.push(p);
    }
  };
  if (fs.existsSync(base)) recorrer(base, 0);
  const hasta = {}, errores = [], vistos = new Map();
  for (const p of archivos) {
    const nombre = path.basename(p);
    const banco = canonico(nombre.match(ARCHIVO)[1]);
    if (!banco) { errores.push(`${nombre}: banco desconocido`); continue; }
    try {
      const meses = (nombre.match(/_(20\d{4})(?=[_-])/g) || []).map(s => s.slice(1)).filter(m => +m.slice(4) >= 1 && +m.slice(4) <= 12).sort();
      const movs = deFilas(readWorkbook(fs.readFileSync(p)).rows('Extractos'), banco);
      if (meses.length) { const f = finDeMes(meses[meses.length - 1]); if (!hasta[banco] || f > hasta[banco]) hasta[banco] = f; }
      // El mismo movimiento puede estar en dos archivos (mensual y acumulado): se cuenta una vez.
      const cuenta = new Map();
      for (const m of movs) {
        const k = [banco, m.fecha, m.descripcion, m.clave, m.importe, m.saldo].join('|');
        const n = (cuenta.get(k) || 0) + 1; cuenta.set(k, n);
        if (!vistos.has(`${k}|${n}`)) vistos.set(`${k}|${n}`, m);
      }
    } catch (e) { errores.push(`${nombre}: ${e.message}`); }
  }
  return { movimientos: [...vistos.values()].sort((a, b) => (a.fecha < b.fecha ? -1 : 1)), hasta, errores };
}

// Agrupa por prestamo: [{ banco, clave, acreditaciones, pagos, hasta, activo }]
// clave null = el banco no da el numero (pueden ser varios prestamos juntos).
function agrupar({ movimientos, hasta }) {
  const g = new Map();
  for (const m of movimientos) {
    const k = `${m.banco}|${m.clave || ''}`;
    if (!g.has(k)) g.set(k, { banco: m.banco, clave: m.clave, acreditaciones: [], pagos: [] });
    const x = g.get(k);
    if (m.importe > 0) x.acreditaciones.push({ fecha: m.fecha, importe: m.importe });
    else x.pagos.push({ fecha: m.fecha, importe: -m.importe });
  }
  // Provincia acredita sin numero: si el banco tiene un solo prestamo, es ese.
  for (const x of [...g.values()].filter(v => !v.clave)) {
    const con = [...g.values()].filter(v => v.banco === x.banco && v.clave);
    if (con.length !== 1) continue;
    con[0].acreditaciones.push(...x.acreditaciones); con[0].pagos.push(...x.pagos);
    g.delete(`${x.banco}|`);
  }
  return [...g.values()].map(x => {
    const ult = [...x.acreditaciones, ...x.pagos].map(m => m.fecha).sort().pop();
    const fin = hasta[x.banco] || ult;
    const dias = (Date.parse(fin) - Date.parse(ult)) / 864e5;
    return { ...x, ultimo: ult, hasta: fin, activo: dias <= DIAS_SIN_DEBITO };
  });
}

// Cruza los prestamos leidos en el banco con los del extracto.
//   leidos: { BANCO: { leido: bool, prestamos: [{ id }] } }
//   -> [{ banco, prestamo, situacion, grupo, accion }]
function cruzar(grupos, leidos) {
  const out = [], usados = new Set();
  for (const [banco, l] of Object.entries(leidos)) {
    const delBanco = grupos.filter(g => g.banco === banco);
    for (const p of l.prestamos || []) {
      const k = clave(banco, p.id);
      let gr = k ? delBanco.find(g => g.clave === k) : null;
      if (!gr && !k) { const sin = delBanco.filter(g => !g.clave); if (sin.length === 1) gr = sin[0]; }
      if (gr) usados.add(gr);
      const varios = gr && !gr.clave && (l.prestamos.length > 1 || gr.acreditaciones.length > 1);
      out.push({ banco, prestamo: p.id, grupo: gr || null, compartido: !!varios,
        situacion: gr ? 'en_banco_y_extractos' : 'solo_en_banco',
        accion: varios ? 'El extracto no separa los préstamos de este banco: revisar los débitos a mano'
          : gr ? '' : 'No hay movimientos del préstamo en los extractos archivados' });
    }
  }
  for (const g of grupos) {
    if (usados.has(g)) continue;
    const l = leidos[g.banco];
    const sit = !g.activo ? 'sin_debitos_recientes' : l && l.leido ? 'el_banco_no_lo_muestra' : 'banco_sin_leer';
    out.push({ banco: g.banco, prestamo: numeroVisible(g.banco, g.clave) || '(el extracto no trae número)', grupo: g, situacion: sit,
      accion: { sin_debitos_recientes: `Último movimiento ${g.ultimo}: puede estar terminado. Buscar el detalle en el banco (finalizados o solicitudes) o pedirlo al oficial de cuenta`,
        el_banco_no_lo_muestra: 'Está en el extracto y el banco no lo lista: pedir el detalle al oficial de cuenta',
        banco_sin_leer: 'Falta leer la pantalla de préstamos de ese banco' }[sit] });
  }
  return out;
}

module.exports = { clave, numeroVisible, deFilas, leer, agrupar, cruzar };
