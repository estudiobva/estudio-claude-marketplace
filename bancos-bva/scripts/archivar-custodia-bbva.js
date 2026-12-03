#!/usr/bin/env node
/**
 * archivar-custodia-bbva.js — archiva los resumenes de CUENTA CUSTODIA de BBVA (fondos FBA) que bajo
 * navegador/bbva-custodia-bajar.js en Descargas (bbva-custodia_[CUIT]_[cuenta]_[AAAA-MM].pdf).
 *
 *   node scripts/archivar-custodia-bbva.js --unidad
 *   node scripts/archivar-custodia-bbva.js --cuit=<CUIT> --unidad
 *
 * Flujo completo de BBVA (el banco bloquea el ingreso automatizado, asi que no es un script oculto):
 *   1. La persona entra a BBVA net cash en su Chrome → Inversiones → Cuenta custodia → Resúmenes.
 *   2. Claude (Claude in Chrome) corre navegador/bbva-custodia-capturar.js en esa pestaña: elige la empresa
 *      por CUIT, abre cada cuenta custodia y junta la direccion de docuprint de cada mes.
 *   3. Claude corre navegador/bbva-custodia-bajar.js en una pestaña de bbva.docuprint.com: baja los PDF a Descargas
 *      (Chrome tiene que permitir descargas multiples para bbva.docuprint.com).
 *   4. Este script los mueve a la carpeta de la sociedad.
 *
 * Argumentos:
 *   --cuit        Solo esa(s) sociedad(es) (separadas por coma). Sin --cuit, todo lo que haya en Descargas.
 *   --origen      Carpeta donde buscar (default ~/Downloads).
 *   --unidad      Archiva en [Sociedad]/03-Bancos y Conciliaciones/BBVA/Inversiones/[AAAA]/.
 *                 Sin --unidad: ~/Documents/BVA-salidas/extractos/[Sociedad]/BBVA/Inversiones/[AAAA]/.
 *   --dejar       No borra de Descargas lo archivado (por defecto se mueve).
 *
 * Nombre: [sociedad]_bbva_custodia_[cuenta]_[AAAA-MM].pdf. Nunca pisa: mismo contenido = ya estaba;
 * otro contenido con el mismo nombre = _2. Solo archiva archivos que empiezan con %PDF.
 * El CUIT sale del nombre que le puso bbva-custodia-bajar.js (la empresa se eligio por CUIT en el banco).
 */

const fs = require('fs');
const os = require('os');
const path = require('path');
const { parseArgs, fail } = require('../lib/args');
const ex = require('../lib/extractos');

const args = parseArgs();
const UNIDAD = 'unidad' in args;
const DEJAR = 'dejar' in args;
const ORIGEN = args.origen || path.join(os.homedir(), 'Downloads');
const RX = /^bbva-custodia_(\d{11})_(\d+)_(\d{4})-(\d{2})(?: \(\d+\))?\.pdf$/;
const log = (m) => process.stderr.write(`[archivar-custodia-bbva] ${m}\n`);

const soloCuits = String(args.cuit || '').split(/[,;\s]+/).map((c) => c.replace(/\D/g, '')).filter(Boolean);
const archivos = fs.readdirSync(ORIGEN).filter((f) => RX.test(f))
  .filter((f) => !soloCuits.length || soloCuits.includes(f.match(RX)[1]))
  .sort();
if (!archivos.length) fail(`No hay archivos bbva-custodia_*.pdf en ${ORIGEN}${soloCuits.length ? ` para ${soloCuits.join(', ')}` : ''}.`);

const porCuit = {};
for (const f of archivos) (porCuit[f.match(RX)[1]] = porCuit[f.match(RX)[1]] || []).push(f);

const resultados = [];
for (const [cuit, lista] of Object.entries(porCuit)) {
  const r = { cuit, guardados: [], ya_estaban: [], errores: [] };
  try {
    const soc = ex.sociedad({ cuit });
    r.sociedad = soc.nombre;
    let dirBanco;
    if (UNIDAD) {
      const c = ex.carpetaBanco(soc, 'BBVA');
      if (c.candidatas) throw new Error(`Hay varias carpetas de BBVA: ${c.candidatas.join(' | ')}.`);
      dirBanco = path.join(c.dir, 'Inversiones');
    } else {
      dirBanco = path.join(ex.carpetaSalida(ex.salidaBase(args.salida), soc, 'BBVA').dir, 'Inversiones');
    }
    const base = UNIDAD ? soc.dir : ex.salidaBase(args.salida);
    for (const f of lista) {
      const [, , cuenta, anio, mes] = f.match(RX);
      const origen = path.join(ORIGEN, f);
      const nombre = `${ex.slug(soc.nombre)}_bbva_custodia_${cuenta}_${anio}-${mes}.pdf`;
      try {
        const res = ex.archivar({ origen, dirBanco, periodo: anio + mes, nombre });
        const rel = path.relative(base, res.destino);
        if (res.estado === 'guardado') { r.guardados.push(rel); log(`guardado: ${rel}`); }
        else { r.ya_estaban.push(rel); log(`ya estaba: ${rel}`); }
        if (!DEJAR) fs.rmSync(origen);
      } catch (e) { r.errores.push(`${f}: ${e.message}`); log(`ERROR ${f}: ${e.message}`); }
    }
  } catch (e) { r.errores.push(e.message); log(`ERROR ${cuit}: ${e.message}`); }
  resultados.push(r);
}
console.log(JSON.stringify({ banco: 'BBVA', documento: 'Resumen de cuenta custodia (Inversiones → Cuenta custodia → Resúmenes)',
  destino: UNIDAD ? '03-Bancos y Conciliaciones/BBVA/Inversiones/[AAAA]' : ex.salidaBase(args.salida), resultados }, null, 2));
process.exit(resultados.some((r) => r.errores.length) ? 1 : 0);
