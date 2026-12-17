// prestamos/recorrido.js — recorre las empresas de un banco y se recupera si se
// corta: no pierde lo ya leido, vuelve a entrar y sigue desde la misma empresa.
//
// Estados por empresa:
//   con_prestamos | sin_prestamos | incompleta (hay prestamos y algo no se pudo bajar)
//   | no_leida (no se sabe si tiene) | no_figura (no esta entre las empresas del banco)
//   | leida_antes lo pone cuadro-marcha.js con --pendientes.

const CERRADO = /has been closed|browser has disconnected|Target closed|Target crashed|Page crashed|Navigation failed because page/i;
const SIN_RED = /ERR_(INTERNET_DISCONNECTED|NETWORK_CHANGED|NAME_NOT_RESOLVED|CONNECTION_|ADDRESS_UNREACHABLE)/;
const SESION = /sesi[oó]n[^\n]{0,60}(expir|venc|finaliz|caduc)/i;

// Errores de ingreso que NUNCA se reintentan (el banco bloquea el usuario).
const SIN_REINTENTO = new Set(['credenciales_invalidas', 'bloqueado', 'clave_vencida', 'segundo_factor', 'captcha',
  'sin_credenciales', 'antibots', 'login_sin_confirmar']);

// mod.viva(page): false si la pantalla ya no es la del banco con sesion (opcional por banco).
async function motivoDeCorte(page, e, mod = {}) {
  if (page.isClosed() || CERRADO.test(e.message)) return 'navegador_cerrado';
  if (SIN_RED.test(e.message) || /^chrome-error:/.test(page.url())) return 'sin_conexion';
  if (SESION.test(await page.innerText('body').catch(() => ''))) return 'sesion_vencida';
  if (mod.viva && !(await mod.viva(page).catch(() => false))) return 'pantalla_perdida';
  return null;
}

// io: {
//   entrar()                 -> { context, page } (abre navegador si hace falta y se loguea)
//   cerrar(ctx, mod)         cierra sesion y contexto, sin lanzar
//   procesar(page, obj)      -> resultado de la empresa (con estado)
//   fallo(page, obj, e)      -> resultado no_leida
//   avance(resultado)        se llama despues de cada empresa (guardado incremental)
//   esperar(ms), log(texto)
// }
async function recorrer(io, mod, objetivoDe, { maxReingresos = 2, esperaSesion = 630000, esperaRed = 60000 } = {}) {
  let ctx = await io.entrar();
  const res = [];
  let objetivo = [], error = null, reingresos = 0;
  try {
    objetivo = await objetivoDe(ctx.page);
    for (let i = 0; i < objetivo.length; i++) {
      const obj = objetivo[i];
      io.log(`[${i + 1}/${objetivo.length}] ${obj.empresa}${obj.soc ? ` → ${obj.soc.nombre}` : ' → (sin sociedad)'}`);
      let r = null;
      while (!r) {
        let reintentar = null;
        try {
          if (mod.sesion === 'por_empresa' && i > 0 && !ctx.recien) {
            await io.cerrar(ctx, mod);
            ctx = await io.entrar();
          }
          r = await io.procesar(ctx.page, obj);
        } catch (e) {
          if (SIN_REINTENTO.has(e.code)) { r = await io.fallo(ctx.page, obj, e); error = e; break; }
          const corte = await motivoDeCorte(ctx.page, e, mod);
          if (!corte) { r = await io.fallo(ctx.page, obj, e); break; }
          if (reingresos >= maxReingresos) {
            error = Object.assign(new Error(`Se cortó ${reingresos + 1} veces (${corte}): quedan ${objetivo.length - i} empresas sin leer.`), { code: corte });
            r = await io.fallo(ctx.page, obj, error); break;
          }
          reingresos++;
          reintentar = corte;
        }
        if (reintentar) {
          io.log(`  se cortó (${reintentar}): vuelvo a entrar y sigo desde esta empresa (${reingresos}/${maxReingresos})`);
          await io.cerrar(ctx, mod);
          if (reintentar === 'sin_conexion') await io.esperar(esperaRed);
          try { ctx = await io.entrar(); }
          catch (e) {
            let err = e;
            if (e.code === 'sesion_activa') {
              // La sesion cortada quedo abierta en el banco: hay que dejarla vencer. Un solo intento mas.
              io.log(`  el banco todavía tiene abierta la sesión anterior: espero ${Math.round(esperaSesion / 60000)} minutos`);
              await io.esperar(esperaSesion);
              try { ctx = await io.entrar(); err = null; } catch (e2) { err = e2; }
            }
            if (err) { error = err; r = await io.fallo(ctx.page, obj, err); }
          }
          if (ctx) ctx.recien = !error;
        }
      }
      ctx.recien = false;
      res.push(r);
      io.avance(r, objetivo);
      if (error) {
        for (const o of objetivo.slice(i + 1)) { const f = await io.fallo(null, o, error); res.push(f); io.avance(f, objetivo); }
        break;
      }
    }
  } finally { await io.cerrar(ctx, mod); }
  return { resultados: res, objetivo, error, reingresos };
}

module.exports = { recorrer, motivoDeCorte, SIN_REINTENTO };
