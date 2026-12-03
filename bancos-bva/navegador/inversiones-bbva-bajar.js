// inversiones-bbva-bajar.js — corre en una pestaña de bbva.docuprint.com (la que abre BBVA al tocar un EXTRACTO;
// tiene la sesion de docuprint). Baja los PDF capturados por inversiones-bbva-capturar.js (una sociedad) o por
// inversiones-bbva-lote.js + inversiones-bbva-estado.js (varias) y los deja en Descargas como
//   inversiones-bbva_[CUIT]_[cuenta sin simbolos]_[AAAA-MM].pdf
// Chrome tiene que permitir "descargas multiples" para bbva.docuprint.com (lo habilita la persona una vez).
// Antes de pegarlo se reemplaza la linea LOTE: cada captura trae su cuit (lote) o se usa LOTE.cuit (una sociedad).
const LOTE = { cuit: '', capturas: [/* { cuit: 'CUIT', cuenta: '000-000000/0', periodo: 'AAAAMM', url: 'https://bbva.docuprint.com/link/home/download/<HEX>' } */] };

async function bajar() {
  const res = [];
  for (const c of LOTE.capturas) {
    const cuit = String(c.cuit || LOTE.cuit).replace(/\D/g, '');
    const nombre = `inversiones-bbva_${cuit}_${c.cuenta.replace(/\D/g, '')}_${c.periodo.slice(0, 4)}-${c.periodo.slice(4)}.pdf`;
    try {
      if (!/^\d{11}$/.test(cuit)) { res.push({ nombre, error: 'falta el CUIT' }); continue; }
      if (!/^https:\/\/bbva\.docuprint\.com\/link\/home\/download\/[A-F0-9]+$/i.test(c.url)) { res.push({ nombre, error: 'direccion invalida' }); continue; }
      const r = await fetch(c.url, { credentials: 'include' });
      const b = await r.blob();
      const pdf = String.fromCharCode(...new Uint8Array(await b.slice(0, 5).arrayBuffer())) === '%PDF-';
      if (!pdf) { res.push({ nombre, error: `respuesta ${r.status} sin PDF` }); continue; }
      const a = document.createElement('a');
      a.href = URL.createObjectURL(b);
      a.download = nombre;
      document.body.appendChild(a); a.click(); a.remove();
      res.push({ nombre, bytes: b.size });
      await new Promise((ok) => setTimeout(ok, 800));
    } catch (e) { res.push({ nombre, error: String(e).slice(0, 80) }); }
  }
  return { bajados: res.filter((x) => !x.error).length, errores: res.filter((x) => x.error), total: res.length };
}

await bajar();
