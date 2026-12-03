---
name: inversiones-galicia
description: Baja de Galicia Office Banking los extractos mensuales de INVERSIONES (fondos comunes FIMA) de una o varias sociedades del Estudio BVA, con login automático desde Claves_Bancos.xlsx y navegador oculto, y los archiva en la unidad. Cada PDF trae la posición de fin de mes por fondo (cuotapartes, valor cuota parte, saldo valorizado) y las suscripciones y rescates del mes. Es la fuente del banco para el rendimiento de los FCI del Balance/EERR. Usar SIEMPRE que pidan "bajar los FCI de Galicia", "extractos de inversiones de Galicia", "tenencia de fondos FIMA", "rendimiento de los FCI de [sociedad] desde el banco" o los resúmenes de inversiones de un ejercicio.
---

# Extractos de inversiones de Galicia (FCI)

```bash
cd "${CLAUDE_PLUGIN_ROOT:-.}" && node scripts/inversiones-galicia.js --cuit=<CUIT>[,<CUIT>...] --desde=AAAAMM --hasta=AAAAMM --unidad
```

| Flag | Qué hace |
|---|---|
| `--cuit` / `--nombre` | Una o varias sociedades (CUIT separados por coma). |
| `--desde` / `--hasta` | Período (AAAAMM o MM/AAAA), hasta 24 meses. Conviene incluir el mes anterior al ejercicio: su posición es el saldo inicial. |
| `--unidad` | Archiva en `[Sociedad]/03-Bancos y Conciliaciones/GALICIA/Inversiones/[AAAA]/`. Sin esto: `~/Documents/BVA-salidas/extractos/...`. |
| `--entrar-con` | Fila del bloque Galicia de Claves_Bancos.xlsx cuyo usuario (multiempresa y vigente) se usa para TODAS; cambia de empresa sin volver a loguear. Sin esto, cada sociedad entra con su fila. |
| `--reemplazar` | Vuelve a bajar los meses que ya tienen archivo (por defecto se saltean). |
| `--ver` | Navegador visible. **Solo si el usuario lo pide.** |

Recorrido (relevado el 03/12/2026): login → empresa de la sociedad (emparejada por CUIT; si no
está o hay más de una, corta y no entra a otra) → Cuentas → "Resúmenes y extractos" → solapa
**Inversiones** → Período = **año calendario completo** (con un rango parcial Galicia devuelve
menos meses) → Consultar → un PDF por mes y cuenta comitente.

Nombre: `[sociedad]_galicia_inversiones_[AAAA-MM].pdf` (con `_[comitente]` si el mes trae más
de una cuenta). Unos 35 segundos por sociedad.

- Un mes **sin** resumen en la lista = ese mes la sociedad no tuvo tenencia ni movimientos.
- Si al cierre del mes no quedó tenencia, el PDF no trae "Posicion al" (solo los movimientos).
- El banco genera el PDF de nuevo en cada descarga (no es idéntico byte a byte): por eso se
  saltea por nombre y no por contenido.

## Claves

`lib/claves-bancos.js` lee el bloque Galicia de Claves_Bancos.xlsx: **lista A–C** (nombre
completo / usuario / clave, sin encabezado, la vigente) emparejada por CUIT con el Maestro; la
lista D–F ("Sociedades / USUARIO / CONTRASEÑA") queda de respaldo. Las dos listas NO están
alineadas por fila.

## Errores

Cada sociedad que falla trae `code` y `que_hacer` y se sigue con la próxima:
`clave_vencida` y `bloqueado` los resuelve una persona en el banco; `segundo_factor`/`captcha`
= correr con `--ver`; `empresa_no_encontrada` = el usuario no ve esa empresa;
`descarga_fallida` = el banco no entregó el PDF en 3 intentos.
