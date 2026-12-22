---
name: fci-cuadro-banco
description: Arma el cuadro mensual de los fondos comunes de inversión (FCI) de una sociedad del Estudio BVA SOLO desde los resúmenes de inversiones del banco — extracto de la cuenta de inversiones de Galicia, resumen de cuenta custodia de BBVA y reporte global de Comafi Fondos — con saldo inicial, compras, rescates, rendimiento, saldo final y cuotapartes por mes, la hoja Cuotapartes (movimiento mensual en cantidades y composición al cierre a valor de compra, PEPS, para el ajuste por inflación impositivo), controles de cuotapartes y una columna de control contra SOY (DRIVE - FCI). Usar SIEMPRE que pidan "el cuadro de FCI de [sociedad]", "rendimiento de los fondos comunes", "FCI del ejercicio desde el banco", "cuánto rindieron los FCI" o el FCI para el Balance. Antes hay que tener bajados los resúmenes con inversiones-galicia e inversiones-bbva.
---

# Cuadro FCI desde el banco

```bash
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python3 scripts/fci/fci_banco.py --cuit <CUIT> --desde AAAAMM --hasta AAAAMM [--salida archivo.xlsx]
```

Por defecto guarda en `[Sociedad]/03-Bancos y Conciliaciones/FCI/AAAAMM-AAAAMM - Cuadro FCI banco - [SOCIEDAD].xlsx`
(hojas Cuadro FCI, Cuotapartes, Operaciones, Controles y VCP), en la misma carpeta FCI donde están los resúmenes. Requiere `python3` con `openpyxl` y `pdfplumber`
(`pip install openpyxl pdfplumber`) y `curl`.

## Fuente (regla del estudio, 03/12/2026)

El FCI sale **solo** del resumen de inversiones del banco, **nunca** del extracto de la cuenta corriente:

| Banco | Documento | Dónde lo busca | Cómo se baja |
|---|---|---|---|
| Galicia | Extracto de inversiones (Cuentas → Resúmenes y extractos → Inversiones) | `03-Bancos y Conciliaciones/FCI/GALICIA/AAAA/*.pdf` | skill `inversiones-galicia` |
| BBVA | Resumen de cuenta custodia (Inversiones → Cuenta custodia → Resúmenes) | `03-Bancos y Conciliaciones/FCI/BBVA/AAAA/*.pdf` | skill `inversiones-bbva` |
| Comafi | Reporte global de Comafi Fondos | `03-Bancos y Conciliaciones/FCI/COMAFI/AAAA/*.pdf` | a mano, ver abajo |

- Si falta el resumen de inversiones de un banco, ese banco queda **SIN DATOS** y la hoja de notas avisa
  (si la cuenta corriente muestra operaciones de FCI, lo dice para que se baje el resumen).
- DRIVE - FCI (información que manda SOY) es solo **control**: columnas "SOY (control)" y diferencia.
  Lo lee `scripts/fci/fci_rendimiento.py`.
- El valor cuota parte sale del resumen; CAFCI (api.argentinadatos.com) solo se usa para valuar un mes
  que el resumen no cotiza, y queda indicado como provisorio.

## Comafi (desde 0.9.0)

No hay script de descarga: el ingreso pide captcha y lo hace la persona en su Chrome.

1. Elegir la sociedad en "Empresa actual" (nunca tocar "Empresa principal").
2. Inversiones → Fondos Comunes de Inversión → Ingresar → Operaciones → Generar reporte → Reporte global.
3. Pedir desde el mes del cierre anterior, para que entre el saldo inicial, hasta el último mes. Es un solo PDF con todas las operaciones.
4. Guardarlo en `FCI/COMAFI/AAAA/` como `<sociedad>_comafi_inversiones_<cuenta>_AAAA-MM_a_AAAA-MM.pdf`.

- El CUIT impreso en el reporte es el del banco: identificar la sociedad por el nombre y el número de cuenta.
- "Saldos al cierre" muestra la última tenencia aunque después se haya rescatado todo: el cuadro no la usa y arma la tenencia con las cuotapartes de cada operación.
- Controlar que el año "Desde" haya quedado bien escrito: el campo pierde teclas.
- Si el generador queda en cola más de un minuto, volver a entrar a Fondos desde el menú y pedirlo de nuevo.
- Si no hay reporte, o si el reporte termina antes del período pedido y todavía hay saldo, la hoja de notas lo avisa.
- **Saldo al cierre en el Balance:** `armar-balance` toma de este cuadro el rendimiento total, con Comafi incluido, pero lee el saldo al cierre solo de Galicia y BBVA. Si queda saldo en Comafi al cierre, hay que cargarlo a mano.

## Hoja Cuotapartes

Pedida en la reunión del 03/12/2026. Es informativa: el Balance no la lee.
- **Movimiento de cuotapartes** por fondo y mes: al inicio, suscriptas, rescatadas, ajuste a la tenencia del banco (amarillo si no es 0) y al cierre, con control contra la columna *Cuotapartes al cierre* del Cuadro FCI.
- **Composición al cierre (PEPS)**: las cuotapartes que quedan al último mes, por fecha de suscripción, con VCP de compra y **costo de origen**, al lado del VCP y el valor al cierre y la diferencia. Sirve para el ajuste por inflación impositivo (inversiones al cierre a costo de origen). Control: total de cuotapartes y valor al cierre = Cuadro FCI.

## Controles

- Cuotapartes por mes y fondo: cuotas del mes anterior + movimientos − posición del resumen = 0.
- 0 errores de fórmula; saldo inicial + compras − rescates + rendimiento = saldo final.
- Conviene pedir desde el mes de cierre anterior al ejercicio: su posición es el saldo inicial.
