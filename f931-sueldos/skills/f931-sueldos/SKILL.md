---
name: f931-sueldos
description: "Completa el cuadro de sueldos de una sociedad (AAAA00-Sueldos-<Sociedad>.xlsx, en 02-Sueldos y F.931/AAAA de la unidad compartida) con los F.931 en PDF de la misma carpeta (AAAAMM-F931-DDJJ-<Sociedad>.pdf): 301, 302, 351, 352, 312 L.R.T., empleados en nomina, Remun. con ART y 028 Seguro Colectivo de Vida, filas 9 a 20 para enero a diciembre. Las contribuciones 351/352 van SIN restar retenciones (Subtotal contribuciones) y el 312 es el L.R.T. total a pagar de la seccion VI. Usar SIEMPRE que pidan \"completa los sueldos de [sociedad] periodos ...\", \"cuadro de sueldos\", \"cargá los 931 en el Excel\", \"F.931\", \"aportes y contribuciones\", \"empleados en nomina\", \"seguro colectivo de vida\" o \"avanza con [sociedad]\" en una tanda de carga de 931. Incluye las rectificativas con la seccion VIII en cero. No confundir con f931-descarga-arca (baja los PDF de ARCA): si faltan los PDF, primero esa."
---

# F.931 → cuadro de sueldos

Vuelca en el cuadro de sueldos de la sociedad los datos de cada F.931 del período. Todo está
en la unidad compartida, en la carpeta de la sociedad:

```
G:\Unidades compartidas\BVA - Sociedades Farmaceuticas\<n> - <Sociedad> - <CUIT>\02-Sueldos y F.931\<AAAA>\
    202600-Sueldos-<Sociedad>.xlsx
    202601-F931-DDJJ-<Sociedad>.pdf ... 202612-F931-DDJJ-<Sociedad>.pdf
```

Los nombres que dicta el equipo se abrevian (sin el prefijo de la sociedad):
buscá la carpeta que coincide y, si hay más de una, preguntá antes de cargar.

## Cómo correrlo

```bash
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python scripts/f931-sueldos.py --carpeta="<...>/02-Sueldos y F.931/2026" --desde=202601 --hasta=202610
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python scripts/f931-sueldos.py --carpeta="<...>" --periodos=202609,202610
cd "${CLAUDE_PLUGIN_ROOT:-.}" && python scripts/f931-sueldos.py --carpeta="<...>" --periodos=202609 --solo-leer
```

En Mac es `python3`.

| Argumento | Para qué |
|---|---|
| `--carpeta` | Carpeta `02-Sueldos y F.931/AAAA` de la sociedad (PDFs y cuadro). |
| `--periodos` o `--desde` / `--hasta` | `AAAAMM` (o `MM/AAAA`). Sin nada, carga todos los F931 de la carpeta. |
| `--excel` | El cuadro, si en la carpeta hay más de un `*Sueldos*.xlsx`. |
| `--solo-leer` | Muestra la tabla y las observaciones sin tocar el Excel. |
| `--reemplazar` | Pisa filas que ya tienen datos (por defecto las saltea y avisa). |

El Excel tiene que estar **cerrado**. El script solo escribe C, D, E, F, G, I, J y K de la fila
del mes, que busca por la fecha de la columna B: sirve para cuadros por año calendario (enero en la
fila 9) y por ejercicio (por ejemplo 12/2025 a 11/2026, con diciembre en la fila 9; los PDF de
diciembre están en la carpeta 2025, así que se corre una vez por carpeta). Si el cuadro no está en la
carpeta del año, lo busca en `02-Sueldos y F.931`; las fórmulas (H TOTAL, L FINAL, totales y cuadro de abajo) no se tocan.
Controla que el período del PDF coincida con el del nombre y que la fila sea de ese mes, y
avisa si el CUIT del F931 no es el de la celda F3.

## Mapeo y de dónde sale cada dato

| Col | Dato | De dónde |
|---|---|---|
| C | 301 Aportes SS | Sección VIII |
| D | 302 Aportes OS | Sección VIII |
| E | 351 Contribuciones SS | **Subtotal contribuciones S.S.** (sección I) — sin restar retenciones |
| F | 352 Contribuciones OS | **Subtotal contribuciones O.S.** (sección II) — sin restar retenciones |
| G | 312 L.R.T. | **L.R.T. total a pagar** (sección VI) |
| I | Empleados en nómina | Encabezado |
| J | Remuneraciones 9 | Remun. con ART (sección VI) |
| K | 028 Seguro de vida / Gastos | Sección VIII |

**Retenciones.** A veces las contribuciones SS y OS traen retenciones que las disminuyen
("Retenciones S.S." / "Retenciones O.S."): en ese caso la sección VIII y "Contribuciones ... a
pagar" vienen netas. El cuadro lleva la contribución completa, así que va el **Subtotal**.

**L.R.T.** El 312 de la sección VIII puede venir menor que el total a pagar (ej. una sociedad
en 02/2026: VIII 183.004,77 vs total a pagar 258.340,83, sin retenciones). Se carga
el **total a pagar** de la sección VI.

**Rectificativas con la sección VIII en cero.** No generan ingreso, solo corrigen. 301/302 =
a3 a pagar (secciones I y II), 351/352 = Subtotal contribuciones, 312 = L.R.T. total a pagar,
028 = S.C.V.O. a Pagar. El estado original/rectificativa se revisa **mes por mes**.

## Qué reportar

El script lista por mes lo cargado y marca con `!` lo que un revisor tiene que ver. En la
respuesta, sin que haga falta abrir el archivo:

- Tabla de los meses cargados y la confirmación de que el CUIT coincide.
- **Retenciones** por mes (SS y OS) y que se cargó el subtotal.
- **312 distinto** entre la sección VIII y el total a pagar.
- **Nómina**: cambios de dotación y el mes ("26 de abril a octubre, 27 antes").
- **028** por tramo: la prima cambia con la dotación y algunos meses llevan $12,00 de Costo de
  Emisión (no es error de carga).
- **Rectificativas** y de qué secciones salieron los datos.
- **Meses faltantes**: si no está el PDF, la fila queda en blanco; no se inventa ni se arrastra.
- Filas que ya tenían datos y no se tocaron.
