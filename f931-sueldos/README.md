# f931-sueldos

Completa el cuadro de sueldos de una sociedad (`AAAA00-Sueldos-<Sociedad>.xlsx`) con los
F.931 en PDF de la carpeta `02-Sueldos y F.931/AAAA` de la unidad compartida. No entra a ARCA:
si faltan los PDF, se bajan antes con `f931-descarga-arca`.

## Instalación

En las máquinas del equipo lo instala `setup-bva`. A mano:

```
/plugin install f931-sueldos --marketplace estudiobva/estudio-claude-marketplace
```

```bash
python3 -m pip install -r requirements.txt
```

## Uso

```bash
python3 scripts/f931-sueldos.py --carpeta="<...>/02-Sueldos y F.931/2026" --desde=202601 --hasta=202610
python3 scripts/f931-sueldos.py --carpeta="<...>/02-Sueldos y F.931/2026" --periodos=202609,202610
python3 scripts/f931-sueldos.py --carpeta="<...>/02-Sueldos y F.931/2026" --solo-leer
```

Escribe solo C, D, E, F, G, I, J y K de la fila del mes (enero = fila 9 ... diciembre = 20).
No pisa filas con datos salvo `--reemplazar`. El Excel tiene que estar cerrado.

## Reglas

| Col | Dato | De dónde |
|---|---|---|
| C / D | 301 / 302 Aportes SS / OS | Sección VIII |
| E / F | 351 / 352 Contribuciones SS / OS | Subtotal contribuciones (secciones I y II): **sin restar retenciones** |
| G | 312 L.R.T. | **L.R.T. total a pagar** (sección VI) |
| I | Empleados en nómina | Encabezado |
| J | Remuneraciones 9 | Remun. con ART (sección VI) |
| K | 028 Seguro Colectivo de Vida | Sección VIII |

Rectificativas con la sección VIII en cero: 301/302 = a3 a pagar y 028 = S.C.V.O. a Pagar.

Probado contra los cuadros 2026 ya cargados de Sanar 1, Sol Berazategui, Sanar 10 (enero a
octubre) y Bernal (julio a octubre): da igual al peso.
