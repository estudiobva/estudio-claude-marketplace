#!/usr/bin/env python3
"""Vuelca los F.931 (PDF) de una sociedad en su cuadro de sueldos AAAA00-Sueldos-<Sociedad>.xlsx.

Lee cada AAAAMM-F931-*.pdf de la carpeta "02-Sueldos y F.931/AAAA" y completa la fila del mes
(fila 8 + mes: enero = 9 ... diciembre = 20) de la hoja del cuadro:

  C 301 Aportes SS         D 302 Aportes OS
  E 351 Contribuciones SS  F 352 Contribuciones OS
  G 312 L.R.T.             I Empleados en nomina
  J Remun. con ART         K 028 Seguro Colectivo de Vida

Reglas del estudio:
  - 351 y 352 = "Subtotal contribuciones S.S. / O.S." (secciones I y II): SIN restar retenciones.
  - 312 = "L.R.T. total a pagar" (seccion VI), no el 312 de la seccion VIII.
  - 301, 302 y 028 = seccion VIII. Si la VIII viene toda en cero (rectificativa sin ingreso),
    301/302 = a3 a pagar y 028 = S.C.V.O. a Pagar.
No toca las columnas con formulas (H, L) ni las filas que ya tienen datos (salvo --reemplazar).
"""
import argparse
import glob
import os
import re
import sys

try:
    import pypdf
except ImportError:
    sys.exit("Falta pypdf: python -m pip install -r requirements.txt")

COLS = [("C", "301"), ("D", "302"), ("E", "351"), ("F", "352"), ("G", "312"),
        ("I", "nomina"), ("J", "rem_art"), ("K", "028")]
N = r"([\d.]+,\d\d)"


def num(s):
    return float(s.replace(".", "").replace(",", "."))


def buscar(t, pat):
    m = re.search(pat, t)
    if not m:
        raise ValueError(f"no encontre en el F931: {pat}")
    return m.group(1)


def leer_f931(ruta):
    t = "".join(p.extract_text() or "" for p in pypdf.PdfReader(ruta).pages)
    try:
        d = {
            "archivo": os.path.basename(ruta),
            "rect": buscar(t, r"Rect\. \(1/9\): (\d)"),
            "periodo": buscar(t, r"\b(\d\d/20\d\d)\b"),
            "cuit": buscar(t, r"C\.U\.I\.T\. ([\d-]+)"),
            "nomina": int(buscar(t, r"Empleados en n.mina: (\d+)")),
            "a3ss": num(buscar(t, r"a3 - Aportes S\.S\. a pagar " + N)),
            "a3os": num(buscar(t, r"a3 - Aportes O\.S\. a pagar " + N)),
            "351": num(buscar(t, r"Subtotal contribuciones S\.S\. " + N)),
            "352": num(buscar(t, r"Subtotal contribuciones O\.S\. " + N)),
            "ret_ss": num(buscar(t, r"Retenciones S\.S\. " + N)),
            "ret_os": num(buscar(t, r"Retenciones O\.S\. " + N)),
            "312": num(buscar(t, r"L\.R\.T\. total a pagar " + N)),
            "rem_art": num(buscar(t, r"Remun\. con ART " + N)),
            "scvo": num(buscar(t, r"S\.C\.V\.O\. a Pagar: " + N)),
            "emision": num(buscar(t, r"Costo Emisi.n: " + N)),
            "v301": num(buscar(t, r"301 - Aportes de Seguridad Social " + N)),
            "v302": num(buscar(t, r"302 - Aportes de Obra Social " + N)),
            "v351": num(buscar(t, r"351 - Contribuciones de Seguridad Social " + N)),
            "v352": num(buscar(t, r"352 - Contribuciones de Obra Social " + N)),
            "v312": num(buscar(t, r"312 - L\.R\.T\. " + N)),
            "v028": num(buscar(t, r"028 - Seguro Colectivo de Vida Obligatorio " + N)),
        }
    except ValueError as e:
        sys.exit(f"{os.path.basename(ruta)}: {e}")
    viii_cero = all(d[k] == 0 for k in ("v301", "v302", "v351", "v352", "v312", "v028"))
    d["viii_cero"] = viii_cero
    if viii_cero:
        d["301"], d["302"], d["028"] = d["a3ss"], d["a3os"], d["scvo"]
    else:
        d["301"], d["302"], d["028"] = d["v301"], d["v302"], d["v028"]
    obs = []
    if d["rect"] != "0":
        obs.append("rectificativa" + (" con la seccion VIII en cero: datos de las secciones I, II y VI"
                                      if viii_cero else " (datos de la seccion VIII)"))
    if d["ret_ss"] or d["ret_os"]:
        obs.append(f"retenciones SS {d['ret_ss']:,.2f} / OS {d['ret_os']:,.2f}: 351/352 cargados sin restarlas")
    if not viii_cero and abs(d["v312"] - d["312"]) > 0.005:
        obs.append(f"312 de la seccion VIII {d['v312']:,.2f} distinto del L.R.T. total a pagar "
                   f"{d['312']:,.2f}: se carga el total a pagar")
    if d["emision"]:
        obs.append(f"el 028 incluye Costo de Emision {d['emision']:,.2f}")
    d["obs"] = obs
    return d


def parse_periodo(s):
    s = s.strip().replace("/", "")
    if len(s) == 6 and not s.startswith("20"):  # MMAAAA
        return int(s[2:] + s[:2])
    return int(s)  # AAAAMM


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--carpeta", required=True, help='carpeta "02-Sueldos y F.931/AAAA" de la sociedad')
    ap.add_argument("--excel", help="cuadro de sueldos (default: el unico *Sueldos*.xlsx de la carpeta)")
    ap.add_argument("--periodos", help="AAAAMM separados por coma (ej. 202609,202610)")
    ap.add_argument("--desde", help="AAAAMM o MM/AAAA")
    ap.add_argument("--hasta", help="AAAAMM o MM/AAAA")
    ap.add_argument("--hoja", help="hoja del cuadro (default: la primera)")
    ap.add_argument("--solo-leer", action="store_true", help="muestra lo que cargaria, sin tocar el Excel")
    ap.add_argument("--reemplazar", action="store_true", help="pisa las filas que ya tienen datos")
    a = ap.parse_args()

    pdfs = {}
    for f in glob.glob(os.path.join(a.carpeta, "*.pdf")):
        m = re.match(r"(\d{6})-F931", os.path.basename(f), re.I)
        if m:
            pdfs[int(m.group(1))] = f
    if a.periodos:
        pers = [parse_periodo(p) for p in a.periodos.split(",")]
    elif a.desde or a.hasta:
        if not pdfs:
            sys.exit("No hay F931 (AAAAMM-F931-*.pdf) en la carpeta.")
        lo = parse_periodo(a.desde) if a.desde else min(pdfs)
        hi = parse_periodo(a.hasta) if a.hasta else max(pdfs)
        pers = [p for p in range(lo, hi + 1) if 1 <= p % 100 <= 12]
    else:
        pers = sorted(pdfs)
    faltan = [p for p in pers if p not in pdfs]
    pers = [p for p in pers if p in pdfs]
    if not pers:
        sys.exit("No hay F931 para esos periodos en la carpeta.")

    datos = {}
    for p in pers:
        d = leer_f931(pdfs[p])
        mm, aaaa = d["periodo"].split("/")
        if int(aaaa + mm) != p:
            sys.exit(f"{d['archivo']}: el formulario es del periodo {d['periodo']}, no de {p}")
        datos[p] = d

    cuits = sorted({d["cuit"] for d in datos.values()})
    print(f"CUIT del F931: {', '.join(cuits)}")
    print(f"{'Periodo':8} {'Rect':4} {'301':>14} {'302':>13} {'351':>14} {'352':>13} {'312':>12} "
          f"{'Nom':>4} {'Rem. ART':>15} {'028':>10}")
    for p, d in datos.items():
        print(f"{p:<8} {d['rect']:4} {d['301']:14,.2f} {d['302']:13,.2f} {d['351']:14,.2f} {d['352']:13,.2f} "
              f"{d['312']:12,.2f} {d['nomina']:4d} {d['rem_art']:15,.2f} {d['028']:10,.2f}")
    for p, d in datos.items():
        for o in d["obs"]:
            print(f"  ! {p}: {o}")
    if faltan:
        print(f"  ! sin PDF en la carpeta: {', '.join(map(str, faltan))}")
    if a.solo_leer:
        return

    import openpyxl
    xls = a.excel
    if not xls:
        cand = [f for f in glob.glob(os.path.join(a.carpeta, "*Sueldos*.xlsx"))
                if not os.path.basename(f).startswith("~$")]
        if not cand:  # algunos cuadros estan en "02-Sueldos y F.931", fuera de la carpeta del año
            padre = os.path.dirname(os.path.normpath(a.carpeta))
            cand = [f for f in glob.glob(os.path.join(padre, "*Sueldos*.xlsx"))
                    if not os.path.basename(f).startswith("~$")]
            if len(cand) == 1:
                print(f"  ! cuadro fuera de la carpeta del año: {cand[0]}")
        if len(cand) != 1:
            sys.exit(f"No pude elegir el cuadro de sueldos ({len(cand)} candidatos): pasalo con --excel")
        xls = cand[0]
    wb = openpyxl.load_workbook(xls)
    ws = wb[a.hoja] if a.hoja else wb.worksheets[0]
    cuit_xls = re.sub(r"\D", "", str(ws["F3"].value or ""))
    if cuit_xls and {re.sub(r"\D", "", c) for c in cuits} != {cuit_xls}:
        print(f"  ! el CUIT del cuadro (F3 = {str(ws['F3'].value).strip()}) no coincide con el del F931")
    # La fila del mes se busca por la fecha de la columna B: hay cuadros por año calendario
    # (enero en la fila 9) y por ejercicio (por ejemplo 12/2025 a 11/2026, con diciembre en la 9).
    por_fecha = {}
    for r in range(9, 21):
        b = ws[f"B{r}"].value
        if hasattr(b, "year"):
            por_fecha[b.year * 100 + b.month] = r
    cargados, salteados = [], []
    for p, d in datos.items():
        if por_fecha:
            if p not in por_fecha:
                sys.exit(f"El cuadro no tiene una fila para {p} (columna B, filas 9 a 20): revisar el template.")
            fila = por_fecha[p]
        else:
            fila = 8 + p % 100
        if not a.reemplazar and any(ws[f"{c}{fila}"].value not in (None, "") for c, _ in COLS):
            salteados.append(p)
            continue
        for c, k in COLS:
            ws[f"{c}{fila}"].value = d[k]
        cargados.append(p)
    if cargados:
        try:
            wb.save(xls)
        except PermissionError:
            sys.exit(f"No pude guardar {xls}: cerralo en Excel y volve a correr.")
    print(f"Excel: {xls}")
    print(f"Cargados: {', '.join(map(str, cargados)) or 'ninguno'}")
    if salteados:
        print(f"Ya tenian datos, no se tocaron (usar --reemplazar): {', '.join(map(str, salteados))}")


if __name__ == "__main__":
    main()
