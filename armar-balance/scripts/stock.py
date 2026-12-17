"""Existencia final (e.1 Mercadería de reventa) desde el stock valorizado que informa el cliente (17/12/2026).

Archivos, en EERR 2026/Stock farmacias (o BVA_STOCK_DIR):
- Stock *.xlsx: copia del que el cliente sube cada mes al SharePoint (STOCK FARMACIAS VALORIZADO COSTO). Una hoja por año;
  por mes, un bloque de unidades (renglones "... Uni") y otro en pesos a precio de costo ("... PC"); una columna por farmacia.
  Si hay varios, vale el más nuevo que tenga el mes.
- Farmacias del stock.xlsx: columna del archivo → CUIT de la sociedad (lo mantiene el equipo). Una sociedad puede tener varias.

No se carga (y se avisa) si falta alguna farmacia de la sociedad o si el mes está valuado muy distinto de los meses vecinos:
se compara el costo por unidad de los medicamentos, mediana de todas las farmacias.
"""
import glob
import os
import re
import statistics

import openpyxl
from openpyxl.utils import get_column_letter

from alquileres import clave

MESES_ES = {m: i + 1 for i, m in enumerate(
    "ENERO FEBRERO MARZO ABRIL MAYO JUNIO JULIO AGOSTO SEPTIEMBRE OCTUBRE NOVIEMBRE DICIEMBRE".split())}
MESES_ES["SETIEMBRE"] = 9
DESVIO = 0.25          # costo por unidad contra el mes vecino: más que esto es una valuación dudosa
MAPA = "Farmacias del stock.xlsx"


def _num(v):
    return float(v) if isinstance(v, (int, float)) else None


def leer_archivo(path):
    """{AAAAMM: {"hoja", "pesos": {farmacia: {rubro: importe}}, "uni": {...}, "total": {farmacia: total}, "celda": {farmacia: A1}}}"""
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        m = re.search(r"20\d\d", ws.title)
        anio_hoja = m and int(m.group())
        mes, cols, tipo = None, {}, None
        for f in range(1, ws.max_row + 1):
            a = clave(ws.cell(f, 1).value)
            m = re.match(r"([A-Z]+)(?:\s+(?:DE\s+)?(20\d\d))?$", a)
            if m and m.group(1) in MESES_ES:
                anio = int(m.group(2)) if m.group(2) else anio_hoja
                mes = anio and f"{anio}{MESES_ES[m.group(1)]:02d}"
                cols = {clave(ws.cell(f, c).value): c for c in range(2, ws.max_column + 1) if ws.cell(f, c).value}
                tipo = None
                continue
            if not mes or not a:
                continue
            r = out.setdefault(mes, {"hoja": ws.title, "pesos": {}, "uni": {}, "total": {}, "celda": {}})
            if a.endswith((" UNI", " PC")):
                tipo = "uni" if a.endswith(" UNI") else "pesos"
                rubro = str(ws.cell(f, 1).value).strip().rsplit(" ", 1)[0]
                for n, c in cols.items():
                    v = _num(ws.cell(f, c).value)
                    if v is not None:
                        r[tipo].setdefault(n, {})[rubro] = v
            elif a == "TOTAL" and tipo == "pesos":
                for n, c in cols.items():
                    r["celda"][n] = f"{get_column_letter(c)}{f}"
                    v = _num(ws.cell(f, c).value)
                    if v is not None:
                        r["total"][n] = v
    return {k: v for k, v in out.items() if any(sum(x.values()) for x in v["pesos"].values())}


def leer_mapa(carpeta):
    """{CUIT: [(farmacia, nota)]}"""
    p = os.path.join(carpeta, MAPA)
    if not os.path.exists(p):
        return None
    out = {}
    for r in openpyxl.load_workbook(p, data_only=True).worksheets[0].iter_rows(min_row=2, values_only=True):
        if r and r[0] and r[1]:
            out.setdefault(re.sub(r"\D", "", str(r[1])), []).append((str(r[0]).strip(), str((r[3] if len(r) > 3 else "") or "").strip()))
    return out


def costo_unitario(bloque):
    """Mediana, entre las farmacias, del costo por unidad de los medicamentos."""
    v = []
    for n, p in bloque["pesos"].items():
        u = bloque["uni"].get(n, {})
        k = next((x for x in p if clave(x).startswith("MEDICAMENTO")), None)
        if k and p[k] and u.get(k):
            v.append(p[k] / u[k])
    return statistics.median(v) if v else None


def _vecino(mes, d):
    a = int(mes[:4]) * 12 + int(mes[4:]) - 1 + d
    return f"{a // 12}{a % 12 + 1:02d}"


def valuacion_dudosa(datos, mes):
    """Texto si el costo por unidad se aparta más de DESVIO de todos los meses vecinos que hay; si no, ''."""
    c = costo_unitario(datos[mes])
    vec = [(m, costo_unitario(datos[m])) for m in (_vecino(mes, -1), _vecino(mes, 1)) if m in datos]
    vec = [(m, x) for m, x in vec if x]
    if not c or not vec or not all(abs(c / x - 1) > DESVIO for _, x in vec):
        return ""
    return (f"costo por unidad de medicamentos {c:,.0f}, contra " + " y ".join(f"{x:,.0f} en {m[4:]}-{m[:4]}" for m, x in vec))


def buscar(carpeta, cuit, mes):
    """{"importe", "unidades", "rubros", "farmacias": [(n, importe, celda)], "archivo", "hoja", "celda", "obs", "motivo"}.
    importe None = no se carga; "motivo" dice por qué."""
    carpeta = os.path.normpath(carpeta)
    res = {"importe": None, "unidades": 0, "rubros": {}, "farmacias": [], "archivo": None, "hoja": None, "celda": None, "obs": "", "motivo": ""}
    mm = f"{mes[4:]}-{mes[:4]}"
    arch = sorted((p for p in glob.glob(os.path.join(carpeta, "*.xlsx"))
                   if clave(os.path.basename(p)).startswith("STOCK")), key=os.path.getmtime, reverse=True)
    if not arch:
        res["motivo"] = f"no hay ningún archivo 'Stock ….xlsx' en {os.path.basename(carpeta)}: bajarlo del SharePoint"
        return res
    mapa = leer_mapa(carpeta)
    if mapa is None:
        res["motivo"] = f"falta {MAPA}"
        return res
    if cuit not in mapa:
        res["motivo"] = f"la sociedad no está en {MAPA}"
        return res
    datos = p = None
    for p in arch:
        d = leer_archivo(p)
        if mes in d:
            datos = d
            break
    if not datos:
        res["motivo"] = f"el stock de {mm} todavía no está en los archivos de {os.path.basename(carpeta)}"
        return res
    b = datos[mes]
    res["archivo"], res["hoja"] = p, b["hoja"]
    obs = []
    for n, nota in mapa[cuit]:
        k = clave(n)
        if not b["pesos"].get(k):
            res["motivo"] = f"falta el stock de {n} en {mm}"
            return res
        s = sum(b["pesos"][k].values())
        res["farmacias"].append((n, round(s, 2), b["celda"].get(k)))
        res["unidades"] += sum(b["uni"].get(k, {}).values())
        for r, v in b["pesos"][k].items():
            res["rubros"][r] = res["rubros"].get(r, 0) + v
        if abs(s - b["total"].get(k, s)) > 1:
            obs.append(f"{n}: el total del archivo ({b['total'][k]:,.2f}) no es la suma de los rubros; va la suma")
        if nota:
            obs.append(f"{n}: {nota}")
    res["celda"] = res["farmacias"][0][2]
    res["obs"] = "; ".join(obs)
    dud = valuacion_dudosa(datos, mes)
    if dud:
        res["motivo"] = f"stock de {mm} con valuación dudosa ({dud}): confirmarlo con el cliente"
        return res
    res["importe"] = round(sum(x for _, x, _ in res["farmacias"]), 2)
    return res
