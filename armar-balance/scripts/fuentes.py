"""Lectura de las fuentes acordadas el 12/11/2026 para el Balance (cualquier sociedad: llamar a configurar(cuit) antes).

Todo se lee de la unidad compartida, sin escribir nada.
- Gastos y CMV: papel de trabajo MENSUAL, hoja 'Compras portal iva', reclasificada desde cero con el Maestro de
  Proveedores por CUIT (01/12/2026); meses sin papel: las compras imputadas con el Maestro (hoja del EERR 2026).
- Matrícula Colegio: Zetti T&S Gastos Varios (AAAAMM - ZETTI - GASTOS VARIOS.xlsx, hoja Resumen).
- FCI: valorización y rendimiento de 0 - ESTUDIO/DRIVE - FCI/DRIVE - FCI 2026.
"""
import collections
import csv
import difflib
from datetime import date, datetime, timedelta
import glob
import io
import os
import unicodedata

import openpyxl

import alquileres
import boletas

import re as _re
import sys as _sys


def _env():
    """Variables de entorno y de ~/.fisco-ar/.env (o FISCO_ENV_FILE), como el resto de los scripts del estudio."""
    f = os.environ.get("FISCO_ENV_FILE") or os.path.join(os.path.expanduser("~/.fisco-ar"), ".env")
    out = {}
    if os.path.exists(f):
        for l in open(f, encoding="utf-8", errors="replace"):
            m = _re.match(r"^\s*(?:export\s+)?([A-Za-z_]\w*)\s*=\s*(.*?)\s*$", l)
            if m and not l.lstrip().startswith("#"):
                out[m[1]] = m[2].strip('"').strip("'")
    return lambda k: os.environ.get(k) or out.get(k) or ""


var = _env()
NOMBRE_UNIDAD = "BVA - Sociedades Farmaceuticas"


def raiz_unidad():
    r = var("BVA_UNIDAD_PATH").strip()
    if r:
        if not os.path.isdir(r):
            _sys.exit(f'BVA_UNIDAD_PATH apunta a "{r}", que no existe. Verificá que Google Drive esté abierto.')
        return r
    if os.name == "nt" and os.path.isdir(f"I:\\Unidades compartidas\\{NOMBRE_UNIDAD}"):
        return f"I:\\Unidades compartidas\\{NOMBRE_UNIDAD}"
    c = glob.glob(os.path.expanduser(f"~/Library/CloudStorage/GoogleDrive-*/Unidades compartidas/{NOMBRE_UNIDAD}"))
    if len(c) == 1:
        return c[0]
    _sys.exit("No encuentro la unidad compartida: definí BVA_UNIDAD_PATH en ~/.fisco-ar/.env.")


UNIDAD = raiz_unidad()
ESTUDIO = os.path.join(UNIDAD, "0 - ESTUDIO - 00000000000")
EERR_2026 = os.path.join(ESTUDIO, "EERR 2026")
# Configs por sociedad (datos del balance anterior): en la unidad, no en el plugin (el repo es público)
CONFIG_DIR = var("BALANCE_CONFIG_DIR") or os.path.join(EERR_2026, "Config Balance")
SOC_DIR = IMP = SUELDOS_DIR = None
CUIT = CARPETA = None

FCI_DIR = os.path.join(UNIDAD, "0 - ESTUDIO - 00000000000", "DRIVE - FCI", "DRIVE - FCI 2026")
CUIT_FMT = None
MESES_AAAAMM = ["202512"] + [f"2026{m:02d}" for m in range(1, 12)]


def configurar(cuit, meses=None):
    """Apunta el módulo a la carpeta de la sociedad (por CUIT) y a sus meses de ejercicio."""
    global SOC_DIR, IMP, SUELDOS_DIR, CUIT, CUIT_FMT, CARPETA, MESES_AAAAMM
    import re
    CUIT = re.sub(r"\D", "", cuit)
    CUIT_FMT = f"{CUIT[:2]}-{CUIT[2:10]}-{CUIT[10]}"
    CARPETA = next(d for d in os.listdir(UNIDAD) if d.endswith(" - " + CUIT))
    SOC_DIR = os.path.join(UNIDAD, CARPETA)
    IMP = os.path.join(SOC_DIR, "01-Impuestos Mensuales")
    SUELDOS_DIR = os.path.join(SOC_DIR, "02-Sueldos y F.931")
    if meses:
        MESES_AAAAMM = list(meses)
    elegir_planes()

# clase del papel mensual → concepto del EERR (el mismo que usa el Maestro en 'Compras imputadas')
CLASE_A_EERR = {
    "CMV": "CMV", "MERCADERIA": "CMV",
    "ALQUILERES": "ALQUILERES", "HONORARIOS POR SERVICIOS": "HONORARIOS POR SERVICIOS",
    "SEGUROS": "SEGUROS", "GASTOS VARIOS": "GASTOS VARIOS", "GASTOS BANCARIOS": "Gastos Bancarios",
    "LUZ": "Edesur", "AGUA": "Agua", "GAS": "Metrogas",
    "INTERNET / TELEFONIA": "INTERNET/TELEFONIA", "GASTOS DE SISTEMAS": "GASTOS DE SISTEMAS",
    "SEGURIDAD": "SEGURIDAD", "RESIDUOS PATOGENICOS": "RESIDUOS PATOGENICOS",
    "GASTOS DE TARJETAS": "GASTOS DE TARJETAS", "IMPRENTA Y LIBRERIA": "IMPRENTA Y PAPELERIA",
    "GASTOS DE MANTENIMIENTO": "GASTOS DE MANTENIMIENTO", "MANTEN. RODADOS": "GASTOS DE MANTENIMIENTO",
    "GASTOS DE TRANSPORTE": "GASTOS DE TRANSPORTE", "INTERESES PAGADOS": "Intereses de Prestamos",
    "GASTOS FINANCIEROS": "SERVICIOS FINANCIEROS", "SERVICIOS DE EMERGENCIAS Y TRASLADOS": "SERVICIOS MEDICOS",
    "MATRICULA COLEGIO FARMACEUTICOS": "CAMARA",
}
# El Maestro imputa la cuota de la Cámara de Farmacias a "Matrícula Colegio": acá va a su propia línea
RUBRO_MAESTRO = {"Matricula Colegio Farmaceuticos": "CAMARA"}


def _sin_tildes(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def _num(v):
    return v if isinstance(v, (int, float)) else 0


def _mes_dir(aaaamm):
    for d in (os.path.join(IMP, aaaamm), os.path.join(IMP, aaaamm[:4], aaaamm)):
        if os.path.isdir(d):
            return d
    return None


def _parece_papel(nombre):
    """True si el nombre del archivo se parece a un papel de trabajo, con tolerancia a errores de tipeo
    (03/12/2026: "papaeles de trabajo", "papaeles de trababjo", "Pepel de trabajo" y "Pdetrabajo-AAAAMM" son
    papeles válidos). Nunca "NO VA", "no usar" ni el AUTOMATICO. El formato (hoja de compras con los encabezados
    del Portal IVA, o las hojas de ventas/liquidación) lo valida quien lo lee: nombre parecido + mismo formato = válido."""
    fl = _sin_tildes(nombre.lower())
    if not fl.endswith(".xlsx") or nombre.startswith("~$") or _re.search(r"no va|no usar|automatico", fl):
        return False
    base = fl[:-5]
    if _re.search(r"pap[a-z]{0,2}l|trab[a-z]{0,2}j", _re.sub(r"[^a-z]", "", base)):  # papel, papeles, papaeles, pdetrabajo, trababjo
        return True
    return any(len(t) >= 5 and difflib.SequenceMatcher(None, t, w).ratio() >= 0.8
               for t in _re.findall(r"[a-z]+", base) for w in ("papel", "papeles", "trabajo"))  # pepel, trbajo


def _papeles_mes(aaaamm):
    """Papeles de trabajo mensuales del mes, en orden de preferencia: carpeta del mes y su subcarpeta IVA;
    nombres parecidos a "papel(es) de trabajo" o "Pdetrabajo-AAAAMM…", aunque tengan errores de tipeo
    (ver _parece_papel; nunca "NO VA" ni el AUTOMATICO). Primero la versión más alta ("(v2)") y después el más nuevo."""
    d = _mes_dir(aaaamm)
    if not d:
        return []
    cands = []
    for base in (d, os.path.join(d, "IVA")):
        if not os.path.isdir(base):
            continue
        for f in os.listdir(base):
            if _parece_papel(f):
                cands.append(os.path.join(base, f))
    def clave(p):
        m = _re.search(r"\(v(\d+)\)", os.path.basename(p).lower())
        return (int(m.group(1)) if m else 1, os.path.getmtime(p))
    return sorted(cands, key=clave, reverse=True)


def _papel_mes(aaaamm):
    ps = _papeles_mes(aaaamm)
    return ps[0] if ps else None


# Cuenta del Maestro de Proveedores -> línea del EERR (la misma tabla que armado-eerr, acordada el 01/10/2026)
CUENTA_A_EERR = {
    "CMV": "CMV", "AGUA": "Agua", "GAS": "Metrogas", "LUZ": "Edesur",
    "GASTOS BANCARIOS": "Gastos Bancarios", "INTERESES PAGADOS": "Intereses de Prestamos",
    "TARJETA DE CREDITO": "GASTOS DE TARJETAS", "GASTOS DE TARJETAS": "GASTOS DE TARJETAS", "ALQUILERES": "ALQUILERES",
    "GASTOS DE COMERCIALIZACION": "GASTOS DE COMERCIALIZACION",
    "COMISION MERCADO LIBRE": "COMISIONES DE MERCADO LIBRE", "VENTA ON LINE": "COMISIONES DE MERCADO LIBRE",
    "MANTEN. ESTRUCTURA": "GASTOS DE MANTENIMIENTO", "MANTEN. RODADOS": "GASTOS DE MANTENIMIENTO",
    "GASTOS DE MANTENIMIENTO": "GASTOS DE MANTENIMIENTO", "MANTEN. EQ. DE COMPUTACION": "GASTOS DE MANTENIMIENTO BS . USO",
    "GASTOS DE SISTEMAS": "GASTOS DE SISTEMAS", "SERVICIOS DE INFORMATICA": "GASTOS DE SISTEMAS",
    "GASTOS DE TRANSPORTE": "GASTOS DE TRANSPORTE", "GASTOS DE MENSAJERIA, MOVILIDAD, VIATICOS": "GASTOS DE TRANSPORTE",
    "GASTOS VARIOS": "GASTOS VARIOS", "ARCHIVO": "GASTOS VARIOS", "GASTOS DE ADMINISTRACION": "GASTOS VARIOS", "A DEFINIR": "GASTOS VARIOS",
    "HONORARIOS POR SERVICIOS": "HONORARIOS POR SERVICIOS", "IMPRENTA Y LIBRERIA": "IMPRENTA Y PAPELERIA", "PAPELERA": "IMPRENTA Y PAPELERIA",
    "LIMPIEZA": "GASTOS DE LIMPIEZA", "INTERNET / TELEFONIA": "INTERNET/TELEFONIA", "REFRIGERIO": "REFRIGERIO",
    "GASTOS DE REPRESENTACION - VIAJE": "GASTOS DE REPRESENTACION", "GASTOS DE REPRESENTACION - EVENTOS": "GASTOS DE REPRESENTACION",
    "GASTOS DE REPRESENTACION - ALOJAMIENTO": "GASTOS DE REPRESENTACION", "REGALOS EMPRESARIALES": "GASTOS DE REPRESENTACION",
    "RESIDUOS PATOGENICOS": "RESIDUOS PATOGENICOS", "SEGURIDAD": "SEGURIDAD", "GASTOS FINANCIEROS": "SERVICIOS FINANCIEROS",
    "SEGUROS": "SEGUROS", "GASTOS MEDICOS": "SERVICIOS MEDICOS", "SERVICIOS DE EMERGENCIAS Y TRASLADOS": "SERVICIOS MEDICOS",
    "UNIFORMES": "UNIFORMES",
    # publicidad comprada (cartelería, folletos): línea propia; la tasa de Publicidad y Propaganda sale de las boletas
    "PUBLICIDAD - CARTELERIA": "PUBLICIDAD COMPRAS", "PUBLICIDAD - FOLLETOS": "PUBLICIDAD COMPRAS",
    # la Cámara Argentina de Farmacias (cuota) tiene su propia línea en el Balance
    "COMISIONES OBRA SOCIAL": "CAMARA", "MATRICULA COLEGIO FARMACEUTICOS": "CAMARA",
}
EXCL_BANCO = "EXCLUIDO - FACTURA DEL BANCO (ya está en el extracto)"
EXCL_BLOQ, EXCL_BU = "EXCLUIDO - PROVEEDOR BLOQUEADO", "EXCLUIDO - BIEN DE USO"
MAESTRO_PATH = os.path.join(ESTUDIO, "Maestro de Proveedores.xlsx")
_MAESTRO = None


def maestro():
    """{CUIT: (razón social, cuenta contable, estado)} de 0 - ESTUDIO/Maestro de Proveedores.xlsx, hoja MAESTRO."""
    global _MAESTRO
    if _MAESTRO is None:
        ws = openpyxl.load_workbook(MAESTRO_PATH, read_only=True, data_only=True)["MAESTRO"]
        _MAESTRO = {_re.sub(r"\D", "", str(r[0])): (r[1], r[4], r[5]) for r in ws.iter_rows(min_row=3, values_only=True) if r[0]}
    return _MAESTRO


def clasificar_maestro(cuit):
    """(concepto del EERR, cuenta del Maestro, estado) o None si el CUIT no está en el Maestro."""
    m = maestro().get(_re.sub(r"\D", "", str(cuit or "")))
    if not m:
        return None
    _, cuenta, estado = m
    c = _sin_tildes(str(cuenta or "").strip().upper())
    if estado == "Bloqueado":
        return EXCL_BLOQ, cuenta, estado
    if c.startswith("COMPRA DE EQUIPOS"):
        return EXCL_BU, cuenta, estado
    if estado == "Revisar" or c not in CUENTA_A_EERR:
        return "GASTOS VARIOS", cuenta, estado
    return CUENTA_A_EERR[c], cuenta, estado


# Puntos de venta que facturan alquiler aunque el proveedor sea de mercadería (nota del 03/12/2026: Lumarle PV 4).
# Solo comprobantes con neto gravado: el alquiler lleva IVA; una NC exenta de medicamentos en ese PV sigue siendo mercadería.
PV_ALQUILER = {("33708164149", 4)}
CUIT_LOCADORES = set()  # CUIT de los locadores de la sociedad (alquileres.leer); los completa configurar_alquileres()
ALQ = None


def configurar_alquileres():
    """Lee la planilla de alquileres de la sociedad. Llamar antes de compras_por_concepto()."""
    global ALQ
    ALQ = alquileres.leer(var("BVA_ALQUILERES_DIR") or os.path.join(ESTUDIO, "Alquileres"), CUIT, MESES_AAAAMM)
    CUIT_LOCADORES.clear()
    for g in ALQ["grupos"]:
        CUIT_LOCADORES.update(g["cuits"])
    return ALQ


def stock_final():
    """Existencia final del mes de cierre según el stock valorizado que informa el cliente. Ver stock.py."""
    import stock
    return stock.buscar(var("BVA_STOCK_DIR") or os.path.join(ESTUDIO, "EERR 2026", "Stock farmacias"), CUIT, MESES_AAAAMM[-1])


def _leer_csv_portal(path):
    """CSV del Portal IVA tal como se baja (latin-1, ';', coma decimal) con los mismos tipos que el Excel."""
    crudo = open(path, "rb").read()
    try:
        texto = crudo.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = crudo.decode("latin-1")
    rows = [list(r) for r in csv.reader(io.StringIO(texto), delimiter=";")]
    cab = [str(v).strip().upper() for v in rows[0]] if rows else []
    nums = {j for j, k in enumerate(cab) if k.startswith(("IMPORTE", "NETO", "TOTAL", "CRÉDITO", "TIPO DE CAMBIO"))}
    for r in rows[1:]:
        if _re.fullmatch(r"\d{4}-\d\d-\d\d", r[0] if r else ""):
            r[0] = datetime.strptime(r[0], "%Y-%m-%d")
        for j in nums:
            if j < len(r):
                r[j] = float(r[j].replace(".", "").replace(",", ".")) if r[j].strip() else 0.0
    return rows


# Servicios que el equipo agrega a mano en el papel solo con el nombre (sin CUIT): se identifican por la denominación.
SERVICIOS_SIN_CUIT = (("EDESUR", "30655116512"), ("METROGAS", "30657863676"), ("AYSA", "30709565075"),
                      ("AGUA Y SANEAMIENTOS", "30709565075"))


def _cuit_servicio(prov):
    """CUIT de Edesur, Metrogas o AySA por su nombre, o "" si no es ninguno."""
    n = _sin_tildes(prov.upper())
    return next((c for k, c in SERVICIOS_SIN_CUIT if n.startswith(k)), "")


NO_VA_LEIDAS = {}  # ruta del papel -> [(concepto, costo, proveedor, CUIT, punto de venta, número)] de las NC marcadas NO VA
NO_VA = {}         # aaaamm -> lo mismo, solo del archivo que se usó ese mes


SIN_NCR = False    # config "sin_ncr": la sociedad no tiene NCR, sus NC de droguería son comunes y siempre se restan


def _es_no_va(fila):
    """El equipo escribe NO VA al costado del comprobante (columna AJ del papel) cuando no tiene que ir al Balance."""
    return any(isinstance(v, str) and " ".join(v.split()).upper().rstrip(".") == "NO VA" for v in fila)


def leer_papel_compras(path):
    """Todas las compras de la hoja "Compras portal iva" del papel mensual, RECLASIFICADAS desde cero con el
    Maestro de Proveedores por CUIT (reunión del 01/12/2026): la clasificación que trae el papel (columna
    PROVEEDORES o Rubro EERR) respalda la DDJJ de IVA y acá no se usa, salvo para un CUIT que no está en el Maestro.
    Las notas de crédito marcadas NO VA (NCR que se tomaron en la DDJJ y no corresponden) no se imputan: quedan en
    NO_VA_LEIDAS. El total de la hoja las incluye, para que el control 2b muestre la diferencia.
    Devuelve ([(concepto EERR, costo, proveedor, cuenta Maestro)], avisos, total de la hoja).
    Costo = no gravado + exento + neto gravado (como armado-eerr); sin IVA discriminado, total − percepciones."""
    if path.lower().endswith(".csv"):
        hoja, rows = "CSV del Portal IVA", _leer_csv_portal(path)
    else:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        hojas = [n for n in wb.sheetnames if "compra" in n.lower() and ("portal" in n.lower() or ("s.ncr" in n.lower() and "sin-ncr" in os.path.basename(path).lower()))]
        if not hojas:
            return None, "sin hoja de compras", None
        hoja = next((n for n in hojas if n.strip().lower() == "compras portal iva"), hojas[0])
        rows = list(wb[hoja].iter_rows(values_only=True))
    # encabezados en la fila que tiene "Importe Total" (algunos papeles tienen un título arriba)
    hi = next((i for i, r in enumerate(rows[:6]) if any(str(v).strip().upper() == "IMPORTE TOTAL" for v in r if v)), None)
    if hi is None:
        return None, f"hoja '{hoja}' vacía o sin encabezados del Portal IVA", None
    h = {str(v).strip().upper(): j for j, v in enumerate(rows[hi]) if v}
    if "NRO. DOC. VENDEDOR" not in h:
        return None, f"hoja '{hoja}' sin la columna Nro. Doc. Vendedor", None
    g = lambda r, k: _num(r[h[k]]) if k in h and h[k] < len(r) else 0
    alics = ("2,5%", "5%", "10,5%", "21%", "27%")
    perc = [k for k in h if k.startswith(("IMPORTE DE PER", "IMPORTE DE IMP", "IMPORTE OTROS TRIB"))]
    col_vieja = next((h[k] for k in ("PROVEEDORES", "RUBRO EERR") if k in h), None)
    icuit, iden = h["NRO. DOC. VENDEDOR"], h.get("DENOMINACIÓN VENDEDOR", h.get("DENOMINACION VENDEDOR", 6))
    out, avisos, total = [], [], 0.0
    no_va = NO_VA_LEIDAS[path] = []
    for r in rows[hi + 1:]:
        if len(r) <= icuit or not hasattr(r[0], "year"):
            continue  # títulos, cuadros y totales (los comprobantes tienen fecha en la columna A)
        prov = str(r[iden] or "").strip()
        cuit_fila = _re.sub(r"\D", "", str(r[icuit] or "")) or _cuit_servicio(prov)
        if not cuit_fila and not (prov and abs(g(r, "IMPORTE TOTAL")) > 0.005):
            continue
        # "Total Neto Gravado" del Portal IVA YA incluye el neto al 0 %: no se suma dos veces (OSDE en Sanar 1 salía duplicada)
        neto = g(r, "TOTAL NETO GRAVADO") or (sum(g(r, f"NETO GRAVADO IVA {a}") for a in alics) + g(r, "NETO GRAVADO IVA 0%"))
        costo = g(r, "IMPORTE NO GRAVADO") + g(r, "IMPORTE EXENTO") + neto
        if abs(costo) < 0.005 and abs(g(r, "TOTAL IVA")) < 0.005:
            costo = g(r, "IMPORTE TOTAL") - sum(g(r, k) for k in perc)
        total += costo
        if not cuit_fila:  # comprobante sin CUIT que no se reconoce: queda en el total de la hoja y el control 2b da REVISAR
            avisos.append(f"{prov}: comprobante sin CUIT, no se imputó")
            continue
        cl = clasificar_maestro(cuit_fila)
        if cl:
            concepto, cuenta, estado = cl
            if estado == "Revisar":
                avisos.append(f"{prov}: Maestro en Revisar → Gastos varios")
            elif concepto == "GASTOS VARIOS" and _sin_tildes(str(cuenta or "").upper()) not in CUENTA_A_EERR:
                avisos.append(f"{prov}: cuenta '{cuenta}' sin línea → Gastos varios")
        else:
            vieja = _sin_tildes(str(r[col_vieja] or "").strip().upper()) if col_vieja is not None else ""
            concepto = CLASE_A_EERR.get(vieja) or CUENTA_A_EERR.get(vieja) or "GASTOS VARIOS"
            cuenta = f"(sin Maestro) {vieja or '-'}"
            avisos.append(f"{prov} ({cuit_fila}): no está en el Maestro → {concepto} por la clasificación del papel")
        cu = cuit_fila
        pv = _re.sub(r"\D", "", str(r[h["PUNTO DE VENTA"]] or "")) if "PUNTO DE VENTA" in h else ""
        if (cu, int(pv or 0)) in PV_ALQUILER and abs(neto) > 0.005:
            # clave propia: no se mezcla con la mercadería del mismo CUIT; alquileres.asignar_pv la une a su locador de la planilla
            concepto, cuenta, prov, cu = "ALQUILERES", f"Alquileres (punto de venta {int(pv)})", f"{prov} (PV {int(pv)})", f"{cu} PV {int(pv)}"
        elif cu in CUIT_LOCADORES and not concepto.startswith("EXCLUIDO"):  # locador de la sociedad: es alquiler aunque el Maestro diga otra cosa
            concepto = "ALQUILERES"
        if _es_no_va(r):
            if costo < 0 and SIN_NCR:
                avisos.append(f"{prov}: NC marcada NO VA ({costo:,.2f}) en una sociedad sin NCR: se restó igual, revisar la marca")
            elif costo < 0:
                col_n = h.get("NÚMERO DE COMPROBANTE", h.get("NUMERO DE COMPROBANTE"))
                no_va.append((concepto, costo, prov, cu, pv, str(r[col_n]).split(".")[0] if col_n is not None else ""))
                continue
            else:
                avisos.append(f"{prov}: comprobante marcado NO VA que no es nota de crédito ({costo:,.2f}): no se excluyó, revisar")
        out.append((concepto, costo, prov, cuenta, cu, g(r, "IMPORTE TOTAL")))
    return out, "; ".join(sorted(set(avisos))), total


CONTROL_COMPRAS = {}  # aaaamm -> (total de la hoja Compras portal iva, {concepto: importe}, archivo)


def _libro_compras_mes(aaaamm):
    """Libro IVA Compras del Portal IVA guardado en la carpeta del mes (o su subcarpeta IVA)."""
    d = _mes_dir(aaaamm)
    if not d:
        return None
    for base in (os.path.join(d, "IVA"), d):
        if not os.path.isdir(base):
            continue
        fs = sorted(f for f in os.listdir(base) if f.lower().endswith(".xlsx") and not f.startswith("~$")
                    and _re.search(r"portal[ _]iva", f.lower()) and "compras" in f.lower() and "clasificado" not in f.lower())
        if fs:
            return os.path.join(base, fs[0])
    # sin el Excel: el libro sin NCR que deja la conciliación y, si no está, el CSV bajado del Portal IVA
    for sub, patron in (("IVA/ncr", r"compras-sin-ncr.*\.xlsx$"), ("ncr", r"compras-sin-ncr.*\.xlsx$"),
                        ("IVA", r"portal[ _]iva.*compras.*\.csv$"), ("", r"portal[ _]iva.*compras.*\.csv$")):
        base = os.path.join(d, sub)
        fs = sorted(f for f in (os.listdir(base) if os.path.isdir(base) else []) if _re.search(patron, f.lower()) and not f.startswith("~$"))
        if fs:
            return os.path.join(base, fs[0])
    return None


def compras_por_concepto(eerr_path=None):
    """{concepto EERR: [12 meses]}, origen por mes y detalle por comprobante. NO lee el EERR (02/12/2026):
    mes con papel mensual → hoja 'Compras portal iva' reclasificada con el Maestro; sin papel → libro del Portal IVA
    del mes reclasificado con el Maestro (trae las NCR si el libro las tiene)."""
    CONTROL_COMPRAS.clear()
    DETALLE_COMPRAS.clear()
    NO_VA.clear()
    papel, origen = {}, {}
    for i, m in enumerate(MESES_AAAAMM):
        datos, nota, p, tot, notas, src = None, "", None, None, [], "Papel"
        for cand in _papeles_mes(m):  # el primero que tenga la hoja de compras
            d_, n_, t_ = leer_papel_compras(cand)
            if d_ is not None:
                datos, nota, p, tot = d_, n_, cand, t_
                break
            notas.append(f"{os.path.basename(cand)}: {n_}")
        if datos is None:
            lib = _libro_compras_mes(m)
            if lib:
                d_, n_, t_ = leer_papel_compras(lib)
                if d_ is not None:
                    datos, nota, p, tot, src = d_, n_, lib, t_, "Libro"
        if datos is None:
            origen[m] = ("Sin dato", "; ".join(notas) or "no hay papel de trabajo ni libro de compras del mes")
            continue
        agg = collections.defaultdict(float)
        for concepto, costo, *_ in datos:
            agg[concepto] += costo
        papel[i] = agg
        DETALLE_COMPRAS[m] = datos
        CONTROL_COMPRAS[m] = (tot, dict(agg), os.path.basename(p))
        try:
            hj = next((n for n in openpyxl.load_workbook(p, read_only=True).sheetnames
                       if "compra" in n.lower() and "portal" in n.lower()), None)
        except Exception:
            hj = None
        VINCULO[("COMPRAS", i)] = (p, f"'{hj}'!A1" if hj else None)
        rel = os.path.relpath(p, _mes_dir(m))
        txt = ("hoja Compras portal iva reclasificada con el Maestro de Proveedores" if src == "Papel"
               else ("libro del Portal IVA sin las NCR conciliadas" if "sin-ncr" in os.path.basename(p).lower() else "libro del Portal IVA")
               + " reclasificado con el Maestro (no hay papel de trabajo del mes)")
        if NO_VA_LEIDAS.get(p):
            NO_VA[m] = NO_VA_LEIDAS[p]
            por = collections.Counter()
            for x in NO_VA[m]:
                por[x[2]] += x[1]
            nota = "; ".join(filter(None, [f"sin {len(NO_VA[m])} NC marcadas NO VA en la hoja ({sum(por.values()):,.2f}): "
                                           + ", ".join(f"{k} {v:,.2f}" for k, v in por.most_common()), nota]))
        origen[m] = (src, f"{rel}, {txt}" + (f" — {nota}" if nota else ""))
    conceptos = {c for agg in papel.values() for c in agg}
    valores = {c: [papel[i].get(c, 0.0) if i in papel else 0.0 for i in range(12)] for c in conceptos}
    return valores, origen, []


DETALLE_COMPRAS = {}  # aaaamm -> [(concepto, costo, proveedor, cuenta, CUIT, total con IVA)]


def ncr_papel(aaaamm):
    p = _papel_mes(aaaamm)
    if not p:
        return None
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    if "NCR" not in wb.sheetnames:
        return None
    ult = None
    for r in wb["NCR"].iter_rows(values_only=True):
        nums = [v for v in r if isinstance(v, (int, float))]
        if nums:
            ult = nums[-1]
    return ult


def _pdf_texto(f):
    try:
        import pypdf
    except ImportError:
        return None
    try:
        return "\n".join(p.extract_text() or "" for p in pypdf.PdfReader(f).pages)
    except Exception:
        return None


OCR_CACHE = os.path.join("boletas", "boletas-leidas-ocr.json")   # texto de las boletas impresas como imagen, en una subcarpeta de los configs


def _ocr_boletas(rutas):
    """{ruta: texto} de boletas impresas como imagen. Lee con el OCR de macOS (en la compu, nada sale a internet) y guarda el
    texto en Config Balance, así en las PC con Windows se usa lo que ya se leyó en la Mac."""
    import json
    import subprocess
    import tempfile
    cache_f = os.path.join(CONFIG_DIR, OCR_CACHE)

    def leer_cache():
        try:
            with open(cache_f, encoding="utf-8") as fh:
                return json.load(fh)
        except (OSError, ValueError):
            return {}
    clave = {r: f"{os.path.relpath(r, UNIDAD).replace(os.sep, '/')}|{os.path.getsize(r)}" for r in rutas}
    cache = leer_cache()
    faltan = [r for r in rutas if clave[r] not in cache]
    if faltan and _sys.platform == "darwin":
        with tempfile.TemporaryDirectory() as td:
            lista, sal = os.path.join(td, "lista.txt"), os.path.join(td, "salida.jsonl")
            with open(lista, "w", encoding="utf-8") as fh:
                fh.write("\n".join(faltan) + "\n")
            try:
                subprocess.run(["osascript", "-l", "JavaScript", os.path.join(os.path.dirname(os.path.abspath(__file__)), "ocr_boletas.js"),
                                lista, sal], check=True, capture_output=True, timeout=600)
                with open(sal, encoding="utf-8") as fh:
                    nuevos = {clave[d["ruta"]]: d["texto"] for d in map(json.loads, fh.read().split("\n")[:-1])}
            except (OSError, ValueError, KeyError, subprocess.SubprocessError):
                nuevos = {}
        if nuevos:
            cache = {**leer_cache(), **nuevos}
            try:
                os.makedirs(os.path.dirname(cache_f), exist_ok=True)
                tmp = f"{cache_f}.{os.getpid()}.tmp"
                with open(tmp, "w", encoding="utf-8") as fh:
                    json.dump(cache, fh, ensure_ascii=False, indent=0)
                os.replace(tmp, cache_f)
            except OSError:
                pass
    return {r: cache.get(clave[r], "") for r in rutas}


BOLETAS = []   # renglones de boletas que entraron al ejercicio (hoja "Tasas municipales")


def boletas_tasas(hasta=12):
    """Seguridad e Higiene, Publicidad y Propaganda y Marquesinas por mes, desde las boletas en PDF (reunión del 15/12/2026).
    Busca en todas las carpetas de mes (y su TSH), desde un mes antes del ejercicio hasta hoy: el mes lo da el período de
    la boleta. Devuelve dict(seh, pub, marq: [12]; notas, avisos, trimestral, a_pagar(fecha))."""
    ini = MESES_AAAAMM[0]
    ant = f"{int(ini[:4]) - 1}12" if ini[4:] == "01" else f"{int(ini) - 1}"
    dirs = {}
    for base in (IMP, *glob.glob(os.path.join(IMP, "20[0-9][0-9]"))):
        for d in (os.listdir(base) if os.path.isdir(base) else ()):
            if _re.fullmatch(r"20\d{4}", d) and d >= ant and os.path.isdir(os.path.join(base, d)):
                dirs.setdefault(os.path.join(base, d), d)
    clave = _re.compile(r"tsh|ths|seh|sshh|pyp|publicidad|marquesina|seguridad e hig|anuncio|-ap-")   # "THS": error de tipeo repetido; "AP": anuncios publicitarios (CABA)
    arch = []
    for base in (IMP, *glob.glob(os.path.join(IMP, "20[0-9][0-9]"))):   # sueltas en la carpeta del año: "AAAAMM-PYP-BOLETA…"
        for f in sorted(os.listdir(base)) if os.path.isdir(base) else ():
            fl = _sin_tildes(f.lower())
            if _re.match(r"20\d{4}\D", f) and f[:6] >= ant and fl.endswith(".pdf") and clave.search(fl):
                arch.append((f[:6], os.path.join(base, f)))
    for d in sorted(dirs, key=lambda x: dirs[x]):
        for base in (os.path.join(d, "TSH"), d):
            for f in sorted(os.listdir(base)) if os.path.isdir(base) else ():
                fl = _sin_tildes(f.lower())
                if fl.endswith(".pdf") and (clave.search(fl) or base != d):
                    arch.append((dirs[d], os.path.join(base, f)))
    txt = {p: _pdf_texto(p) or "" for _, p in arch}
    img = [p for p, t in txt.items() if len(t.strip()) < 30 and not boletas.es_ddjj("", os.path.basename(p))]
    txt.update(_ocr_boletas(img) if img else {})
    ren, avisos, vistos = [], [], set()
    for m, p in arch:
        f, t = os.path.basename(p), txt[p]
        if boletas.es_ddjj(t, f):
            continue
        r = boletas.leer(t)
        if not r and not boletas.en_cero(t) and clave.search(_sin_tildes(f.lower())):
            avisos.append(f"{m}: {f} sin importe legible ({'impresa como imagen' if p in img else 'otro formato'})")
        if r and r[0]["control"] is False:
            avisos.append(f"{m}: {f} el total leído ({sum(x['importe'] for x in r):,.2f}) no coincide con el código de barras, revisar")
        for x in r:
            ren.append(dict(x, ruta=p, archivo=f, carpeta=m, ocr=p in img))
    ren, reemp, ajenas = boletas.agrupar(ren)
    avisos += [f"{x['carpeta']}: {x['archivo']} es de otra cuenta municipal ({x['cuenta']}): no se sumó, revisar si está en la carpeta equivocada" for x in ajenas]
    out = {k: [None] * 12 for k in ("seh", "pub", "marq")}
    BOLETAS.clear()
    for x in ren:
        if x["periodo"] not in MESES_AAAAMM[:hasta]:
            continue
        i = MESES_AAAAMM.index(x["periodo"])
        out[x["tipo"]][i] = round((out[x["tipo"]][i] or 0.0) + x["importe"], 2)
        VINCULO.setdefault(({"seh": "SEH", "pub": "PUB", "marq": "MARQ"}[x["tipo"]], i), (x["ruta"], None))
        BOLETAS.append(x)
    pub = {x["periodo"][4:] for x in ren if x["tipo"] == "pub"}
    out.update(avisos=avisos, reemplazadas=reemp, trimestral=bool(pub) and pub <= {"03", "06", "09", "12"},
               a_pagar=lambda corte: round(sum(x["importe"] for x in ren if x["periodo"] <= corte[:6] and x["vto"] > corte), 2))
    return out


# El Balance NO lee el EERR: ventas, IIBB, IVA prorrateo, Seguridad e Higiene y Publicidad salen del papel de
# liquidaciones que usa el equipo (AAAA00-liquidaciones-…xlsx, hoja EERR). Si al papel del equipo le falta el mes,
# del papel AUTOMATICO (celda amarilla); si el mes no está en ningún papel de liquidaciones (p. ej. meses de 2025),
# del papel de trabajo mensual (celda naranja).
LIQ_CONC = {"VENTAS EXENTAS": "Ventas exentas y no gravadas", "VENTAS EXENTAS Y NO GRAVADAS": "Ventas exentas y no gravadas",
            "VENTAS GRAVADAS": "Ventas gravadas", "IIBB": "IIBB", "IVA PRORRATEO": "IVA Prorrateo",
            "SEGURIDAD E HIGIENE": "Seguridad e Higiene", "PUBLICIDAD": "Publicidad"}
CERO_ES_FALTA = ("Ventas exentas y no gravadas", "Ventas gravadas", "IIBB")  # en estos, 0 = mes sin cargar
LIQ_ORIGEN = {}  # concepto -> [12 x (origen, archivo)]: origen "" (papel del equipo) | "AUTOMATICO" | "TRABAJO"
# Vínculos a la fuente (03/12/2026): (clave, índice de mes) -> (archivo, celda o None). Claves: concepto del papel de
# liquidaciones, "COMPRAS", "PUB", "MARQ", "MATR", "SIND". armar_balance los pone como hipervínculo en cada importe.
VINCULO = {}
_CELDA_LIQ = {}   # (archivo, aaaamm, concepto) -> "'EERR'!B9"
_CELDA_TRAB = {}  # (archivo, concepto) -> "'hoja'!C8"


def _papeles_liquidaciones():
    """[(ruta, es_automatico)] de los papeles de liquidaciones de la sociedad (01-Impuestos Mensuales y sus carpetas de año)."""
    out = []
    for base in [IMP] + [os.path.join(IMP, d) for d in os.listdir(IMP) if _re.fullmatch(r"20\d\d", d)]:
        if not os.path.isdir(base):
            continue
        for f in os.listdir(base):
            fl = _sin_tildes(f.lower())
            if (fl.endswith(".xlsx") and "liquidaciones" in fl and not f.startswith("~$")
                    and not _re.search(r"no va|no usar", fl)):
                out.append((os.path.join(base, f), "automatico" in fl))
    return sorted(out, key=lambda x: (x[1], os.path.basename(x[0])))


def _leer_hoja_eerr_liq(path):
    """{(aaaamm, concepto): valor} de la hoja EERR de un papel de liquidaciones. El mes de cada columna se toma
    de la hoja a la que apuntan las fórmulas ('MM-AAAA'!), no del encabezado (hay encabezados copiados)."""
    try:
        wv = openpyxl.load_workbook(path, data_only=True)
        wf = openpyxl.load_workbook(path)
    except Exception:
        return {}
    h = next((x for x in wv.sheetnames if x.strip().lower() == "eerr"), None)
    if not h:
        return {}
    ef, ev = wf[h], wv[h]
    hdr = next((r for r in range(1, 20) if _sin_tildes(str(ef.cell(r, 1).value or "")).strip().upper() == "CONCEPTO"), None)
    if not hdr:
        return {}
    cols = {}
    for c in range(2, 16):
        cnt = collections.Counter(f"{x[2]}{x[1]}" for r in range(hdr + 1, min(ef.max_row, hdr + 70) + 1)
                                  if isinstance(ef.cell(r, c).value, str) for x in _re.finditer(r"'(\d{2})-(\d{4})'!", ef.cell(r, c).value))
        if cnt:
            cols[c] = cnt.most_common(1)[0][0]
        elif hasattr(ef.cell(hdr, c).value, "year"):
            cols[c] = f"{ef.cell(hdr, c).value.year}{ef.cell(hdr, c).value.month:02d}"
    out = {}
    for r in range(hdr + 1, min(ef.max_row, hdr + 70) + 1):
        lab = LIQ_CONC.get(_sin_tildes(str(ef.cell(r, 1).value or "")).strip().upper())
        if not lab:
            continue
        for c, p in cols.items():
            v = ev.cell(r, c).value
            if isinstance(v, (int, float)):
                if (p, lab) not in out:
                    _CELDA_LIQ[(path, p, lab)] = f"'{h}'!{openpyxl.utils.get_column_letter(c)}{r}"
                out.setdefault((p, lab), round(float(v), 2))
    return out


def _num_tras(row, etiqueta_idx):
    """Primer número a la derecha de la etiqueta (o a la izquierda si no hay)."""
    der = [x for x in row[etiqueta_idx + 1:] if isinstance(x, (int, float))]
    if der:
        return der[0]
    izq = [x for x in row[:etiqueta_idx] if isinstance(x, (int, float))]
    return izq[-1] if izq else None


def papel_trabajo_liq(aaaamm):
    """Ventas, IIBB, IVA prorrateo y Seguridad e Higiene del papel de trabajo MENSUAL (para los meses que no están en
    ningún papel de liquidaciones). Dos formatos: el de hojas LIQUI / tasas-IIBB y el de etapas 1-2 (Ventas portal iva
    con cuadro TOTAL VENTAS e imputacion compras). Lo que el papel no trae queda sin dato. -> ({concepto: valor}, archivo)"""
    ctrl = os.path.join(IMP, "controles", aaaamm)  # copias de la etapa 1 (solo ventas), último recurso
    extra = sorted(os.path.join(ctrl, f) for f in os.listdir(ctrl) if _parece_papel(f)) if os.path.isdir(ctrl) else []
    for p in _papeles_mes(aaaamm) + extra:
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        except Exception:
            continue
        d = {}
        for n in wb.sheetnames:
            rows = list(wb[n].iter_rows(values_only=True))
            for i, r in enumerate(rows):
                for j, x in enumerate(r):
                    if not isinstance(x, str):
                        continue
                    t = _sin_tildes(x).strip().upper()
                    loc = f"'{n}'!{openpyxl.utils.get_column_letter(j + 1)}{i + 1}"
                    if t == "TOTAL VENTAS" and "Ventas gravadas" not in d:          # cuadro de 'Ventas portal iva'
                        nums = [y for y in r[j + 1:] if isinstance(y, (int, float))]
                        if len(nums) >= 2:
                            d["Ventas gravadas"], d["Ventas exentas y no gravadas"] = nums[0], nums[1]
                            _CELDA_TRAB[(p, "Ventas gravadas")] = _CELDA_TRAB[(p, "Ventas exentas y no gravadas")] = loc
                    elif t == "NETO GRAVADO" and j + 1 < len(r) and _sin_tildes(str(r[j + 1] or "")).strip().upper() == "EXENTO" \
                            and "Ventas gravadas" not in d and i + 1 < len(rows):      # hoja tasas-IIBB
                        sig = rows[i + 1]
                        if isinstance(sig[j], (int, float)) and isinstance(sig[j + 1], (int, float)):
                            d["Ventas gravadas"], d["Ventas exentas y no gravadas"] = sig[j], sig[j + 1]
                            _CELDA_TRAB[(p, "Ventas gravadas")] = _CELDA_TRAB[(p, "Ventas exentas y no gravadas")] = loc
                    elif t.startswith("IMP DET IIBB") and "IIBB" not in d:
                        izq = [y for y in r[:j] if isinstance(y, (int, float))]
                        if izq:
                            d["IIBB"] = izq[-1]
                            _CELDA_TRAB[(p, "IIBB")] = loc
                    elif t.startswith("IVA SERVICIOS NO COMPUTABLE") and "IVA Prorrateo" not in d:
                        v = _num_tras(r, j)
                        if v is not None:
                            d["IVA Prorrateo"] = v
                            _CELDA_TRAB[(p, "IVA Prorrateo")] = loc
                    elif (t.startswith("SEH") or t.startswith("SEGURIDAD E HIGIENE")) and "Seguridad e Higiene" not in d and n.lower().startswith("tasas"):
                        izq = [y for y in r[:j] if isinstance(y, (int, float))]
                        if izq:
                            d["Seguridad e Higiene"] = izq[-1] + sum(y for y in r[j + 1:] if isinstance(y, (int, float)))
                            _CELDA_TRAB[(p, "Seguridad e Higiene")] = loc
        if "Ventas gravadas" not in d:
            v = _ventas_de_hoja(wb)
            if v:
                d.update(v)
                _CELDA_TRAB[(p, "Ventas gravadas")] = _CELDA_TRAB[(p, "Ventas exentas y no gravadas")] = "'Ventas portal iva'!A1"
        if d:
            return {k: round(float(v), 2) for k, v in d.items()}, p
    return {}, None


def _ventas_de_hoja(wb):
    """Ventas del mes sumando los comprobantes de la hoja 'Ventas portal iva' (cuando los totales del papel son
    fórmulas sin calcular): gravadas = neto gravado; exentas = no gravado + exento + neto al 0 %."""
    n = next((x for x in wb.sheetnames if x.strip().lower() == "ventas portal iva"), None)
    if not n:
        return None
    rows = wb[n].iter_rows(values_only=True)
    h = {str(k).strip().upper(): i for i, k in enumerate(next(rows)) if k}
    if "IMPORTE TOTAL" not in h:
        return None
    g = lambda r, k: _num(r[h[k]]) if k in h and h[k] < len(r) else 0
    gr = ex = 0.0
    hay = False
    for r in rows:
        if not r or not hasattr(r[0], "year"):
            continue
        hay = True
        t_neto = g(r, "TOTAL NETO GRAVADO")  # incluye el neto al 0 %, que va a exentas: se resta para no contarlo en las dos
        neto = (t_neto - g(r, "NETO GRAVADO IVA 0%")) if t_neto else sum(g(r, f"NETO GRAVADO IVA {a}") for a in ("2,5%", "5%", "10,5%", "21%", "27%"))
        gr += neto
        ex += g(r, "IMPORTE NO GRAVADO") + g(r, "IMPORTE EXENTO") + g(r, "NETO GRAVADO IVA 0%")
    return {"Ventas gravadas": gr, "Ventas exentas y no gravadas": ex} if hay else None


def liquidaciones():
    """{concepto: [12 valores]} para el Balance: papel del equipo → AUTOMATICO → papel de trabajo mensual.
    Deja en LIQ_ORIGEN de dónde salió cada celda y devuelve también las notas por archivo."""
    equipo, auto = {}, {}
    arch_eq, arch_auto = [], []
    for p, es_auto in _papeles_liquidaciones():
        d = _leer_hoja_eerr_liq(p)
        destino = auto if es_auto else equipo
        for k, v in d.items():
            destino.setdefault(k, (v, p))
        (arch_auto if es_auto else arch_eq).append(p)
    vals, notas = {}, []
    LIQ_ORIGEN.clear()
    trabajo = {}
    for c in set(LIQ_CONC.values()):
        vals[c], LIQ_ORIGEN[c] = [None] * 12, [("", None)] * 12
    for i, m in enumerate(MESES_AAAAMM):
        for c in vals:
            def tiene(x):
                return x is not None and (abs(x[0]) > 0.004 or c not in CERO_ES_FALTA)
            e, a = equipo.get((m, c)), auto.get((m, c))
            if tiene(e) and not (abs(e[0]) <= 0.004 and a and abs(a[0]) > 0.004):
                vals[c][i], LIQ_ORIGEN[c][i] = e[0], ("", e[1])
            elif a and abs(a[0]) > 0.004:
                vals[c][i], LIQ_ORIGEN[c][i] = a[0], ("AUTOMATICO", a[1])
            else:
                if m not in trabajo:
                    trabajo[m] = papel_trabajo_liq(m)
                t, pt = trabajo[m]
                if c in t:
                    vals[c][i], LIQ_ORIGEN[c][i] = t[c], ("TRABAJO", pt)
                elif e is not None and c not in CERO_ES_FALTA:
                    vals[c][i], LIQ_ORIGEN[c][i] = e[0], ("", e[1])
    for c in vals:
        for i, m in enumerate(MESES_AAAAMM):
            o, p = LIQ_ORIGEN[c][i]
            if p and vals[c][i] is not None:
                VINCULO[(c, i)] = (p, _CELDA_TRAB.get((p, c)) if o == "TRABAJO" else _CELDA_LIQ.get((p, m, c)))
    notas = ([f"papel del equipo: {os.path.relpath(p, IMP)}" for p in arch_eq] +
             [f"AUTOMATICO: {os.path.relpath(p, IMP)}" for p in arch_auto])
    return vals, notas


def matricula_tys():
    """Matrícula Colegio por mes desde el resumen de Gastos Varios de Zetti (T&S)."""
    out, notas = [None] * 12, []
    for i, m in enumerate(MESES_AAAAMM):
        base = _mes_dir(m)
        f = os.path.join(base, f"{m} - ZETTI - GASTOS VARIOS.xlsx") if base else ""
        if not os.path.exists(f):
            continue
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        tot = 0.0
        for k_, r in enumerate(wb["Resumen"].iter_rows(values_only=True), 1):
            if len(r) > 3 and isinstance(r[1], str) and r[1].lower().startswith("matricula") and isinstance(r[3], (int, float)):
                VINCULO.setdefault(("MATR", i), (f, f"'Resumen'!D{k_}"))
                tot += r[3]
                notas.append(f"{m}: {r[0]} {r[3]:,.2f}")
        out[i] = tot
    return out, notas


SIND_CLAVES = ("FATFA", "OSPF", "ADEF")


def _sind_concepto(nombre):
    n = nombre.upper()
    return next((k for k in SIND_CLAVES if k in n), None)


def sindicatos_mes():
    """FATFA, OSPF y ADEF pagados por mes (Gastos Varios de Zetti, hoja Resumen).
    Devuelve (total por mes [12], {concepto: [12]}, notas). Van en su propia línea del Balance:
    no están en el F.931 (sueldos) ni en el libro de compras."""
    tot, por, notas = [None] * len(MESES_AAAAMM), {k: [None] * len(MESES_AAAAMM) for k in SIND_CLAVES}, []
    for i, m in enumerate(MESES_AAAAMM):
        base = _mes_dir(m)
        f = os.path.join(base, f"{m} - ZETTI - GASTOS VARIOS.xlsx") if base else ""
        if not f or not os.path.exists(f):
            continue
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        t = 0.0
        for k_, r in enumerate(wb["Resumen"].iter_rows(values_only=True), 1):
            k = _sind_concepto(r[0]) if r and isinstance(r[0], str) else None
            if k and len(r) > 3 and isinstance(r[3], (int, float)):
                VINCULO.setdefault(("SIND", i), (f, f"'Resumen'!D{k_}"))
                por[k][i] = (por[k][i] or 0) + r[3]
                t += r[3]
                notas.append(f"{m}: {r[0].strip()} {r[3]:,.2f}")
        tot[i] = t
    return tot, por, notas


def sind_faltantes(presentes):
    """Lo que falta de lo esperable: OSPF siempre, y un sindicato (FATFA o ADEF, según la sociedad)."""
    f = [] if "OSPF" in presentes else ["OSPF"]
    if "FATFA" not in presentes and "ADEF" not in presentes:
        f.append("FATFA o ADEF")
    return f


def sindicatos_tys():
    """Deuda sindical de referencia: el último pago de CADA concepto (FATFA, OSPF, ADEF) en T&S.
    Antes se tomaba solo el último mes con alguno y se perdía el concepto que ese mes no tenía.
    Devuelve (total, mes más viejo usado = corte, detalle por concepto)."""
    _, por, _ = sindicatos_mes()
    tot, meses, det = 0.0, [], []
    for k in SIND_CLAVES:
        ult = next(((MESES_AAAAMM[i], v) for i, v in reversed(list(enumerate(por[k]))) if v), None)
        if ult:
            tot += ult[1]
            meses.append(ult[0])
            det.append(f"{k} {ult[0][4:]}/{ult[0][:4]} {ult[1]:,.2f}")
    return (tot or None), (min(meses) if meses else None), det


# Tasa municipal por servicios generales / ABL (pedido 03/12/2026): línea aparte de S&H, PyP y Marquesinas.
# Conceptos de T&S: MUNICIPAL QUILMES / AVELLANEDA / FCIO VARELA, MUNICIPALIDAD ..., IMPUESTO MUNICIPAL, ABL y
# AGIP INMOBILIARIO Y ABL (CABA: AGIP cobra inmobiliario y ABL en la misma boleta).
_MUNI_RE = _re.compile(r"^MUNICIPAL|IMPUESTO MUNICIPAL|\bABL\b", _re.I)


def municipal_mes():
    """Municipalidad (ABL y servicios generales) pagada por mes (Gastos Varios de Zetti, hoja Resumen).
    Devuelve (total por mes [12], notas)."""
    tot, notas = [None] * len(MESES_AAAAMM), []
    for i, m in enumerate(MESES_AAAAMM):
        base = _mes_dir(m)
        f = os.path.join(base, f"{m} - ZETTI - GASTOS VARIOS.xlsx") if base else ""
        if not f or not os.path.exists(f):
            continue
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        t = 0.0
        for k_, r in enumerate(wb["Resumen"].iter_rows(values_only=True), 1):
            if (r and isinstance(r[0], str) and len(r) > 3 and isinstance(r[3], (int, float))
                    and (_MUNI_RE.search(r[0].strip()) or str(r[1] or "").startswith("Municipalidad"))):
                VINCULO.setdefault(("MUNI", i), (f, f"'Resumen'!D{k_}"))
                t += r[3]
                notas.append(f"{m}: {r[0].strip()} {r[3]:,.2f}")
        tot[i] = t
    return tot, notas


# Gastos bancarios (pedido 03/12/2026): ÚNICA fuente = los extractos del banco pasados por extractico-bva
# (extractos_<banco>_<soc>_<AAAAMM>[_a_<AAAAMM>][_cta...]-depurados.xlsx, hoja Extractos, columna imputacion).
# Se suma lo imputado "Comisiones y gastos" (débito = gasto, crédito = reintegro). El mes es el período descargado
# (el del nombre del archivo, criterio de extractico); en los archivos de varios meses (--unico), el de cada movimiento.
_DEP_RE = _re.compile(r"^extractos_(.+?)_(20\d{4})(?:_a_(20\d{4}))?(?:_cta[^-]*)?-depurados\.xlsx$", _re.I)
GB_IMPUTACIONES = ("comisiones y gastos",)
# Interés por descubierto / adelanto en cuenta (17/12/2026). Hipotecario: 'N/D - INTER.ADEL.CC S/ACUERD' figura como
# Proveedores en los extractos depurados antes de la corrección del diccionario de extractico: se reconoce por el concepto.
_INT_DESC = _re.compile(r"INTER\.?\s*ADEL|INTERES\w*\s+(?:POR\s+)?(?:DESCUBIERTO|SALDO\s+DEUDOR)", _re.I)
_CACHE_EXTR = {}


def _es_gasto_banco(im, desc):
    return im in GB_IMPUTACIONES


def _es_interes_banco(im, desc):
    return im == "intereses" or bool(_INT_DESC.search(_sin_tildes(str(desc or ""))))


def _carpetas_bancos():
    """Carpetas de banco de la sociedad (03-Bancos y Conciliaciones, o 05- Bancos en las que tienen esa)."""
    out = []
    for x in sorted(os.listdir(SOC_DIR)):
        b = os.path.join(SOC_DIR, x)
        if "banco" in x.lower() and os.path.isdir(b):
            out += [os.path.join(b, y) for y in sorted(os.listdir(b))
                    if os.path.isdir(os.path.join(b, y)) and y.upper() != "FCI" and not y.startswith(("_", "."))]
    return out


_NO_EXTRACTO = ("acta_", "prestamo", "consolidad", "idyc", "cuadro", "resumen fci")
_CTA_RE = _re.compile(r"cta[\s._-]*([\d][\d\s._/-]*\d)", _re.I)
_MESES_TXT = {m: k for k, m in enumerate(("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
                                          "septiembre", "octubre", "noviembre", "diciembre"), 1)}


def _mes_de(v):
    """AAAAMM de una fecha de extracto: datetime, 'dd/mm/aa', 'dd/mm/aaaa' o 'aaaa-mm-dd' (None si no se entiende)."""
    if hasattr(v, "year") and hasattr(v, "month"):
        return f"{v.year:04d}{v.month:02d}"
    t = str(v or "").strip()
    m = _re.match(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})\b", t)
    if m:
        a = m.group(3)
        return f"{'20' + a if len(a) == 2 else a}{int(m.group(2)):02d}"
    m = _re.match(r"(\d{4})-(\d{2})-\d{2}", t)
    return f"{m.group(1)}{m.group(2)}" if m else None


_BANCOS_TXT = (("galicia", "GALICIA"), ("comafi", "COMAFI"), ("santander", "SANTANDER"), ("hipotecario", "HIPOTECARIO"),
               ("macro", "MACRO"), ("nacion", "NACION"), ("bbva", "BBVA"), ("frances", "FRANCES"),
               ("patagonia", "PATAGONIA"), ("provincia", "PROVINCIA"), ("credicoop", "CREDICOOP"), ("icbc", "ICBC"))


def _fecha_de(v):
    """date de una fecha de extracto (None si no se entiende)."""
    if hasattr(v, "year") and hasattr(v, "month"):
        return date(v.year, v.month, v.day)
    t = str(v or "").strip()
    m = _re.match(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})\b", t)
    d = (int(m.group(3)) + (2000 if len(m.group(3)) == 2 else 0), int(m.group(2)), int(m.group(1))) if m else None
    if not d:
        m = _re.match(r"(\d{4})-(\d{2})-(\d{2})", t)
        d = tuple(int(x) for x in m.groups()) if m else None
    try:
        return date(*d) if d else None
    except ValueError:
        return None


def _banco_txt(texto):
    t = unicodedata.normalize("NFD", texto or "").encode("ascii", "ignore").decode().lower()
    return next((b for k, b in _BANCOS_TXT if k in t), None)


def _cta(texto):
    m = _CTA_RE.search(texto or "")
    return _re.sub(r"\D", "", m.group(1)) if m else ""


def _hojas_extracto(ruta):
    """[(hoja, cuenta, [(mes, importe, imputacion, descripcion, fecha, saldo)])] de las hojas con el formato de extractico
    (encabezado con fecha, importe e imputacion), cualquiera sea el nombre del archivo o de la hoja."""
    if ruta in _CACHE_EXTR:
        return _CACHE_EXTR[ruta]
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    out = []
    try:
        for ws in wb.worksheets:
            filas = ws.iter_rows(values_only=True)
            hdr = [str(h or "").strip().lower() for h in next(filas, None) or []]
            if not {"importe", "imputacion", "fecha"} <= set(hdr):
                continue
            ci, cm, cf = hdr.index("importe"), hdr.index("imputacion"), hdr.index("fecha")
            cd, cs = (hdr.index(k) if k in hdr else None for k in ("descripcion", "saldo"))
            movs = []
            for r in filas:
                if not r or len(r) <= max(ci, cm, cf):
                    continue
                x = _mes_de(r[cf])
                if x:
                    movs.append((x, r[ci], str(r[cm] or "").strip().lower(), r[cd] if cd is not None else "",
                                 _fecha_de(r[cf]), r[cs] if cs is not None and cs < len(r) else None))
            out.append((ws.title, _cta(ws.title), movs))
    finally:
        wb.close()
    _CACHE_EXTR[ruta] = out
    return out


def gastos_bancarios():
    """Comisiones y gastos por mes. Ver _de_extractos."""
    return _de_extractos(_es_gasto_banco, "BANCO")


def intereses_descubierto():
    """Intereses por descubierto por mes, de los mismos extractos (17/12/2026). Ver _de_extractos."""
    return _de_extractos(_es_interes_banco, "DESCUB")


def impuesto_ley_25413(cual):
    """Impuesto Ley 25.413 por mes, de los mismos extractos (17/12/2026); las devoluciones restan. `cual` = "debito" o
    "credito" (22/12/2026: van en dos líneas). Ver _de_extractos."""
    return _de_extractos(lambda im, desc: im == f"impuesto al {cual}", f"LEY25413-{cual}")


# Parte del impuesto que se computa contra Ganancias según la categoría MiPyME (Ley 27.264, art. 6; Decreto 380/2001, art. 13
# del anexo, texto del Decreto 409/2018). Mediana = 60% solo en el tramo 1 de la industria manufacturera; el resto, régimen general.
LEY_GENERAL = 0.33
LEY_CATEGORIAS = {"MICRO": 1.0, "PEQUEÑA": 1.0, "MEDIANA TRAMO 1 INDUSTRIA": 0.60, "GENERAL": LEY_GENERAL}


def ley_25413(cfg, saldo_anterior, hay_comparativo):
    """Reglas del 22/12/2026 para el Impuesto Ley 25.413. Devuelve un dict con lo que va al Balance:
      ejercicio en curso: débito y crédito por separado × % de la categoría MiPyME, menos lo usado para pagar anticipos (SCT);
      ejercicio anterior: saldo del balance legalizado − lo usado en la DDJJ de Ganancias; del remanente, 33% a crédito.
    Lo que no se computa (el resto del remanente y la parte no computable del ejercicio) va a la cuenta 'Impuesto Ley 25.413'."""
    r2 = lambda v: None if v is None else round(v, 2)
    cat = str(cfg.get("categoria") or "").upper().strip()
    if cat and cat not in LEY_CATEGORIAS:
        raise SystemExit(f"ley_25413: categoría desconocida '{cat}'. Valen: {', '.join(LEY_CATEGORIAS)}")
    pct = cfg.get("computable", LEY_CATEGORIAS.get(cat, 1.0))
    n = len(MESES_AAAAMM)
    out = {"pct": pct, "categoria": cat, "lados": {}, "resultado": [0.0] * n}
    usado = cfg.get("usado_anticipos") or {}
    for cual in ("credito", "debito"):
        meses, cubre, por, _ = impuesto_ley_25413(cual)
        tot = sum(v or 0 for v in meses)
        out["lados"][cual] = {"total": r2(tot), "usado": usado.get(cual, 0) or 0, "por": por,
                              "valor": r2(tot * pct - (usado.get(cual, 0) or 0)) if cubre else None}
        out["cubre"] = cubre
        out["resultado"] = [a + (v or 0) * (1 - pct) for a, v in zip(out["resultado"], meses)]
    # ejercicio anterior
    sal = cfg["saldo_anterior"] if "saldo_anterior" in cfg else saldo_anterior if hay_comparativo else None
    if hay_comparativo and sal is None:
        sal = 0.0
    dj = cfg.get("usado_ddjj")
    out["ant"] = {"saldo": sal, "usado": dj, "remanente": None, "valor": None, "perdida": 0.0, "exceso": 0.0}
    if sal is not None and (dj is not None or not sal):
        rem = round(sal - (dj or 0), 2)
        out["ant"].update(remanente=max(rem, 0.0), exceso=max(-rem, 0.0), valor=r2(max(rem, 0.0) * LEY_GENERAL))
        out["ant"]["perdida"] = r2(max(rem, 0.0) - out["ant"]["valor"])
    out["resultado"] = [r2(v) for v in out["resultado"]]
    return out


def _de_extractos(elige, clave):
    """Suma por mes los movimientos que 'elige' de los extractos depurados con extractico.
    Devuelve (total por mes [12], {banco: set(meses con extracto)}, {banco: [12] gasto}, notas).

    Desde la 0.5.19 (pedido de Victoria, 15/12/2026) reconoce el extracto por su CONTENIDO y no solo por el
    nombre: primero los extractos_<banco>_<soc>_<AAAAMM>...-depurados.xlsx (mes = periodo del nombre, criterio
    de extractico) y despues cualquier otro Excel de la carpeta del banco con una hoja de formato extractico
    (hoja 'Extractos' con fecha, importe e imputacion): CUIT_BANCO_AAAA_extractos_depurados, mes en letras,
    'Octubre 25 - Agosto 26' (depurar --unico), drive-download-.../. En esos el mes es el de cada movimiento y
    solo suman los meses que ningun archivo anterior del mismo banco y cuenta ya cubrio (no cuenta dos veces).
    Los Excel con hoja 'Extracto', 'BBVA', 'Cta ...' (armados sin los scripts) NO se toman: van a las notas."""
    n = len(MESES_AAAAMM)
    tot, cubre, por = [None] * n, {}, {}
    usados, parecidos, notas_v = {}, [], []   # (banco, cuenta) -> meses ya tomados

    def tomado(banco, cta, x):
        return any(b == banco and x in ms and (c == cta or not c or not cta) for (b, c), ms in usados.items())

    def sumar(banco, x, imp_, ruta, celda):
        i = MESES_AAAAMM.index(x)
        tot[i] = tot[i] or 0.0
        por.setdefault(banco, [None] * n)
        por[banco][i] = por[banco][i] or 0.0
        VINCULO.setdefault((clave, i), (ruta, celda))
        if imp_ is not None:
            tot[i] -= imp_
            por[banco][i] -= imp_

    for bp in _carpetas_bancos():
        banco = os.path.basename(bp).upper()
        estandar, otros = [], []
        for root, dirs, files in os.walk(bp):
            dirs[:] = [d for d in dirs if d not in ("_anteriores", "Inversiones", "FCI") and not d.startswith((".", "_"))]
            for f in sorted(files):
                if f.startswith(("~$", ".")) or not f.lower().endswith((".xlsx", ".xlsm")):
                    continue
                ruta = os.path.join(root, f)
                m = _DEP_RE.match(f)
                if m:
                    estandar.append((ruta, m))
                elif not any(k in f.lower() for k in _NO_EXTRACTO):
                    otros.append(ruta)
        # 1) nombre estandar de extractico: el mes es el periodo del nombre. Primero los de un mes; el de un rango
        # (AAAAMM_a_AAAAMM) solo aporta los meses que no tienen su archivo mensual de la MISMA cuenta (17/12/2026:
        # una sociedad tenía los dos y el gasto se sumaba dos veces)
        for ruta, m in sorted(estandar, key=lambda y: bool(y[1].group(3))):
            a, z = m.group(2), m.group(3)
            try:
                hojas = [h for h in _hojas_extracto(ruta) if h[0] == "Extractos"]
            except Exception:
                continue
            if not hojas:
                continue
            cta = _cta(os.path.basename(ruta))
            rango = [x for x in MESES_AAAAMM if a <= x <= (z or a) and not (z and x in usados.get((banco, cta), ()))]
            for x in rango:
                cubre.setdefault(banco, set()).add(x)
                usados.setdefault((banco, cta), set()).add(x)
                sumar(banco, x, None, ruta, "'Extractos'!A1")
            for x_mov, imp_, im, desc, *_ in hojas[0][2]:
                if not elige(im, desc) or not isinstance(imp_, (int, float)):
                    continue
                x = x_mov if z else a
                if x in MESES_AAAAMM and (not z or x in rango):
                    sumar(banco, x, imp_, ruta, "'Extractos'!A1")
        # 2) otros nombres: reconocidos por el contenido, mes de cada movimiento, sin repetir meses ya cubiertos
        for ruta in sorted(otros, key=lambda r: -os.path.getmtime(r)):
            try:
                hojas = _hojas_extracto(ruta)
            except Exception:
                continue
            if not hojas:
                continue
            # carpeta que no es de un banco (p. ej. drive-download-...): el banco sale del nombre del archivo
            banco = os.path.basename(bp).upper() if _banco_txt(os.path.basename(bp)) else \
                (_banco_txt(os.path.basename(ruta)) or os.path.basename(bp).upper())
            # Solo la hoja 'Extractos' que escribe extractico: los Excel con hoja 'Extracto', 'BBVA', 'Cta ...'
            # se armaron sin los scripts (algunos con imputaciones o fechas mal, p. ej. sueldos como comisiones)
            if not any(h[0] == "Extractos" for h in hojas):
                parecidos.append(f"{banco}: {os.path.relpath(ruta, bp)}")
                continue
            nuevos = set()
            for hoja, cta_h, movs in [h for h in hojas if h[0] == "Extractos"]:
                cta = cta_h or _cta(os.path.relpath(ruta, bp))
                meses = {x for x, *_ in movs if x in MESES_AAAAMM and not tomado(banco, cta, x)}
                for x in meses:
                    sumar(banco, x, None, ruta, f"'{hoja}'!A1")
                for x, imp_, im, desc, *_ in movs:
                    if x in meses and elige(im, desc) and isinstance(imp_, (int, float)):
                        sumar(banco, x, imp_, ruta, f"'{hoja}'!A1")
                if meses:
                    usados.setdefault((banco, cta), set()).update(meses)
                    cubre.setdefault(banco, set()).update(meses)
                    nuevos |= meses
            if nuevos:
                notas_v.append(f"{banco}: {os.path.relpath(ruta, bp)} (nombre fuera del estandar, meses "
                               + ", ".join(f"{x[4:]}/{x[2:4]}" for x in sorted(nuevos)) + ")")
    notas = [f"{b}: " + ", ".join(f"{MESES_AAAAMM[i][4:]}/{MESES_AAAAMM[i][2:4]} {v:,.2f}" for i, v in enumerate(vs) if v)
             for b, vs in sorted(por.items())]
    if notas_v:
        notas.append("Tomados por el contenido: " + "; ".join(notas_v))
    if parecidos:
        notas.append("NO tomados (Excel con columnas de extracto pero sin la hoja 'Extractos' de extractico: "
                     "pasar los PDF por extractico-bva): " + "; ".join(parecidos))
    return tot, cubre, por, notas


def facturas_banco_en_extracto(valores, cubre):
    """Facturas del banco del libro de compras con cuenta INTERESES PAGADOS (17/12/2026): son la comisión más el interés de
    descubierto del mes, y los dos ya salen del extracto. Con el extracto de ese banco y mes se excluyen; sin extracto quedan
    (son el único dato). Modifica valores, DETALLE_COMPRAS y CONTROL_COMPRAS para que el control 2b siga cerrando.
    Devuelve ([(aaaamm, proveedor, importe)] excluidas, [(aaaamm, proveedor, importe)] que quedan)."""
    con, fuera, quedan = "Intereses de Prestamos", [], []
    norm = lambda b: "BBVA" if b == "FRANCES" else b
    hay = {(norm(_banco_txt(b) or b), x) for b, ms in cubre.items() for x in ms}
    for i, m in enumerate(MESES_AAAAMM):
        filas = DETALLE_COMPRAS.get(m, [])
        for k, f in enumerate(filas):
            banco = norm(_banco_txt(f[2])) if f[0] == con else None
            if not banco:
                continue
            if (banco, m) not in hay:
                quedan.append((m, f[2], f[1]))
                continue
            filas[k] = (EXCL_BANCO, *f[1:])
            valores[con][i] = round(valores[con][i] - f[1], 2)
            agg = CONTROL_COMPRAS[m][1]
            agg[con] -= f[1]
            agg[EXCL_BANCO] = agg.get(EXCL_BANCO, 0.0) + f[1]
            fuera.append((m, f[2], f[1]))
    return fuera, quedan


def saldos_al_cierre(cierre):
    """{banco: [(cuenta, saldo, archivo)]} según el extracto del mes del cierre: saldo del último movimiento hasta el
    cierre. Si el saldo no coincide con el 'Saldo final s/ banco' del control, va None (a revisar)."""
    mes, out = f"{cierre.year}{cierre.month:02d}", {}
    for bp in _carpetas_bancos():
        for root, dirs, files in os.walk(bp):
            dirs[:] = [d for d in dirs if d not in ("_anteriores", "Inversiones", "FCI") and not d.startswith((".", "_"))]
            for f in sorted(files):
                m = _DEP_RE.match(f)
                if not m or m.group(2) != mes or m.group(3):
                    continue
                ruta = os.path.join(root, f)
                hoja = next((h for h in _hojas_extracto(ruta) if h[0] == "Extractos"), None)
                movs = [x for x in (hoja[2] if hoja else []) if x[4] and x[4] <= cierre and isinstance(x[5], (int, float))]
                if not movs:
                    continue
                saldo = movs[-1][5]
                banco_ = _saldo_final_banco(ruta)
                if banco_ is not None and abs(banco_ - saldo) > 0.01 and max(x[4] for x in hoja[2] if x[4]) <= cierre:
                    saldo = None
                out.setdefault(os.path.basename(bp).upper(), []).append((_cta(f), saldo, ruta))
    return out


def saldos_al_inicio():
    """{banco: [(cuenta, saldo)]} con que abre el extracto del primer mes del ejercicio (saldo del primer movimiento menos
    su importe): es el saldo del balance anterior y sirve para saber a qué línea corresponde cada cuenta."""
    out = {}
    for bp in _carpetas_bancos():
        for root, dirs, files in os.walk(bp):
            dirs[:] = [d for d in dirs if d not in ("_anteriores", "Inversiones", "FCI") and not d.startswith((".", "_"))]
            for f in sorted(files):
                m = _DEP_RE.match(f)
                if not m or m.group(2) != MESES_AAAAMM[0]:
                    continue
                hoja = next((h for h in _hojas_extracto(os.path.join(root, f)) if h[0] == "Extractos"), None)
                mv = hoja[2][0] if hoja and hoja[2] else None
                if mv and isinstance(mv[1], (int, float)) and isinstance(mv[5], (int, float)):
                    out.setdefault(os.path.basename(bp).upper(), []).append((_cta(f), round(mv[5] - mv[1], 2)))
    return out


def asignar_saldos(lineas, cierre, inicio):
    """Reparte las cuentas de UN banco entre las líneas de Caja y Bancos del balance anterior.
    lineas: [(cuenta del balance, saldo anterior)]; cierre: [(cuenta, saldo, ruta)]; inicio: [(cuenta, saldo)].
    Devuelve ({nº de línea: (cuenta, saldo, ruta, a confirmar)}, [(cuenta, saldo, ruta)] que no tienen línea).
    1º, la línea cuyo saldo anterior es el de apertura del extracto; 2º, las que queden, en orden, dejando para el final
    las '(2)' y 'Más (ex HSBC)'. Con más de una línea posible queda 'a confirmar'."""
    libres, puestas, quedan = list(range(len(lineas))), {}, []
    for cta, saldo, ruta in cierre:
        ab = [v for c, v in inicio if c == cta] or ([inicio[0][1]] if len(inicio) == len(cierre) == 1 else [])
        k = next((i for i in libres if ab and abs(ab[0]) > 0.005 and isinstance(lineas[i][1], (int, float))
                  and abs(lineas[i][1] - ab[0]) < 0.01), None)
        if k is None:
            quedan.append((cta, saldo, ruta))
        else:
            libres.remove(k)
            puestas[k] = (cta, saldo, ruta, False)
    sin = []
    for x in quedan:
        if not libres:
            sin.append(x)
            continue
        k = min(libres, key=lambda i: (bool(_re.search(r"\(\d\)|\bm[aá]s\b|hsbc", lineas[i][0], _re.I)), i))
        puestas[k] = (*x, len(libres) > 1)
        libres.remove(k)
    return puestas, sin


def _saldo_final_banco(ruta):
    """'Saldo final s/ banco' del cuadro CONTROL DE SALDOS de extractico (None si no está)."""
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    try:
        col = None
        for k, r in enumerate(wb["Extractos"].iter_rows(values_only=True, max_row=12)):
            if col is None:
                col = next((j for j, v in enumerate(r) if v == "Saldo final s/ banco"), None)
            elif col < len(r) and isinstance(r[col], (int, float)):
                return float(r[col])
    finally:
        wb.close()
    return None


def tarjetas_tys():
    """Pago de los resúmenes de tarjeta de la sociedad (17/12/2026): lo que T&S trae como AMERICAN EXPRESS CORPORATE (hoja
    Detalle) contra el débito del extracto por el mismo importe. Devuelve [{mes, concepto, importe, vto, estado, banco,
    pago, dias}]; pago None = no está en los extractos. El interés en sí solo figura en el resumen de la tarjeta."""
    deb = collections.defaultdict(list)
    for bp in _carpetas_bancos():
        for root, dirs, files in os.walk(bp):
            dirs[:] = [d for d in dirs if d not in ("_anteriores", "Inversiones", "FCI") and not d.startswith((".", "_"))]
            for f in files:
                if _DEP_RE.match(f):
                    for h in _hojas_extracto(os.path.join(root, f)):
                        for _x, imp_, _im, _d, fe, _s in h[2]:
                            if fe and isinstance(imp_, (int, float)) and imp_ < 0:
                                deb[round(-imp_, 2)].append((fe, os.path.basename(bp).upper()))
    out, vistos = [], set()
    for m in MESES_AAAAMM:
        base = _mes_dir(m)
        f = os.path.join(base, f"{m} - ZETTI - GASTOS VARIOS.xlsx") if base else ""
        if not os.path.exists(f):
            continue
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        col = None
        for r in (wb["Detalle"].iter_rows(values_only=True) if "Detalle" in wb.sheetnames else ()):
            if r and r[0] == "Concepto":
                col = {str(v): j for j, v in enumerate(r) if v}
                continue
            if not col or not _re.match(r"AMERICAN EXPRESS|AMEX\b", str(r[0] or ""), _re.I) or not isinstance(r[col["Monto"]], (int, float)):
                continue
            cod = r[col["Codificacion"]]
            if cod in vistos:
                continue
            vistos.add(cod)
            imp_, vto = round(r[col["Monto"]], 2), _fecha_de(r[col["Fecha Venc."]])
            c = sorted((x for x in deb.get(imp_, []) if vto and abs((x[0] - vto).days) <= 45), key=lambda x: abs((x[0] - vto).days))
            out.append({"mes": m, "concepto": r[0], "importe": imp_, "vto": vto, "estado": r[col["Estado"]],
                        "banco": c[0][1] if c else None, "pago": c[0][0] if c else None, "dias": (c[0][0] - vto).days if c else None})
        wb.close()
    return out


FCI_ALIAS = []  # nombres de la sociedad en los reportes de FCI (armar_balance lo completa con el nombre del config)


def _norm_nombre(x):
    return _re.sub(r"\s+", " ", unicodedata.normalize("NFD", str(x)).encode("ascii", "ignore").decode()).strip().upper()


def fci_banco():
    """Rendimiento mensual de los FCI desde el Cuadro FCI banco (skill fci-cuadro-banco de bancos-bva), en
    03-Bancos y Conciliaciones/FCI: bloque 'TOTAL FCI <SOCIEDAD>', columna 'Rendimiento mensual' (= Galicia + BBVA,
    solo de los resumenes de inversiones del banco). El cuadro trae formulas sin valores guardados: se evaluan aca.
    Devuelve (valores por mes del ejercicio o None, archivo o None, {indice_mes: (archivo, "'Cuadro FCI'!E<fila>")},
    {banco: (saldo final del ultimo mes del ejercicio, "AAAAMM", "'Cuadro FCI'!F<fila>")}) con banco GALICIA / FRANCES."""
    d = os.path.join(SOC_DIR, "03-Bancos y Conciliaciones", "FCI")
    cands = [f for f in glob.glob(os.path.join(d, "*Cuadro FCI banco*.xlsx")) if not os.path.basename(f).startswith("~$")]
    if not cands:
        return [None] * len(MESES_AAAAMM), None, {}, {}
    exacto = [f for f in cands if os.path.basename(f).startswith(f"{MESES_AAAAMM[0]}-{MESES_AAAAMM[-1]}")]
    arch = (exacto or sorted(cands, key=os.path.getmtime))[-1]
    ws = openpyxl.load_workbook(arch)["Cuadro FCI"]
    cache = {}

    def ev(ref):
        if ref in cache:
            return cache[ref]
        v = ws[ref].value
        if isinstance(v, str) and v.startswith("="):
            expr = _re.sub(r"\$?([A-Z]{1,2})\$?(\d+)", lambda m: repr(ev(m.group(1) + m.group(2)) or 0.0), v[1:])
            v = eval(expr.replace("ROUND(", "round("), {"__builtins__": {}}, {"round": round})
        cache[ref] = v if isinstance(v, (int, float)) else 0.0
        return cache[ref]

    tot = next((r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith("TOTAL FCI")), None)
    vals, vinc, saldos = [None] * len(MESES_AAAAMM), {}, {}
    mes_ab = {m: f"{i + 1:02d}" for i, m in enumerate(["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"])}
    # saldo al cierre por banco: cada bloque "<BANCO> - <fondo>" (hasta el bloque TOTAL), fila del ultimo mes, columna Saldo final
    ultimo = MESES_AAAAMM[-1]
    for r in range(1, (tot or ws.max_row + 1)):
        t = str(ws.cell(r, 1).value or "")
        banco = "GALICIA" if t.startswith("GALICIA - ") else "FRANCES" if t.startswith("BBVA") and " - " in t else None
        if not banco:
            continue
        for r2 in range(r + 2, ws.max_row + 1):
            m = _re.match(r"^([a-z]{3})-(\d\d)$", str(ws.cell(r2, 1).value or ""))
            if not m:
                break
            if "20" + m.group(2) + mes_ab[m.group(1)] == ultimo:
                v, locs, _ = saldos.get(banco, (0.0, [], ultimo))
                saldos[banco] = (round(v + ev(f"F{r2}"), 2), locs + [f"'Cuadro FCI'!F{r2}"], ultimo)
    saldos = {b: (v, mm, locs[0] if len(locs) == 1 else None) for b, (v, locs, mm) in saldos.items()}
    if tot is None:
        return vals, arch, vinc, saldos
    for r in range(tot + 2, ws.max_row + 1):
        m = _re.match(r"^([a-z]{3})-(\d\d)$", str(ws.cell(r, 1).value or ""))
        if not m:
            break
        aaaamm = "20" + m.group(2) + mes_ab[m.group(1)]
        if aaaamm in MESES_AAAAMM:
            i = MESES_AAAAMM.index(aaaamm)
            vals[i] = round(ev(f"E{r}"), 2)
            vinc[i] = (arch, f"'Cuadro FCI'!E{r}")
    return vals, arch, vinc, saldos


def fci():
    """Saldo (valorización) y rendimiento mensual de los FCI de la sociedad por banco.

    La fila se busca por CUIT (con o sin guiones, texto o número) y, si el reporte no trae el CUIT, por el nombre
    exacto de la sociedad (FCI_ALIAS). Si la sociedad no tiene fila en 'Valorización Inversión' pero sí una hoja propia
    de movimientos, el saldo sale de esa hoja: cuotapartes iniciales + compras − ventas, por el valor de la cuotaparte del
    reporte."""
    nombres_mes = {"ENERO": "01", "FEBRERO": "02", "MARZO": "03", "ABRIL": "04", "MAYO": "05", "JUNIO": "06",
                   "JULIO": "07", "AGOSTO": "08", "SEPTIEMBRE": "09", "OCTUBRE": "10", "NOVIEMBRE": "11", "DICIEMBRE": "12"}
    alias = {_norm_nombre(a) for a in FCI_ALIAS if a}
    saldos, rend = {}, collections.defaultdict(float)
    archivos = []

    def es_cuit(v):
        return _re.sub(r"\D", "", str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)) == CUIT

    def filas(ws):
        rows = [r for r in ws.iter_rows(values_only=True) if r]
        por_cuit = [r for r in rows if any(isinstance(v, (str, int, float)) and es_cuit(v) for v in r)]
        if por_cuit or not alias:
            return por_cuit
        return [r for r in rows if any(isinstance(v, str) and _norm_nombre(v) in alias for v in r)]

    for f in sorted(glob.glob(os.path.join(FCI_DIR, "FONDOS *.xlsx"))):
        partes = os.path.basename(f).upper().split()
        banco = partes[1]
        mes = next((nombres_mes[p] for p in partes if p in nombres_mes), None)
        if not mes:
            continue
        aaaamm = "2026" + mes
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        valor_cp, saldo_mes = None, None
        for ws in wb.worksheets:
            if "aloriz" in ws.title:
                vals = collections.Counter(r[4] for r in ws.iter_rows(min_row=2, values_only=True)
                                           if r and len(r) > 4 and isinstance(r[4], (int, float)))
                valor_cp = vals.most_common(1)[0][0] if vals else None
            if "aloriz" not in ws.title and "onsolid" not in ws.title:
                continue
            for r in filas(ws):
                ult = [v for v in r if isinstance(v, (int, float))][-1]
                if "aloriz" in ws.title:
                    saldo_mes = (ult, aaaamm, os.path.basename(f))
                else:
                    rend[aaaamm] += ult
                    archivos.append(os.path.basename(f))
        if saldo_mes is None and alias and valor_cp:
            hoja = next((ws for ws in wb.worksheets if _norm_nombre(ws.title) in alias), None)
            if hoja is not None:
                cps, hay = 0.0, False
                for r in hoja.iter_rows(values_only=True):
                    if not r or len(r) < 3 or not isinstance(r[2], (int, float)):
                        continue
                    if r[0] is None or hasattr(r[0], "year"):
                        cps += r[2]; hay = True
                if hay:
                    saldo_mes = (round(cps * valor_cp, 2), aaaamm, f"{os.path.basename(f)} (hoja {hoja.title}: {cps:,.2f} cuotapartes x {valor_cp})")
        if saldo_mes and (banco not in saldos or saldos[banco][1] < aaaamm):
            saldos[banco] = saldo_mes
    rend_meses = [rend.get(m) for m in MESES_AAAAMM]
    return saldos, rend_meses, sorted(set(archivos))


if __name__ == "__main__":
    import sys
    v, o, comp = compras_por_concepto(sys.argv[1])
    for m, (src, nota) in o.items():
        print(m, src, nota)
    print({k: round(sum(x)) for k, x in v.items()})
    print(matricula_tys())
    print(sindicatos_tys())
    print(fci())
    print(ncr_papel("202608"), ncr_papel("202609"))


def _informes_planes():
    """Los INFORME_PLANES_FACILIDADES_AAAAMMDD*.xlsx de 0 - ESTUDIO (planes-facilidades-arca), del más nuevo al más viejo."""
    # BVA_PLANES_DIR: carpeta con informes a probar, además de los de la unidad
    fs = []
    for d in filter(None, (os.path.join(UNIDAD, "0 - ESTUDIO - 00000000000"), var("BVA_PLANES_DIR"))):
        fs += glob.glob(os.path.join(d, "INFORME_PLANES_FACILIDADES_*.xlsx"))
    fs.sort(key=os.path.basename, reverse=True)
    return [f for f in fs if not os.path.basename(f).startswith("~$")]


def _fecha_informe(f):
    import re as _re
    m = _re.search(r"_(\d{8})", os.path.basename(f))
    return m and date(int(m[1][:4]), int(m[1][4:6]), int(m[1][6:]))


def _relevada(f, cuit):
    """True si el informe trae a la sociedad relevada (hoja INFORME: Situación distinta de NO RELEVADA y con presentaciones leídas)."""
    try:
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        for r in wb["INFORME"].iter_rows(values_only=True):
            if r and len(r) > 6 and str(r[2]) == cuit:
                # el informe viejo (09/2026) ponía SIN PLANES VIGENTES a las que no pudo abrir: sin presentaciones = sin relevar
                return bool(r[6]) and "NO RELEVADA" not in str(r[6]).upper() and r[3] not in (None, "")
    except Exception:
        return False
    return False


def _figura(f, cuit):
    """True si la hoja INFORME nombra a la sociedad, relevada o no."""
    try:
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        return any(r and len(r) > 2 and str(r[2]) == cuit for r in wb["INFORME"].iter_rows(values_only=True))
    except Exception:
        return True


# Se eligen por sociedad en elegir_planes() (lo llama configurar): el informe más nuevo que la trae relevada.
PLANES = PLANES_FECHA = PLANES_CORTE = None
PLANES_SALTEADOS = []  # informes más nuevos en los que la sociedad no quedó relevada
PLANES_INT_FECHA = None  # hasta qué fecha llegan las cuotas pagadas (informe más nuevo que trae la sociedad)
PLANES_TARDE = []  # cuotas del ejercicio pagadas fuera de término: interés resarcitorio incluido en los intereses
PLANES_CERRADOS = []  # detalle de los planes cancelados/caducos usados; None = ningún informe los trae


def elegir_planes():
    """Informe para el SALDO de los planes: el más cercano posterior al cierre del ejercicio entre los que traen la
    sociedad relevada (un ejercicio cerrado el 31/07 usa el de 09/2026, no el de 11/2026, que ya no tiene los planes
    cancelados en el medio); si ninguno es posterior al cierre, el más nuevo."""
    global PLANES, PLANES_FECHA, PLANES_SALTEADOS, PLANES_CORTE
    PLANES, PLANES_FECHA, PLANES_SALTEADOS, PLANES_CORTE = None, None, [], None
    relevados = []
    for f in _informes_planes():  # del más nuevo al más viejo
        if CUIT and _relevada(f, CUIT):
            relevados.append(f)
        elif not relevados and _figura(f, CUIT):  # un informe parcial que ni la nombra no es una falla
            PLANES_SALTEADOS.append(os.path.basename(f))
    if not relevados:
        return
    cierre = int(MESES_AAAAMM[-1])
    despues = [f for f in relevados if _fecha_informe(f) and int(_fecha_informe(f).strftime("%Y%m")) >= cierre]
    PLANES = despues[-1] if despues else relevados[0]
    PLANES_FECHA = _fecha_informe(PLANES)
    y, m = int(MESES_AAAAMM[-1][:4]), int(MESES_AAAAMM[-1][4:])
    PLANES_CORTE = min(PLANES_FECHA, date(y + (m == 12), m % 12 + 1, 1) - timedelta(days=1)) if PLANES_FECHA else None
    if PLANES != relevados[0]:
        PLANES_SALTEADOS = []  # no es que falte en el más nuevo: se eligió el más cercano al cierre


def _relevados():
    return [f for f in _informes_planes() if CUIT and _relevada(f, CUIT)]


def _interes_cuota(r):
    """(interés de la cuota pagada, parte que es resarcitorio por pago fuera de término). Interés = total pagado − capital;
    si el informe no trae el total pagado, el total al 1° vencimiento."""
    tarde = round((r[8] or 0) - (r[4] or 0), 2) if isinstance(r[8], (int, float)) else 0.0
    tarde = max(tarde, 0.0)
    return (r[4] or 0) - (r[3] or 0) + tarde, tarde


def planes():
    """Planes de facilidades ARCA: capital pendiente (sin intereses futuros) del informe elegido e intereses pagados
    por mes juntando las cuotas pagadas de TODOS los informes que traen la sociedad (sin repetir plan y cuota), para
    no perder los planes que se cancelaron entre un informe y otro. Desde planes-facilidades-arca 1.1.0 el informe trae
    además los planes cancelados, caducos y reformulados (PLANES CERRADOS y DETALLE CERRADOS): suman sus intereses y, si un
    plan cancelado tenía cuotas pagadas después del cierre, ese capital era deuda al cierre. De un caduco o reformulado con
    capital sin pagar no se sabe la fecha de caída: no suma al saldo, se avisa en el detalle."""
    global PLANES_INT_FECHA, PLANES_CERRADOS, PLANES_TARDE
    PLANES_INT_FECHA, PLANES_CERRADOS, PLANES_TARDE = None, None, []
    if not PLANES:
        return 0.0, [], [None] * len(MESES_AAAAMM)
    wb = openpyxl.load_workbook(PLANES, read_only=True, data_only=True)
    pend, det = 0.0, []
    y, m = int(MESES_AAAAMM[-1][:4]), int(MESES_AAAAMM[-1][4:])
    cierre = date(y + (m == 12), m % 12 + 1, 1) - timedelta(days=1)
    if PLANES_FECHA and PLANES_FECHA > cierre:
        # informe posterior al cierre: saldo AL CIERRE = capital de las cuotas no pagadas a esa fecha,
        # solo de los planes presentados hasta el cierre
        vig = {r[2]: r for r in wb["PLANES VIGENTES"].iter_rows(values_only=True)
               if r and str(r[1]) == CUIT and hasattr(r[3], "date") and r[3].date() <= cierre}
        cap = collections.defaultdict(float)
        for r in wb["DETALLE CUOTAS"].iter_rows(values_only=True):
            if r and r[1] in vig and not (r[6] == "Pagada" and hasattr(r[7], "date") and r[7].date() <= cierre):
                cap[r[1]] += r[3] or 0
        for k, r in vig.items():
            pend += cap[k]
            det.append(f"{k} ({str(r[4])[:22]}…): {cap[k]:,.2f} al {cierre:%d/%m/%Y}")
    else:
        for r in wb["PLANES VIGENTES"].iter_rows(values_only=True):
            if r and str(r[1]) == CUIT:
                pend += r[13] or 0
                det.append(f"{r[2]} ({str(r[4])[:22]}…): {(r[13] or 0):,.2f}")
    inter, vistas = collections.defaultdict(float), set()
    en_saldo = {d.split(" ")[0] for d in det}
    inicio = date(int(MESES_AAAAMM[0][:4]), int(MESES_AAAAMM[0][4:]), 1)
    cerr_vistos = set()
    for f in _relevados():  # del más nuevo al más viejo: si una cuota está en dos informes, vale la del más nuevo
        w = openpyxl.load_workbook(f, read_only=True, data_only=True)
        PLANES_INT_FECHA = max(filter(None, (PLANES_INT_FECHA, _fecha_informe(f))), default=None)
        ids = {r[2] for r in w["PLANES VIGENTES"].iter_rows(values_only=True) if r and str(r[1]) == CUIT}
        filas = list(w["DETALLE CUOTAS"].iter_rows(values_only=True))
        if "PLANES CERRADOS" in w.sheetnames:
            PLANES_CERRADOS = PLANES_CERRADOS if PLANES_CERRADOS is not None else []
            fcerr = list(w["DETALLE CERRADOS"].iter_rows(values_only=True))
            filas += fcerr
            for p in w["PLANES CERRADOS"].iter_rows(values_only=True):
                if not p or str(p[1]) != CUIT:
                    continue
                ids.add(p[2])
                if p[2] in cerr_vistos:
                    continue
                cerr_vistos.add(p[2])
                cuo = [r for r in fcerr if r and r[1] == p[2]]
                pag = [r for r in cuo if r[6] == "Pagada" and hasattr(r[7], "date")]
                ej = sum(_interes_cuota(r)[0] for r in pag if inicio <= r[7].date() <= cierre)
                if any(inicio <= r[7].date() <= cierre for r in pag):
                    PLANES_CERRADOS.append(f"{p[2]} ({p[7]}): {ej:,.2f}")
                presentado = hasattr(p[3], "date") and p[3].date() <= cierre
                if "cancelad" in str(p[7]).lower() and presentado and p[2] not in en_saldo:
                    cap = sum(r[3] or 0 for r in pag if r[7].date() > cierre)  # se canceló después del cierre
                    if cap:
                        pend += cap
                        det.append(f"{p[2]} (cancelado después del cierre): {cap:,.2f} al {cierre:%d/%m/%Y}")
                elif presentado and (p[13] or 0) > 1 and pag and max(r[7].date() for r in pag) >= inicio and p[2] not in en_saldo:
                    PLANES_CERRADOS.append(f"REVISAR {p[2]} ({p[7]}): capital sin pagar {p[13]:,.2f}, no está en el saldo")
        for r in filas:
            if r and r[1] in ids and r[6] == "Pagada" and hasattr(r[7], "strftime") and (r[1], str(r[2])) not in vistas:
                vistas.add((r[1], str(r[2])))
                total, tarde = _interes_cuota(r)
                inter[r[7].strftime("%Y%m")] += total
                if tarde and inicio <= r[7].date() <= cierre:
                    PLANES_TARDE.append(f"{r[1]} cuota {r[2]} ({r[7]:%d/%m/%Y}): {tarde:,.2f}")
    return pend, det, [inter.get(m) for m in MESES_AAAAMM]


def intereses_fiscales():
    """Línea "Intereses fiscales" (reunión 15/12/2026, regla corregida el 17/12): resarcitorios de ARCA del ejercicio, por mes,
    de la planilla "Intereses fiscales*.xlsx" de la carpeta Cierre MM-AAAA (hoja Detalle):
      1. dentro del capital de planes consolidados en el ejercicio: completo, en el mes en que se hace el plan
      2. pagados por VEP (SCT, subconcepto del comprobante)
      3. compensados en el SCT
    Las cuotas de planes pagadas fuera de término son interés financiero: quedan en Intereses por facilidades de pago (planes()).
    Lo pendiente en el SCT y los punitorios no entran: la planilla los muestra aparte. Devuelve {meses, sct, archivo, notas}; sct=False = la sociedad no está leída en la planilla."""
    meses, notas, arch = [0.0] * len(MESES_AAAAMM), [], None
    cierre = f"Cierre {MESES_AAAAMM[-1][4:]}-{MESES_AAAAMM[-1][:4]}"
    fs = glob.glob(os.path.join(var("BVA_INTERESES_FISCALES_DIR") or os.path.join(EERR_2026, cierre), "Intereses fiscales*.xlsx"))
    for f in sorted(fs):
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        if not {"Resumen", "Detalle"} <= set(wb.sheetnames):
            continue
        filas = [r for r in wb["Resumen"].iter_rows(values_only=True) if r and str(r[1]) == CUIT]
        if not filas or str(filas[0][2]).upper() != "SI":
            continue
        arch, det = f, collections.defaultdict(float)
        for k, r in enumerate(wb["Detalle"].iter_rows(values_only=True), 1):
            if not r or str(r[1]) != CUIT or str(r[3]) not in MESES_AAAAMM or str(r[4])[:1] not in "123":
                continue
            if isinstance(r[9], (int, float)) and r[9]:
                i = MESES_AAAAMM.index(str(r[3]))
                VINCULO.setdefault(("INTERESES FISCALES", i), (f, f"'Detalle'!J{k}"))
                meses[i] += r[9]
                det[str(r[4])] += r[9]
        notas += [f"{c[3:].strip()}: {v:,.2f}" for c, v in sorted(det.items())]
        al = [r for r in (wb["Alertas"].iter_rows(values_only=True) if "Alertas" in wb.sheetnames else []) if r and str(r[1]) == CUIT and r[2] != "Excluido"]
        if al:
            notas.append("REVISAR (hoja Alertas de la planilla): " + "; ".join(f"{r[2]}: {r[3]}" for r in al))
        break
    return {"meses": [round(v, 2) or None for v in meses], "sct": bool(arch), "archivo": arch, "notas": notas}




def f931(aaaamm):
    """Datos del F.931 archivado (sección VIII) o None (lector leer_f931.py, en esta misma carpeta)."""
    _sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from leer_f931 import leer
    # la carpeta de siempre y, si el mes no está, la que quedó adentro de 01-Impuestos Mensuales
    for d in (os.path.join(SUELDOS_DIR, aaaamm[:4]), os.path.join(IMP, "02-Sueldos y F.931", aaaamm[:4])):
        if not os.path.isdir(d):
            continue
        for f in sorted(os.listdir(d)):
            if not (f.startswith(aaaamm) and "931" in f and f.lower().endswith(".pdf")) or "acuse" in f.lower():
                continue  # el acuse de presentación no trae los importes
            x = leer(os.path.join(d, f))
            x["archivo"], x["ruta"] = f, os.path.join(d, f)
            # remuneración + contribuciones + ART + seguro de vida. Contribuciones ANTES de retenciones (Subtotal
            # contribuciones S.S./O.S., secciones I y II), acuerdo del 01/12/2026; sin subtotal legible, las de la sección VIII
            x["c351_bal"] = x["sub351"] if x.get("sub351") is not None else x["c351"]
            x["c352_bal"] = x["sub352"] if x.get("sub352") is not None else x["c352"]
            # ART: L.R.T. total a pagar (sección VI), acuerdo del 15/12/2026; el 312 de la sección VIII queda para la deuda (a_pagar)
            x["c312_bal"] = x["lrt_total"] if x.get("lrt_total") is not None else x["c312"]
            x["costo_eerr"] = (x["rem_art"] or 0) + (x["c351_bal"] or 0) + (x["c352_bal"] or 0) + (x["c312_bal"] or 0) + (x["c028"] or 0)
            x["a_pagar"] = sum((x[k] or 0) for k in ("c301", "c302", "c351", "c352", "c312"))
            return x
    return None


def _papel_liquidaciones():
    """Ruta del papel de liquidaciones final del equipo (nunca el AUTOMATICO) o None."""
    cands = []
    for root in (IMP, os.path.join(IMP, "2026")):
        if os.path.isdir(root):
            cands += [os.path.join(root, f) for f in os.listdir(root)
                      if "liquidaciones" in f.lower() and "automatico" not in f.lower() and f.endswith(".xlsx") and not f.startswith("~$")]
    return sorted(cands)[-1] if cands else None


def papel_eerr(conceptos):
    """Filas de la hoja EERR del papel de liquidaciones del equipo (nunca el AUTOMATICO), valores calculados, un valor por
    mes de MESES_AAAAMM (None = el papel no tiene ese mes). `conceptos` = {clave: etiqueta del papel}; la etiqueta
    se compara sin mayúsculas y por prefijo ('Ventas exentas'). La columna de cada mes sale del encabezado de fecha
    (los papeles de año calendario arrancan en 01/2026 y los de 12-2025 en 12/2025; si un encabezado se repite por
    error de plantilla, vale la primera columna). Devuelve {clave: [12], 'archivo': nombre} o None si no hay papel."""
    arch = _papel_liquidaciones()
    if not arch:
        return None
    try:
        wb = openpyxl.load_workbook(arch, read_only=True, data_only=True)
        if "EERR" not in wb.sheetnames:
            return None
        filas = list(wb["EERR"].iter_rows(values_only=True))
    except Exception:
        return None
    cols = {}
    for r in filas:
        if r and r[0] == "Concepto":
            for j, v in enumerate(r):
                if isinstance(v, datetime):
                    cols.setdefault(v.strftime("%Y%m"), j)
            break
    if not cols:
        return None
    out = {"archivo": os.path.basename(arch)}
    for clave, etiqueta in conceptos.items():
        et = etiqueta.strip().lower()
        fila = next((r for r in filas if r and isinstance(r[0], str) and r[0].strip().lower().startswith(et)), None)
        out[clave] = [(fila[cols[m]] if fila and m in cols and cols[m] < len(fila) and isinstance(fila[cols[m]], (int, float)) else None)
                      for m in MESES_AAAAMM]
    return out


def papel_pyp():
    """Tasa de Publicidad y Propaganda y Marquesinas por mes tal como la tiene el papel de liquidaciones (hoja EERR).
    Es el respaldo de los meses sin boleta: la fila Publicidad del EERR 2026 también suma las compras de publicidad
    (van en su propia línea) y puede traer valores viejos del papel."""
    return papel_eerr({"Publicidad": "Publicidad", "Marquesinas": "Marquesinas"})


def _leer_ddjj(t, imp, mes, acuse=""):
    """({saldos}, fecha de presentación, None) de una DDJJ presentada de IVA (F.2051) o de IIBB (R-606M de ARBA), o (None, None, motivo).
    Controla el CUIT, el período, que esté presentada y que los componentes den el saldo. Sirve para el texto del PDF y para el del OCR."""
    t = _sin_tildes(t).lower()
    if len(t.strip()) < 30:
        return None, None, "imagen sin leer (el OCR corre solo en la Mac)"
    if CUIT_FMT not in t and CUIT not in t:
        return None, None, "no figura el CUIT de la sociedad"
    num = lambda x: float(_re.sub(r"[.,]", "", x)) / 100   # el OCR a veces lee punto en lugar de la coma decimal
    imps = lambda txt, pat=r"\$\s?(-?[\d.]+[.,]\d\d)(?!\d)": [num(a) for a in _re.findall(pat, txt, _re.M)]
    if imp == "iva":
        if "f.2051" not in t:
            return None, None, "no es un F.2051 que se pueda leer"
        if not _re.search(rf"\b{mes}\b", t):
            return None, None, "es de otro período"
        g = lambda lab: (lambda m: num(m[-1]) if m else None)(_re.findall(lab + r"\s*\$\s*(-?[\d.]+[.,]\d\d)(?!\d)", t))
        x = dict(arca=g("saldo tecnico a favor de arca"), tecnico=g("saldo tecnico a favor del contribuyente"),
                 previo=g("saldo a favor de libre disponibilidad del periodo anterior neto de usos"),
                 ret=g("total de retenciones, percepciones y pagos a cuenta neto de restituciones"),
                 libre=g("saldo de libre disponibilidad a favor del contribuyente del periodo"), pagar=g("saldo de impuesto a favor de arca"))
        deb, cred, tprev = g("total del debito fiscal del periodo"), g("total del credito fiscal del periodo"), g("saldo tecnico a favor del contribuyente del periodo anterior")
        if None in (x["previo"], x["ret"], deb, cred) or (x["libre"] is None and x["pagar"] is None):
            return None, None, "no se pudieron leer los saldos"
        x = {k: v or 0 for k, v in x.items()}
        if abs(x["pagar"] - x["libre"] - (x["arca"] - x["previo"] - x["ret"])) > 0.05 or abs(deb - cred - (tprev or 0) - (x["arca"] - x["tecnico"])) > 0.05:
            return None, None, "los componentes no dan el saldo"
        f = _re.search(r"\b(\d\d/\d\d/20\d\d)\b", t)
        return (x, f.group(1), None) if f else (None, None, "no tiene fecha de presentación")
    if "art. 208" not in t or "saldo acumulado al cierre" not in t:   # R-606M
        return None, None, "no es la DDJJ de ARBA (AGIP o Convenio: cargarla en el config, saldos_ddjj)"
    if not _re.search(rf"(?<![\d/])0?{int(mes[4:])}/{mes[:4]}\b", t):
        return None, None, "es de otro período"
    ac = _sin_tildes(acuse).lower()   # PDF guardado antes de cerrarla: vale si está el acuse con el mismo número de comprobante
    con_acuse = "constancia de presentacion" in ac and any(n in ac for n in _re.findall(r"\b\d{9}\b", t))
    if "cerrada" not in t and not con_acuse:
        return None, None, "no está cerrada y no hay acuse de ese comprobante"
    v = []
    m = _re.search(r"saldo de la dj \([^\n]*?208\)([^\n]*)\nsaldo a favor anterior([^\n]*)\nsaldo acumulado al cierre \([^)]*\)([^\n]*)", t)
    if m and imps(m.group(1)) and imps(m.group(2)):   # renglones con su importe (OCR); el acumulado es la resta de los otros dos
        a, b = imps(m.group(1))[0], imps(m.group(2))[0]
        c = (imps(m.group(3)) or [round(a - b, 2)])[0]
        v = [a, b, c] if abs(a - b - c) < 1 else []
    if not v:   # texto del PDF en columnas: tres renglones de un importe, a − b = c (o al revés), y el excedente en cero
        r = imps(t, r"^\$\s?(-?[\d.]+[.,]\d\d)$")
        c = [r[i:i + 3] for i in range(len(r) - 3) if (r[i] or r[i + 1]) and abs(r[i] - r[i + 1] - r[i + 2]) < 1 and r[i + 3] == 0]
        c = c or [r[i + 1:i + 4][::-1] for i in range(len(r) - 3) if (r[i + 3] or r[i + 2]) and abs(r[i + 3] - r[i + 2] - r[i + 1]) < 1 and r[i] == 0]
        if len(c) != 1:
            return None, None, "no se pudieron leer los saldos"
        v = c[0]
    f = _re.findall(r"\b\d\d/\d\d/20\d\d\b", t)
    return dict(saldo=v[2]), (f[1] if len(f) > 1 else f[0] if f else ""), None


def saldos_ddjj(imp):
    """Saldos de la última DDJJ PRESENTADA de "iva" o "iibb" hasta el cierre (regla del 22/12/2026: no del papel de liquidaciones).
    dict(mes, archivo, presentada, saldos, avisos); mes None = no hay ninguna que se pueda leer."""
    pat = _re.compile(r"iva[-_ ]*d?dj|d?dj[-_ ]*iva" if imp == "iva" else r"iibb[-_ ]*(cm|agip)?[-_ ]*d?dj|d?dj[-_ ]*iibb")
    no = _re.compile(r"acuse|vep|sicore|sire|tsh|agentes|condominio|retenciones")
    rect = lambda f: (lambda m: (int(m.group(1) or 1) if m else 0))(_re.search(r"rect(?:ificativa|if)?\.?[-_ ]*(\d*)", _sin_tildes(os.path.basename(f)).lower()))
    avisos = []

    def leer(f):
        t = _pdf_texto(f) or ""
        return t if len(t.strip()) >= 30 else _ocr_boletas([f])[f]
    for mes in reversed(MESES_AAAAMM):
        fs = []
        for d in (os.path.join(IMP, mes), os.path.join(IMP, mes[:4], mes)):
            for r, _, nombres in os.walk(d):
                fs += [os.path.join(r, f) for f in nombres if f.lower().endswith(".pdf") and pat.search(_sin_tildes(f).lower())
                       and not no.search(_sin_tildes(os.path.relpath(os.path.join(r, f), d)).lower())]
        if not fs:
            continue
        otros = [f for f in fs if imp == "iibb" and _re.search(r"agip|iibb[-_ ]*cm", os.path.basename(f).lower())]
        if otros:   # más de una jurisdicción: el saldo de ARBA solo no alcanza
            return dict(mes=None, avisos=avisos + [f"{mes[4:]}/{mes[:4]}: {os.path.basename(otros[0])} es de AGIP o Convenio, cargarlo en el config (saldos_ddjj)"])
        for f in sorted(fs, key=lambda f: (-rect(f), f)):
            t = leer(f)
            x, fecha, motivo = _leer_ddjj(t, imp, mes)
            if motivo and motivo.startswith("no está cerrada"):
                ac = [os.path.join(os.path.dirname(f), a) for a in os.listdir(os.path.dirname(f)) if _re.search(r"acuse.*iibb|iibb.*acuse", a.lower()) and a.lower().endswith(".pdf")]
                x, fecha, motivo = _leer_ddjj(t, imp, mes, "\n".join(map(leer, ac)))
            if x:
                return dict(mes=mes, archivo=os.path.basename(f), presentada=fecha, saldos=x, avisos=avisos)
            avisos.append(f"{os.path.basename(f)}: {motivo}")
            if motivo not in ("no figura el CUIT de la sociedad", "es de otro período", "no está cerrada y no hay acuse de ese comprobante", "no tiene fecha de presentación"):
                return dict(mes=None, avisos=avisos)   # es la última y no se puede leer: queda Pendiente, no se reemplaza por una más vieja
    return dict(mes=None, avisos=avisos or ["no hay ninguna DDJJ presentada en 01-Impuestos Mensuales"])


def papel_saldos(mes=None):
    """Saldos de IVA, IIBB y tasas del papel de liquidaciones del equipo, del último mes con crédito fiscal cargado (o de `mes`)."""
    arch = _papel_liquidaciones()
    if not arch:
        return None
    wb = openpyxl.load_workbook(arch, read_only=True, data_only=True)
    for aaaamm in [mes] if mes else reversed(MESES_AAAAMM):
        hoja = f"{aaaamm[4:]}-{aaaamm[:4]}"
        if hoja not in wb.sheetnames:
            continue
        filas, bloque = {}, ""
        for i, r in enumerate(wb[hoja].iter_rows(values_only=True), 1):
            if not r or len(r) < 3 or not isinstance(r[1], str):
                continue
            lab = _sin_tildes(r[1].strip().upper())
            if "SEGURIDAD E HIGIENE" in lab:
                bloque = "SH"
            elif "PUBLICIDAD Y PROPAGANDA" in lab:
                bloque = "PYP"
            v = r[2] if isinstance(r[2], (int, float)) else None
            key = (bloque + "|" + lab) if lab.startswith("IMPORTE A PAGAR") else lab
            filas.setdefault(key, (v, i))
        if not filas.get("TOTAL CREDITO FISCAL", (None, 0))[0]:
            continue
        g = lambda k: next((filas[x] for x in filas if x.startswith(k)), (None, None))
        return dict(mes=aaaamm, hoja=hoja, archivo=os.path.basename(arch),
                    saldo_iva=g("SALDO DE IVA"), tecnico=g("SALDO TECNICO"),
                    libre=g("SALDO DE LIBRE DISPONIBILIDAD DEL PERIODO"), iibb=g("SALDO A FAVOR / (A PAGAR)"),
                    sh=filas.get("SH|IMPORTE A PAGAR", (None, None)), pyp=filas.get("PYP|IMPORTE A PAGAR", (None, None)))
    return None


def anticipos_ganancias():
    """Anticipos de Ganancias por VEP y compensados (se suman los dos, 22/12/2026), desde los comprobantes de 04-Balances y EECC/2026/Ganancias."""
    import re
    d = os.path.join(SOC_DIR, "04-Balances y EECC", "2026", "Ganancias")
    if not os.path.isdir(d):
        return None
    vep = comp = 0.0
    n_vep = n_comp = 0
    for f in os.listdir(d):
        fu = f.upper()
        if "ANTICIPO" not in fu or "INTERES" in fu or not fu.endswith(".PDF"):
            continue
        m = re.search(r"\$\s*([\d\.]+,\d{2})", f)
        if not m:
            continue
        v = float(m.group(1).replace(".", "").replace(",", "."))
        if "COMPENSAD" in fu:
            comp += v; n_comp += 1
        else:
            vep += v; n_vep += 1
    if not (n_vep or n_comp):
        return None
    return dict(vep=round(vep, 2), n_vep=n_vep, comp=round(comp, 2), n_comp=n_comp)


def ddjj_ganancias():
    d = os.path.join(SOC_DIR, "04-Balances y EECC", "2026", "Ganancias")
    if not os.path.isdir(d):
        return None
    return next((f for f in sorted(os.listdir(d)) if "DDJJ" in f.upper() and "GANANCIAS" in f.upper() and f.lower().endswith(".pdf")), None)


def bancos_carpeta():
    """Bancos con carpeta en 03-Bancos y Conciliaciones y los meses de extracto que tienen."""
    d = os.path.join(SOC_DIR, "03-Bancos y Conciliaciones")
    out = {}
    if os.path.isdir(d):
        for b in sorted(os.listdir(d)):
            p = os.path.join(d, b)
            # ni las carpetas de año (03-Bancos/2026) ni la de FCI son un banco
            if os.path.isdir(p) and not b.startswith(("_", ".")) and not b.isdigit() and b.upper() != "FCI":
                out[b] = sorted({x for _, ds, _ in os.walk(p) for x in ds if x.isdigit() and len(x) == 6})
    return out


def legalizado():
    """Balance legalizado anterior subido (04-Balances y EECC/AAAA/EECC Legalizados)."""
    for y in ("2026", "2025"):
        d = os.path.join(SOC_DIR, "04-Balances y EECC", y, "EECC Legalizados")
        if os.path.isdir(d):
            fs = [f for f in os.listdir(d) if f.lower().endswith(".pdf")]
            if fs:  # primero los EECC_<cuit>_...; si no, el que diga Balance/Certificado; si no, cualquiera
                fs.sort(key=lambda f: (not f.upper().startswith("EECC"), "balance" not in f.lower() and "certificad" not in f.lower(), f))
                return os.path.join(y, "EECC Legalizados", fs[0])
    return None
