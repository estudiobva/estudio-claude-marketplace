"""Alquileres, expensas, ABL y AySA de la planilla unificada del estudio (reunión del 15/12/2026).

Regla de alquileres, por locador y mes:
1. Factura del locador en las compras del mes → va la factura (costo sin IVA discriminado). Fuente principal, sin color.
2. Sin factura → columna Contrato de la planilla (nunca Mutuo). Primer respaldo, AMARILLO.
3. Sin factura, pero otra factura cercana del mismo locador trae meses acumulados → 0 (ya está en esa factura).
4. Sin libro de compras del mes → vacío (no se puede saber si está facturado). ROJO.
El contrato se compara con el TOTAL de la factura (con IVA): la diferencia de más de 1 % es una alerta para revisar a mano.

Archivos, en 0 - ESTUDIO/Alquileres:
- ALQUILERES AAAA - UNIFICADO.xlsx, hoja 'Detalle mes a mes' (importes).
- Locales de alquiler.xlsx (a qué sociedad va cada local y con qué CUIT factura el locador; lo mantiene el equipo).
"""
import collections
import glob
import itertools
import os
import re
import unicodedata

import openpyxl

TOL = 0.01
MESES_ES = {m: i + 1 for i, m in enumerate("ene feb mar abr may jun jul ago sep oct nov dic".split())}


def clave(s):
    s = "".join(c for c in unicodedata.normalize("NFD", str(s or "")) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().upper()


def cuits(s):
    return {d for d in (re.sub(r"\D", "", x) for x in re.findall(r"\d[\d-]{9,13}\d", str(s or ""))) if len(d) == 11}


def _n(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def leer_mapa(carpeta):
    """{(locatario, locador): (CUIT de la sociedad, {CUIT que facturan}, solo)}. Con "SOLO" adelante, esos CUIT
    reemplazan al de la planilla (p. ej. dos locales con el mismo CUIT mal asignado); si no, se suman."""
    p = os.path.join(carpeta, "Locales de alquiler.xlsx")
    if not os.path.exists(p):
        return None
    ws = openpyxl.load_workbook(p, read_only=True, data_only=True).worksheets[0]
    out = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r and r[0] and r[2]:
            out[(clave(r[0]), clave(r[1]))] = (re.sub(r"\D", "", str(r[2])), cuits(r[4] if len(r) > 4 else ""),
                                              str((r[4] if len(r) > 4 else "") or "").strip().upper().startswith("SOLO"))
    return out


def leer(carpeta, cuit_soc, meses):
    """Alquileres de la sociedad en los meses del ejercicio. Los locales que comparten un CUIT de factura van juntos."""
    res = {"grupos": [], "expensas": [None] * len(meses), "abl": [None] * len(meses), "aysa": [None] * len(meses),
           "vinc": {}, "avisos": [], "con_planilla": set()}
    planillas = sorted(p for p in glob.glob(os.path.join(carpeta, "ALQUILERES 20?? - UNIFICADO.xlsx")) if "~$" not in p)
    mapa = leer_mapa(carpeta)
    if not planillas or mapa is None:
        res["avisos"].append("Falta " + ("la planilla ALQUILERES AAAA - UNIFICADO.xlsx" if not planillas else "Locales de alquiler.xlsx")
                             + " en 0 - ESTUDIO/Alquileres: alquileres solo con facturas")
        return res
    loc = collections.OrderedDict()
    for p in planillas:
        ws = openpyxl.load_workbook(p, read_only=True, data_only=True)["Detalle mes a mes"]
        filas = ws.iter_rows(values_only=True)
        h = {clave(v): j for j, v in enumerate(next(filas)) if v}
        faltan = [c for c in ("MES", "SOCIEDAD / LOCATARIO", "LOCADOR", "CUIT / CUIL", "CONTRATO $", "EXPENSAS", "ABL/MUNI", "AYSA") if c not in h]
        if faltan:
            res["avisos"].append(f"{os.path.basename(p)}: faltan las columnas {', '.join(faltan)}")
            continue
        for k, r in enumerate(filas, 2):
            m_ = re.match(r"([a-z]{3})\w*-(\d{2})$", str(r[h["MES"]] or "").strip().lower())
            if not m_ or m_[1] not in MESES_ES:
                continue
            mes = f"20{m_[2]}{MESES_ES[m_[1]]:02d}"
            kl = (clave(r[h["SOCIEDAD / LOCATARIO"]]), clave(r[h["LOCADOR"]]))
            if kl not in mapa:
                res["avisos"].append(f"Local sin asignar en Locales de alquiler.xlsx: {kl[0]} ({kl[1]})")
                continue
            if mapa[kl][0] != cuit_soc or mes not in meses:
                continue
            i = meses.index(mes)
            res["con_planilla"].add(i)
            g = loc.setdefault(kl, {"nombres": [f"{kl[0]} — {kl[1]}"], "cuits": set(mapa[kl][1]), "contrato": [0.0] * len(meses),
                                    "extras": {c: [0.0] * len(meses) for c in ("expensas", "abl", "aysa")}})
            if not mapa[kl][2]:
                g["cuits"] |= cuits(r[h["CUIT / CUIL"]])
            g["contrato"][i] += _n(r[h["CONTRATO $"]])
            for campo, col, let in (("expensas", "EXPENSAS", "J"), ("abl", "ABL/MUNI", "K"), ("aysa", "AYSA", "L")):
                v = _n(r[h[col]])
                if v:
                    g["extras"][campo][i] += v
                    res[campo][i] = (res[campo][i] or 0.0) + v
                    res["vinc"].setdefault((campo, i), (p, f"'Detalle mes a mes'!{let}{k}"))
            if _n(r[h["CONTRATO $"]]):
                res["vinc"].setdefault(("contrato", i), (p, f"'Detalle mes a mes'!H{k}"))
    grupos = []
    for g in loc.values():  # unir los locales que comparten locador
        juntos = [x for x in grupos if x["cuits"] & g["cuits"]]
        for x in juntos:
            grupos.remove(x)
            g = {"nombres": x["nombres"] + g["nombres"], "cuits": x["cuits"] | g["cuits"],
                 "contrato": [a + b for a, b in zip(x["contrato"], g["contrato"])],
                 "extras": {c: [a + b for a, b in zip(x["extras"][c], g["extras"][c])] for c in g["extras"]}}
        grupos.append(g)
    res["grupos"] = grupos
    res["avisos"] = sorted(set(res["avisos"]))
    return res


def asignar_pv(grupos, detalle, meses):
    """Une cada punto de venta que factura alquiler (clave "CUIT PV n" de fuentes.PV_ALQUILER) al locador de la planilla
    cuyo contrato coincide con lo facturado en más meses; con un solo locador, a ese. Sin esto se sumarían la factura y
    el contrato. Devuelve las claves que quedaron sin locador (se listan aparte para revisar)."""
    fac = {}
    for i, m in enumerate(meses):
        for x in detalle.get(m, []):
            if " PV " in str(x[4]):
                fac.setdefault(x[4], [0.0] * len(meses))[i] += x[5]
    sueltos = []
    for cu, v in fac.items():
        puntos = [sum(1 for a, b in zip(v, g["contrato"]) if a and b and abs(a - b) <= TOL * b) for g in grupos]
        if puntos and (max(puntos) or len(grupos) == 1):
            grupos[puntos.index(max(puntos))]["cuits"].add(cu)
        else:
            sueltos.append(cu)
    return sueltos


def resolver(grupo, facturado, costo, con_libro, nombres=None, con_planilla=None):
    """Aplica la regla a un locador. facturado/costo: [meses] de sus facturas (total con IVA / costo sin IVA).
    Devuelve [(importe, nivel, nota)]; nivel 1 factura, 2 contrato, 0 sin dato, None nada que cargar."""
    k, n = grupo["contrato"], len(facturado)
    nombres = nombres or [str(i + 1) for i in range(n)]
    con_planilla = set(range(n)) if con_planilla is None else con_planilla
    cubierto = {}
    for i in range(n):  # una factura con meses acumulados cubre primero los meses anteriores sin factura y después los siguientes
        sobra = facturado[i] - k[i] if abs(facturado[i]) >= 1 and k[i] else 0.0
        for j in [x for x in range(i - 1, max(-1, i - 4), -1)] + [x for x in range(i + 1, min(n, i + 3))]:
            if k[j] and abs(facturado[j]) < 1 and con_libro[j] and j not in cubierto and sobra >= 0.9 * k[j]:
                cubierto[j] = i
                sobra -= k[j]
    out = []
    for i in range(n):
        if abs(facturado[i]) >= 1:
            esperado = k[i] + sum(k[j] for j, x in cubierto.items() if x == i)
            dif = facturado[i] - esperado
            nota = ""
            # ¿la diferencia son las expensas, el ABL o el AySA del mes, facturados junto con el alquiler? Entonces no se suman otra vez
            ext = {c: v[i] for c, v in grupo["extras"].items() if v[i]}
            inc = next((cs for q in range(1, len(ext) + 1) for cs in itertools.combinations(ext, q)
                        if abs(dif - sum(ext[c] for c in cs)) <= TOL * sum(ext[c] for c in cs)), ()) if k[i] and dif > TOL * esperado else ()
            if inc:
                suma = sum(ext[c] for c in inc)
                # si el libro los trae como otros tributos no están en el costo: ahí sí van en su línea
                en_costo = abs((facturado[i] - costo[i]) - suma) > TOL * suma
                if en_costo:
                    for c in inc:
                        grupo.setdefault("incluido", []).append((c, i, ext[c]))
                nota = ("La factura incluye " + ", ".join({"expensas": "expensas", "abl": "ABL", "aysa": "AySA"}[c] for c in inc)
                        + (" (no se suman aparte)" if en_costo else " como otros tributos (van en su línea, no en alquileres)"))
            elif k[i] and abs(dif) > TOL * esperado:
                nota = f"REVISAR: facturado {facturado[i]:,.2f} contra contrato {esperado:,.2f} (diferencia {dif:,.2f})"
            elif not k[i] and i not in con_planilla:
                nota = "La planilla de alquileres no tiene este mes"
            elif not k[i]:
                nota = "REVISAR: factura sin contrato en la planilla ese mes"
            elif esperado > k[i]:
                nota = "La factura incluye más de un mes"
            out.append((costo[i], 1, nota))
        elif not k[i]:
            out.append((None, None, ""))
        elif not con_libro[i]:
            out.append((None, 0, "Sin libro de compras: no se puede saber si está facturado"))
        elif i in cubierto:
            out.append((0.0, None, f"Incluido en la factura de {nombres[cubierto[i]]}"))
        else:
            factura_iva = any(facturado[j] - costo[j] > 1 for j in range(n))
            out.append((k[i], 2, "Sin factura: va el contrato" + (
                ". REVISAR: este locador factura con IVA en otros meses; si la factura aparece, el costo es el neto" if factura_iva else "")))
    return out


def respaldo(fuente, planilla, con_libro=None):
    """Completa con la planilla los meses en que la fuente no trae nada (ABL y AySA). No usa un importe de la planilla
    que ya está en la fuente un mes antes o después (±1 %), salvo que ese mes tenga la misma cuota en la planilla
    (cuota fija que se repite): sería el mismo pago."""
    out, niveles = list(fuente), [1 if _n(v) else None for v in fuente]
    for i, v in enumerate(planilla):
        if not v or _n(fuente[i]) or (con_libro and not con_libro[i]):
            continue
        if any(_n(fuente[j]) and abs(fuente[j] - v) <= TOL * v and abs(fuente[j] - _n(planilla[j])) > TOL * v for j in (i - 1, i + 1) if 0 <= j < len(fuente)):
            continue
        out[i], niveles[i] = v, 2
    return out, niveles
