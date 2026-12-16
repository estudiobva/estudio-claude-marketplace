"""Ajuste por inflación CONTABLE (reexpresión a moneda de cierre). Método de la reunión del 15/12/2026,
el mismo del papel de trabajo de balances (solapas Resultados / AXI / Indices):
  - resultados: mes a mes, índice del cierre / índice del mes en que se devengó;
  - CMV: existencia inicial con el coeficiente anual + compras mes a mes − existencia final (ya está a moneda de cierre);
  - patrimonio neto inicial, bienes de uso y amortizaciones: punta a punta (índice del cierre / índice del cierre anterior);
  - activos y pasivos monetarios y bienes de cambio: no se ajustan; el impuesto a las ganancias tampoco.
El RECPAM sale por partida doble: ajuste de bienes de uso − ajuste del PN inicial − ajuste de los resultados.
Todo queda con fórmulas. No cambia los estados de presentación (siguen en valores históricos).
NO es el ajuste impositivo (ese va en la hoja Ganancias).
"""
import json
import os

HOJA_I, HOJA_A, HOJA_E = "Índices FACPCE", "Ajuste por inflación", "ER y PN ajustados"


def cargar_indices(config_dir=None):
    """Índices del plugin + los de la unidad (Config Balance/indices/indices-facpce.json), que mandan si están."""
    aqui = os.path.join(os.path.dirname(os.path.abspath(__file__)), "indices_facpce.json")
    ind = {}
    for p in (aqui, os.path.join(config_dir, "indices", "indices-facpce.json") if config_dir else None):
        if p and os.path.isfile(p):
            with open(p, encoding="utf-8") as fh:
                ind.update(json.load(fh)["indices"])
    return {k: float(v) for k, v in ind.items()}


def agregar(g, config_dir=None):
    """g = globals() de armar_balance. Crea las tres hojas y devuelve los datos para Controles."""
    hoja, encabezado, num, total, entrada, L = (g[k] for k in ("hoja", "encabezado", "num", "total", "entrada", "L"))
    B, NOTA, CAJA, CELESTE = (g[k] for k in ("B", "NOTA", "CAJA", "CELESTE"))
    RRF, RPF, LINEAS, MESES = (g[k] for k in ("RRF", "RPF", "LINEAS", "MESES"))
    cierre = g["_C"]
    aaaamm = [f"{cierre.year - 1}{cierre.month:02d}"] + [f"{y}{m:02d}" for y, m in g["_MES"]]
    ind = cargar_indices(config_dir)

    # ------------------------------------------------------------ índices
    wi = hoja(HOJA_I, "ÍNDICES FACPCE (RT 6 / RT 54, Res. JG 539/18) Y COEFICIENTES DEL EJERCICIO", [14, 18, 18, 16, 58])
    encabezado(wi, 5, ["Mes", "Índice publicado", "Índice usado", "Coeficiente", "Estado"])
    for i, m in enumerate(aaaamm):
        r = 6 + i
        wi.cell(r, 1, f"{m[4:]}-{m[:4]}" + (" (cierre ant.)" if i == 0 else ""))
        c = wi.cell(r, 2, ind.get(m))
        c.number_format = "#,##0.0000"
        if m not in ind:
            entrada(c)
        wi.cell(r, 3, f"=B{r}" if i == 0 else f"=IF(N(B{r})>0,B{r},C{r - 1})").number_format = "#,##0.0000"
        wi.cell(r, 4, f"=IF(N(C{r})=0,0,$C$18/C{r})").number_format = "0.000000"
        wi.cell(r, 5, f'=IF(N(B{r})>0,"Publicado","PROVISORIO: sin publicar, usa el último índice disponible")')
        for col in range(1, 6):
            wi.cell(r, col).border = CAJA
    wi["A20"] = "Coeficiente = índice del mes de cierre / índice del mes. El de la primera fila es el anual (punta a punta): PN inicial, bienes de uso y existencia inicial."
    wi["A21"] = "Cuando FACPCE publique el mes que falta, cargarlo en la celda amarilla: todo el ajuste se recalcula solo. Fuente: facpce.org.ar/indices-facpce"
    wi["A20"].font = wi["A21"].font = NOTA
    ANUAL = f"'{HOJA_I}'!$D$6"

    # ------------------------------------------------------------ resultados mes a mes
    wa = hoja(HOJA_A, "AJUSTE POR INFLACIÓN CONTABLE — resultados reexpresados a moneda de cierre",
              [44] + [15] * 12 + [14, 18, 18, 18, 17, 17, 17])
    wa["A4"] = ("Cada importe = celda de 'Resumen Resultados' × coeficiente de su mes. Los ajustes manuales no tienen mes: van con coeficiente 1. "
                "No modifica los estados de presentación, que siguen en valores históricos.")
    wa["A4"].font = NOTA
    encabezado(wa, 5, ["Concepto"] + MESES + ["Ajustes (coef. 1)", "Total reexpresado", "Total histórico", "Ajuste", "Administración", "Comercialización", "Financieros"])
    wa.cell(6, 1, "Coeficiente del mes").font = B
    for i in range(12):
        wa.cell(6, 2 + i, f"='{HOJA_I}'!D{7 + i}").number_format = "0.000000"
    wa.cell(6, 14, 1)
    F = {}
    st = {"r": 7}

    def titulo(t):
        st["r"] += 1
        wa.cell(st["r"], 1, t).font = B
        for col in range(1, 21):
            wa.cell(st["r"], col).fill = CELESTE
        st["r"] += 1

    def linea(n, gasto=False, anual=False):
        r, o = st["r"], RRF[n]
        wa.cell(r, 1, n)
        if not anual:
            for col in range(2, 15):
                num(wa.cell(r, col, f"=N('Resumen Resultados'!{L(col)}{o})*{L(col)}$6"))
            num(wa.cell(r, 15, f"=SUM(B{r}:N{r})"))
        else:  # amortizaciones: no tienen mes, coeficiente anual
            num(wa.cell(r, 15, f"=N('Resumen Resultados'!O{o})*{ANUAL}"))
        num(wa.cell(r, 16, f"='Resumen Resultados'!O{o}"))
        num(wa.cell(r, 17, f"=O{r}-P{r}"))
        if gasto:  # misma cuenta y % por función que el Anexo 2
            cta = f"INDEX('Clasificación gastos'!$B:$B,MATCH($A{r},'Clasificación gastos'!$A:$A,0))"
            for col, k in zip((18, 19, 20), "KLM"):
                num(wa.cell(r, col, f"=O{r}*INDEX('Clasificación gastos'!${k}:${k},MATCH({cta},'Clasificación gastos'!$F:$F,0))"))
        for col in range(1, 21):
            wa.cell(r, col).border = CAJA
        F[n] = r
        st["r"] += 1

    def suma(n, filas, hasta=17):
        r = st["r"]
        wa.cell(r, 1, n)
        for col in range(2, hasta + 1):
            num(wa.cell(r, col, f"=SUM({L(col)}{filas[0]}:{L(col)}{filas[-1]})"))
        total(wa, r, 20)
        F[n] = r
        st["r"] += 1

    titulo("INGRESOS")
    for e, n, f, fa, o, t in LINEAS:
        if t == "venta":
            linea(n)
    suma("Total ventas", [F[n] for e, n, f, fa, o, t in LINEAS if t == "venta"])

    titulo("COSTO DE LAS MERCADERÍAS VENDIDAS")
    r_ei = st["r"]
    wa.cell(r_ei, 1, "Existencia inicial (coeficiente anual)")
    num(wa.cell(r_ei, 15, f"=N('Anexo 3'!B6)*{ANUAL}"))
    num(wa.cell(r_ei, 16, "=N('Anexo 3'!B6)"))
    st["r"] += 1
    linea("Compras de mercadería")
    r_ef = st["r"]
    wa.cell(r_ef, 1, "Menos: existencia final (a moneda de cierre, coeficiente 1)")
    num(wa.cell(r_ef, 15, "=-N('Anexo 3'!B8)"))
    num(wa.cell(r_ef, 16, "=-N('Anexo 3'!B8)"))
    st["r"] += 1
    for r in (r_ei, r_ef):
        num(wa.cell(r, 17, f"=O{r}-P{r}"))
        for col in range(1, 21):
            wa.cell(r, col).border = CAJA
    r = st["r"]
    wa.cell(r, 1, "CMV")
    for col in (15, 16, 17):
        num(wa.cell(r, col, f"=SUM({L(col)}{r_ei}:{L(col)}{r_ef})"))
    total(wa, r, 20)
    F["CMV"] = r
    st["r"] += 1

    titulo("GASTOS")
    gastos = [n for n in sorted(RRF, key=RRF.get) if RRF["Compras de mercadería"] < RRF[n] < RRF["Total gastos"]]
    for n in gastos:
        linea(n, gasto=True, anual=(n == "Amortización bienes de uso"))
    suma("Total gastos", [F[n] for n in gastos], hasta=20)

    titulo("RESULTADOS FINANCIEROS Y OTROS")
    linea("Rendimiento FCI")
    linea("Otros ingresos")

    # ------------------------------------------------------------ ER y PN
    we = hoja(HOJA_E, "ESTADO DE RESULTADOS Y PATRIMONIO NETO REEXPRESADOS A MONEDA DE CIERRE", [62, 22, 22, 22, 24])
    cv, ca = g["CIERRE"], g["CIERRE_ANT"]
    we["A4"] = f'=IF(COUNTIF(\'{HOJA_I}\'!E6:E18,"PROVISORIO*")>0,"PROVISORIO: faltan índices por publicar (ver \'{HOJA_I}\')","Índices completos")'
    we["A4"].font = B
    encabezado(we, 5, ["Estado de Resultados", f"{cv} histórico", "Ajuste", f"{cv} reexpresado", f"{ca} reexpresado a {cv}"])
    A = lambda n, c="O": f"'{HOJA_A}'!{c}{F[n]}"
    hay_pn = bool(g["PN0"])
    er25 = g["ER25"]
    filas = [("Ingresos por ventas de bienes", f"={A('Total ventas')}"),
             ("Costo de las mercaderías vendidas", f"=-{A('CMV')}"),
             ("Ganancia Bruta", "=D6+D7"),
             ("Gastos de Administración", f"=-{A('Total gastos', 'R')}"),
             ("Gastos de Comercialización", f"=-{A('Total gastos', 'S')}"),
             ("Gastos Financieros", f"=-{A('Total gastos', 'T')}"),
             ("Ganancia (Pérdida) Ordinaria", "=D8+D9+D10+D11"),
             ("Rendimiento FCI", f"={A('Rendimiento FCI')}"),
             ("RECPAM (resultado por exposición a la inflación)", "=D43" if hay_pn else None),
             ("Otros Ingresos", f"={A('Otros ingresos')}"),
             ("Ganancia (Pérdida) antes de Impuesto a las Ganancias", "=D12+D13+N(D14)+D15"),
             ("Impuesto a las Ganancias (sin ajuste)", "=-Ganancias!B21"),
             ("RESULTADO DEL EJERCICIO", "=D16+D17")]
    hist = [6, 7, 8, 9, 10, 11, 12, 13, None, 14, 15, 16, 17]
    comp = [0, 1, 2, 3, 4, 5, 6, 7, None, 8, 9, 10, 11]
    for i, (t, f) in enumerate(filas):
        r = 6 + i
        we.cell(r, 1, t)
        num(we.cell(r, 2, f"='Estado de Resultados'!B{hist[i]}" if hist[i] else None))
        num(we.cell(r, 4, f))
        num(we.cell(r, 3, f"=N(D{r})-N(B{r})"))
        v = er25[comp[i]] if comp[i] is not None else None
        num(we.cell(r, 5, f"=N('Estado de Resultados'!C{hist[i]})*{ANUAL}" if v is not None else None))
        for col in range(1, 6):
            we.cell(r, col).border = CAJA
        if t in ("Ganancia Bruta", "Ganancia (Pérdida) Ordinaria", "RESULTADO DEL EJERCICIO") or t.startswith("Ganancia (Pérdida) antes"):
            total(we, r, 5)
    we["A19"] = ("En el comparativo el RECPAM está dentro de 'Rendimiento FCI' (así lo informa el balance anterior)." if any(x is not None for x in er25)
                 else "Sin comparativo: falta el balance legalizado anterior.")
    we["A19"].font = NOTA

    encabezado(we, 21, ["Patrimonio neto (punta a punta)", "Histórico", "Ajuste", "Reexpresado", ""])
    for i, (t, col) in enumerate((("Capital social", "B"), ("Ajuste de capital", "C"), ("Reserva legal", "E"),
                                  ("Otras reservas", "F"), ("Resultados no asignados", "G"))):
        r = 22 + i
        we.cell(r, 1, t + " al inicio")
        num(we.cell(r, 2, f"=N('Evolución PN'!{col}6)"))
        num(we.cell(r, 4, f"=B{r}*{ANUAL}"))
    we.cell(27, 1, "PN al inicio")
    for c in "BD":
        num(we[f"{c}27"]); we[f"{c}27"] = f"=SUM({c}22:{c}26)"
    we.cell(28, 1, "Distribución de utilidades del ejercicio (sin mes cargado: coeficiente 1)")
    num(we.cell(28, 2, "=N('Evolución PN'!I7)"))
    num(we.cell(28, 4, "=B28"))
    we.cell(29, 1, "Resultado del ejercicio")
    num(we.cell(29, 2, "=B18"))
    num(we.cell(29, 4, "=D18"))
    we.cell(30, 1, "PN al cierre")
    for c in "BD":
        num(we[f"{c}30"]); we[f"{c}30"] = f"=SUM({c}27:{c}29)"
    for r in range(22, 31):
        num(we.cell(r, 3, f"=D{r}-B{r}"))
        for col in range(1, 5):
            we.cell(r, col).border = CAJA
    total(we, 27, 4)
    total(we, 30, 4)
    we["A31"] = "El PN al inicio se presenta con el capital a valor nominal: su ajuste se suma en 'Ajuste de capital'."
    we["A31"].font = NOTA

    encabezado(we, 33, ["Cómo sale el RECPAM (partida doble)", "", "", "Importe", ""])
    pasos = [("Ajuste de ventas", f"={A('Total ventas', 'Q')}"),
             ("Ajuste del CMV (resta)", f"=-{A('CMV', 'Q')}"),
             ("Ajuste de gastos (resta)", f"=-{A('Total gastos', 'Q')}"),
             ("Ajuste del rendimiento de FCI y otros ingresos", f"={A('Rendimiento FCI', 'Q')}+{A('Otros ingresos', 'Q')}"),
             ("Ajuste de los resultados", "=SUM(D34:D37)"),
             ("Ajuste del PN inicial", "=C27"),
             ("Ajuste de bienes de uso (netos, sin altas)", f"=((N('Anexo 1'!B9)-N('Anexo 1'!D9))-(N('Anexo 1'!F9)-N('Anexo 1'!G9))-N('Anexo 1'!H9))*({ANUAL}-1)"),
             ("Altas de bienes de uso del ejercicio (falta el mes para ajustarlas)", "=N('Anexo 1'!C9)"), None,
             ("RECPAM = ajuste de bienes de uso − ajuste del PN inicial − ajuste de los resultados", "=D40-D39-D38")]
    for i, p in enumerate(pasos):
        if p:
            we.cell(34 + i, 1, p[0])
            num(we.cell(34 + i, 4, p[1]))
            for col in range(1, 5):
                we.cell(34 + i, col).border = CAJA
    total(we, 38, 4)
    total(we, 43, 4)
    if not hay_pn:
        we["A45"] = "RECPAM PENDIENTE: falta el patrimonio neto inicial (balance legalizado anterior). El importe de arriba no está completo y no se suma al resultado."
        we["A45"].font = B
    return {
        "controles": [
            ("Ajuste por inflación contable: índices FACPCE sin publicar (provisorios)", f"=COUNTIF('{HOJA_I}'!E6:E18,\"PROVISORIO*\")",
             '=IF(C{r}=0,"OK","PENDIENTE")', f"Cargar el índice en '{HOJA_I}' cuando FACPCE lo publique."),
            ("Ajuste por inflación contable: total histórico = Estado de Resultados", f"=ROUND(({A('Total ventas', 'P')}-{A('CMV', 'P')}-{A('Total gastos', 'P')}+{A('Rendimiento FCI', 'P')}+{A('Otros ingresos', 'P')})-'Estado de Resultados'!B15,2)",
             '=IF(ABS(C{r})<1,"OK","REVISAR")', f"Alguna línea de resultados no llegó a la hoja '{HOJA_A}'."),
            ("Estados de presentación en moneda de cierre", "No",
             '="PENDIENTE"', f"El ajuste está en '{HOJA_E}'; los estados siguen en valores históricos hasta que lo apruebe el socio a cargo. Falta definir bienes de uso y stock."),
        ],
        "indice": [(HOJA_E, "Estado de Resultados y PN reexpresados, con el RECPAM", f"'{HOJA_A}', Evolución PN y Anexo 1"),
                   (HOJA_A, "Ajuste por inflación contable, mes a mes", "Resumen Resultados × coeficiente"),
                   (HOJA_I, "Índices del ejercicio y coeficientes", "FACPCE, Res. JG 539/18")],
        "hojas": [HOJA_E, HOJA_A, HOJA_I],
    }
