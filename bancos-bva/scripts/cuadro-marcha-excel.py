#!/usr/bin/env python3
"""cuadro-marcha-excel.py - un Excel con todos los prestamos en el formato del cuadro de marcha de Macro.

  python3 scripts/cuadro-marcha-excel.py --cierre=AAAA-MM-DD --cuit=<CUIT>,<CUIT>
  python3 scripts/cuadro-marcha-excel.py                      todas las sociedades leidas

No entra a ningun banco: usa las lecturas cuadro-marcha-*.json que dejan cuadro-marcha.js y la lectura
por Chrome (navegador/). Por sociedad y banco toma la ultima lectura que dice algo (con o sin prestamos).

  --cierre   Agrega el capital a esa fecha.
  --cuit     Solo esas sociedades, en ese orden.
  --carpeta  Donde estan las lecturas (default ~/Documents/BVA-salidas/cuadro-marcha).
  --salida   Excel a escribir. Si ya existe no lo pisa: agrega _2, _3...

Hojas: Resumen, Cuadro de marcha, Estado por banco. Amarillo = el banco no lo muestra y esta calculado
(sistema frances: BBVA y Santander no publican el plan). Termina con error si un control no cierra.
"""
import argparse, datetime as dt, glob, json, math, os, re, sys
try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as L
except ImportError:
    sys.exit('Falta openpyxl: pip install openpyxl')

BANCOS = ['BBVA', 'MACRO', 'SANTANDER', 'GALICIA', 'COMAFI', 'NACION', 'PATAGONIA', 'PROVINCIA', 'HIPOTECARIO']
MES = {m: i for i, m in enumerate('enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre'.split(), 1)}
CALC = 'Calculada'


def num(s):
    if isinstance(s, (int, float)): return float(s)
    s = re.sub(r'[^\d,-]', '', str(s or ''))
    return float(s.replace(',', '.')) if re.search(r'\d', s) else None


def fecha(s):
    s = str(s or '')
    m = re.search(r'(\d{4})-(\d\d)-(\d\d)', s)
    if m: return dt.date(*map(int, m.groups()))
    m = re.search(r'(\d{1,2})/(\d{1,2})/(\d{4})', s)
    if m: return dt.date(int(m[3]), int(m[2]), int(m[1]))
    m = re.search(r'(\d{1,2}) de (\w+) de (\d{4})', s.lower())
    return dt.date(int(m[3]), MES[m[2]], int(m[1])) if m and m[2] in MES else None


def habil(a, m, d):
    while True:                       # el mes puede no tener ese dia
        try: f = dt.date(a, m, d); break
        except ValueError: d -= 1
    while f.weekday() > 4 or (f.month, f.day) in ((1, 1), (5, 1), (12, 25)): f += dt.timedelta(1)
    return f


def fila(n, f, total, cap, otro, inte, seg, otros, iva, estado, saldo, origen, calc=()):
    return dict(n=n, f=f, total=total, cap=cap, otro=otro, int=inte, seg=seg, otros=otros, iva=iva,
                estado=estado, saldo=saldo, origen=origen, calc=set(calc))


def del_plan(p, imp):
    """El banco publica el plan (Macro, Galicia, Comafi): se copia."""
    enc = p['plan']['encabezado']
    col = lambda rx: next((i for i, c in enumerate(enc) if re.search(rx, c.strip(), re.I)), None)
    C = dict(n=col('^num'), f=col('^venc'), total=col('^total'), cap=col('^capital$'), otro=col('^otro capital'),
             int=col('^inter'), seg=col('^seguro'), otros=col('^otros rubros'), iva=col('^iva'), estado=col('^estado'))
    sal, F = imp, []
    for r in p['plan']['filas']:
        g = lambda k: num(r[C[k]]) if C[k] is not None else None
        sal = round(sal - (g('cap') or 0) - (g('otro') or 0), 2)
        est = 'Pagada' if r[C['estado']].strip().lower().startswith('pagad') else 'A vencer'
        F.append(fila(int(r[C['n']]), fecha(r[C['f']]), g('total'), g('cap'), g('otro'), g('int'), g('seg'),
                      g('otros'), g('iva'), est, sal, 'Banco'))
    return F, num(p['datos'].get('tna')), []


def de_saldos(p, banco):
    """El banco solo muestra pagos y saldo (BBVA) o pagos y la proxima cuota (Santander): sistema frances.
    La tasa sale de como crece el capital de cada cuota; si el numero de cuotas que faltan no da entero,
    no es ese sistema y se deja solo lo pagado."""
    d, s, av = p['datos'], sorted(p['saldos'], key=lambda x: x['fecha']), []
    san = banco == 'SANTANDER'        # en Santander el saldo tambien es calculado
    des = d.get('desglose_proxima_cuota') or {}
    piva = des['iva'] / des['interes'] if des.get('iva') and des.get('interes') else None
    cap = [round(s[i - 1]['saldo'] - s[i]['saldo'], 2) for i in range(1, len(s))]
    tna = i = rest = None
    if len(cap) > 1 and s[-1]['saldo'] > 0:
        i = sum(cap[k + 1] / cap[k] - 1 for k in range(len(cap) - 1)) / (len(cap) - 1)
        tna = round(i * 4800) / 4; i = tna / 1200
        try:
            A = cap[-1] + s[-2]['saldo'] * i
            rest = -math.log(1 - s[-1]['saldo'] * i / A) / math.log(1 + i)
            if abs(rest - round(rest)) > .001: rest = None
        except (ValueError, ZeroDivisionError): rest = None
    if rest is None:
        av.append('Sin cuotas futuras: no se pudo deducir el plan con lo que muestra el banco')
        return [fila(k + 1, fecha(x['fecha']), x['pagado'], cap[k], 0, x.get('interes'), None,
                     None, None, 'Pagada', x['saldo'], 'Banco; intereses sin separar') for k, x in enumerate(s[1:])], None, av
    rest = round(rest)
    ra = sum((s[k + 1]['pagado'] - cap[k]) / (s[k]['saldo'] * i) for k in range(1, len(cap))) / (len(cap) - 1)
    F = []

    def partes(resto, it):            # resto = total - capital - interes
        iva = round(it * piva, 2) if piva else None
        return round(resto - (iva or 0), 2), iva
    for k, c in enumerate(cap):
        x = s[k + 1]; o = x['pagado'] - c
        # la primera cuota puede tener mas o menos dias que un mes
        it = round(x.get('interes') or (s[k]['saldo'] * i if k else o / ra), 2)
        ot, iva = partes(o - it, it)
        F.append(fila(k + 1, fecha(x['fecha']), x['pagado'], c, 0, it, None, ot, iva, 'Pagada', x['saldo'],
                      'Banco; capital, interés e IVA calculados' if san else 'Banco; interés calculado',
                      ('cap', 'int', 'otros', 'iva', 'saldo') if san else ('int', 'otros', 'iva')))
    # dia de vencimiento: el menor dia de pago (los feriados y fines de semana solo lo corren para adelante)
    prox = fecha(d.get('proximo_pago'))
    dia = min(x['f'].day for x in F)
    sal, (y, m) = s[-1]['saldo'], (F[-1]['f'].year, F[-1]['f'].month)
    todo = ('n', 'f', 'total', 'cap', 'otro', 'int', 'seg', 'otros', 'iva', 'estado', 'saldo')
    for k in range(rest):
        m += 1
        if m > 12: m, y = 1, y + 1
        it = round(sal * i, 2)
        if k == rest - 1:
            c = sal
            if abs(A - it - c) > 1: av.append(f'El capital no cierra en la última cuota (diferencia {A - it - c:.2f})')
        else: c = round(A - it, 2)
        sal = round(sal - c, 2)
        if k == 0 and prox and num(d.get('proxima_cuota')):
            total = num(d['proxima_cuota'])
            if des.get('interes'):
                if abs(des['interes'] - it) > 1: av.append('El interés de la próxima cuota no coincide con el del banco')
                it = des['interes']
            ot, iva = partes(total - c - it, it)
            F.append(fila(len(cap) + 1, prox, total, c, 0, it, None, ot, iva, 'A vencer', sal,
                          'Banco' if des else 'Banco; interés calculado', ('saldo',) if des else ('cap', 'int', 'otros', 'saldo')))
        else:
            resto = round(it * (ra - 1), 2); ot, iva = partes(resto, it)
            F.append(fila(len(cap) + k + 1, habil(y, m, dia), round(c + it + resto, 2), c, 0, it, None, ot, iva,
                          'A vencer', sal, CALC, todo))
    return F, tna, av


def leer(carpeta):
    """{(cuit, banco): ultima lectura que dice algo} y los nombres de las sociedades."""
    mejor, nombres = {}, {}
    rango = {'con_prestamos': 3, 'sin_prestamos': 3, 'incompleta': 2, 'no_figura': 2, 'sin_seccion': 2}
    for a in sorted(glob.glob(os.path.join(carpeta, 'cuadro-marcha-*.json'))):
        j = json.load(open(a, encoding='utf-8'))
        for b in j.get('resultados') or []:
            for e in b.get('empresas') or []:
                cu = re.sub(r'\D', '', str(e.get('cuit') or e.get('sociedad') or ''))[-11:]
                if len(cu) != 11: continue
                if e.get('sociedad'): nombres[cu] = re.sub(r'\s*\(\d{11}\)$', '', e['sociedad'])
                k = (rango.get(e.get('estado'), 0), str(e.get('leida_el') or j.get('fecha') or ''), os.path.basename(a))
                if (cu, b['banco']) not in mejor or k >= mejor[cu, b['banco']][0]: mejor[cu, b['banco']] = (k, e)
    return {k: (v[0][1], v[1]) for k, v in mejor.items()}, nombres


def ocultos(carpeta, cuits, P, cierre):
    """Prestamos que estan en los extractos y el banco no muestra, o que parecen terminados en el
    ejercicio (ultimo control de extractos)."""
    import csv
    for a in sorted(glob.glob(os.path.join(carpeta, 'cuadro-marcha-*-control-extractos.csv')), reverse=True):
        R = list(csv.DictReader(open(a, encoding='utf-8-sig'), delimiter=';'))
        if not cuits <= {r['cuit'] for r in R} and len({r['cuit'] for r in R}) < 10: continue   # corrida parcial
        desde = habil(cierre.year - 1, cierre.month, cierre.day) if cierre else dt.date.min
        terminado = lambda r: r['situacion'] == 'sin_debitos_recientes' and (fecha(r['ultimo_movimiento']) or dt.date.max) >= desde
        return [r for r in R if r['cuit'] in cuits and (r['situacion'] == 'el_banco_no_lo_muestra' or terminado(r))
                and (r['banco'], r['prestamo']) not in {(p['banco'], p['id']) for p in P}], os.path.basename(a)
    return [], None


def main():
    ap = argparse.ArgumentParser()
    for x in ('cierre', 'cuit', 'salida'): ap.add_argument('--' + x)
    ap.add_argument('--carpeta', default=os.path.join(os.environ.get('BVA_SALIDAS_PATH') or
                    os.path.expanduser('~/Documents/BVA-salidas'), 'cuadro-marcha'))
    a = ap.parse_args()
    cierre = dt.date.fromisoformat(a.cierre) if a.cierre else None
    lect, nombres = leer(a.carpeta)
    if not lect: sys.exit(f'No hay lecturas en {a.carpeta}: correr antes cuadro-marcha.js')
    orden = [re.sub(r'\D', '', c) for c in a.cuit.split(',')] if a.cuit else sorted({k[0] for k in lect}, key=lambda c: nombres.get(c, c))
    falta = [c for c in orden if not any(k[0] == c for k in lect)]
    if falta: sys.exit('Sin ninguna lectura: ' + ', '.join(falta))

    P, fallas = [], []
    for cu in orden:
        for b in BANCOS:
            if (cu, b) not in lect: continue
            cuando, e = lect[cu, b]
            for p in e.get('prestamos') or []:
                if not p.get('id'): continue
                d = p.get('datos') or {}; imp = num(d.get('importe')); av = []
                if p.get('plan') and imp is not None: F, tna, av = del_plan(p, imp)
                elif len(p.get('saldos') or []) > 1 and imp is not None: F, tna, av = de_saldos(p, b)
                else: F, tna, av = [], None, ['El banco no publica el plan de cuotas: ver el PDF']
                ot = fecha(d.get('fecha_otorgamiento'))
                if cierre and ot and ot > cierre: av.append('Otorgado después del cierre')
                q = dict(soc=nombres.get(cu, cu), cuit=cu, banco=b, id=p['id'], ot=ot, imp=imp, tna=tna if tna is not None else num(d.get('tna')),
                         tna_calc=bool(p.get('saldos')) , F=F, av=av, leida=cuando, calc=not p.get('plan') and bool(F))
                pag = [f for f in F if f['estado'] == 'Pagada']
                k = lambda xs: round(imp - sum((f['cap'] or 0) + (f['otro'] or 0) for f in xs), 2)
                q['hoy'] = k(pag) if F else None
                q['kc'] = None if not cierre or not F else 0 if ot and ot > cierre else k([f for f in pag if f['f'] <= cierre])
                ad = num(d.get('capital_adeudado')); quien = f"{q['soc']} {b} {p['id']}"
                if F and ad is not None and abs(q['hoy'] - ad) > 1: fallas.append(f"{quien}: capital {q['hoy']} y el banco dice {ad}")
                if F and F[-1]['estado'] != 'Pagada' and abs(F[-1]['saldo']) > 1: fallas.append(f"{quien}: el plan no termina en 0")
                for f in F:
                    v = [f[x] for x in ('cap', 'otro', 'int', 'seg', 'otros', 'iva')]
                    if f['int'] is not None and f['otros'] is not None and abs(f['total'] - sum(x or 0 for x in v)) > .02:
                        fallas.append(f"{quien}: la cuota {f['n']} no suma")
                P.append(q)
    armar(a, P, orden, nombres, lect, cierre, fallas)


def armar(a, P, orden, nombres, lect, cierre, fallas):
    wb = Workbook(); ws = wb.active; ws.title = 'Resumen'
    cq = wb.create_sheet('Cuadro de marcha'); es = wb.create_sheet('Estado por banco')
    H, AM, RO = (PatternFill('solid', fgColor=c) for c in ('1F3864', 'FFF2CC', 'F8CBAD'))
    M, FE = '#,##0.00', 'dd/mm/yyyy'

    def head(w, r, cols):
        for i, (t, an) in enumerate(cols, 1):
            c = w.cell(r, i, t); c.font = Font(bold=True, color='FFFFFF'); c.fill = H
            c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
            w.column_dimensions[L(i)].width = an
        w.row_dimensions[r].height = 32
    fs = [p['leida'] for p in P]; dm = lambda s: '/'.join(reversed(s[:10].split('-')))
    ws['A1'] = 'Préstamos vigentes' + (f' al cierre {cierre:%d/%m/%Y}' if cierre else ''); ws['A1'].font = Font(bold=True, size=14)
    ws['A2'] = 'Fuente: pantalla de préstamos de cada banco' + (f', leída entre el {dm(min(fs))} y el {dm(max(fs))}' if fs else '') + '. Formato del cuadro de marcha de Macro.'
    ws['A3'] = 'Amarillo = el banco no lo muestra y está calculado (sistema francés). Lo que falta leer y lo que el banco no lista está en "Estado por banco" y no suma acá.'
    cols = [('Sociedad', 22), ('CUIT', 14), ('Banco', 12), ('Préstamo', 17), ('Otorgado', 12), ('Importe', 18), ('TNA %', 9), ('Cuotas', 9), ('Pagas', 8),
            ('Próxima cuota', 12), ('Importe próxima cuota', 18), ('Último vencimiento', 13)]
    if cierre: cols.append((f'Capital al {cierre:%d/%m/%Y}', 19))
    cols += [('Capital a la lectura', 19), ('Leído', 12), ('A revisar', 50)]
    head(ws, 5, cols); r = 6
    for p in P:
        F = p['F']; pr = next((f for f in F if f['estado'] != 'Pagada'), None)
        v = [p['soc'], p['cuit'], p['banco'], p['id'], p['ot'], p['imp'], p['tna'], len(F) if pr else None, sum(f['estado'] == 'Pagada' for f in F) if F else None,
             pr and pr['f'], pr and pr['total'], F[-1]['f'] if pr else None] + ([p['kc']] if cierre else []) + [p['hoy'], dt.date.fromisoformat(p['leida'][:10]), '; '.join(p['av'])]
        san = p['banco'] == 'SANTANDER'
        for i, x in enumerate(v, 1):
            c = ws.cell(r, i, x); t = cols[i - 1][0]
            if t.startswith(('Importe', 'Capital')): c.number_format = M
            if t in ('Otorgado', 'Próxima cuota', 'Último vencimiento', 'Leído'): c.number_format = FE
            if p['calc'] and x is not None and (t == 'TNA %' or t in ('Cuotas', 'Último vencimiento') and not san or t.startswith(('Próxima', 'Importe p')) and 'f' in pr['calc'] or t.startswith('Capital') and san): c.fill = AM
            if t == 'A revisar' and x: c.fill = RO; c.alignment = Alignment(wrap_text=True)
        r += 1
    if P:
        ws.cell(r, 1, 'TOTAL').font = Font(bold=True)
        for i, (t, _) in enumerate(cols, 1):
            if t.startswith('Capital'): c = ws.cell(r, i, f'=SUM({L(i)}6:{L(i)}{r - 1})'); c.number_format = M; c.font = Font(bold=True)
    ws.freeze_panes = 'A6'

    K = ['n', 'f', 'total', 'cap', 'otro', 'int', 'seg', 'otros', 'iva', 'estado', 'saldo', 'origen']
    head(cq, 1, [('Sociedad', 22), ('Banco', 12), ('Préstamo', 17), ('Num. de cuota', 9), ('Vencimiento', 12), ('Total a pagar', 17), ('Capital', 17), ('Otro capital', 12),
                 ('Intereses', 17), ('Seguro', 13), ('Otros rubros', 17), ('IVA', 15), ('Estado', 11), ('Saldo de capital', 18), ('Origen del dato', 36)])
    q = 2
    for p in P:
        for f in p['F']:
            for i, x in enumerate([p['soc'], p['banco'], p['id']] + [f[k] for k in K], 1):
                c = cq.cell(q, i, x); k = K[i - 4] if i > 3 else None
                if k in K[2:9] + ['saldo']:
                    c.number_format = M; c.alignment = Alignment(horizontal='right')
                    if x is None:
                        c.value = 'en Otros rubros' if f['otros'] is not None and k in ('iva', 'seg') else 'no separado' if k in ('int', 'iva', 'otros') else None
                        c.font = Font(italic=True, color='7F7F7F')
                if k == 'f': c.number_format = FE
                if k in f['calc'] and x is not None: c.fill = AM
            q += 1
    cq.freeze_panes = 'D2'; cq.auto_filter.ref = f'A1:O{max(q - 1, 1)}'

    head(es, 1, [('Sociedad', 22)] + [(b, 24) for b in BANCOS]); pend, sin_term, no_ve, con_term = {}, {}, {}, []
    T = {'sin_prestamos': 'Sin préstamos', 'no_figura': 'No figura en el banco', 'sin_seccion': 'Sin sección de préstamos', 'incompleta': 'INCOMPLETA'}
    for n, cu in enumerate(orden, 2):
        es.cell(n, 1, nombres.get(cu, cu))
        for i, b in enumerate(BANCOS, 2):
            x = lect.get((cu, b)); k = sum(p['cuit'] == cu and p['banco'] == b for p in P)
            if not x: t = 'Sin dato de que opere'
            elif x[1]['estado'] == 'con_prestamos': t = f'{k} préstamo' + ('s' if k != 1 else '')
            elif x[1]['estado'] == 'incompleta': t = f'INCOMPLETA ({k} leídos)'
            elif x[1]['estado'] in T: t = T[x[1]['estado']]
            else: t = 'FALTA LEER'; pend.setdefault(b, []).append(nombres.get(cu, cu))
            if x and not t.startswith('FALTA'): t += f' ({dm(x[0])[:5]})'
            if x and x[1]['estado'] not in ('no_figura', 'sin_seccion') and not t.startswith('FALTA'):
                tm = x[1].get('terminados') or {}
                if tm.get('estado') == 'hay': t += f"\nTERMINADOS: {len(tm['datos'])}, falta el detalle"; con_term.append(f'{nombres.get(cu, cu)} {b}')
                elif tm.get('estado') == 'ninguno': t += '\nTerminados: ninguno'
                elif tm.get('estado') == 'no_lo_muestra': t += '\nTerminados: el banco no los muestra'; no_ve.setdefault(b, []).append(nombres.get(cu, cu))
                else: t += '\nTerminados: sin leer'; sin_term.setdefault(b, []).append(nombres.get(cu, cu))
            c = es.cell(n, i, t); c.alignment = Alignment(wrap_text=True)
            if t.startswith(('FALTA', 'INCOMP')) or 'TERMINADOS:' in t: c.fill = RO
    oc, de = ocultos(a.carpeta, set(orden), P, cierre)
    if oc:
        n = len(orden) + 4
        es.cell(n, 1, 'Préstamos que se ven en los extractos y no en la pantalla del banco: FALTA EL DETALLE DEL BANCO (pedirlo)').font = Font(bold=True)
        for i, t in enumerate(('Sociedad', 'Banco', 'Préstamo', 'Acreditado', 'Fecha', 'Situación'), 1):
            c = es.cell(n + 1, i, t); c.font = Font(bold=True, color='FFFFFF'); c.fill = H
        for j, x in enumerate(oc, n + 2):
            for i, v in enumerate((x['sociedad'], x['banco'], x['prestamo'], num(x['importe_acreditado']), x['acreditado_el'],
                                   'Parece terminado' if x['situacion'] == 'sin_debitos_recientes' else 'Vigente'), 1):
                es.cell(j, i, v).number_format = M if i == 4 else 'General'
    es.freeze_panes = 'B2'
    sal = a.salida or os.path.join(a.carpeta, 'Cuadro de marcha' + (f' - cierre {cierre:%m-%Y}' if cierre else '') + '.xlsx')
    base, n = os.path.splitext(sal)[0], 1
    while os.path.exists(sal): n += 1; sal = f'{base}_{n}.xlsx'
    wb.save(sal)
    tot = lambda k: round(sum(p[k] or 0 for p in P), 2)
    print(json.dumps(dict(ok=not fallas, salida=sal, prestamos=len(P), cuotas=q - 2, capital_cierre=tot('kc') if cierre else None, capital_lectura=tot('hoy'),
          controles_que_no_cierran=fallas, a_revisar=[f"{p['soc']} {p['banco']} {p['id']}: {x}" for p in P for x in p['av']],
          falta_leer=pend, terminados_sin_leer=sin_term, terminados_que_el_banco_no_muestra=no_ve, terminados_sin_detalle=con_term, el_banco_no_los_muestra=len(oc), control_extractos=de), ensure_ascii=False, indent=1))
    if fallas: sys.exit(1)


if __name__ == '__main__': main()
