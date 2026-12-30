#!/usr/bin/env python3
"""Actualiza el Excel LOTERIA PEÑA con TODO lo que tiene la app Loto Egipto (copia de seguridad).
Uso: python3 excel_update.py "LOTERIA PEÑA.xlsx" resultados.json boletos.json [bote.json] [cenas.json]
(bote.json y cenas.json se descargan solos de GitHub si no se pasan).

- Hoja "SORTEOS APP": una fila por sorteo oficial (fecha, combinación, C, R, apuestas, puntos y premio).
- Hoja2, bloque del mes en curso (B3:F17): puntos de cada sorteo en G / RI / RA.
- Al cerrar un mes: total del mes (y semestre si toca) en el bloque anual de la derecha (M:P)
  y en el "control del año" de la izquierda (C31:F…), y prepara el bloque del mes nuevo.
- Cenas asignadas en la app (cenas.json): fecha y sitio en R:S de la fila del mes, y hoja "CENAS APP".
- Caja de la app (bote.json + premios automáticos): hoja "CAJA APP".
- Números de cada semana (boletos.json): hoja "BOLETOS APP".
- Saldos de Raúl y Ricardo (cuotas.json, se descarga solo): hoja "SALDOS APP".
"""
import sys, json, copy, datetime as dt, urllib.request
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

MESES = ['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE']
WD = 'LMXJVSD'
PREMIO_DESDE = '2027-01-01'   # igual que en la app: premios automáticos a Caja desde el inicio oficial
CAJA_INICIAL = 50
RAW = 'https://raw.githubusercontent.com/MONDOSJD/LOTO/main/'
HDR = Font(bold=True, color='FFFFFF'); HFILL = PatternFill('solid', fgColor='1F6F43')
C = Alignment(horizontal='center', vertical='center')

def monday(d): return d - dt.timedelta(days=d.weekday())
def num(s):
    try: return float(str(s).replace('.', '').replace(',', '.'))
    except Exception: return 0.0

def load(path, name, default):
    if path:
        try: return json.load(open(path, encoding='utf-8'))
        except Exception: pass
    try:
        with urllib.request.urlopen(RAW + name + '?t=' + str(int(dt.datetime.now().timestamp())), timeout=20) as r:
            return json.loads(r.read().decode('utf-8'))
    except Exception:
        return default

def sheet(wb, name, hdr, widths):
    if name in wb.sheetnames: del wb[name]
    ws = wb.create_sheet(name)
    for i, h in enumerate(hdr, 1):
        c = ws.cell(1, i, h); c.font = HDR; c.fill = HFILL; c.alignment = C
    for i, w in enumerate(widths): ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    ws.freeze_panes = 'A2'
    return ws

def premio(r, b):
    """Premio de la peña en un sorteo (misma regla que la app). Devuelve (euros, detalle)."""
    if not b or not b.get('apuestas'): return 0.0, ''
    esc = r.get('escrutinio') or []
    def pz(key):
        for e in esc:
            if key in (e.get('tipo') or ''): return num(e.get('premio'))
        return 0.0
    rein = b.get('reintegro') is not None and r.get('r') is not None and int(b['reintegro']) == int(r['r'])
    tot, det = 0.0, []
    for j, a in enumerate(b['apuestas']):
        if not a: continue
        h = len(set(a) & set(r['n'])); comp = r.get('c') in a; cat = None
        if h == 6: cat = ('Especial', '6+R') if rein else ('1ª', '6')
        elif h == 5 and comp: cat = ('2ª', '5+C')
        elif h == 5: cat = ('3ª', '5')
        elif h == 4: cat = ('4ª', '4')
        elif h == 3: cat = ('5ª', '3')
        if cat:
            v = pz(cat[0])
            if v > 0: tot += v; det.append(f"{['GUI','RIC','RAÚL'][j] if j < 3 else j+1}: {cat[1]} aciertos")
        if rein and h != 6: tot += pz('Reintegro') or 1
    if rein: det.append('Reintegro')
    return round(tot, 2), ' · '.join(det)

def main(xlsx, resp, bolp, botep=None, cenp=None):
    res = load(resp, 'resultados.json', {})
    bol = load(bolp, 'boletos.json', {})
    bote = load(botep, 'bote.json', {'inicial': CAJA_INICIAL, 'movs': []})
    cenas = load(cenp, 'cenas.json', {})
    cuotas = load(None, 'cuotas.json', {})
    wb = openpyxl.load_workbook(xlsx)
    log = []

    # ---- sorteos con puntos ----
    rows = []
    for k in sorted(res):
        r = res[k]
        if not r or len(r.get('n') or []) != 6: continue
        d = dt.date.fromisoformat(k)
        b = bol.get(monday(d).isoformat())
        pts = None
        if b and len(b.get('apuestas', [])) >= 3:
            win = set(r['n']); pts = [len([n for n in b['apuestas'][i] if n in win]) for i in range(3)]
        pr = premio(r, b) if k >= PREMIO_DESDE else (0.0, '')
        rows.append((d, r, b, pts, pr))

    # ---- hoja SORTEOS APP (todos los sorteos oficiales que tiene la app) ----
    ws = sheet(wb, 'SORTEOS APP',
               ['FECHA','DÍA','COMBINACIÓN','C','R','APUESTA GUI','APUESTA RIC','APUESTA RAÚL','REINT.','GUI','RIC','RAÚL','PREMIO €','DETALLE PREMIO'],
               [12,6,22,5,5,20,20,20,7,6,6,6,10,34])
    for i, (d, r, b, pts, pr) in enumerate(rows, 2):
        ap = (b or {}).get('apuestas') or []
        vals = [d, WD[d.weekday()], ' '.join(f'{n:02d}' for n in r['n']), r.get('c'), r.get('r'),
                *[' '.join(f'{n:02d}' for n in ap[j]) if j < len(ap) else None for j in range(3)],
                (b or {}).get('reintegro'), *(pts or [None]*3), pr[0] or None, pr[1] or None]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 1: c.number_format = 'DD/MM/YYYY'
            if j == 13: c.number_format = '#,##0.00 €'
            if j not in (3, 6, 7, 8, 14): c.alignment = C
    log.append(f'SORTEOS APP: {len(rows)} sorteos ({rows[0][0]} a {rows[-1][0]})' if rows else 'SORTEOS APP: sin sorteos')

    # ---- hoja BOLETOS APP ----
    wsb = sheet(wb, 'BOLETOS APP', ['SEMANA (LUNES)','APUESTA GUI','APUESTA RIC','APUESTA RAÚL','REINTEGRO'], [16,20,20,20,11])
    for i, k in enumerate(sorted(bol), 2):
        b = bol[k]; ap = b.get('apuestas') or []
        wsb.cell(i, 1, dt.date.fromisoformat(k)).number_format = 'DD/MM/YYYY'
        for j in range(3): wsb.cell(i, 2 + j, ' '.join(f'{n:02d}' for n in ap[j]) if j < len(ap) else None)
        wsb.cell(i, 5, b.get('reintegro')).alignment = C
    log.append(f'BOLETOS APP: {len(bol)} semanas')

    # ---- hoja CAJA APP (movimientos manuales + premios automáticos) ----
    movs = [(m.get('f'), m.get('c'), float(m.get('i') or 0), 'manual') for m in (bote.get('movs') or [])]
    movs += [(d.isoformat(), '🎉 Premio sorteo · ' + pr[1], pr[0], 'automático') for d, r, b, pts, pr in rows if pr[0] > 0]
    movs.sort(key=lambda x: x[0] or '')
    inicial = float(bote.get('inicial', CAJA_INICIAL) or 0)
    wsc = sheet(wb, 'CAJA APP', ['FECHA','CONCEPTO','INGRESO €','GASTO €','SALDO €','ORIGEN'], [12,48,11,11,11,12])
    wsc.cell(2, 2, 'Saldo inicial'); wsc.cell(2, 5, inicial).number_format = '#,##0.00 €'
    saldo = inicial
    for i, (f, c, v, o) in enumerate(movs, 3):
        saldo += v
        wsc.cell(i, 1, dt.date.fromisoformat(f) if f else None).number_format = 'DD/MM/YYYY'
        wsc.cell(i, 2, c)
        if v >= 0: wsc.cell(i, 3, v).number_format = '#,##0.00 €'
        else: wsc.cell(i, 4, -v).number_format = '#,##0.00 €'
        wsc.cell(i, 5, round(saldo, 2)).number_format = '#,##0.00 €'
        wsc.cell(i, 6, o).alignment = C
    last = len(movs) + 4
    wsc.cell(last, 2, 'CAJA ACTUAL').font = Font(bold=True)
    x = wsc.cell(last, 5, round(saldo, 2)); x.font = Font(bold=True); x.number_format = '#,##0.00 €'
    log.append(f'CAJA APP: {len(movs)} movimientos, caja {round(saldo, 2)} €')

    # ---- hoja CENAS APP ----
    wsn = sheet(wb, 'CENAS APP', ['PERIODO','RESTAURANTE','FECHA'], [14,32,12])
    for i, k in enumerate(sorted(cenas), 2):
        v = cenas[k] or {}
        wsn.cell(i, 1, k); wsn.cell(i, 2, v.get('sitio'))
        try: wsn.cell(i, 3, dt.date.fromisoformat(v.get('fecha'))).number_format = 'DD/MM/YYYY'
        except Exception: wsn.cell(i, 3, v.get('fecha'))
    log.append(f'CENAS APP: {len(cenas)} cenas')

    # ---- hoja SALDOS APP (ingresos de Raúl y Ricardo + gastos semanales automáticos de -3 € cada lunes 19:00 desde 4/1/2027) ----
    wsq = sheet(wb, 'SALDOS APP', ['PERSONA','FECHA','CONCEPTO','IMPORTE €','SALDO €'], [12,12,40,11,11])
    r = 2
    for k, nom in (('raul', 'RAÚL'), ('ric', 'RICARDO')):
        c = cuotas.get(k) or {}
        sal = float(c.get('inicio') or 0)
        wsq.cell(r, 1, nom).font = Font(bold=True); wsq.cell(r, 3, 'Saldo de inicio'); wsq.cell(r, 5, sal).number_format = '#,##0.00 €'; r += 1
        auto = []
        try:
            from zoneinfo import ZoneInfo
            ahora = dt.datetime.now(ZoneInfo('Europe/Madrid')).replace(tzinfo=None)
        except Exception:
            ahora = dt.datetime.utcnow() + dt.timedelta(hours=1)
        d = dt.datetime(2027, 1, 4, 19, 0)
        while d <= ahora:
            auto.append({'f': d.date().isoformat(), 'c': 'Gastos semanales (automático)', 'i': -3}); d += dt.timedelta(days=7)
        for m in sorted((c.get('movs') or []) + auto, key=lambda x: x.get('f') or ''):
            v = float(m.get('i') or 0); sal += v
            wsq.cell(r, 1, nom)
            try: wsq.cell(r, 2, dt.date.fromisoformat(m.get('f'))).number_format = 'DD/MM/YYYY'
            except Exception: wsq.cell(r, 2, m.get('f'))
            wsq.cell(r, 3, m.get('c')); wsq.cell(r, 4, v).number_format = '#,##0.00 €'; wsq.cell(r, 5, round(sal, 2)).number_format = '#,##0.00 €'; r += 1
        x = wsq.cell(r, 3, f'SALDO ACTUAL {nom}'); x.font = Font(bold=True)
        x = wsq.cell(r, 5, round(sal, 2)); x.font = Font(bold=True); x.number_format = '#,##0.00 €'; r += 2
    log.append('SALDOS APP: ' + ', '.join(f"{k} {len((cuotas.get(k) or {}).get('movs') or [])} movs" for k in ('raul', 'ric')))

    h2 = wb['Hoja2']

    # ---- bloque anual de la derecha (M:P, cenas en R:S) ----
    def ysec(y):
        ystart = None
        for rr in range(1, h2.max_row + 2):
            if h2[f'M{rr}'].value == y: ystart = rr
        if ystart is None: return None, None
        last = ystart + 1
        for rr in range(ystart + 1, h2.max_row + 1):
            v = h2[f'M{rr}'].value
            if isinstance(v, int) and v > 2000: break
            if v not in (None, ''): last = rr
        return ystart, last

    def right_row(y, label):
        ys, la = ysec(y)
        if ys is None: return None
        for rr in range(ys + 1, la + 1):
            if str(h2[f'M{rr}'].value).strip().upper() == label: return rr
        return None

    # ---- control del año de la izquierda (C31:F…) ----
    def left_sec(y):
        ys = None
        for rr in range(18, h2.max_row + 2):
            if h2[f'C{rr}'].value == y: ys = rr
        return ys

    def left_add(y, label, vals, style_row=None):
        ys = left_sec(y)
        if ys is None:
            # bloque nuevo debajo del último usado en la columna C
            lastc = max([rr for rr in range(18, h2.max_row + 1) if h2[f'C{rr}'].value not in (None, '')] or [29])
            ys = lastc + 2
            h2[f'C{ys}'] = y
            for col, t in zip('DEF', ['GUI', 'RIC', 'RAUL']): h2[f'{col}{ys}'] = t
            for col in 'CDEF':
                src = h2[f'{col}31']; dst = h2[f'{col}{ys}']
                dst.font = copy.copy(src.font); dst.fill = copy.copy(src.fill); dst.alignment = copy.copy(src.alignment); dst.border = copy.copy(src.border)
        rr = ys + 2; lastrow = None
        while h2[f'C{rr}'].value not in (None, ''):
            if str(h2[f'C{rr}'].value).strip().upper() == label: return False
            lastrow = rr; rr += 1
        h2[f'C{rr}'] = label
        for col, v in zip('DEF', vals): h2[f'{col}{rr}'] = v
        src_r = lastrow or style_row
        if src_r:
            for col in 'CDEF':
                src = h2[f'{col}{src_r}']; dst = h2[f'{col}{rr}']
                dst.font = copy.copy(src.font); dst.fill = copy.copy(src.fill); dst.alignment = copy.copy(src.alignment); dst.border = copy.copy(src.border)
        return True

    # rellenar el control del año con lo que ya está en el bloque de la derecha (p. ej. NOVIEMBRE)
    years = sorted({d.year for d, *_ in rows} | {dt.date.today().year})
    for y in years:
        if left_sec(y) is None and ysec(y)[0] is None: continue
        ys, la = ysec(y)
        if ys is None: continue
        for rr in range(ys + 1, la + 1):
            lab = str(h2[f'M{rr}'].value or '').strip().upper()
            if not lab: continue
            vals = [h2[f'{c}{rr}'].value for c in 'NOP']
            if any(isinstance(v, str) and v.startswith('=') for v in vals): continue
            if (lab in MESES or 'SEMESTRE' in lab or lab == 'AGO-SEP') and left_sec(y) is not None:
                if left_add(y, lab, vals): log.append(f'Control del año {y}: añadido {lab} {vals}')

    # ---- bloque del mes en curso ----
    mes_bloque = str(h2['C3'].value or '').strip().upper()
    con_pts = [x for x in rows if x[3] is not None]
    ultimo = rows[-1][0] if rows else None

    def anio_bloque():
        cand = [d.year for d, *_ in rows if MESES[d.month-1] == mes_bloque]
        return max(cand) if cand else (ultimo.year if ultimo else dt.date.today().year)

    def apuntar(mb, y):
        n = 0
        for d, r, b, pts, pr in rows:
            if MESES[d.month-1] != mb or d.year != y or pts is None: continue
            for rr in range(5, 18):
                if h2[f'C{rr}'].value == d.day:
                    for col, v in zip('DEF', pts): h2[f'{col}{rr}'] = v
                    n += 1; break
        return n

    if mes_bloque in MESES: apuntar(mes_bloque, anio_bloque())
    incompleto = [h2[f'C{rr}'].value for rr in range(5, 18) if isinstance(h2[f'C{rr}'].value, int) and any(h2[f'{c}{rr}'].value is None for c in 'DEF')]
    cambia = ultimo and mes_bloque in MESES and (MESES[ultimo.month-1] != mes_bloque)
    if cambia and incompleto:
        log.append(f'No cierro {mes_bloque}: faltan puntos de los días {incompleto}')
    if cambia and not incompleto:
        y = anio_bloque(); m = MESES.index(mes_bloque) + 1
        tot = [0, 0, 0]
        for rr in range(5, 18):
            for j, col in enumerate('DEF'):
                v = h2[f'{col}{rr}'].value
                if isinstance(v, (int, float)): tot[j] += v
        ys, la = ysec(y)
        if ys is None:
            ys = h2.max_row + 2; h2[f'M{ys}'] = y
            for col, t in zip('NOP', ['GUI','RIC','RAUL']): h2[f'{col}{ys}'] = t
            la = ys + 1
        if right_row(y, mes_bloque) is None:
            la += 1; h2[f'M{la}'] = mes_bloque
            for col, v in zip('NOP', tot): h2[f'{col}{la}'] = v
            log.append(f'Hoja2: total de {mes_bloque} {y}: {tot}')
            if m in (6, 12):
                meses_sem = MESES[0:6] if m == 6 else MESES[6:12]
                st = [0, 0, 0]
                for rr in range(ys + 1, la + 1):
                    if str(h2[f'M{rr}'].value).upper() in meses_sem + ['AGO-SEP']:
                        for j, col in enumerate('NOP'):
                            v = h2[f'{col}{rr}'].value
                            if isinstance(v, (int, float)): st[j] += v
                la += 1; lab = f"{'1º' if m == 6 else '2º'} SEMESTRE {y}"
                h2[f'M{la}'] = lab
                for col, v in zip('NOP', st): h2[f'{col}{la}'] = v
                log.append(f'Hoja2: {lab}: {st}')
                left_add(y, mes_bloque, tot); left_add(y, lab, st)
            else:
                left_add(y, mes_bloque, tot)
        ny, nm = ultimo.year, ultimo.month
        for rr in range(5, 18):
            for col in 'BCDEF': h2[f'{col}{rr}'] = None
        h2['C3'] = MESES[nm-1]
        d = dt.date(ny, nm, 1); rr = 5
        while d.month == nm and rr <= 17:
            if d.weekday() in (0, 3, 5):
                h2[f'B{rr}'] = WD[d.weekday()]; h2[f'C{rr}'] = d.day; rr += 1
            d += dt.timedelta(days=1)
        mes_bloque = MESES[nm-1]
        log.append(f'Hoja2: bloque preparado para {mes_bloque} {ny}')

    puestos = apuntar(mes_bloque, anio_bloque()) if mes_bloque in MESES else 0
    log.append(f'Hoja2: puntos apuntados en {puestos} sorteos de {mes_bloque}')

    # ---- cenas de la app en R:S del bloque de la derecha ----
    for k, v in sorted(cenas.items()):
        try:
            y = int(k[:4]); suf = k[5:]
            lab = (f"{'1º' if suf == 'S1' else '2º'} SEMESTRE {y}") if suf.startswith('S') else MESES[int(suf) - 1]
        except Exception: continue
        rr = right_row(y, lab)
        if rr and h2[f'S{rr}'].value in (None, ''):
            try: h2[f'R{rr}'] = dt.datetime.fromisoformat(v.get('fecha'))
            except Exception: h2[f'R{rr}'] = v.get('fecha')
            h2[f'S{rr}'] = (v.get('sitio') or '').upper()
            log.append(f'Cena {lab} {y}: {v.get("sitio")} ({v.get("fecha")})')

    falt = [d.isoformat() for d, r, b, pts, pr in rows if pts is None and d >= dt.date(2026, 11, 16)]
    if falt: log.append('Sin números guardados para: ' + ', '.join(falt))

    wb.save(xlsx)
    print('\n'.join(log))

if __name__ == '__main__':
    a = sys.argv[1:] + [None] * 5
    main(a[0], a[1], a[2], a[3], a[4])
