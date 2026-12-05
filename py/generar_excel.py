"""Genera el Excel de tablas con la misma estructura que el que ella monta a mano.

Las hojas y celdas coinciden con las que usan las gráficas de su Word
('Particulas ', 'T, HR, CO, CO2', 'By H', 'COVs', 'grafica conjunta t hr'),
así el mismo libro sirve de datos para las gráficas del informe.

Uso: python generar_excel.py <visita.json> <salida.xlsx>
"""
import sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import motor

AZUL = PatternFill('solid', fgColor='1F497D')
GRIS = PatternFill('solid', fgColor='D9D9D9')
AMAR = PatternFill('solid', fgColor='FFFFCC')
FILL_ST = {'ok': PatternFill('solid', fgColor='C6EFCE'), 'warn': PatternFill('solid', fgColor='FFEB9C'), 'bad': PatternFill('solid', fgColor='FFC7CE')}
COLOR_ST = {'ok': '00B050', 'warn': 'F79646', 'bad': 'FF0000'}
B = Font(bold=True)
BW = Font(bold=True, color='FFFFFF')
thin = Side(style='thin', color='BFBFBF')
BORDE = Border(left=thin, right=thin, top=thin, bottom=thin)
FMT_MILES = '#,##0'


def cab(ws, fila, textos, col=1):
    for i, t in enumerate(textos):
        c = ws.cell(fila, col + i, t)
        c.font, c.fill, c.alignment = BW, AZUL, Alignment(horizontal='center', vertical='center', wrap_text=True)


def anchos(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[get_column_letter(i)].width = x


def layout(n):
    """Filas de cada bloque. Con 15 puntos coinciden con la estructura de su Excel de tablas."""
    return dict(
        thr_main=2, thr_th=1 + n + 5, thr_co2=1 + n + 5 + n + 2, thr_pm=1 + n + 5 + 2 * n + 5,
        part_main=4, part_05=3 + n + 25, part_5=3 + n + 25 + n + 3,
        byh_main=2, byh_bh=1 + n + 6, byh_b=1 + n + 6 + n + 2, byh_h=1 + n + 6 + 2 * n + 4,
        cov_main=2, conj=6,
    )


def build(v):
    R = motor.calcular(v)
    pts = v['puntos']
    n = len(pts)
    L = layout(n)
    ext = R['ext']
    st = R['stats']
    wb = Workbook()

    # --- Datos de campo (lo que se apunta en la app) ---
    ws = wb.active
    ws.title = 'Datos campo'
    ws['A1'] = f"{v['centro']} · Informe {v['informe']} · Toma de datos {motor.ffecha(v['fecha_toma'])} ({R['crit']['etiqueta']})"
    ws['A1'].font = Font(bold=True, size=12)
    cab(ws, 3, ['Punto', 'Localización', 'Zona', 'Nº personas', 'T ºC', 'HR %', 'CO2 ppm', 'CO ppm', 'PM 2,5 µg/m3', 'Part. 0,5 µm (cuentas)', 'Part. 5 µm (cuentas)', 'COVs mg/m3', 'Observaciones'])
    for i, p in enumerate(pts):
        r = 4 + i
        vals = [p['n'], p['localizacion'], 'Exterior' if p['exterior'] else p['ida'], p['personas'], p['t'], p['hr'], p['co2'], p['co'], p['pm25'], p['part05_cuentas'], p['part5_cuentas'], p['covs_mg'], p['observaciones']]
        for j, x in enumerate(vals, 1):
            ws.cell(r, j, x).border = BORDE
    anchos(ws, [7, 30, 10, 11, 8, 8, 10, 9, 12, 20, 18, 12, 30])

    # --- Datos laboratorio ---
    ws = wb.create_sheet('Datos laboratorio')
    ws['A1'] = 'Placas de aire (SAS 100 L) · ufc/placa × 10 = ufc/m³'
    ws['A1'].font = Font(bold=True, size=12)
    cab(ws, 3, ['Nº muestra', 'Nº registro bact.', 'Bacterias ufc/placa', 'Nº registro hongos', 'Hongos ufc/placa', 'Identificación (ficha)', 'Texto del informe', 'Aviso'])
    for i, p in enumerate(pts):
        lab = p['lab']
        txt, aviso = motor.texto_identificacion(lab['hongos_ufc_placa'], lab['identificacion'])
        row = ['TE' if p['exterior'] else p['n'], lab['reg_bacterias'], lab['bacterias_ufc_placa'], lab['reg_hongos'], lab['hongos_ufc_placa'], lab['identificacion'], txt, aviso]
        for j, x in enumerate(row, 1):
            c = ws.cell(4 + i, j, x)
            c.border = BORDE
            if aviso and j == 8:
                c.fill = FILL_ST['warn']
    r0 = 6 + n
    ws.cell(r0, 1, 'Superficies de climatizadores (rodac 25 cm²) y cintas de polvo (10 × 10 cm)').font = Font(bold=True, size=12)
    cab(ws, r0 + 1, ['Nº muestra', 'Elemento', 'Bacterias ufc/25 cm²', 'Hongos ufc/25 cm²', 'Límite', 'Peso antes mg', 'Peso después mg', 'Polvo mg/100 cm²', 'Límite polvo', 'Conformidad'])
    r = r0 + 2
    for eq in v['equipos']:
        for m in eq['muestras']:
            e = motor.eval_muestra(m)
            ci = m.get('cinta') or {}
            row = [m['codigo'], f"{eq['nombre']} · {m['elemento']}", m['bacterias'], m['hongos'], f"Bact. < {e['lim']} · Hongos < {e['lim_h']}", ci.get('peso_antes_mg'), ci.get('peso_despues_mg'), e['polvo'], f"< {e['plim']}" if ci else 'N.A.', 'Si' if e['ok'] else 'NO']
            for j, x in enumerate(row, 1):
                c = ws.cell(r, j, x)
                c.border = BORDE
            ws.cell(r, 10).fill = FILL_ST['ok' if e['ok'] else 'bad']
            r += 1
    anchos(ws, [11, 34, 14, 16, 12, 18, 54, 40, 12, 12])

    # --- Puntos ---
    ws = wb.create_sheet('Puntos')
    ws['B2'] = 'CONDICIONES AMBIENTALES INTERIORES'
    ws['B2'].font = B
    for i, p in enumerate(pts):
        ws.cell(3 + i, 2, f"Punto {p['n']}")
        ws.cell(3 + i, 3, p['localizacion'])
    ws['F2'] = 'EVALUACIÓN HIGIÉNICA DEL SISTEMA DE CLIMATIZACIÓN'
    ws['F2'].font = B
    for i, eq in enumerate(v['equipos']):
        ws.cell(3 + i, 6, i + 1)
        ws.cell(3 + i, 7, eq['nombre'])
    anchos(ws, [3, 10, 32, 3, 3, 4, 36])

    # --- Particulas  (con espacio final, como en su Excel) ---
    ws = wb.create_sheet('Particulas ')
    ws['I1'] = 'DATOS PARA GRÁFICAS'
    for c, t in zip('CDEF', ['Nº part', 'Criterio', 'Nº part', 'Criterio']):
        ws[f'{c}2'] = t
    ws['B3'], ws['C3'], ws['E3'], ws['G3'] = 'Área', '0.5µ/m3', '5.0µ/m3', 'Área'
    ws['I2'], ws['I3'], ws['J2'], ws['J3'] = 'Nº part', '0.5µ/m3 x 100', 'Nº part', '5.0µ/m3'
    r = L['part_main']
    for i, p in enumerate(pts):
        d = motor.derivados(p)
        lim = motor.limites(p['ida'], ext)
        ws.cell(r + i, 1, f"Punto {p['n']}")
        ws.cell(r + i, 2, p['localizacion'])
        ws.cell(r + i, 3, d['p05']).number_format = FMT_MILES
        ws.cell(r + i, 4, '-----' if p['exterior'] else f"Int/Ext. <{motor.fnum(lim['p05_ratio'], 1 if lim['p05_ratio'] % 1 else 0)}")
        ws.cell(r + i, 5, d['p5']).number_format = FMT_MILES
        ws.cell(r + i, 6, '-----' if p['exterior'] else f"Int/Ext. <{motor.fnum(lim['p5_ratio'], 1)}")
        ws.cell(r + i, 8, f"Punto {p['n']}")
        ws.cell(r + i, 9, None if d['p05'] is None else d['p05'] / 100).number_format = FMT_MILES
        ws.cell(r + i, 10, d['p5']).number_format = FMT_MILES
    for j, (et, s) in enumerate([('PROMEDIO interior', 'avg'), ('MAXIMO interior', 'max'), ('MINIMO interior', 'min')]):
        rr = r + n + j
        ws.cell(rr, 2, et).font = B
        ws.cell(rr, 3, st('p05')[s]).number_format = FMT_MILES
        ws.cell(rr, 5, st('p5')[s]).number_format = FMT_MILES
    for key, col_head in (('part_05', '0.5µ/m3'), ('part_5', '5.0µ/m3')):
        h = L[key]
        ws.cell(h, 3, 'Nº part')
        ws.cell(h, 4, 'Lím. Criterio confort')
        ws.cell(h + 1, 3, col_head)
        for i, p in enumerate(pts):
            d = motor.derivados(p)
            lim = motor.limites(p['ida'], ext)
            ws.cell(h + 2 + i, 2, f"Punto {p['n']}")
            ws.cell(h + 2 + i, 3, d['p05'] if key == 'part_05' else d['p5']).number_format = FMT_MILES
            if not p['exterior']:
                ws.cell(h + 2 + i, 4, lim['p05_lim'] if key == 'part_05' else lim['p5_lim']).number_format = FMT_MILES
    anchos(ws, [10, 30, 14, 16, 12, 16, 4, 10, 16, 12])

    # --- Part. nuevo: cuentas del contador -> part/m3 ---
    ws = wb.create_sheet('Part. nuevo')
    ws['A1'], ws['B1'], ws['C1'], ws['E1'], ws['F1'] = 'Punto', 'Cuentas 0,5 µm', '0,5 µm/m³', 'Cuentas 5 µm', '5 µm/m³'
    for i, p in enumerate(pts):
        d = motor.derivados(p)
        ws.cell(2 + i, 1, f"Punto {p['n']}")
        ws.cell(2 + i, 2, p['part05_cuentas'])
        ws.cell(2 + i, 3, d['p05']).number_format = FMT_MILES
        ws.cell(2 + i, 5, p['part5_cuentas'])
        ws.cell(2 + i, 6, d['p5']).number_format = FMT_MILES
    ws.cell(3 + n, 1, 'Conversión: cuentas × 1000 / 2,83 (volumen de muestreo 2,83 L)').font = Font(italic=True)
    anchos(ws, [10, 16, 14, 3, 14, 12])

    # --- T, HR, CO, CO2 ---
    ws = wb.create_sheet('T, HR, CO, CO2')
    c = R['crit']
    heads = ['T ºC', 'criterio', 'HR %', 'criterio', 'CO2 ppm', 'criterio', 'CO ppm', 'criterio', 'PM 2,5 µg/m3', 'criterio']
    for j, t in enumerate(heads):
        ws.cell(1, 3 + j, t).font = B
    r = L['thr_main']
    for i, p in enumerate(pts):
        d = motor.derivados(p)
        lim = motor.limites(p['ida'], ext)
        ex = p['exterior']
        row = [f"Punto {p['n']}", p['localizacion'], d['t'], '-----' if ex else f"{c['t'][0]}-{c['t'][1]}", d['hr'], '-----' if ex else f"{c['hr'][0]}-{c['hr'][1]}",
               d['co2'], '' if ex else f"Int-Ext. <{lim['co2_dif']}", d['co'], '-----' if ex else '<3', d['pm'], '' if ex else f"< {lim['pm']}"]
        for j, x in enumerate(row, 1):
            ws.cell(r + i, j, x)
    for j, (et, s) in enumerate([('PROMEDIO interior', 'avg'), ('MAXIMO interior', 'max'), ('MINIMO interior', 'min')]):
        rr = r + n + j
        ws.cell(rr, 2, et).font = B
        for col, k, dec in ((3, 't', '0.0'), (5, 'hr', '0.0'), (7, 'co2', '0'), (9, 'co', '0'), (11, 'pm', '0')):
            ws.cell(rr, col, st(k)[s]).number_format = dec
    h = L['thr_th']
    ws.cell(h, 2, 'T ºC'), ws.cell(h, 3, 'HR %')
    for i, p in enumerate(pts):
        ws.cell(h + 1 + i, 1, f"PUNTO {p['n']}")
        ws.cell(h + 1 + i, 2, p['t'])
        ws.cell(h + 1 + i, 3, p['hr'])
    for key, k, name, limf in (('thr_co2', 'co2', 'CO2 ppm', 'co2_lim'), ('thr_pm', 'pm', 'PM 2,5 µg/m3', 'pm')):
        h = L[key]
        ws.cell(h, 2, name)
        ws.cell(h, 3, 'Límite criterio confort')
        for i, p in enumerate(pts):
            ws.cell(h + 1 + i, 1, f"PUNTO {p['n']}")
            ws.cell(h + 1 + i, 2, motor.derivados(p)[k])
            if not p['exterior']:
                ws.cell(h + 1 + i, 3, motor.limites(p['ida'], ext)[limf])
    anchos(ws, [10, 30, 8, 10, 8, 10, 10, 14, 8, 8, 12, 9])

    # --- By H (bacterias y hongos) ---
    ws = wb.create_sheet('By H')
    ws['C1'], ws['D1'], ws['E1'], ws['F1'] = 'Bacterias aerobias 35ºC ufc/m3', 'Criterio', 'Mohos y levaduras 30ºC ufc/m3', 'Criterio'
    r = L['byh_main']
    for i, p in enumerate(pts):
        d = motor.derivados(p)
        lim = motor.limites(p['ida'], ext)
        ex = p['exterior']
        for j, x in enumerate([f"Punto {p['n']}", p['localizacion'], d['b'], '---' if ex else f"{lim['b']} ufc/m³ o ratio int/ext < 1,75", d['h'], '---' if ex else f"{lim['h']} ufc/m³ o ratio int/ext <0,75"], 1):
            ws.cell(r + i, j, x)
    for j, (et, s) in enumerate([('PROMEDIO interior', 'avg'), ('MAXIMO interior', 'max'), ('MINIMO interior', 'min')]):
        rr = r + n + j
        ws.cell(rr, 2, et).font = B
        ws.cell(rr, 3, None if st('b')[s] is None else round(st('b')[s]))
        ws.cell(rr, 5, None if st('h')[s] is None else round(st('h')[s]))
    h = L['byh_bh']
    ws.cell(h, 2, 'Bacterias aerobias 35ºC ufc/m3')
    ws.cell(h, 3, 'Mohos y levaduras 30ºC ufc/m3')
    for i, p in enumerate(pts):
        d = motor.derivados(p)
        ws.cell(h + 1 + i, 1, f"Punto {p['n']}")
        ws.cell(h + 1 + i, 2, d['b'])
        ws.cell(h + 1 + i, 3, d['h'])
    for key, k, name in (('byh_b', 'b', 'Bacterias aerobias 35ºC ufc/m3'), ('byh_h', 'h', 'Mohos y levaduras 30ºC ufc/m3')):
        h = L[key]
        ws.cell(h, 2, name)
        ws.cell(h, 3, 'Lím. Criterio Confort')
        for i, p in enumerate(pts):
            ws.cell(h + 1 + i, 1, f"Punto {p['n']}")
            ws.cell(h + 1 + i, 2, motor.derivados(p)[k])
            if not p['exterior']:
                ws.cell(h + 1 + i, 3, motor.limites(p['ida'], ext)[k])
    anchos(ws, [10, 32, 16, 34, 16, 34])

    # --- Check list (semáforo) ---
    ws = wb.create_sheet('Check list')
    orden = ['t', 'hr', 'co2', 'co', 'pm', 'cov', 'p05', 'p5', 'b', 'h']
    cab(ws, 1, ['', '', 'T ºC', 'HR %', 'CO2', 'CO', 'PM 2,5', 'COVs', 'part', 'part', 'Bact.', 'Hong'])
    for j, u in enumerate(['', '', '', '', 'ppm', 'ppm', 'µg/m3', 'µg/m3', '0.5 µm', '5 µm', 'ufc/m3', 'ufc/m3'], 1):
        ws.cell(2, j, u).alignment = Alignment(horizontal='center')
    for i, p in enumerate(R['inter']):
        ws.cell(3 + i, 1, f"Punto {p['n']}")
        ws.cell(3 + i, 2, p['localizacion'])
        for j, k in enumerate(orden):
            s = R['est'][p['n']][k]
            cc = ws.cell(3 + i, 3 + j, '✓' if s == 'ok' else ('!' if s == 'warn' else '✗' if s == 'bad' else '—'))
            cc.font = Font(bold=True, color=COLOR_ST.get(s, 'A6A6A6'), size=13)
            cc.alignment = Alignment(horizontal='center')
    rr = 4 + len(R['inter'])
    ws.cell(rr, 1, '✓ cumple criterio confort · ! supera criterio confort pero no límite · ✗ supera límite (no conforme) · — sin dato').font = Font(italic=True)
    anchos(ws, [10, 30] + [8] * 10)

    # --- Dictamen conformidad ---
    ws = wb.create_sheet('Dictamen conformidad')
    cab(ws, 1, ['Parámetro', 'Nº Aptos', 'Nº Total', '% Apto', 'Apto >75%'])
    for i, d in enumerate(R['dic']):
        for j, x in enumerate([d['etiqueta'], d['ok'], d['tot'], d['pct'], 'Si' if d['apto'] else 'No'], 1):
            ws.cell(2 + i, j, x).border = BORDE
        ws.cell(2 + i, 5).fill = FILL_ST['ok' if d['apto'] else 'bad']
    rr = 3 + len(R['dic'])
    ws.cell(rr, 1, 'CALIDAD AMBIENTAL INTERIOR').font = B
    ws.cell(rr, 5, 'CONFORME' if R['conforme'] else 'NO CONFORME').font = B
    cab(ws, rr + 2, ['Climatización', 'Nº Aptos', 'Nº Total', '% Apto', 'Apto >75%'])
    for i, d in enumerate(R['dic_clima']):
        for j, x in enumerate([d['nombre'], d['ok'], d['tot'], d['pct'], 'SI' if d['apto'] else 'NO'], 1):
            ws.cell(rr + 3 + i, j, x).border = BORDE
    ws.cell(rr + 3 + len(R['dic_clima']), 5, 'CONFORME' if R['clima_conforme'] else 'NO CONFORME').font = B
    anchos(ws, [50, 10, 10, 10, 14])

    # --- grafica conjunta t hr ---
    ws = wb.create_sheet('grafica conjunta t hr')
    for col, t in zip('CDEFGH', ['T ºC', 'HR %', 'CO2 ppm', 'CO2 ppm (x10)', 'CO ppm (/10)', 'PM 2,5 µg/m3']):
        ws[f'{col}5'] = t
    for i, p in enumerate(pts):
        d = motor.derivados(p)
        r = L['conj'] + i
        ws.cell(r, 2, f"Punto {p['n']}")
        ws.cell(r, 3, d['t'])
        ws.cell(r, 4, d['hr'])
        ws.cell(r, 6, None if d['co2'] is None else d['co2'] / 10)
        ws.cell(r, 7, None if d['co'] is None else d['co'] / 10)
        ws.cell(r, 8, d['pm'])
        ws.cell(r, 10, d['co2'])

    # --- COVs ---
    ws = wb.create_sheet('COVs')
    ws['C1'], ws['D1'], ws['E1'], ws['I1'], ws['J1'] = 'COVs mg/m3', 'COVs µg/m3', 'Criterio', 'COVs µg/m3', 'Límite criterio confort'
    for i, p in enumerate(pts):
        d = motor.derivados(p)
        lim = motor.limites(p['ida'], ext)
        r = L['cov_main'] + i
        ws.cell(r, 1, f"Punto {p['n']}")
        ws.cell(r, 2, p['localizacion'])
        ws.cell(r, 3, d['cov_mg']).number_format = '0.00'
        ws.cell(r, 4, d['cov'])
        ws.cell(r, 5, '' if p['exterior'] else f"< {lim['cov']} µg/m3")
        ws.cell(r, 8, f"Punto {p['n']}")
        ws.cell(r, 9, d['cov'])
        if not p['exterior']:
            ws.cell(r, 10, lim['cov'])
    anchos(ws, [10, 30, 12, 12, 14, 3, 3, 10, 12, 20])

    graficas_excel(wb, n, L)
    return wb, R, L


def graficas_excel(wb, n, L):
    """Las mismas gráficas que pega en el Word, dentro del Excel."""
    def combo(ws, title, h, anchor, ylab):
        bar = BarChart()
        bar.title, bar.y_axis.title = title, ylab
        bar.add_data(Reference(ws, min_col=2, min_row=h, max_row=h + n), titles_from_data=True)
        bar.set_categories(Reference(ws, min_col=1, min_row=h + 1, max_row=h + n))
        line = LineChart()
        line.add_data(Reference(ws, min_col=3, min_row=h, max_row=h + n), titles_from_data=True)
        bar += line
        bar.height, bar.width = 7.5, 16
        ws.add_chart(bar, anchor)

    ws = wb['T, HR, CO, CO2']
    lc = LineChart()
    lc.title = 'Temperatura y humedad relativa'
    lc.add_data(Reference(ws, min_col=2, max_col=3, min_row=L['thr_th'], max_row=L['thr_th'] + n), titles_from_data=True)
    lc.set_categories(Reference(ws, min_col=1, min_row=L['thr_th'] + 1, max_row=L['thr_th'] + n))
    lc.height, lc.width = 7.5, 16
    ws.add_chart(lc, f"E{L['thr_th']}")
    combo(ws, 'CO2 ppm', L['thr_co2'], f"E{L['thr_co2']}", 'ppm')
    combo(ws, 'PM 2,5 µg/m3', L['thr_pm'], f"E{L['thr_pm']}", 'µg/m³')

    ws = wb['By H']
    bc = BarChart()
    bc.title = 'Aerobios y hongos en ambiente'
    bc.add_data(Reference(ws, min_col=2, max_col=3, min_row=L['byh_bh'], max_row=L['byh_bh'] + n), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=1, min_row=L['byh_bh'] + 1, max_row=L['byh_bh'] + n))
    bc.height, bc.width = 7.5, 16
    ws.add_chart(bc, f"H{L['byh_bh']}")
    combo(ws, 'Bacterias aerobias ufc/m3', L['byh_b'], f"H{L['byh_b']}", 'ufc/m³')
    combo(ws, 'Mohos y levaduras ufc/m3', L['byh_h'], f"H{L['byh_h']}", 'ufc/m³')

    ws = wb['Particulas ']
    for key, t in (('part_05', 'Partículas 0,5 µm/m3'), ('part_5', 'Partículas 5 µm/m3')):
        h = L[key]
        lc = LineChart()
        lc.title = t
        lc.add_data(Reference(ws, min_col=3, max_col=4, min_row=h + 1, max_row=h + 1 + n), titles_from_data=True)
        lc.set_categories(Reference(ws, min_col=2, min_row=h + 2, max_row=h + 1 + n))
        lc.height, lc.width = 7.5, 16
        ws.add_chart(lc, f"F{h}")

    ws = wb['COVs']
    bar = BarChart()
    bar.title = 'COVs µg/m3'
    bar.add_data(Reference(ws, min_col=9, min_row=1, max_row=1 + n), titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=8, min_row=2, max_row=1 + n))
    line = LineChart()
    line.add_data(Reference(ws, min_col=10, min_row=1, max_row=1 + n), titles_from_data=True)
    bar += line
    bar.height, bar.width = 7.5, 16
    ws.add_chart(bar, f"L2")


if __name__ == '__main__':
    v = motor.cargar(sys.argv[1])
    wb, R, L = build(v)
    wb.save(sys.argv[2])
    print('Excel generado:', sys.argv[2])
