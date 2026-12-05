"""Genera el informe Word partiendo de su propio informe como plantilla.

Mantiene todo su diseño (portada, estilos, textos de la norma, fotos, anexos) y
reescribe lo que depende de la visita: datos, tablas, gráficas (con su Excel
dentro, editables), fichas de placas, semáforo, dictamen y textos.

Se adapta a cualquier número de puntos, equipos y muestras: clona las fichas de
placas y las secciones de equipos de la plantilla y mete las fotos de la app
(o un recuadro "Foto pendiente" si falta alguna).

Uso: python generar_word.py <visita.json> <plantilla.docx> <salida.docx>
"""
import io
import re
import sys
from copy import deepcopy

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

import generar_excel
import motor
from motor import fnum

C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
CN = lambda t: f'{{{C_NS}}}{t}'
COLOR_SEM = {'ok': '00B050', 'warn': 'F79646', 'bad': 'FF0000'}
FILL_OK, FILL_MAL = 'EAF1DD', 'F2DBDB'
log = []


# ---------- utilidades de texto ----------

def _t_preserve(t):
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


def set_par(p, text):
    """Pone el texto en la primera w:t del párrafo (conserva su formato) y vacía el resto."""
    ts = list(p.iter(qn('w:t')))
    if ts:
        ts[0].text = text
        _t_preserve(ts[0])
        for t in ts[1:]:
            t.text = ''
        return
    r = OxmlElement('w:r')
    ppr = p.find(qn('w:pPr'))
    if ppr is not None and ppr.find(qn('w:rPr')) is not None:
        r.append(deepcopy(ppr.find(qn('w:rPr'))))
    t = OxmlElement('w:t')
    t.text = text
    _t_preserve(t)
    r.append(t)
    p.append(r)


def set_cell(tc, text, color=None, fill=None):
    ps = tc.findall(qn('w:p'))
    set_par(ps[0], text)
    for p in ps[1:]:
        for t in p.iter(qn('w:t')):
            t.text = ''
    if color is not False:
        for rpr in list(tc.iter(qn('w:rPr'))):
            c = rpr.find(qn('w:color'))
            if color:
                if c is None:
                    c = OxmlElement('w:color')
                    rpr.append(c)
                c.set(qn('w:val'), color)
            elif c is not None and color is None and c.get(qn('w:val')) == 'FF0000':
                rpr.remove(c)
    if fill:
        tcpr = tc.find(qn('w:tcPr'))
        shd = tcpr.find(qn('w:shd'))
        if shd is None:
            shd = OxmlElement('w:shd')
            shd.set(qn('w:val'), 'clear')
            shd.set(qn('w:color'), 'auto')
            tcpr.append(shd)
        shd.set(qn('w:fill'), fill)


def cell_text(tc):
    return ''.join(t.text or '' for t in tc.iter(qn('w:t')))


def par_text(p):
    return ''.join(t.text or '' for t in p.iter(qn('w:t')))


def set_after_label(p, label, value):
    """'INFORME:\t\t\tI8/26' -> conserva la etiqueta y su formato y cambia solo el valor."""
    spans, full = [], ''
    for r in p.iter(qn('w:r')):
        tx = ''.join(t.text or '' for t in r.findall(qn('w:t')))
        spans.append((r, len(full), len(full) + len(tx)))
        full += tx
    i = full.find(label)
    if i < 0:
        return False
    end = i + len(label)
    placed = False
    for r, a, b in spans:
        ts = r.findall(qn('w:t'))
        if not ts or b <= end:
            continue
        if a < end < b:
            ts[0].text = full[a:end]
            _t_preserve(ts[0])
            for t in ts[1:]:
                t.text = ''
            continue
        if not placed:
            ts[0].text = value
            _t_preserve(ts[0])
            for t in ts[1:]:
                t.text = ''
            placed = True
        else:
            for t in ts:
                t.text = ''
    if not placed:
        last = spans[-1][0]
        nr = deepcopy(last)
        for t in nr.findall(qn('w:t')):
            t.text = ''
        t0 = nr.find(qn('w:t'))
        if t0 is None:
            t0 = OxmlElement('w:t')
            nr.append(t0)
        t0.text = value
        _t_preserve(t0)
        last.addnext(nr)
    return True


def has_drawing(p):
    return p.find('.//' + qn('w:drawing')) is not None or p.find('.//' + qn('w:pict')) is not None


def fill_pars(pars, texts):
    """Reparte textos en párrafos existentes; clona el último si faltan y quita los que sobran."""
    if not pars:
        return
    for i, t in enumerate(texts):
        if i < len(pars):
            set_par(pars[i], t)
        else:
            nuevo = deepcopy(pars[-1])
            set_par(nuevo, t)
            (pars[i - 1] if i - 1 < len(pars) else pars[-1]).addnext(nuevo)
            pars.append(nuevo)
    for p in pars[len(texts):]:
        if has_drawing(p):
            for t in p.iter(qn('w:t')):
                t.text = ''
        else:
            p.getparent().remove(p)


# ---------- tablas ----------

def rows(tbl):
    return tbl.findall(qn('w:tr'))


def cells(tr):
    return tr.findall(qn('w:tc'))


def vmerge(tc):
    pr = tc.find(qn('w:tcPr'))
    v = pr.find(qn('w:vMerge')) if pr is not None else None
    return None if v is None else (v.get(qn('w:val')) or 'continue')


def rebuild_points(tbl, n_head, pts, fill, merge_cols):
    """Rehace las filas de puntos interiores. merge_cols: {col: 'global'|'ida'} columnas de criterio fusionadas."""
    trs = rows(tbl)
    t_restart, t_cont = deepcopy(trs[n_head]), deepcopy(trs[n_head + 1])
    data = [tr for tr in trs[n_head:] if cell_text(cells(tr)[0]).strip().lower().startswith('punto')]
    ext_tr = data[-1]
    for tr in data[:-1]:
        tbl.remove(tr)
    inter = [p for p in pts if not p['exterior']]
    prev_ida = None
    for i, p in enumerate(inter):
        tr = deepcopy(t_cont)
        tcs = cells(tr)
        for col, kind in merge_cols.items():
            first = i == 0 or (kind == 'ida' and p['ida'] != prev_ida)
            if first:
                new_tc = deepcopy(cells(t_restart)[col])
                tr.replace(tcs[col], new_tc)
        prev_ida = p['ida']
        fill(cells(tr), p, False)
        ext_tr.addprevious(tr)
    ext = next(p for p in pts if p['exterior'])
    fill(cells(ext_tr), ext, True)
    return ext_tr


def rebuild_simple(tbl, n_head, items, fill):
    trs = rows(tbl)
    tmpl = deepcopy(trs[n_head])
    for tr in trs[n_head:]:
        tbl.remove(tr)
    for it in items:
        tr = deepcopy(tmpl)
        fill(cells(tr), it)
        tbl.append(tr)


# ---------- gráficas ----------

def ref(sheet, col, r1, r2=None):
    s = f"'{sheet}'" if re.search(r'[^A-Za-z0-9_]', sheet) else sheet
    return f"{s}!${col}${r1}" + (f":${col}${r2}" if r2 else '')


def set_cache_str(parent, f, labels):
    """parent = c:tx o c:cat. Deja un c:strRef con su caché."""
    for ch in list(parent):
        parent.remove(ch)
    sr = etree.SubElement(parent, CN('strRef'))
    etree.SubElement(sr, CN('f')).text = f
    sc = etree.SubElement(sr, CN('strCache'))
    etree.SubElement(sc, CN('ptCount')).set('val', str(len(labels)))
    for i, l in enumerate(labels):
        pt = etree.SubElement(sc, CN('pt'))
        pt.set('idx', str(i))
        etree.SubElement(pt, CN('v')).text = str(l)


def set_cache_num(val, f, values):
    nr = val.find(CN('numRef'))
    fc = nr.find(f"{CN('numCache')}/{CN('formatCode')}") if nr is not None else None
    fmt_code = fc.text if fc is not None else 'General'
    for ch in list(val):
        val.remove(ch)
    nr = etree.SubElement(val, CN('numRef'))
    etree.SubElement(nr, CN('f')).text = f
    nc = etree.SubElement(nr, CN('numCache'))
    etree.SubElement(nc, CN('formatCode')).text = fmt_code
    etree.SubElement(nc, CN('ptCount')).set('val', str(len(values)))
    for i, x in enumerate(values):
        if x is None:
            continue
        pt = etree.SubElement(nc, CN('pt'))
        pt.set('idx', str(i))
        etree.SubElement(pt, CN('v')).text = repr(float(x))


def chart_specs(wb, L, n):
    """Para cada gráfica (en orden del documento): hoja, columna de categorías, fila de inicio, series (columna valores, nombre)."""
    def col_vals(sheet, col, r1):
        ws = wb[sheet]
        return [ws[f'{col}{r}'].value for r in range(r1, r1 + n)]

    def S(sheet, cat_col, r1, series):
        cats = col_vals(sheet, cat_col, r1)
        out = []
        for vcol, name_cells in series:
            ws = wb[sheet]
            name = ' '.join(str(ws[c].value) for c in name_cells if ws[c].value is not None)
            nref = ref(sheet, name_cells[0][0], int(name_cells[0][1:]), int(name_cells[-1][1:]) if len(name_cells) > 1 else None)
            out.append(dict(name=name, name_ref=nref, cat_ref=ref(sheet, cat_col, r1, r1 + n - 1), cats=cats,
                            val_ref=ref(sheet, vcol, r1, r1 + n - 1), vals=col_vals(sheet, vcol, r1)))
        return out

    conj, part, thr, byh = 'grafica conjunta t hr', 'Particulas ', 'T, HR, CO, CO2', 'By H'
    p05, p5 = L['part_05'], L['part_5']
    return [
        S(conj, 'B', 6, [('H', ['H5']), ('C', ['C5']), ('D', ['D5']), ('E', ['E5']), ('F', ['F5']), ('G', ['G5'])]),
        S(part, 'H', 4, [('I', ['I2', 'I3']), ('J', ['J2', 'J3'])]),
        S(byh, 'A', L['byh_bh'] + 1, [('B', [f"B{L['byh_bh']}"]), ('C', [f"C{L['byh_bh']}"])]),
        S('COVs', 'H', 2, [('I', ['I1']), ('J', ['J1'])]),
        S(thr, 'A', L['thr_th'] + 1, [('B', [f"B{L['thr_th']}"]), ('C', [f"C{L['thr_th']}"])]),
        S(thr, 'A', L['thr_co2'] + 1, [('B', [f"B{L['thr_co2']}"]), ('C', [f"C{L['thr_co2']}"])]),
        S(thr, 'A', L['thr_pm'] + 1, [('B', [f"B{L['thr_pm']}"]), ('C', [f"C{L['thr_pm']}"])]),
        S(part, 'B', p05 + 2, [('C', [f'C{p05}', f'C{p05 + 1}']), ('D', [f'D{p05}', f'D{p05 + 1}'])]),
        S(part, 'B', p5 + 2, [('C', [f'C{p5}', f'C{p5 + 1}']), ('D', [f'D{p5}', f'D{p5 + 1}'])]),
        S(byh, 'A', L['byh_b'] + 1, [('B', [f"B{L['byh_b']}"]), ('C', [f"C{L['byh_b']}"])]),
        S(byh, 'A', L['byh_h'] + 1, [('B', [f"B{L['byh_h']}"]), ('C', [f"C{L['byh_h']}"])]),
        S('COVs', 'H', 2, [('I', ['I1']), ('J', ['J1'])]),
    ]


def update_chart(part, specs, xlsx_bytes):
    root = etree.fromstring(part.blob)
    sers = root.findall('.//' + CN('ser'))
    if len(sers) != len(specs):
        log.append(f"Gráfica {part.partname}: {len(sers)} series en la plantilla y {len(specs)} en los datos")
    for ser, sp in zip(sers, specs):
        tx = ser.find(CN('tx'))
        if tx is not None:
            set_cache_str(tx, sp['name_ref'], [sp['name']])
        cat = ser.find(CN('cat'))
        if cat is not None:
            set_cache_str(cat, sp['cat_ref'], sp['cats'])
        val = ser.find(CN('val'))
        if val is not None:
            set_cache_num(val, sp['val_ref'], sp['vals'])
    part._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    for rel in part.rels.values():
        if rel.reltype.endswith('/package'):
            rel.target_part._blob = xlsx_bytes


# ---------- bloques que se repiten (fichas, equipos, muestras) ----------

A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'


def ptext(el):
    return ''.join(t.text or '' for t in el.iter(qn('w:t'))).strip()


def is_p(el):
    return el.tag == qn('w:p')


def has_sect(el):
    return el.find('.//' + qn('w:sectPr')) is not None


def limpiar_clon(el):
    """Quita marcadores e ids que no pueden repetirse en un clon."""
    for tag in ('w:bookmarkStart', 'w:bookmarkEnd'):
        for b in list(el.iter(qn(tag))):
            if b.getparent() is not None:
                b.getparent().remove(b)
    for x in el.iter():
        for a in (f'{{{W14}}}paraId', f'{{{W14}}}textId'):
            if a in x.attrib:
                del x.attrib[a]
    return el


def clonar(els):
    marcas = (qn('w:bookmarkStart'), qn('w:bookmarkEnd'))
    return [limpiar_clon(deepcopy(e)) for e in els if e.tag not in marcas]


def insertar_antes(anchor, els):
    for e in els:
        anchor.addprevious(e)


def quitar(els):
    for e in els:
        if e.getparent() is not None:
            e.getparent().remove(e)


def buscar(els, pred, start=0):
    for i in range(start, len(els)):
        if pred(els[i]):
            return i
    return None


_placeholder = None


def placeholder_png():
    global _placeholder
    if _placeholder is None:
        from PIL import Image, ImageDraw, ImageFont
        im = Image.new('RGB', (600, 800), (235, 238, 237))
        dr = ImageDraw.Draw(im)
        try:
            f = ImageFont.load_default(size=44)
        except TypeError:
            f = ImageFont.load_default()
        dr.rectangle([8, 8, 591, 791], outline=(170, 175, 173), width=4)
        dr.text((300, 400), 'Foto pendiente', fill=(110, 115, 113), font=f, anchor='mm')
        b = io.BytesIO()
        im.save(b, 'PNG')
        _placeholder = b.getvalue()
    return _placeholder


def foto_bytes(data_url):
    if data_url and isinstance(data_url, str) and data_url.startswith('data:'):
        import base64
        return base64.b64decode(data_url.split(',', 1)[1])
    return None


def img_size(b):
    from PIL import Image
    with Image.open(io.BytesIO(b)) as im:
        return im.size


def _celda_imagen(c, data, alto_cm, ancho_max_cm):
    from docx.shared import Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    data = data or placeholder_png()
    w, h = img_size(data)
    alto = Cm(alto_cm)
    ancho = int(alto * w / h)
    if ancho > Cm(ancho_max_cm):
        ancho = Cm(ancho_max_cm)
        alto = int(ancho * h / w)
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(io.BytesIO(data), width=ancho, height=alto)


def _pie(c, texto, negrita=False, size=None):
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    p = c.paragraphs[0] if not c.paragraphs[0].runs else c.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(texto)
    r.font.name = 'Calibri'
    r.bold = negrita
    if size:
        r.font.size = Pt(size)


def tabla_placas(d, anchor_p, foto_b, foto_h):
    """Las dos fotos de la ficha, con su pie, en una tabla sin bordes que va con el texto (no flota)."""
    t = d.add_table(rows=2, cols=2)
    for j, (f, pie) in enumerate(((foto_b, 'CULTIVO BACTERIAS'), (foto_h, 'CULTIVO HONGOS'))):
        _celda_imagen(t.rows[0].cells[j], foto_bytes(f), 5.0, 7.0)
        _pie(t.rows[1].cells[j], pie)
    anchor_p.addnext(t._tbl)


def galeria(d, anchor_p, fotos, ancho_cm=7.4, alto_max_cm=6.5):
    """Tabla de 2 columnas con foto y pie, sin bordes, insertada después de anchor_p."""
    from docx.shared import Cm, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    if not fotos:
        return
    t = d.add_table(rows=0, cols=2)
    for i in range(0, len(fotos), 2):
        row = t.add_row().cells
        for j, (pie, data) in enumerate(fotos[i:i + 2]):
            c = row[j]
            p1 = c.paragraphs[0]
            p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p1.add_run(pie)
            r.bold = True
            r.font.name = 'Calibri'
            r.font.size = Pt(10)
            p2 = c.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            data = data or placeholder_png()
            w, h = img_size(data)
            ancho = Cm(ancho_cm)
            alto = int(ancho * h / w)
            if alto > Cm(alto_max_cm):
                alto = Cm(alto_max_cm)
                ancho = int(alto * w / h)
            p2.add_run().add_picture(io.BytesIO(data), width=ancho, height=alto)
    anchor_p.addnext(t._tbl)
    # separación con lo siguiente
    sep = OxmlElement('w:p')
    t._tbl.addnext(sep)


def llenar_ficha(els, cabecera, reg_b, txt_b, reg_h, txt_h, ident, foto_b, foto_h, d):
    """Rellena una ficha de placa (aire o superficie) clonada de la plantilla."""
    ps = [e for e in els if is_p(e)]
    i_head = buscar(ps, lambda e: bool(ptext(e)))
    set_par(ps[i_head], cabecera)
    i_rb = buscar(ps, lambda e: ptext(e).startswith('Muestra para recuento de bacterias'))
    i_cb = buscar(ps, lambda e: ptext(e).startswith('Recuento de bacterias'), i_rb)
    i_rh = buscar(ps, lambda e: ptext(e).startswith('Muestra para recuento de hongos'), i_cb)
    i_ch = buscar(ps, lambda e: ptext(e).startswith('Recuento de hongos'), i_rh)
    i_cult = buscar(ps, lambda e: 'CULTIVO' in ptext(e) and has_drawing(e), i_ch)
    if i_cult is None:  # plantilla ya generada: las fotos van en una tabla
        tab = next((e for e in els if e.tag == qn('w:tbl') and 'CULTIVO BACTERIAS' in ptext(e)), None)
        i_cult = len(ps)
        if tab is not None:
            tab.getparent().remove(tab)
    set_after_label(ps[i_rb], '(Ref. lab', f" {reg_b}):")
    set_after_label(ps[i_cb], 'Recuento de bacterias:', ' ' + txt_b)
    set_after_label(ps[i_rh], '(Ref. lab', f" {reg_h})")
    set_after_label(ps[i_ch], 'Recuento de hongos filamentosos:', ' ' + txt_h)
    entre = [e for e in ps[i_ch + 1:i_cult] if ptext(e) and not has_drawing(e)]
    if entre:
        set_par(entre[0], ident)
        for e in entre[1:]:
            set_par(e, '')
    elif ident:
        nuevo = deepcopy(ps[i_ch])
        set_par(nuevo, ident)
        ps[i_ch].addnext(nuevo)
    if i_cult < len(ps):
        for e in ps[i_cult + 1:]:
            if ptext(e):
                break
            if has_drawing(e) and e.getparent() is not None:
                e.getparent().remove(e)
        tabla_placas(d, ps[i_cult], foto_b, foto_h)
        ps[i_cult].getparent().remove(ps[i_cult])
    else:
        ultimo = next((e for e in reversed(ps[:i_cult]) if ptext(e) and e.getparent() is not None), ps[i_ch])
        tabla_placas(d, ultimo, foto_b, foto_h)


def bloques_por_cabecera(els, es_cabecera, fin):
    """Corta una lista de elementos en bloques que empiezan en cada cabecera, hasta el índice fin."""
    idx = [i for i in range(fin) if is_p(els[i]) and es_cabecera(els[i])]
    return [els[a:b] for a, b in zip(idx, idx[1:] + [fin])], idx


def rehacer_bloques(body_els, ini, fin, es_cabecera, n, rellenar):
    """Sustituye los bloques entre ini y fin por n clones del primero, conservando saltos de sección del final."""
    region = body_els[ini:fin]
    bloques, idx = bloques_por_cabecera(region, es_cabecera, len(region))
    if not bloques:
        log.append('No encuentro los bloques a repetir en la plantilla')
        return
    plantilla = bloques[0]
    if len(bloques) > 1 and bloques[0][-1] is not None:
        pass
    # el último bloque puede arrastrar saltos de sección que hay que conservar
    ultimo = bloques[-1]
    k_cult = max([i for i, e in enumerate(ultimo) if is_p(e) and has_drawing(e)] or [0])
    conservar = [e for e in ultimo[k_cult + 1:] if has_sect(e)]
    if len(bloques) == 1:
        plantilla = [e for e in plantilla if e not in conservar]
    anchor = conservar[0] if conservar else body_els[fin]
    tmpl = clonar([e for e in plantilla if not has_sect(e)])
    quitar([e for b in bloques for e in b if e not in conservar])
    for k in range(n):
        nuevos = clonar(tmpl)
        insertar_antes(anchor, nuevos)
        rellenar(k, nuevos)


# ---------- generación ----------

def generar(v, plantilla, salida):
    R = motor.calcular(v)
    T = motor.textos(v, R)
    wb, _, L = generar_excel.build(v)
    buf = io.BytesIO()
    wb.save(buf)
    xlsx_bytes = buf.getvalue()

    d = docx.Document(plantilla)
    body = d.element.body
    pts = v['puntos']
    ext = R['ext']
    st = R['stats']
    est = lambda p, k: None if p['exterior'] else R['est'][p['n']][k]
    roja = lambda s: 'FF0000' if s in ('warn', 'bad') else None
    TB = localizar_tablas(d)  # referencias fijas antes de mover nada
    T0, T4, T5, T6, T20 = TB['edificio'], TB['estudio'], TB['puntos'], TB['equipos'], TB['dictamen_clima']
    T22, T23, T24, T25 = TB['comp1'], TB['comp2'], TB['comp3'], TB['comp4']
    TSTATS = {26: TB['st_thr'], 27: TB['st_co2'], 28: TB['st_pm'], 29: TB['st_part'], 30: TB['st_bh']}
    T31, T32 = TB['semaforo'], TB['dictamen']
    procedencia = v.get('procedencia') or f"{v['centro']}. {v['direccion']}, {v['poblacion']}."
    v.setdefault('empresa_evaluadora', '')
    if not v['empresa_evaluadora']:
        v['empresa_evaluadora'] = 'Formato B' if (v.get('marca') or '').upper() == 'FORMATO B' else (v.get('marca') or '')

    # ===== Portada y pie =====
    P = d.paragraphs
    for p in P[:60]:
        tx = p.text.strip()
        for lab, val in (('CLIENTE:', ' ' + v['cliente']), ('FECHA DE EMISIÓN:', motor.ffecha(v.get('fecha_emision') or motor.date.today().isoformat())),
                         ('FECHA DE TOMA DE LAS MUESTRAS:', motor.ffecha(v['fecha_toma'])), ('FECHA DE RECEPCION DE LAS MUESTRAS:', '  ' + motor.ffecha(v.get('fecha_recepcion'))),
                         ('Inicio:', ' ' + motor.ffecha(v.get('ensayo_inicio'))), ('Finalización:', ' ' + motor.ffecha(v.get('ensayo_fin'))),
                         ('PROCEDENCIA DE LAS MUESTRAS:', ' ' + procedencia), ('INFORME:', v['informe'])):
            if tx.startswith(lab):
                set_after_label(p._p, lab, val)
                break
    for part in d.part.package.parts:
        if str(part.partname).startswith('/word/footer') and hasattr(part, '_element'):
            for p in part._element.iter(qn('w:p')):
                if '(' in par_text(p) and ')' in par_text(p):
                    set_after_label(p, '(', v['informe'] + ')')

    # ===== 1.2 Datos del edificio y 1.4 puntos =====
    datos = {'Centro': [v['centro']], 'Empresa': [v['centro']], 'Edificio': [v['centro']], 'Superficie': [f"{fnum(v['superficie_m2'])} m2" if v.get('superficie_m2') else ''], 'Dirección': [v['direccion']], 'Población': [v['poblacion']], 'Actividad': v['actividad'] or [''],
             'Superficie inspeccionada': [f"{fnum(v['superficie_m2'])} m2" if v.get('superficie_m2') else ''], 'Empresa evaluadora': [v.get('empresa_evaluadora', '')],
             'Fecha de obtención de datos': [motor.ffecha_larga(v['fecha_toma'])], 'Horario toma de datos': [v.get('horario', '')],
             'Técnico que visita las instalaciones': [v.get('tecnico_visita', '')], 'Técnico que realiza el informe': [v.get('tecnico_informe', '')]}
    for tr in rows(T0):
        tcs = cells(tr)
        k = cell_text(tcs[0]).strip()
        if k in datos:
            fill_pars([p for p in tcs[1].findall(qn('w:p')) if par_text(p).strip()] or tcs[1].findall(qn('w:p'))[:1], datos[k])
    n_int = len(R['inter'])
    tipos = {}
    for eq in v['equipos']:
        tipos[eq['tipo']] = tipos.get(eq['tipo'], 0) + 1
    nombres = {'rooftop': ('equipo de aporte de aire primario', 'equipos de aporte de aire primario'), 'split': ('split', 'splits'),
               'casette': ('casette', 'casettes'), 'uta': ('unidad de tratamiento de aire (UTA)', 'unidades de tratamiento de aire (UTAs)'), 'fancoil': ('fancoil', 'fancoils')}
    palabras = ['cero', 'un', 'dos', 'tres', 'cuatro', 'cinco', 'seis', 'siete', 'ocho', 'nueve', 'diez']
    trozos = [f"{palabras[c] if c < len(palabras) else c} {nombres.get(t, (t, t + 's'))[0 if c == 1 else 1]}" for t, c in tipos.items()]
    frase_eq = ('Se han inspeccionado ' + (', '.join(trozos[:-1]) + ' y ' + trozos[-1] if len(trozos) > 1 else trozos[0]) + '.') if trozos else 'No se han inspeccionado equipos de climatización.'
    for tr in (rows(T4) if T4 is not None else []):
        tcs = cells(tr)
        k = cell_text(tcs[0]).strip().upper()
        if k.startswith('EQUIPOS'):
            fill_pars([p for p in tcs[1].findall(qn('w:p')) if par_text(p).strip()], [frase_eq])
        for p in tcs[-1].findall(qn('w:p')):
            if 'Se han tomado muestras' in par_text(p):
                set_par(p, f"Se han tomado muestras en {n_int} puntos interiores más una determinación exterior.")
        if 'PLANTAS' in k and v.get('plantas'):
            fill_pars([p for p in tcs[1].findall(qn('w:p')) if par_text(p).strip()], [v['plantas']])
    # 1.1 Introducción: el sitio de la visita (la plantilla trae el de otro cliente)
    for p in d.paragraphs:
        tx = p.text
        if tx.strip().startswith('El presente documento es el resultado') and 'instalaciones de' in tx and 'en cumplimiento' in tx:
            a, b = tx.index('instalaciones de') + len('instalaciones de'), tx.index('en cumplimiento')
            set_par(p._p, tx[:a] + f" {v['centro']} situado en {v['direccion']}, {v['poblacion']} " + tx[b:])
            break
    # 2.2 Descripción del sistema de climatización (texto de la técnica o propuesta)
    desc = [x.strip() for x in (v.get('descripcion_climatizacion') or '').split('\n') if x.strip()]
    if not desc:
        resumen_eq = frase_eq[len('Se han inspeccionado '):].rstrip('.') if frase_eq.startswith('Se han inspeccionado ') else 'los equipos indicados'
        desc = [f"El sistema de climatización inspeccionado consta de {resumen_eq}. [Describir la distribución del aire: conductos, retorno y zonas a las que da servicio]."]
    P = d.paragraphs
    i_d = next((i + 1 for i, p in enumerate(P) if p.text.strip().startswith('Los aspectos clave de este tipo de equipos')), None)
    if i_d is not None:
        pars, k = [], i_d
        while k < len(P) and not P[k].text.strip().startswith('BLOQUE'):
            if P[k].text.strip():
                pars.append(P[k]._p)
            k += 1
        fill_pars(pars, desc)
    else:
        log.append('No encuentro el párrafo de descripción del sistema de climatización (2.2) en la plantilla')
    # Tabla de criterios de superficies (bloque 2): mismos límites que se evalúan
    for tb_ in d.tables:
        tcs0 = cells(rows(tb_._tbl)[0])
        if len(tcs0) == 2 and 'superficies' in cell_text(tcs0[0]).lower() and 'criterio' in cell_text(tcs0[1]).lower():
            set_cell(tcs0[1], 'Criterio aceptabilidad UNE 171330:2024')
            for tr in rows(tb_._tbl)[1:]:
                tcs = cells(tr)
                k = cell_text(tcs[0]).lower()
                if 'bacterias' in k:
                    set_cell(tcs[1], '< 75 (impulsión) / < 100 (retorno)')
                elif 'mohos' in k or 'hongos' in k:
                    set_cell(tcs[1], '< 100')
                elif 'polvo' in k:
                    set_cell(tcs[1], '< 15 (impulsión) / < 30 (retorno)')
            break
    rebuild_simple(T5, 1, pts, lambda tcs, p: (set_cell(tcs[0], f"Punto {p['n']}"), set_cell(tcs[1], p['localizacion'])))
    rebuild_simple(T6, 1, list(enumerate(v['equipos'], 1)), lambda tcs, it: (set_cell(tcs[0], str(it[0])), set_cell(tcs[1], it[1]['nombre'])))

    # ===== Bloque 5: tablas comparativas =====
    c = R['crit']
    crit_ida = lambda p: motor.limites(p['ida'], ext)

    def fill22(tcs, p, is_ext):
        dd = motor.derivados(p)
        set_cell(tcs[0], f"Punto {p['n']}"), set_cell(tcs[1], p['localizacion'])
        for col, k, dec in ((2, 't', 1), (4, 'hr', 1), (6, 'co2', 0), (8, 'co', 0), (10, 'pm', 0)):
            set_cell(tcs[col], fnum(dd[k], dec), color=roja(est(p, k)))
        if not is_ext:
            for col, txt in ((3, f"{c['t'][0]}-{c['t'][1]}"), (5, f"{c['hr'][0]}-{c['hr'][1]}"), (7, f"Int-Ext. <{crit_ida(p)['co2_dif']} "), (9, '<3'), (11, f"< {crit_ida(p)['pm']}")):
                if vmerge(tcs[col]) == 'restart':
                    set_cell(tcs[col], txt)
    stats_rows(rebuild_points(T22, 1, pts, fill22, {3: 'global', 5: 'global', 7: 'ida', 9: 'global', 11: 'ida'}),
               [(2, 't', 1), (4, 'hr', 1), (6, 'co2', 0), (8, 'co', 0), (10, 'pm', 0)], st)

    def fill23(tcs, p, is_ext):
        dd = motor.derivados(p)
        set_cell(tcs[0], f"Punto {p['n']}"), set_cell(tcs[1], p['localizacion'])
        set_cell(tcs[2], fnum(dd['p05']), color=roja(est(p, 'p05')))
        set_cell(tcs[4], fnum(dd['p5']), color=roja(est(p, 'p5')))
        if not is_ext:
            l = crit_ida(p)
            if vmerge(tcs[3]) == 'restart':
                set_cell(tcs[3], f"Int/Ext. <{fnum(l['p05_ratio'], 1 if l['p05_ratio'] % 1 else 0)}")
            if vmerge(tcs[5]) == 'restart':
                set_cell(tcs[5], f"Int/Ext. <{fnum(l['p5_ratio'], 1)}")
    stats_rows(rebuild_points(T23, 2, pts, fill23, {3: 'ida', 5: 'ida'}), [(2, 'p05', 0), (4, 'p5', 0)], st)

    def fill24(tcs, p, is_ext):
        dd = motor.derivados(p)
        set_cell(tcs[0], f"Punto {p['n']}"), set_cell(tcs[1], p['localizacion'])
        set_cell(tcs[2], fnum(dd['b']), color=roja(est(p, 'b')))
        set_cell(tcs[4], fnum(dd['h']), color=roja(est(p, 'h')))
        if not is_ext:
            l = crit_ida(p)
            if vmerge(tcs[3]) == 'restart':
                set_cell(tcs[3], f"{l['b']} ufc/m³ o ratio int/ext < 1,75")
            if vmerge(tcs[5]) == 'restart':
                set_cell(tcs[5], f"{l['h']} ufc/m³ o ratio int/ext <0,75")
    stats_rows(rebuild_points(T24, 1, pts, fill24, {3: 'ida', 5: 'ida'}), [(2, 'b', 0), (4, 'h', 0)], st)

    def fill25(tcs, p, is_ext):
        dd = motor.derivados(p)
        set_cell(tcs[0], f"Punto {p['n']}"), set_cell(tcs[1], p['localizacion'])
        set_cell(tcs[2], fnum(dd['cov_mg'], 2), color=roja(est(p, 'cov')))
        set_cell(tcs[3], fnum(dd['cov']), color=roja(est(p, 'cov')))
        if not is_ext and vmerge(tcs[4]) == 'restart':
            set_cell(tcs[4], f"< {crit_ida(p)['cov']} µg/m3")
    rebuild_points(T25, 1, pts, fill25, {4: 'ida'})

    for ti, cols in ((26, [('t', 1), ('hr', 1)]), (27, [('co2', 0)]), (28, [('pm', 0)]), (29, [('p05', 0), ('p5', 0)]), (30, [('b', 0), ('h', 0)])):
        if TSTATS[ti] is None:
            continue
        for tr, s in zip(rows(TSTATS[ti])[1:5], ['ext', 'avg', 'max', 'min']):
            for j, (k, dec) in enumerate(cols, 1):
                set_cell(cells(tr)[j], fnum(st(k)[s], dec), color=False)

    # ===== Bloque 6: semáforo y dictamen =====
    orden = columnas_semaforo(T31)

    def fill31(tcs, p):
        set_cell(tcs[0], f"Punto {p['n']}"), set_cell(tcs[1], p['localizacion'])
        for j, k in enumerate(orden):
            if k is None or 2 + j >= len(tcs):
                continue
            s = R['est'][p['n']][k]
            col = COLOR_SEM.get(s, 'A6A6A6')
            for rpr in tcs[2 + j].iter(qn('w:rPr')):
                cc = rpr.find(qn('w:color'))
                if cc is None:
                    cc = OxmlElement('w:color')
                    rpr.append(cc)
                cc.set(qn('w:val'), col)
    rebuild_simple(T31, 2, R['inter'], fill31)
    mapa = [('T ºC', 't'), ('HR', 'hr'), ('CO ppm', 'co'), ('CO2', 'co2'), ('COVs', 'cov'), ('PM 2,5', 'pm'), ('Nº 0.5', 'p05'), ('Nº 5', 'p5'), ('Bacterias', 'b'), ('Hongos', 'h')]
    for tr in rows(T32)[1:]:
        tcs = cells(tr)
        lab = cell_text(tcs[0]).strip()
        key = next((k for pref, k in mapa if lab.startswith(pref)), None)
        if key:
            dd = next(x for x in R['dic'] if x['k'] == key)
            set_cell(tcs[1], str(dd['ok'])), set_cell(tcs[2], str(dd['tot'])), set_cell(tcs[3], str(dd['pct']), color='00B050' if dd['apto'] else 'FF0000')
            set_cell(tcs[4], 'Si' if dd['apto'] else 'No', fill=FILL_OK if dd['apto'] else FILL_MAL, color='00B050' if dd['apto'] else 'FF0000')
        elif 'CONFORME' in cell_text(tr):
            for tc in tcs:
                if 'CONFORME' in cell_text(tc):
                    set_cell(tc, 'CONFORME' if R['conforme'] else 'NO CONFORME', fill=FILL_OK if R['conforme'] else FILL_MAL, color='00B050' if R['conforme'] else 'FF0000')

    # ===== Fichas de placas de aire: una por punto =====
    els = list(body)
    i_ini = buscar(els, lambda e: is_p(e) and ptext(e).startswith('PUNTO 1'))
    i_fin = buscar(els, lambda e: is_p(e) and ptext(e).startswith('EVALUACION DE RESULTADOS DE CADA PARAMETRO'))

    cab_con_loc = bool(re.sub(r'^PUNTO 1\.?', '', ptext(els[i_ini])).strip()) if i_ini is not None else False

    def ficha_aire(k, nuevos):
        p = pts[k]
        lab = p['lab']
        b, h = lab['bacterias_ufc_placa'], lab['hongos_ufc_placa']
        txt_h = 'CULTIVO NEGATIVO.' if h == 0 else ('—' if h is None else f"{h} ufc/placa ({fnum(h * 10)} ufc/m3)")
        ident, _ = motor.texto_identificacion(h, lab.get('identificacion'))
        llenar_ficha(nuevos, f"PUNTO {p['n']}. {p['localizacion']}" if cab_con_loc else f"PUNTO {p['n']}.", lab.get('reg_bacterias') or '—', '—' if b is None else f"{b} ufc/placa ({fnum(b * 10)} ufc/m3)",
                     lab.get('reg_hongos') or '—', txt_h, '' if h == 0 else ident, lab.get('foto_bacterias'), lab.get('foto_hongos'), d)
    rehacer_bloques(els, i_ini, i_fin, lambda e: bool(re.match(r'^PUNTO \d+', ptext(e))), len(pts), ficha_aire)

    # ===== Bloque 3: una sección por equipo =====
    els = list(body)
    TIT = 'EVALUACIÓN HIGIÉNICA DEL SISTEMA DE CLIMATIZACIÓN'
    i_b3 = buscar(els, lambda e: is_p(e) and ptext(e) == 'BLOQUE 3') or 0
    i_fin3 = buscar(els, lambda e: is_p(e) and (ptext(e).startswith('CONCLUSIONES. ACCIONES CORRECTORAS') or ptext(e) == 'BLOQUE 4'), i_b3)
    sig = lambda i: buscar(els, lambda e: is_p(e) and bool(ptext(e)), i + 1)
    heads_full = [i for i in range(i_b3, i_fin3) if is_p(els[i]) and (ptext(els[i]) == TIT or ptext(els[i]).startswith(TIT + '.'))]
    i_sec = buscar(els, lambda e: is_p(e) and ptext(e).startswith('EVALUACIÓN HIGIÉNICA DE LOS SISTEMAS DE CLIMATIZACIÓN SECUNDARIOS'), i_b3)
    if i_sec is not None and i_sec >= i_fin3:
        i_sec = None
    nombre_debajo = bool(heads_full) and ptext(els[heads_full[0]]) == TIT
    vis_heads = []
    for i in range(i_b3, i_fin3):
        if not (is_p(els[i]) and ptext(els[i])) or ptext(els[i]).startswith(('INSPECCIÓN', TIT)) or i == i_sec:
            continue
        j = sig(i)
        prev = max([k for k in range(i_b3, i) if is_p(els[k]) and ptext(els[k])] or [i_b3])
        if j is not None and ptext(els[j]).startswith('INSPECCIÓN VISUAL') and not (nombre_debajo and ptext(els[prev]) == TIT):
            vis_heads.append(i)
    fin_full = lambda k: min([x for x in heads_full if x > heads_full[k]] + [x for x in vis_heads if x > heads_full[k]] + ([i_sec] if i_sec and i_sec > heads_full[k] else []) + [i_fin3])
    tmpl_full = els[heads_full[0]:fin_full(0)]
    tmpl_vis = els[vis_heads[0]:min([x for x in vis_heads[1:]] + [i_fin3])] if vis_heads else None
    # lo que hay al final de la región y no es de ningún equipo (saltos de sección) se conserva
    ini3 = min(heads_full + vis_heads + ([i_sec] if i_sec is not None else []))
    region = els[ini3:i_fin3]
    k_ult = max([k for k, e in enumerate(region) if (is_p(e) and (ptext(e) or has_drawing(e))) or e.tag == qn('w:tbl')] or [0])
    conservar = [e for e in region[k_ult + 1:] if has_sect(e)]
    T_full = clonar(tmpl_full)
    T_vis = clonar([e for e in tmpl_vis if not has_sect(e)]) if tmpl_vis else None
    T_sec = clonar([els[i_sec]]) if i_sec is not None else []
    quitar([e for e in region if e not in conservar])
    anchor = conservar[0] if conservar else els[i_fin3]
    con_m = [eq for eq in v['equipos'] if eq['muestras']]
    sin_m = [eq for eq in v['equipos'] if not eq['muestras']]
    if sin_m and T_vis is None:
        log.append('La plantilla no tiene sección de equipo de solo inspección visual: esos equipos se ponen con la sección completa')
        con_m, sin_m = v['equipos'], []
    for eq in con_m:
        nuevos = clonar(T_full)
        insertar_antes(anchor, nuevos)
        seccion_equipo(d, nuevos, eq, completa=True, nombre_debajo=nombre_debajo)
    if sin_m:
        insertar_antes(anchor, clonar(T_sec))
        for eq in sin_m:
            nuevos = clonar(T_vis)
            insertar_antes(anchor, nuevos)
            seccion_equipo(d, nuevos, eq, completa=False, nombre_debajo=nombre_debajo)

    # ===== Foto de portada (plantillas que la llevan) =====
    portada_foto(d, v.get('foto_portada'))

    # ===== Textos (se buscan después de mover los bloques) =====
    P = d.paragraphs
    for i, p in enumerate(P):
        if p.text.strip().startswith('INSPECCIÓN VISUAL EQUIPOS DE CLIMATIZACIÓN'):
            pars, k = [], i + 1
            while k < len(P) and not P[k].text.strip().startswith('DICTAMEN'):
                if P[k].text.strip():
                    pars.append(P[k]._p)
                k += 1
            fill_pars(pars, T['acciones_clima'])
            break
    for tr in (rows(T20)[1:] if T20 is not None else []):
        tcs = cells(tr)
        nombre = cell_text(tcs[0]).strip().lower()
        clave = next((cc for cc in ('bater', 'impulsi', 'retorno', 'adherencia') if cc in nombre), None)
        dc = next((x for x in R['dic_clima'] if clave and clave in x['nombre'].lower()), None)
        if clave and dc:
            set_cell(tcs[1], str(dc['ok'])), set_cell(tcs[2], str(dc['tot'])), set_cell(tcs[3], str(dc['pct']), color='00B050' if dc['apto'] else 'FF0000')
            set_cell(tcs[4], 'SI' if dc['apto'] else 'NO', fill=FILL_OK if dc['apto'] else FILL_MAL, color='00B050' if dc['apto'] else 'FF0000')
        elif clave:
            tbl = tr.getparent()
            tbl.remove(tr)
        elif 'CONFORME' in cell_text(tr):
            for tc in tcs:
                if 'CONFORME' in cell_text(tc):
                    set_cell(tc, 'CONFORME' if R['clima_conforme'] else 'NO CONFORME', fill=FILL_OK if R['clima_conforme'] else FILL_MAL, color='00B050' if R['clima_conforme'] else 'FF0000')

    P = d.paragraphs
    secciones = [('1.- TEMPERATURA', 'th'), ('2.- VENTILACION', 'co2'), ('3.- NIVELES DE CO', 'co'), ('4.- PARTICULAS', 'pm'),
                 ('5.- RECUENTO', 'part'), ('6.- BACTERIAS', 'bh'), ('7.- COMPUESTOS', 'cov'), ('COMPUESTOS ORGÁNICOS VOLÁTILES TOTALES', 'cov')]
    i0 = next(i for i, p in enumerate(P) if p.text.strip().startswith('EVALUACION DE RESULTADOS DE CADA PARAMETRO'))
    i_b6 = next(i for i, p in enumerate(P) if i > i0 and (p.text.strip() == 'BLOQUE 6' or p.text.strip().startswith('DICTAMEN DE CONFORMIDAD')))
    heads = [(i, key) for i in range(i0, i_b6) for pref, key in secciones if P[i].text.strip().startswith(pref)] + [(i_b6, None)]
    for (i, key), (j, _) in zip(heads, heads[1:]):
        # subtítulos en mayúsculas ("RECUENTO DE BACTERIAS AEROBIAS") no se tocan
        pars = [P[k] for k in range(i + 1, j) if P[k].text.strip() and not P[k].text.strip().isupper()]
        if key == 'bh':
            corte = next((n for n, p in enumerate(pars) if 'fúngic' in p.text or 'hongo' in p.text.lower()), len(pars))
            fill_pars([p._p for p in pars[:corte]], T['b'])
            fill_pars([p._p for p in pars[corte:]], T['h'])
        else:
            fill_pars([p._p for p in pars], T[key])

    P = d.paragraphs
    for i, p in enumerate(P):
        tx = p.text.strip()
        if tx.startswith('Según la norma UNE'):
            set_par(p._p, 'Según la norma UNE 171330:2024 en los parámetros analizados:')
        elif tx.startswith('EVALUACIÓN HIGIÉNICA DE LOS SISTEMAS DE CLIMATIZACIÓN ES'):
            set_par(p._p, f"EVALUACIÓN HIGIÉNICA DE LOS SISTEMAS DE CLIMATIZACIÓN ES {'CONFORME' if R['clima_conforme'] else 'NO CONFORME'}")
            franja(p._p, R['clima_conforme'])
        elif tx.startswith('EN CALIDAD AMBIENTAL INTERIOR EL EDIFICIO ES'):
            set_par(p._p, f"EN CALIDAD AMBIENTAL INTERIOR EL EDIFICIO ES {'CONFORME' if R['conforme'] else 'NO CONFORME'}")
            franja(p._p, R['conforme'])
        elif tx.startswith('En la revisión ambiental realizada'):
            set_par(p._p, T['conclusion_aire'][0])
        elif tx.startswith('Este informe consta de'):
            numpages(p._p)
        elif tx == 'RECOMENDACIONES':
            pars, k = [], i + 1
            while k < len(P) and not P[k].text.strip():
                k += 1
            while k < len(P) and P[k].text.strip() and P[k].text.strip() != 'ANEXO:':
                pars.append(P[k]._p)
                k += 1
            fill_pars(pars, T['recomendaciones'] or ['No se formulan recomendaciones adicionales.'])

    # ===== Gráficas =====
    rels = d.part.rels
    chart_rids = re.findall(r'<c:chart [^>]*r:id="(rId\d+)"', d.element.xml)
    for rid in chart_rids:
        actualizar_grafica(rels[rid].target_part, wb, L, len(pts), xlsx_bytes)

    # ids de dibujos únicos (los clones los repiten)
    for n, dp in enumerate(body.iter(f'{{{WP_NS}}}docPr'), start=1):
        dp.set('id', str(n))
    quitar_imagenes_huerfanas(d)
    d.save(salida)
    return R, log


def localizar_tablas(d):
    """Encuentra cada tabla de la plantilla por lo que contiene, así sirve cualquier plantilla de su formato."""
    def txt(tbl, r, c=None):
        trs = rows(tbl)
        if r >= len(trs):
            return ''
        tcs = cells(trs[r])
        return ' '.join(cell_text(x) for x in tcs) if c is None else (cell_text(tcs[c]) if c < len(tcs) else '')
    found = {}
    reglas = [
        ('edificio', lambda t: txt(t, 0, 0).strip() in ('Centro', 'Empresa', 'Edificio')),
        ('estudio', lambda t: txt(t, 0, 0).strip().upper().startswith('TIPO DE ESTUDIO')),
        ('puntos', lambda t: 'CONDICIONES AMBIENTALES INTERIORES' in txt(t, 0) and txt(t, 1, 0).strip().lower().startswith('punto') and len(cells(rows(t)[1])) == 2),
        ('equipos', lambda t: txt(t, 0).strip().startswith('EVALUACIÓN HIGIÉNICA DEL SISTEMA DE CLIMATIZACIÓN') and txt(t, 1, 0).strip().isdigit()),
        ('dictamen_clima', lambda t: txt(t, 0, 0).strip() == 'PARÁMETROS' and 'Ensayo' in txt(t, 1)),
        ('comp1', lambda t: 'T ºC' in txt(t, 0) and 'PM 2,5' in txt(t, 0) and 'criterio' in txt(t, 0)),
        ('comp2', lambda t: 'Nº part' in txt(t, 0) and 'Criterio' in txt(t, 0)),
        ('comp3', lambda t: 'Bacterias aerobias' in txt(t, 0) and 'Criterio' in txt(t, 0) and 'Mohos' in txt(t, 0)),
        ('comp4', lambda t: 'COVs mg/m3' in txt(t, 0)),
        ('st_thr', lambda t: 'T ºC' in txt(t, 0) and 'HR' in txt(t, 0) and txt(t, 1, 0).strip().lower() == 'exterior'),
        ('st_co2', lambda t: 'CO2' in txt(t, 0) and txt(t, 1, 0).strip().lower() == 'exterior'),
        ('st_pm', lambda t: 'µg/m3' in txt(t, 0) and txt(t, 1, 0).strip().lower() == 'exterior'),
        ('st_part', lambda t: 'Nº part' in txt(t, 0) and txt(t, 1, 0).strip().lower() == 'exterior'),
        ('st_bh', lambda t: 'Bacterias' in txt(t, 0) and 'Hongos' in txt(t, 0) and txt(t, 1, 0).strip().lower() == 'exterior'),
        ('semaforo', lambda t: 'Hong' in txt(t, 0) and 'ufc/m3' in txt(t, 1) and len(cells(rows(t)[0])) >= 12),
        ('dictamen', lambda t: 'Nº Aptos' in txt(t, 0) and txt(t, 1, 0).strip().startswith('T ºC')),
    ]
    for t in d.tables:
        tbl = t._tbl
        for nombre, regla in reglas:
            if nombre not in found:
                try:
                    if regla(tbl):
                        found[nombre] = tbl
                        break
                except IndexError:
                    pass
    opcionales = {'estudio', 'dictamen_clima', 'st_thr', 'st_co2', 'st_pm', 'st_part', 'st_bh'}
    for n in opcionales:
        found.setdefault(n, None)
    faltan = [n for n, _ in reglas if found.get(n) is None and n not in opcionales]
    if faltan:
        raise ValueError('La plantilla no tiene estas tablas de su formato: ' + ', '.join(faltan))
    return found


def columnas_semaforo(tbl):
    """Qué parámetro va en cada columna del semáforo, leyendo su cabecera (cada plantilla las ordena distinto)."""
    r0, r1 = [cell_text(c).strip().lower() for c in cells(rows(tbl)[0])], [cell_text(c).strip().lower() for c in cells(rows(tbl)[1])]
    out = []
    for j in range(2, len(r0)):
        h, u = r0[j], r1[j] if j < len(r1) else ''
        k = None
        if h.startswith('t º') or h == 't ºc':
            k = 't'
        elif h.startswith('hr'):
            k = 'hr'
        elif h.startswith('co2'):
            k = 'co2'
        elif h == 'co':
            k = 'co'
        elif h.startswith('pm'):
            k = 'pm'
        elif h.startswith('cov'):
            k = 'cov'
        elif h.startswith('part'):
            k = 'p5' if u.startswith('5') else 'p05'
        elif h.startswith('bact'):
            k = 'b'
        elif h.startswith('hong'):
            k = 'h'
        out.append(k)
    return out


def _nombres_series(root):
    return [' '.join(x.text or '' for x in s.findall(f"{CN('tx')}//{CN('v')}")).strip() for s in root.iter(CN('ser'))]


def clasificar_grafica(nombres):
    j = ' | '.join(nombres).lower()
    lim = any('mite' in n.lower() for n in nombres)
    if 't ºc' in j and 'pm 2,5' in j:
        return 'conj'
    if 'bacterias' in j and 'mohos' in j:
        return 'bh'
    if 'nº part' in j and not lim:
        return 'part'
    if 't ºc' in j and 'hr' in j:
        return 'thr'
    if 'co2' in j:
        return 'co2'
    if 'pm 2,5' in j:
        return 'pm'
    if 'cov' in j:
        return 'cov'
    if 'nº part' in j and ('0.5' in j or '0,5' in j):
        return 'p05'
    if 'nº part' in j:
        return 'p5'
    if 'bacterias' in j:
        return 'b'
    if 'mohos' in j or 'hongos' in j:
        return 'h'
    return None


def actualizar_grafica(part, wb, L, n, xlsx_bytes):
    """Rellena una gráfica de la plantilla con los datos de la visita, identificándola por los nombres de sus series."""
    root = etree.fromstring(part.blob)
    nombres = _nombres_series(root)
    tipo = clasificar_grafica(nombres)
    if tipo is None:
        log.append(f"Gráfica {part.partname}: no reconozco qué muestra ({', '.join(nombres)}); se queda como en la plantilla")
        return
    conj, prt, thr, byh = 'grafica conjunta t hr', 'Particulas ', 'T, HR, CO, CO2', 'By H'
    base = {'conj': (conj, 'B', 6), 'part': (prt, 'H', 4), 'bh': (byh, 'A', L['byh_bh'] + 1), 'thr': (thr, 'A', L['thr_th'] + 1),
            'co2': (thr, 'A', L['thr_co2'] + 1), 'pm': (thr, 'A', L['thr_pm'] + 1), 'p05': (prt, 'B', L['part_05'] + 2),
            'p5': (prt, 'B', L['part_5'] + 2), 'b': (byh, 'A', L['byh_b'] + 1), 'h': (byh, 'A', L['byh_h'] + 1), 'cov': ('COVs', 'H', 2)}[tipo]
    sheet, cat_col, r1 = base
    ws = wb[sheet]
    def col_para(idx, nombre):
        nl = nombre.lower()
        if tipo == 'conj':
            return 'H' if 'pm' in nl else 'F' if 'x10' in nl else 'G' if '/10' in nl else 'E' if 'co2' in nl else 'C' if 't º' in nl else 'D' if 'hr' in nl else None
        if tipo == 'part':
            return 'I' if idx == 0 else 'J'
        if tipo == 'bh':
            return 'B' if 'bact' in nl else 'C'
        if tipo == 'thr':
            return 'B' if 't º' in nl else 'C'
        if tipo == 'cov':
            return 'J' if 'mite' in nl else 'I' if nl else None
        if tipo in ('p05', 'p5'):
            return 'D' if 'mite' in nl else ('C' if nl else None)
        return 'C' if 'mite' in nl else ('B' if nl else None)
    cats = [ws[f'{cat_col}{r}'].value for r in range(r1, r1 + n)]
    for idx, (ser, nombre) in enumerate(zip(root.iter(CN('ser')), nombres)):
        col = col_para(idx, nombre)
        cat = ser.find(CN('cat'))
        if cat is not None:
            set_cache_str(cat, ref(sheet, cat_col, r1, r1 + n - 1), cats)
        val = ser.find(CN('val'))
        if val is None:
            continue
        vals = [ws[f'{col}{r}'].value for r in range(r1, r1 + n)] if col else [None] * n
        set_cache_num(val, ref(sheet, col or 'Z', r1, r1 + n - 1), vals)
    part._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    for rel in part.rels.values():
        if rel.reltype.endswith('/package'):
            rel.target_part._blob = xlsx_bytes


def portada_foto(d, foto):
    """Si la portada de la plantilla lleva una foto grande (FORMATO B), pone la de la visita o deja el hueco en blanco."""
    body = d.element.body
    for el in body:
        if is_p(el) and ptext(el).startswith('CLIENTE:'):
            break
        for inl in list(el.iter(f'{{{WP_NS}}}anchor')) + list(el.iter(f'{{{WP_NS}}}inline')):
            ext = inl.find(f'{{{WP_NS}}}extent')
            blip = next(inl.iter(f'{{{A_NS}}}blip'), None)
            if ext is None or blip is None or int(ext.get('cx')) < 4000000:
                continue
            data = foto_bytes(foto)
            if not data:
                run = inl
                while run is not None and run.tag != qn('w:r'):
                    run = run.getparent()
                if run is not None and run.getparent() is not None:
                    run.getparent().remove(run)
                return
            rid, _ = d.part.get_or_add_image(io.BytesIO(data))
            blip.set(qn('r:embed'), rid)
            # recorte centrado para que la foto llene la caja sin deformarse
            cx, cy = int(ext.get('cx')), int(ext.get('cy'))
            w, h = img_size(data)
            caja, img = cx / cy, w / h
            src = inl.find(f'.//{{{A_NS}}}srcRect')
            if src is None:
                bf = blip.getparent()
                src = etree.SubElement(bf, f'{{{A_NS}}}srcRect')
                bf.remove(src)
                bf.insert(list(bf).index(blip) + 1, src)
            for k in ('l', 't', 'r', 'b'):
                if k in src.attrib:
                    del src.attrib[k]
            if img > caja:
                rec = int((1 - caja / img) / 2 * 100000)
                src.set('l', str(rec)); src.set('r', str(rec))
            elif img < caja:
                rec = int((1 - img / caja) / 2 * 100000)
                src.set('t', str(rec)); src.set('b', str(rec))
            return


def franja(p, ok):
    """Color de fondo de la franja de conclusión: verde si es conforme, rojo claro si no."""
    for shd in p.iter(qn('w:shd')):
        shd.set(qn('w:fill'), FILL_OK if ok else FILL_MAL)


def quitar_imagenes_huerfanas(d):
    """Las fotos de la plantilla que ya no se usan no deben viajar dentro del informe (son de otro cliente)."""
    xml = d.element.xml
    usados = set(re.findall(r'r:(?:embed|id|link|pict)="(rId\d+)"', xml))
    for rid, rel in list(d.part.rels.items()):
        if rel.reltype.endswith('/image') and rid not in usados:
            d.part.drop_rel(rid)
            if rid in d.part.rels:
                del d.part.rels[rid]


def numpages(p):
    """'Este informe consta de 85 páginas…' -> el número lo pone Word (campo NUMPAGES)."""
    set_par(p, 'Este informe consta de ')
    r0 = p.find(qn('w:r'))
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), ' NUMPAGES ')
    r = deepcopy(r0)
    for t in r.findall(qn('w:t')):
        t.text = '85'
    fld.append(r)
    r0.addnext(fld)
    r2 = deepcopy(r0)
    for t in r2.findall(qn('w:t')):
        t.text = ' páginas numeradas y selladas.'
        _t_preserve(t)
    fld.addnext(r2)


def seccion_equipo(d, els, eq, completa, nombre_debajo=False):
    ps = [e for e in els if is_p(e)]
    tbls = [e for e in els if e.tag == qn('w:tbl')]
    llenos = [e for e in ps if ptext(e)]
    head = llenos[0]
    if completa and nombre_debajo:
        set_par(llenos[1], eq['nombre'].upper())
    else:
        set_par(head, (f"EVALUACIÓN HIGIÉNICA DEL SISTEMA DE CLIMATIZACIÓN. {eq['nombre'].upper()}" if completa else eq['nombre'].upper()))

    def fill_el(tcs, e):
        set_cell(tcs[0], e['elemento'])
        for j, key in enumerate(['estado', 'suciedad', 'agua', 'oxido'], 1):
            malo = (key == 'estado' and e[key] == 'malo') or (key == 'suciedad' and e[key] == 'alto') or (key in ('agua', 'oxido') and e[key] == 'si')
            set_cell(tcs[j], {'si': 'sí'}.get(e[key], e[key]), fill=FILL_MAL if malo else FILL_OK)
        set_cell(tcs[5], e.get('observacion') or '')
    rebuild_simple(tbls[0], 2, eq['elementos'], fill_el)

    # Galería: se sustituye por sus fotos (o recuadros "Foto pendiente")
    i_gal = buscar(els, lambda e: is_p(e) and ptext(e).startswith('GALERIA FOTOGRAFICA'))
    i_end = buscar(els, lambda e: is_p(e) and ptext(e).startswith('ANÁLISIS MICROBIOLOGICO'), i_gal) if completa else \
        (buscar(els, lambda e: is_p(e) and ptext(e) == 'CONCLUSIONES', i_gal) or len(els))
    gal = [e for e in els[i_gal + 1:i_end] if not has_sect(e)]
    quitar(gal)
    fotos = [('Equipo', foto_bytes(f)) for f in (eq.get('fotos') or [])]
    fotos += [(el['elemento'], foto_bytes(f)) for el in eq['elementos'] for f in (el.get('fotos') or [])]
    if not fotos:
        fotos = [(el['elemento'], None) for el in eq['elementos']]
    galeria(d, els[i_gal], fotos)
    if not completa:
        vivos = [e for e in els if e.getparent() is not None]
        i_c = buscar(vivos, lambda e: is_p(e) and ptext(e) == 'CONCLUSIONES')
        if i_c is not None:
            fill_pars([e for e in vivos[i_c + 1:] if is_p(e) and ptext(e)], motor.conclusion_equipo(eq)[0])
        return

    # Fichas de superficie
    i_an = buscar(els, lambda e: is_p(e) and ptext(e).startswith('ANÁLISIS MICROBIOLOGICO'))
    i_res = buscar(els, lambda e: is_p(e) and ptext(e).startswith('RESUMEN DE RESULTADOS'), i_an)
    vivos = [e for e in els if e.getparent() is not None]
    i_an, i_res = vivos.index(els[i_an]), vivos.index(els[i_res])

    def ficha_sup(k, nuevos):
        m = eq['muestras'][k]
        txt, _ = motor.texto_identificacion(m['hongos'], m.get('identificacion'))
        llenar_ficha(nuevos, f"Punto {k + 1}. {m['elemento']}", m.get('reg_bacterias') or '—', '—' if m['bacterias'] is None else f"{m['bacterias']} ufc/25 cm²",
                     m.get('reg_hongos') or '—', 'CULTIVO NEGATIVO.' if m['hongos'] == 0 else ('—' if m['hongos'] is None else f"{m['hongos']} ufc/25 cm²"),
                     '' if m['hongos'] == 0 else txt, m.get('foto_bacterias'), m.get('foto_hongos'), d)
    rehacer_bloques(vivos, i_an + 1, i_res, lambda e: bool(re.match(r'^Punto \d+\.', ptext(e))), len(eq['muestras']), ficha_sup)

    # Tabla resumen: un grupo de filas por muestra
    vivos2 = [e for e in els if e.getparent() is not None]
    i_r = buscar(vivos2, lambda e: is_p(e) and ptext(e).startswith('RESUMEN DE RESULTADOS'))
    tres = next(e for e in vivos2[i_r:] if e.tag == qn('w:tbl'))
    trs = rows(tres)
    starts = [i for i, tr in enumerate(trs) if i > 0 and len(cells(tr)) > 1 and vmerge(cells(tr)[1]) == 'restart']
    if not starts:  # formato FORMATO B: una fila por muestra, con polvo por cinta y por aspiración
        def fila(tcs, m):
            e = motor.eval_muestra(m)
            cn = lambda x: '—' if x is None else ('C.N.' if x == 0 else str(x))
            vals = [m['elemento'], (cn(m['bacterias']), roja_sup(m['bacterias'], e['lim'])), (cn(m['hongos']), roja_sup(m['hongos'], e['lim_h'])),
                    f"< {e['lim']}" if e['lim'] == e['lim_h'] else f"B < {e['lim']} H < {e['lim_h']}", ('-' if e['polvo'] is None else fnum(e['polvo']), None if e['dust'] else 'FF0000'),
                    '-' if e['polvo'] is None else f"<{e['plim']} mg"]
            if len(tcs) >= 9:
                vals += ['-', '-']
            vals += [('SI' if e['ok'] else 'NO', None if e['ok'] else 'FF0000')]
            for tc, val in zip(tcs, vals):
                txt, colr = val if isinstance(val, tuple) else (val, None)
                set_cell(tc, txt, color=colr)
        rebuild_simple(tres, 1, eq['muestras'], fila)
        vivos = [e for e in els if e.getparent() is not None]
        i_c = buscar(vivos, lambda e: is_p(e) and ptext(e) == 'CONCLUSIONES')
        fill_pars([e for e in vivos[i_c + 1:] if is_p(e) and ptext(e)], motor.conclusion_equipo(eq)[0])
        return
    grupos = [trs[a:b] for a, b in zip(starts, starts[1:] + [len(trs)])]
    tmpl = grupos[1] if len(grupos) > 1 else grupos[0]
    tmpl = [deepcopy(tr) for tr in tmpl]
    for tr in trs[1:]:
        tres.remove(tr)
    zonas = {m['zona'] for m in eq['muestras']}
    lim_b = '< 75' if zonas == {'impulsion'} else ('< 100' if zonas == {'retorno'} else '< 75 (impulsión) / < 100 (retorno)')
    lim_txt = f"Bacterias {lim_b} · Hongos < 100 ufc/25 cm²"
    for k, m in enumerate(eq['muestras']):
        e = motor.eval_muestra(m)
        grupo = [deepcopy(tr) for tr in tmpl]
        for tr in grupo:
            tres.append(tr)
        top = cells(grupo[0])
        if len(top) > 3:
            pr = top[3].find(qn('w:tcPr'))
            vm = pr.find(qn('w:vMerge'))
            if vm is None:
                vm = OxmlElement('w:vMerge')
                pr.append(vm)
            if k == 0:
                vm.set(qn('w:val'), 'restart')
                set_cell(top[3], lim_txt)
            elif qn('w:val') in vm.attrib:
                del vm.attrib[qn('w:val')]
        cn = lambda x: '—' if x is None else ('C.N.' if x == 0 else str(x))
        set_cell(top[1], cn(m['bacterias']), color=roja_sup(m['bacterias'], e['lim']))
        set_cell(top[2], cn(m['hongos']), color=roja_sup(m['hongos'], e['lim_h']))
        valores = {4: ('N.A.' if e['polvo'] is None else fnum(e['polvo']), None if e['dust'] else 'FF0000'),
                   5: ('-' if e['polvo'] is None else f"< {e['plim']}", None), 6: ('Si' if e['ok'] else 'NO', None if e['ok'] else 'FF0000')}
        for col, (txt, colr) in valores.items():
            cand = [cells(tr)[col] for tr in grupo if len(cells(tr)) > col]
            tc = next((x for x in cand if vmerge(x) == 'restart'), None)
            if tc is None:
                tc = next((x for x in cand if vmerge(x) is None), None)
            if tc is not None:
                set_cell(tc, txt, color=colr)
        lab = next((cells(tr) for tr in grupo if cell_text(cells(tr)[0]).strip()), cells(grupo[min(1, len(grupo) - 1)]))
        set_cell(lab[0], m['elemento'])

    # Conclusiones del equipo
    vivos = [e for e in els if e.getparent() is not None]
    i_c = buscar(vivos, lambda e: is_p(e) and ptext(e) == 'CONCLUSIONES')
    pars = [e for e in vivos[i_c + 1:] if is_p(e) and ptext(e)]
    fill_pars(pars, motor.conclusion_equipo(eq)[0])


def roja_sup(x, lim):
    return 'FF0000' if x is not None and x >= lim else None


def stats_rows(ext_tr, cols, st):
    tr = ext_tr.getnext()
    for s in ('avg', 'max', 'min'):
        while tr is not None and tr.tag == qn('w:tr') and not cell_text(cells(tr)[1]).strip():
            tr = tr.getnext()
        if tr is None:
            return
        for col, k, dec in cols:
            set_cell(cells(tr)[col], fnum(st(k)[s], dec), color=False)
        tr = tr.getnext()


if __name__ == '__main__':
    v = motor.cargar(sys.argv[1])
    R, log = generar(v, sys.argv[2], sys.argv[3])
    print('Word generado:', sys.argv[3])
    print('Dictamen:', 'CONFORME' if R['conforme'] else 'NO CONFORME', '| Climatización:', 'CONFORME' if R['clima_conforme'] else 'NO CONFORME')
    for a in R['avisos']:
        print('AVISO:', a)
    for l in log:
        print('LIMITACIÓN:', l)
