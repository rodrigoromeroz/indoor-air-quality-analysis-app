"""Motor de cálculo UNE 171330:2024: criterios, semáforo, dictamen y textos propuestos.

Una sola fuente de verdad para el Excel y el Word. Lee la visita en JSON (lo que
captura la app) y devuelve todo ya calculado.
"""
import json
import math
import re
from datetime import date

# ---------- formato español ----------

def fnum(v, dec=0, miles=True):
    """Formato es-ES: separador de miles solo a partir de 5 cifras (1241, 46.996, 8.688.339)."""
    if v is None:
        return '—'
    miles = miles and abs(v) >= 10000
    s = f"{v:,.{dec}f}" if miles else f"{v:.{dec}f}"
    return s.replace(',', '§').replace('.', ',').replace('§', '.')


def ffecha(iso):
    if not iso:
        return ''
    d = date.fromisoformat(iso)
    return f"{d.day}/{d.month:02d}/{d.year % 100:02d}"


def ffecha_larga(iso):
    if not iso:
        return ''
    meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']
    d = date.fromisoformat(iso)
    return f"{d.day} de {meses[d.month - 1]} de {d.year}"


def lista_puntos(ns):
    ns = list(ns)
    if len(ns) == 1:
        return f"el punto {ns[0]}"
    return "los puntos " + ", ".join(map(str, ns[:-1])) + f" y {ns[-1]}"


# ---------- criterios ----------

def estacion(iso):
    md = iso[5:]
    return 'verano' if '03-21' <= md < '09-23' else 'invierno'


def criterio_th(iso):
    if estacion(iso) == 'verano':
        return dict(t=(22, 27), hr=(40, 70), etiqueta='primavera-verano')
    return dict(t=(19, 25), hr=(30, 60), etiqueta='otoño-invierno')


PARAMS = ['t', 'hr', 'co', 'co2', 'cov', 'pm', 'p05', 'p5', 'b', 'h']
ETIQUETA_DICTAMEN = {'t': 'T ºC', 'hr': 'HR %', 'co': 'CO ppm', 'co2': 'CO2 ppm', 'cov': 'COVs', 'pm': 'PM 2,5 µg/m3',
                     'p05': 'Nº 0.5 µm', 'p5': 'Nº 5 µm', 'b': 'Bacterias ufc/m3', 'h': 'Hongos ufc/m3'}


def derivados(p):
    lab = p['lab']
    return dict(
        t=p['t'], hr=p['hr'], co=p['co'], co2=p['co2'], pm=p['pm25'],
        p05=None if p['part05_cuentas'] is None else p['part05_cuentas'] * 1000 / 2.83,
        p5=None if p['part5_cuentas'] is None else p['part5_cuentas'] * 1000 / 2.83,
        cov=None if p['covs_mg'] is None else p['covs_mg'] * 1000,
        cov_mg=p['covs_mg'],
        b=None if lab['bacterias_ufc_placa'] is None else lab['bacterias_ufc_placa'] * 10,
        h=None if lab['hongos_ufc_placa'] is None else lab['hongos_ufc_placa'] * 10,
    )


def limites(ida, ext):
    """Valor aceptable por IDA y, donde aplica, el valor calculado con el exterior."""
    ida3 = ida == 'IDA 3'
    return dict(
        co2_dif=800 if ida3 else 500,
        pm=30 if ida3 else 15,
        p05_ratio=2 if ida3 else 1.5,
        p5_ratio=1.5 if ida3 else 1.1,
        b=600 if ida3 else 400,
        h=200 if ida3 else 150,
        cov=600 if ida3 else 200,
        co2_lim=None if ext.get('co2') is None else ext['co2'] + (800 if ida3 else 500),
        p05_lim=None if ext.get('p05') is None else ext['p05'] * (2 if ida3 else 1.5),
        p5_lim=None if ext.get('p5') is None else ext['p5'] * (1.5 if ida3 else 1.1),
    )


def evaluar(p, k, ext, iso):
    """'ok' cumple criterio · 'warn' supera criterio pero no límite · 'bad' supera límite · None sin dato."""
    if p['exterior']:
        return None
    v = derivados(p)[k]
    if v is None:
        return None
    L = limites(p['ida'], ext)
    c = criterio_th(iso)
    if k in ('co2', 'p05', 'p5') and not ext.get(k):
        return None
    if k == 't':
        return 'ok' if c['t'][0] <= v <= c['t'][1] else ('warn' if 17 <= v <= 27 else 'bad')
    if k == 'hr':
        return 'ok' if c['hr'][0] <= v <= c['hr'][1] else ('warn' if 30 <= v <= 70 else 'bad')
    if k == 'co2':
        return 'ok' if v - ext['co2'] < L['co2_dif'] else ('warn' if v < 2500 else 'bad')
    if k == 'co':
        return 'ok' if v < 3 else 'bad'
    if k == 'pm':
        return 'ok' if v < L['pm'] else ('warn' if v < 50 else 'bad')
    if k == 'p05':
        return 'ok' if v / ext['p05'] <= L['p05_ratio'] else ('warn' if v < 35.2e6 else 'bad')
    if k == 'p5':
        return 'ok' if v / ext['p5'] < L['p5_ratio'] else ('warn' if v < 293000 else 'bad')
    if k == 'cov':
        return 'ok' if v < L['cov'] else ('warn' if v < 3000 else 'bad')
    if k == 'b':
        return 'ok' if v < L['b'] or (ext.get('b') and v / ext['b'] <= 1.75) else 'warn'
    if k == 'h':
        return 'ok' if v < L['h'] or (ext.get('h') and v / ext['h'] <= 0.75) else 'warn'


# ---------- laboratorio ----------

GENEROS = {'asp': 'Aspergillus', 'peni': 'Penicillium', 'clados': 'Cladosporium', 'clad': 'Cladosporium', 'alter': 'Alternaria',
           'alt': 'Alternaria', 'my': 'Mycelia sterilia', 'muc': 'Mucor', 'mucor': 'Mucor', 'rhizop': 'Rhizopus', 'acremo': 'Acremonium'}


def texto_identificacion(total, ident):
    """La identificación es un comentario libre de la técnica: sale tal cual (con mayúscula y punto final).

    Con 0 colonias la placa es CULTIVO NEGATIVO.
    """
    if total is None:
        return '', ''
    ident = (ident or '').strip()
    if total == 0:
        return 'CULTIVO NEGATIVO.', ''
    if not ident:
        return '', 'Falta la identificación.'
    txt = ident[0].upper() + ident[1:]
    return (txt if txt[-1] in '.!?' else txt + '.'), ''


def normalizar(v):
    """Corrige errores claros de captura y devuelve la lista de correcciones para avisar."""
    cambios = []
    limpiar = lambda s: s.strip() if isinstance(s, str) else s
    for k, val in list(v.items()):
        v[k] = limpiar(val)
    for p in v['puntos']:
        p['localizacion'] = limpiar(p['localizacion'])
        p['lab']['identificacion'] = limpiar(p['lab'].get('identificacion'))
    if not any(p['exterior'] for p in v['puntos']):
        cand = [p for p in v['puntos'] if 'exterior' in (p['localizacion'] or '').lower()]
        if len(cand) == 1:
            cand[0]['exterior'] = True
            cambios.append(f"El punto {cand[0]['n']} ('{cand[0]['localizacion']}') no estaba marcado como exterior. Lo trato como punto exterior.")
    for eq in v['equipos']:
        eq['nombre'] = limpiar(eq['nombre'])
        for e in eq['elementos']:
            e['elemento'] = limpiar(e['elemento'])
        for m in eq['muestras']:
            m['elemento'] = limpiar(m['elemento'])
            m['identificacion'] = limpiar(m.get('identificacion'))
            if 'retorno' in (m['elemento'] or '').lower() and m['zona'] != 'retorno':
                m['zona'] = 'retorno'
                cambios.append(f"Muestra {m['codigo']} ({m['elemento']}): estaba como impulsión. La trato como retorno (límites < 100 ufc y < 30 mg).")
    if isinstance(v.get('plantas'), str) and v['plantas'].isdigit():
        v['plantas'] = f"La superficie del edificio está distribuida en {v['plantas']} plantas."
    return cambios


# ---------- climatización ----------

def eval_muestra(m):
    """Superficies: bacterias < 75 (impulsión) / < 100 (retorno); hongos < 100; polvo < 15 / < 30 mg."""
    lim = 100 if m['zona'] == 'retorno' else 75
    lim_h = 100
    plim = 30 if m['zona'] == 'retorno' else 15
    polvo = None
    ci = m.get('cinta') or {}
    if ci.get('peso_despues_mg') is not None and ci.get('peso_antes_mg') is not None:
        polvo = ci['peso_despues_mg'] - ci['peso_antes_mg']
    if m.get('bacterias') is None or m.get('hongos') is None:
        micro = True  # pendiente: se avisa aparte
    else:
        micro = m['bacterias'] < lim and m['hongos'] < lim_h
    dust = True if polvo is None else polvo < plim
    return dict(lim=lim, lim_h=lim_h, plim=plim, polvo=polvo, micro=micro, dust=dust, ok=micro and dust)


def incidencias(eq):
    return [e for e in eq['elementos'] if e['estado'] == 'malo' or e['suciedad'] == 'alto' or e['agua'] == 'si' or e['oxido'] == 'si']


def unir_y(items):
    items = [i for i in items if i]
    if not items:
        return ''
    items = [items[0]] + [i[0].lower() + i[1:] for i in items[1:]]
    return items[0] if len(items) == 1 else ', '.join(items[:-1]) + ' y ' + items[-1]


def acciones_equipo(eq):
    return [e.get('accion') or '' for e in incidencias(eq) if e.get('accion')]


def conclusion_equipo(eq):
    """Lista de párrafos: estado + microbiología, incidencias y acciones (si hay), dictamen de la sección."""
    ms = [eval_muestra(m) for m in eq['muestras']]
    micro_ok = all(x['ok'] for x in ms)
    inc = incidencias(eq)
    p1 = ('El equipo tiene correcto estado mecánico general, con las incidencias que se indican a continuación.' if inc
          else 'El equipo tiene correcto estado mecánico y buen mantenimiento.')
    if ms:
        p1 += (' Se han obtenido correctos recuentos microbianos en las muestras analizadas, indicando un óptimo estado higiénico.' if micro_ok
               else ' Se han obtenido recuentos microbianos o polvo depositado superiores al valor límite en alguna de las muestras analizadas.')
    paras = [p1]
    if inc:
        vistos = []
        for e in inc:
            el = e['elemento'][0].lower() + e['elemento'][1:]
            if e['estado'] == 'malo':
                vistos.append(f"mal estado en el {el}" + (f" ({e['observacion'][0].lower() + e['observacion'][1:]})" if e['observacion'] else ''))
            if e['suciedad'] == 'alto':
                vistos.append(f"elevada suciedad en el {el}")
            if e['agua'] == 'si':
                vistos.append(f"presencia de agua en el {el}")
            if e['oxido'] == 'si':
                vistos.append(f"presencia de óxido en el {el}")
        frase = 'Se observó ' + unir_y(vistos)
        acts = acciones_equipo(eq)
        paras.append(frase + (', por lo que se indica: ' + unir_y(acts)[0].lower() + unir_y(acts)[1:] if acts else '') + '.')
    paras.append(f"En base a los criterios establecidos en la Norma UNE 171330:2024, se considera {'conforme' if micro_ok else 'no conforme'} esta sección.")
    return paras, micro_ok


# ---------- informe completo ----------

def calcular(v):
    pts = v['puntos']
    if not [p for p in pts if not p['exterior']]:
        raise ValueError('No hay puntos interiores. Añade los puntos de medición en la pestaña Campo.')
    ext_p = next((p for p in pts if p['exterior']), None)
    if ext_p is None:
        raise ValueError('Falta la toma exterior. En la pestaña Campo, abre el punto exterior y marca "Toma exterior (referencia)", o añádelo con "+ Exterior".')
    ext = derivados(ext_p)
    inter = [p for p in pts if not p['exterior']]
    iso = v['fecha_toma']
    est = {p['n']: {k: evaluar(p, k, ext, iso) for k in PARAMS} for p in inter}

    dic = []
    for k in PARAMS:
        sts = [est[p['n']][k] for p in inter if est[p['n']][k]]
        ok = sum(1 for s in sts if s == 'ok')
        tot = len(sts)
        pct = round(ok / tot * 100) if tot else 0
        dic.append(dict(k=k, etiqueta=ETIQUETA_DICTAMEN[k], ok=ok, tot=tot, pct=pct, apto=tot > 0 and pct > 75))

    def stats(k):
        vals = [derivados(p)[k] for p in inter if derivados(p)[k] is not None]
        if not vals:
            return dict(ext=ext[k], avg=None, max=None, min=None)
        return dict(ext=ext[k], avg=sum(vals) / len(vals), max=max(vals), min=min(vals))

    fallan = lambda k, cuales=('warn', 'bad'): [p['n'] for p in inter if est[p['n']][k] in cuales]

    # Muestras de superficie agrupadas como en el dictamen de climatización
    todas = [m for eq in v['equipos'] for m in eq['muestras']]
    grupos = [('Ensayo microbiológico superficie baterías', [m for m in todas if 'bater' in m['elemento'].lower()], 'micro'),
              ('Ensayo microbiológico superficie conducto impulsión', [m for m in todas if 'impulsi' in m['elemento'].lower()], 'micro'),
              ('Ensayo microbiológico superficie conducto retorno', [m for m in todas if 'retorno' in m['elemento'].lower()], 'micro'),
              ('Ensayo de adherencia', [m for m in todas if m.get('cinta')], 'dust')]
    dic_clima = []
    for nombre, ms, campo in grupos:
        if not ms:
            continue
        ok = sum(1 for m in ms if eval_muestra(m)[campo])
        dic_clima.append(dict(nombre=nombre, ok=ok, tot=len(ms), pct=round(ok / len(ms) * 100), apto=ok / len(ms) > 0.75))

    avisos = []
    for p in pts:
        _, a = texto_identificacion(p['lab']['hongos_ufc_placa'], p['lab']['identificacion'])
        if a:
            avisos.append(f"Placa de hongos del punto {p['n']}: {a}")
    for eq in v['equipos']:
        for m in eq['muestras']:
            _, a = texto_identificacion(m['hongos'], m.get('identificacion'))
            if a:
                avisos.append(f"Superficie {m['codigo']} ({eq['nombre']}): {a}")
    for p in inter:
        falta = [k for k in ('t', 'hr', 'co2', 'pm', 'p05', 'p5', 'cov', 'b', 'h') if derivados(p)[k] is None]
        if falta:
            avisos.append(f"Punto {p['n']}: faltan datos ({', '.join(falta)}).")
    for eq in v['equipos']:
        for m in eq['muestras']:
            if m.get('bacterias') is None or m.get('hongos') is None:
                avisos.append(f"Superficie {m['codigo']}: faltan recuentos.")
    minimo = math.ceil(0.15 * math.sqrt(v['superficie_m2'] or 0) - 1e-9)
    if len(inter) < minimo:
        avisos.append(f"Hay {len(inter)} puntos interiores y la superficie pide al menos {minimo}.")

    return dict(ext_p=ext_p, ext=ext, inter=inter, est=est, dic=dic, conforme=all(d['apto'] for d in dic),
                dic_clima=dic_clima, clima_conforme=all(d['apto'] for d in dic_clima),
                stats=stats, fallan=fallan, crit=criterio_th(iso), avisos=avisos, minimo=minimo)


def textos(v, R):
    """Párrafos propuestos por parámetro. La técnica puede añadir su causa/recomendación."""
    tt = v.get('textos_tecnica', {})
    f = R['fallan']
    out = {}
    th = sorted(set(f('t') + f('hr')))
    out['th'] = [f"Los valores de temperatura y humedad relativa obtenidos en {lista_puntos(th)} se encuentran fuera del rango de confort según la Norma UNE 171330."
                 if th else 'Los valores de temperatura y humedad relativa obtenidos en todos los puntos medidos se encuentran dentro del rango de confort según la Norma UNE 171330.']
    c = f('co2')
    tail = ('El hecho de que los niveles de CO2 en el interior sean superiores al valor obtenido en la toma de aire exterior está directamente '
            'relacionado con la presencia de personas en el interior del edificio, puesto que es un gas que exhalamos al respirar.')
    if c:
        p = [f"En {lista_puntos(c)} se han obtenido niveles de CO2 superiores al valor de criterio confort." + ('' if f('co2', ('bad',)) else ' En ningún caso se ha obtenido el valor límite máximo.')]
        if tt.get('co2_causa'):
            p.append(tt['co2_causa'])
        p += ['Los demás puntos estudiados se encuentran por debajo del valor límite de criterio confort indicando una óptima renovación de aire.', tail]
    else:
        p = ['Todos los puntos estudiados se encuentran por debajo del valor límite de criterio confort indicando una óptima renovación de aire.', tail]
    out['co2'] = p
    out['co'] = [f"Se ha detectado presencia de monóxido de carbono en {lista_puntos(f('co'))}." if f('co') else 'Se ha obtenido ausencia de monóxido de carbono en todos los puntos analizados.']
    filt = 'Los sistemas de filtración adecuados y bien mantenidos son un factor de mejora de los niveles de partículas en el interior respecto a los niveles del exterior.'
    out['pm'] = [(f"En {lista_puntos(f('pm'))} se han obtenido valores de PM 2,5 superiores al valor de criterio confort. " if f('pm')
                  else 'Todos los puntos estudiados presentan valores correctos siendo inferiores al valor límite de criterio confort. ') + filt]
    pp = sorted(set(f('p05') + f('p5')))
    out['part'] = [f"El contaje de partículas de diámetro 0,5 y 5 µm en {lista_puntos(pp)} es superior al valor de criterio de aceptabilidad. Se recomienda mantener limpias las superficies para evitar que aumente el número de partículas en suspensión."
                   if pp else 'El contaje de partículas de diámetro 0,5 y 5 µm es correcto en todos los puntos analizados.']
    inc = 'Se considera correcto un ligero incremento de su concentración en los ambientes interiores debido a la aportación de las mismas realizada por las personas que ocupan los espacios.'
    if f('b'):
        out['b'] = [f"Los recuentos bacterianos obtenidos en {lista_puntos(f('b'))} superan el valor de criterio confort." + (' ' + tt['bacterias_causa'] if tt.get('bacterias_causa') else ''),
                    'Los demás puntos analizados son correctos. ' + inc]
    else:
        out['b'] = ['Los recuentos bacterianos obtenidos son correctos en todos los puntos analizados. ' + inc]
    out['h'] = [f"Únicamente en {lista_puntos(f('h'))} se han obtenido recuentos fúngicos ligeramente elevados. Se recomienda limpiar los difusores de impulsión."
                if f('h') else 'Se han obtenido bajos recuentos fúngicos en todas las muestras analizadas indicando un óptimo estado higiénico del sistema de climatización.']
    out['cov'] = [f"En {lista_puntos(f('cov'))} se han obtenido niveles de compuestos orgánicos volátiles superiores al valor de aceptabilidad. Se recomienda aumentar la ventilación para disminuir su concentración en el ambiente."
                  if f('cov') else 'Los valores de compuestos orgánicos volátiles obtenidos en todos los puntos analizados son correctos, encontrándose dentro del rango de criterio confort establecido en la Norma UNE 171330:2024.']
    acciones = []
    for eq in v['equipos']:
        acts = acciones_equipo(eq)
        sin_accion = [e for e in incidencias(eq) if not e.get('accion')]
        if acts:
            acciones.append(f"{eq['nombre']}: {unir_y(acts)}")
        if sin_accion:
            vistas = []
            for e in sin_accion:
                el = e['elemento'][0].lower() + e['elemento'][1:]
                if e['estado'] == 'malo':
                    vistas.append(f"mal estado en el {el}")
                if e['suciedad'] == 'alto':
                    vistas.append(f"elevada suciedad en el {el}")
                if e['agua'] == 'si':
                    vistas.append(f"presencia de agua en el {el}")
                if e['oxido'] == 'si':
                    vistas.append(f"presencia de óxido en el {el}")
            acciones.append(f"{eq['nombre']}: {unir_y(vistas)[0].upper() + unir_y(vistas)[1:]}. [Indicar acción correctora].")
    out['acciones_clima'] = acciones or ['No se han detectado incidencias en los equipos de climatización.']
    out['conclusion_aire'] = (['En la revisión ambiental realizada no se han detectado no conformidades que afecten a la calidad ambiental de interiores por lo que no se han generado acciones correctoras.']
                              if R['conforme'] else ['En la revisión ambiental realizada se han detectado no conformidades que afectan a la calidad ambiental de interiores. [Indicar acciones correctoras].'])
    out['recomendaciones'] = [tt['recomendaciones']] if tt.get('recomendaciones') else []
    return out


def cargar(ruta):
    with open(ruta, encoding='utf-8') as fh:
        return json.load(fh)
