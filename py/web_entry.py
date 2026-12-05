"""Punto de entrada para la versión web (Pyodide): visita en JSON + plantilla -> Word y Excel en /tmp."""
import json

import generar_excel
import generar_word
import motor


def generar(visita_json, plantilla_path):
    generar_word.log.clear()
    v = json.loads(visita_json)
    cambios = motor.normalizar(v)
    wb, _, _ = generar_excel.build(v)
    wb.save('/tmp/tablas.xlsx')
    R, log = generar_word.generar(v, plantilla_path, '/tmp/informe.docx')
    return json.dumps(dict(conforme=R['conforme'], clima=R['clima_conforme'], cambios=cambios, avisos=R['avisos'], revisar=list(log)), ensure_ascii=False)
