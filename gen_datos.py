#!/usr/bin/env python3
"""Regenera datos.js desde la pestaña 'Datos_Dashboard' del Excel.
Fuente de verdad = Excel. Uso: python3 gen_datos.py
Requiere: openpyxl  (pip install openpyxl --break-system-packages)"""
import json, sys, os, re, datetime
import openpyxl

# Rutas portables (relativas a la ubicación de este script). Se pueden sobreescribir
# con las variables de entorno LIV_XLSX y LIV_DATOS.
HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.environ.get("LIV_XLSX",
    os.path.join(HERE, "..", "..", "Logística LIV México - campaña 1.xlsx"))
OUT = os.environ.get("LIV_DATOS",
    os.path.join(HERE, "datos.js"))

def yn(v): return 1 if v == 'Sí' else 0
# País: columna 'País' de Datos_Dashboard (México / Colombia). Vacío = México.
def pais(v):
    t = str(v or '').strip().lower()
    return 'CO' if t.startswith('col') or t == 'co' else 'MX'
# Tipo de cambio por país (moneda local por 1 USD). Se pueden pisar con LIV_FX_MX / LIV_FX_CO.
FX = {'MX': {'v': float(os.environ.get('LIV_FX_MX', 17.3213)), 'src': 'FIX Banxico',
             'f': os.environ.get('LIV_FX_MX_F', '28/05/2026'), 'mon': 'MXN', 'nom': 'México'},
      'CO': {'v': float(os.environ.get('LIV_FX_CO', 3309.55)), 'src': 'TRM',
             'f': os.environ.get('LIV_FX_CO_F', '18/11/2026'), 'mon': 'COP', 'nom': 'Colombia'}}
def n(v):  return 0 if v in (None, '') else (int(v) if float(v) == int(v) else float(v))

def main():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["Datos_Dashboard"]
    hdr = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    C, BON = [], {}
    for r in range(2, ws.max_row + 1):
        row = dict(zip(hdr, [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]))
        if row.get('ID') in (None, ''): continue
        cid = int(row['ID'])
        cob = 'Familia' if str(row.get('Cobro') or '').startswith('Famili') else 'Colegio'
        c = {'id': cid, 'n': row['Colegio'], 'es': row['Estado'], 'ci': row['Ciudad'],
             'mu': row.get('Municipio') or '', 'co': row.get('Colonia') or '',
             'pe1': n(row['PE 3']), 'pe2': n(row['PE 4']), 'pe3': n(row['PE 5']),
             'pr1': n(row['PR 1º']), 'pr2': n(row['PR 2º']), 'pr3': n(row['PR 3º']),
             'pr4': n(row['PR 4º']), 'pr5': n(row['PR 5º']), 'pr6': n(row['PR 6º']),
             'pf': n(row['Pre-First']), 'p': n(row['Precio año 1']),
             'bon': row.get('Bonificación (detalle)') or '', 'm': n(row['Facturación vigente']),
             'vig': row.get('Vigencia') or '', 'pago': row.get('Modalidad pago') or '',
             'cob': cob, 'dir': row.get('Dirección') or '',
             'aula': yn(row.get('Aula LIV')), 'f': yn(row.get('Firmado'))}
        # opcionales
        mc = n(row['Facturación contrato'])
        if mc != c['m']: c['mc'] = mc
        ope, opr = row.get('OC alumnos preescolar'), row.get('OC alumnos primaria')
        if ope not in (None, '') or opr not in (None, ''):
            c['occ'] = yn(row.get('OC completa'))
            if ope not in (None, ''): c['ocpe'] = n(ope)
            if opr not in (None, ''): c['ocpr'] = n(opr)
        # red / grupo de planteles (varias filas = una sola institucion); vacio = institucion propia
        red = (row.get('Red') or '').strip()
        if red: c['red'] = red
        c['pais'] = pais(row.get('País'))
        # ordenar claves como el original
        order = ['id','n','es','ci','mu','co','pe1','pe2','pe3','pr1','pr2','pr3','pr4','pr5','pr6',
                 'pf','p','bon','m','mc','vig','pago','cob','dir','occ','ocpe','ocpr','aula','f','red','pais']
        C.append({k: c[k] for k in order if k in c})
        BON[str(cid)] = {'y': n(row['Duración (años)']), 'a1': n(row['Precio año 1']),
                         'a2': row.get('Precio año 2') or '—', 'a3': row.get('Precio año 3') or '—',
                         'a4': row.get('Precio año 4') or '—', 'b': row.get('Bonificación año 1') or '',
                         'c': 'Familias' if cob == 'Familia' else 'Colegio',
                         'p': row.get('Particularidad') or ''}
    # --- barra "Última actualización": fecha automatica + resumen ---
    # La fecha es la de esta corrida (siempre que se regenera, se actualiza sola).
    # El resumen se pasa por la variable de entorno LIV_RESUMEN; si no se pasa,
    # se conserva el que ya tenia el datos.js anterior.
    fecha = datetime.date.today().strftime('%d/%m/%Y')
    resumen = os.environ.get('LIV_RESUMEN', '').strip()
    if not resumen:
        try:
            prev = open(OUT, encoding='utf-8').read()
            m = re.search(r'window\.LIV_UPD=(\{.*?\});', prev, re.S)
            if m: resumen = json.loads(m.group(1)).get('r', '')
        except FileNotFoundError:
            pass
    if not resumen:
        resumen = f'{len(C)} planteles en cartera'
    js = ("/* LIV · Datos del dashboard — generado por gen_datos.py desde la pestaña "
          "'Datos_Dashboard' del Excel. NO editar a mano. */\n"
          "window.LIV_C=" + json.dumps(C, ensure_ascii=False) + ";\n"
          "window.LIV_BON=" + json.dumps(BON, ensure_ascii=False) + ";\n"
          "window.LIV_FX=" + json.dumps(FX, ensure_ascii=False) + ";\n"
          "window.LIV_UPD=" + json.dumps({'f': fecha, 'r': resumen}, ensure_ascii=False) + ";\n")
    open(OUT, 'w', encoding='utf-8').write(js)
    cnt = {k: sum(1 for c in C if c['pais'] == k) for k in FX}
    print(f"OK · {len(C)} colegios {cnt} → {OUT}  ({fecha})")

if __name__ == "__main__":
    main()
