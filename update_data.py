import os
import re
import json
from collections import Counter
from datetime import datetime, timezone, timedelta

import requests

FILE_ID = '1DpKK-YplfAcW9dWkeElaJQY_xWasnCfq'
DOWNLOAD_URL = 'https://drive.usercontent.google.com/download?id=' + FILE_ID + '&export=download&confirm=t'

# Para pruebas locales: LOCAL_XLSX=ruta/al/archivo.xlsx python update_data.py
local_file = os.environ.get('LOCAL_XLSX')
if local_file:
    print(f'Usando archivo local {local_file}')
    with open(local_file, 'rb') as f:
        content = f.read()
else:
    print('Downloading Excel...')
    r = requests.get(DOWNLOAD_URL, allow_redirects=True)
    r.raise_for_status()
    content = r.content
print(f'Downloaded {len(content)} bytes')


def parse_spreadsheetml(data: bytes):
    """Excel 2003 XML (SpreadsheetML)"""
    from lxml import etree
    ns = 'urn:schemas-microsoft-com:office:spreadsheet'
    parser = etree.XMLParser(recover=True)
    root = etree.fromstring(data, parser)
    if root is None:
        raise ValueError('XML no parseable')
    sheets = root.findall(f'.//{{{ns}}}Worksheet')
    if not sheets:
        raise ValueError('No se encontró Worksheet en el XML')
    out = []
    for row in sheets[0].findall(f'.//{{{ns}}}Row'):
        vals = []
        for c in row.findall(f'{{{ns}}}Cell'):
            d = c.find(f'{{{ns}}}Data')
            vals.append(d.text if d is not None and d.text else '')
        out.append(vals)
    return out


def parse_xlsx(path: str):
    """Excel moderno (.xlsx, ZIP)"""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    out = [['' if v is None else str(v) for v in row] for row in ws.iter_rows(values_only=True)]
    wb.close()
    return out


def parse_xls_binary(path: str):
    """Excel binario legacy (.xls, OLE)"""
    import xlrd
    wb = xlrd.open_workbook(path)
    ws = wb.sheet_by_index(0)
    out = []
    for i in range(ws.nrows):
        vals = []
        for c in ws.row(i):
            if c.ctype == xlrd.XL_CELL_NUMBER and c.value == int(c.value):
                vals.append(str(int(c.value)))
            elif c.value is None:
                vals.append('')
            else:
                vals.append(str(c.value))
        out.append(vals)
    return out


# --- Detección de formato por magic bytes ---
head = content[:8]
if head.startswith(b'PK'):
    print('Formato detectado: XLSX (ZIP)')
    with open('pasantias.xlsx', 'wb') as f:
        f.write(content)
    all_rows = parse_xlsx('pasantias.xlsx')
elif head.startswith(b'\xd0\xcf\x11\xe0'):
    print('Formato detectado: XLS binario (OLE)')
    with open('pasantias.xls', 'wb') as f:
        f.write(content)
    all_rows = parse_xls_binary('pasantias.xls')
elif content.lstrip()[:1] == b'<' and b'<html' not in content[:500].lower():
    print('Formato detectado: SpreadsheetML (XML)')
    all_rows = parse_spreadsheetml(content)
else:
    print('ERROR: formato no reconocido. Primeros 500 bytes:')
    print(content[:500])
    raise SystemExit('La descarga no es un Excel valido (permisos del archivo o pagina de confirmacion de Drive).')

if not all_rows:
    raise SystemExit('El archivo no contiene filas.')

header = [h.strip() for h in all_rows[0]]
records = [dict(zip(header, vals)) for vals in all_rows[1:]]
print(f'Parsed {len(records)} records')


def to_num(v):
    try:
        return float(str(v).replace(',', '.')) if str(v).strip() else 0.0
    except Exception:
        return 0.0


# --- Registros compactos para que el dashboard filtre en el navegador ---
# Cada fila: [anio, indice_empresa, estado, duracion_meses, monto]
#   estado: 1 = activa, 2 = finalizada, 0 = otro
rows = []
skipped = 0
for rec in records:
    f = str(rec.get('Fecha de inicio', '')).strip()
    anio = f[:4]
    if not (len(anio) == 4 and anio.isdigit()) or int(anio) < 2000:
        skipped += 1  # fecha vacía o inválida (p. ej. "0000")
        continue
    emp = str(rec.get('Razon social', '')).strip()
    estado = str(rec.get('estado', '')).strip().lower()
    est = 1 if estado == 'activa' else 2 if estado == 'finalizada' else 0
    dur = int(to_num(rec.get('Duracion en meses', 0)))
    monto = int(round(to_num(rec.get('Monto estimulo', 0))))
    rows.append((int(anio), emp, est, dur, max(monto, 0)))

print(f'Registros con año válido: {len(rows)} (descartados por fecha inválida: {skipped})')
if not rows:
    raise SystemExit('Ningún registro tiene una "Fecha de inicio" válida; revisar nombres de columnas.')

# Empresas ordenadas por cantidad total (las más frecuentes, índice más bajo)
counts = Counter(e for _, e, _, _, _ in rows if e)
EMP = [name for name, _ in counts.most_common()]
idx = {name: i for i, name in enumerate(EMP)}
R = [[a, idx.get(e, -1), est, dur, monto] for a, e, est, dur, monto in rows]

now_ar = datetime.now(timezone(timedelta(hours=-3)))
data_block = (
    '/*DATA_START*/\n'
    f'const EMP={json.dumps(EMP, ensure_ascii=False, separators=(",", ":"))};\n'
    f'const R={json.dumps(R, separators=(",", ":"))};\n'
    f'const UPDATED={json.dumps(now_ar.strftime("%d/%m/%Y"))};\n'
    '/*DATA_END*/'
)

with open('index.html', 'r', encoding='utf-8') as f:
    html = f.read()
html, n_subs = re.subn(r'/\*DATA_START\*/[\s\S]*?/\*DATA_END\*/', lambda m: data_block, html)
if n_subs == 0:
    raise SystemExit('No se encontraron las marcas /*DATA_START*/ ... /*DATA_END*/ en index.html — no se modifico nada.')
with open('index.html', 'w', encoding='utf-8') as f:
    f.write(html)
print(f'index.html updated successfully! ({len(R)} registros, {len(EMP)} empresas)')
