import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from datetime import date

# Lee tu archivo original
hoy = date.today()
INPUT_FILE = "reporteSemanal.xlsx"
OUTPUT_FILE = "ReporteSemanalClasificados"+str(hoy)+".xlsx"

df = pd.read_excel(INPUT_FILE)

# Función clasificación por semillas (columna 'semillas')
def clasificar_semillas(semillas):
    try:
        semillas = float(semillas)
    except:
        return 'Sin clasificación'
    if 0 <= semillas <= 79999:
        return 'Principiante'
    elif 80000 <= semillas <= 499999:
        return 'ascenso'
    elif 500000 <= semillas <= 99999:
        return 'influyentes'
    elif 100000 <= semillas <= 499999:
        return 'pro'
    elif semillas >= 500000:
        return 'elite'
    else:
        return 'Sin clasificación'

df['clasificacion'] = df['semillas'].apply(clasificar_semillas)

# Columna bono/pago
def bono_pago(row):
    try:
        val9 = float(row['valid_hour'])
        val11 = float(row['valid_day'])
    except:
        return ""
    if val9 > 56 and val11 > 28:
        return "pago total"
    elif val9 > 52 and val11 > 26:
        return "bono"
    else:
        return ""

df['bono/pago'] = df.apply(bono_pago, axis=1)

# Ordenar clasificación
orden = ['elite', 'pro', 'influyentes', 'ascenso', 'amateur']
df['orden_tmp'] = df['clasificacion'].apply(lambda x: orden.index(x) if x in orden else len(orden))
df = df.sort_values('orden_tmp').drop('orden_tmp', axis=1)

# Guardar Excel sin formato primero
df.to_excel(OUTPUT_FILE, index=False)

# ASIGNA COLORES FINAL por fila según la clasificación
colores = {
    'elite':       '50C878',  # Verde esmeralda
    'pro':         'FFFF00',  # Amarillo
    'influyentes': '0070C0',  # Azul
    'ascenso':     '7030A0',  # Morado
    'amateur':     'FF0000',  # Rojo
}

wb = load_workbook(OUTPUT_FILE)
ws = wb.active
col_clasif_index = list(df.columns).index('clasificacion') + 1

for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
    valor = row[col_clasif_index - 1].value
    color = colores.get(valor)
    if color:
        fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        for cell in row:
            cell.fill = fill

wb.save(OUTPUT_FILE)

print(f"Archivo procesado y guardado como '{OUTPUT_FILE}'")