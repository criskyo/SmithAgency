import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from datetime import date
import re


# Lee tu archivo original
hoy = date.today()
INPUT_FILE = "reporteSemanal.xlsx"
INPUT_FILE_BASE_CREADORES = "Base creadores.xlsx"
OUTPUT_FILE = "ReporteSemanalClasificados"+str(hoy)+".xlsx"

# Tu jerarquía, el más importante va primero
jerarquia = ['Elite', 'Experto', 'Ascenso', 'Principiante']
ranking = {nivel: i for i, nivel in enumerate(jerarquia)}


# Función clasificación por semillas (columna 'semillas')
def clasificar_semillas(semillas):
    try:
        semillas = float(semillas)
    except:
        return 'Sin clasificación'
    if 0 <= semillas <= 79999:
        return 'Principiante'
    elif 80000 <= semillas <= 499999:
        return 'Ascenso'
    elif 500000 <= semillas <= 1599999:
        return 'Experto'
    elif semillas >= 1600000:
        return 'Elite'
    else:
        return 'Sin clasificación'


df1 = pd.read_excel(INPUT_FILE)
df2 = pd.read_excel(INPUT_FILE_BASE_CREADORES)

print(df1.columns)
print(df2.columns)

cols_df1 = ['Creator\'s username', 'Diamonds', 'LIVE duration', 'Valid go LIVE days']

df1_reducido = df1[cols_df1]


df_merged = pd.merge(df2 ,df1_reducido, left_on='Usuario', right_on='Creator\'s username', how='inner')

df_merged = df_merged.drop(columns=['Creator\'s username'])

df_merged = df_merged.sort_values('Diamonds', ascending=False)


df_merged['Niveles Calculado'] = df_merged['Diamonds'].apply(clasificar_semillas)


# Función para comparar dos niveles en una fila
def nivel_mayor(row):
    n1 = row['Niveles ']
    n2 = row['Niveles Calculado']
    # Si alguno no está en la jerarquía, puede devolver el que sí esté o ""
    if n1 not in ranking and n2 not in ranking:
        return ""
    if n1 not in ranking:
        return n2
    if n2 not in ranking:
        return n1
    # Compara los rankings
    return n1 if ranking[n1] < ranking[n2] else n2

# Supón que ya tienes tu DataFrame, por ejemplo:
# df = pd.read_excel('archivo.xlsx')

# Aplica la función para crear la nueva columna
df_merged['Nivel Final'] = df_merged.apply(nivel_mayor, axis=1)


col_tiempo = 'LIVE duration'

def tiempo_a_segundos(texto):
    # Busca el patrón de h, m y s (puede faltar alguno)
    h = m = s = 0
    if pd.isnull(texto): return 0
    match_h = re.search(r'(\d+)\s*h', str(texto))
    match_m = re.search(r'(\d+)\s*m', str(texto))
    match_s = re.search(r'(\d+)\s*s', str(texto))
    if match_h: h = int(match_h.group(1))
    if match_m: m = int(match_m.group(1))
    if match_s: s = int(match_s.group(1))
    return h*3600 + m*60 + s

# Convierte todos los tiempos a segundos y suma
total_segundos = df_merged[col_tiempo].dropna().apply(tiempo_a_segundos).sum()

# Normaliza a horas, minutos y segundos
horas = total_segundos // 3600
minutos = (total_segundos % 3600) // 60
segundos = total_segundos % 60

print(f"Total: {horas}h {minutos}m {segundos}s")


df_merged.to_excel(OUTPUT_FILE, index=False)
