import pandas as pd
import numpy as np
from openpyxl import load_workbook, Workbook
import os

# -----------------------
# Cargar archivo original
# -----------------------
df = pd.read_excel('datos_meteorologicos.xlsx')

# -----------------------
# Función de limpieza
# -----------------------
def limpiar_columna(col, unidad):
    return pd.to_numeric(
        df[col].astype(str)
        .str.replace(unidad, '', regex=False)
        .str.replace(',', '.')
        .str.strip(),
        errors='coerce'
    )

# -----------------------
# Procesamiento de fechas
# -----------------------
df['Fecha'] = pd.to_datetime(df['Fecha'])
df['Dia'] = pd.to_datetime(df['Fecha'].dt.date)

# Calcular ciclos
df['Dia del ciclo'] = np.nan
df['Ciclo'] = np.nan

ciclos = []
for year in sorted(df['Fecha'].dt.year.unique()):
    base = pd.to_datetime(f'{year}-07-18')
    if base.weekday() != 0:
        inicio_ciclo = base + pd.DateOffset(days=(7 - base.weekday()))
    else:
        inicio_ciclo = base
    fin_ciclo = inicio_ciclo + pd.DateOffset(weeks=52)
    ciclos.append((inicio_ciclo, fin_ciclo))

for i, (inicio, fin) in enumerate(ciclos):
    mask = (df['Fecha'] >= inicio) & (df['Fecha'] < fin)
    df.loc[mask, 'Dia del ciclo'] = (df.loc[mask, 'Fecha'] - inicio).dt.days + 1
    df.loc[mask, 'Ciclo'] = i + 1

df['Dia del ciclo'] = df['Dia del ciclo'].astype('Int64')
df['Ciclo'] = df['Ciclo'].astype('Int64')

# -----------------------
# Limpieza de variables
# -----------------------
df['Temperature'] = limpiar_columna('Temperature (°C)', '°C')
df['Humidity'] = limpiar_columna('Humidity (%)', '%')
df['Precip'] = limpiar_columna('Precip. Accum. (mm)', 'mm')
df['Solar'] = limpiar_columna('Solar Radiation (W/m²)', 'w/m²')
df['Wind'] = limpiar_columna('Speed (km/h)', 'km/h')
df['Precip_Estimada'] = limpiar_columna('Precip. Rate. (mm/hr)', 'mm') * 0.25
df['Radiacion_Estimada'] = limpiar_columna('Solar Radiation (W/m²)', 'W/m²') * 0.25

# -----------------------
# HDD
# -----------------------

T_base = 10
df['HDD_15min'] = np.where(df['Temperature'] < T_base, (T_base - df['Temperature']) * 0.25,0)

# HDD diario
hdd_diario = df.groupby('Dia')['HDD_15min'].sum().reset_index()
hdd_diario['HDD_60d_acumulado'] = hdd_diario['HDD_15min'].rolling(window=60, min_periods=1).sum()

# Precipitación acumulada 60 días
precip_diaria = df.groupby('Dia')['Precip_Estimada'].sum().reset_index()
precip_diaria['Precip_60d_acumulada'] = precip_diaria['Precip_Estimada'].rolling(window=60, min_periods=1).sum()

# Radiación acumulada 60 días
rad_diaria = df.groupby('Dia')['Radiacion_Estimada'].sum().reset_index()
rad_diaria['Radiacion_60d_acumulada'] = rad_diaria['Radiacion_Estimada'].rolling(window=60, min_periods=1).sum()

# -----------------------
# Días especiales
# -----------------------
dias_con_sol = df.groupby('Dia')['Solar'].max().reset_index()
dias_con_sol['Soleado'] = dias_con_sol['Solar'] > 0

temperaturas_dia = df.groupby('Dia')['Temperature'].min().reset_index()
temperaturas_dia['Dia_frio'] = temperaturas_dia['Temperature'] < 4

# -----------------------
# Resumen diario
# -----------------------
resumen = df.groupby('Dia').agg(
    Ciclo=('Ciclo', 'first'),
    temperatura_media=('Temperature', 'mean'),
    temperatura_min=('Temperature', 'min'),
    temperatura_max=('Temperature', 'max'),
    humedad_media=('Humidity', 'mean'),
    viento_promedio=('Wind', 'mean'),
    precipitacion_total=('Precip', 'max'),
    solar_promedio=('Solar', 'mean'),
    precipitacion_estimada_total=('Precip_Estimada', 'sum'),
    radiacion_estimada_total=('Radiacion_Estimada', 'sum'),
    hdd_total=('HDD_15min', 'sum')
).reset_index()

# Agregar acumulados y conteos
resumen = resumen.merge(hdd_diario[['Dia','HDD_60d_acumulado']], on='Dia', how='left')
resumen = resumen.merge(precip_diaria[['Dia','Precip_60d_acumulada']], on='Dia', how='left')
resumen = resumen.merge(rad_diaria[['Dia','Radiacion_60d_acumulada']], on='Dia', how='left')
resumen = resumen.merge(dias_con_sol[['Dia','Soleado']], on='Dia', how='left')
resumen = resumen.merge(temperaturas_dia[['Dia','Dia_frio']], on='Dia', how='left')

# Renombrar columnas
resumen = resumen.rename(columns={
    'Dia': 'Fecha',
    'temperatura_media': 'Temperatura media (°C)',
    'temperatura_min': 'Temperatura mínima (°C)',
    'temperatura_max': 'Temperatura máxima (°C)',
    'humedad_media': 'Humedad media (%)',
    'viento_promedio': 'Viento promedio (km/h)',
    'precipitacion_total': 'Precipitación máx. diaria (mm)',
    'solar_promedio': 'Radiación solar promedio (W/m²)',
    'precipitacion_estimada_total': 'Precipitación estimada (mm)',
    'radiacion_estimada_total': 'Radiación estimada (Wh/m²)',
    'hdd_total': 'Grados-día calefacción (HDD)',
    'HDD_60d_acumulado': 'HDD acumulado últimos 60 días',
    'Precip_60d_acumulada': 'Precipitación estimada acumulada últimos 60 días (mm)',
    'Radiacion_60d_acumulada': 'Radiación estimada acumulada últimos 60 días (Wh/m²)',
    'Dia_frio': 'Día con helada (< 4 °C)',
    'Soleado': 'Día soleado (Solar > 0 W/m²)'
})

# -----------------------
# Guardar en Excel
# -----------------------
archivo_excel = 'resumen_diario_clima.xlsx'

try:
    if os.path.exists(archivo_excel):
        try:
            wb = load_workbook(archivo_excel)
        except Exception:
            print("⚠ Archivo dañado, se creará uno nuevo.")
            wb = Workbook()
            wb.active.title = "Temporal"
            wb.save(archivo_excel)
            wb = load_workbook(archivo_excel)
    else:
        wb = Workbook()
        wb.active.title = "Temporal"
        wb.save(archivo_excel)
        wb = load_workbook(archivo_excel)

    # Guardar hoja con pandas
    writer = pd.ExcelWriter(
        archivo_excel,
        engine='openpyxl',
        mode='a',
        if_sheet_exists='replace'
    )
    writer._book = wb
    resumen.to_excel(writer, index=False, sheet_name='Resumen diario')
    writer.close()

    # Borrar hoja "Temporal" si quedó
    if "Temporal" in wb.sheetnames and len(wb.sheetnames) > 1:
        std = wb["Temporal"]
        wb.remove(std)
        wb.save(archivo_excel)

    print("✅ Archivo generado correctamente.")

except PermissionError:
    print("❌ No se pudo guardar el archivo. Ciérralo antes de ejecutar el script.")
