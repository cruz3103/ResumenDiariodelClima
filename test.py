import pandas as pd

# Cargar tu archivo
df = pd.read_excel("datos_meteorologicos.xlsx")

# --- Preprocesamiento básico ---
df['Fecha'] = pd.to_datetime(df['Fecha'])

# Limpiar la temperatura (ajusta si tu columna tiene distinto nombre o unidad)
df['Temperature'] = (
    df['Temperature (°C)']
    .astype(str)
    .str.replace("°C", "", regex=False)
    .str.replace(",", ".")
    .astype(float)
)

# Definir T_base
T_base = 10

# Calcular HDD a nivel de registro 15-min
df['HDD_15min'] = (T_base - df['Temperature']).clip(lower=0) * 0.25  # solo si T < T_base

# Agregar columna de día calendario
df['Dia'] = df['Fecha'].dt.date

# Calcular HDD diario
hdd_diario = df.groupby('Dia')['HDD_15min'].sum().reset_index()

# Calcular acumulado 60 días móviles
hdd_diario['HDD_60d_acumulado'] = hdd_diario['HDD_15min'].rolling(window=60, min_periods=1).sum()

# Mostrar los primeros días con detalle
print("=== HDD por los primeros 10 días ===")
print(hdd_diario.head(10))

# Desglose: el primer día
primer_dia = hdd_diario.iloc[0]['Dia']
print(f"\n=== Desglose del primer día: {primer_dia} ===")
print(df[df['Dia'] == primer_dia][['Fecha', 'Temperature', 'HDD_15min']])
print(f"Total HDD ese día: {hdd_diario.iloc[0]['HDD_15min']}")
print(f"HDD acumulado 60d (primer día): {hdd_diario.iloc[0]['HDD_60d_acumulado']}")
