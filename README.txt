# 📊 Resumen diario de datos meteorológicos

Este proyecto procesa registros meteorológicos cada 15 minutos y genera un **resumen diario** en Excel con estadísticas climáticas y acumulados de los últimos 60 días.

## ✨ Funcionalidades
- Promedios, mínimos y máximos de temperatura, humedad, viento y radiación solar.
- Cálculo de **Grados-día de calefacción (HDD)**.
- Precipitación y radiación acumuladas en los últimos 60 días.
- Conteo de días con heladas y días soleados.
- Exportación automática a un archivo Excel con dos hojas:
  - `Resumen diario`: métricas calculadas.
  - `Descripción`: detalle de cada columna.

## 📦 Instalación

1. Clonar el repositorio o copiar los scripts.
2. Tener el documento datos_meteorologicos.xlsx en la raiz del proyecto

## ⚙️ Instrucciones

### 1. Crear entorno virtual

en la terminar ```bash

"python -m venv clima-env"

## 2. Activar el entorno virtual

clima-env\Scripts\activate

## 3. instalar dependencias

pip install -r requirements.txt

## 4. ejecutar el analisis

python analizar_diario.py
