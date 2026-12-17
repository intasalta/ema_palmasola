# Estación Meteorológica Automática — Palma Sola (COREBE)

Proyecto independiente listo para publicar en GitHub Pages con sincronización automática desde el portal **Polaris COREBE**.

- **Estación:** Palma Sola (`COREBE Palma Sola`)
- **Ubicación:** Palma Sola, Santa Bárbara, Jujuy (`-23.9736`, `-64.3195`, Altitud `695 msnm`)
- **Station ID (Polaris):** `103`
- **Modelo:** Estación Automática MET-Sat (COREBE)
- **Portal origen:** http://corebe.ddns.net/polaris?guest=JMB

## Variables meteorológicas registradas

- Temperatura del aire (°C) — con cálculo de Punto de Rocío, Wind Chill e Índice de Calor por esta plataforma
- Humedad relativa (%)
- Presión atmosférica (hPa) — con tendencia barométrica a 3 hs
- Velocidad media horaria del viento (km/h y m/s) y dirección (°N y rumbo)
- Radiación solar PIR (W/m²)
- Precipitación horaria (mm)
- **Evapotranspiración de Referencia (ET₀, mm)** — **calculada por esta plataforma** mediante la ecuación horaria **FAO-56 Penman-Monteith** (a partir de temperatura, humedad, presión, viento y radiación solar)

## Archivos generados automáticamente

- `current.json`: Condiciones actuales + extremos diarios, mensuales y anuales + salida/puesta del sol.
- `historico_horario.json` / `.csv` / `.xlsx`: Serie horaria histórica acumulada persistentemente en GitHub.
- `datos_diarios.json` / `.csv` / `.xlsx`: Acumulado diario histórico persistente.
- `downld02.txt` y `downld08.txt`: Ventanas livianas de 48 hs y 8 días (uso interno para gráficos web).
- `NOAAMO.TXT` y `NOAAYR.TXT`: Resúmenes mensuales y anuales en formato NOAA.
- `YYYY_MM.pdf` e `informes.json`: Informes climatológicos mensuales en PDF generados al cierre de cada mes.
- `index.html`, `resumen.html`, `tiempo_hoy.html`: Tablero principal, resumen mensual/anual e interfaz móvil PWA.

## Configuración en GitHub

1. Crear un repositorio en GitHub y subir el contenido completo de esta carpeta.
2. En **Settings → Pages**, habilitar **Deploy from a branch** (`main` / `root`).
3. En **Settings → Actions → General**, habilitar **Read and write permissions** en *Workflow permissions* para que GitHub Actions pueda guardar el historial en el repositorio.
4. El workflow `.github/workflows/actualizar_clima.yml` sincroniza los datos automáticamente cada 30 minutos (`20,50 * * * *`), sin requerir secretos adicionales.

## Ejecución local

```bash
pip install pandas openpyxl reportlab
python actualizar_clima.py --days 3
# Para recuperar años históricos completos desde Polaris (ej. todo 2026 o 2020-2026):
python actualizar_clima.py --backfill-years 2026
```
