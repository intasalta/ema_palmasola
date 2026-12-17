#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_clima.py
Sincroniza datos horarios desde el portal Polaris de COREBE (http://corebe.ddns.net/polaris?guest=JMB)
para la estación configurada en station_config.json y genera:
  - historico_horario.json / .csv / .xlsx (serie horaria acumulada persistente en GitHub)
  - datos_diarios.json / .csv / .xlsx (acumulado diario histórico persistente)
  - downld02.txt (últimas 48 horas, uso interno para gráficos web)
  - downld08.txt (últimos 8 días, uso interno para gráficos web)
  - NOAAMO.TXT (resumen diario del mes en curso)
  - NOAAYR.TXT (resumen mensual del año en curso)
  - YYYY_MM.pdf e informes.json (informes PDF mensuales cerrados)
  - current.json (condiciones actuales + extremos diarios/mensuales/anuales + sol)

Variables derivadas calculadas por esta plataforma:
  - Punto de Rocío (Magnus-Tetens), Wind Chill e Índice de Calor
  - Evapotranspiración de Referencia horaria y diaria (ET0 FAO-56 Penman-Monteith)
"""

import os
import re
import csv
import json
import math
import time
import argparse
import urllib.request
import urllib.parse
import urllib.error
import http.cookiejar
from pathlib import Path
from datetime import datetime, timedelta, timezone

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from generar_pdf_noaa import (
    parse_noaa_txt, generar_pdf, actualizar_historial_json
)

BASE_DIR = Path(__file__).resolve().parent
TZ_LOCAL = timezone(timedelta(hours=-3))

COMPASS_16 = [
    "N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE",
    "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"
]

MONTH_ABBR_EN = [
    "", "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"
]

METEO_COLS = [
    "Fecha", "Hora", "Temp Aire (°C)", "Humedad (%)", "Punto Rocío (°C)",
    "Sens. Térmica (°C)", "Índice Calor (°C)", "Presión (hPa)",
    "Viento (km/h)", "Viento (m/s)", "Dir (°N)", "Rumbo",
    "Rad Solar (W/m²)", "Lluvia (mm)", "ET0 Calc. FAO-56 (mm)"
]


def load_config():
    cfg_path = BASE_DIR / "station_config.json"
    with open(cfg_path, "r", encoding="utf-8") as f:
        return json.load(f)


def safe_float(val):
    if val is None:
        return None
    s = str(val).strip().replace(",", ".")
    if s in ("", "---", "-", "null", "None", "nan", "NaN"):
        return None
    try:
        v = float(s)
        return None if math.isnan(v) or math.isinf(v) else v
    except ValueError:
        return None


def deg_to_compass(deg):
    if deg is None:
        return "---"
    try:
        d = float(deg) % 360.0
        idx = int((d + 11.25) // 22.5) % 16
        return COMPASS_16[idx]
    except (TypeError, ValueError):
        return "---"


def dominant_direction(dirs_deg_and_speed):
    """Calcula la dirección dominante ponderada por velocidad."""
    valid = [(d, s) for d, s in dirs_deg_and_speed if d is not None]
    if not valid:
        return "---"
    sx = 0.0
    sy = 0.0
    for deg, spd in valid:
        w = max(float(spd or 1.0), 0.5)
        rad = math.radians(float(deg))
        sx += w * math.sin(rad)
        sy += w * math.cos(rad)
    if abs(sx) < 1e-9 and abs(sy) < 1e-9:
        return deg_to_compass(valid[0][0])
    ang = math.degrees(math.atan2(sx, sy)) % 360.0
    return deg_to_compass(ang)


def calc_dew_point(temp_c, hum_pct):
    if temp_c is None or hum_pct is None or hum_pct <= 0:
        return None
    a, b = 17.625, 243.04
    rh = max(min(float(hum_pct), 100.0), 1.0)
    gamma = math.log(rh / 100.0) + (a * float(temp_c)) / (b + float(temp_c))
    return round((b * gamma) / (a - gamma), 1)


def calc_wind_chill(temp_c, wind_kmh):
    if temp_c is None:
        return None
    t = float(temp_c)
    if t <= 10.0 and wind_kmh is not None and float(wind_kmh) > 4.8:
        v = float(wind_kmh)
        wc = 13.12 + 0.6215 * t - 11.37 * (v ** 0.16) + 0.3965 * t * (v ** 0.16)
        return round(wc, 1)
    return round(t, 1)


def calc_heat_index(temp_c, hum_pct):
    if temp_c is None:
        return None
    t = float(temp_c)
    if hum_pct is None or t < 20.0:
        return round(t, 1)
    rh = float(hum_pct)
    tf = t * 9.0 / 5.0 + 32.0
    hi = 0.5 * (tf + 61.0 + ((tf - 68.0) * 1.2) + (rh * 0.094))
    if (hi + tf) / 2.0 >= 80.0:
        hi = (
            -42.379
            + 2.04901523 * tf
            + 10.14333127 * rh
            - 0.22475541 * tf * rh
            - 0.00683783 * tf * tf
            - 0.05481717 * rh * rh
            + 0.00122874 * tf * tf * rh
            + 0.00085282 * tf * rh * rh
            - 0.00000199 * tf * tf * rh * rh
        )
        if rh < 13.0 and 80.0 <= tf <= 112.0:
            hi -= ((13.0 - rh) / 4.0) * math.sqrt((17.0 - abs(tf - 95.0)) / 17.0)
        elif rh > 85.0 and 80.0 <= tf <= 87.0:
            hi += ((rh - 85.0) / 10.0) * ((87.0 - tf) / 5.0)
    hi_c = (hi - 32.0) * 5.0 / 9.0
    return round(max(hi_c, t) if t >= 26.7 else t, 1)


def calc_hourly_et0_fao56(dt_obj, temp_c, hum_pct, bar_hpa, wind_ms, solar_wm2, lat_deg, lon_deg, elev_m):
    """
    Calcula Evapotranspiración de Referencia horaria (ET0 en mm/h)
    mediante FAO-56 Penman-Monteith (Allen et al., 1998, Ec. 53).
    """
    if temp_c is None or hum_pct is None or wind_ms is None or solar_wm2 is None:
        return None
    try:
        t = float(temp_c)
        rh = max(min(float(hum_pct), 100.0), 1.0)
        # Ajuste de viento a 2 m suponiendo mástil meteorológico estándar a 10 m
        u2 = max(float(wind_ms) * 0.748, 0.1)
        rs_mj = max(float(solar_wm2), 0.0) * 0.0036  # W/m2 -> MJ m-2 h-1

        if bar_hpa is not None and float(bar_hpa) > 300.0:
            p_kpa = float(bar_hpa) * 0.1
        else:
            p_kpa = 101.3 * (((293.0 - 0.0065 * float(elev_m)) / 293.0) ** 5.26)

        gamma = 0.000665 * p_kpa
        es = 0.6108 * math.exp((17.27 * t) / (t + 237.3))
        ea = es * (rh / 100.0)
        delta = (4098.0 * es) / ((t + 237.3) ** 2)

        # Radiación extraterrestre horaria Ra (MJ m-2 h-1)
        j = dt_obj.timetuple().tm_yday
        phi = math.radians(float(lat_deg))
        dr = 1.0 + 0.033 * math.cos((2.0 * math.pi / 365.0) * j)
        dec = 0.409 * math.sin((2.0 * math.pi / 365.0) * j - 1.39)

        b_sc = (2.0 * math.pi * (j - 81)) / 364.0
        sc = 0.1645 * math.sin(2.0 * b_sc) - 0.1255 * math.cos(b_sc) - 0.025 * math.sin(b_sc)
        lz = 45.0  # Meridiano estándar GMT-3 (45° W)
        lm = abs(float(lon_deg))  # Longitud oeste en positivo
        t_mid = (dt_obj.hour + 0.5)
        omega = (math.pi / 12.0) * ((t_mid + 0.06667 * (lz - lm) + sc) - 12.0)
        omega1 = omega - (math.pi / 24.0)
        omega2 = omega + (math.pi / 24.0)

        ws_sunset = math.acos(max(-1.0, min(1.0, -math.tan(phi) * math.tan(dec))))
        if omega2 <= -ws_sunset or omega1 >= ws_sunset:
            ra = 0.0
        else:
            o1 = max(omega1, -ws_sunset)
            o2 = min(omega2, ws_sunset)
            gsc = 0.0820
            ra = max(
                0.0,
                (12.0 * 60.0 / math.pi) * gsc * dr * (
                    (o2 - o1) * math.sin(phi) * math.sin(dec)
                    + math.cos(phi) * math.cos(dec) * (math.sin(o2) - math.sin(o1))
                ),
            )

        rns = (1.0 - 0.23) * rs_mj
        rso = (0.75 + 2e-5 * float(elev_m)) * ra
        if rso > 0.05:
            ratio = max(0.3, min(1.0, rs_mj / rso))
            fcd = 1.35 * ratio - 0.35
        else:
            fcd = 0.7  # Valor nocturno estándar FAO-56

        sigma_hr = 2.043e-10  # MJ K-4 m-2 h-1
        tk4 = (t + 273.16) ** 4
        rnl = sigma_hr * tk4 * (0.34 - 0.14 * math.sqrt(max(ea, 0.0))) * max(0.05, fcd)
        rn = rns - rnl
        g = 0.1 * rn if rn > 0.0 else 0.5 * rn

        num = 0.408 * delta * (rn - g) + gamma * (37.0 / (t + 273.0)) * u2 * max(es - ea, 0.0)
        den = delta + gamma * (1.0 + 0.34 * u2)
        et0 = max(0.0, num / den)
        return round(et0, 2)
    except Exception:
        return None


def calc_bar_trend(records_sorted):
    if len(records_sorted) < 2:
        return "Estable"
    latest = records_sorted[-1]
    if latest.get("bar") is None:
        return "Estable"
    target_ts = latest["ts"] - 3 * 3600
    candidates = [
        r for r in records_sorted[:-1]
        if r.get("bar") is not None and abs(r["ts"] - target_ts) <= 5400
    ]
    if not candidates:
        return "Estable"
    prev = min(candidates, key=lambda r: abs(r["ts"] - target_ts))
    diff = float(latest["bar"]) - float(prev["bar"])
    if diff >= 2.0:
        return "Subiendo rápidamente"
    if diff >= 0.7:
        return "Subiendo lentamente"
    if diff <= -2.0:
        return "Bajando rápidamente"
    if diff <= -0.7:
        return "Bajando lentamente"
    return "Estable"


def calc_sunrise_sunset(lat, lon, date_obj, tz_hours=-3.0):
    """Calcula hora de salida y puesta del sol (HH:MM) según algoritmo solar NOAA."""
    try:
        n = date_obj.timetuple().tm_yday
        lng_hour = lon / 15.0

        def calc_event(is_sunrise):
            t = n + ((6.0 - lng_hour) / 24.0) if is_sunrise else n + ((18.0 - lng_hour) / 24.0)
            M = (0.9856 * t) - 3.289
            L = (M + (1.916 * math.sin(math.radians(M))) +
                 (0.020 * math.sin(math.radians(2 * M))) + 282.634) % 360.0
            RA = math.degrees(math.atan(0.91764 * math.tan(math.radians(L)))) % 360.0
            L_quadrant = (math.floor(L / 90.0)) * 90.0
            RA_quadrant = (math.floor(RA / 90.0)) * 90.0
            RA = (RA + (L_quadrant - RA_quadrant)) / 15.0
            sin_dec = 0.39782 * math.sin(math.radians(L))
            cos_dec = math.cos(math.asin(sin_dec))
            cos_h = (math.cos(math.radians(90.833)) - (sin_dec * math.sin(math.radians(lat)))) / (
                cos_dec * math.cos(math.radians(lat))
            )
            if cos_h > 1 or cos_h < -1:
                return "--:--"
            H = 360.0 - math.degrees(math.acos(cos_h)) if is_sunrise else math.degrees(math.acos(cos_h))
            H = H / 15.0
            T = H + RA - (0.06571 * t) - 6.622
            UT = (T - lng_hour) % 24.0
            local_t = (UT + tz_hours) % 24.0
            hh = int(local_t)
            mm = int(round((local_t - hh) * 60))
            if mm == 60:
                hh = (hh + 1) % 24
                mm = 0
            return f"{hh:02d}:{mm:02d}"

        return calc_event(True), calc_event(False)
    except Exception:
        return "--:--", "--:--"


def create_polaris_opener(polaris_url):
    cj = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    opener.addheaders = [("User-Agent", "Mozilla/5.0 (compatible; CorebeSync/1.0)")]
    for attempt in range(3):
        try:
            with opener.open(polaris_url, timeout=25) as resp:
                if resp.status >= 400:
                    raise RuntimeError(f"HTTP {resp.status} en login Polaris")
            return opener
        except Exception:
            if attempt == 2:
                raise
            time.sleep(2.0 * (attempt + 1))
    return opener


def fetch_json_with_retry(opener, url, retries=3):
    for attempt in range(retries):
        try:
            with opener.open(url, timeout=30) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception:
            if attempt == retries - 1:
                raise
            time.sleep(2.0 * (attempt + 1))


def normalize_record(dt_str, temp_out, hum_out, bar, wind_ms, wind_deg, solar_rad, rain_mm, cfg):
    """Normaliza un registro horario con variables meteorológicas y ET0 FAO-56 calculada."""
    dt_obj = datetime.strptime(dt_str[:16], "%Y-%m-%d %H:%M").replace(tzinfo=TZ_LOCAL)
    wind_kmh = round(wind_ms * 3.6, 1) if wind_ms is not None else None
    wind_deg_int = int(round(wind_deg)) % 360 if wind_deg is not None else None
    wind_dir = deg_to_compass(wind_deg_int)

    dew_pt = calc_dew_point(temp_out, hum_out)
    w_chill = calc_wind_chill(temp_out, wind_kmh)
    h_idx = calc_heat_index(temp_out, hum_out)
    et0 = calc_hourly_et0_fao56(
        dt_obj, temp_out, hum_out, bar, wind_ms, solar_rad,
        cfg["latitude"], cfg["longitude"], cfg["elevation_m"]
    )

    return {
        "ts": int(dt_obj.timestamp()),
        "dt_iso": dt_obj.strftime("%Y-%m-%d %H:%M"),
        "date_str": dt_obj.strftime("%d/%m/%y"),
        "time_str": dt_obj.strftime("%H:%M"),
        "temp_out": round(temp_out, 1) if temp_out is not None else None,
        "hum_out": round(hum_out, 1) if hum_out is not None else None,
        "dew_point": dew_pt,
        "wind_chill": w_chill,
        "heat_index": h_idx,
        "bar": round(bar, 1) if bar is not None else None,
        "wind_speed": wind_kmh,
        "wind_speed_ms": round(wind_ms, 1) if wind_ms is not None else None,
        "wind_deg": wind_deg_int,
        "wind_dir": wind_dir,
        "solar_rad": round(solar_rad, 1) if solar_rad is not None else None,
        "rain_mm": round(rain_mm, 1) if rain_mm is not None else 0.0,
        "et_mm": et0,
    }


def _find_col_idx(headers, keywords):
    for idx, h in enumerate(headers):
        h_up = h.upper()
        if any(k in h_up for k in keywords):
            return idx
    return None


def fetch_polaris_fast_details(opener, base_host, sid, period_days, cfg):
    """Consulta /polaris/viewer/fast/details con las 7 variables meteorológicas."""
    allowed_periods = [1, 3, 7, 14, 30]
    p = min((x for x in allowed_periods if x >= period_days), default=30)
    m_params = "&".join(f"m[]={sid}_{m}" for m in (1, 2, 3, 4, 5, 6, 8))
    url = f"{base_host}/polaris/viewer/fast/details?{m_params}&p={p}&a=0"
    payload = fetch_json_with_retry(opener, url)
    headers = payload.get("tableHeaders") or []
    rows = payload.get("tableRows") or {}
    if not headers or not rows:
        return []

    i_dt = _find_col_idx(headers, ["FECHA"]) or 0
    i_t = _find_col_idx(headers, ["TEMP"])
    i_h = _find_col_idx(headers, ["HUM"])
    i_p = _find_col_idx(headers, ["PRES"])
    i_v = _find_col_idx(headers, ["VEL"])
    i_d = _find_col_idx(headers, ["DIR"])
    i_s = _find_col_idx(headers, ["PIR", "RAD"])
    i_r = _find_col_idx(headers, ["LLUV", "RAIN"])

    records = []
    for _, vals in rows.items():
        if not vals or len(vals) <= i_dt:
            continue
        dt_str = str(vals[i_dt]).strip()
        if len(dt_str) < 16:
            continue
        t_v = safe_float(vals[i_t]) if i_t is not None and i_t < len(vals) else None
        h_v = safe_float(vals[i_h]) if i_h is not None and i_h < len(vals) else None
        p_v = safe_float(vals[i_p]) if i_p is not None and i_p < len(vals) else None
        v_v = safe_float(vals[i_v]) if i_v is not None and i_v < len(vals) else None
        d_v = safe_float(vals[i_d]) if i_d is not None and i_d < len(vals) else None
        s_v = safe_float(vals[i_s]) if i_s is not None and i_s < len(vals) else None
        r_v = safe_float(vals[i_r]) if i_r is not None and i_r < len(vals) else None
        if all(x is None for x in (t_v, h_v, p_v, v_v, d_v, s_v, r_v)):
            continue
        rec = normalize_record(
            dt_str=dt_str,
            temp_out=t_v,
            hum_out=h_v,
            bar=p_v,
            wind_ms=v_v,
            wind_deg=d_v,
            solar_rad=s_v,
            rain_mm=r_v if r_v is not None else 0.0,
            cfg=cfg,
        )
        records.append(rec)
    records.sort(key=lambda r: r["ts"])
    return records


def fetch_polaris_report_year(opener, base_host, sid, year, cfg):
    """Consulta el historial completo de un año vía /polaris/viewer/report/preview (agregación horaria = 1)."""
    report_obj = {"id": 0, "name": "", "type": 0, "aggregation": 1, "customization": {}}
    measures_arr = [
        {
            "id_stz": sid,
            "id_measure": m,
            "type": "val_data",
            "label": f"M{m}",
            "original_label": f"M{m}",
            "customization": {},
        }
        for m in (1, 2, 3, 4, 5, 6, 8)
    ]
    payload = urllib.parse.urlencode({
        "report": json.dumps(report_obj),
        "measures": json.dumps(measures_arr),
        "interval": "yearly",
        "yearly_year": str(year),
    }).encode("utf-8")

    body = ""
    for attempt in range(3):
        try:
            req = urllib.request.Request(f"{base_host}/polaris/viewer/report/preview", data=payload)
            with opener.open(req, timeout=90) as resp:
                body = resp.read().decode("utf-8", "replace")
            break
        except Exception:
            if attempt == 2:
                raise
            time.sleep(2.5 * (attempt + 1))

    trs = re.findall(r"<tr[^>]*>(.*?)</tr>", body, re.S)
    if len(trs) < 2:
        return []

    records = []
    for tr in trs[1:]:
        tds = [re.sub(r"<[^>]+>", "", cell).strip() for cell in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", tr, re.S)]
        if len(tds) != 8:
            continue
        dt_str = tds[0]
        if len(dt_str) < 16 or not dt_str.endswith(":00"):
            continue
        t_v = safe_float(tds[1])
        h_v = safe_float(tds[2])
        p_v = safe_float(tds[3])
        v_v = safe_float(tds[4])
        d_v = safe_float(tds[5])
        s_v = safe_float(tds[6])
        r_v = safe_float(tds[7])
        # Descartar paquetes corruptos de puesta en marcha (ej. presión < 500 hPa)
        if p_v is not None and p_v < 500.0:
            continue
        if all(x is None for x in (t_v, h_v, p_v, v_v, d_v, s_v, r_v)):
            continue
        records.append(normalize_record(
            dt_str=dt_str,
            temp_out=t_v,
            hum_out=h_v,
            bar=p_v,
            wind_ms=v_v,
            wind_deg=d_v,
            solar_rad=s_v,
            rain_mm=r_v if r_v is not None else 0.0,
            cfg=cfg,
        ))
    records.sort(key=lambda r: r["ts"])
    return records


def fetch_polaris_table_csv(opener, base_host, sid, cfg):
    """Respaldo: descarga CSV de 72h desde /polaris/viewer/table/{sid}?export=csv (ignorando BATT/PPS)."""
    url = f"{base_host}/polaris/viewer/table/{sid}?export=csv"
    with opener.open(url, timeout=25) as resp:
        text = resp.read().decode("utf-8", errors="replace")
    reader = list(csv.reader(text.splitlines()))
    if len(reader) < 2:
        return []
    headers = reader[0]
    i_dt = _find_col_idx(headers, ["FECHA"]) or 0
    i_t = _find_col_idx(headers, ["TEMP"])
    i_h = _find_col_idx(headers, ["HUM"])
    i_p = _find_col_idx(headers, ["PRES"])
    i_v = _find_col_idx(headers, ["VEL"])
    i_d = _find_col_idx(headers, ["DIR"])
    i_s = _find_col_idx(headers, ["PIR", "RAD"])
    i_r = _find_col_idx(headers, ["LLUV", "RAIN"])

    records = []
    for row in reader[1:]:
        if not row or len(row) <= i_dt:
            continue
        dt_str = row[i_dt].strip()
        if len(dt_str) < 16:
            continue
        t_v = safe_float(row[i_t]) if i_t is not None and i_t < len(row) else None
        h_v = safe_float(row[i_h]) if i_h is not None and i_h < len(row) else None
        p_v = safe_float(row[i_p]) if i_p is not None and i_p < len(row) else None
        v_v = safe_float(row[i_v]) if i_v is not None and i_v < len(row) else None
        d_v = safe_float(row[i_d]) if i_d is not None and i_d < len(row) else None
        s_v = safe_float(row[i_s]) if i_s is not None and i_s < len(row) else None
        r_v = safe_float(row[i_r]) if i_r is not None and i_r < len(row) else None
        if all(x is None for x in (t_v, h_v, p_v, v_v, d_v, s_v, r_v)):
            continue
        records.append(normalize_record(
            dt_str=dt_str,
            temp_out=t_v,
            hum_out=h_v,
            bar=p_v,
            wind_ms=v_v,
            wind_deg=d_v,
            solar_rad=s_v,
            rain_mm=r_v if r_v is not None else 0.0,
            cfg=cfg,
        ))
    records.sort(key=lambda r: r["ts"])
    return records


def fetch_polaris_report_year(opener, base_host, sid, year, cfg):
    """Consulta el historial completo de un año vía /polaris/viewer/report/preview (agregación horaria = 1)."""
    report_obj = {"id": 0, "name": "", "type": 0, "aggregation": 1, "customization": {}}
    measures_arr = [
        {
            "id_stz": sid,
            "id_measure": m,
            "type": "val_data",
            "label": f"M{m}",
            "original_label": f"M{m}",
            "customization": {},
        }
        for m in (1, 2, 3, 4, 5, 6, 8)
    ]
    payload = urllib.parse.urlencode({
        "report": json.dumps(report_obj),
        "measures": json.dumps(measures_arr),
        "interval": "yearly",
        "yearly_year": str(year),
    }).encode("utf-8")

    body = ""
    for attempt in range(3):
        try:
            req = urllib.request.Request(f"{base_host}/polaris/viewer/report/preview", data=payload)
            with opener.open(req, timeout=90) as resp:
                body = resp.read().decode("utf-8", "replace")
            break
        except Exception:
            if attempt == 2:
                raise
            time.sleep(2.5 * (attempt + 1))

    trs = re.findall(r"<tr[^>]*>(.*?)</tr>", body, re.S)
    if len(trs) < 2:
        return []

    records = []
    for tr in trs[1:]:
        tds = [re.sub(r"<[^>]+>", "", cell).strip() for cell in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", tr, re.S)]
        if len(tds) != 8:
            continue
        dt_str = tds[0]
        if len(dt_str) < 16 or not dt_str.endswith(":00"):
            continue
        t_v = safe_float(tds[1])
        h_v = safe_float(tds[2])
        p_v = safe_float(tds[3])
        v_v = safe_float(tds[4])
        d_v = safe_float(tds[5])
        s_v = safe_float(tds[6])
        r_v = safe_float(tds[7])
        # Descartar paquetes corruptos de puesta en marcha (ej. presión < 500 hPa)
        if p_v is not None and p_v < 500.0:
            continue
        if all(x is None for x in (t_v, h_v, p_v, v_v, d_v, s_v, r_v)):
            continue
        records.append(normalize_record(
            dt_str=dt_str,
            temp_out=t_v,
            hum_out=h_v,
            bar=p_v,
            wind_ms=v_v,
            wind_deg=d_v,
            solar_rad=s_v,
            rain_mm=r_v if r_v is not None else 0.0,
            cfg=cfg,
        ))
    records.sort(key=lambda r: r["ts"])
    return records


def record_to_meteo_row(r):
    def fmt(v, dec=1):
        return f"{v:.{dec}f}" if v is not None else ""

    return [
        r["date_str"],
        r["time_str"],
        fmt(r.get("temp_out"), 1),
        fmt(r.get("hum_out"), 1),
        fmt(r.get("dew_point"), 1),
        fmt(r.get("wind_chill"), 1),
        fmt(r.get("heat_index"), 1),
        fmt(r.get("bar"), 1),
        fmt(r.get("wind_speed"), 1),
        fmt(r.get("wind_speed_ms"), 1),
        str(r["wind_deg"]) if r.get("wind_deg") is not None else "",
        r.get("wind_dir") or "---",
        fmt(r.get("solar_rad"), 1),
        fmt(r.get("rain_mm") or 0.0, 1),
        fmt(r.get("et_mm"), 2),
    ]


def export_excel_table(df, xlsx_path, title_text, sheet_name="Datos Meteorológicos"):
    """Genera un archivo Excel formateado institucionalmente."""
    header_fill = PatternFill(start_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10)
    zebra_fill = PatternFill(start_color="F2F7FA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    total_cols = max(len(df.columns), 1)
    last_col_letter = get_column_letter(total_cols)
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = title_text
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")

    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=3, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, (_, row) in enumerate(df.iterrows()):
        row_num = r_idx + 4
        fill = zebra_fill if r_idx % 2 == 1 else PatternFill(fill_type=None)
        for c_idx, val in enumerate(row, 1):
            cell = ws.cell(row=row_num, column=c_idx)
            val_str = str(val).strip() if pd.notna(val) else ""
            if val_str in ("---", ""):
                cell.value = ""
            else:
                try:
                    num_val = float(val_str)
                    cell.value = num_val
                    if "." in val_str:
                        decs = len(val_str.split(".")[1])
                        cell.number_format = "0.00" if decs >= 2 else "0.0"
                    else:
                        cell.number_format = "0"
                except (ValueError, TypeError):
                    cell.value = val_str
            cell.font = data_font
            if fill.fill_type:
                cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width = 14
    ws.freeze_panes = "A4"
    wb.save(xlsx_path)


def export_txt_window(records, txt_path, station_title, report_label):
    """Exporta serie horaria liviana en TXT para alimentar los gráficos web."""
    txt_lines = [
        f"Estación Meteorológica {station_title} — {report_label}",
        "Fecha     Hora     Temp    Hum   Rocío  S.Térm  I.Calor  Presión  V.km/h  V.m/s  Dir°  Rumbo  RadSol  Lluvia    ET0",
        "                  (°C)    (%)   (°C)    (°C)    (°C)    (hPa)    (km/h)  (m/s)  (°N)          (W/m2)  (mm)   (mm)",
        "--------------------------------------------------------------------------------------------------------------------",
    ]
    for r in records:
        row = record_to_meteo_row(r)
        f_val = lambda s: s if s != "" else "---"
        line = (
            f"{row[0]:<8s}  {row[1]:>5s}  "
            f"{f_val(row[2]):>5s}  {f_val(row[3]):>5s}  {f_val(row[4]):>5s}  "
            f"{f_val(row[5]):>6s}  {f_val(row[6]):>7s}  {f_val(row[7]):>7s}  "
            f"{f_val(row[8]):>6s}  {f_val(row[9]):>5s}  {f_val(row[10]):>4s}  "
            f"{row[11]:>5s}  {f_val(row[12]):>6s}  {f_val(row[13]):>5s}  {f_val(row[14]):>5s}"
        )
        txt_lines.append(line)
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("\n".join(txt_lines) + "\n")


def summarize_day(date_iso, recs):
    """Calcula estadísticas diarias a partir de registros horarios."""
    temps = [(r["temp_out"], r["time_str"]) for r in recs if r.get("temp_out") is not None]
    if not temps:
        return None

    t_vals = [x[0] for x in temps]
    t_mean = sum(t_vals) / len(t_vals)
    t_max, t_max_time = max(temps, key=lambda x: x[0])
    t_min, t_min_time = min(temps, key=lambda x: x[0])

    hums = [r["hum_out"] for r in recs if r.get("hum_out") is not None]
    bars = [r["bar"] for r in recs if r.get("bar") is not None]
    rains = [r.get("rain_mm") or 0.0 for r in recs]
    sols = [r["solar_rad"] for r in recs if r.get("solar_rad") is not None]
    ets = [r["et_mm"] for r in recs if r.get("et_mm") is not None]
    winds = [(r["wind_speed"], r["time_str"]) for r in recs if r.get("wind_speed") is not None]
    dirs = [(r.get("wind_deg"), r.get("wind_speed")) for r in recs if r.get("wind_deg") is not None]

    dt_frac = 1.0 / 24.0
    hdd = sum(max(0.0, 18.3 - t) * dt_frac for t in t_vals)
    cdd = sum(max(0.0, t - 18.3) * dt_frac for t in t_vals)

    w_med = (sum(w[0] for w in winds) / len(winds)) if winds else 0.0
    w_max, w_max_time = max(winds, key=lambda x: x[0]) if winds else (0.0, "--:--")

    return {
        "fecha": date_iso,
        "temp_media": round(t_mean, 1),
        "temp_max": round(t_max, 1),
        "hora_max": t_max_time,
        "temp_min": round(t_min, 1),
        "hora_min": t_min_time,
        "hum_media": round(sum(hums) / len(hums), 1) if hums else None,
        "hum_max": round(max(hums), 1) if hums else None,
        "hum_min": round(min(hums), 1) if hums else None,
        "presion_med": round(sum(bars) / len(bars), 1) if bars else None,
        "lluvia_mm": round(sum(rains), 1),
        "lluvia_max_horaria": round(max(rains), 1) if rains else 0.0,
        "rad_solar_max": round(max(sols), 1) if sols else None,
        "rad_solar_media": round(sum(sols) / len(sols), 1) if sols else None,
        "et_mm": round(sum(ets), 2) if ets else None,
        "viento_med": round(w_med, 1),
        "viento_max": round(w_max, 1),
        "hora_viento_max": w_max_time,
        "dir_dom": dominant_direction(dirs),
        "grados_calor": round(hdd, 1),
        "grados_frio": round(cdd, 1),
        "registros": len(recs),
    }


def save_daily_files(daily_map, cfg):
    days_sorted = sorted(daily_map.values(), key=lambda x: x["fecha"])
    with open(BASE_DIR / "datos_diarios.json", "w", encoding="utf-8") as f:
        json.dump(days_sorted, f, indent=2, ensure_ascii=False)

    cols = [
        "fecha", "temp_media", "temp_max", "hora_max", "temp_min", "hora_min",
        "hum_media", "hum_max", "hum_min", "presion_med", "lluvia_mm",
        "lluvia_max_horaria", "rad_solar_max", "rad_solar_media", "et_mm",
        "viento_med", "viento_max", "hora_viento_max", "dir_dom",
        "grados_calor", "grados_frio", "registros"
    ]
    df = pd.DataFrame(days_sorted, columns=cols)
    df.to_csv(BASE_DIR / "datos_diarios.csv", index=False, encoding="utf-8-sig")

    col_labels = [
        "Fecha", "Temp Media (°C)", "Temp Máx (°C)", "Hora Máx", "Temp Mín (°C)", "Hora Mín",
        "Hum Media (%)", "Hum Máx (%)", "Hum Mín (%)", "Presión Media (hPa)", "Lluvia Total (mm)",
        "Máx Horaria (mm/h)", "Rad Solar Máx (W/m²)", "Rad Solar Media (W/m²)", "ET0 Calc. FAO-56 (mm)",
        "Viento Med (km/h)", "Viento Máx Horario (km/h)", "Hora Viento Máx", "Dir Dom",
        "Grados Calor", "Grados Frío", "Registros (hs)"
    ]
    df_xls = df.copy()
    df_xls.columns = col_labels
    export_excel_table(
        df_xls,
        BASE_DIR / "datos_diarios.xlsx",
        f"Estación Meteorológica {cfg['name']} - Historial Diario (ET0 Calculada FAO-56)",
        sheet_name="Resumen Diario",
    )
    return days_sorted


def format_dms(deg_val, is_lat=True):
    hemi = ("S" if deg_val < 0 else "N") if is_lat else ("W" if deg_val < 0 else "E")
    v = abs(float(deg_val))
    d = int(v)
    m_full = (v - d) * 60.0
    m = int(m_full)
    s = int(round((m_full - m) * 60.0))
    if s == 60:
        m += 1
        s = 0
    if m == 60:
        d += 1
        m = 0
    return f"{d:2d}° {m:02d}' {s:02d}\" {hemi}"


def build_noaamo_text(year, month, days_list, cfg):
    mon_abbr = MONTH_ABBR_EN[month]
    name = cfg["short_name"].upper()[:18]
    city = cfg["city"].upper()[:18]
    state = cfg["province"].upper()[:18]
    elev = int(round(cfg["elevation_m"]))
    lat_str = format_dms(cfg["latitude"], True)
    lon_str = format_dms(cfg["longitude"], False)

    lines = [
        f"                   MONTHLY CLIMATOLOGICAL SUMMARY for {mon_abbr}. {year}",
        "",
        f"NAME: {name}   CITY: {city}   STATE: {state}",
        f"ELEV:  {elev:4d} m  LAT: {lat_str}  LONG: {lon_str}",
        "",
        "                   TEMPERATURE (°C), RAIN  (mm), WIND SPEED (km/hr)",
        "",
        "                                      HEAT  COOL        AVG",
        "    MEAN                              DEG   DEG         WIND                 DOM",
        "DAY TEMP  HIGH   TIME   LOW    TIME   DAYS  DAYS  RAIN  SPEED HIGH   TIME    DIR",
        "------------------------------------------------------------------------------------",
    ]

    days_sorted = sorted(days_list, key=lambda x: x["fecha"])
    t_means, t_his, t_los, rains, w_avgs, w_his, dirs = [], [], [], [], [], [], []
    tot_hdd, tot_cdd = 0.0, 0.0
    abs_hi, abs_hi_day = -999.0, 1
    abs_lo, abs_lo_day = 999.0, 1
    abs_w_hi, abs_w_day = -1.0, 1
    max_rain, max_rain_date = 0.0, ""
    c_ge32, c_le0_max, c_le0_min, c_lem18 = 0, 0, 0, 0
    r_02, r_2, r_20 = 0, 0, 0

    for d in days_sorted:
        day_num = int(d["fecha"].split("-")[2])
        tm = d["temp_media"]
        th = d["temp_max"] if d["temp_max"] is not None else tm
        tl = d["temp_min"] if d["temp_min"] is not None else tm
        th_t = d.get("hora_max") or "--"
        tl_t = d.get("hora_min") or "--"
        hdd = d.get("grados_calor") or 0.0
        cdd = d.get("grados_frio") or 0.0
        rn = d.get("lluvia_mm") or 0.0
        wa = d.get("viento_med") or 0.0
        wh = d.get("viento_max") or 0.0
        wh_t = d.get("hora_viento_max") or "--"
        wdir = d.get("dir_dom") or "---"

        lines.append(
            f"{day_num:2d}  {tm:4.1f}  {th:4.1f}  {th_t:>6s}  {tl:4.1f}  {tl_t:>6s}  "
            f"{hdd:4.1f}  {cdd:4.1f}  {rn:4.1f}  {wa:4.1f}  {wh:4.1f}  {wh_t:>6s}  {wdir:>4s}"
        )

        t_means.append(tm)
        t_his.append(th)
        t_los.append(tl)
        rains.append(rn)
        w_avgs.append(wa)
        w_his.append(wh)
        if wdir != "---":
            dirs.append(wdir)

        tot_hdd += hdd
        tot_cdd += cdd
        if th > abs_hi:
            abs_hi, abs_hi_day = th, day_num
        if tl < abs_lo:
            abs_lo, abs_lo_day = tl, day_num
        if wh > abs_w_hi:
            abs_w_hi, abs_w_day = wh, day_num
        if rn > max_rain:
            max_rain = rn
            max_rain_date = f"{day_num:02d}/{month:02d}/{str(year)[-2:]}"

        if th >= 32.0:
            c_ge32 += 1
        if th <= 0.0:
            c_le0_max += 1
        if tl <= 0.0:
            c_le0_min += 1
        if tl <= -18.0:
            c_lem18 += 1
        if rn > 0.2:
            r_02 += 1
        if rn > 2.0:
            r_2 += 1
        if rn > 20.0:
            r_20 += 1

    lines.append("-------------------------------------------------------------------------------------")

    if t_means:
        mean_all = sum(t_means) / len(t_means)
        sum_rain = sum(rains)
        mean_w = sum(w_avgs) / len(w_avgs)
        dom_mo = max(set(dirs), key=dirs.count) if dirs else "---"
        lines.append(
            f"    {mean_all:4.1f}  {abs_hi:4.1f}    {abs_hi_day:2d}    {abs_lo:4.1f}    {abs_lo_day:2d}    "
            f"{tot_hdd:4.1f} {tot_cdd:5.1f}  {sum_rain:4.1f}  {mean_w:4.1f}  {abs_w_hi:4.1f}    {abs_w_day:2d}    {dom_mo:>4s}"
        )
    else:
        lines.append("    --    --      --    --      --     0.0   0.0   0.0   0.0   0.0     --     ---")

    lines.append("")
    lines.append(f"Max >=  32.0: {c_ge32:2d}")
    lines.append(f"Max <=   0.0: {c_le0_max:2d}")
    lines.append(f"Min <=   0.0: {c_le0_min:2d}")
    lines.append(f"Min <= -18.0: {c_lem18:2d}")
    max_rain_txt = f"{max_rain:.2f} ON {max_rain_date}" if max_rain > 0 else "0.00 ON --"
    lines.append(f"Max Rain: {max_rain_txt}")
    lines.append(f"Days of Rain: {r_02} (> .2 mm) {r_2} (> 2 mm) {r_20} (> 20 mm)")
    lines.append("Heat Base:  18.3  Cool Base:  18.3  Method: Integration")
    return "\n".join(lines) + "\n"


def build_noaayr_text(year, all_days, cfg):
    name = cfg["short_name"].upper()[:18]
    city = cfg["city"].upper()[:18]
    state = cfg["province"].upper()[:18]
    elev = int(round(cfg["elevation_m"]))
    lat_str = format_dms(cfg["latitude"], True)
    lon_str = format_dms(cfg["longitude"], False)
    yr2 = year % 100

    by_mo = {m: [] for m in range(1, 13)}
    for d in all_days:
        parts = d["fecha"].split("-")
        if int(parts[0]) == year:
            by_mo[int(parts[1])].append(d)

    temp_lines = [
        "                            ANNUAL CLIMATOLOGICAL SUMMARY",
        "",
        f"NAME: {name}  CITY: {city}   STATE: {state}",
        f"ELEV:  {elev:4d} m  LAT: {lat_str}  LONG: {lon_str}",
        "",
        "               TEMPERATURE (°C), HEAT BASE 18.3, COOL BASE 18.3",
        "                          DEP.  HEAT  COOL                                          ",
        "        MEAN  MEAN        FROM  DEG   DEG                        MAX  MAX  MIN  MIN ",
        " YR MO  MAX   MIN   MEAN  NORM  DAYS  DAYS  HI  DATE  LOW  DATE  >=32 <=0  <=0  <=-18 ",
        "------------------------------------------------------------------------------------",
    ]
    rain_lines = [
        "",
        "                                PRECIPITATION (mm)",
        "",
        "               DEP.   MAX        DAYS OF RAIN ",
        "               FROM   OBS.          OVER",
        " YR MO  TOTAL  NORM   DAY  DATE  .2   2   20",
        "---------------------------------------------",
    ]
    wind_lines = [
        "",
        "                                WIND SPEED (km/hr)",
        "                          DOM",
        " YR MO   AVG.  HI   DATE  DIR",
        "---------------------------------",
    ]

    all_m_max, all_m_min, all_m_mean = [], [], []
    tot_hdd, tot_cdd = 0.0, 0.0
    yr_hi, yr_hi_mo = -999.0, "--"
    yr_lo, yr_lo_mo = 999.0, "--"
    yr_c32, yr_c0max, yr_c0min, yr_cm18 = 0, 0, 0, 0

    yr_rain_tot = 0.0
    yr_rain_max, yr_rain_mo = 0.0, "--"
    yr_r02, yr_r2, yr_r20 = 0, 0, 0

    yr_w_avgs, yr_w_dirs = [], []
    yr_w_hi, yr_w_mo = -1.0, "--"

    for m in range(1, 13):
        ds = sorted(by_mo[m], key=lambda x: x["fecha"])
        if not ds:
            temp_lines.append(f" {yr2:02d} {m:2d}")
            rain_lines.append(f" {yr2:02d} {m:2d}")
            wind_lines.append(f" {yr2:02d} {m:2d}")
            continue

        m_max = sum(d["temp_max"] for d in ds if d["temp_max"] is not None) / len(ds)
        m_min = sum(d["temp_min"] for d in ds if d["temp_min"] is not None) / len(ds)
        m_mean = sum(d["temp_media"] for d in ds) / len(ds)
        m_hdd = sum(d.get("grados_calor") or 0.0 for d in ds)
        m_cdd = sum(d.get("grados_frio") or 0.0 for d in ds)

        hi_d = max(ds, key=lambda d: d["temp_max"] if d["temp_max"] is not None else -999)
        lo_d = min(ds, key=lambda d: d["temp_min"] if d["temp_min"] is not None else 999)
        hi_day = int(hi_d["fecha"].split("-")[2])
        lo_day = int(lo_d["fecha"].split("-")[2])

        c32 = sum(1 for d in ds if (d["temp_max"] or -99) >= 32.0)
        c0max = sum(1 for d in ds if (d["temp_max"] or 99) <= 0.0)
        c0min = sum(1 for d in ds if (d["temp_min"] or 99) <= 0.0)
        cm18 = sum(1 for d in ds if (d["temp_min"] or 99) <= -18.0)

        temp_lines.append(
            f" {yr2:02d} {m:2d}  {m_max:4.1f}  {m_min:4.1f}  {m_mean:4.1f}   0.0  "
            f"{round(m_hdd):4d}  {round(m_cdd):4d}  {hi_d['temp_max']:4.1f}  {hi_day:2d}  "
            f"{lo_d['temp_min']:4.1f}  {lo_day:2d}  {c32:3d}  {c0max:3d}  {c0min:3d}  {cm18:3d}"
        )

        all_m_max.append(m_max)
        all_m_min.append(m_min)
        all_m_mean.append(m_mean)
        tot_hdd += m_hdd
        tot_cdd += m_cdd
        if hi_d["temp_max"] > yr_hi:
            yr_hi, yr_hi_mo = hi_d["temp_max"], MONTH_ABBR_EN[m]
        if lo_d["temp_min"] < yr_lo:
            yr_lo, yr_lo_mo = lo_d["temp_min"], MONTH_ABBR_EN[m]
        yr_c32 += c32
        yr_c0max += c0max
        yr_c0min += c0min
        yr_cm18 += cm18

        rn_tot = sum(d.get("lluvia_mm") or 0.0 for d in ds)
        rn_d = max(ds, key=lambda d: d.get("lluvia_mm") or 0.0)
        rn_max = rn_d.get("lluvia_mm") or 0.0
        rn_day = int(rn_d["fecha"].split("-")[2])
        r02 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 0.2)
        r2 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 2.0)
        r20 = sum(1 for d in ds if (d.get("lluvia_mm") or 0.0) > 20.0)

        rain_lines.append(
            f" {yr2:02d} {m:2d} {rn_tot:5.1f}    0.0  {rn_max:4.1f}  {rn_day:3d}   {r02:2d}   {r2:2d}   {r20:2d}"
        )

        yr_rain_tot += rn_tot
        if rn_max > yr_rain_max:
            yr_rain_max, yr_rain_mo = rn_max, MONTH_ABBR_EN[m]
        yr_r02 += r02
        yr_r2 += r2
        yr_r20 += r20

        w_avg = sum(d.get("viento_med") or 0.0 for d in ds) / len(ds)
        wh_d = max(ds, key=lambda d: d.get("viento_max") or 0.0)
        wh_val = wh_d.get("viento_max") or 0.0
        wh_day = int(wh_d["fecha"].split("-")[2])
        dirs_m = [d.get("dir_dom") for d in ds if d.get("dir_dom") and d.get("dir_dom") != "---"]
        dom_m = max(set(dirs_m), key=dirs_m.count) if dirs_m else "---"

        wind_lines.append(f" {yr2:02d} {m:2d}  {w_avg:4.1f}  {wh_val:4.1f}  {wh_day:3d}  {dom_m:>4s}")

        yr_w_avgs.append(w_avg)
        if dom_m != "---":
            yr_w_dirs.append(dom_m)
        if wh_val > yr_w_hi:
            yr_w_hi, yr_w_mo = wh_val, MONTH_ABBR_EN[m]

    temp_lines.append("------------------------------------------------------------------------------------")
    if all_m_mean:
        temp_lines.append(
            f"        {sum(all_m_max)/len(all_m_max):4.1f}  {sum(all_m_min)/len(all_m_min):4.1f}  "
            f"{sum(all_m_mean)/len(all_m_mean):4.1f}   0.0  {round(tot_hdd):4d}  {round(tot_cdd):4d}  "
            f"{yr_hi:4.1f} {yr_hi_mo:>3s}  {yr_lo:4.1f} {yr_lo_mo:>3s}   {yr_c32:2d}   {yr_c0max:2d}   {yr_c0min:2d}   {yr_cm18:2d}"
        )

    rain_lines.append("---------------------------------------------")
    if all_m_mean:
        rain_lines.append(
            f"       {yr_rain_tot:5.1f}   0.0  {yr_rain_max:4.1f}  {yr_rain_mo:>3s}  {yr_r02:3d}  {yr_r2:3d}  {yr_r20:3d}"
        )

    wind_lines.append("---------------------------------")
    if yr_w_avgs:
        dom_yr = max(set(yr_w_dirs), key=yr_w_dirs.count) if yr_w_dirs else "---"
        wind_lines.append(
            f"        {sum(yr_w_avgs)/len(yr_w_avgs):4.1f}  {max(0.0, yr_w_hi):4.1f}  {yr_w_mo:>3s}  {dom_yr:>4s}"
        )

    return "\n".join(temp_lines + rain_lines + wind_lines) + "\n"


def generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=False):
    cur_ym = (now_local.year, now_local.month)
    by_ym = {}
    for d in daily_map.values():
        y, m, _ = map(int, d["fecha"].split("-"))
        by_ym.setdefault((y, m), []).append(d)

    json_path = BASE_DIR / "informes.json"
    existing = set()
    if json_path.exists():
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                for it in json.load(f):
                    existing.add((int(it["anio"]), int(it["mes"])))
        except Exception:
            pass

    for (y, m), days_list in sorted(by_ym.items()):
        if not include_current and (y, m) >= cur_ym:
            continue
        pdf_name = f"{y}_{m:02d}.pdf"
        pdf_path = BASE_DIR / pdf_name
        if (y, m) in existing and pdf_path.exists():
            continue
        noaa_txt = build_noaamo_text(y, m, days_list, cfg)
        tmp_txt = BASE_DIR / f"_tmp_noaamo_{y}_{m:02d}.txt"
        with open(tmp_txt, "w", encoding="utf-8") as f:
            f.write(noaa_txt)
        try:
            parsed = parse_noaa_txt(str(tmp_txt), cfg=cfg)
            generar_pdf(parsed, str(pdf_path), cfg=cfg)
            actualizar_historial_json(str(json_path), parsed, pdf_name)
        finally:
            if tmp_txt.exists():
                tmp_txt.unlink()


def build_current_json(latest_rec, recent_records, daily_map, cfg, now_local):
    today_iso = latest_rec["dt_iso"][:10]
    cur_ym = today_iso[:7]
    cur_yr = today_iso[:4]

    days_list = list(daily_map.values())
    today_recs = [r for r in recent_records if r["dt_iso"].startswith(today_iso)]
    today_sum = daily_map.get(today_iso)

    month_days = [d for d in days_list if d["fecha"].startswith(cur_ym)]
    year_days = [d for d in days_list if d["fecha"].startswith(cur_yr)]

    d_tmax = today_sum["temp_max"] if today_sum else latest_rec.get("temp_out")
    d_tmax_t = today_sum["hora_max"] if today_sum else latest_rec["time_str"]
    d_tmin = today_sum["temp_min"] if today_sum else latest_rec.get("temp_out")
    d_tmin_t = today_sum["hora_min"] if today_sum else latest_rec["time_str"]

    m_tmax = max((d["temp_max"] for d in month_days if d.get("temp_max") is not None), default=d_tmax)
    m_tmin = min((d["temp_min"] for d in month_days if d.get("temp_min") is not None), default=d_tmin)
    y_tmax = max((d["temp_max"] for d in year_days if d.get("temp_max") is not None), default=m_tmax)
    y_tmin = min((d["temp_min"] for d in year_days if d.get("temp_min") is not None), default=m_tmin)

    d_hmax = today_sum.get("hum_max") if today_sum else latest_rec.get("hum_out")
    d_hmin = today_sum.get("hum_min") if today_sum else latest_rec.get("hum_out")
    d_hmax_t, d_hmin_t = "--:--", "--:--"
    if today_recs:
        h_recs = [r for r in today_recs if r.get("hum_out") is not None]
        if h_recs:
            hi_r = max(h_recs, key=lambda r: r["hum_out"])
            lo_r = min(h_recs, key=lambda r: r["hum_out"])
            d_hmax, d_hmax_t = round(hi_r["hum_out"], 1), hi_r["time_str"]
            d_hmin, d_hmin_t = round(lo_r["hum_out"], 1), lo_r["time_str"]

    m_hmax = max((d["hum_max"] for d in month_days if d.get("hum_max") is not None), default=d_hmax)
    m_hmin = min((d["hum_min"] for d in month_days if d.get("hum_min") is not None), default=d_hmin)
    y_hmax = max((d["hum_max"] for d in year_days if d.get("hum_max") is not None), default=m_hmax)
    y_hmin = min((d["hum_min"] for d in year_days if d.get("hum_min") is not None), default=m_hmin)

    d_bmax, d_bmin, d_bmax_t, d_bmin_t = latest_rec.get("bar"), latest_rec.get("bar"), "--:--", "--:--"
    if today_recs:
        brs = [r for r in today_recs if r.get("bar") is not None]
        if brs:
            bhi = max(brs, key=lambda r: r["bar"])
            blo = min(brs, key=lambda r: r["bar"])
            d_bmax, d_bmax_t = round(bhi["bar"], 1), bhi["time_str"]
            d_bmin, d_bmin_t = round(blo["bar"], 1), blo["time_str"]
    m_bars = [d["presion_med"] for d in month_days if d.get("presion_med") is not None]
    m_bmax = round(max(m_bars + ([d_bmax] if d_bmax is not None else [])), 1) if (m_bars or d_bmax) else None
    m_bmin = round(min(m_bars + ([d_bmin] if d_bmin is not None else [])), 1) if (m_bars or d_bmin) else None

    d_wmax = today_sum.get("viento_max") if today_sum else latest_rec.get("wind_speed")
    m_wmax = max((d["viento_max"] for d in month_days if d.get("viento_max") is not None), default=d_wmax)
    y_wmax = max((d["viento_max"] for d in year_days if d.get("viento_max") is not None), default=m_wmax)

    d_smax, d_smax_t = latest_rec.get("solar_rad"), "--:--"
    if today_recs:
        srs = [r for r in today_recs if r.get("solar_rad") is not None]
        if srs:
            shi = max(srs, key=lambda r: r["solar_rad"])
            d_smax, d_smax_t = round(shi["solar_rad"], 1), shi["time_str"]
    m_smax = max((d["rad_solar_max"] for d in month_days if d.get("rad_solar_max") is not None), default=d_smax)
    y_smax = max((d["rad_solar_max"] for d in year_days if d.get("rad_solar_max") is not None), default=m_smax)

    rain_day = today_sum.get("lluvia_mm") if today_sum else (latest_rec.get("rain_mm") or 0.0)
    rain_month = round(sum((d.get("lluvia_mm") or 0.0) for d in month_days), 1) if month_days else round(rain_day, 1)
    rain_year = round(sum((d.get("lluvia_mm") or 0.0) for d in year_days), 1) if year_days else round(rain_month, 1)

    et_day = today_sum.get("et_mm") if today_sum and today_sum.get("et_mm") is not None else (latest_rec.get("et_mm") or 0.0)
    et_month = round(sum((d.get("et_mm") or 0.0) for d in month_days), 1) if month_days else round(et_day, 1)
    et_year = round(sum((d.get("et_mm") or 0.0) for d in year_days), 1) if year_days else round(et_month, 1)

    dt_latest = datetime.strptime(latest_rec["dt_iso"], "%Y-%m-%d %H:%M")
    sunrise, sunset = calc_sunrise_sunset(cfg["latitude"], cfg["longitude"], dt_latest.date(), -3.0)
    bar_trend = calc_bar_trend(recent_records)

    return {
        "ts": latest_rec["ts"],
        "station_date": dt_latest.strftime("%d/%m/%Y"),
        "station_time": latest_rec["time_str"],
        "source": "COREBE Polaris",
        "et_calculated": True,
        "temp_out": latest_rec.get("temp_out"),
        "hum_out": latest_rec.get("hum_out"),
        "dew_point": latest_rec.get("dew_point"),
        "heat_index": latest_rec.get("heat_index"),
        "wind_chill": latest_rec.get("wind_chill"),
        "wind_speed": latest_rec.get("wind_speed"),
        "wind_speed_ms": latest_rec.get("wind_speed_ms"),
        "wind_deg": latest_rec.get("wind_deg"),
        "wind_dir": latest_rec.get("wind_dir"),
        "bar": latest_rec.get("bar"),
        "bar_trend": bar_trend,
        "solar_rad": latest_rec.get("solar_rad"),
        "rain_1h": latest_rec.get("rain_mm") or 0.0,
        "rain_day": round(rain_day or 0.0, 1),
        "rain_month": round(rain_month or 0.0, 1),
        "rain_year": round(rain_year or 0.0, 1),
        "et_1h": latest_rec.get("et_mm") if latest_rec.get("et_mm") is not None else 0.0,
        "et_day": round(et_day or 0.0, 2),
        "et_month": round(et_month or 0.0, 1),
        "et_year": round(et_year or 0.0, 1),
        "sunrise": sunrise,
        "sunset": sunset,
        "low_outside_temp": d_tmin,
        "low_outside_temp_time": d_tmin_t,
        "hi_outside_temp": d_tmax,
        "hi_outside_temp_time": d_tmax_t,
        "low_monthly_outside_temp": round(m_tmin, 1) if m_tmin is not None else None,
        "hi_monthly_outside_temp": round(m_tmax, 1) if m_tmax is not None else None,
        "low_yearly_outside_temp": round(y_tmin, 1) if y_tmin is not None else None,
        "hi_yearly_outside_temp": round(y_tmax, 1) if y_tmax is not None else None,
        "low_humidity": round(d_hmin, 0) if d_hmin is not None else None,
        "low_hum_time": d_hmin_t,
        "hi_humidity": round(d_hmax, 0) if d_hmax is not None else None,
        "hi_hum_time": d_hmax_t,
        "low_monthly_humidity": round(m_hmin, 0) if m_hmin is not None else None,
        "hi_monthly_humidity": round(m_hmax, 0) if m_hmax is not None else None,
        "low_yearly_humidity": round(y_hmin, 0) if y_hmin is not None else None,
        "hi_yearly_humidity": round(y_hmax, 0) if y_hmax is not None else None,
        "low_barometer": d_bmin,
        "low_barometer_time": d_bmin_t,
        "hi_barometer": d_bmax,
        "hi_barometer_time": d_bmax_t,
        "low_monthly_barometer": m_bmin,
        "hi_monthly_barometer": m_bmax,
        "hi_wind_speed": round(d_wmax, 1) if d_wmax is not None else 0.0,
        "hi_monthly_wind_speed": round(m_wmax, 1) if m_wmax is not None else 0.0,
        "hi_yearly_wind_speed": round(y_wmax, 1) if y_wmax is not None else 0.0,
        "hi_solar_rad": round(d_smax, 1) if d_smax is not None else None,
        "hi_solar_rad_time": d_smax_t,
        "hi_monthly_solar_rad": round(m_smax, 1) if m_smax is not None else None,
        "hi_yearly_solar_rad": round(y_smax, 1) if y_smax is not None else None,
        "generated_at": now_local.strftime("%Y-%m-%d %H:%M:%S"),
    }


def run_update(days_fetch=3, include_current_pdf=False, backfill_years=None):
    cfg = load_config()
    sid = cfg["station_id"]
    polaris_url = os.environ.get("POLARIS_URL", "").strip() or cfg.get(
        "polaris_url", "http://corebe.ddns.net/polaris?guest=JMB"
    )
    base_host = polaris_url.split("/polaris")[0].rstrip("/")
    now_local = datetime.now(TZ_LOCAL)

    hist_path = BASE_DIR / "historico_horario.json"
    history_by_iso = {}
    if hist_path.exists():
        try:
            with open(hist_path, "r", encoding="utf-8") as f:
                for r in json.load(f):
                    if all(r.get(k) is None for k in ("temp_out", "hum_out", "bar", "wind_speed", "solar_rad")):
                        continue
                    # Backfill ET0 calculada en registros previos que aún no la tuvieran
                    if "et_mm" not in r or r.get("et_mm") is None:
                        dt_obj = datetime.strptime(r["dt_iso"][:16], "%Y-%m-%d %H:%M").replace(tzinfo=TZ_LOCAL)
                        r["et_mm"] = calc_hourly_et0_fao56(
                            dt_obj, r.get("temp_out"), r.get("hum_out"), r.get("bar"),
                            r.get("wind_speed_ms"), r.get("solar_rad"),
                            cfg["latitude"], cfg["longitude"], cfg["elevation_m"]
                        )
                    history_by_iso[r["dt_iso"]] = r
        except Exception:
            history_by_iso = {}

    daily_path = BASE_DIR / "datos_diarios.json"
    daily_map = {}
    if daily_path.exists():
        try:
            with open(daily_path, "r", encoding="utf-8") as f:
                for d in json.load(f):
                    daily_map[d["fecha"]] = d
        except Exception:
            daily_map = {}

    opener = create_polaris_opener(polaris_url)

    years_to_fetch = list(backfill_years or [])
    if not history_by_iso and now_local.year not in years_to_fetch:
        years_to_fetch.append(now_local.year)

    fetched = []
    for yr in sorted(set(years_to_fetch)):
        print(f"[{cfg['name']}] Descargando historial anual {yr} desde Polaris (report/preview)...")
        yr_recs = fetch_polaris_report_year(opener, base_host, sid, yr, cfg)
        print(f"  -> {len(yr_recs)} registros horarios recuperados para {yr}")
        fetched.extend(yr_recs)

    fetch_days = max(int(days_fetch), 1)
    print(f"[{cfg['name']}] Conectando a Polaris (station_id={sid}, periodo={fetch_days}d)...")
    recent_fetched = fetch_polaris_fast_details(opener, base_host, sid, fetch_days, cfg)
    if not recent_fetched:
        print(f"[{cfg['name']}] fast/details vacío, intentando CSV de tabla 72h...")
        recent_fetched = fetch_polaris_table_csv(opener, base_host, sid, cfg)
    fetched.extend(recent_fetched)

    if not fetched:
        raise RuntimeError(f"No se obtuvieron registros desde Polaris para estación {sid}")

    for r in fetched:
        history_by_iso[r["dt_iso"]] = r

    all_records = sorted(history_by_iso.values(), key=lambda r: r["ts"])

    # 1. Persistir serie horaria histórica completa en JSON, CSV y XLSX
    with open(hist_path, "w", encoding="utf-8") as f:
        json.dump(all_records, f, ensure_ascii=False)

    rows_all = [record_to_meteo_row(r) for r in all_records]
    df_all = pd.DataFrame(rows_all, columns=METEO_COLS)
    df_all.to_csv(BASE_DIR / "historico_horario.csv", index=False, na_rep="", encoding="utf-8-sig")
    export_excel_table(
        df_all,
        BASE_DIR / "historico_horario.xlsx",
        f"Estación Meteorológica {cfg['name']} - Historial Horario (ET0 Calculada FAO-56)",
    )

    # 2. Actualizar resúmenes diarios
    recs_by_day = {}
    for r in all_records:
        d_iso = r["dt_iso"][:10]
        recs_by_day.setdefault(d_iso, []).append(r)

    today_iso = now_local.strftime("%Y-%m-%d")
    for d_iso, day_recs in recs_by_day.items():
        summary = summarize_day(d_iso, day_recs)
        if summary:
            existing = daily_map.get(d_iso)
            if existing and d_iso != today_iso and existing.get("registros", 0) > summary["registros"] and existing.get("et_mm") is not None:
                continue
            daily_map[d_iso] = summary

    all_days = save_daily_files(daily_map, cfg)

    # 3. Exportar TXT livianos de 48h (downld02.txt) y 8d (downld08.txt) solo para gráficos web
    latest_ts = all_records[-1]["ts"]
    recs_2d = [r for r in all_records if r["ts"] >= latest_ts - 48 * 3600]
    recs_8d = [r for r in all_records if r["ts"] >= latest_ts - 8 * 86400]

    export_txt_window(recs_2d, BASE_DIR / "downld02.txt", cfg["name"], "ÚLTIMAS 48 HORAS")
    export_txt_window(recs_8d, BASE_DIR / "downld08.txt", cfg["name"], "ÚLTIMOS 8 DÍAS")

    # 4. Generar NOAAMO.TXT, NOAAYR.TXT y resúmenes anuales históricos (NOAAYR_YYYY.TXT)
    cur_ym_prefix = now_local.strftime("%Y-%m")
    cur_month_days = [d for d in all_days if d["fecha"].startswith(cur_ym_prefix)]
    with open(BASE_DIR / "NOAAMO.TXT", "w", encoding="utf-8") as f:
        f.write(build_noaamo_text(now_local.year, now_local.month, cur_month_days, cfg))

    with open(BASE_DIR / "NOAAYR.TXT", "w", encoding="utf-8") as f:
        f.write(build_noaayr_text(now_local.year, all_days, cfg))

    years_present = sorted({int(d["fecha"][:4]) for d in all_days}, reverse=True)
    for yr in years_present:
        with open(BASE_DIR / f"NOAAYR_{yr}.TXT", "w", encoding="utf-8") as f:
            f.write(build_noaayr_text(yr, all_days, cfg))
    with open(BASE_DIR / "anios_disponibles.json", "w", encoding="utf-8") as f:
        json.dump(years_present, f)

    # 5. Generar PDFs mensuales cerrados que aún no existan
    generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=include_current_pdf)

    # 6. Guardar current.json
    current_data = build_current_json(all_records[-1], all_records, daily_map, cfg, now_local)
    with open(BASE_DIR / "current.json", "w", encoding="utf-8") as f:
        json.dump(current_data, f, indent=2, ensure_ascii=False)

    print(
        f"[OK] {cfg['name']}: Temp={current_data['temp_out']}°C | ET0_día={current_data['et_day']} mm | "
        f"Histórico={len(all_records)} hs | Días={len(all_days)}"
    )


def _parse_years_arg(spec):
    if not spec:
        return None
    years = []
    for part in str(spec).split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = map(int, part.split("-", 1))
            years.extend(range(min(a, b), max(a, b) + 1))
        else:
            years.append(int(part))
    return sorted(set(years))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Actualizar datos meteorológicos COREBE desde Polaris")
    parser.add_argument("--days", type=int, default=3, help="Ventana de días recientes (1, 3, 7, 14, 30)")
    parser.add_argument("--include-current-pdf", action="store_true", help="Generar también PDF del mes en curso")
    parser.add_argument("--backfill-years", type=str, default="", help="Años a descargar completos desde Polaris (ej: 2026 o 2020-2026)")
    args = parser.parse_args()
    run_update(
        days_fetch=args.days,
        include_current_pdf=args.include_current_pdf,
        backfill_years=_parse_years_arg(args.backfill_years),
    )
