#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
actualizar_clima.py - Sincronizador Ecowitt (enlace compartido público)
Estaciones Meteorológicas Automáticas - Olmedo Agropecuaria S.A.

Descarga datos desde la API pública compartida de Ecowitt (sin requerir API keys privadas)
y genera los mismos archivos compatibles con el tablero web de referencia:
  - current.json (condiciones actuales + extremos diarios/mensuales/anuales + alertas)
  - archive_cache.json (caché móvil de registros recientes, últimos 10 días)
  - datos_diarios.json / .csv / .xlsx (acumulado histórico diario persistente)
  - downld02.txt / .csv / .xlsx (últimas 48 horas, formato compatible con index.html)
  - downld08.txt / .csv / .xlsx (últimos 8 días, formato compatible con resumen.html)
  - ecowitt_diario.csv / .xlsx / .xls (último día en formato doble encabezado Ecowitt)
  - NOAAMO.TXT (resumen diario del mes en curso, formato NOAA)
  - NOAAYR.TXT (resumen mensual del año en curso, formato NOAA)
  - YYYY_MM.pdf e informes.json (informes climatológicos mensuales en PDF)
"""

import argparse
import json
import math
import re
import shutil
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from generar_pdf_noaa import (
    MESES_ES,
    actualizar_historial_json,
    generar_pdf,
    parse_noaa_txt,
)

BASE_DIR = Path(__file__).resolve().parent
TZ_ARGENTINA = timezone(timedelta(hours=-3))

COMPASS_16 = [
    "N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE",
    "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"
]

MONTH_ABBR_EN = [
    "", "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"
]

COL_NAMES_DOWNLD = [
    "Fecha", "Hora", "Temp Ext (°C)", "Temp Máx", "Temp Mín", "Humedad Ext (%)", "Punto Rocío",
    "Vel Vent", "Dir Vent", "Ráfaga Vent", "Vel Máx", "Dir Máx", "Sens Term Wind",
    "Índice Calor", "THW", "THSW", "Presión (hPa)", "Lluvia (mm)", "Int Lluvia",
    "Rad Solar", "Energía Solar", "Rad Solar Máx", "UV", "Dosis UV", "UV Máx",
    "Grados Día H", "Grados Día C", "Temp Int", "Humedad Int", "Punto Rocío Int", "Heat Int",
    "EMC Int", "Densidad Aire Int", "ET", "Muestras Vent", "Tx Vent", "Recepción ISS", "Intervalo Arc"
]

NUM_RE = re.compile(r"[-+]?\d+(?:[.,]\d+)?")


def load_config():
    cfg_path = BASE_DIR / "station_config.json"
    with open(cfg_path, "r", encoding="utf-8") as f:
        return json.load(f)


def parse_float(val):
    """Convierte cadenas Ecowitt (ej: '38.9', '-', '23.4 ℃', '1,04K') a float o None."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        if math.isnan(float(val)):
            return None
        return float(val)
    s = str(val).strip()
    if not s or s in ("-", "--", "---", "N/A", "null", "None", "nan"):
        return None
    # Soportar notación K (ej. 1.04K W/m²)
    mult = 1.0
    if s.upper().endswith("K") and any(ch.isdigit() for ch in s):
        mult = 1000.0
        s = s[:-1].strip()
    m = NUM_RE.search(s)
    if not m:
        return None
    try:
        return float(m.group(0).replace(",", ".")) * mult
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


def calc_dew_point(temp_c, hum):
    if temp_c is None or hum is None or hum <= 0:
        return None
    a, b = 17.27, 237.7
    try:
        alpha = ((a * temp_c) / (b + temp_c)) + math.log(max(min(hum, 100.0), 0.1) / 100.0)
        return round((b * alpha) / (a - alpha), 1)
    except (ValueError, ZeroDivisionError):
        return None


def calc_heat_index(temp_c, hum):
    if temp_c is None or hum is None:
        return None
    if temp_c < 26.7 or hum < 40:
        return round(temp_c, 1)
    tf = temp_c * 9.0 / 5.0 + 32.0
    r = max(min(hum, 100.0), 0.0)
    hi_f = (
        -42.379 + 2.04901523 * tf + 10.14333127 * r
        - 0.22475541 * tf * r - 0.00683783 * tf * tf
        - 0.05481717 * r * r + 0.00122874 * tf * tf * r
        + 0.00085282 * tf * r * r - 0.00000199 * tf * tf * r * r
    )
    return round((hi_f - 32.0) * 5.0 / 9.0, 1)


def calc_wind_chill(temp_c, wind_kmh):
    if temp_c is None or wind_kmh is None:
        return None
    if temp_c > 10.0 or wind_kmh <= 4.8:
        return round(temp_c, 1)
    wc = 13.12 + 0.6215 * temp_c - 11.37 * (wind_kmh ** 0.16) + 0.3965 * temp_c * (wind_kmh ** 0.16)
    return round(wc, 1)


def calc_et_makkink(temp_c, solar_wm2, bar_hpa, dt_minutes):
    """Estima evapotranspiración de referencia ET0 (mm) por método de Makkink a partir de radiación solar."""
    if temp_c is None or solar_wm2 is None or solar_wm2 <= 0 or dt_minutes <= 0:
        return 0.0
    p_kpa = (bar_hpa / 10.0) if (bar_hpa and bar_hpa > 500) else 96.0
    es = 0.6108 * math.exp((17.27 * temp_c) / (temp_c + 237.3))
    delta = (4098.0 * es) / ((temp_c + 237.3) ** 2)
    gamma = 0.000665 * p_kpa
    lam = 2.45  # MJ/kg
    rs_mj = solar_wm2 * (dt_minutes * 60.0) / 1_000_000.0
    et_mm = 0.61 * (delta / (delta + gamma)) * (rs_mj / lam)
    return max(0.0, et_mm)


def calc_sunrise_sunset(lat, lon, date_obj, tz_hours=-3.0):
    """Calcula hora de salida y puesta del sol (HH:MM) según algoritmo solar NOAA."""
    if lat is None or lon is None:
        return "--:--", "--:--"
    try:
        lat = float(lat)
        lon = float(lon)
        n = date_obj.timetuple().tm_yday
        lng_hour = lon / 15.0

        def calc_event(is_sunrise):
            t = n + ((6.0 - lng_hour) / 24.0) if is_sunrise else n + ((18.0 - lng_hour) / 24.0)
            m = (0.9856 * t) - 3.289
            l = (
                m + (1.916 * math.sin(math.radians(m)))
                + (0.020 * math.sin(math.radians(2 * m))) + 282.634
            ) % 360.0
            ra = math.degrees(math.atan(0.91764 * math.tan(math.radians(l)))) % 360.0
            l_quad = (math.floor(l / 90.0)) * 90.0
            ra_quad = (math.floor(ra / 90.0)) * 90.0
            ra = (ra + (l_quad - ra_quad)) / 15.0
            sin_dec = 0.39782 * math.sin(math.radians(l))
            cos_dec = math.cos(math.asin(sin_dec))
            cos_h = (math.cos(math.radians(90.833)) - (sin_dec * math.sin(math.radians(lat)))) / (
                cos_dec * math.cos(math.radians(lat))
            )
            if cos_h > 1 or cos_h < -1:
                return "--:--"
            h = 360.0 - math.degrees(math.acos(cos_h)) if is_sunrise else math.degrees(math.acos(cos_h))
            h = h / 15.0
            tt = h + ra - (0.06571 * t) - 6.622
            ut = (tt - lng_hour) % 24.0
            local_t = (ut + tz_hours) % 24.0
            hh = int(local_t)
            mm = int(round((local_t - hh) * 60))
            if mm == 60:
                hh = (hh + 1) % 24
                mm = 0
            return f"{hh:02d}:{mm:02d}"

        return calc_event(True), calc_event(False)
    except Exception:
        return "--:--", "--:--"


def http_json(url, data=None, headers=None, retries=3, timeout=25):
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, data=data, headers=headers or {})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception as e:
            if attempt < retries - 1:
                time.sleep(1.5 * (attempt + 1))
                continue
            raise e


def ecowitt_headers(cfg):
    return {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
        "Referer": cfg.get("ecowitt_url", f"https://www.ecowitt.net/home/share?authorize={cfg['authorize']}"),
        "authorize": cfg["authorize"],
        "Accept": "application/json, text/javascript, */*; q=0.01",
    }


def fetch_ecowitt_day_raw(cfg, date_str):
    """Descarga todos los registros (con paginación) de un día desde index/get_data."""
    url_get = "https://www.ecowitt.net/index/get_data"
    headers = ecowitt_headers(cfg)
    all_items = []
    seen_times = set()
    page = 1
    max_pages = 20

    while page <= max_pages:
        payload = urllib.parse.urlencode({
            "device_id": cfg["device_id"],
            "authorize": cfg["authorize"],
            "is_list": "1",
            "mode": "0",
            "sdate": f"{date_str} 00:00",
            "edate": f"{date_str} 23:59",
            "page": str(page),
        }).encode("utf-8")

        res = http_json(url_get, data=payload, headers=headers, retries=3, timeout=25)
        if str(res.get("errcode")) != "0":
            if page == 1:
                raise RuntimeError(f"Ecowitt get_data ({date_str}) error: {res.get('errmsg', res)}")
            break

        batch = res.get("list") or []
        if not batch:
            break

        new_count = 0
        for it in batch:
            ct = (it.get("create_time") or "").strip()
            if not ct or ct in seen_times:
                continue
            seen_times.add(ct)
            all_items.append(it)
            new_count += 1

        if new_count == 0 or len(batch) < 20:
            break

        # Si el API reporta total/last_page, respetarlo
        page_count = res.get("page_count") or res.get("total_page") or res.get("last_page")
        if page_count is not None:
            try:
                if page >= int(page_count):
                    break
            except (TypeError, ValueError):
                pass
        page += 1

    # Orden cronológico ascendente
    all_items.sort(key=lambda x: x.get("create_time", ""))
    return all_items


def fetch_ecowitt_device_info(cfg):
    """Consulta metadatos básicos del dispositivo desde index/get_device_list."""
    url = f"https://www.ecowitt.net/index/get_device_list?authorize={urllib.parse.quote(cfg['authorize'])}"
    try:
        res = http_json(url, headers=ecowitt_headers(cfg), retries=2, timeout=15)
        if str(res.get("errcode")) == "0" and res.get("list"):
            for it in res["list"]:
                if str(it.get("share_id")) == str(cfg.get("share_id")):
                    return it
    except Exception as e:
        print(f"[Aviso] No se pudo consultar get_device_list: {e}")
    return None


def export_ecowitt_raw_day(raw_items, prefix="ecowitt_diario"):
    """Guarda el último día en el formato estándar de doble encabezado de Ecowitt (CSV/XLSX/XLS)."""
    if not raw_items:
        return
    header_row_0 = [
        "Time", "Outdoor", "", "", "", "", "Solar and UVI", "",
        "Rainfall", "", "", "", "", "", "", "", "Wind", "", "", "", "Pressure", ""
    ]
    header_row_1 = [
        "Time", "Temperature(℃)", "Feels Like(℃)", "Dew Point(℃)", "Humidity(%)", "VPD(kPa)",
        "Solar(W/m²)", "UVI", "Rain Rate(mm/hr)", "Daily(mm)", "Event(mm)", "Hourly(mm)",
        "24 Hours(mm)", "Weekly(mm)", "Monthly(mm)", "Yearly(mm)", "Wind Speed(km/h)",
        "Wind Gust(km/h)", "Wind Direction(º)", "10-minute Average Wind Direction(º)",
        "Relative(hPa)", "Absolute(hPa)"
    ]
    rows = [header_row_0, header_row_1]
    for it in raw_items:
        rows.append([
            it.get("create_time", ""),
            it.get("tempf", "-"),
            it.get("sendible_temp", "-"),
            it.get("drew_temp", "-"),
            it.get("humidity", "-"),
            it.get("vpd", "-"),
            it.get("solarradiation", "-"),
            it.get("uv", "-"),
            it.get("rainratein", "-"),
            it.get("dailyrainin", "-"),
            it.get("eventrainin", "-"),
            it.get("hourlyrainin", "-"),
            it.get("last24hrainin", "-"),
            it.get("weeklyrainin", "-"),
            it.get("monthlyrainin", "-"),
            it.get("yearlyrainin", "-"),
            it.get("windspeedmph", "-"),
            it.get("windgustmph", "-"),
            it.get("winddir", "-"),
            it.get("winddir_avg10m", "-"),
            it.get("baromrelin", "-"),
            it.get("baromabsin", "-"),
        ])

    df = pd.DataFrame(rows)
    csv_path = BASE_DIR / f"{prefix}.csv"
    xlsx_path = BASE_DIR / f"{prefix}.xlsx"
    xls_path = BASE_DIR / f"{prefix}.xls"

    df.to_csv(csv_path, index=False, header=False, encoding="utf-8-sig")
    df.to_excel(xlsx_path, index=False, header=False)
    shutil.copyfile(xlsx_path, xls_path)


def normalize_raw_item(it, prev_same_day_rain=None, prev_dt=None):
    """Convierte una fila cruda de Ecowitt index/get_data al esquema unificado."""
    ct = (it.get("create_time") or "").strip()
    dt = None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            dt = datetime.strptime(ct, fmt).replace(tzinfo=TZ_ARGENTINA)
            break
        except ValueError:
            continue
    if dt is None:
        return None

    temp_out = parse_float(it.get("tempf"))
    hum_out = parse_float(it.get("humidity"))
    dew_point = parse_float(it.get("drew_temp"))
    feels_like = parse_float(it.get("sendible_temp"))
    solar = parse_float(it.get("solarradiation"))
    uv = parse_float(it.get("uv"))
    rain_rate = parse_float(it.get("rainratein"))
    daily_rain = parse_float(it.get("dailyrainin"))
    event_rain = parse_float(it.get("eventrainin"))
    hourly_rain = parse_float(it.get("hourlyrainin"))
    weekly_rain = parse_float(it.get("weeklyrainin"))
    monthly_rain = parse_float(it.get("monthlyrainin"))
    yearly_rain = parse_float(it.get("yearlyrainin"))
    wind_speed = parse_float(it.get("windspeedmph"))
    wind_gust = parse_float(it.get("windgustmph"))
    wind_deg = parse_float(it.get("winddir"))
    bar_rel = parse_float(it.get("baromrelin"))
    bar_abs = parse_float(it.get("baromabsin"))
    bar = bar_rel if bar_rel is not None else bar_abs

    if dew_point is None and temp_out is not None and hum_out is not None:
        dew_point = calc_dew_point(temp_out, hum_out)

    heat_index = feels_like if feels_like is not None else calc_heat_index(temp_out, hum_out)
    wind_chill = calc_wind_chill(temp_out, wind_speed)

    # Intervalo en minutos
    arch_int = 5
    if prev_dt is not None:
        diff_min = (dt - prev_dt).total_seconds() / 60.0
        if 1 <= diff_min <= 120:
            arch_int = int(round(diff_min))

    # Lluvia del intervalo calculada a partir del acumulado diario de Ecowitt
    rain_mm = 0.0
    if daily_rain is not None:
        if prev_same_day_rain is None:
            rain_mm = 0.0
        elif daily_rain >= prev_same_day_rain:
            rain_mm = daily_rain - prev_same_day_rain
        else:
            rain_mm = daily_rain
    elif rain_rate is not None and rain_rate > 0:
        rain_mm = rain_rate * (arch_int / 60.0)

    et_mm = calc_et_makkink(temp_out, solar, bar, arch_int)
    solar_energy = (solar * arch_int * 60.0 / 41840.0) if (solar is not None and solar >= 0) else None  # Langleys

    return {
        "ts": int(dt.timestamp()),
        "dt_iso": dt.strftime("%Y-%m-%d %H:%M"),
        "date_iso": dt.strftime("%Y-%m-%d"),
        "date_str": dt.strftime("%d/%m/%y"),
        "time_str": dt.strftime("%H:%M"),
        "arch_int": arch_int,
        "temp_out": round(temp_out, 1) if temp_out is not None else None,
        "temp_hi": round(temp_out, 1) if temp_out is not None else None,
        "temp_lo": round(temp_out, 1) if temp_out is not None else None,
        "hum_out": round(hum_out, 0) if hum_out is not None else None,
        "hum_hi": round(hum_out, 0) if hum_out is not None else None,
        "hum_lo": round(hum_out, 0) if hum_out is not None else None,
        "dew_point": round(dew_point, 1) if dew_point is not None else None,
        "wind_speed": round(wind_speed, 1) if wind_speed is not None else None,
        "wind_hi": round(wind_gust, 1) if wind_gust is not None else (round(wind_speed, 1) if wind_speed is not None else None),
        "wind_dir_deg": int(round(wind_deg)) if wind_deg is not None else None,
        "wind_dir": deg_to_compass(wind_deg) if wind_deg is not None else "---",
        "wind_hi_dir": deg_to_compass(wind_deg) if wind_deg is not None else "---",
        "wind_chill": round(wind_chill, 1) if wind_chill is not None else None,
        "heat_index": round(heat_index, 1) if heat_index is not None else None,
        "thw_index": round(heat_index, 1) if heat_index is not None else None,
        "thsw_index": round(heat_index, 1) if heat_index is not None else None,
        "bar": round(bar, 1) if bar is not None else None,
        "bar_abs": round(bar_abs, 1) if bar_abs is not None else None,
        "rain_mm": round(rain_mm, 2),
        "rain_rate_mm": round(rain_rate, 1) if rain_rate is not None else 0.0,
        "rain_daily_cum": round(daily_rain, 1) if daily_rain is not None else None,
        "rain_event_cum": round(event_rain, 1) if event_rain is not None else None,
        "rain_hourly_cum": round(hourly_rain, 1) if hourly_rain is not None else None,
        "rain_weekly_cum": round(weekly_rain, 1) if weekly_rain is not None else None,
        "rain_monthly_cum": round(monthly_rain, 1) if monthly_rain is not None else None,
        "rain_yearly_cum": round(yearly_rain, 1) if yearly_rain is not None else None,
        "solar_rad": round(solar, 0) if solar is not None else None,
        "solar_rad_hi": round(solar, 0) if solar is not None else None,
        "solar_energy": round(solar_energy, 2) if solar_energy is not None else None,
        "uv": round(uv, 1) if uv is not None else None,
        "uv_dose": None,
        "uv_hi": round(uv, 1) if uv is not None else None,
        "et_mm": round(et_mm, 3),
        "temp_in": None,
        "hum_in": None,
        "dew_in": None,
        "heat_in": None,
        "wind_samples": None,
        "reception": None,
    }


def normalize_day_records(raw_items):
    """Normaliza la lista cronológica de un día calculando deltas de lluvia."""
    records = []
    prev_rain = None
    prev_dt = None
    for it in raw_items:
        rec = normalize_raw_item(it, prev_same_day_rain=prev_rain, prev_dt=prev_dt)
        if rec is None:
            continue
        if rec["rain_daily_cum"] is not None:
            prev_rain = rec["rain_daily_cum"]
        prev_dt = datetime.fromtimestamp(rec["ts"], tz=TZ_ARGENTINA)
        records.append(rec)
    return records


def summarize_day(date_iso, recs):
    """Genera el resumen diario compatible con datos_diarios.json / NOAAMO.TXT."""
    if not recs:
        return None
    temps = [r["temp_out"] for r in recs if r.get("temp_out") is not None]
    if not temps:
        return None

    max_t, min_t = -999.0, 999.0
    max_t_time, min_t_time = "--", "--"
    heat_dd, cool_dd = 0.0, 0.0

    for r in recs:
        tm = r.get("temp_out")
        dt_frac = (r.get("arch_int") or 5) / 1440.0
        if tm is not None:
            if tm > max_t:
                max_t, max_t_time = tm, r["time_str"]
            if tm < min_t:
                min_t, min_t_time = tm, r["time_str"]
            if tm < 18.3:
                heat_dd += (18.3 - tm) * dt_frac
            elif tm > 18.3:
                cool_dd += (tm - 18.3) * dt_frac

    hums = [r["hum_out"] for r in recs if r.get("hum_out") is not None]
    bars = [r["bar"] for r in recs if r.get("bar") is not None]

    # Preferir máximo acumulado diario reportado por Ecowitt para evitar doble conteo
    daily_cums = [r["rain_daily_cum"] for r in recs if r.get("rain_daily_cum") is not None]
    if daily_cums:
        rain_total = max(daily_cums)
    else:
        rain_total = sum((r.get("rain_mm") or 0.0) for r in recs)

    rain_rate_max = max(((r.get("rain_rate_mm") or 0.0) for r in recs), default=0.0)
    solar_vals = [r["solar_rad"] for r in recs if r.get("solar_rad") is not None]
    et_total = sum((r.get("et_mm") or 0.0) for r in recs)

    winds = [r["wind_speed"] for r in recs if r.get("wind_speed") is not None]
    gust_max = -1.0
    gust_time = "--"
    for r in recs:
        g = r.get("wind_hi") if r.get("wind_hi") is not None else r.get("wind_speed")
        if g is not None and g > gust_max:
            gust_max = g
            gust_time = r["time_str"]

    dom_dir = dominant_direction([(r.get("wind_dir_deg"), r.get("wind_speed")) for r in recs])

    return {
        "fecha": date_iso,
        "temp_media": round(sum(temps) / len(temps), 1),
        "temp_max": round(max_t, 1) if max_t > -900 else None,
        "hora_max": max_t_time,
        "temp_min": round(min_t, 1) if min_t < 900 else None,
        "hora_min": min_t_time,
        "hum_media": round(sum(hums) / len(hums), 1) if hums else None,
        "hum_max": round(max(hums), 1) if hums else None,
        "hum_min": round(min(hums), 1) if hums else None,
        "presion_med": round(sum(bars) / len(bars), 1) if bars else None,
        "lluvia_mm": round(rain_total, 1),
        "lluvia_max_intensidad": round(rain_rate_max, 1),
        "rad_solar_max": round(max(solar_vals), 0) if solar_vals else None,
        "et_mm": round(et_total, 2),
        "viento_med": round(sum(winds) / len(winds), 1) if winds else 0.0,
        "rafaga_max": round(gust_max, 1) if gust_max >= 0 else 0.0,
        "hora_rafaga": gust_time,
        "dir_dom": dom_dir,
        "grados_calor": round(heat_dd, 1),
        "grados_frio": round(cool_dd, 1),
        "registros": len(recs),
    }


def fmt_num(val, fmt_spec, default="---"):
    if val is None:
        return default
    try:
        return format(float(val), fmt_spec)
    except (TypeError, ValueError):
        return default


def resample_to_interval(records, interval_min=30):
    """Agrupa registros de 5 min en bloques de 30 min para gráficos/reportes downldXX legibles."""
    if not records:
        return []
    buckets = {}
    for r in records:
        ts = r["ts"]
        b_ts = (ts // (interval_min * 60)) * (interval_min * 60)
        buckets.setdefault(b_ts, []).append(r)

    out = []
    for b_ts in sorted(buckets.keys()):
        grp = buckets[b_ts]
        dt = datetime.fromtimestamp(b_ts, tz=TZ_ARGENTINA)

        def avg(key):
            vals = [x[key] for x in grp if x.get(key) is not None]
            return (sum(vals) / len(vals)) if vals else None

        def mx(key):
            vals = [x[key] for x in grp if x.get(key) is not None]
            return max(vals) if vals else None

        def mn(key):
            vals = [x[key] for x in grp if x.get(key) is not None]
            return min(vals) if vals else None

        last_r = grp[-1]
        w_dir = dominant_direction([(x.get("wind_dir_deg"), x.get("wind_speed")) for x in grp])
        g_row = max(
            (x for x in grp if x.get("wind_hi") is not None),
            key=lambda x: x["wind_hi"],
            default=last_r,
        )
        t_avg = avg("temp_out")
        h_avg = avg("hum_out")
        w_avg = avg("wind_speed")
        out.append({
            "ts": b_ts,
            "dt_iso": dt.strftime("%Y-%m-%d %H:%M"),
            "date_iso": dt.strftime("%Y-%m-%d"),
            "date_str": dt.strftime("%d/%m/%y"),
            "time_str": dt.strftime("%H:%M"),
            "arch_int": interval_min,
            "temp_out": round(t_avg, 1) if t_avg is not None else None,
            "temp_hi": round(mx("temp_out"), 1) if mx("temp_out") is not None else None,
            "temp_lo": round(mn("temp_out"), 1) if mn("temp_out") is not None else None,
            "hum_out": round(h_avg, 0) if h_avg is not None else None,
            "dew_point": round(avg("dew_point"), 1) if avg("dew_point") is not None else None,
            "wind_speed": round(w_avg, 1) if w_avg is not None else None,
            "wind_hi": round(mx("wind_hi"), 1) if mx("wind_hi") is not None else None,
            "wind_dir": w_dir,
            "wind_hi_dir": g_row.get("wind_hi_dir") or w_dir,
            "wind_chill": round(calc_wind_chill(t_avg, w_avg), 1) if (t_avg is not None and w_avg is not None) else None,
            "heat_index": round(avg("heat_index"), 1) if avg("heat_index") is not None else None,
            "thw_index": round(avg("thw_index"), 1) if avg("thw_index") is not None else None,
            "thsw_index": round(avg("thsw_index"), 1) if avg("thsw_index") is not None else None,
            "bar": round(avg("bar"), 1) if avg("bar") is not None else None,
            "rain_mm": round(sum((x.get("rain_mm") or 0.0) for x in grp), 2),
            "rain_rate_mm": round(mx("rain_rate_mm") or 0.0, 1),
            "solar_rad": round(avg("solar_rad"), 0) if avg("solar_rad") is not None else None,
            "solar_rad_hi": round(mx("solar_rad"), 0) if mx("solar_rad") is not None else None,
            "solar_energy": round(sum((x.get("solar_energy") or 0.0) for x in grp if x.get("solar_energy") is not None), 2),
            "uv": round(avg("uv"), 1) if avg("uv") is not None else None,
            "uv_dose": None,
            "uv_hi": round(mx("uv"), 1) if mx("uv") is not None else None,
            "et_mm": round(sum((x.get("et_mm") or 0.0) for x in grp), 3),
            "temp_in": None,
            "hum_in": None,
            "dew_in": None,
            "heat_in": None,
            "wind_samples": None,
            "reception": None,
        })
    return out


def style_and_save_xlsx(df, xlsx_path, title_text):
    header_fill = PatternFill(start_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10)
    zebra_fill = PatternFill(start_color="F2F7FA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9")
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Datos Meteorológicos"
    last_col_letter = get_column_letter(len(df.columns))
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = title_text
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F4E78")

    for col_idx, col_name in enumerate(df.columns, 1):
        cell = ws.cell(row=3, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, row in df.iterrows():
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
                    cell.number_format = "0.00" if ("." in val_str and len(val_str.split(".")[1]) >= 2) else ("0.0" if "." in val_str else "0")
                except (ValueError, TypeError):
                    cell.value = val_str
            cell.font = data_font
            if fill.fill_type:
                cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width = 13
    ws.freeze_panes = "A4"
    wb.save(xlsx_path)


def export_downld(records, txt_path, csv_path, xlsx_path, station_title, report_label):
    """Genera downldXX.txt (formato compatible Davis/buenaventura), .csv y .xlsx."""
    hdr1 = "                 Temp.  Temp.  Temp.  Hum.   Pto.   Vel.   Dir.   Rec.  Vel.  Dir.  Sens.   Ind.   Ind.  Indice                  Int.    Rad. Energía  Max.Rad. Grad.D. Grad.D.  Temp.  Hum.  Rocío  In.Cal.  EMC     Dens.           Muest   Tx   Recep.  Int."
    hdr2 = "  Date    Time    Ext.   Máx.   Mín.  Ext.  Rocío Viento Viento Viento  Máx.  Max.  Term.  Calor   THW    THSW    Bar   Lluvia  Lluvia  Solar   Solar    Solar   Calor    Frío    Int.  Int.   Int.   Int.    Int.  Int.Aire   ET    Viento Viento   ISS   Arc."
    sep = "-" * 257

    txt_lines = [hdr1, hdr2, sep]
    rows_table = []

    for r in records:
        t_out = fmt_num(r.get("temp_out"), ".1f")
        t_hi = fmt_num(r.get("temp_hi"), ".1f")
        t_lo = fmt_num(r.get("temp_lo"), ".1f")
        hum = fmt_num(r.get("hum_out"), ".0f")
        dew = fmt_num(r.get("dew_point"), ".1f")
        wspd = fmt_num(r.get("wind_speed"), ".1f")
        wdir = r.get("wind_dir") or "---"
        arch_hr = (r.get("arch_int") or 30) / 60.0
        wrun = fmt_num((r.get("wind_speed") or 0.0) * arch_hr, ".2f") if r.get("wind_speed") is not None else "---"
        whi = fmt_num(r.get("wind_hi"), ".1f")
        whdir = r.get("wind_hi_dir") or "---"
        wchill = fmt_num(r.get("wind_chill"), ".1f")
        heat = fmt_num(r.get("heat_index"), ".1f")
        thw = fmt_num(r.get("thw_index") if r.get("thw_index") is not None else r.get("heat_index"), ".1f")
        thsw = fmt_num(r.get("thsw_index") if r.get("thsw_index") is not None else r.get("heat_index"), ".1f")
        bar = fmt_num(r.get("bar"), ".1f")
        rain = fmt_num(r.get("rain_mm") or 0.0, ".2f")
        rrate = fmt_num(r.get("rain_rate_mm") or 0.0, ".1f")
        sol = fmt_num(r.get("solar_rad"), ".0f")
        sol_e = fmt_num(r.get("solar_energy"), ".2f")
        sol_hi = fmt_num(r.get("solar_rad_hi"), ".0f")
        uv = fmt_num(r.get("uv"), ".1f")
        uv_d = fmt_num(r.get("uv_dose"), ".2f")
        uv_hi = fmt_num(r.get("uv_hi"), ".1f")
        tm = r.get("temp_out")
        dt_frac = (r.get("arch_int") or 30) / 1440.0
        hdd = fmt_num((18.3 - tm) * dt_frac if (tm is not None and tm < 18.3) else 0.0, ".3f")
        cdd = fmt_num((tm - 18.3) * dt_frac if (tm is not None and tm > 18.3) else 0.0, ".3f")
        tin = "---"
        hin = "---"
        din = "---"
        heatin = "---"
        emc = "---"
        adens = "---"
        et = fmt_num(r.get("et_mm") or 0.0, ".2f")
        wsamp = "---"
        txid = "1"
        recp = "---"
        aint = str(r.get("arch_int") or 30)

        line = (
            f"{r['date_str']:<8s} {r['time_str']:>6s}  "
            f"{t_out:>5s}  {t_hi:>5s}  {t_lo:>5s}  {hum:>4s}  {dew:>5s}  "
            f"{wspd:>5s}  {wdir:>5s}  {wrun:>5s}  {whi:>5s}  {whdir:>4s}  "
            f"{wchill:>5s}  {heat:>5s}  {thw:>5s}  {thsw:>5s}  {bar:>6s}  "
            f"{rain:>5s}  {rrate:>5s}  {sol:>5s}  {sol_e:>7s}  {sol_hi:>6s}  "
            f"{hdd:>6s}  {cdd:>6s}  {tin:>5s}  {hin:>4s}  {din:>5s}  {heatin:>5s}  "
            f"{emc:>5s}  {adens:>7s}  {et:>6s}  {wsamp:>5s}  {txid:>3s}  {recp:>5s}  {aint:>3s}"
        )
        txt_lines.append(line)

        rows_table.append([
            r["date_str"], r["time_str"], t_out, t_hi, t_lo, hum, dew,
            wspd, wdir, wrun, whi, whdir, wchill,
            heat, thw, thsw, bar, rain, rrate,
            sol, sol_e, sol_hi, uv, uv_d, uv_hi,
            hdd, cdd, tin, hin, din, heatin,
            emc, adens, et, wsamp, txid, recp, aint
        ])

    with open(txt_path, "w", encoding="latin-1", errors="replace") as f:
        f.write("\n".join(txt_lines) + "\n")

    df = pd.DataFrame(rows_table, columns=COL_NAMES_DOWNLD)
    df.to_csv(csv_path, index=False, na_rep="", encoding="utf-8-sig")
    style_and_save_xlsx(df, xlsx_path, f"Estación Meteorológica {station_title} - Reporte {report_label}")


def format_dms(deg_val, is_lat=True):
    if deg_val is None:
        return "PENDIENTE"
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
    name = (cfg.get("short_name") or cfg["name"]).upper()[:18]
    city = (cfg.get("city") or "ANTA").upper()[:18]
    state = (cfg.get("province") or "SALTA").upper()[:18]
    elev_val = cfg.get("elevation_m")
    elev_str = f"{int(round(elev_val)):4d} m" if elev_val is not None else "  -- m"
    lat_str = format_dms(cfg.get("latitude"), True)
    lon_str = format_dms(cfg.get("longitude"), False)

    lines = [
        f"                   MONTHLY CLIMATOLOGICAL SUMMARY for {mon_abbr}. {year}",
        "",
        f"NAME: {name}   CITY: {city}   STATE: {state}",
        f"ELEV:  {elev_str}  LAT: {lat_str}  LONG: {lon_str}",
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
        wh = d.get("rafaga_max") or 0.0
        wh_t = d.get("hora_rafaga") or "--"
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

    lines.append("------------------------------------------------------------------------------------")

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
    name = (cfg.get("short_name") or cfg["name"]).upper()[:18]
    city = (cfg.get("city") or "ANTA").upper()[:18]
    state = (cfg.get("province") or "SALTA").upper()[:18]
    elev_val = cfg.get("elevation_m")
    elev_str = f"{int(round(elev_val)):4d} m" if elev_val is not None else "  -- m"
    lat_str = format_dms(cfg.get("latitude"), True)
    lon_str = format_dms(cfg.get("longitude"), False)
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
        f"ELEV:  {elev_str}  LAT: {lat_str}  LONG: {lon_str}",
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
        wh_d = max(ds, key=lambda d: d.get("rafaga_max") or 0.0)
        wh_val = wh_d.get("rafaga_max") or 0.0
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


def save_daily_files(daily_map, cfg):
    days_sorted = sorted(daily_map.values(), key=lambda x: x["fecha"])
    with open(BASE_DIR / "datos_diarios.json", "w", encoding="utf-8") as f:
        json.dump(days_sorted, f, indent=2, ensure_ascii=False)

    cols = [
        "fecha", "temp_media", "temp_max", "hora_max", "temp_min", "hora_min",
        "hum_media", "hum_max", "hum_min", "presion_med", "lluvia_mm",
        "lluvia_max_intensidad", "rad_solar_max", "et_mm", "viento_med",
        "rafaga_max", "hora_rafaga", "dir_dom", "grados_calor", "grados_frio", "registros"
    ]
    df = pd.DataFrame(days_sorted, columns=cols)
    df.to_csv(BASE_DIR / "datos_diarios.csv", index=False, encoding="utf-8-sig")
    style_and_save_xlsx(
        df,
        BASE_DIR / "datos_diarios.xlsx",
        f"Historial Diario Acumulado - {cfg['name']} ({cfg.get('organization', 'Olmedo Agropecuaria S.A.')})"
    )
    return days_sorted


def compute_bar_trend(archive_records, latest_rec):
    if not latest_rec or latest_rec.get("bar") is None:
        return "Estable"
    target_ts = latest_rec["ts"] - 3 * 3600
    candidates = [r for r in archive_records if r.get("bar") is not None and abs(r["ts"] - target_ts) <= 2400]
    if not candidates:
        return "Estable"
    old = min(candidates, key=lambda r: abs(r["ts"] - target_ts))
    delta = latest_rec["bar"] - old["bar"]
    if delta >= 2.0:
        return "Subiendo rápidamente"
    if delta >= 0.7:
        return "Subiendo lentamente"
    if delta <= -2.0:
        return "Bajando rápidamente"
    if delta <= -0.7:
        return "Bajando lentamente"
    return "Estable"


def build_current_json(archive_records, daily_map, cfg, now_local):
    if not archive_records:
        return None
    latest = max(archive_records, key=lambda r: r["ts"])

    # Buscar último valor válido por sensor (útil cuando una estación omite exteriores en la última fila)
    def last_valid(field):
        for r in reversed(archive_records):
            if r.get(field) is not None:
                return r[field]
        return None

    today_iso = now_local.strftime("%Y-%m-%d")
    cur_ym = now_local.strftime("%Y-%m")
    cur_yr = now_local.strftime("%Y")

    days_list = list(daily_map.values())
    today_recs = [r for r in archive_records if r["date_iso"] == today_iso]
    today_sum = daily_map.get(today_iso)
    month_days = [d for d in days_list if d["fecha"].startswith(cur_ym)]
    year_days = [d for d in days_list if d["fecha"].startswith(cur_yr)]

    temp_out = last_valid("temp_out")
    hum_out = last_valid("hum_out")
    dew_point = last_valid("dew_point")
    heat_index = last_valid("heat_index")
    wind_chill = last_valid("wind_chill")
    wind_speed = last_valid("wind_speed")
    wind_gust = last_valid("wind_hi")
    wind_deg = last_valid("wind_dir_deg")
    wind_dir = deg_to_compass(wind_deg) if wind_deg is not None else "---"
    bar = last_valid("bar")
    bar_abs = last_valid("bar_abs")
    solar_rad = last_valid("solar_rad")
    uv = last_valid("uv")
    rain_rate = last_valid("rain_rate_mm") or 0.0
    rain_day = last_valid("rain_daily_cum")
    if rain_day is None:
        rain_day = today_sum["lluvia_mm"] if today_sum else 0.0
    rain_storm = last_valid("rain_event_cum")
    if rain_storm is None:
        rain_storm = rain_day
    rain_month = last_valid("rain_monthly_cum")
    if rain_month is None:
        rain_month = sum((d.get("lluvia_mm") or 0.0) for d in month_days)
    rain_year = last_valid("rain_yearly_cum")
    if rain_year is None:
        rain_year = sum((d.get("lluvia_mm") or 0.0) for d in year_days)

    # Alertas de calidad de sensor
    sensor_alerts = []
    if hum_out is not None and hum_out <= 2 and (temp_out or 0) >= 20:
        sensor_alerts.append(
            f"Sensor de humedad reportando valor anómalo ({int(hum_out)}%). Revisar sonda exterior (afecta Sensación Térmica y Punto de Rocío)."
        )
    if latest.get("temp_out") is None and latest.get("bar") is not None:
        sensor_alerts.append(
            "La última lectura de tabla solo registró presión barométrica; se muestran los últimos valores exteriores válidos."
        )

    # Extremos diarios
    d_tmax = today_sum["temp_max"] if today_sum else temp_out
    d_tmax_t = today_sum["hora_max"] if today_sum else latest["time_str"]
    d_tmin = today_sum["temp_min"] if today_sum else temp_out
    d_tmin_t = today_sum["hora_min"] if today_sum else latest["time_str"]

    m_tmax = max((d["temp_max"] for d in month_days if d.get("temp_max") is not None), default=d_tmax)
    m_tmin = min((d["temp_min"] for d in month_days if d.get("temp_min") is not None), default=d_tmin)
    y_tmax = max((d["temp_max"] for d in year_days if d.get("temp_max") is not None), default=m_tmax)
    y_tmin = min((d["temp_min"] for d in year_days if d.get("temp_min") is not None), default=m_tmin)

    # Humedad diaria / mensual / anual
    d_hmax, d_hmin, d_hmax_t, d_hmin_t = hum_out, hum_out, "--", "--"
    hrs = [r for r in today_recs if r.get("hum_out") is not None]
    if hrs:
        hi_h = max(hrs, key=lambda r: r["hum_out"])
        lo_h = min(hrs, key=lambda r: r["hum_out"])
        d_hmax, d_hmax_t = hi_h["hum_out"], hi_h["time_str"]
        d_hmin, d_hmin_t = lo_h["hum_out"], lo_h["time_str"]
    m_hmax = max((d["hum_max"] for d in month_days if d.get("hum_max") is not None), default=d_hmax)
    m_hmin = min((d["hum_min"] for d in month_days if d.get("hum_min") is not None), default=d_hmin)
    y_hmax = max((d["hum_max"] for d in year_days if d.get("hum_max") is not None), default=m_hmax)
    y_hmin = min((d["hum_min"] for d in year_days if d.get("hum_min") is not None), default=m_hmin)

    # Presión diaria / mensual
    d_bmax, d_bmin, d_bmax_t, d_bmin_t = bar, bar, "--", "--"
    brs = [r for r in today_recs if r.get("bar") is not None]
    if brs:
        bhi = max(brs, key=lambda r: r["bar"])
        blo = min(brs, key=lambda r: r["bar"])
        d_bmax, d_bmax_t = bhi["bar"], bhi["time_str"]
        d_bmin, d_bmin_t = blo["bar"], blo["time_str"]
    m_bars = [d["presion_med"] for d in month_days if d.get("presion_med") is not None]
    m_bmax = round(max(m_bars + ([d_bmax] if d_bmax is not None else [])), 1) if (m_bars or d_bmax is not None) else None
    m_bmin = round(min(m_bars + ([d_bmin] if d_bmin is not None else [])), 1) if (m_bars or d_bmin is not None) else None

    # Viento máximo diario / mensual / anual
    d_wmax = today_sum["rafaga_max"] if today_sum else (wind_gust or 0.0)
    m_wmax = max((d["rafaga_max"] for d in month_days if d.get("rafaga_max") is not None), default=d_wmax)
    y_wmax = max((d["rafaga_max"] for d in year_days if d.get("rafaga_max") is not None), default=m_wmax)

    # ET estimada
    et_day = today_sum.get("et_mm") if today_sum else 0.0
    et_month = round(sum((d.get("et_mm") or 0.0) for d in month_days), 1)

    # Viento medio últimos 10 min
    ten_min_ago = latest["ts"] - 600
    w_10m = [r["wind_speed"] for r in archive_records if r["ts"] >= ten_min_ago and r.get("wind_speed") is not None]
    w_gust_10m = [r["wind_hi"] for r in archive_records if r["ts"] >= ten_min_ago and r.get("wind_hi") is not None]

    sunrise, sunset = calc_sunrise_sunset(cfg.get("latitude"), cfg.get("longitude"), now_local.date(), -3.0)
    dt_latest = datetime.fromtimestamp(latest["ts"], tz=TZ_ARGENTINA)

    return {
        "ts": latest["ts"],
        "station_date": dt_latest.strftime("%d/%m/%Y"),
        "station_time": dt_latest.strftime("%H:%M"),
        "source": "ecowitt_share",
        "share_id": cfg.get("share_id"),
        "temp_out": temp_out,
        "hum_out": hum_out,
        "dew_point": dew_point,
        "heat_index": heat_index,
        "wind_chill": wind_chill,
        "thw_index": heat_index,
        "thsw_index": heat_index,
        "temp_in": None,
        "hum_in": None,
        "wind_speed": round(wind_speed, 1) if wind_speed is not None else 0.0,
        "wind_speed_10m": round(sum(w_10m) / len(w_10m), 1) if w_10m else (round(wind_speed, 1) if wind_speed is not None else 0.0),
        "wind_gust_10m": round(max(w_gust_10m), 1) if w_gust_10m else (round(wind_gust, 1) if wind_gust is not None else 0.0),
        "wind_deg": wind_deg,
        "wind_dir": wind_dir,
        "bar": bar,
        "bar_abs": bar_abs,
        "bar_trend": compute_bar_trend(archive_records, latest),
        "rain_day": round(rain_day or 0.0, 1),
        "rain_rate": round(rain_rate or 0.0, 1),
        "rain_storm": round(rain_storm or 0.0, 1),
        "rain_month": round(rain_month or 0.0, 1),
        "rain_year": round(rain_year or 0.0, 1),
        "et_day": round(et_day or 0.0, 2),
        "et_month": round(et_month or 0.0, 1),
        "et_estimated": True,
        "solar_rad": solar_rad,
        "uv": uv,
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
        "low_humidity": d_hmin,
        "low_hum_time": d_hmin_t,
        "hi_humidity": d_hmax,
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
        "sensor_alerts": sensor_alerts,
        "generated_at": now_local.strftime("%Y-%m-%d %H:%M:%S"),
    }


def generate_missing_monthly_pdfs(daily_map, cfg, now_local, include_current=False, force_all=False):
    cur_ym = (now_local.year, now_local.month)
    by_ym = {}
    for d in daily_map.values():
        y, m, _ = map(int, d["fecha"].split("-"))
        by_ym.setdefault((y, m), []).append(d)

    json_path = BASE_DIR / "informes.json"
    existing = set()
    if not force_all and json_path.exists():
        try:
            with open(json_path, "r", encoding="utf-8") as f:
                for it in json.load(f):
                    existing.add((int(it["anio"]), int(it["mes"])))
        except Exception:
            pass

    for (y, m), days_list in sorted(by_ym.items()):
        if not include_current and (y, m) == cur_ym:
            continue
        if (y, m) in existing and (y, m) != cur_ym:
            continue
        if not days_list:
            continue

        txt = build_noaamo_text(y, m, days_list, cfg)
        tmp_txt = BASE_DIR / f"_tmp_noaa_{y}_{m:02d}.txt"
        with open(tmp_txt, "w", encoding="latin-1", errors="replace") as f:
            f.write(txt)
        try:
            data = parse_noaa_txt(str(tmp_txt), cfg=cfg)
            pdf_filename = f"{y}_{m:02d}.pdf"
            generar_pdf(data, str(BASE_DIR / pdf_filename), cfg=cfg)
            actualizar_historial_json(str(json_path), data, pdf_filename)
        finally:
            if tmp_txt.exists():
                tmp_txt.unlink()


def load_json_if_exists(path, default):
    if path.exists():
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return default
    return default


def main():
    parser = argparse.ArgumentParser(description="Sincroniza una estación Ecowitt compartida.")
    parser.add_argument("--days", type=int, default=2, help="Días recientes a refrescar (default: 2)")
    parser.add_argument("--start", type=str, default=None, help="Fecha inicio YYYY-MM-DD (sobrescribe --days)")
    parser.add_argument("--end", type=str, default=None, help="Fecha fin YYYY-MM-DD (default: hoy)")
    parser.add_argument("--include-current-pdf", action="store_true", help="Generar también PDF del mes en curso")
    parser.add_argument("--generate-all-pdfs", action="store_true", help="Regenerar PDFs para todos los meses cerrados")
    args = parser.parse_args()

    cfg = load_config()
    now_local = datetime.now(TZ_ARGENTINA)

    print(f"=== Sincronizando {cfg['name']} (Ecowitt share_id={cfg.get('share_id')}) ===")
    dev_info = fetch_ecowitt_device_info(cfg)
    if dev_info:
        print(f"Estación verificada en Ecowitt: {dev_info.get('name')} (share_id={dev_info.get('share_id')})")

    if args.start:
        start_date = datetime.strptime(args.start, "%Y-%m-%d").date()
        end_date = datetime.strptime(args.end, "%Y-%m-%d").date() if args.end else now_local.date()
    else:
        end_date = now_local.date()
        start_date = end_date - timedelta(days=max(1, args.days) - 1)

    # Cargar caché y diarios existentes
    cache_path = BASE_DIR / "archive_cache.json"
    archive_map = {r["ts"]: r for r in load_json_if_exists(cache_path, []) if "ts" in r}
    daily_list_existing = load_json_if_exists(BASE_DIR / "datos_diarios.json", [])
    daily_map = {d["fecha"]: d for d in daily_list_existing if "fecha" in d}

    # Descargar día por día
    latest_raw_items = []
    cur_date = start_date
    total_days = (end_date - start_date).days + 1
    idx = 0
    while cur_date <= end_date:
        idx += 1
        d_str = cur_date.strftime("%Y-%m-%d")
        try:
            raw_items = fetch_ecowitt_day_raw(cfg, d_str)
            print(f"[{idx}/{total_days}] {d_str}: {len(raw_items)} registros")
            if raw_items:
                day_recs = normalize_day_records(raw_items)
                if cur_date == end_date or not latest_raw_items:
                    latest_raw_items = raw_items
                for r in day_recs:
                    archive_map[r["ts"]] = r
                day_sum = summarize_day(d_str, day_recs)
                if day_sum:
                    daily_map[d_str] = day_sum
        except Exception as e:
            print(f"[{idx}/{total_days}] [Aviso] {d_str}: {e}")
        cur_date += timedelta(days=1)

    if latest_raw_items:
        export_ecowitt_raw_day(latest_raw_items, prefix="ecowitt_diario")

    # Mantener caché móvil de los últimos 10 días
    cutoff_10d = int((now_local - timedelta(days=10)).timestamp())
    archive_records = sorted(
        (r for r in archive_map.values() if r["ts"] >= cutoff_10d),
        key=lambda x: x["ts"]
    )
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(archive_records, f, ensure_ascii=False)

    # Guardar diarios persistentes
    days_sorted = save_daily_files(daily_map, cfg)

    # Exportar downld02 (48h) y downld08 (8d) en pasos de 30 min para gráficos suaves y XLSX limpio
    cutoff_48h = int((now_local - timedelta(hours=48)).timestamp())
    cutoff_8d = int((now_local - timedelta(days=8)).timestamp())
    recs_48h = resample_to_interval([r for r in archive_records if r["ts"] >= cutoff_48h], interval_min=30)
    recs_8d = resample_to_interval([r for r in archive_records if r["ts"] >= cutoff_8d], interval_min=30)

    if recs_48h:
        export_downld(
            recs_48h,
            BASE_DIR / "downld02.txt",
            BASE_DIR / "downld02.csv",
            BASE_DIR / "downld02.xlsx",
            cfg["name"],
            "Últimas 48 Horas",
        )
    if recs_8d:
        export_downld(
            recs_8d,
            BASE_DIR / "downld08.txt",
            BASE_DIR / "downld08.csv",
            BASE_DIR / "downld08.xlsx",
            cfg["name"],
            "Últimos 8 Días",
        )

    # Generar NOAAMO.TXT y NOAAYR.TXT
    cur_ym_prefix = now_local.strftime("%Y-%m")
    month_days = [d for d in days_sorted if d["fecha"].startswith(cur_ym_prefix)]
    noaamo_txt = build_noaamo_text(now_local.year, now_local.month, month_days, cfg)
    with open(BASE_DIR / "NOAAMO.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(noaamo_txt)

    noaayr_txt = build_noaayr_text(now_local.year, days_sorted, cfg)
    with open(BASE_DIR / "NOAAYR.TXT", "w", encoding="latin-1", errors="replace") as f:
        f.write(noaayr_txt)

    # Generar current.json
    cur_json = build_current_json(archive_records, daily_map, cfg, now_local)
    if cur_json:
        with open(BASE_DIR / "current.json", "w", encoding="utf-8") as f:
            json.dump(cur_json, f, indent=2, ensure_ascii=False)
        print(f"[OK] current.json actualizado ({cur_json['station_date']} {cur_json['station_time']})")
        for alert in cur_json.get("sensor_alerts", []):
            print(f"[ALERTA SENSOR] {alert}")
    else:
        print("[Aviso] No se obtuvieron registros para generar current.json.")

    # Generar informes PDF mensuales
    generate_missing_monthly_pdfs(
        daily_map,
        cfg,
        now_local,
        include_current=args.include_current_pdf,
        force_all=args.generate_all_pdfs,
    )

    print(f"=== Finalizado: {cfg['name']} ({len(days_sorted)} días en historial) ===")


if __name__ == "__main__":
    main()
