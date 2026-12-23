#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
backfill_anio.py - Descarga histórica rápida (todo el año) desde Ecowitt (enlace compartido público).

Por defecto utiliza `mode=3` (resumen diario de Ecowitt, 1 sola consulta por año),
mapeando cada registro a su fecha correcta mediante `s_time` (UTC 00:00 -> YYYY-MM-DD),
calcula grados-día y ET0 estimada, actualiza `datos_diarios.json/.csv/.xlsx`,
luego ejecuta `actualizar_clima.py --days 3 --generate-all-pdfs` para obtener
resolución de 5 minutos en los últimos días y generar todos los informes mensuales PDF.

Uso:
  python backfill_anio.py --start 2026-01-01
  python backfill_anio.py --start 2026-01-01 --end 2026-12-22 --include-current-pdf
  python backfill_anio.py --start 2026-01-01 --detailed   # descarga día por día (lento, con horas exactas)
"""

import argparse
import json
import subprocess
import sys
import urllib.parse
from datetime import datetime, timedelta, timezone
from pathlib import Path

import actualizar_clima as ac

BASE_DIR = Path(__file__).resolve().parent
TZ_ARGENTINA = timezone(timedelta(hours=-3))


def fetch_yearly_daily_mode3(cfg, start_date_str, end_date_str):
    """Consulta `index/get_data` con mode=3 para obtener resúmenes diarios de todo el rango."""
    url_get = "https://www.ecowitt.net/index/get_data"
    headers = ac.ecowitt_headers(cfg)
    payload = urllib.parse.urlencode({
        "device_id": cfg["device_id"],
        "authorize": cfg["authorize"],
        "is_list": "1",
        "mode": "3",
        "sdate": f"{start_date_str} 00:00",
        "edate": f"{end_date_str} 23:59",
        "page": "1",
    }).encode("utf-8")

    res = ac.http_json(url_get, data=payload, headers=headers, retries=3, timeout=30)
    if str(res.get("errcode")) != "0":
        raise RuntimeError(f"Ecowitt mode=3 error: {res.get('errmsg', res)}")
    return res.get("list") or []


def mode3_item_to_daily(it, cfg, rain_override=None):
    """Convierte un registro diario `mode=3` de Ecowitt al esquema de `datos_diarios.json`."""
    s_time = it.get("s_time")
    if s_time is not None:
        try:
            date_iso = datetime.fromtimestamp(int(s_time), tz=timezone.utc).strftime("%Y-%m-%d")
        except (TypeError, ValueError):
            return None
    else:
        ct = (it.get("create_time") or "").strip()
        if len(ct) < 10:
            return None
        date_iso = ct[:10]

    t_mean = ac.parse_float(it.get("tempf"))
    t_min = ac.parse_float(it.get("min_tempf"))
    t_max = ac.parse_float(it.get("max_tempf"))
    if t_mean is None and t_min is not None and t_max is not None:
        t_mean = round((t_min + t_max) / 2.0, 1)
    if t_mean is None:
        return None
    if t_max is None:
        t_max = t_mean
    if t_min is None:
        t_min = t_mean

    h_mean = ac.parse_float(it.get("humidity"))
    h_min = ac.parse_float(it.get("min_humidity"))
    h_max = ac.parse_float(it.get("max_humidity"))
    bar = ac.parse_float(it.get("baromrelin"))
    if bar is None:
        bar = ac.parse_float(it.get("baromabsin"))

    if rain_override is not None:
        rain_mm = rain_override
    else:
        rain_mm = ac.parse_float(it.get("dailyrainin"))
        if rain_mm is None:
            rain_mm = 0.0
    rain_rate_max = ac.parse_float(it.get("rainratein")) or 0.0
    solar_max = ac.parse_float(it.get("solarradiation"))

    wind_avg = ac.parse_float(it.get("windspeedmph")) or 0.0
    wind_gust = ac.parse_float(it.get("windgustmph")) or wind_avg
    wind_deg = ac.parse_float(it.get("winddir"))
    dir_dom = ac.deg_to_compass(wind_deg) if wind_deg is not None else "---"

    heat_dd = max(0.0, 18.3 - t_mean)
    cool_dd = max(0.0, t_mean - 18.3)

    # ET0 diaria aproximada a partir de radiación máxima (factor medio diario ~0.28 del pico)
    et_est = 0.0
    if solar_max is not None and solar_max > 0:
        et_est = ac.calc_et_makkink(t_mean, solar_max * 0.28, bar, 1440)

    return {
        "fecha": date_iso,
        "temp_media": round(t_mean, 1),
        "temp_max": round(t_max, 1),
        "hora_max": "--",
        "temp_min": round(t_min, 1),
        "hora_min": "--",
        "hum_media": round(h_mean, 1) if h_mean is not None else None,
        "hum_max": round(h_max, 1) if h_max is not None else None,
        "hum_min": round(h_min, 1) if h_min is not None else None,
        "presion_med": round(bar, 1) if bar is not None else None,
        "lluvia_mm": round(rain_mm, 1),
        "lluvia_max_intensidad": round(rain_rate_max, 1),
        "rad_solar_max": round(solar_max, 0) if solar_max is not None else None,
        "et_mm": round(et_est, 2),
        "viento_med": round(wind_avg, 1),
        "rafaga_max": round(wind_gust, 1),
        "hora_rafaga": "--",
        "dir_dom": dir_dom,
        "grados_calor": round(heat_dd, 1),
        "grados_frio": round(cool_dd, 1),
        "registros": 1,
    }


def main():
    now_local = datetime.now(TZ_ARGENTINA)
    parser = argparse.ArgumentParser(description="Backfill histórico desde Ecowitt Share API")
    parser.add_argument("--start", default=f"{now_local.year}-01-01", help="Fecha inicial YYYY-MM-DD")
    parser.add_argument("--end", default=now_local.strftime("%Y-%m-%d"), help="Fecha final YYYY-MM-DD")
    parser.add_argument("--include-current-pdf", action="store_true", help="Generar también el PDF del mes en curso")
    parser.add_argument("--detailed", action="store_true", help="Descargar día por día (mode=0) en vez de mode=3")
    parser.add_argument("--skip-recent", action="store_true", help="No ejecutar luego actualizar_clima.py --days 3")
    args = parser.parse_args()

    if args.detailed:
        cmd = [
            sys.executable,
            str(BASE_DIR / "actualizar_clima.py"),
            "--start", args.start,
            "--end", args.end,
            "--generate-all-pdfs",
        ]
        if args.include_current_pdf:
            cmd.append("--include-current-pdf")
        print("Ejecutando descarga detallada:", " ".join(cmd))
        sys.exit(subprocess.run(cmd, cwd=str(BASE_DIR)).returncode)

    cfg = ac.load_config()
    print(f"=== Backfill anual rápido (mode=3): {cfg['name']} ({args.start} -> {args.end}) ===")

    # Cargar historial existente (si hay días detallados con hora_max != '--', los preservamos)
    daily_path = BASE_DIR / "datos_diarios.json"
    existing = ac.load_json_if_exists(daily_path, [])
    daily_map = {d["fecha"]: d for d in existing if "fecha" in d}

    # Descargar por años si el rango cruza años
    start_dt = datetime.strptime(args.start, "%Y-%m-%d").date()
    end_dt = datetime.strptime(args.end, "%Y-%m-%d").date()

    added = 0
    for yr in range(start_dt.year, end_dt.year + 1):
        s_str = max(start_dt, datetime(yr, 1, 1).date()).strftime("%Y-%m-%d")
        e_str = min(end_dt, datetime(yr, 12, 31).date()).strftime("%Y-%m-%d")
        items = fetch_yearly_daily_mode3(cfg, s_str, e_str)
        # Orden cronológico ascendente para calcular deltas exactos de yearlyrainin
        items.sort(key=lambda x: int(x["s_time"]) if x.get("s_time") is not None else 0)
        print(f"  Año {yr}: {len(items)} registros diarios recibidos")
        prev_yearly = None
        for it in items:
            yr_cum = ac.parse_float(it.get("yearlyrainin"))
            rain_override = None
            if yr_cum is not None:
                if prev_yearly is None:
                    # Primer día del año: si arrancó en > 0, usar valor o dailyrainin según corresponda
                    d_raw = ac.parse_float(it.get("dailyrainin"))
                    rain_override = d_raw if (d_raw is not None and yr_cum >= d_raw) else yr_cum
                    # En la mayoría de los casos si es 1 de enero el acumulado coincide con la lluvia del día
                    if yr_cum >= 0 and prev_yearly is None:
                        rain_override = yr_cum
                elif yr_cum >= prev_yearly:
                    rain_override = round(yr_cum - prev_yearly, 2)
                elif (prev_yearly - yr_cum) <= 15.0:
                    # Pequeño ajuste de calibración / redondeo en Ecowitt (no es reinicio anual)
                    rain_override = 0.0
                else:
                    # Reinicio real del contador anual
                    rain_override = yr_cum
                prev_yearly = yr_cum

            d = mode3_item_to_daily(it, cfg, rain_override=rain_override)
            if not d:
                continue
            prev = daily_map.get(d["fecha"])
            # Preservar registros detallados de 5 min si ya existen
            if prev and prev.get("registros", 1) > 1 and prev.get("hora_max") not in (None, "--", ""):
                continue
            daily_map[d["fecha"]] = d
            added += 1

    days_sorted = ac.save_daily_files(daily_map, cfg)
    print(f"[OK] datos_diarios.json/.csv/.xlsx guardados ({len(days_sorted)} días totales, {added} cargados/actualizados desde mode=3)")

    if not args.skip_recent:
        cmd = [
            sys.executable,
            str(BASE_DIR / "actualizar_clima.py"),
            "--days", "3",
            "--generate-all-pdfs",
        ]
        if args.include_current_pdf:
            cmd.append("--include-current-pdf")
        print("Actualizando últimos 3 días (5 min) y generando informes PDF mensuales...")
        res = subprocess.run(cmd, cwd=str(BASE_DIR))
        sys.exit(res.returncode)


if __name__ == "__main__":
    main()
