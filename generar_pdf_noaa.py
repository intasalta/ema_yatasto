#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generar_pdf_noaa.py - Estaciones Meteorológicas Automáticas Ecowitt (Olmedo Agropecuaria S.A.)
Convierte el reporte mensual NOAA (NOAAPRMO.TXT / NOAAMO.TXT)
en un informe PDF institucional encolumnado y estilizado en 1 página A4 Landscape.
También actualiza el archivo historial 'informes.json'.
"""

import os
import re
import sys
import json
from datetime import datetime
from pathlib import Path

from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm

MESES_ES = {
    'JAN': ('01', 'Enero'),
    'FEB': ('02', 'Febrero'),
    'MAR': ('03', 'Marzo'),
    'APR': ('04', 'Abril'),
    'MAY': ('05', 'Mayo'),
    'JUN': ('06', 'Junio'),
    'JUL': ('07', 'Julio'),
    'AUG': ('08', 'Agosto'),
    'SEP': ('09', 'Septiembre'),
    'OCT': ('10', 'Octubre'),
    'NOV': ('11', 'Noviembre'),
    'DEC': ('12', 'Diciembre'),
    'ENE': ('01', 'Enero'),
    'ABR': ('04', 'Abril'),
    'AGO': ('08', 'Agosto'),
    'DIC': ('12', 'Diciembre'),
}


def load_station_cfg(base_dir=None):
    if base_dir is None:
        base_dir = Path(__file__).resolve().parent
    cfg_path = Path(base_dir) / "station_config.json"
    if cfg_path.exists():
        with open(cfg_path, "r", encoding="utf-8") as f:
            return json.load(f)
    return {
        "name": "Estación Ecowitt",
        "organization": "Olmedo Agropecuaria S.A.",
        "location_label": "Salta, Argentina",
        "elevation_m": None,
        "model": "Ecowitt",
    }


def parse_noaa_txt(file_path, cfg=None):
    """Parsea el archivo NOAA mensual (NOAAPRMO.TXT o NOAAMO.TXT)."""
    if cfg is None:
        cfg = load_station_cfg(os.path.dirname(os.path.abspath(file_path)))

    with open(file_path, 'r', encoding='latin-1', errors='replace') as f:
        lines = [line.rstrip('\r\n') for line in f]

    if not lines:
        raise ValueError("El archivo está vacío.")

    month_code = 'JAN'
    year_str = str(datetime.now().year)
    city_name = cfg.get('city', '') or ''
    state_name = cfg.get('province', 'Salta') or 'Salta'
    elev_val = cfg.get('elevation_m')
    elev_str = f"{int(round(elev_val))} msnm" if elev_val is not None else "Pendiente"

    for line in lines[:10]:
        m = re.search(r'SUMMARY\s+for\s+([A-Za-z]+)\.?\s+(\d{4})', line, re.IGNORECASE)
        if m:
            month_code = m.group(1).upper()
            year_str = m.group(2)

        m_elev = re.search(r'ELEV:\s*(\d+\s*m)', line)
        if m_elev and elev_val is not None:
            elev_str = f"{m_elev.group(1).strip()}snm"

    station_name = cfg.get('name', 'Estación Ecowitt')
    month_num, month_name_es = MESES_ES.get(month_code, ('00', month_code))

    sep_indices = [i for i, line in enumerate(lines) if len(line.strip()) > 10 and set(line.strip()) == {'-'}]

    table_rows = []
    summary_row = None
    extra_stats = []

    if len(sep_indices) >= 2:
        start_data = sep_indices[0] + 1
        end_data = sep_indices[1]

        for i in range(start_data, end_data):
            line = lines[i]
            if not line.strip():
                continue
            parts = line.split()
            if len(parts) >= 10:
                table_rows.append([
                    parts[0], parts[1], parts[2], parts[3], parts[4], parts[5],
                    parts[6], parts[7], parts[8], parts[9],
                    parts[10] if len(parts) > 10 else '-',
                    parts[11] if len(parts) > 11 else '-',
                    parts[12] if len(parts) > 12 else '-',
                ])

        if len(lines) > end_data + 1:
            line_sum = lines[end_data + 1]
            parts_sum = line_sum.split()
            if len(parts_sum) >= 10:
                summary_row = parts_sum

            for line in lines[end_data + 2:]:
                if line.strip():
                    extra_stats.append(line.strip())

    return {
        'year': year_str,
        'month_num': month_num,
        'month_name': month_name_es,
        'station_name': station_name,
        'city': city_name,
        'state': state_name,
        'elev': elev_str,
        'rows': table_rows,
        'summary': summary_row,
        'extra_stats': extra_stats,
        'raw_lines': lines
    }


def generar_pdf(data, output_pdf_path, cfg=None):
    """Genera el informe PDF institucional en 1 página A4 Landscape."""
    if cfg is None:
        cfg = load_station_cfg(os.path.dirname(os.path.abspath(output_pdf_path)))

    station_name = cfg.get('name', data['station_name'])
    org_name = cfg.get('organization', 'Olmedo Agropecuaria S.A.')
    location_label = cfg.get('location_label') or f"{data['city']}, {data['state']}".strip(', ')
    model_name = cfg.get('model', 'Ecowitt')
    share_id = cfg.get('share_id', '')
    share_txt = f" • ID Ecowitt: {share_id}" if share_id else ""

    doc = SimpleDocTemplate(
        output_pdf_path,
        pagesize=landscape(A4),
        leftMargin=9 * mm,
        rightMargin=9 * mm,
        topMargin=5 * mm,
        bottomMargin=4 * mm
    )

    styles = getSampleStyleSheet()

    C_NAVY = colors.HexColor('#0f2d59')
    C_BLUE = colors.HexColor('#0284c7')
    C_ZEBRA = colors.HexColor('#f8fafc')
    C_BORDER = colors.HexColor('#cbd5e1')
    C_DARK = colors.HexColor('#1e293b')

    story = []

    header_data = [
        [
            Paragraph(
                f"<font size='13' color='#0f2d59'><b>ESTACIÓN METEOROLÓGICA AUTOMÁTICA</b></font><br/>"
                f"<font size='10' color='#0284c7'><b>{org_name} — {station_name} ({model_name})</b></font><br/>"
                f"<font size='7.5' color='#64748b'>{location_label} • Altitud: {data['elev']}{share_txt}</font>",
                styles['Normal']
            ),
            Paragraph(
                f"<div align='right'>"
                f"<font size='12' color='#0f2d59'><b>INFORME CLIMATOLÓGICO MENSUAL</b></font><br/>"
                f"<font size='11' color='#d97706'><b>{data['month_name'].upper()} {data['year']}</b></font><br/>"
                f"<font size='7' color='#64748b'>Generado automáticamente desde base Ecowitt</font>"
                f"</div>",
                styles['Normal']
            )
        ]
    ]
    t_header = Table(header_data, colWidths=[172 * mm, 105 * mm])
    t_header.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(t_header)
    story.append(HRFlowable(width="100%", thickness=1, color=C_BLUE, spaceBefore=2, spaceAfter=3))

    s = data['summary'] or []
    mean_temp = f"{s[0]} °C" if len(s) > 0 else "--"
    max_temp = f"{s[1]} °C (Día {s[2]})" if len(s) > 2 else "--"
    min_temp = f"{s[3]} °C (Día {s[4]})" if len(s) > 4 else "--"
    rain_tot = f"{s[7]} mm" if len(s) > 7 else "--"
    wind_max = f"{s[9]} km/h ({s[11]})" if len(s) > 11 else "--"

    kpi_card_style = ParagraphStyle(
        'KPICard',
        parent=styles['Normal'],
        fontSize=7,
        leading=8.5,
        alignment=1,
        textColor=C_DARK
    )

    kpi_table_data = [[
        Paragraph(f"<font color='#64748b' size='6.5'><b>TEMP. MEDIA</b></font><br/><font size='9.5' color='#0f2d59'><b>{mean_temp}</b></font>", kpi_card_style),
        Paragraph(f"<font color='#dc2626' size='6.5'><b>MÁXIMA ABSOLUTA</b></font><br/><font size='9' color='#dc2626'><b>{max_temp}</b></font>", kpi_card_style),
        Paragraph(f"<font color='#2563eb' size='6.5'><b>MÍNIMA ABSOLUTA</b></font><br/><font size='9' color='#2563eb'><b>{min_temp}</b></font>", kpi_card_style),
        Paragraph(f"<font color='#0284c7' size='6.5'><b>LLUVIA TOTAL</b></font><br/><font size='9.5' color='#0284c7'><b>{rain_tot}</b></font>", kpi_card_style),
        Paragraph(f"<font color='#059669' size='6.5'><b>RÁFAGA MÁXIMA</b></font><br/><font size='9' color='#059669'><b>{wind_max}</b></font>", kpi_card_style),
    ]]
    t_kpi = Table(kpi_table_data, colWidths=[55.4 * mm] * 5)
    t_kpi.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#f1f5f9')),
        ('BOX', (0, 0), (-1, -1), 0.5, C_BORDER),
        ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.white),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ]))
    story.append(t_kpi)
    story.append(Spacer(1, 2 * mm))

    headers = [[
        'DÍA', 'TEMP MED\n(°C)', 'T. MÁX\n(°C)', 'HORA\nMÁX', 'T. MÍN\n(°C)', 'HORA\nMÍN',
        'GRADOS DÍA\nCALOR', 'GRADOS DÍA\nFRÍO', 'LLUVIA\n(mm)',
        'VIENTO MED\n(km/h)', 'RÁFAGA\n(km/h)', 'HORA\nRÁF.', 'DIR.\nDOM.'
    ]]

    col_widths = [
        12 * mm, 22 * mm, 22 * mm, 17 * mm, 22 * mm, 17 * mm,
        25 * mm, 25 * mm, 21 * mm, 24 * mm, 23 * mm, 17 * mm, 18 * mm
    ]

    table_data = [headers[0]] + list(data['rows'])

    if data['summary']:
        sum_vals = data['summary']
        if len(sum_vals) >= 12:
            row_sum = [
                'RESUMEN',
                sum_vals[0], sum_vals[1], f"Día {sum_vals[2]}",
                sum_vals[3], f"Día {sum_vals[4]}",
                sum_vals[5], sum_vals[6], sum_vals[7],
                sum_vals[8], sum_vals[9], f"Día {sum_vals[10]}", sum_vals[11]
            ]
        else:
            row_sum = ['RESUMEN'] + sum_vals
            while len(row_sum) < 13:
                row_sum.append('-')
        table_data.append(row_sum)

    t_style = [
        ('BACKGROUND', (0, 0), (-1, 0), C_NAVY),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 6.5),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('VALIGN', (0, 0), (-1, 0), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 1.5),
        ('TOPPADDING', (0, 0), (-1, 0), 1.5),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 6.3),
        ('ALIGN', (0, 1), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 1), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 0.6),
        ('TOPPADDING', (0, 1), (-1, -1), 0.6),
        ('GRID', (0, 0), (-1, -1), 0.3, C_BORDER),
    ]

    for row_idx in range(1, len(data['rows']) + 1):
        if row_idx % 2 == 0:
            t_style.append(('BACKGROUND', (0, row_idx), (-1, row_idx), C_ZEBRA))
        try:
            rain_val = float(table_data[row_idx][8])
            if rain_val > 0:
                t_style.append(('BACKGROUND', (8, row_idx), (8, row_idx), colors.HexColor('#e0f2fe')))
                t_style.append(('FONTNAME', (8, row_idx), (8, row_idx), 'Helvetica-Bold'))
                t_style.append(('TEXTCOLOR', (8, row_idx), (8, row_idx), colors.HexColor('#0369a1')))
        except (ValueError, IndexError):
            pass

    if data['summary']:
        last_idx = len(table_data) - 1
        t_style.extend([
            ('BACKGROUND', (0, last_idx), (-1, last_idx), colors.HexColor('#0284c7')),
            ('TEXTCOLOR', (0, last_idx), (-1, last_idx), colors.white),
            ('FONTNAME', (0, last_idx), (-1, last_idx), 'Helvetica-Bold'),
            ('FONTSIZE', (0, last_idx), (-1, last_idx), 6.6),
            ('TOPPADDING', (0, last_idx), (-1, last_idx), 1.2),
            ('BOTTOMPADDING', (0, last_idx), (-1, last_idx), 1.2),
        ])

    table_clima = Table(table_data, colWidths=col_widths)
    table_clima.setStyle(TableStyle(t_style))
    story.append(table_clima)
    story.append(Spacer(1, 1.5 * mm))

    stats_text = " • ".join(data['extra_stats']) if data['extra_stats'] else ""
    stats_text = stats_text.replace("ON", "el día").replace("Days of Rain:", "Días con lluvia:").replace("Method: Integration", "")

    footer_data = [[
        Paragraph(
            f"<font size='6.2' color='#475569'><b>Estadísticas bioclimáticas:</b> {stats_text}</font>",
            styles['Normal']
        ),
        Paragraph(
            f"<div align='right'><font size='6.2' color='#64748b'>{model_name} • {station_name}</font></div>",
            styles['Normal']
        )
    ]]
    t_footer = Table(footer_data, colWidths=[195 * mm, 73 * mm])
    t_footer.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ('LEFTPADDING', (0, 0), (-1, -1), 0),
        ('RIGHTPADDING', (0, 0), (-1, -1), 0),
        ('TOPPADDING', (0, 0), (-1, -1), 0),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 0),
    ]))
    story.append(t_footer)

    doc.build(story)
    print(f"[OK] PDF generado con éxito en: {output_pdf_path}")


def _to_float_or_none(val):
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def actualizar_historial_json(json_path, data, pdf_filename):
    """Actualiza o crea el archivo historial 'informes.json'."""
    informes = []
    if os.path.exists(json_path):
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                informes = json.load(f)
        except Exception:
            informes = []

    s = data['summary'] or []
    item_nuevo = {
        'anio': int(data['year']),
        'mes': int(data['month_num']),
        'mes_nombre': data['month_name'],
        'archivo': pdf_filename,
        'temp_media': _to_float_or_none(s[0]) if len(s) > 0 else None,
        'temp_max': _to_float_or_none(s[1]) if len(s) > 1 else None,
        'temp_min': _to_float_or_none(s[3]) if len(s) > 3 else None,
        'lluvia_total': _to_float_or_none(s[7]) if len(s) > 7 else None,
        'rafaga_max': _to_float_or_none(s[9]) if len(s) > 9 else None,
        'fecha_generacion': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    }

    existe = False
    for i, it in enumerate(informes):
        if it.get('anio') == item_nuevo['anio'] and it.get('mes') == item_nuevo['mes']:
            informes[i] = item_nuevo
            existe = True
            break
    if not existe:
        informes.append(item_nuevo)

    informes.sort(key=lambda x: (x.get('anio', 0), x.get('mes', 0)), reverse=True)

    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(informes, f, indent=2, ensure_ascii=False)
    print(f"[OK] Historial actualizado en: {json_path} ({len(informes)} registros)")


def find_input_file(base_dir):
    candidates = ['NOAAPRMO.TXT', 'NOAAPRMO.txt', 'NOAAMO.TXT', 'NOAAMO.txt']
    for folder in [base_dir, os.getcwd()]:
        for c in candidates:
            p = os.path.join(folder, c)
            if os.path.exists(p):
                return p
    return None


def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    input_file = sys.argv[1] if len(sys.argv) > 1 else find_input_file(base_dir)

    if not input_file or not os.path.exists(input_file):
        print(f"[ERROR] No se encontró archivo NOAA mensual en {base_dir}")
        sys.exit(1)

    cfg = load_station_cfg(base_dir)
    data = parse_noaa_txt(input_file, cfg=cfg)
    pdf_filename = f"{data['year']}_{data['month_num']}.pdf"
    output_pdf = os.path.join(base_dir, pdf_filename)
    generar_pdf(data, output_pdf, cfg=cfg)
    actualizar_historial_json(os.path.join(base_dir, 'informes.json'), data, pdf_filename)


if __name__ == '__main__':
    main()
