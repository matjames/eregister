"""Generate region and district eRegister debriefs from the current report history."""
from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path
from statistics import median
import math
import re

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

from facility_map import build_facility_map_png, load_master_facilities, match_eregister_facilities

W, H = 13.333, 7.5
NAVY = "1E3A5F"
BLUE = "276696"
TEAL = "258675"
GREEN = "6FBF73"
LIME = "A9DB9E"
PALE_GREEN = "E3F1B8"
AMBER = "FBE3A0"
CORAL = "F6B8A8"
RED = "C00000"
INK = "263746"
MUTED = "637381"
GRID = "D9E1E8"
PALE = "F4F6F8"
WHITE = "FFFFFF"
STATUS = ["Active", "At risk", "Silent", "Dropped off", "Too new to assess", "Unknown"]
STATUS_COLORS = {"Active": TEAL, "At risk": AMBER, "Silent": "E06B71", "Dropped off": RED, "Too new to assess": "8796A5", "Unknown": "B8C1CA"}


def color(hex_value: str) -> RGBColor:
    return RGBColor.from_string(hex_value.replace("#", "").upper())


def number(value) -> float:
    try:
        return float(value) if value is not None else 0.0
    except (TypeError, ValueError):
        return 0.0


def fmt(value) -> str:
    return f"{round(number(value)):,}"


def pct(value) -> str:
    return f"{number(value) * 100:.1f}%"


def rate_pct(value) -> str:
    return "N/A" if value is None else pct(value)


def rate_median(rows):
    values = [number(r.get("rate")) for r in rows if r.get("rate") is not None]
    return median(values) if values else None


def summary(rows):
    counts = {s: sum(1 for r in rows if r.get("status") == s) for s in STATUS}
    total = len(rows)
    active = counts["Active"]
    recording = sum(r.get("rate") is not None for r in rows)
    flagged = counts["At risk"] + counts["Silent"] + counts["Dropped off"]
    return {
        "facilities": total, "counts": counts, "active": active, "recording": recording,
        "flagged": flagged, "active_share": active / total if total else 0,
        "recording_share": recording / total if total else 0,
        "flag_share": flagged / total if total else 0,
        "clients": sum(number(r.get("clients")) for r in rows),
        "median_rate": rate_median(rows),
    }


def report_label(report) -> str:
    end = str(report.get("window_end", ""))
    try:
        return datetime.strptime(end, "%Y-%m-%d").strftime("%d %b %Y")
    except ValueError:
        return end or report.get("window", "Unknown")


def short_label(report) -> str:
    end = str(report.get("window_end", ""))
    try:
        return datetime.strptime(end, "%Y-%m-%d").strftime("%d %b")
    except ValueError:
        return end[-5:]


def complete_week_history(bundles):
    """Insert explicit no-upload windows in weekly history without inventing values."""
    if len(bundles) < 2:
        return bundles
    result = [bundles[0]]
    by_end = {str(b["report"].get("window_end", "")): b for b in bundles[1:]}
    try:
        expected = datetime.strptime(str(bundles[1]["report"]["window_end"]), "%Y-%m-%d")
        end = datetime.strptime(str(bundles[-1]["report"]["window_end"]), "%Y-%m-%d")
    except (KeyError, ValueError):
        return bundles
    while expected <= end:
        key = expected.strftime("%Y-%m-%d")
        if key in by_end:
            result.append(by_end[key])
        else:
            result.append({"report": {"id": f"missing-{key}", "name": "Not uploaded", "window_end": key,
                                        "window": f"Not uploaded | expected weekly report ending {key}", "missing": True}, "rows": []})
        expected = expected.fromordinal(expected.toordinal() + 7)
    return result


def legacy_report(report) -> bool:
    return str(report.get("window", "")).startswith("2026-01-01")


def safe_file_part(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", value).strip("_")[:70] or "area"


def add_text(slide, text, x, y, w, h, size=12, bold=False, fill=INK, align=PP_ALIGN.LEFT, font="Aptos", valign=MSO_ANCHOR.MIDDLE):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color(fill)
    return box


def add_rect(slide, x, y, w, h, fill=WHITE, line=GRID, radius=False):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color(fill)
    shape.line.color.rgb = color(line)
    shape.line.width = Pt(0.6)
    return shape


def add_line(slide, x1, y1, x2, y2, shade=GRID, width=1.0):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    line.line.color.rgb = color(shade)
    line.line.width = Pt(width)
    return line


def new_slide(prs, title, subtitle, scope, period, page_no):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color(WHITE)
    add_text(slide, title, 0.6, 0.27, 12.1, 0.55, 25, True, NAVY)
    add_text(slide, subtitle, 0.6, 0.88, 12.1, 0.5, 11, False, MUTED)
    add_line(slide, 0.6, 1.48, 12.72, 1.48, GRID, 0.8)
    add_text(slide, f"StatGate | {scope} | Report ending {period}", 0.6, 7.12, 11.55, 0.22, 8, False, MUTED)
    add_text(slide, page_no, 12.25, 7.12, 0.45, 0.22, 8, False, MUTED, PP_ALIGN.RIGHT)
    return slide


def add_metric_cards(slide, rows, top=1.78):
    s = summary(rows)
    specs = [
        ("Facilities", fmt(s["facilities"]), f"{fmt(s['clients'])} clients this window"),
        ("Active facilities", fmt(s["active"]), f"{pct(s['active_share'])} active | {pct(s['recording_share'])} recorded"),
        ("Median daily rate", rate_pct(s["median_rate"]), "Median among facilities with a rate"),
        ("Priority facilities", fmt(s["flagged"]), f"{s['counts']['At risk']} at risk / {s['counts']['Silent']} silent / {s['counts']['Dropped off']} dropped"),
    ]
    gap = 0.16
    card_w = (12.12 - gap * 3) / 4
    for i, (label, value, note) in enumerate(specs):
        x = 0.6 + i * (card_w + gap)
        add_rect(slide, x, top, card_w, 1.25, PALE, PALE, True)
        add_text(slide, label, x + 0.16, top + 0.08, card_w - 0.3, 0.25, 10, False, MUTED)
        add_text(slide, value, x + 0.16, top + 0.34, card_w - 0.3, 0.5, 24, True, NAVY)
        add_text(slide, note, x + 0.16, top + 0.87, card_w - 0.3, 0.3, 8, False, MUTED)


def add_status_bar(slide, rows, x=0.75, y=3.42, width=11.8, height=0.35):
    s = summary(rows)
    total = max(1, s["facilities"])
    cursor = x
    for key in STATUS:
        n = s["counts"][key]
        if not n:
            continue
        segment = width * n / total
        add_rect(slide, cursor, y, segment, height, STATUS_COLORS[key], STATUS_COLORS[key])
        if segment > 0.36:
            add_text(slide, fmt(n), cursor, y, segment, height, 9, True, WHITE, PP_ALIGN.CENTER)
        cursor += segment
    labels = [k for k in STATUS if s["counts"][k]]
    x0 = x
    for key in labels:
        marker = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(y + 0.55), Inches(0.12), Inches(0.12))
        marker.fill.solid(); marker.fill.fore_color.rgb = color(STATUS_COLORS[key]); marker.line.fill.background()
        txt = f"{key}: {fmt(s['counts'][key])}"
        add_text(slide, txt, x0 + 0.17, y + 0.49, 1.65, 0.23, 8, False, MUTED)
        x0 += 1.92


def add_table(slide, headers, rows, x, y, w, h, widths=None, font_size=9, header_fill=NAVY, cell_fills=None, row_height=None):
    nrows = len(rows) + 1
    ncols = len(headers)
    graphic = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(h))
    table = graphic.table
    if widths:
        for col, value in zip(table.columns, widths):
            col.width = Inches(value)
    if row_height:
        table.rows[0].height = Inches(row_height[0])
        for i in range(1, nrows):
            table.rows[i].height = Inches(row_height[1] if len(row_height) > 1 else row_height[0])
    for ri in range(nrows):
        for ci in range(ncols):
            cell = table.cell(ri, ci)
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.05)
            cell.margin_top = Inches(0.015)
            cell.margin_bottom = Inches(0.015)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if ri == 0:
                cell.fill.solid(); cell.fill.fore_color.rgb = color(header_fill)
                value = headers[ci]
                shade, bold, size = WHITE, True, font_size
            else:
                if cell_fills and ri - 1 < len(cell_fills) and ci < len(cell_fills[ri - 1]) and cell_fills[ri - 1][ci]:
                    bg = cell_fills[ri - 1][ci]
                else:
                    bg = WHITE if ri % 2 else "F4F6F8"
                cell.fill.solid(); cell.fill.fore_color.rgb = color(bg)
                value = rows[ri - 1][ci] if ci < len(rows[ri - 1]) else ""
                shade, bold, size = INK, False, font_size
            cell.text = "" if value is None else str(value)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.LEFT
                for run in paragraph.runs:
                    run.font.name = "Aptos"
                    run.font.size = Pt(size)
                    run.font.bold = bold
                    run.font.color.rgb = color(shade)
    # Keep the containing shape bounds aligned with explicit row heights.
    # PowerPoint otherwise retains the initial requested height, which can
    # overlap notes placed directly beneath a compact table.
    graphic.height = sum(row.height for row in table.rows)
    return table


def add_bullets(slide, items, x=0.85, y=4.15, w=11.7, line_h=0.55, size=13):
    for i, item in enumerate(items):
        yy = y + i * line_h
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(yy + 0.13), Inches(0.13), Inches(0.13))
        dot.fill.solid(); dot.fill.fore_color.rgb = color(TEAL); dot.line.fill.background()
        add_text(slide, item, x + 0.3, yy, w - 0.3, line_h - 0.03, size, False, INK)


def _chart_label(slide, text, x, y, w, h, size, shade, align=PP_ALIGN.CENTER,
                 bold=False, role="value"):
    shape = add_text(slide, text, x, y, w, h, size, bold, shade, align)
    shape.name = f"statgate_chart_key_{role}" if role == "key" else f"_statgate_chart_label_{role}"
    if role.startswith("ring"):
        shape.text_frame.margin_left = Inches(0.005)
        shape.text_frame.margin_right = Inches(0.005)
        shape.text_frame.margin_top = 0
        shape.text_frame.margin_bottom = 0
    return shape


def add_status_doughnut(slide, rows, x=0.6, y=3.65, w=5.4, h=3.05):
    s = summary(rows)
    labels = ["Active", "At risk", "Silent", "Dropped off", "Too new", "Other"]
    keys = ["Active", "At risk", "Silent", "Dropped off", "Too new to assess", "Unknown"]
    shades = ["2E7D32", "FFAA18", "E64A19", "795548", "90A4AE", "CFD8DC"]
    data = CategoryChartData()
    data.categories = labels
    data.add_series("Facilities", [s["counts"][key] for key in keys])
    chart_w, chart_h = 3.35, 2.65
    chart_x = x + (w - chart_w) / 2
    chart = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(chart_x), Inches(y), Inches(chart_w), Inches(chart_h), data).chart
    chart.has_legend = False
    chart.plots[0].hole_size = 58
    for point, shade in zip(chart.series[0].points, shades):
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = color(shade)
        point.format.line.color.rgb = color(WHITE)
    try:
        chart.format.fill.background()
        chart.plot_area.format.fill.background()
    except Exception:
        pass
    # Match the dashboard doughnut: total in the hole, percentages on slices,
    # and a three-column status/count key below the ring.
    cx, cy = chart_x + chart_w / 2, y + chart_h / 2
    _chart_label(slide, fmt(s["facilities"]), cx - 0.52, cy - 0.16, 1.04, 0.34,
                 18, INK, bold=True, role="center")
    _chart_label(slide, "FACILITIES", cx - 0.52, cy + 0.16, 1.04, 0.18,
                 6, MUTED, bold=True, role="center")
    total = sum(s["counts"][key] for key in keys)
    radius = min(chart_w * 0.32, chart_h * 0.42)
    label_radius = radius * ((1 + 0.58) / 2)
    angle = -3.141592653589793 / 2
    for key, shade in zip(keys, shades):
        value = s["counts"][key]
        share = value / total if total else 0
        sweep = share * 2 * 3.141592653589793
        # Very small adjacent wedges cannot fit a readable percentage label
        # without colliding with neighboring labels; their exact counts remain
        # visible in the status key below the chart.
        if share >= 0.05:
            mid = angle + sweep / 2
            lx = cx + label_radius * math.cos(mid)
            ly = cy + label_radius * math.sin(mid)
            label = f"{share:.0%}"
            label_w = 0.28 if len(label) >= 4 else 0.18
            # A dark halo keeps white percentage text legible on yellow and light slices.
            for dx, dy in ((-0.006, 0), (0.006, 0), (0, -0.006), (0, 0.006)):
                _chart_label(slide, label, lx - label_w / 2 + dx, ly - 0.075 + dy,
                             label_w, 0.15, 6.5, INK, bold=True, role="ring-halo")
            _chart_label(slide, label, lx - label_w / 2, ly - 0.075, label_w, 0.15,
                         6.5, WHITE, bold=True, role="ring")
        angle += sweep

    cell_w = w / 3
    legend_y = y + 2.73
    for index, (label, key, shade) in enumerate(zip(labels, keys, shades)):
        col, row = index % 3, index // 3
        lx = x + col * cell_w
        ly = legend_y + row * 0.19
        marker = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(lx + 0.03), Inches(ly + 0.045), Inches(0.07), Inches(0.07))
        marker.name = "statgate_chart_key_marker"
        marker.fill.solid(); marker.fill.fore_color.rgb = color(shade); marker.line.fill.background()
        _chart_label(slide, label, lx + 0.14, ly, cell_w - 0.58, 0.16,
                     7, MUTED, PP_ALIGN.LEFT, role="key")
        _chart_label(slide, fmt(s["counts"][key]), lx + cell_w - 0.40, ly, 0.35, 0.16,
                     7, INK, PP_ALIGN.RIGHT, bold=True, role="key")


def add_trend_chart(slide, bundles, target=0.8, x=6.35, y=3.65, w=6.3, h=3.05):
    usable = bundles
    if not usable:
        add_text(slide, "No report history is available for this scope.", x, y + 0.7, w, 0.5, 14, False, MUTED, PP_ALIGN.CENTER)
        return
    chart_data = CategoryChartData()
    chart_data.categories = [short_label(b["report"]) for b in usable]
    active = [None if b["report"].get("missing") else round(summary(b["rows"])["active_share"] * 100, 1) for b in usable]
    rates = [None if b["report"].get("missing") or summary(b["rows"])["median_rate"] is None else round(summary(b["rows"])["median_rate"] * 100, 1) for b in usable]
    chart_data.add_series("Active share", active)
    chart_data.add_series("Median daily rate", rates)
    chart = slide.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(x), Inches(y), Inches(w), Inches(h), chart_data).chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.name = "Aptos"
    chart.legend.font.size = Pt(8)
    chart.category_axis.tick_labels.font.name = "Aptos"
    chart.category_axis.tick_labels.font.size = Pt(7)
    chart.value_axis.minimum_scale = 0
    chart.value_axis.maximum_scale = 100
    chart.value_axis.major_unit = 20
    chart.value_axis.tick_labels.number_format = '0"%"'
    chart.value_axis.tick_labels.font.name = "Aptos"
    chart.value_axis.tick_labels.font.size = Pt(8)
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.major_gridlines.format.line.color.rgb = color(GRID)
    for series, shade in zip(chart.series, (TEAL, BLUE)):
        series.format.line.color.rgb = color(shade)
        series.format.line.width = Pt(2)
        series.smooth = False
    plot_left, plot_right = x + 0.40, x + w - 0.10
    plot_top, plot_bottom = y + 0.19, y + h - 0.54
    series_values = [list(series.values) for series in chart.series]
    above_series = []
    for point_index in range(len(usable)):
        pair = [values[point_index] if point_index < len(values) else None for values in series_values]
        if pair[0] is None:
            above_series.append(1 if pair[1] is not None else 0)
        elif pair[1] is None or float(pair[0]) >= float(pair[1]):
            above_series.append(0)
        else:
            above_series.append(1)
    for series_index, series in enumerate(chart.series):
        for point_index, value in enumerate(series.values):
            if value is None:
                continue
            px = plot_left + (plot_right - plot_left) * point_index / max(1, len(usable) - 1)
            py = plot_bottom - (plot_bottom - plot_top) * max(0, min(100, float(value))) / 100
            label_y = py - 0.19 if series_index == above_series[point_index] else py + 0.015
            shade = (TEAL, BLUE)[series_index]
            _chart_label(slide, f"{float(value):.1f}%", px - 0.18, label_y, 0.36, 0.16, 6, shade)
    try:
        chart.format.fill.background()
        chart.plot_area.format.fill.background()
    except Exception:
        pass


def add_performance_visuals(slide, rows, bundles, target=0.8):
    add_text(slide, "Current facility status", 0.7, 3.2, 5.2, 0.32, 12, True, NAVY)
    add_text(slide, f"Active share and median daily rate | all {len(bundles)} uploaded reports", 6.45, 3.2, 5.8, 0.32, 12, True, NAVY)
    add_status_doughnut(slide, rows)
    add_trend_chart(slide, bundles, target=target)


def add_status_context(slide, scope_rows, national_rows, area_label, period):
    area = summary(scope_rows)
    nat = summary(national_rows)
    add_metric_cards(slide, scope_rows, 1.8)
    add_status_bar(slide, scope_rows, y=3.35)
    items = [
        f"{area_label} has {fmt(area['facilities'])} facilities in the latest report; {fmt(area['active'])} are labelled Active.",
        f"{fmt(area['recording'])} facilities recorded at least once in this window; dropped-off facilities had no recording data.",
        f"{fmt(area['flagged'])} facilities are flagged for follow-up: {fmt(area['counts']['At risk'])} at risk, {fmt(area['counts']['Silent'])} silent, and {fmt(area['counts']['Dropped off'])} dropped off.",
        f"The median daily recording rate is {rate_pct(area['median_rate'])}; national median is {rate_pct(nat['median_rate'])}.",
        "These indicators describe reporting consistency, not service quality or the cause of missed reports.",
    ]
    add_bullets(slide, items, y=4.25, line_h=0.45, size=11)


def add_history_table(slide, bundles, title_name, subtitle=None):
    rows = []
    for b in bundles:
        s = summary(b["rows"])
        missing = b["report"].get("missing", False)
        rows.append([
            report_label(b["report"]), "N/A" if missing else fmt(s["facilities"]),
            "N/A" if missing else fmt(s["active"]),
            "N/A" if missing else fmt(s["counts"]["At risk"]), "N/A" if missing else fmt(s["counts"]["Silent"]),
            "N/A" if missing else fmt(s["counts"]["Dropped off"]),
            "N/A" if missing else pct(s["active_share"]), "N/A" if missing or s["median_rate"] is None else pct(s["median_rate"]),
        ])
    add_table(slide, ["Window ends", "Facilities", "Active", "At risk", "Silent", "Dropped", "Active share", "Median rate"],
              rows, 0.6, 1.68, 12.1, 4.82,
              widths=[1.65, 1.25, 1.15, 1.15, 1.15, 1.2, 1.8, 2.75], font_size=8, row_height=[0.32, 0.25])
    note = subtitle or "The January-July cumulative report uses legacy status definitions; its values are shown as reported but should not be directly compared with later windows."
    add_text(slide, note, 0.65, 6.66, 12.0, 0.34, 8, False, MUTED)


def add_reporting_history(slide, bundles, area_label):
    rows = [[report_label(b["report"]), "Not uploaded" if b["report"].get("missing") else fmt(len(b["rows"])), str(b["report"].get("window", "Unknown"))] for b in bundles]
    add_table(slide, ["Report ending", "Facilities in scope", "Reporting window"], rows,
              0.6, 1.68, 12.1, 4.82, widths=[2.0, 1.8, 8.3], font_size=8, row_height=[0.32, 0.24])
    missing = [report_label(b["report"]) for b in bundles if b["report"].get("missing")]
    note = "The earliest report is cumulative and uses legacy statuses. Facility histories match by facility name and district; unavailable matches are not estimated."
    if missing:
        note += " No workbook was uploaded for: " + ", ".join(missing) + "."
    add_text(slide, note, 0.65, 6.66, 12.0, 0.34, 8, False, MUTED)


def add_national_region_table(slide, national_rows):
    by_region = {}
    for row in national_rows:
        by_region.setdefault(str(row.get("region") or "Unknown"), []).append(row)
    ranked = sorted(((name, summary(rows)) for name, rows in by_region.items()),
                    key=lambda item: (-item[1]["active_share"], item[0].casefold()))
    values = [[name, s["facilities"], pct(s["active_share"]), rate_pct(s["median_rate"]), s["flagged"]] for name, s in ranked]
    add_table(slide, ["Region", "Facilities", "Active share", "Median daily rate", "Flagged"], values,
              0.6, 1.68, 12.1, 5.15, widths=[4.2, 1.8, 2.0, 2.3, 1.8], font_size=10, row_height=[0.4, 0.3])


def add_district_ranking_pages(prs, region, ranked, area_label, report_end, page):
    page_size = 13
    page_count = max(1, (len(ranked) + page_size - 1) // page_size)
    for page_index in range(page_count):
        start = page_index * page_size
        entries = ranked[start:start + page_size]
        slide = new_slide(
            prs,
            f"{region}: Active Share by District",
            f"Latest period | highest to lowest active share | districts {start + 1}-{start + len(entries)} of {len(ranked)}",
            area_label, report_end, page + 1)
        page += 1
        table_rows = [[name, s["facilities"], pct(s["active_share"]), rate_pct(s["median_rate"]), s["flagged"]]
                      for name, s in entries]
        add_table(slide, ["District", "Facilities", "Active share", "Median daily rate", "Flagged"], table_rows,
                  0.6, 1.66, 12.1, 5.15, widths=[4.2, 1.8, 2.0, 2.3, 1.8], font_size=10,
                  row_height=[0.4, 0.32])
    return page


def rate_color(rate, target=0.8):
    if rate is None:
        return WHITE
    value = number(rate)
    if value >= target: return GREEN
    if value >= target - 0.1: return LIME
    if value >= target - 0.2: return PALE_GREEN
    if value >= target - 0.3: return AMBER
    return CORAL


def status_order(row):
    order = {"Dropped off": 0, "Silent": 1, "At risk": 2, "Too new to assess": 3, "Unknown": 4, "Active": 5}
    return (order.get(row.get("status"), 6), number(row.get("rate")) if row.get("rate") is not None else -1, -number(row.get("days_since_last")))


def add_facility_heatmap(slide, latest_rows, windows, area_label, page_no, page_count, target=0.8):
    latest_rows = sorted((row for row in latest_rows if bool(row.get("history_matchable", 1))),
                         key=lambda r: str(r.get("facility", "")).casefold())
    page_size = 14
    start = page_no * page_size
    subset = latest_rows[start:start + page_size]
    title = f"{area_label}: Facility Daily Recording Rate"
    subtitle = f"Facilities {start + 1}-{start + len(subset)} of {len(latest_rows)} | {report_label(windows[0]['report']) if windows else ''} to {report_label(windows[-1]['report']) if windows else ''}"
    add_text(slide, title, 0.6, 0.27, 12.1, 0.55, 23, True, NAVY)
    add_text(slide, subtitle, 0.6, 0.88, 12.1, 0.5, 10, False, MUTED)
    add_line(slide, 0.6, 1.48, 12.72, 1.48, GRID, 0.8)
    def identity(row):
        return tuple(re.sub(r"\s+", " ", str(row.get(field) or "").strip()).casefold()
                     for field in ("facility", "region", "district"))

    history = {}
    for b in windows:
        index = {identity(r): r for r in b["rows"] if bool(r.get("history_matchable", 1))}
        history[b["report"]["id"]] = index
    headers = ["Facility"] + [short_label(b["report"]) for b in windows] + ["Latest status"]
    rows, fills = [], []
    for facility in subset:
        key = identity(facility)
        vals = [str(facility.get("facility", ""))]
        cell_fill = [None]
        for b in windows:
            found = history[b["report"]["id"]].get(key)
            val = found.get("rate") if found else None
            vals.append("" if val is None else pct(val))
            cell_fill.append(rate_color(val, target))
        vals.append(str(facility.get("status", "Unknown")))
        cell_fill.append(None)
        rows.append(vals); fills.append(cell_fill)
    extra = len(windows)
    first = 3.15
    status_w = 1.15
    date_w = (12.1 - first - status_w) / max(1, extra)
    widths = [first] + [date_w] * extra + [status_w]
    add_table(slide, headers, rows, 0.6, 1.7, 12.1, 4.7, widths=widths, font_size=7, cell_fills=fills, row_height=[0.48, 0.3])
    add_text(slide, f"Daily rate: green {target * 100:.0f}%+ | next band {target * 100 - 10:.0f} to <{target * 100:.0f}% | next band {target * 100 - 20:.0f} to <{target * 100 - 10:.0f}% | yellow {target * 100 - 30:.0f} to <{target * 100 - 20:.0f}% | pale red below {target * 100 - 30:.0f}%. Blank means absent, missing or ambiguous. Ambiguous names are excluded from histories but retained in totals.", 0.65, 6.55, 12.0, 0.38, 8, False, MUTED)
    add_text(slide, f"StatGate | {area_label} | Report ending {report_label(windows[-1]['report']) if windows else ''}", 0.6, 7.12, 11.55, 0.22, 8, False, MUTED)
    add_text(slide, page_no + 1, 12.25, 7.12, 0.45, 0.22, 8, False, MUTED, PP_ALIGN.RIGHT)


def add_summary_cards(slide, items, y=1.72):
    gap = 0.14
    width = (12.1 - gap * (len(items) - 1)) / len(items)
    for i, (label, value, note) in enumerate(items):
        x = 0.62 + i * (width + gap)
        add_rect(slide, x, y, width, 1.12, PALE, PALE, True)
        add_text(slide, label, x + 0.13, y + 0.08, width - 0.26, 0.22, 9, False, MUTED)
        add_text(slide, value, x + 0.13, y + 0.32, width - 0.26, 0.42, 20, True, NAVY)
        add_text(slide, note, x + 0.13, y + 0.78, width - 0.26, 0.25, 7.5, False, MUTED)


def add_data_completeness_slide(slide, rows):
    fields = [
        ("Daily recording rate", lambda row: row.get("rate") is not None),
        ("Recognized source status", lambda row: row.get("status") not in (None, "", "Unknown")),
        ("Ownership", lambda row: bool(str(row.get("ownership") or "").strip())),
        ("Facility level", lambda row: bool(str(row.get("facility_level") or "").strip())),
        ("Services recorded", lambda row: row.get("services_recorded") is not None),
        ("Facility history matchable", lambda row: bool(row.get("history_matchable", 1))),
    ]
    total = len(rows)
    values = []
    for label, present in fields:
        count = sum(present(row) for row in rows)
        missing = total - count
        values.append([label, fmt(count), fmt(missing), pct(count / total if total else 0)])
    add_summary_cards(slide, [
        ("Facility rows", fmt(total), "Latest report in this scope"),
        ("Rate coverage", pct(sum(row.get("rate") is not None for row in rows) / total if total else 0), "Facilities with a usable rate"),
        ("Unclear statuses", fmt(sum(row.get("status") in (None, "", "Unknown") for row in rows)), "Confirm source labels"),
        ("Unmatched histories", fmt(sum(not bool(row.get("history_matchable", 1)) for row in rows)), "Excluded from matched history"),
    ])
    add_table(slide, ["Data field", "Present", "Missing", "Coverage"], values,
              0.65, 3.12, 12.0, 3.2,
              widths=[5.0, 2.0, 2.0, 3.0], font_size=10, row_height=[0.42, 0.42])
    add_text(slide, "Coverage is calculated from facility rows in the latest report for this scope. Ownership, level, and service fields may be missing; group comparisons can be biased when coverage is incomplete.",
             0.7, 6.48, 11.9, 0.38, 9, False, MUTED)


def add_target_attainment_slide(slide, rows, target, region_scope=False):
    measured = [row for row in rows if row.get("rate") is not None]
    achieved = sum(number(row.get("rate")) >= target for row in measured)
    below = len(measured) - achieved
    missing = len(rows) - len(measured)
    avg_gap = (sum(max(0, target - number(row["rate"])) for row in measured if number(row["rate"]) < target) / below
               if below else 0)
    add_summary_cards(slide, [
        ("At target", fmt(achieved), f"{pct(achieved / len(measured) if measured else 0)} of rate-reported facilities"),
        ("Below target", fmt(below), "Requires review against the target"),
        ("No rate reported", fmt(missing), "Not included in attainment denominator"),
        ("Average shortfall", f"{avg_gap * 100:.1f} pp", "Among facilities below target"),
    ])
    if region_scope:
        grouped = {}
        for row in rows:
            grouped.setdefault(str(row.get("district") or "Unknown"), []).append(row)
        ranked = []
        for district, group in grouped.items():
            rates = [number(row["rate"]) for row in group if row.get("rate") is not None]
            reached = sum(rate >= target for rate in rates)
            ranked.append((district, group, rates, reached))
        ranked.sort(key=lambda item: (item[3] / len(item[2]) if item[2] else -1, item[0].casefold()))
        values = [[district, fmt(len(group)), fmt(len(rates)), fmt(reached),
                   pct(reached / len(rates) if rates else 0), rate_pct(median(rates) if rates else None),
                   pct(len(rates) / len(group) if group else 0)]
                  for district, group, rates, reached in ranked]
        add_table(slide, ["District", "Facilities", "Rate reported", "At target", "% at target", "Median rate", "Coverage"],
                  values, 0.6, 3.08, 12.1, 3.28,
                  widths=[2.55, 1.35, 1.55, 1.25, 1.55, 1.65, 2.2], font_size=8.5, row_height=[0.32, 0.24])
        note = f"District ranking uses the share of rate-reported facilities meeting the {pct(target)} target; denominators and coverage are shown."
    else:
        bands = [
            (f"At or above {pct(target)}", lambda value: value >= target),
            (f"0 to <10 pp below {pct(target)}", lambda value: target - 0.1 <= value < target),
            ("10 to <20 pp below target", lambda value: target - 0.2 <= value < target - 0.1),
            ("20+ pp below target", lambda value: value < target - 0.2),
        ]
        values = []
        denominator = max(1, len(rows))
        for label, predicate in bands:
            count = sum(predicate(number(row["rate"])) for row in measured)
            values.append([label, fmt(count), pct(count / denominator)])
        values.append(["No usable rate", fmt(missing), pct(missing / denominator)])
        add_table(slide, ["Facility rate band", "Facilities", "% of all facilities"], values,
                  1.2, 3.15, 10.9, 2.9, widths=[6.2, 2.0, 2.7], font_size=10, row_height=[0.42, 0.42])
        note = "The reported daily rate is an eRegister consistency measure, not a measure of service quality or patient outcomes."
    if not region_scope:
        add_text(slide, note, 0.7, 6.52, 11.9, 0.34, 9, False, MUTED)


def _facility_identity(row):
    return tuple(re.sub(r"\s+", " ", str(row.get(field) or "").strip()).casefold()
                 for field in ("facility", "region", "district"))


def add_status_movement_slide(slide, current_bundle, previous_bundle, scope_label):
    if not current_bundle or not previous_bundle:
        add_text(slide, "No prior non-overlapping report is available for a status movement comparison.",
                 0.85, 2.2, 11.5, 0.8, 15, False, MUTED, PP_ALIGN.CENTER)
        return
    severity = {"Dropped off": 0, "Silent": 1, "At risk": 2, "Too new to assess": 3, "Unknown": 4, "Active": 5}
    flagged = {"Dropped off", "Silent", "At risk"}
    previous = {_facility_identity(row): row for row in previous_bundle["rows"]
                if bool(row.get("history_matchable", 1))}
    current = {_facility_identity(row): row for row in current_bundle["rows"]
               if bool(row.get("history_matchable", 1))}
    matched = [(key, previous[key], current[key]) for key in previous.keys() & current.keys()]
    totals = {"Improved": 0, "Unchanged": 0, "Worsened": 0, "Direction unclear": 0}
    repeated = 0
    changed = []
    for key, old, new in matched:
        before, after = old.get("status"), new.get("status")
        if before in flagged and after in flagged:
            repeated += 1
        if before not in severity or after not in severity or before == "Unknown" or after == "Unknown":
            direction = "Direction unclear" if before != after else "Unchanged"
        elif severity[after] > severity[before]:
            direction = "Improved"
        elif severity[after] < severity[before]:
            direction = "Worsened"
        else:
            direction = "Unchanged"
        totals[direction] += 1
        if before != after:
            changed.append((direction, old, new))
    add_summary_cards(slide, [
        ("Matched facilities", fmt(len(matched)), "Present in both reports"),
        ("Improved", fmt(totals["Improved"]), "Status moved toward Active"),
        ("Worsened", fmt(totals["Worsened"]), "Status moved toward Dropped off"),
        ("Priority in both", fmt(repeated), "At risk, Silent, or Dropped off twice"),
    ])
    changed.sort(key=lambda item: (0 if item[0] == "Worsened" else 1, severity.get(item[2].get("status"), -1),
                                  str(item[2].get("facility", "")).casefold()))
    values = [[new.get("facility", ""), new.get("district", ""), old.get("status", "Unknown"),
               new.get("status", "Unknown"), rate_pct(new.get("rate")), direction]
              for direction, old, new in changed[:14]]
    if values:
        add_table(slide, ["Facility", "District", "Previous", "Current", "Current rate", "Movement"], values,
                  0.6, 3.05, 12.1, 3.22,
                  widths=[3.0, 2.2, 1.8, 1.8, 1.5, 1.8], font_size=8.5, row_height=[0.3, 0.2])
    else:
        add_text(slide, "No matched facilities changed status between these comparable reports.",
                 0.8, 3.7, 11.7, 0.45, 13, False, MUTED, PP_ALIGN.CENTER)
    add_text(slide, f"Comparison: {report_label(previous_bundle['report'])} to {report_label(current_bundle['report'])}. Only matched facilities in selected non-overlapping reports are compared; {fmt(totals['Direction unclear'])} changes had no clear severity direction.",
             0.7, 6.52, 11.9, 0.34, 8, False, MUTED)


def add_priority_facilities_slide(slide, rows, target, followups, previous_bundle=None):
    severity = {"Dropped off": 0, "Silent": 1, "At risk": 2, "Active": 3, "Too new to assess": 4, "Unknown": 5}
    actions = {_facility_identity(row): row for row in followups}
    previous = {_facility_identity(row): row for row in (previous_bundle or {}).get("rows", [])
                if bool(row.get("history_matchable", 1))}
    candidates = [row for row in rows if row.get("status") in {"Dropped off", "Silent", "At risk"}
                  or (row.get("rate") is not None and number(row.get("rate")) < target)]
    candidates.sort(key=lambda row: (severity.get(row.get("status"), 6),
                                     number(row.get("rate")) if row.get("rate") is not None else -1,
                                     -number(row.get("days_since_last")),
                                     str(row.get("facility", "")).casefold()))
    add_summary_cards(slide, [
        ("Priority status", fmt(sum(row.get("status") in {"Dropped off", "Silent", "At risk"} for row in rows)), "At risk, Silent, or Dropped off"),
        ("Below rate target", fmt(sum(row.get("rate") is not None and number(row["rate"]) < target for row in rows)), f"Below {pct(target)} among reported rates"),
        ("No action logged", fmt(sum(row.get("status") in {"Dropped off", "Silent", "At risk"}
                                     and not actions.get(_facility_identity(row), {}).get("has_action") for row in rows)),
         "Priority-status facilities without a saved action"),
        ("Facilities listed", fmt(min(len(candidates), 16)), "Highest-priority rows shown below"),
    ])
    values = []
    for row in candidates[:16]:
        action = actions.get(_facility_identity(row), {})
        old = previous.get(_facility_identity(row))
        movement = "No comparable match" if not old else ("Unchanged" if old.get("status") == row.get("status") else
                    f"{old.get('status', 'Unknown')} → {row.get('status', 'Unknown')}")
        rate = row.get("rate")
        gap = "N/A" if rate is None else ("At target" if number(rate) >= target else f"{(target-number(rate))*100:.1f} pp")
        owner_state = "No action logged"
        if action.get("has_action"):
            owner_state = f"{action.get('assigned_to') or 'Unassigned'} | {action.get('state') or 'Open'}"
            if action.get("due_date"):
                owner_state += f" | due {action['due_date']}"
        values.append([row.get("facility", ""), row.get("district", ""), row.get("status", "Unknown"),
                       rate_pct(rate), gap, f"{fmt(row.get('days_since_last'))} days" if row.get("days_since_last") is not None else "N/A",
                       movement, owner_state, action.get("barrier") or "Not recorded"])
    if values:
        add_table(slide, ["Facility", "District", "Status", "Daily rate", "Target gap", "Since record", "Status change", "Owner / action", "Reported barrier"],
                  values, 0.45, 3.02, 12.4, 3.55,
                  widths=[2.05, 1.1, 1.0, 1.0, 0.9, 1.0, 1.45, 2.0, 1.9],
                  font_size=7, row_height=[0.38, 0.19])
    else:
        add_text(slide, "No facilities are currently flagged or below the daily-rate target.",
                 0.8, 3.75, 11.7, 0.45, 13, False, MUTED, PP_ALIGN.CENTER)
    add_text(slide, "Selection is based on the latest report: status priority first, then lower daily rate and longer time since last recording. A low rate is a follow-up signal, not evidence of its cause.",
             0.65, 6.65, 12.0, 0.28, 8, False, MUTED)


def add_action_followthrough_slide(slide, rows, followups):
    today = datetime.now().date().isoformat()
    actions = [row for row in followups if row.get("has_action")]
    overdue = [row for row in actions if row.get("due_date") and row["due_date"] < today
               and row.get("state") in ("Open", "In progress")]
    open_count = sum(row.get("state") == "Open" for row in actions)
    progress = sum(row.get("state") == "In progress" for row in actions)
    resolved_priority = sum(row.get("state") == "Resolved" and row.get("is_priority") for row in actions)
    action_identities = {_facility_identity(row) for row in actions}
    no_action = sum(row.get("status") in {"At risk", "Silent", "Dropped off"}
                    and _facility_identity(row) not in action_identities for row in rows)
    add_summary_cards(slide, [
        ("Open", fmt(open_count), "Saved actions awaiting work"),
        ("In progress", fmt(progress), "Current saved actions"),
        ("Overdue", fmt(len(overdue)), "Open or in-progress past due"),
        ("Resolved but still priority", fmt(resolved_priority), "Review resolution status"),
    ])
    rows_to_show = [row for row in actions if row.get("state") != "Resolved" or row.get("is_priority")]
    rows_to_show.sort(key=lambda row: (0 if row in overdue else 1, 0 if row.get("is_priority") else 1,
                                      row.get("due_date") or "9999-99-99", str(row.get("facility", "")).casefold()))
    values = [[row.get("facility", ""), row.get("district", ""), row.get("status", "Not in latest report"),
               row.get("assigned_to") or "Unassigned", row.get("due_date") or "No date",
               row.get("state", "Open"), row.get("barrier") or "Not recorded",
               row.get("note", "")[:100]] for row in rows_to_show[:16]]
    if values:
        add_table(slide, ["Facility", "District", "Latest status", "Owner", "Due", "Action state", "Barrier", "Note"], values,
                  0.55, 3.02, 12.2, 3.5,
                  widths=[2.1, 1.45, 1.45, 1.65, 1.25, 1.35, 1.75, 1.2], font_size=7, row_height=[0.38, 0.19])
    else:
        add_text(slide, "No saved follow-up actions are recorded for this area.", 0.8, 3.6, 11.7, 0.4, 13, False, MUTED, PP_ALIGN.CENTER)
    add_text(slide, f"{fmt(no_action)} currently priority facilities have no saved action. Review owners, due dates, reported barriers, and evidence in the follow-up register.",
             0.7, 6.62, 11.9, 0.32, 9, False, MUTED)


def add_barrier_summary_slide(slide, followups):
    counts = {}
    facilities = {}
    for row in followups:
        barrier = str(row.get("barrier") or "").strip()
        if barrier:
            counts[barrier] = counts.get(barrier, 0) + 1
            facilities.setdefault(barrier, []).append(row.get("facility", ""))
    categories = ["Connectivity/network", "Power/electricity", "Device access", "Staffing/coverage",
                  "Training/skills", "Workload/workflow", "Sync/software", "Data quality", "Other"]
    values = [[category, fmt(counts.get(category, 0)), ", ".join(facilities.get(category, [])[:3]) or "—"]
              for category in categories]
    add_table(slide, ["Reported barrier", "Actions", "Example facilities"], values,
              0.7, 1.72, 11.95, 4.55, widths=[3.2, 1.5, 7.25], font_size=9, row_height=[0.4, 0.36])
    if counts:
        note = "Counts represent barriers selected in saved follow-up actions. Use the note field for facility-specific details; barriers are reported by staff, not inferred from rates."
    else:
        note = "No barriers have been recorded for this scope yet. During mentorship, select the primary reported barrier in the follow-up register and add details in the note."
    add_text(slide, note, 0.7, 6.48, 11.9, 0.42, 9, False, MUTED)


def add_action_plan(slide, rows, scope_name):
    s = summary(rows)
    facilities = fmt(s["flagged"])
    rows = [
        ["Priority follow-up", f"{facilities} facilities are at risk, silent or dropped off. Confirm causes and support needs.", "To agree"],
        ["Connectivity and power", "Validate signal, charging and synchronisation problems with facility staff.", "To agree"],
        ["Skills and workload", "Check entry workflow, staff coverage and training needs.", "To agree"],
        ["Data quality", "Resolve ambiguous names; confirm facility lists and missing observations.", "To agree"],
        ["Next review", "Record actions and evidence, then review the next consistency report.", "To agree"],
    ]
    add_table(slide, ["Topic", "Evidence / discussion", "Owner and deadline"], rows,
              0.65, 1.72, 12.0, 4.8, widths=[2.0, 7.15, 2.85], font_size=10, row_height=[0.48, 0.86])


def make_debrief(level, region, district, bundles, national_rows, logo_path, target=0.8,
                 heatmap_bundles=None, comparison_bundles=None, followups=None,
                 master_facilities=None, administrative_boundaries=None,
                 boundary_metadata=None, submission_choropleth_png=None):
    if not bundles:
        raise ValueError("No reporting history is available for this area.")
    if not any(b["report"].get("comparison_policy") for b in bundles):
        bundles = complete_week_history(bundles)
    reported_periods = sum(1 for b in bundles if not b["report"].get("missing"))
    latest_bundle = bundles[-1]
    latest_rows = latest_bundle["rows"]
    heatmap_bundles = heatmap_bundles if heatmap_bundles is not None else bundles
    comparison_bundles = (comparison_bundles if comparison_bundles is not None
                          else [bundle for bundle in bundles if not bundle["report"].get("missing")])
    followups = followups or []
    report_end = report_label(latest_bundle["report"])
    scope_name = region if level == "region" else district
    scope_label = "Region" if level == "region" else "District"
    area_label = scope_name if level == "region" else (district if str(district).lower().endswith(" district") else f"{district} District")
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    page = 0

    # Agenda page, matching the supplied Bukedi debrief structure.
    slide = new_slide(prs, "Debriefing Meeting Agenda", f"{area_label} | eRegister performance and follow-up feedback", area_label, report_end, page + 1); page += 1
    agenda = [
        ["Opening and purpose", "Agree the objectives and reporting period", "Chair / 10 min"],
        ["Performance review", "National context, regional results and district trends", "HMIS / 20 min"],
        ["Facility review", "Review daily recording heatmaps and priority facilities", "District teams / 20 min"],
        ["Mentorship feedback", "Validate causes and share successful practices", "Mentors / 15 min"],
        ["Action plan", "Agree owners, deadlines and follow-up evidence", "Regional lead / 15 min"],
        ["Next steps", "Confirm next review date and responsibilities", "Chair / 5 min"],
    ]
    add_table(slide, ["Item", "Discussion", "Lead / time"], agenda, 0.6, 1.68, 12.1, 4.78,
              widths=[3.2, 6.0, 2.9], font_size=10, row_height=[0.48, 0.71])
    add_text(slide, "Meeting date: __________________    Venue: __________________", 0.65, 6.55, 12.0, 0.34, 10, False, MUTED)

    # Glossary slide — plain-language definitions so the deck is self-explanatory.
    slide = new_slide(prs, "Glossary: What the Terms Mean", "Plain-language definitions for every term used in this debrief", area_label, report_end, page + 1); page += 1
    add_bullets(slide, [
        "Active — the facility recorded in the eRegister on most days in this reporting window.",
        "At risk — recording has become irregular; the facility should be checked soon.",
        "Silent — no recent recording for an extended period; follow up urgently.",
        "Dropped off — no recording data at all in this window.",
        "Too new to assess — the facility was recently registered; there is not enough history yet.",
        "Unknown — the source report did not provide a recognizable status.",
        f"Daily recording rate — the share of days in the window on which the facility recorded at least once. {target * 100:.0f}% or more is the green (on-track) band.",
        "Active share — the share of facilities labelled Active in this area.",
        "Flagged / priority facilities — facilities labelled At risk, Silent, or Dropped off; these need follow-up.",
        "Median daily rate — the middle daily recording rate across facilities with a reported rate.",
        "Reporting coverage — the share of facilities that have a reported daily rate at all.",
        "Client totals — counted for each reporting window.",
    ], y=1.8, line_h=0.4, size=10)

    # Briefing cover / purpose.
    slide = new_slide(prs, f"{area_label}: eRegister Debriefing", "From consistency reporting to facility-owned action", area_label, report_end, page + 1); page += 1
    if Path(logo_path).exists():
        slide.shapes.add_picture(str(logo_path), Inches(0.72), Inches(1.72), width=Inches(1.55), height=Inches(1.55))
    add_text(slide, area_label, 2.6, 1.95, 9.5, 0.68, 30, True, NAVY)
    add_text(slide, f"Latest reporting window ends {report_end}", 2.62, 2.7, 9.4, 0.35, 14, False, BLUE)
    add_text(slide, "Purpose: use the available evidence to prioritize follow-up, validate operational barriers with facilities, and agree specific actions.", 0.75, 4.15, 11.8, 0.8, 18, False, INK)
    add_text(slide, "Reporting consistency is a measure of eRegister recording behavior; it is not a measure of service quality or patient outcomes.", 0.75, 5.2, 11.8, 0.62, 12, False, MUTED)
    add_text(slide, "How to read this deck: each slide uses the latest uploaded report for this area. Green means recording is on track; amber and red mean follow-up is needed. Status labels describe recording behavior only — they do not measure service quality or patient outcomes.", 0.75, 5.95, 11.8, 0.55, 10, False, MUTED)

    # Reporting history and interpretation.
    slide = new_slide(prs, "Reporting History and Interpretation", f"{reported_periods} selected reports | {report_label(bundles[0]['report'])} to {report_end}", area_label, report_end, page + 1); page += 1
    add_reporting_history(slide, bundles, area_label)

    # National context.
    slide = new_slide(prs, "eRegister Status | Uganda", f"{fmt(len(national_rows))} facility records in the latest national consistency report", area_label, report_end, page + 1); page += 1
    nat = summary(national_rows)
    add_national_region_table(slide, national_rows)
    area = summary(latest_rows)
    ambiguous_names = {str(row.get("facility", "")).strip().casefold() for row in latest_rows
                       if not bool(row.get("history_matchable", 1)) and str(row.get("facility", "")).strip()}

    # Regional performance belongs at the regional level; district performance
    # is presented once in the selected district's detailed section below.
    if level == "region":
        slide = new_slide(prs, f"{area_label} eRegister Performance", f"{fmt(area['facilities'])} facilities | latest reporting window ends {report_end}", area_label, report_end, page + 1); page += 1
        add_metric_cards(slide, latest_rows, 1.78)
        add_performance_visuals(slide, latest_rows, bundles, target)

    if level == "region":
        # District ranking follows the reference debrief: highest active share first.
        by_district = {}
        for row in latest_rows:
            by_district.setdefault(row.get("district", "Unknown"), []).append(row)
        ranked = sorted(((name, summary(rows)) for name, rows in by_district.items()), key=lambda item: (-item[1]["active_share"], item[0].casefold()))
        page = add_district_ranking_pages(prs, region, ranked, area_label, report_end, page)

        region_followups = [item for item in followups if str(item.get("region") or "") == region]
        comp_scope = [bundle for bundle in comparison_bundles if bundle.get("rows")]
        previous_comp = comp_scope[-2] if len(comp_scope) > 1 else None
        current_comp = comp_scope[-1] if comp_scope else None
        slide = new_slide(prs, f"{area_label}: Daily Rate Target Attainment", "Ranking uses the share of rate-reported facilities meeting target; denominators and coverage are shown", area_label, report_end, page + 1); page += 1
        add_target_attainment_slide(slide, latest_rows, target, region_scope=True)
        slide = new_slide(prs, f"{area_label}: Data Coverage and Confidence", "Field completeness in the latest uploaded report", area_label, report_end, page + 1); page += 1
        add_data_completeness_slide(slide, latest_rows)
        slide = new_slide(prs, f"{area_label}: Status Movement and Repeat Risk", "Matched-facility changes between the latest comparable reports", area_label, report_end, page + 1); page += 1
        add_status_movement_slide(slide, current_comp, previous_comp, area_label)
        slide = new_slide(prs, f"{area_label}: Priority Facility Follow-up", "Facilities selected by status priority, daily-rate gap, and days since last recording", area_label, report_end, page + 1); page += 1
        add_priority_facilities_slide(slide, latest_rows, target, region_followups, previous_comp)
        slide = new_slide(prs, f"{area_label}: Action Follow-through", "Saved owners, due dates, action states, and reported barriers", area_label, report_end, page + 1); page += 1
        add_action_followthrough_slide(slide, latest_rows, region_followups)
        slide = new_slide(prs, f"{area_label}: Mentorship Barriers", "Barrier categories reported in saved facility follow-up actions", area_label, report_end, page + 1); page += 1
        add_barrier_summary_slide(slide, region_followups)
    else:
        # Show the selected district in the same active-share peer ranking.
        peers = {}
        for row in national_rows:
            if row.get("region") == region:
                peers.setdefault(row.get("district", "Unknown"), []).append(row)
        ranked = sorted(((name, summary(rows)) for name, rows in peers.items()), key=lambda item: (-item[1]["active_share"], item[0].casefold()))
        page = add_district_ranking_pages(prs, region, ranked, area_label, report_end, page)

    map_points, _, map_counts = match_eregister_facilities(
        latest_rows,
        master_facilities if master_facilities is not None else load_master_facilities(),
    )
    map_image = build_facility_map_png(
        map_points, map_counts, area_label, report_end,
        administrative_boundaries, boundary_metadata)
    slide = new_slide(
        prs,
        f"{area_label}: Facility Locations",
        "Facility points with a historical administrative-boundary reference; boundaries are not joined to eRegister totals.",
        area_label,
        report_end,
        page + 1,
    )
    slide.shapes.add_picture(
        BytesIO(map_image),
        Inches(0.8),
        Inches(1.54),
        width=Inches(11.72),
        height=Inches(5.57),
    )
    page += 1
    if submission_choropleth_png:
        slide = new_slide(
            prs,
            f"{area_label}: Submission-Grade Choropleth",
            "Active facility share by reporting area; green indicates the 80.0% target.",
            area_label,
            report_end,
            page + 1,
        )
        slide.shapes.add_picture(
            BytesIO(submission_choropleth_png),
            Inches(0.8),
            Inches(1.54),
            width=Inches(11.72),
            height=Inches(5.57),
        )
        page += 1

    # Regional brief includes all districts; district brief includes its selected district.
    if level == "region":
        selected_districts = sorted({str(r.get("district", "Unknown")) for r in latest_rows})
    else:
        selected_districts = [district]
    for selected in selected_districts:
        selected_label = selected if str(selected).lower().endswith(" district") else f"{selected} District"
        district_bundles = []
        for b in bundles:
            rows = [r for r in b["rows"] if str(r.get("district", "")) == selected]
            district_bundles.append({"report": b["report"], "rows": rows})
        district_heatmap_bundles = []
        for b in heatmap_bundles:
            rows = [r for r in b["rows"] if str(r.get("district", "")) == selected]
            district_heatmap_bundles.append({"report": b["report"], "rows": rows})
        current_district = district_bundles[-1]["rows"]
        if not current_district:
            continue
        if level == "district":
            district_followups = [item for item in followups
                                  if str(item.get("region") or "") == region
                                  and str(item.get("district") or "") == selected]
            comp_scope = []
            for bundle in comparison_bundles:
                scoped_rows = [row for row in bundle.get("rows", [])
                               if str(row.get("region") or "") == region
                               and str(row.get("district") or "") == selected]
                if scoped_rows:
                    comp_scope.append({"report": bundle["report"], "rows": scoped_rows})
            previous_comp = comp_scope[-2] if len(comp_scope) > 1 else None
            current_comp = comp_scope[-1] if comp_scope else None
            slide = new_slide(prs, f"{selected_label}: Daily Rate Target Attainment", "Facility rate bands against the configured target", area_label, report_end, page + 1); page += 1
            add_target_attainment_slide(slide, current_district, target)
            slide = new_slide(prs, f"{selected_label}: Data Coverage and Confidence", "Field completeness in the latest uploaded report", area_label, report_end, page + 1); page += 1
            add_data_completeness_slide(slide, current_district)
            slide = new_slide(prs, f"{selected_label}: Status Movement and Repeat Risk", "Matched-facility changes between the latest comparable reports", area_label, report_end, page + 1); page += 1
            add_status_movement_slide(slide, current_comp, previous_comp, selected_label)
            slide = new_slide(prs, f"{selected_label}: Priority Facility Follow-up", "Facilities selected by status priority, daily-rate gap, and days since last recording", area_label, report_end, page + 1); page += 1
            add_priority_facilities_slide(slide, current_district, target, district_followups, previous_comp)
            slide = new_slide(prs, f"{selected_label}: Action Follow-through", "Saved owners, due dates, action states, and reported barriers", area_label, report_end, page + 1); page += 1
            add_action_followthrough_slide(slide, current_district, district_followups)
            slide = new_slide(prs, f"{selected_label}: Mentorship Barriers", "Barrier categories reported in saved facility follow-up actions", area_label, report_end, page + 1); page += 1
            add_barrier_summary_slide(slide, district_followups)
        ds = summary(current_district)
        slide = new_slide(prs, f"{selected_label}: Performance Trends", f"{ds['facilities']} facilities | latest reporting window ends {report_end}", area_label, report_end, page + 1); page += 1
        add_metric_cards(slide, current_district, 1.62)
        add_performance_visuals(slide, current_district, district_bundles, target)

        slide = new_slide(prs, f"{selected_label}: Summary by Period", "A dash indicates no facility rows or no comparable daily rate", area_label, report_end, page + 1); page += 1
        add_history_table(slide, district_bundles, selected_label, "The January-July source is cumulative and its legacy status definitions are not directly comparable.")

        latest_district_rows = sorted((r for r in current_district if bool(r.get("history_matchable", 1))), key=lambda r: str(r.get("facility", "")).casefold())
        # Put every uploaded period side by side on each facility heatmap page.
        # Facility rows may continue on another page, but time windows are never split.
        if district_heatmap_bundles:
            windows = district_heatmap_bundles
            page_count = max(1, (len(latest_district_rows) + 13) // 14)
            for heat_page in range(page_count):
                slide = prs.slides.add_slide(prs.slide_layouts[6])
                slide.background.fill.solid(); slide.background.fill.fore_color.rgb = color(WHITE)
                add_facility_heatmap(slide, latest_district_rows, windows, selected_label, heat_page, page_count, target)
                page += 1

    # Discussion and actions.
    slide = new_slide(prs, "Mentorship Discussion and Action Plan", "Complete together during the meeting; report signals do not establish the cause", area_label, report_end, page + 1); page += 1
    add_action_plan(slide, latest_rows, area_label)

    # Take-home messages.
    slide = new_slide(prs, "Take-Home Messages", f"{area_label} | latest report ending {report_end}", area_label, report_end, page + 1); page += 1
    flags_by_district = []
    for name, rows in by_district.items() if level == "region" else [(district, latest_rows)]:
        s = summary(rows)
        flags_by_district.append((name, s))
    worst = sorted(flags_by_district, key=lambda item: (-item[1]["active_share"], item[0].casefold()))[:3]
    worst_text = "; ".join(f"{n} ({pct(s['active_share'])})" for n, s in worst) if worst else "No district data"
    previous_bundles = [b for b in bundles[:-1] if b["rows"]]
    previous = summary(previous_bundles[-1]["rows"]) if previous_bundles else None
    change = f"Priority count changed from {fmt(previous['flagged'])} to {fmt(area['flagged'])} since the previous available report." if previous else "No prior report is available to compare."
    takeaways = [
        f"{fmt(area['facilities'])} facility records in the latest report; {pct(area['active_share'])} are labelled Active.",
        f"The median daily recording rate is {rate_pct(area['median_rate'])}; it measures recording behavior, not service quality.",
        f"{fmt(area['flagged'])} facilities need follow-up: {fmt(area['counts']['At risk'])} at risk, {fmt(area['counts']['Silent'])} silent and {fmt(area['counts']['Dropped off'])} dropped off.",
        change,
        f"Highest active-share districts in this scope: {worst_text}.",
        "Validate causes with facilities, agree named owners and due dates, and review actions after the next upload.",
    ]
    add_bullets(slide, takeaways, y=1.85, line_h=0.66, size=13)

    # Source and interpretation notes.
    slide = new_slide(prs, "Sources and Data Notes", "Figures are generated from the latest uploaded consistency reports at download time", area_label, report_end, page + 1)
    add_text(slide, "Reports included", 0.7, 1.75, 3.5, 0.35, 14, True, NAVY)
    names = [
        f"{report_label(b['report'])}: {b['report'].get('name', 'uploaded report')} | SHA-256 {str(b['report'].get('source_sha256') or 'not recorded')[:12]}"
        for b in bundles if not b["report"].get("missing")
    ]
    half = max(1, (len(names) + 1) // 2)
    for i, name in enumerate(names[:half]):
        add_text(slide, name, 0.75, 2.2 + i * 0.26, 5.8, 0.23, 8, False, INK)
    for i, name in enumerate(names[half:]):
        add_text(slide, name, 6.75, 2.2 + i * 0.26, 5.8, 0.23, 8, False, INK)
    notes = [
        "The January-July report is cumulative and uses legacy status categories. Its status mix is not directly comparable with later rolling reports.",
        f"All time-based visuals show all {len(bundles)} uploaded reports, using each report's values as reported. Rolling windows can overlap, and the January-July report uses legacy status definitions; treat these as source reports rather than independent weekly measurements.",
        "Dropped-off facilities have no recording rate in the current window; rate summaries exclude blank rates.",
        "Flagged status indicates a reporting follow-up need and does not establish the cause.",
        f"Ambiguous facility names ({len(ambiguous_names)}) are excluded from matched heatmaps but retained in report totals.",
        "Facility histories are matched by facility name and district; unmatched or absent rows are left blank in the heatmap.",
    ]
    latest_quality = latest_bundle["report"].get("quality", {})
    quality_details = []
    if latest_quality.get("verdict") == "Historical data only":
        quality_details.append("original workbook unavailable; source columns and date source are unverified")
    if latest_quality.get("unknown_statuses"):
        quality_details.append(f"{fmt(latest_quality['unknown_statuses'])} unrecognized status labels")
    if latest_quality.get("missing_optional_fields"):
        quality_details.append("optional fields missing: " + ", ".join(latest_quality["missing_optional_fields"]))
    if quality_details:
        notes.append("Latest-upload review: " + "; ".join(quality_details) + ".")
    add_bullets(slide, notes, x=0.75, y=4.85, w=11.9, line_h=0.28, size=7)

    slide = new_slide(prs, "Sources and Data Notes", "Unavailable periods are identified explicitly and are not estimated", area_label, report_end, page + 1); page += 1
    missing_periods = [report_label(b["report"]) for b in bundles if b["report"].get("missing")]
    notes = [
        "The latest downloaded deck uses the report windows stored in StatGate at generation time.",
        "No workbook was available for: " + (", ".join(missing_periods) if missing_periods else "none of the expected weekly windows in this reporting range."),
        "Daily recording rate is calculated from the reporting data and is not a measure of care quality or patient outcomes.",
        "Facility heatmap cells are matched by facility and district; a blank cell means no matched comparable value is available.",
    ]
    add_bullets(slide, notes, x=0.75, y=1.8, w=11.9, line_h=0.65, size=12)

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output.getvalue()
