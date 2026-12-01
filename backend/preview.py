"""Render generated StatGate PowerPoint slides as SVG for an in-browser preview."""
from __future__ import annotations

from base64 import b64encode
from html import escape
from io import BytesIO
import json
import math

from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN

EMU_PER_INCH = 914400
PX_PER_INCH = 96


def _color(value, default):
    try:
        return "#" + str(value.rgb)
    except (AttributeError, TypeError):
        return default


def _wrap(text, max_chars):
    result = []
    for raw in str(text).splitlines() or [""]:
        words = raw.split()
        line = ""
        for word in words:
            if line and len(line) + len(word) + 1 > max_chars:
                result.append(line)
                line = word
            else:
                line = (line + " " + word).strip()
        result.append(line)
    return result or [""]


def _text_svg(tf, x, y, w, h, default_size=14, default_color="#263746"):
    try:
        margin = tf.margin_left / EMU_PER_INCH * PX_PER_INCH
    except Exception:
        margin = 3
    try:
        top = tf.margin_top / EMU_PER_INCH * PX_PER_INCH
    except Exception:
        top = 2
    out, cy = [], y + top
    for para in tf.paragraphs:
        runs = para.runs
        text = "".join(r.text for r in runs)
        if not text:
            continue
        run = runs[0] if runs else None
        try:
            size = run.font.size.pt * PX_PER_INCH / 72 if run.font.size else default_size
        except Exception:
            size = default_size
        try:
            shade = _color(run.font.color, default_color) if run else default_color
        except Exception:
            shade = default_color
        try:
            bold = bool(run.font.bold)
        except Exception:
            bold = False
        try:
            family = escape(run.font.name or "Arial") if run else "Arial"
        except Exception:
            family = "Arial"
        try:
            align = para.alignment
        except Exception:
            align = None
        anchor = "middle" if align == PP_ALIGN.CENTER else "end" if align == PP_ALIGN.RIGHT else "start"
        tx = x + margin if anchor == "start" else x + w / 2 if anchor == "middle" else x + w - margin
        chars = max(5, int((w - margin * 2) / max(size * .53, 4)))
        for line in _wrap(text, chars):
            if cy > y + h:
                break
            out.append(f'<text x="{tx:.1f}" y="{cy + size:.1f}" text-anchor="{anchor}" font-family="{family},Arial,sans-serif" font-size="{size:.1f}" fill="{shade}" font-weight="{700 if bold else 400}">{escape(line)}</text>')
            cy += size * 1.25
    return "".join(out)


def _chart_svg(chart, x, y, w, h):
    series = list(chart.series)
    colors = []
    for i, item in enumerate(series):
        try:
            colors.append(_color(item.format.line.color, ["#258675", "#276696"][i % 2]))
        except Exception:
            colors.append(["#258675", "#276696"][i % 2])
    out = []
    if chart.chart_type == XL_CHART_TYPE.DOUGHNUT:
        values = list(series[0].values) if series else []
        categories = [str(c.label) for c in chart.plots[0].categories]
        point_colors = []
        for i, point in enumerate(series[0].points if series else []):
            try:
                point_colors.append(_color(point.format.fill.fore_color, ["#258675", "#e8a43b", "#e06b71", "#c00000", "#8796a5", "#b8c1ca"][i % 6]))
            except Exception:
                point_colors.append(["#258675", "#e8a43b", "#e06b71", "#c00000", "#8796a5", "#b8c1ca"][i % 6])
        total = sum(float(v or 0) for v in values) or 1
        cx, cy, radius = x + w / 2, y + h * .5, min(w * .32, h * .42)
        circumference = 2 * 3.141592653589793 * radius
        offset = 0
        hole = 0.58
        try:
            hole = chart.plots[0].hole_size / 100
        except Exception:
            pass
        angle = -3.141592653589793 / 2
        for i, value in enumerate(values):
            portion = float(value or 0) / total
            if portion:
                dash = circumference * portion
                col = point_colors[i] if i < len(point_colors) else "#258675"
                out.append(f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{radius:.1f}" fill="none" stroke="{col}" stroke-width="{radius*2*(1-hole):.1f}" stroke-dasharray="{dash:.2f} {circumference-dash:.2f}" stroke-dashoffset="{-offset:.2f}" transform="rotate(-90 {cx:.1f} {cy:.1f})"/>')
                offset += dash
            if portion >= .025:
                mid = angle + portion * 3.141592653589793
                label_radius = radius * (1 + hole) / 2
                lx = cx + label_radius * math.cos(mid)
                ly = cy + label_radius * math.sin(mid)
                out.append(f'<text x="{lx:.1f}" y="{ly+3:.1f}" text-anchor="middle" font-family="Arial" font-size="8" font-weight="700" fill="#ffffff" stroke="#263746" stroke-width="1" stroke-opacity=".55" paint-order="stroke">{portion:.0%}</text>')
            angle += portion * 2 * 3.141592653589793
        out.append(f'<text x="{cx:.1f}" y="{cy+5:.1f}" text-anchor="middle" font-family="Arial" font-size="20" font-weight="700" fill="#263746">{int(total):,}</text>')
        out.append(f'<text x="{cx:.1f}" y="{cy+17:.1f}" text-anchor="middle" font-family="Arial" font-size="7" font-weight="600" letter-spacing=".7" fill="#78849a">FACILITIES</text>')
        return "".join(out)
    if chart.chart_type == XL_CHART_TYPE.LINE:
        cats = [str(c.label) for c in chart.plots[0].categories]
        left, right, top, bottom = x + 38, x + w - 10, y + 18, y + h - 52
        for tick in (0, 20, 40, 60, 80, 100):
            yy = bottom - (bottom-top) * tick / 100
            out.append(f'<line x1="{left:.1f}" y1="{yy:.1f}" x2="{right:.1f}" y2="{yy:.1f}" stroke="#d9e1e8" stroke-width="1"/><text x="{left-6:.1f}" y="{yy+3:.1f}" text-anchor="end" font-family="Arial" font-size="9" fill="#637381">{tick}%</text>')
        line_values = [list(item.values) for item in series]
        above_series = []
        for i in range(len(cats)):
            pair = [values[i] if i < len(values) else None for values in line_values]
            if pair[0] is None:
                above_series.append(1 if pair[1] is not None else 0)
            elif pair[1] is None or float(pair[0]) >= float(pair[1]):
                above_series.append(0)
            else:
                above_series.append(1)
        for si, item in enumerate(series):
            vals = line_values[si]
            segments, current = [], []
            for i, value in enumerate(vals):
                if value is None:
                    if current: segments.append(current); current=[]
                    continue
                px = left + (right-left) * i / max(1, len(cats)-1)
                py = bottom - (bottom-top) * max(0, min(100, float(value))) / 100
                current.append((px,py))
            if current: segments.append(current)
            for points in segments:
                if len(points)>1:
                    out.append(f'<polyline points="{" ".join(f"{px:.1f},{py:.1f}" for px,py in points)}" fill="none" stroke="{colors[si]}" stroke-width="2.4"/>')
                for px,py in points:
                    out.append(f'<circle cx="{px:.1f}" cy="{py:.1f}" r="3" fill="{colors[si]}"/>')
            for i, value in enumerate(vals):
                if value is None:
                    continue
                px = left + (right-left) * i / max(1, len(cats)-1)
                py = bottom - (bottom-top) * max(0, min(100, float(value))) / 100
                label_y = py - 7 if si == above_series[i] else py + 14
                out.append(f'<text x="{px:.1f}" y="{label_y:.1f}" text-anchor="middle" font-family="Arial" font-size="8" font-weight="600" fill="{colors[si]}">{float(value):.1f}%</text>')
        for i, label in enumerate(cats):
            if len(cats) > 12 and i % 2:
                continue
            px = left + (right-left) * i / max(1, len(cats)-1)
            out.append(f'<text x="{px:.1f}" y="{bottom+13:.1f}" text-anchor="middle" font-family="Arial" font-size="8" fill="#263746">{escape(label)}</text>')
        for i,item in enumerate(series):
            lx=x+45+i*175; ly=y+h-9
            out.append(f'<line x1="{lx:.1f}" y1="{ly-3:.1f}" x2="{lx+18:.1f}" y2="{ly-3:.1f}" stroke="{colors[i]}" stroke-width="3"/><text x="{lx+23:.1f}" y="{ly:.1f}" font-family="Arial" font-size="9" fill="#263746">{escape(item.name)}</text>')
        return "".join(out)
    return ""


def slide_svg(slide, width=1280, height=720):
    presentation = slide.part.package.presentation_part.presentation
    sx = width / (presentation.slide_width / EMU_PER_INCH * PX_PER_INCH)
    sy = height / (presentation.slide_height / EMU_PER_INCH * PX_PER_INCH)
    out = [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {width} {height}" role="img"><rect width="100%" height="100%" fill="#ffffff"/>']
    for shape in slide.shapes:
        if shape.name.startswith("_statgate_chart_label"):
            continue
        x = shape.left / EMU_PER_INCH * PX_PER_INCH * sx
        y = shape.top / EMU_PER_INCH * PX_PER_INCH * sy
        w = shape.width / EMU_PER_INCH * PX_PER_INCH * sx
        h = shape.height / EMU_PER_INCH * PX_PER_INCH * sy
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                data = b64encode(shape.image.blob).decode("ascii")
                out.append(f'<image x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" preserveAspectRatio="xMidYMid meet" href="data:{shape.image.content_type};base64,{data}"/>')
            except Exception:
                pass
            continue
        if getattr(shape, "has_table", False):
            table = shape.table
            yy = y
            for ri, row in enumerate(table.rows):
                xx = x
                for ci, cell in enumerate(row.cells):
                    cw = table.columns[ci].width / EMU_PER_INCH * PX_PER_INCH * sx
                    ch = row.height / EMU_PER_INCH * PX_PER_INCH * sy
                    fill = _color(cell.fill.fore_color, "#ffffff")
                    out.append(f'<rect x="{xx:.1f}" y="{yy:.1f}" width="{cw:.1f}" height="{ch:.1f}" fill="{fill}" stroke="#d9e1e8" stroke-width=".7"/>')
                    out.append(_text_svg(cell.text_frame, xx + 3, yy + 2, cw - 6, ch - 4, 11, "#ffffff" if ri == 0 else "#263746"))
                    xx += cw
                yy += row.height / EMU_PER_INCH * PX_PER_INCH * sy
            continue
        if shape.shape_type == MSO_SHAPE_TYPE.LINE:
            try:
                stroke = _color(shape.line.color, "#d9e1e8")
            except Exception:
                stroke = "#d9e1e8"
            out.append(f'<line x1="{x:.1f}" y1="{y:.1f}" x2="{x + w:.1f}" y2="{y + h:.1f}" stroke="{stroke}" stroke-width="2"/>')
            continue
        if getattr(shape, "has_chart", False):
            out.append(_chart_svg(shape.chart, x, y, w, h))
            continue
        try:
            fill = _color(shape.fill.fore_color, "none") if shape.fill.type is not None else "none"
        except Exception:
            fill = "none"
        try:
            stroke = _color(shape.line.color, "none") if shape.line.fill.type is not None else "none"
        except Exception:
            stroke = "none"
        kind = None
        if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
            kind = "ellipse" if "OVAL" in str(shape.auto_shape_type) else "rect"
        if kind == "ellipse":
            out.append(f'<ellipse cx="{x + w / 2:.1f}" cy="{y + h / 2:.1f}" rx="{w / 2:.1f}" ry="{h / 2:.1f}" fill="{fill}" stroke="{stroke}"/>')
        elif kind == "rect":
            out.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{w:.1f}" height="{h:.1f}" fill="{fill}" stroke="{stroke}"/>')
        if getattr(shape, "has_text_frame", False):
            out.append(_text_svg(shape.text_frame, x, y, w, h))
    out.append("</svg>")
    return "".join(out)


def preview_html(pptx_bytes):
    prs = Presentation(BytesIO(pptx_bytes))
    slides = [slide_svg(slide) for slide in prs.slides]
    slide_json = json.dumps(slides).replace("</", "<\\/")
    return f'''<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>StatGate presentation preview</title><style>*{{box-sizing:border-box}}body{{margin:0;background:#edf1f4;color:#263746;font:14px Arial,sans-serif}}header{{height:52px;background:#276696;color:white;display:flex;align-items:center;justify-content:space-between;padding:0 18px}}main{{max-width:1200px;margin:auto;padding:18px}}.toolbar{{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px}}button{{border:1px solid #cbd5dc;background:white;color:#276696;border-radius:3px;padding:8px 14px;font-weight:600;cursor:pointer}}button:disabled{{opacity:.45;cursor:default}}#counter{{color:#526574;font-size:12px}}.frame{{background:white;border:1px solid #cbd5dc;box-shadow:0 3px 14px #26374620;aspect-ratio:16/9;width:100%;overflow:hidden}}svg{{display:block;width:100%;height:100%}}.hint{{color:#71808c;font-size:11px;margin-top:9px}}@media(max-width:600px){{main{{padding:10px}}header{{height:46px}}}}</style></head><body><header><strong>StatGate · Presentation preview</strong><span id="total"></span></header><main><div class="toolbar"><button id="prev">← Previous</button><span id="counter"></span><button id="next">Next →</button></div><div class="frame" id="frame"></div><div class="hint">Preview of the generated PowerPoint. Use the arrows to review slides; download the PowerPoint from StatGate when ready.</div></main><script>const slides={slide_json};let index=0;const frame=document.getElementById('frame'),counter=document.getElementById('counter'),prev=document.getElementById('prev'),next=document.getElementById('next');function draw(){{frame.innerHTML=slides[index];counter.textContent='Slide '+(index+1)+' of '+slides.length;prev.disabled=index===0;next.disabled=index===slides.length-1;document.getElementById('total').textContent=slides.length+' slides'}}prev.onclick=()=>{{if(index){{index--;draw()}}}};next.onclick=()=>{{if(index<slides.length-1){{index++;draw()}}}};document.addEventListener('keydown',e=>{{if(e.key==='ArrowLeft')prev.click();if(e.key==='ArrowRight')next.click()}});draw();</script></body></html>'''
