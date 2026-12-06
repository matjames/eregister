"""Join latest eRegister facilities to the master list and render a point map."""
from __future__ import annotations

import csv
import io
import json
import math
import re
import unicodedata
from html import escape
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
MASTER_FACILITY_FILE = ROOT / "data" / "Master_facility" / "master-facility-list.csv"
STATUS_COLORS = {
    "Active": "#238636",
    "At risk": "#d59618",
    "Silent": "#e88732",
    "Dropped off": "#d64545",
    "Too new to assess": "#64748b",
    "Unknown": "#475569",
}


def _normalize(value: object, district: bool = False) -> str:
    text = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode("ascii").casefold()
    text = text.replace("health centre", "hc").replace("health center", "hc")
    words = re.sub(r"[^a-z0-9]+", " ", text).split()
    if district and words and words[-1] == "district":
        words.pop()
    return " ".join(words)


def normalize_facility_key(value: object, district: bool = False) -> str:
    """Expose the same matching normalization for cross-source facility joins."""
    return _normalize(value, district=district)


def _coordinates(row: dict) -> tuple[float, float] | None:
    try:
        latitude = float(row.get("latitude", ""))
        longitude = float(row.get("longitude", ""))
    except (TypeError, ValueError):
        return None
    if not math.isfinite(latitude) or not math.isfinite(longitude):
        return None
    if not (-90 <= latitude <= 90 and -180 <= longitude <= 180):
        return None
    if latitude == 0 and longitude == 0:
        return None
    return latitude, longitude


def _rate(value: object) -> float | None:
    try:
        rate = float(value)
    except (TypeError, ValueError):
        return None
    return rate if math.isfinite(rate) else None


def load_master_facilities(path: Path = MASTER_FACILITY_FILE) -> list[dict]:
    if not path.is_file():
        raise FileNotFoundError(f"Master facility list was not found: {path}")
    with path.open("r", encoding="utf-8-sig", newline="") as source:
        return list(csv.DictReader(source))


def match_eregister_facilities(report_rows: list[dict], master_rows: list[dict]) -> tuple[list[dict], list[dict], dict]:
    index: dict[tuple[str, str, str], dict[tuple[str, str, str], dict]] = {}
    for master in master_rows:
        facility_name = str(master.get("facility_name") or "").strip()
        short_name = str(master.get("short_name") or "").strip()
        names = {name for name in (facility_name, short_name) if name}
        if not names:
            continue
        coordinates = _coordinates(master)
        identifier = str(master.get("nhfr_identifier") or master.get("dhis2_id") or facility_name)
        identity = (identifier, str(coordinates[0]) if coordinates else "", str(coordinates[1]) if coordinates else "")
        candidate = {"coordinates": coordinates, "name": facility_name or short_name}
        for name in names:
            key = (
                _normalize(name),
                _normalize(master.get("region")),
                _normalize(master.get("district"), district=True),
            )
            index.setdefault(key, {})[identity] = candidate

    points = []
    unresolved = []
    counts = {
        "eregister_facilities": len(report_rows),
        "mapped": 0,
        "unmatched": 0,
        "missing_coordinates": 0,
        "ambiguous": 0,
    }
    for report in report_rows:
        key = (
            _normalize(report.get("facility")),
            _normalize(report.get("region")),
            _normalize(report.get("district"), district=True),
        )
        candidates = list(index.get(key, {}).values())
        coordinates = {item["coordinates"] for item in candidates if item["coordinates"] is not None}
        has_missing_coordinate_candidate = any(item["coordinates"] is None for item in candidates)
        reason = ""
        if not candidates:
            counts["unmatched"] += 1
            reason = "No exact master-list match"
        elif len(coordinates) > 1 or (coordinates and has_missing_coordinate_candidate):
            counts["ambiguous"] += 1
            reason = "Ambiguous master-list match"
        elif not coordinates:
            counts["missing_coordinates"] += 1
            reason = "Master-list match has no valid coordinates"
        else:
            latitude, longitude = next(iter(coordinates))
            point = {
                "facility": report.get("facility"),
                "region": report.get("region"),
                "district": report.get("district"),
                "status": report.get("status"),
                "rate": _rate(report.get("rate")),
                "latitude": latitude,
                "longitude": longitude,
            }
            points.append(point)
            counts["mapped"] += 1
        if reason:
            unresolved.append({
                "facility": report.get("facility"),
                "region": report.get("region"),
                "district": report.get("district"),
                "status": report.get("status"),
                "rate": report.get("rate"),
                "map_issue": reason,
            })
    return points, unresolved, counts


def _safe_csv_cell(value: object) -> str:
    text = str(value if value is not None else "")
    if re.match(r"^[\t\r\n ]*[=+\-@]", text):
        return "'" + text
    return text


def unresolved_facilities_csv(rows: list[dict]) -> bytes:
    output = io.StringIO(newline="")
    writer = csv.writer(output)
    writer.writerow(("Facility", "Region", "District", "eRegister status", "Daily rate", "Map issue"))
    for row in rows:
        writer.writerow(_safe_csv_cell(row.get(key)) for key in
                        ("facility", "region", "district", "status", "rate", "map_issue"))
    return output.getvalue().encode("utf-8-sig")


def build_facility_map_png(
    points: list[dict],
    counts: dict,
    area_label: str,
    report_window: str,
    boundary_layers: dict | None = None,
    boundary_metadata: dict | None = None,
) -> bytes:
    width, height = 1600, 760
    image = Image.new("RGB", (width, height), "#ffffff")
    draw = ImageDraw.Draw(image)
    boundary_layers = boundary_layers or {}
    boundary_metadata = boundary_metadata or {}

    def font(size: int):
        candidates = (
            Path("C:/Windows/Fonts/arial.ttf"),
            Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        )
        for candidate in candidates:
            if candidate.is_file():
                try:
                    return ImageFont.truetype(str(candidate), size=size)
                except OSError:
                    pass
        try:
            return ImageFont.load_default(size=size)
        except TypeError:
            return ImageFont.load_default()

    title_font, body_font, small_font = font(32), font(19), font(15)
    draw.text((60, 28), f"Facility locations and boundaries - {area_label}", fill="#1e3a5f", font=title_font)
    draw.text((60, 76), f"Latest eRegister window: {report_window or 'Unknown'}", fill="#526475", font=body_font)
    draw.text(
        (60, 108),
        f"Mapped {counts['mapped']:,} of {counts['eregister_facilities']:,} eRegister facilities | "
        f"Unmatched {counts['unmatched']:,} | Missing coordinates {counts['missing_coordinates']:,} | "
        f"Ambiguous {counts['ambiguous']:,}",
        fill="#526475",
        font=small_font,
    )

    left, top, right, bottom = 115, 160, 1535, 620
    boundary_coordinates = [
        coordinate
        for features in boundary_layers.values()
        for feature in features
        for ring in _geometry_rings(feature.get("geometry") or {})
        for coordinate in ring
    ]
    if boundary_coordinates:
        min_lon = min(point[0] for point in boundary_coordinates)
        max_lon = max(point[0] for point in boundary_coordinates)
        min_lat = min(point[1] for point in boundary_coordinates)
        max_lat = max(point[1] for point in boundary_coordinates)
    elif points:
        min_lat = min(point["latitude"] for point in points)
        max_lat = max(point["latitude"] for point in points)
        min_lon = min(point["longitude"] for point in points)
        max_lon = max(point["longitude"] for point in points)
        lat_span = max(max_lat - min_lat, 0.08)
        lon_span = max(max_lon - min_lon, 0.08)
        min_lat -= lat_span * 0.06
        max_lat += lat_span * 0.06
        min_lon -= lon_span * 0.06
        max_lon += lon_span * 0.06
    else:
        min_lat, max_lat, min_lon, max_lon = -1.6, 4.3, 29.5, 35.2

    mean_lat = math.radians((min_lat + max_lat) / 2)
    data_aspect = ((max_lon - min_lon) * math.cos(mean_lat)) / (max_lat - min_lat)
    box_width, box_height = right - left, bottom - top
    if data_aspect > box_width / box_height:
        plot_height = box_width / data_aspect
        top += (box_height - plot_height) / 2
        bottom = top + plot_height
    else:
        plot_width = box_height * data_aspect
        left += (box_width - plot_width) / 2
        right = left + plot_width

    for index in range(5):
        fraction = index / 4
        x = left + fraction * (right - left)
        y = top + fraction * (bottom - top)
        longitude = min_lon + fraction * (max_lon - min_lon)
        latitude = max_lat - fraction * (max_lat - min_lat)
        draw.line((x, top, x, bottom), fill="#e2e8f0", width=1)
        draw.line((left, y, right, y), fill="#e2e8f0", width=1)
        draw.text((x - 28, bottom + 7), f"{longitude:.2f}", fill="#64748b", font=small_font)
        draw.text((left - 72, y - 10), f"{latitude:.2f}", fill="#64748b", font=small_font)
    draw.rectangle((left, top, right, bottom), outline="#94a3b8", width=2)
    draw.text(((left + right) / 2 - 48, bottom + 34), "Longitude", fill="#475569", font=small_font)
    draw.text((25, top - 27), "Latitude", fill="#475569", font=small_font)

    boundary_colors = {
        1: "#153e75",
        2: "#52677e",
        3: "#8a9bad",
        4: "#c5ced8",
    }
    for level in sorted(boundary_layers, reverse=True):
        color = boundary_colors.get(int(level), "#94a3b8")
        line_width = 3 if int(level) == 1 else 2 if int(level) == 2 else 1
        for feature in boundary_layers[level]:
            for ring in _geometry_rings(feature.get("geometry") or {}):
                projected = [
                    (
                        left + (point[0] - min_lon) / (max_lon - min_lon) * (right - left),
                        bottom - (point[1] - min_lat) / (max_lat - min_lat) * (bottom - top),
                    )
                    for point in ring
                ]
                if len(projected) > 1:
                    draw.line(projected, fill=color, width=line_width)

    status_counts = {}
    for point in points:
        status = point.get("status") or "Unknown"
        status = status if status in STATUS_COLORS else "Unknown"
        status_counts[status] = status_counts.get(status, 0) + 1
        x = left + (point["longitude"] - min_lon) / (max_lon - min_lon) * (right - left)
        y = bottom - (point["latitude"] - min_lat) / (max_lat - min_lat) * (bottom - top)
        radius = 4
        draw.ellipse(
            (x - radius, y - radius, x + radius, y + radius),
            fill=STATUS_COLORS[status],
            outline="#ffffff",
            width=1,
        )

    legend_x, legend_y = 60, 690
    for status in STATUS_COLORS:
        if status not in status_counts:
            continue
        draw.ellipse((legend_x, legend_y + 3, legend_x + 14, legend_y + 17),
                     fill=STATUS_COLORS[status])
        label = f"{status} ({status_counts[status]:,})"
        draw.text((legend_x + 21, legend_y), label, fill="#334155", font=small_font)
        legend_x += int(draw.textlength(label, font=small_font)) + 48
    if boundary_layers:
        draw.text(
            (60, 714),
            f"Historical reference only: {boundary_metadata.get('boundary_vintage', '2020')} boundaries; "
            "not joined to eRegister totals; no parish polygons.",
            fill="#7c2d12",
            font=small_font,
        )
        attribution = (
            f"Source: {boundary_metadata.get('publisher', 'UBOS / WHO via HDX')} | "
            f"{boundary_metadata.get('license', 'CC BY 3.0 IGO')}"
        )
        draw.text((60, 738), attribution[:150], fill="#64748b", font=font(12))
    else:
        draw.text(
            (60, 730),
            "Facility points use master-list coordinates; boundary shapes are not available.",
            fill="#64748b",
            font=small_font,
        )

    output = io.BytesIO()
    image.save(output, format="PNG", optimize=True)
    return output.getvalue()


def _geometry_rings(geometry: dict) -> list:
    geometry_type = geometry.get("type")
    coordinates = geometry.get("coordinates", [])
    if geometry_type == "Polygon":
        return coordinates
    if geometry_type == "MultiPolygon":
        return [ring for polygon in coordinates for ring in polygon]
    return []


def build_facility_map(
    points: list[dict],
    counts: dict,
    report_window: str,
    unresolved_url: str,
    boundary_layers: dict | None = None,
    boundary_metadata: dict | None = None,
) -> bytes:
    points_json = json.dumps(points, ensure_ascii=False, allow_nan=False)
    points_json = points_json.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    colors_json = json.dumps(STATUS_COLORS)
    boundary_layers = boundary_layers or {}
    boundary_metadata = boundary_metadata or {}
    boundary_json = json.dumps(
        {
            str(level): {"type": "FeatureCollection", "features": features}
            for level, features in boundary_layers.items()
        },
        ensure_ascii=False,
        allow_nan=False,
        separators=(",", ":"),
    )
    boundary_json = boundary_json.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    boundary_metadata_json = json.dumps(boundary_metadata, ensure_ascii=False)
    boundary_metadata_json = boundary_metadata_json.replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
    stats = (
        f"<b>Latest eRegister window:</b> {escape(report_window or 'No report window available')}<br>"
        f"<b>eRegister facilities:</b> {counts['eregister_facilities']:,} &nbsp; "
        f"<b>Mapped:</b> {counts['mapped']:,}<br>"
        f"<b>Unmatched:</b> {counts['unmatched']:,} &nbsp; "
        f"<b>No coordinates:</b> {counts['missing_coordinates']:,} &nbsp; "
        f"<b>Ambiguous:</b> {counts['ambiguous']:,}<br>"
        f'<a href="{escape(unresolved_url, quote=True)}">Download facilities needing map review (CSV)</a><br>'
        f'<strong>Historical boundary reference:</strong> {escape(str(boundary_metadata.get("boundary_vintage") or "Not loaded"))}; '
        f'{escape(str(boundary_metadata.get("caveat") or "Boundary polygons are not joined to eRegister totals."))}<br>'
        f'<a href="{escape(str(boundary_metadata.get("source_url") or ""), quote=True)}">Boundary source and attribution</a> | '
        f'<a href="{escape(str(boundary_metadata.get("license_url") or ""), quote=True)}">{escape(str(boundary_metadata.get("license") or "Boundary license"))}</a><br>'
        "Background tiles are from OpenStreetMap; facility data stays in StatGate."
    )
    document = f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>eRegister facility map</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">
<link rel="stylesheet" href="https://unpkg.com/leaflet.markercluster@1.5.3/dist/MarkerCluster.css">
<link rel="stylesheet" href="https://unpkg.com/leaflet.markercluster@1.5.3/dist/MarkerCluster.Default.css">
<style>html,body,#map{{height:100%;margin:0}}.map-summary{{position:absolute;left:52px;top:10px;z-index:1000;max-width:370px;padding:10px 12px;background:#fff;border:1px solid #cbd5e1;border-radius:6px;box-shadow:0 1px 5px #64748b;font:12px/1.5 Arial,sans-serif}}.leaflet-control-layers{{max-height:70vh;overflow:auto}}</style>
</head><body><div id="map" role="application" aria-label="Map of eRegister facilities"></div>
<div class="map-summary">{stats}</div>
<script id="facility-points" type="application/json">{points_json}</script>
<script id="boundary-layers" type="application/json">{boundary_json}</script>
<script id="boundary-metadata" type="application/json">{boundary_metadata_json}</script>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<script src="https://unpkg.com/leaflet.markercluster@1.5.3/dist/leaflet.markercluster.js"></script>
<script>
const points=JSON.parse(document.getElementById('facility-points').textContent);
const colors={colors_json};
const boundaryData=JSON.parse(document.getElementById('boundary-layers').textContent);
const boundaryMetadata=JSON.parse(document.getElementById('boundary-metadata').textContent);
const map=L.map('map',{{preferCanvas:true,zoomControl:true}}).setView([1.37,32.29],7);
L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png',{{maxZoom:19,attribution:'&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors'}}).addTo(map);
function safeText(value){{const node=document.createElement('span');node.textContent=String(value??'');return node.innerHTML}}
function rateText(value){{if(value===null||value===undefined||value==='')return 'Not reported';let rate=Number(value);if(!Number.isFinite(rate))return 'Not reported';if(rate>1)rate/=100;return (rate*100).toFixed(1)+'%'}}
const boundaryOverlays={{}},statusOverlays={{}};
const boundaryColors={{'1':'#153e75','2':'#52677e','3':'#8a9bad','4':'#c5ced8'}};
for(const [level,collection] of Object.entries(boundaryData)){{
  const style={{color:boundaryColors[level]||'#64748b',weight:Number(level)<=2?2:1,fillColor:boundaryColors[level]||'#64748b',fillOpacity:0.035}};
  const boundary=L.geoJSON(collection,{{style:style,onEachFeature:(feature,shape)=>{{
    const properties=feature.properties||{{}};
    shape.bindTooltip(safeText(properties.name||properties.code||'Administrative boundary'));
    shape.bindPopup('<strong>'+safeText(properties.name||'Administrative boundary')+'</strong><br>'+safeText(properties.level_label||('ADM'+level))+'<br>Valid from: '+safeText(properties.valid_on||boundaryMetadata.boundary_vintage||'Unknown')+'<br>Historical reference only; not joined to eRegister totals.');
  }}}});
  const label=collection.features.length?collection.features[0].properties.level_label:('ADM'+level);
  const key=label+' ('+collection.features.length.toLocaleString()+')';
  boundaryOverlays[key]=boundary;
  if(Number(level)<=2)boundary.addTo(map);
}}
for(const point of points){{
  const status=colors[point.status]?point.status:'Unknown';
  if(!statusOverlays[status])statusOverlays[status]=L.markerClusterGroup({{maxClusterRadius:42,spiderfyOnMaxZoom:true}});
  const color=colors[status];
  const marker=L.circleMarker([point.latitude,point.longitude],{{radius:5,color:color,fillColor:color,fillOpacity:.85,weight:1}});
  marker.bindTooltip(safeText(point.facility||'Unknown facility'));
  marker.bindPopup('<strong>'+safeText(point.facility||'Unknown facility')+'</strong><br>'+safeText(point.district||'Unknown district')+', '+safeText(point.region||'Unknown region')+'<br>eRegister status: '+safeText(status)+'<br>Daily recording rate: '+rateText(point.rate));
  statusOverlays[status].addLayer(marker);
}}
const layers={{}};
for(const [label,layer] of Object.entries(boundaryOverlays))layers[label]=layer;
for(const [status,layer] of Object.entries(statusOverlays)){{layer.addTo(map);layers[status+' ('+layer.getLayers().length.toLocaleString()+')']=layer}}
if(Object.keys(layers).length)L.control.layers(null,layers,{{collapsed:false}}).addTo(map);
const visibleBounds=[];for(const point of points)visibleBounds.push([point.latitude,point.longitude]);
for(const layer of Object.values(boundaryOverlays)){{
  const bounds=layer.getBounds();
  if(bounds.isValid())visibleBounds.push(bounds.getSouthWest(),bounds.getNorthEast());
}}
if(visibleBounds.length)map.fitBounds(L.latLngBounds(visibleBounds),{{padding:[20,20]}});
</script></body></html>"""
    return document.encode("utf-8")
