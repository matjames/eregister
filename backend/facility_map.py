"""Join latest eRegister facilities to the master list and render a point map."""
from __future__ import annotations

import csv
import io
import math
import re
import unicodedata
from html import escape
from pathlib import Path
from urllib.parse import urlencode

import folium
from folium.plugins import MarkerCluster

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
                **report,
                "latitude": latitude,
                "longitude": longitude,
            }
            points.append(point)
            counts["mapped"] += 1
        if reason:
            unresolved.append({**report, "map_issue": reason})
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


def build_facility_map(points: list[dict], counts: dict, report_window: str, unresolved_url: str) -> bytes:
    map_view = folium.Map(
        location=(1.37, 32.29),
        zoom_start=7,
        tiles="OpenStreetMap",
        control_scale=True,
        prefer_canvas=True,
        width="100%",
        height="100vh",
    )
    grouped: dict[str, list[dict]] = {}
    for point in points:
        status = point.get("status") or "Unknown"
        grouped.setdefault(status if status in STATUS_COLORS else "Unknown", []).append(point)

    for status, rows in grouped.items():
        layer = folium.FeatureGroup(name=f"{status} ({len(rows):,})", show=True)
        cluster = MarkerCluster(
            name=status,
            options={"maxClusterRadius": 42, "spiderfyOnMaxZoom": True},
        ).add_to(layer)
        for row in rows:
            facility = escape(str(row.get("facility") or "Unknown facility"))
            district = escape(str(row.get("district") or "Unknown district"))
            region = escape(str(row.get("region") or "Unknown region"))
            rate = row.get("rate")
            try:
                rate_value = float(rate) if rate is not None else None
                if rate_value is not None and rate_value > 1:
                    rate_value /= 100
                rate_text = f"{rate_value:.1%}" if rate_value is not None and math.isfinite(rate_value) else "Not reported"
            except (TypeError, ValueError):
                rate_text = "Not reported"
            popup = (
                f"<strong>{facility}</strong><br>{district}, {region}<br>"
                f"eRegister status: {escape(str(row.get('status') or 'Unknown'))}<br>"
                f"Daily recording rate: {rate_text}"
            )
            folium.CircleMarker(
                location=(row["latitude"], row["longitude"]),
                radius=5,
                color=STATUS_COLORS.get(status, STATUS_COLORS["Unknown"]),
                fill=True,
                fill_color=STATUS_COLORS.get(status, STATUS_COLORS["Unknown"]),
                fill_opacity=0.85,
                weight=1,
                tooltip=facility,
                popup=folium.Popup(popup, max_width=300),
            ).add_to(cluster)
        layer.add_to(map_view)

    if points:
        map_view.fit_bounds([
            [min(row["latitude"] for row in points), min(row["longitude"] for row in points)],
            [max(row["latitude"] for row in points), max(row["longitude"] for row in points)],
        ], padding=(18, 18))
    folium.LayerControl(collapsed=False).add_to(map_view)
    stats = (
        f"<b>Latest eRegister window:</b> {escape(report_window or 'No report window available')}<br>"
        f"<b>eRegister facilities:</b> {counts['eregister_facilities']:,} &nbsp; "
        f"<b>Mapped:</b> {counts['mapped']:,}<br>"
        f"<b>Unmatched:</b> {counts['unmatched']:,} &nbsp; "
        f"<b>No coordinates:</b> {counts['missing_coordinates']:,} &nbsp; "
        f"<b>Ambiguous:</b> {counts['ambiguous']:,}<br>"
        f'<a href="{escape(unresolved_url, quote=True)}">Download facilities needing map review (CSV)</a><br>'
        "Locations are matched by facility name, region, and district. "
        "Background tiles are from OpenStreetMap; facility data stays in StatGate."
    )
    overlay = folium.Element(
        "<style>html,body{height:100%;margin:0}.folium-map{height:100vh!important}"
        ".map-summary{position:fixed;left:52px;top:10px;z-index:1000;max-width:370px;"
        "padding:10px 12px;background:#fff;border:1px solid #cbd5e1;border-radius:6px;"
        "box-shadow:0 1px 5px #64748b;font:12px/1.5 Arial,sans-serif}</style>"
        f'<div class="map-summary">{stats}</div>'
    )
    map_view.get_root().html.add_child(overlay)
    return map_view.get_root().render().encode("utf-8")
