"""Database-fed administrative choropleths and reproducible map exports."""
from __future__ import annotations

import csv
import io
import math
import re
from html import escape
from statistics import median

from PIL import Image, ImageDraw, ImageFont

from admin_boundaries import REPORT_DISTRICT_TO_BOUNDARY_NAME, _normalized_name
from facility_map import _safe_csv_cell

FLAGGED_STATUSES = {"At risk", "Silent", "Dropped off"}
NO_DATA_COLOR = "#d9e1e8"
MAP_TARGET = 0.8
BAND_COLORS = {
    "no_data": NO_DATA_COLOR,
    "red": "#c43c39",
    "amber": "#f3b64b",
    "green": "#39835a",
    "none": "#e3f0e7",
    "low": "#fee08b",
    "middle": "#fdae61",
    "high": "#d73027",
    "relative_low": "#d7eef2",
    "relative_middle": "#71b7bd",
    "relative_high": "#28628a",
}
FACILITY_STATUS_COLORS = {
    "Active": "#176b3a",
    "At risk": "#e69100",
    "Silent": "#536b8a",
    "Dropped off": "#c1262e",
    "Too new to assess": "#7656a8",
    "Unknown": "#68737d",
}
FACILITY_STATUS_ORDER = (
    "Active", "At risk", "Silent", "Dropped off", "Too new to assess", "Unknown"
)

METRIC_SPECS = {
    "active_share": {
        "label": "% Active facilities",
        "kind": "target",
        "definition": "Active facilities divided by all facilities in the selected report area.",
        "unit": "percent",
    },
    "median_rate": {
        "label": "Median daily recording rate",
        "kind": "target",
        "definition": "Median daily recording rate among facilities with a reported rate.",
        "unit": "percent",
    },
    "flagged_count": {
        "label": "Flagged facilities",
        "kind": "burden",
        "definition": "Count of facilities labelled At risk, Silent, or Dropped off.",
        "rule": "Zero burden is separate; positive area counts are split into relative terciles.",
        "unit": "count",
    },
    "flagged_share": {
        "label": "Flagged facilities (%)",
        "kind": "burden",
        "definition": "Flagged facilities divided by all facilities in the selected report area.",
        "rule": "Zero burden is separate; positive area shares are split into relative terciles.",
        "unit": "percent",
    },
    "newly_dropped_count": {
        "label": "Newly dropped facilities",
        "kind": "burden",
        "requires_comparison": True,
        "definition": (
            "Count newly labelled Dropped off among facilities matched to the previous "
            "non-overlapping report window."
        ),
        "rule": "Zero is separate; positive area counts are split into relative terciles.",
        "unit": "count",
    },
    "newly_dropped_share": {
        "label": "Newly dropped facilities (%)",
        "kind": "burden",
        "requires_comparison": True,
        "definition": (
            "Newly dropped facilities divided by facilities matched to the previous "
            "non-overlapping report window."
        ),
        "rule": "Zero is separate; positive area shares are split into relative terciles.",
        "unit": "percent",
    },
    "clients_per_recorded_day": {
        "label": "Median clients per recorded day",
        "kind": "relative",
        "definition": (
            "Median clients per recorded day across facilities with a reported value; "
            "not a total client count."
        ),
        "rule": "Lowest, middle, and highest thirds of area values; ties remain together.",
        "unit": "number",
    },
    "rate_change_points": {
        "label": "Median rate change (percentage points)",
        "kind": "relative",
        "definition": (
            "Median daily-rate change from the previous non-overlapping report window, "
            "in percentage points."
        ),
        "rule": "Lowest, middle, and highest thirds of area values; ties remain together.",
        "unit": "points",
    },
}


def rate_as_fraction(value):
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(result):
        return None
    if result > 1:
        result /= 100
    return result


def _finite_number(value):
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def _district_join_key(value):
    normalized = _normalized_name(value, district=True)
    return REPORT_DISTRICT_TO_BOUNDARY_NAME.get(normalized, normalized)


def _area_key(row, level):
    if level == "region":
        return str(row.get("region") or "").strip().casefold()
    return (
        str(row.get("region") or "").strip().casefold(),
        str(row.get("district") or "").strip().casefold(),
    )


def _rate_change(current, previous):
    current_rate = rate_as_fraction(current.get("rate"))
    previous_rate = rate_as_fraction(previous.get("rate"))
    if current_rate is None or previous_rate is None:
        return None
    return (current_rate - previous_rate) * 100


def _area_value(rows, metric, comparison_available):
    spec = METRIC_SPECS[metric]
    facility_count = len(rows)
    flagged_count = sum(row.get("status") in FLAGGED_STATUSES for row in rows)

    if not facility_count:
        return None, 0, 0

    if metric == "active_share":
        return sum(row.get("status") == "Active" for row in rows) / facility_count, facility_count, 0
    if metric == "median_rate":
        values = [value for row in rows if (value := rate_as_fraction(row.get("rate"))) is not None]
        return (median(values) if values else None), len(values), 0
    if metric == "flagged_count":
        return flagged_count, facility_count, 0
    if metric == "flagged_share":
        return flagged_count / facility_count, facility_count, 0
    if spec.get("requires_comparison"):
        comparable = (
            [row for row in rows if row.get("previous_status") not in (None, "")]
            if comparison_available else []
        )
        dropped = sum(
            row.get("status") == "Dropped off"
            and row.get("previous_status") != "Dropped off"
            for row in comparable
        )
        denominator = len(comparable)
        if not denominator:
            return None, 0, 0
        value = dropped / denominator if metric == "newly_dropped_share" else dropped
        return value, denominator, denominator
    if metric == "clients_per_recorded_day":
        values = [
            value for row in rows
            if (value := _finite_number(row.get("clients_per_recorded_day"))) is not None
        ]
        return (median(values) if values else None), len(values), 0
    if metric == "rate_change_points":
        values = [
            value for row in rows
            if (value := _finite_number(row.get("rate_change_points"))) is not None
        ]
        return (median(values) if values else None), len(values), 0
    raise ValueError(f"Unsupported choropleth metric: {metric}")


def _geometry_polygons(geometry):
    if not isinstance(geometry, dict):
        return []
    if geometry.get("type") == "Polygon":
        return [geometry.get("coordinates") or []]
    if geometry.get("type") == "MultiPolygon":
        return geometry.get("coordinates") or []
    return []


def _tercile_band(value, values):
    if not values:
        return "no_data"
    lower_count = sum(item < value for item in values)
    equal_count = sum(item == value for item in values)
    midpoint_percentile = (lower_count + equal_count / 2) / len(values)
    if midpoint_percentile <= 1 / 3:
        return "low"
    if midpoint_percentile <= 2 / 3:
        return "middle"
    return "high"


def _band_records(areas, metric, target):
    spec = METRIC_SPECS[metric]
    values = [area["value"] for area in areas if area["value"] is not None]
    positive = [area["value"] for area in areas if area["value"] is not None and area["value"] > 0]
    legends = []
    if spec["kind"] == "target":
        if target >= 0.6:
            legends = [
                {"band": "red", "label": "Red: <60%", "color": BAND_COLORS["red"]},
                {"band": "amber", "label": f"Amber: 60% to <{target:.1%}", "color": BAND_COLORS["amber"]},
                {"band": "green", "label": f"Green: ≥{target:.1%} target", "color": BAND_COLORS["green"]},
            ]
        else:
            legends = [
                {"band": "red", "label": f"Red: <{target:.1%} target", "color": BAND_COLORS["red"]},
                {"band": "amber", "label": f"Amber: {target:.1%} to <60%", "color": BAND_COLORS["amber"]},
                {"band": "green", "label": "Green: ≥60% (minimum threshold)", "color": BAND_COLORS["green"]},
            ]
        for area in areas:
            value = area["value"]
            if value is None:
                area["band"] = "no_data"
            elif target >= 0.6:
                area["band"] = "red" if value < 0.6 else "amber" if value < target else "green"
            else:
                area["band"] = "red" if value < target else "amber" if value < 0.6 else "green"
    elif spec["kind"] == "burden":
        legends = [
            {"band": "none", "label": "No flagged facilities", "color": BAND_COLORS["none"]},
            {"band": "low", "label": "Lower third of positive burden", "color": BAND_COLORS["low"]},
            {"band": "middle", "label": "Middle third of positive burden", "color": BAND_COLORS["middle"]},
            {"band": "high", "label": "Highest third of positive burden", "color": BAND_COLORS["high"]},
        ]
        for area in areas:
            value = area["value"]
            area["band"] = (
                "no_data" if value is None else
                "none" if value == 0 else
                _tercile_band(value, positive)
            )
    else:
        legends = [
            {"band": "low", "label": "Lowest third", "color": BAND_COLORS["relative_low"]},
            {"band": "middle", "label": "Middle third", "color": BAND_COLORS["relative_middle"]},
            {"band": "high", "label": "Highest third", "color": BAND_COLORS["relative_high"]},
        ]
        for area in areas:
            value = area["value"]
            area["band"] = "no_data" if value is None else _tercile_band(value, values)

    for area in areas:
        band = area["band"]
        area["band_label"] = (
            "No data" if band == "no_data" else
            next((item["label"] for item in legends if item["band"] == band), band)
        )
    legends.append({"band": "no_data", "label": "No data", "color": NO_DATA_COLOR})
    return legends


def _metric_band_rule(metric, target):
    if METRIC_SPECS[metric]["kind"] == "target":
        if target >= 0.6:
            return f"Red <60%; Amber 60% to <{target:.1%}; Green ≥{target:.1%} target."
        return (
            f"Red <{target:.1%} target; Amber {target:.1%} to <60%; "
            "Green ≥60% (minimum threshold)."
        )
    return METRIC_SPECS[metric]["rule"]


def build_choropleth_payload(
    report_rows,
    area_catalog_rows,
    district_features,
    level,
    metric,
    report_window,
    window_end,
    region_filter="",
    district_filter="",
    target=MAP_TARGET,
    comparison_available=True,
    facility_counts=None,
    facility_points=None,
    boundary_metadata=None,
):
    if level not in ("district", "region"):
        raise ValueError("Map level must be District or Region.")
    if metric not in METRIC_SPECS:
        raise ValueError("Choose a supported choropleth metric.")
    try:
        target = float(target)
    except (TypeError, ValueError) as exc:
        raise ValueError("The daily recording target must be a percentage from 0 to 100%.") from exc
    if not math.isfinite(target) or not 0 < target <= 1:
        raise ValueError("The daily recording target must be greater than 0 and no more than 100%.")

    catalog = {}
    district_keys = {}
    for row in [*area_catalog_rows, *report_rows]:
        region = str(row.get("region") or "").strip()
        district = str(row.get("district") or "").strip()
        if not region or (level == "district" and not district):
            continue
        if district_filter and district.casefold() != district_filter.casefold():
            continue
        key = _area_key({"region": region, "district": district}, level)
        if region_filter and region.casefold() != region_filter.casefold():
            continue
        catalog.setdefault(key, {
            "level": level,
            "area": region if level == "region" else district,
            "region": region,
            "district": district if level == "district" else "",
            "value": None,
            "denominator": 0,
            "facility_count": 0,
            "geometry": None,
            "boundary_status": "No matching boundary",
            "boundary_name": "",
        })
        if district:
            district_keys.setdefault(_district_join_key(district), set()).add(
                (region.casefold(), district.casefold())
            )

    if not catalog:
        raise ValueError("No map areas are available in the selected report window.")

    grouped_rows = {}
    for row in report_rows:
        region = str(row.get("region") or "").strip()
        district = str(row.get("district") or "").strip()
        if not region or (level == "district" and not district):
            continue
        if district_filter and district.casefold() != district_filter.casefold():
            continue
        if region_filter and region.casefold() != region_filter.casefold():
            continue
        key = _area_key({"region": region, "district": district}, level)
        if key in catalog:
            grouped_rows.setdefault(key, []).append(row)

    comparison_available = bool(comparison_available)
    for key, area in catalog.items():
        rows = grouped_rows.get(key, [])
        area["facility_count"] = len(rows)
        area["value"], area["denominator"], area["comparable_facilities"] = _area_value(
            rows, metric, comparison_available
        )
        area["data_state"] = "Data" if area["value"] is not None else "No data"
        area["no_data_reason"] = (
            "No records for this area in the selected report window."
            if not rows else
            "No comparable prior report records."
            if METRIC_SPECS[metric].get("requires_comparison")
            and not area["comparable_facilities"] else
            "No facilities have a value for this measure."
            if area["value"] is None else ""
        )

    if level == "district":
        for feature in district_features:
            properties = feature.get("properties") or {}
            source_name = str(properties.get("name") or "").strip()
            keys = district_keys.get(_district_join_key(source_name), set())
            if len(keys) != 1:
                continue
            area = catalog[next(iter(keys))]
            area["geometry"] = feature.get("geometry")
            area["boundary_status"] = "Matched"
            area["boundary_name"] = source_name
            area["boundary_id"] = feature.get("id", "")
    else:
        region_geometries = {key: [] for key in catalog}
        region_source_districts = {key: [] for key in catalog}
        for feature in district_features:
            properties = feature.get("properties") or {}
            source_name = str(properties.get("name") or "").strip()
            keys = district_keys.get(_district_join_key(source_name), set())
            if len(keys) != 1:
                continue
            district_key = next(iter(keys))
            region_key = district_key[0]
            if region_key not in catalog:
                continue
            geometry = feature.get("geometry") or {}
            polygons = _geometry_polygons(geometry)
            region_geometries[region_key].extend(polygons)
            region_source_districts[region_key].append(source_name)
        for key, area in catalog.items():
            polygons = region_geometries[key]
            if polygons:
                area["geometry"] = {"type": "MultiPolygon", "coordinates": polygons}
                area["boundary_status"] = "Grouped district polygons"
                area["boundary_name"] = "; ".join(sorted(region_source_districts[key]))

    areas = sorted(
        catalog.values(),
        key=lambda area: (
            area["region"].casefold(),
            area["area"].casefold(),
        ),
    )
    legends = _band_records(areas, metric, target)
    spec = METRIC_SPECS[metric]
    matched_areas = sum(bool(area.get("geometry")) for area in areas)
    missing_areas = [area for area in areas if not area.get("geometry")]
    mapped_facilities = []
    for point in facility_points or []:
        latitude = _finite_number(point.get("latitude"))
        longitude = _finite_number(point.get("longitude"))
        if latitude is None or longitude is None:
            continue
        if not -90 <= latitude <= 90 or not -180 <= longitude <= 180:
            continue
        status = str(point.get("status") or "Unknown")
        if status not in FACILITY_STATUS_COLORS:
            status = "Unknown"
        mapped_facilities.append({
            "facility": str(point.get("facility") or "Unknown facility"),
            "region": str(point.get("region") or ""),
            "district": str(point.get("district") or ""),
            "status": status,
            "rate": rate_as_fraction(point.get("rate")),
            "latitude": latitude,
            "longitude": longitude,
        })
    mapped_facilities.sort(key=lambda point: (
        point["region"].casefold(),
        point["district"].casefold(),
        point["facility"].casefold(),
        point["latitude"],
        point["longitude"],
    ))
    facility_status_counts = {
        status: sum(point["status"] == status for point in mapped_facilities)
        for status in FACILITY_STATUS_ORDER
        if any(point["status"] == status for point in mapped_facilities)
    }
    map_filter = " / ".join(
        value for value in (region_filter, district_filter) if value
    ) or "All report regions"
    source_metadata = dict(boundary_metadata or {})
    return {
        "areas": areas,
        "legend": legends,
        "level": level,
        "metric": metric,
        "metric_label": spec["label"],
        "metric_definition": spec["definition"],
        "band_rule": _metric_band_rule(metric, target),
        "target": target,
        "title": f"{level.title()} choropleth — {spec['label']}",
        "report_window": report_window or "Unknown report window",
        "window_end": window_end or "",
        "region_filter": region_filter,
        "district_filter": district_filter,
        "filter_context": map_filter,
        "comparison_available": comparison_available,
        "mapped_areas": matched_areas,
        "total_areas": len(areas),
        "missing_boundary_areas": len(missing_areas),
        "missing_boundary_names": [area["area"] for area in missing_areas],
        "facility_counts": dict(facility_counts or {}),
        "facility_points": mapped_facilities,
        "facility_status_counts": facility_status_counts,
        "boundary_metadata": source_metadata,
        "provisional_note": source_metadata.get(
            "caveat",
            "Use provisional boundaries as geographic context only.",
        ),
        "interpretation_note": (
            "Metrics use report rows across all regions and the selected report-window and area filters. "
            "A no-data area is not zero."
        ),
    }


def _format_value(payload, area):
    value = area.get("value")
    if value is None:
        return "No data"
    unit = METRIC_SPECS[payload["metric"]]["unit"]
    if unit == "percent":
        return f"{value * 100:.1f}%"
    if unit == "count":
        return f"{value:,.0f}"
    if unit == "points":
        return f"{value:+.1f} pts"
    return f"{value:,.1f}"


def _format_facility_counts(counts):
    counts = counts or {}
    return (
        f"Facilities {counts.get('eregister_facilities', 0):,} | "
        f"Mapped {counts.get('mapped', 0):,} | "
        f"Unmatched {counts.get('unmatched', 0):,} | "
        f"Missing coordinates {counts.get('missing_coordinates', 0):,} | "
        f"Ambiguous {counts.get('ambiguous', 0):,}"
    )


def choropleth_csv(payload):
    output = io.StringIO(newline="")
    writer = csv.writer(output)
    writer.writerow((
        "Report window", "Window end", "Map title", "Map level", "Metric",
        "Metric definition", "Band rule", "Legend", "Filter context",
        "Boundary vintage", "Boundary source",
        "Boundary publisher", "Boundary license", "Boundary license reference",
        "Boundary caveat", "Report facility rows", "Mapped facilities", "Unmatched facilities",
        "Facilities missing coordinates", "Ambiguous facility matches", "Area",
        "Report region", "Metric value", "Display value", "Band", "Facilities",
        "Denominator", "Boundary status", "Boundary name", "No-data reason",
        "Mapped facility points", "Facility point legend",
    ))
    counts = payload.get("facility_counts") or {}
    metadata = payload.get("boundary_metadata") or {}
    legend = "; ".join(
        f"{item['label']} ({item['color']})" for item in payload["legend"]
    )
    point_legend = "; ".join(
        f"{status}: {count:,}"
        for status, count in (payload.get("facility_status_counts") or {}).items()
    )
    for area in payload["areas"]:
        writer.writerow(_safe_csv_cell(value) for value in (
            payload["report_window"], payload["window_end"], payload["title"],
            payload["level"], payload["metric_label"], payload["metric_definition"],
            payload["band_rule"], legend, payload["filter_context"],
            metadata.get("boundary_vintage", ""),
            metadata.get("source_url", ""), metadata.get("publisher", ""),
            metadata.get("license", ""), metadata.get("license_url", ""),
            payload["provisional_note"],
            counts.get("eregister_facilities", 0), counts.get("mapped", 0),
            counts.get("unmatched", 0),
            counts.get("missing_coordinates", 0), counts.get("ambiguous", 0),
            area["area"], area["region"], area["value"], _format_value(payload, area),
            area["band_label"], area["facility_count"], area["denominator"],
            area["boundary_status"], area["boundary_name"], area["no_data_reason"],
            len(payload.get("facility_points") or []), point_legend,
        ))
    return output.getvalue().encode("utf-8-sig")


def choropleth_facilities_csv(payload):
    output = io.StringIO(newline="")
    writer = csv.writer(output)
    writer.writerow((
        "Report window", "Window end", "Map title", "Map level", "Metric",
        "Metric definition", "Band rule", "Filter context", "Boundary vintage",
        "Boundary source", "Boundary publisher", "Boundary license",
        "Boundary license reference", "Boundary caveat", "Mapped facilities",
        "Unmatched facilities", "Facilities missing coordinates",
        "Ambiguous facility matches", "Facility", "Region", "District",
        "eRegister status", "Latitude", "Longitude", "Daily recording rate",
    ))
    metadata = payload.get("boundary_metadata") or {}
    counts = payload.get("facility_counts") or {}
    for point in payload.get("facility_points") or []:
        writer.writerow(_safe_csv_cell(value) for value in (
            payload["report_window"], payload["window_end"], payload["title"],
            payload["level"], payload["metric_label"], payload["metric_definition"],
            payload["band_rule"], payload["filter_context"],
            metadata.get("boundary_vintage", ""), metadata.get("source_url", ""),
            metadata.get("publisher", ""), metadata.get("license", ""),
            metadata.get("license_url", ""), payload["provisional_note"],
            counts.get("mapped", 0), counts.get("unmatched", 0),
            counts.get("missing_coordinates", 0), counts.get("ambiguous", 0),
            point["facility"], point["region"], point["district"], point["status"],
            point["latitude"], point["longitude"],
            point["rate"] if point["rate"] is not None else "",
        ))
    return output.getvalue().encode("utf-8-sig")


def _iter_coordinates(geometry):
    for polygon in _geometry_polygons(geometry):
        for ring in polygon:
            for point in ring:
                if len(point) >= 2:
                    yield float(point[0]), float(point[1])


def _projected_map(areas, bounds, extra_coordinates=()):
    left, top, right, bottom = bounds
    coordinates = [
        point
        for area in areas
        for point in _iter_coordinates(area.get("geometry") or {})
    ]
    if not coordinates:
        coordinates.extend(
            (float(longitude), float(latitude))
            for longitude, latitude in extra_coordinates
        )
    if not coordinates:
        return None
    mean_latitude = math.radians(sum(point[1] for point in coordinates) / len(coordinates))
    longitude_factor = max(math.cos(mean_latitude), 0.1)
    projected = [(lon * longitude_factor, lat) for lon, lat in coordinates]
    min_x = min(point[0] for point in projected)
    max_x = max(point[0] for point in projected)
    min_y = min(point[1] for point in projected)
    max_y = max(point[1] for point in projected)
    span_x = max(max_x - min_x, 1e-9)
    span_y = max(max_y - min_y, 1e-9)
    map_width, map_height = right - left, bottom - top
    scale = min(map_width / span_x, map_height / span_y)
    used_width, used_height = span_x * scale, span_y * scale
    offset_x = left + (map_width - used_width) / 2
    offset_y = top + (map_height - used_height) / 2

    def project(lon, lat):
        x = offset_x + (lon * longitude_factor - min_x) * scale
        y = offset_y + (max_y - lat) * scale
        return x, y

    return project


def _font(size):
    for path in ("C:/Windows/Fonts/arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        try:
            return ImageFont.truetype(path, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def _polygon_paths(geometry, project):
    commands = []
    for polygon in _geometry_polygons(geometry):
        for ring in polygon:
            if not ring:
                continue
            points = [project(float(point[0]), float(point[1])) for point in ring]
            commands.append(
                "M" + " L".join(f"{x:.2f},{y:.2f}" for x, y in points) + " Z"
            )
    return " ".join(commands)


def _svg_map(payload, width=1120, height=800):
    areas = [area for area in payload["areas"] if area.get("geometry")]
    facility_points = payload.get("facility_points") or []
    project = _projected_map(
        areas,
        (28, 24, width - 28, height - 24),
        ((point["longitude"], point["latitude"]) for point in facility_points),
    )
    if not project:
        return (
            f'<svg viewBox="0 0 {width} {height}" role="img" '
            'aria-label="No mapped boundary geometry"><text x="50%" y="50%" '
            'text-anchor="middle" fill="#64748b">No matched boundary polygons are available.</text></svg>'
        )
    outline = "#f8fafc" if payload["level"] == "district" else "none"
    stroke_width = 1.15 if payload["level"] == "district" else 0
    paths = []
    for area in areas:
        color = BAND_COLORS.get(area["band"], NO_DATA_COLOR)
        label = f"{area['area']} — {_format_value(payload, area)} — {area['band_label']}"
        region = area.get("region") or ""
        district = area.get("district") or ""
        path_data = _polygon_paths(area["geometry"], project)
        paths.append(
            f'<path d="{path_data}" fill="{color}" stroke="{outline}" '
            f'stroke-width="{stroke_width}" fill-rule="evenodd" '
            f'data-area="{escape(area["area"], quote=True)}" '
            f'data-region="{escape(region, quote=True)}" '
            f'data-district="{escape(district, quote=True)}" tabindex="0" role="button" '
            f'aria-label="{escape(label, quote=True)}"><title>{escape(label)}</title></path>'
        )
    markers = []
    for point in facility_points:
        x, y = project(point["longitude"], point["latitude"])
        label = (
            f"{point['facility']} | {point['district']}, {point['region']} | "
            f"{point['status']} | "
            f"{point['rate'] * 100:.1f}% daily rate"
            if point.get("rate") is not None
            else f"{point['facility']} | {point['district']}, {point['region']} | {point['status']}"
        )
        markers.append(
            f'<circle cx="{x:.2f}" cy="{y:.2f}" r="2.1" '
            f'fill="{FACILITY_STATUS_COLORS[point["status"]]}" stroke="#ffffff" '
            f'stroke-width="0.6" opacity="0.82" data-facility-point="true" '
            f'data-area="{escape(point["facility"], quote=True)}" '
            f'data-region="{escape(point["region"], quote=True)}" '
            f'data-district="{escape(point["district"], quote=True)}" '
            f'tabindex="0" role="button" aria-label="{escape(label, quote=True)}">'
            f'<title>{escape(label)}</title></circle>'
        )
    return (
        f'<svg viewBox="0 0 {width} {height}" role="img" '
        f'aria-label="{escape(payload["title"], quote=True)}" '
        'xmlns="http://www.w3.org/2000/svg">'
        '<rect width="100%" height="100%" fill="#ffffff"/>'
        + "".join(paths)
        + "".join(markers)
        + "</svg>"
    )


def choropleth_html(payload, downloadable=False):
    svg = _svg_map(payload)
    legend = "".join(
        f'<li><span class="swatch" style="background:{item["color"]}"></span>'
        f'{escape(item["label"])}</li>'
        for item in payload["legend"]
    )
    facility_legend = "".join(
        f'<li><span class="facility-dot" style="background:{FACILITY_STATUS_COLORS[status]}"></span>'
        f'{escape(status)}: {count:,}</li>'
        for status, count in (payload.get("facility_status_counts") or {}).items()
    )
    rows = "".join(
        "<tr>"
        f"<td>{escape(area['area'])}</td>"
        f"<td>{escape(area['region'])}</td>"
        f"<td>{escape(_format_value(payload, area))}</td>"
        f"<td>{escape(area['band_label'])}</td>"
        f"<td>{area['facility_count']:,}</td>"
        f"<td>{escape(area['boundary_status'])}</td>"
        "</tr>"
        for area in payload["areas"]
    )
    metadata = payload.get("boundary_metadata") or {}
    counts = _format_facility_counts(payload.get("facility_counts"))
    missing = ", ".join(payload.get("missing_boundary_names") or []) or "None"
    data_script = (
        "const pointToggle=document.getElementById('facilityPointsToggle');"
        "pointToggle.addEventListener('change',()=>document.querySelectorAll('[data-facility-point]').forEach(point=>{point.style.display=pointToggle.checked?'':'none'}));"
        "document.addEventListener('click',event=>{const path=event.target.closest('[data-area]');"
        "if(!path)return;const data={type:'statgate-choropleth-scope',level:"
        + repr(payload["level"])
        + ",region:path.dataset.region,district:path.dataset.district};"
        "if(window.parent!==window)window.parent.postMessage(data,location.origin);});"
        "document.addEventListener('keydown',event=>{if(event.key!=='Enter'&&event.key!==' ')return;"
        "const path=event.target.closest('[data-area]');if(path){event.preventDefault();path.dispatchEvent("
        "new MouseEvent('click',{bubbles:true}));}});"
    )
    disposition = "submission-map" if downloadable else "StatGate submission map"
    return f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{escape(disposition)} — {escape(payload['title'])}</title>
<style>
body{{margin:0;padding:24px;color:#17233b;background:#f6f8fb;font:15px/1.5 Arial,sans-serif}}
main{{max-width:1500px;margin:auto;background:#fff;padding:22px;border:1px solid #dfe5ec;border-radius:8px}}
h1{{font-size:25px;margin:0 0 6px}}.meta,.note{{color:#526475;font-size:13px}}.rule{{font-weight:600;margin:12px 0 2px}}
.map{{display:grid;grid-template-columns:minmax(0,1fr) 260px;gap:18px;align-items:start}}
svg{{width:100%;height:auto;max-height:75vh;background:#fff}}path[data-area]{{cursor:pointer;transition:opacity .1s}}
path[data-area]:hover,path[data-area]:focus{{stroke:#15253b;stroke-width:3;opacity:.86;outline:none}}
.legend{{list-style:none;padding:0;margin:20px 0}}.legend li{{display:flex;gap:9px;align-items:center;margin:8px 0;font-size:13px}}
.swatch{{width:17px;height:17px;border:1px solid #aeb9c4;flex:none}}
.facility-dot{{width:10px;height:10px;border:2px solid #fff;box-shadow:0 0 0 1px #64748b;border-radius:50%;flex:none}}
.map-tools{{display:flex;align-items:center;gap:8px;margin:14px 0;color:#334155;font-size:13px}}.map-tools input{{width:16px;height:16px;accent-color:#276696}}
.table-wrap{{max-height:360px;overflow:auto;border:1px solid #e3e8ee;margin-top:18px}}
table{{border-collapse:collapse;width:100%;font-size:12px}}th,td{{padding:7px 9px;border-bottom:1px solid #e7ebf0;text-align:left}}
th{{position:sticky;top:0;background:#f4f6f8}}.caveat{{padding:10px;background:#fff5e8;border-left:4px solid #d59618;margin:12px 0}}
@media(max-width:850px){{.map{{grid-template-columns:1fr}}body{{padding:8px}}main{{padding:12px}}}}
</style></head><body><main>
<h1>{escape(payload['title'])}</h1>
<div class="meta">Reporting window: {escape(payload['report_window'])} | Level: {escape(payload['level'].title())} |
Filter: {escape(payload['filter_context'])}</div>
<div class="rule">Band rule: {escape(payload['band_rule'])}</div>
<div>{escape(payload['metric_definition'])}</div>
<div class="caveat">{escape(payload['provisional_note'])}</div>
<label class="map-tools"><input id="facilityPointsToggle" type="checkbox" checked> Show facility points ({len(payload.get('facility_points') or []):,})</label>
<div class="map"><div>{svg}</div><aside><h2>Legend</h2><ul class="legend">{legend}</ul>
<h3>Mapped facility points: {len(payload.get('facility_points') or []):,}</h3>
<ul class="legend">{facility_legend or '<li>No facilities have matched coordinates in this scope.</li>'}</ul>
<p class="meta">{escape(counts)}</p>
<p class="meta">Areas with polygons: {payload['mapped_areas']:,}/{payload['total_areas']:,}.
No matching boundary: {payload['missing_boundary_areas']:,}.</p>
<p class="meta">Click a point or area for the permission-scoped facility breakdown.</p></aside></div>
<p class="note">{escape(payload['interpretation_note'])} Areas without a value are shown as No data, not zero.
Missing-boundary report areas: {escape(missing)}.</p>
<p class="meta">Boundary source: <a href="{escape(str(metadata.get('source_url') or ''), quote=True)}">{escape(str(metadata.get('publisher') or 'Unknown source'))}</a>.
Vintage: {escape(str(metadata.get('boundary_vintage') or 'Unknown'))}. Source license:
<a href="{escape(str(metadata.get('license_url') or ''), quote=True)}">{escape(str(metadata.get('license') or 'Not stated'))}</a>.</p>
<div class="table-wrap"><table><thead><tr><th>Area</th><th>Report region</th><th>Value</th><th>Band</th><th>Facilities</th><th>Boundary status</th></tr></thead>
<tbody>{rows}</tbody></table></div>
<script>{data_script}</script>
</main></body></html>""".encode("utf-8")


def _wrapped_lines(draw, text, font, max_width):
    lines, line = [], ""
    for word in str(text).split():
        candidate = f"{line} {word}".strip()
        if line and draw.textlength(candidate, font=font) > max_width:
            lines.append(line)
            line = word
        else:
            line = candidate
    if line:
        lines.append(line)
    return lines


def choropleth_png(payload, width=3000, height=1900):
    if width < 800 or height < 600:
        raise ValueError("Choropleth PNG dimensions must be at least 800 by 600 pixels.")
    image = Image.new("RGB", (width, height), "#ffffff")
    draw = ImageDraw.Draw(image)
    scale_x, scale_y = width / 3000, height / 1900
    font_scale = min(scale_x, scale_y)
    scaled = lambda x, y: (round(x * scale_x), round(y * scale_y))
    font = lambda size: _font(max(12, round(size * font_scale)))
    title_font = font(42)
    body_font = font(25)
    small_font = font(20)
    draw.text(scaled(80, 48), payload["title"], fill="#17233b", font=title_font)
    draw.text(
        scaled(80, 112),
        f"Reporting window: {payload['report_window']} | "
        f"Level: {payload['level'].title()} | Filter: {payload['filter_context']}",
        fill="#526475",
        font=body_font,
    )
    draw.text(scaled(80, 165), f"Band rule: {payload['band_rule']}", fill="#24364b", font=small_font)
    definition_lines = _wrapped_lines(
        draw, payload["metric_definition"], small_font, width - round(160 * scale_x)
    )
    for index, line in enumerate(definition_lines[:2]):
        draw.text(scaled(80, 204 + index * 30), line, fill="#526475", font=small_font)

    map_bounds = (
        round(100 * scale_x), round(280 * scale_y),
        round(2030 * scale_x), round(1480 * scale_y),
    )
    areas_with_geometry = [area for area in payload["areas"] if area.get("geometry")]
    facility_points = payload.get("facility_points") or []
    project = _projected_map(
        areas_with_geometry,
        map_bounds,
        ((point["longitude"], point["latitude"]) for point in facility_points),
    )
    if not project:
        draw.text(scaled(170, 800), "No matched boundaries or facility coordinates are available.", fill="#64748b", font=body_font)
    else:
        largest_label_polygon = {}
        for area in areas_with_geometry:
            color = BAND_COLORS.get(area["band"], NO_DATA_COLOR)
            for polygon in _geometry_polygons(area["geometry"]):
                projected_rings = [
                    [project(float(point[0]), float(point[1])) for point in ring]
                    for ring in polygon
                ]
                if not projected_rings or not projected_rings[0]:
                    continue
                exterior = projected_rings[0]
                draw.polygon(exterior, fill=color)
                if payload["level"] == "district":
                    draw.line(exterior, fill="#ffffff", width=max(1, round(2 * font_scale)), joint="curve")
                for hole in projected_rings[1:]:
                    draw.polygon(hole, fill="#ffffff")
                    if payload["level"] == "district":
                        draw.line(hole, fill="#ffffff", width=max(1, round(font_scale)), joint="curve")
                xs = [point[0] for point in exterior]
                ys = [point[1] for point in exterior]
                polygon_area = (max(xs) - min(xs)) * (max(ys) - min(ys))
                area_key = (
                    area.get("region", ""),
                    area.get("district", ""),
                    area["area"],
                )
                if polygon_area > largest_label_polygon.get(area_key, (0, None, ""))[0]:
                    largest_label_polygon[area_key] = (
                        polygon_area,
                        (min(xs), min(ys), max(xs), max(ys)),
                        area["area"],
                    )
        point_radius = max(2, round(5 * font_scale))
        outline_width = max(1, round(1.5 * font_scale))
        for point in facility_points:
            x, y = project(point["longitude"], point["latitude"])
            draw.ellipse(
                (x - point_radius, y - point_radius, x + point_radius, y + point_radius),
                fill=FACILITY_STATUS_COLORS[point["status"]],
                outline="#ffffff",
                width=outline_width,
            )
        occupied = []
        label_font = font(16)
        for _, (_, bounds, name) in sorted(
            largest_label_polygon.items(), key=lambda item: item[1][0], reverse=True
        ):
            left, top, right, bottom = bounds
            text_box = draw.textbbox((0, 0), name, font=label_font, stroke_width=max(1, round(2 * font_scale)))
            text_width, text_height = text_box[2] - text_box[0], text_box[3] - text_box[1]
            x, y = (left + right - text_width) / 2, (top + bottom - text_height) / 2
            if right - left < text_width + 10 * font_scale or bottom - top < text_height + 6 * font_scale:
                continue
            label_bounds = (
                x - 3 * font_scale, y - 2 * font_scale,
                x + text_width + 3 * font_scale, y + text_height + 2 * font_scale,
            )
            if any(
                label_bounds[0] < other[2] and label_bounds[2] > other[0]
                and label_bounds[1] < other[3] and label_bounds[3] > other[1]
                for other in occupied
            ):
                continue
            draw.text(
                (x, y), name, fill="#17233b", font=label_font,
                stroke_width=max(1, round(2 * font_scale)), stroke_fill="#ffffff",
            )
            occupied.append(label_bounds)

    legend_x, legend_y = 2120 * scale_x, 295 * scale_y
    draw.text((legend_x, legend_y), "Legend", fill="#17233b", font=body_font)
    legend_y += 58 * scale_y
    swatch = max(15, round(34 * font_scale))
    legend_gap = max(18, round(48 * font_scale))
    legend_step = 52 * scale_y
    for item in payload["legend"]:
        draw.rectangle(
            (legend_x, legend_y, legend_x + swatch, legend_y + swatch),
            fill=item["color"], outline="#64748b", width=max(1, round(font_scale)),
        )
        draw.text((legend_x + legend_gap, legend_y + 2 * scale_y), item["label"], fill="#263746", font=small_font)
        legend_y += legend_step
    draw.text((legend_x, legend_y + 4 * scale_y), "Facility points", fill="#17233b", font=small_font)
    legend_y += 40 * scale_y
    for status in FACILITY_STATUS_ORDER:
        count = (payload.get("facility_status_counts") or {}).get(status, 0)
        if not count:
            continue
        point_radius = max(3, round(6 * font_scale))
        center = (legend_x + point_radius, legend_y + point_radius + 2 * scale_y)
        draw.ellipse(
            (center[0] - point_radius, center[1] - point_radius,
             center[0] + point_radius, center[1] + point_radius),
            fill=FACILITY_STATUS_COLORS[status],
            outline="#ffffff",
            width=max(1, round(font_scale)),
        )
        draw.text(
            (legend_x + legend_gap, legend_y + 2 * scale_y),
            f"{status}: {count:,}",
            fill="#263746",
            font=small_font,
        )
        legend_y += legend_step
    draw.text(
        (legend_x, legend_y + 8 * scale_y),
        f"Areas with polygons: {payload['mapped_areas']:,}/{payload['total_areas']:,}",
        fill="#526475",
        font=small_font,
    )
    count_lines = _wrapped_lines(
        draw,
        _format_facility_counts(payload.get("facility_counts")),
        small_font,
        width - legend_x - round(80 * scale_x),
    )
    for index, line in enumerate(count_lines[:3]):
        draw.text(
            (legend_x, legend_y + (46 + index * 26) * scale_y),
            line,
            fill="#526475",
            font=small_font,
        )

    metadata = payload.get("boundary_metadata") or {}
    source_note = (
        f"Boundary source: {metadata.get('publisher') or 'Unknown source'}; "
        f"vintage: {metadata.get('boundary_vintage') or 'Unknown'}; "
        f"license: {metadata.get('license') or 'Not stated'}."
    )
    caveat = payload["provisional_note"]
    caveat_font = font(16)
    max_width = width - round(160 * scale_x)
    lines = _wrapped_lines(
        draw, source_note + " Boundary note: " + caveat, caveat_font, max_width
    )
    for index, line in enumerate(lines[:5]):
        draw.text(scaled(80, 1540 + index * 28), line, fill="#7a4b00", font=caveat_font)
    missing_names = payload.get("missing_boundary_names") or []
    missing = ", ".join(missing_names[:12]) if missing_names else "None"
    if len(missing_names) > 12:
        missing += f", and {len(missing_names) - 12} more"
    missing_lines = _wrapped_lines(
        draw,
        f"No matching boundary for {payload['missing_boundary_areas']:,} report area(s): {missing}",
        caveat_font,
        max_width,
    )
    for index, line in enumerate(missing_lines[:2]):
        draw.text(scaled(80, 1695 + index * 28), line, fill="#526475", font=caveat_font)
    draw.text(
        scaled(80, 1770),
        "No data means no usable records for this measure and window; it is not zero.",
        fill="#526475",
        font=caveat_font,
    )
    output = io.BytesIO()
    image.save(output, format="PNG", optimize=True, dpi=(300, 300))
    return output.getvalue()
