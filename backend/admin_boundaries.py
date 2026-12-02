"""Import and prepare the supplied historical Uganda administrative boundaries."""
from __future__ import annotations

import gzip
import io
import json
import math
import re
import zipfile

import shapefile


BOUNDARY_SOURCE_URL = (
    "https://data.humdata.org/dataset/6d6d1495-196b-49d0-86b9-dc9022cde8e7"
)
BOUNDARY_DOWNLOAD_URL = (
    "https://data.humdata.org/dataset/6d6d1495-196b-49d0-86b9-dc9022cde8e7/"
    "resource/7804b4f7-064c-4bb4-a95d-4439fd658090/download/uga_admin_boundaries.shp.zip"
)
BOUNDARY_SOURCE_NAME = "uga_admin_boundaries.shp.zip"
BOUNDARY_PUBLISHER = "Uganda Bureau of Statistics with support from WHO; published by OCHA/HDX"
BOUNDARY_VINTAGE = "2020-08-24"
BOUNDARY_REVIEWED = "2026-09-21"
BOUNDARY_LICENSE = "Creative Commons Attribution 3.0 Intergovernmental Organisations (CC BY 3.0 IGO)"
BOUNDARY_LICENSE_URL = "https://creativecommons.org/licenses/by/3.0/igo/"
BOUNDARY_CAVEAT = (
    "Reference boundaries only: 135 ADM2 district polygons versus 146 eRegister districts; "
    "the source has no parish layer and source ADM3/ADM4 labels are not treated as parish data."
)
BOUNDARY_LEVEL_INFO = {
    1: {"label": "ADM1 - source region", "expected_count": 4},
    2: {"label": "ADM2 - source district", "expected_count": 135},
    3: {"label": "ADM3 - source administrative unit", "expected_count": 203},
    4: {"label": "ADM4 - source administrative unit", "expected_count": 1520},
}
UGANDA_BOUNDARY_REPO_COMMIT = "37ed9333f7c3d31e8e82fdef8cb59d7f9e4a32a6"
UGANDA_BOUNDARY_ARCHIVE_URL = (
    "https://github.com/has2k1/uganda-boundaries/archive/"
    f"{UGANDA_BOUNDARY_REPO_COMMIT}.zip"
)
UGANDA_BOUNDARY_SOURCE_URL = (
    "https://github.com/has2k1/uganda-boundaries/tree/"
    f"{UGANDA_BOUNDARY_REPO_COMMIT}"
)
UGANDA_BOUNDARY_SOURCE_NAME = f"uganda-boundaries-{UGANDA_BOUNDARY_REPO_COMMIT[:12]}.zip"
UGANDA_BOUNDARY_PUBLISHER = (
    "Uganda Bureau of Statistics 2024 National Population and Housing Census; "
    "geometry curation by has2k1/uganda-boundaries"
)
UGANDA_BOUNDARY_VINTAGE = "2024 National Population and Housing Census"
UGANDA_BOUNDARY_REVIEWED = "2026-01-03"
UGANDA_BOUNDARY_LICENSE = (
    "No license is specified in the repository; source is described as public UBOS census material."
)
UGANDA_BOUNDARY_LICENSE_URL = (
    "https://github.com/has2k1/uganda-boundaries/blob/"
    f"{UGANDA_BOUNDARY_REPO_COMMIT}/README.md"
)
UGANDA_BOUNDARY_CAVEAT = (
    "2024 census-derived boundaries; low resolution and manually adjusted in the source repository. "
    "Report-region shapes are grouped from district polygons using the current master facility list. "
    "Two report district spellings use explicit one-to-one aliases. Verify reuse rights before "
    "external redistribution because the repository does not specify a data license."
)
UGANDA_BOUNDARY_LEVEL_INFO = {
    1: {"label": "Region", "file": "regions.geojson", "name_field": "region", "expected_count": 4},
    2: {"label": "District", "file": "districts.geojson", "name_field": "district", "expected_count": 146},
    3: {"label": "County", "file": "counties.geojson", "name_field": "county", "expected_count": 312},
    4: {"label": "Subcounty", "file": "subcounties.geojson", "name_field": "subcounty", "expected_count": 2209},
}
REPORT_DISTRICT_TO_BOUNDARY_NAME = {
    "luwero": "luweero",
    "sembabule": "ssembabule",
}
SIMPLIFICATION_TOLERANCE = 0.00015


def _point_segment_distance_squared(point, start, end):
    dx = end[0] - start[0]
    dy = end[1] - start[1]
    if dx == 0 and dy == 0:
        return (point[0] - start[0]) ** 2 + (point[1] - start[1]) ** 2
    ratio = ((point[0] - start[0]) * dx + (point[1] - start[1]) * dy) / (dx * dx + dy * dy)
    ratio = max(0.0, min(1.0, ratio))
    closest = (start[0] + ratio * dx, start[1] + ratio * dy)
    return (point[0] - closest[0]) ** 2 + (point[1] - closest[1]) ** 2


def simplify_ring(ring, tolerance=SIMPLIFICATION_TOLERANCE):
    points = [(float(point[0]), float(point[1])) for point in ring]
    if len(points) < 5 or points[0] != points[-1]:
        return points

    open_points = points[:-1]
    if len(open_points) < 4:
        return points

    kept = {0, len(open_points) - 1}
    pending = [(0, len(open_points) - 1)]
    tolerance_squared = tolerance * tolerance
    while pending:
        first, last = pending.pop()
        farthest_index = -1
        farthest_distance = tolerance_squared
        for index in range(first + 1, last):
            distance = _point_segment_distance_squared(
                open_points[index], open_points[first], open_points[last]
            )
            if distance > farthest_distance:
                farthest_index = index
                farthest_distance = distance
        if farthest_index >= 0:
            kept.add(farthest_index)
            pending.append((first, farthest_index))
            pending.append((farthest_index, last))

    simplified = [open_points[index] for index in sorted(kept)]
    if len(simplified) < 4:
        return points
    simplified.append(simplified[0])
    return simplified


def simplify_geometry(geometry):
    geometry_type = geometry.get("type")
    coordinates = geometry.get("coordinates")
    if geometry_type == "Polygon":
        simplified = [simplify_ring(ring) for ring in coordinates]
    elif geometry_type == "MultiPolygon":
        simplified = [
            [simplify_ring(ring) for ring in polygon]
            for polygon in coordinates
        ]
    else:
        raise ValueError(f"Unsupported boundary geometry type: {geometry_type}")
    return {"type": geometry_type, "coordinates": simplified}


def _layer_feature(level, record, geometry):
    name = str(record.get(f"adm{level}_name") or record.get(f"adm{level}_ref_n") or "").strip()
    code = str(record.get(f"adm{level}_pcode") or "").strip()
    if not name or not code:
        raise ValueError(f"ADM{level} boundary feature is missing its name or code.")
    properties = {
        "level": level,
        "level_label": BOUNDARY_LEVEL_INFO[level]["label"],
        "name": name,
        "code": code,
        "parent_name": str(record.get(f"adm{level - 1}_name") or "").strip(),
        "parent_code": str(record.get(f"adm{level - 1}_pcode") or "").strip(),
        "district_name": str(record.get("adm2_name") or "").strip(),
        "region_name": str(record.get("adm1_name") or "").strip(),
        "valid_on": str(record.get("valid_on") or BOUNDARY_VINTAGE),
        "area_sqkm": str(record.get("area_sqkm") or ""),
    }
    return {
        "type": "Feature",
        "id": code,
        "properties": properties,
        "geometry": simplify_geometry(geometry),
    }


def parse_boundary_archive(content):
    """Return simplified GeoJSON features by source ADM level and validated counts."""
    try:
        archive = zipfile.ZipFile(io.BytesIO(content))
    except (zipfile.BadZipFile, OSError) as exc:
        raise ValueError("The administrative-boundary file is not a valid ZIP archive.") from exc

    with archive:
        names = {name.casefold(): name for name in archive.namelist()}
        layers = {}
        for level, info in BOUNDARY_LEVEL_INFO.items():
            base = f"uga_admin{level}"
            shp_name = names.get(f"{base}.shp")
            dbf_name = names.get(f"{base}.dbf")
            if not shp_name or not dbf_name:
                raise ValueError(f"The boundary archive is missing the {base} shapefile or attributes.")
            reader = shapefile.Reader(
                shp=io.BytesIO(archive.read(shp_name)),
                dbf=io.BytesIO(archive.read(dbf_name)),
                encoding="utf-8",
            )
            features = []
            seen_codes = set()
            for shape_record in reader.iterShapeRecords():
                feature = _layer_feature(
                    level,
                    shape_record.record.as_dict(),
                    shape_record.shape.__geo_interface__,
                )
                code = feature["id"]
                if code in seen_codes:
                    raise ValueError(f"Duplicate ADM{level} boundary code: {code}")
                seen_codes.add(code)
                features.append(feature)
            reader.close()
            if len(features) != info["expected_count"]:
                raise ValueError(
                    f"Expected {info['expected_count']} ADM{level} boundaries, found {len(features)}."
                )
            layers[level] = features
    return layers


def _boundary_code(level, name, parent_code=""):
    slug = re.sub(r"[^a-z0-9]+", "-", _normalized_name(name)).strip("-")
    parent = f"-{parent_code}" if parent_code else ""
    return f"UGA-ADM{level}{parent}-{slug}"


def parse_uganda_census_boundary_archive(content, expected_counts=None):
    """Parse the pinned 2024 UBOS-census GeoJSON archive into the shared layer format."""
    expected_counts = expected_counts or {
        level: info["expected_count"]
        for level, info in UGANDA_BOUNDARY_LEVEL_INFO.items()
    }
    try:
        archive = zipfile.ZipFile(io.BytesIO(content))
    except (zipfile.BadZipFile, OSError) as exc:
        raise ValueError("The Uganda census-boundary file is not a valid ZIP archive.") from exc

    with archive:
        archive_files = {
            name.casefold().replace("\\", "/"): name for name in archive.namelist()
        }
        source_features = {}
        for level, info in UGANDA_BOUNDARY_LEVEL_INFO.items():
            suffix = f"/geojson/{info['file']}".casefold()
            filename = next(
                (name for normalized, name in archive_files.items()
                 if normalized.endswith(suffix)),
                None,
            )
            if not filename:
                raise ValueError(f"The census-boundary archive is missing {info['file']}.")
            try:
                collection = json.loads(archive.read(filename))
            except (UnicodeDecodeError, json.JSONDecodeError) as exc:
                raise ValueError(f"{info['file']} is not valid GeoJSON.") from exc
            if collection.get("type") != "FeatureCollection" or not isinstance(
                collection.get("features"), list
            ):
                raise ValueError(f"{info['file']} must contain a GeoJSON FeatureCollection.")
            actual_count = len(collection["features"])
            if actual_count != expected_counts.get(level):
                raise ValueError(
                    f"Expected {expected_counts.get(level)} {info['label'].lower()} boundaries, "
                    f"found {actual_count}."
                )
            source_features[level] = collection["features"]

    code_by_name = {}
    layers = {}
    for level, info in UGANDA_BOUNDARY_LEVEL_INFO.items():
        features = []
        seen_codes = set()
        for index, source_feature in enumerate(source_features[level], 1):
            source_properties = source_feature.get("properties") or {}
            name = str(source_properties.get(info["name_field"]) or "").strip()
            if not name:
                raise ValueError(
                    f"ADM{level} feature {index} is missing {info['name_field']}."
                )
            district_name = name if level == 2 else str(source_properties.get("district") or "").strip()
            source_region = (
                str(source_properties.get("region") or "").strip()
                if level > 1 else name
            )
            parent_name = (
                str(source_properties.get("region") or "").strip()
                if level == 2 else
                str(source_properties.get("district") or "").strip()
                if level == 3 else
                str(source_properties.get("county") or "").strip()
                if level == 4 else ""
            )
            if level == 2:
                parent_lookup_key = (1, _normalized_name(parent_name))
            elif level == 3:
                parent_lookup_key = (2, _normalized_name(parent_name))
            elif level == 4:
                parent_lookup_key = (
                    3, _normalized_name(district_name), _normalized_name(parent_name)
                )
            else:
                parent_lookup_key = None
            parent_code = code_by_name.get(parent_lookup_key, "")
            code = _boundary_code(level, name, parent_code)
            if code in seen_codes:
                code = f"{code}-{index}"
            seen_codes.add(code)
            if level in (1, 2):
                name_lookup_key = (level, _normalized_name(name))
            elif level == 3:
                name_lookup_key = (
                    3, _normalized_name(district_name), _normalized_name(name)
                )
            else:
                name_lookup_key = (
                    4, _normalized_name(district_name), _normalized_name(parent_name),
                    _normalized_name(name)
                )
            code_by_name[name_lookup_key] = code

            geometry = source_feature.get("geometry")
            if not isinstance(geometry, dict):
                raise ValueError(f"ADM{level} boundary feature {name!r} has no geometry.")
            features.append({
                "type": "Feature",
                "id": code,
                "properties": {
                    "level": level,
                    "level_label": f"ADM{level} - {info['label']}",
                    "name": name,
                    "code": code,
                    "parent_name": parent_name,
                    "parent_code": parent_code,
                    "district_name": district_name,
                    "region_name": source_region,
                    "source_region": source_region,
                    "source_subregion": str(source_properties.get("subregion") or "").strip(),
                    "valid_on": UGANDA_BOUNDARY_VINTAGE,
                    "area_sqkm": "",
                },
                "geometry": simplify_geometry(geometry),
            })
        layers[level] = features
    return layers


def encode_feature(feature):
    payload = json.dumps(feature, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    return gzip.compress(payload.encode("utf-8"), compresslevel=6)


def decode_feature(payload):
    return json.loads(gzip.decompress(bytes(payload)))


def _normalized_name(value, district=False):
    text = re.sub(r"[^a-z0-9]+", " ", str(value or "").casefold()).strip()
    words = text.split()
    if district and words and words[-1] == "district":
        words.pop()
    return " ".join(words)


def _district_join_key(value):
    normalized = _normalized_name(value, district=True)
    return REPORT_DISTRICT_TO_BOUNDARY_NAME.get(normalized, normalized)


def scope_boundary_layers(layers, report_rows):
    """Keep source polygons near the selected report scope without joining totals."""
    districts = {
        _district_join_key(row.get("district"))
        for row in report_rows if row.get("district")
    }
    if not districts:
        return layers

    matching_districts = [
        feature for feature in layers.get(2, [])
        if _district_join_key(feature["properties"].get("name")) in districts
    ]
    district_codes = {feature["id"] for feature in matching_districts}
    parent_regions = {
        feature["properties"].get("parent_code")
        for feature in matching_districts if feature["properties"].get("parent_code")
    }
    scoped = {
        1: [
            feature for feature in layers.get(1, [])
            if feature["id"] in parent_regions
        ],
        2: matching_districts,
        3: [
            feature for feature in layers.get(3, [])
            if feature["properties"].get("parent_code") in district_codes
        ],
        4: [
            feature for feature in layers.get(4, [])
            if feature["properties"].get("district_name")
            and _district_join_key(feature["properties"].get("district_name")) in districts
        ],
    }
    return scoped


def geometry_rings(geometry):
    geometry_type = geometry.get("type")
    coordinates = geometry.get("coordinates", [])
    if geometry_type == "Polygon":
        return coordinates
    if geometry_type == "MultiPolygon":
        return [ring for polygon in coordinates for ring in polygon]
    return []


def boundary_bounds(layers):
    min_lon = min_lat = math.inf
    max_lon = max_lat = -math.inf
    for features in layers.values():
        for feature in features:
            for ring in geometry_rings(feature.get("geometry") or {}):
                for longitude, latitude, *_ in ring:
                    min_lon = min(min_lon, longitude)
                    max_lon = max(max_lon, longitude)
                    min_lat = min(min_lat, latitude)
                    max_lat = max(max_lat, latitude)
    if not math.isfinite(min_lon):
        return None
    return min_lon, min_lat, max_lon, max_lat
