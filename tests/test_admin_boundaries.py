import io
import json
import sys
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "backend"))
from admin_boundaries import (
    decode_feature,
    encode_feature,
    parse_boundary_archive,
    parse_uganda_census_boundary_archive,
    scope_boundary_layers,
    simplify_ring,
)


class AdministrativeBoundaryTests(unittest.TestCase):
    def test_simplify_ring_preserves_closed_polygon(self):
        ring = [
            (0.0, 0.0), (0.5, 0.0), (1.0, 0.0),
            (1.0, 0.5), (1.0, 1.0), (0.5, 1.0),
            (0.0, 1.0), (0.0, 0.5), (0.0, 0.0),
        ]

        simplified = simplify_ring(ring)

        self.assertEqual(simplified[0], simplified[-1])
        self.assertLess(len(simplified), len(ring))
        self.assertGreaterEqual(len(simplified), 4)

    def test_scoped_layers_follow_district_names_without_reporting_aggregates(self):
        feature = lambda level, code, name, parent="", district="": {
            "type": "Feature",
            "id": code,
            "properties": {
                "level": level, "name": name, "parent_code": parent,
                "district_name": district,
            },
            "geometry": {"type": "Polygon", "coordinates": []},
        }
        layers = {
            1: [feature(1, "R1", "Northern"), feature(1, "R2", "Central")],
            2: [feature(2, "D1", "Example", "R1"), feature(2, "D2", "Other", "R2")],
            3: [feature(3, "C1", "County", "D1"), feature(3, "C2", "Other County", "D2")],
            4: [
                feature(4, "S1", "Subcounty", "C1", "Example"),
                feature(4, "S2", "Other", "C2", "Other"),
            ],
        }

        scoped = scope_boundary_layers(
            layers,
            [{"region": "Health Region A", "district": "Example District"}],
        )

        self.assertEqual([item["id"] for item in scoped[1]], ["R1"])
        self.assertEqual([item["id"] for item in scoped[2]], ["D1"])
        self.assertEqual([item["id"] for item in scoped[3]], ["C1"])
        self.assertEqual([item["id"] for item in scoped[4]], ["S1"])
        self.assertNotIn("count", scoped[2][0]["properties"])

    def test_compressed_feature_round_trip(self):
        feature = {
            "type": "Feature", "id": "UG1",
            "properties": {"name": "Northern"},
            "geometry": {"type": "Polygon", "coordinates": [[[32, 1], [33, 1], [32, 1]]]},
        }

        self.assertEqual(decode_feature(encode_feature(feature)), feature)

    def test_invalid_archive_is_rejected(self):
        with self.assertRaisesRegex(ValueError, "valid ZIP"):
            parse_boundary_archive(b"not a zip")

    def test_uganda_census_geojson_archive_builds_hierarchical_layers(self):
        source_features = {
            "regions.geojson": [
                {"region": "Northern", "geometry": "Polygon"},
            ],
            "districts.geojson": [
                {"district": "Example", "region": "Northern", "geometry": "Polygon"},
            ],
            "counties.geojson": [
                {"county": "Example County", "district": "Example",
                 "region": "Northern", "geometry": "Polygon"},
            ],
            "subcounties.geojson": [
                {"subcounty": "Example Subcounty", "county": "Example County",
                 "district": "Example", "region": "Northern", "geometry": "Polygon"},
            ],
        }
        content = io.BytesIO()
        with zipfile.ZipFile(content, "w") as archive:
            for filename, rows in source_features.items():
                features = [{
                    "type": "Feature",
                    "properties": {key: value for key, value in row.items() if key != "geometry"},
                    "geometry": {
                        "type": "Polygon",
                        "coordinates": [[[0, 0], [1, 0], [1, 1], [0, 1], [0, 0]]],
                    },
                } for row in rows]
                archive.writestr(
                    f"uganda-boundaries/geojson/{filename}",
                    json.dumps({"type": "FeatureCollection", "features": features}),
                )

        layers = parse_uganda_census_boundary_archive(
            content.getvalue(), expected_counts={1: 1, 2: 1, 3: 1, 4: 1}
        )

        self.assertEqual({level: len(features) for level, features in layers.items()},
                         {1: 1, 2: 1, 3: 1, 4: 1})
        self.assertEqual(layers[2][0]["properties"]["parent_code"], layers[1][0]["id"])
        self.assertEqual(layers[3][0]["properties"]["parent_code"], layers[2][0]["id"])
        self.assertEqual(layers[4][0]["properties"]["district_name"], "Example")
        self.assertEqual(layers[4][0]["properties"]["level_label"], "ADM4 - Subcounty")

    def test_uganda_census_parser_rejects_invalid_archive(self):
        with self.assertRaisesRegex(ValueError, "valid ZIP"):
            parse_uganda_census_boundary_archive(b"not a zip")


if __name__ == "__main__":
    unittest.main()
