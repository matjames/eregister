import csv
import io
import sys
import threading
import unittest
from pathlib import Path
from unittest.mock import patch
from urllib.request import Request, urlopen

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "backend"))
test_argv = sys.argv
sys.argv = sys.argv[:1]
import app
sys.argv = test_argv
import debrief
from choropleth import (
    build_choropleth_payload,
    choropleth_csv,
    choropleth_facilities_csv,
    choropleth_html,
    choropleth_png,
)


def polygon(x):
    return {
        "type": "Polygon",
        "coordinates": [[[x, 0], [x + 0.5, 0], [x + 0.5, 0.5], [x, 0.5], [x, 0]]],
    }


class ChoroplethTests(unittest.TestCase):
    def build(self, rows, catalog, features, metric="active_share", level="district", **kwargs):
        return build_choropleth_payload(
            report_rows=rows,
            area_catalog_rows=catalog,
            district_features=features,
            level=level,
            metric=metric,
            report_window="2026-01-01 to 2026-01-07",
            window_end="2026-01-07",
            boundary_metadata={
                "boundary_vintage": "2024",
                "source_url": "https://example.test/source",
                "publisher": "Boundary publisher",
                "license": "Unspecified",
                "caveat": "Verify reuse rights before external redistribution.",
            },
            **kwargs,
        )

    def test_target_bands_and_no_data_are_explicit(self):
        rows = [
            {"region": "North", "district": "Low", "facility": "A", "status": "Active"},
            {"region": "North", "district": "Middle", "facility": "B", "status": "Active"},
            {"region": "North", "district": "Middle", "facility": "C", "status": "Dropped off"},
            {"region": "South", "district": "Target", "facility": "D", "status": "Active"},
        ]
        catalog = rows + [{
            "region": "South", "district": "No rows", "facility": "E",
        }]
        payload = self.build(
            rows,
            catalog,
            [
                {"id": "1", "properties": {"name": "Low"}, "geometry": polygon(30)},
                {"id": "2", "properties": {"name": "Middle"}, "geometry": polygon(31)},
                {"id": "3", "properties": {"name": "Target"}, "geometry": polygon(32)},
                {"id": "4", "properties": {"name": "No rows"}, "geometry": polygon(33)},
            ],
        )
        by_district = {area["district"]: area for area in payload["areas"]}
        self.assertEqual(by_district["Low"]["band"], "green")
        self.assertAlmostEqual(by_district["Middle"]["value"], 0.5)
        self.assertEqual(by_district["Middle"]["band"], "red")
        self.assertIsNone(by_district["No rows"]["value"])
        self.assertEqual(by_district["No rows"]["band_label"], "No data")
        self.assertEqual(by_district["No rows"]["data_state"], "No data")
        self.assertIn("no_data", {item["band"] for item in payload["legend"]})

    def test_tier_thresholds_include_exact_sixty_and_eighty_percent(self):
        rows = [
            {"region": "North", "district": "Sixty", "facility": f"S{i}",
             "status": "Active" if i < 3 else "Dropped off"}
            for i in range(5)
        ] + [
            {"region": "North", "district": "Eighty", "facility": f"E{i}",
             "status": "Active" if i < 4 else "Dropped off"}
            for i in range(5)
        ]
        payload = self.build(rows, rows, [], metric="active_share")
        by_district = {area["district"]: area for area in payload["areas"]}
        self.assertEqual(by_district["Sixty"]["value"], 0.6)
        self.assertEqual(by_district["Sixty"]["band"], "amber")
        self.assertEqual(by_district["Eighty"]["value"], 0.8)
        self.assertEqual(by_district["Eighty"]["band"], "green")

    def test_configured_target_updates_map_bands_and_rule_text(self):
        rows = [
            {"region": "North", "district": "Amber", "facility": f"A{i}",
             "status": "Active" if i < 6 else "Dropped off"}
            for i in range(10)
        ] + [
            {"region": "North", "district": "Target", "facility": f"T{i}",
             "status": "Active" if i < 7 else "Dropped off"}
            for i in range(10)
        ]
        payload = self.build(rows, rows, [], target=0.7)
        by_district = {area["district"]: area for area in payload["areas"]}
        self.assertEqual(by_district["Amber"]["band"], "amber")
        self.assertEqual(by_district["Target"]["band"], "green")
        self.assertIn("Green ≥70.0% target", payload["band_rule"])

    def test_scoped_facility_points_render_over_the_boundaries_and_in_exports(self):
        rows = [{
            "region": "North", "district": "One", "facility": "North Clinic",
            "status": "At risk", "rate": 0.65,
        }]
        payload = self.build(
            rows,
            rows,
            [{"properties": {"name": "One"}, "geometry": polygon(32)}],
            facility_points=[{
                "region": "North", "district": "One", "facility": "North Clinic",
                "status": "At risk", "rate": 0.65, "latitude": 0.25, "longitude": 32.25,
            }],
            facility_counts={
                "eregister_facilities": 1, "mapped": 1, "unmatched": 0,
                "missing_coordinates": 0, "ambiguous": 0,
            },
        )
        self.assertEqual(payload["facility_status_counts"], {"At risk": 1})
        html = choropleth_html(payload).decode("utf-8")
        self.assertIn("<circle", html)
        self.assertIn("North Clinic", html)
        self.assertIn("At risk: 1", html)
        with Image.open(io.BytesIO(choropleth_png(payload))) as image:
            colors = {
                color for _, color in image.convert("RGB").getcolors(image.width * image.height)
            }
        self.assertIn((230, 145, 0), colors)
        point_only = self.build(
            rows, rows, [],
            facility_points=payload["facility_points"],
        )
        self.assertIn("<circle", choropleth_html(point_only).decode("utf-8"))
        csv_rows = list(csv.reader(io.StringIO(
            choropleth_facilities_csv(self.build(
                rows,
                rows,
                [],
                facility_points=[{
                    **payload["facility_points"][0],
                    "facility": "=2+2",
                }],
                facility_counts=payload["facility_counts"],
            )).decode("utf-8-sig")
        )))
        self.assertEqual(csv_rows[1][18], "'=2+2")
        self.assertEqual(csv_rows[1][21], "At risk")

    def test_newly_dropped_uses_only_comparable_facilities(self):
        rows = [
            {"region": "North", "district": "One", "facility": "New drop",
             "status": "Dropped off", "previous_status": "Active"},
            {"region": "North", "district": "One", "facility": "Still dropped",
             "status": "Dropped off", "previous_status": "Dropped off"},
            {"region": "North", "district": "Two", "facility": "No history",
             "status": "Dropped off", "previous_status": None},
        ]
        payload = self.build(
            rows, rows, [], metric="newly_dropped_count", comparison_available=True
        )
        by_district = {area["district"]: area for area in payload["areas"]}
        self.assertEqual(by_district["One"]["value"], 1)
        self.assertEqual(by_district["One"]["denominator"], 2)
        self.assertIsNone(by_district["Two"]["value"])
        self.assertEqual(by_district["Two"]["no_data_reason"], "No comparable prior report records.")

    def test_region_geometry_groups_matched_report_districts(self):
        catalog = [
            {"region": "North", "district": "One"},
            {"region": "North", "district": "Two"},
            {"region": "South", "district": "Three"},
        ]
        features = [
            {"properties": {"name": "One"}, "geometry": polygon(30)},
            {"properties": {"name": "Two"}, "geometry": polygon(31)},
            {"properties": {"name": "Three"}, "geometry": polygon(32)},
        ]
        payload = self.build([], catalog, features, level="region")
        by_region = {area["region"]: area for area in payload["areas"]}
        self.assertEqual(payload["mapped_areas"], 2)
        self.assertEqual(len(by_region["North"]["geometry"]["coordinates"]), 2)
        self.assertEqual(len(by_region["South"]["geometry"]["coordinates"]), 1)

    def test_exports_include_context_provenance_and_render_at_slide_dimensions(self):
        rows = [{"region": "North", "district": "=2+2", "facility": "A", "status": "Active"}]
        payload = self.build(
            rows, rows, [], region_filter="North", district_filter="=2+2"
        )
        csv_rows = list(csv.reader(io.StringIO(choropleth_csv(payload).decode("utf-8-sig"))))
        self.assertIn("Boundary vintage", csv_rows[0])
        self.assertIn("Verify reuse rights before external redistribution.", csv_rows[1])
        self.assertIn("Legend", csv_rows[0])
        self.assertEqual(csv_rows[1][20], "'=2+2")
        image = Image.open(io.BytesIO(choropleth_png(payload, width=3000, height=1426)))
        self.assertEqual(image.size, (3000, 1426))

    def test_debrief_contains_one_submission_choropleth(self):
        row = {
            "facility": "North Clinic", "region": "North", "district": "One",
            "status": "Active", "rate": 0.9, "history_matchable": True,
        }
        bundle = {
            "report": {
                "id": 1, "window": "2026-01-01 to 2026-01-07",
                "window_end": "2026-01-07",
            },
            "rows": [row],
        }
        png = choropleth_png(self.build([row], [row], []), width=3000, height=1426)
        deck = Presentation(io.BytesIO(debrief.make_debrief(
            "district", "North", "One", [bundle], [row], Path("missing-logo.png"),
            master_facilities=[],
            submission_choropleth_png=png,
        )))
        map_slides = [
            slide for slide in deck.slides
            if any(
                shape.has_text_frame and "Submission-Grade Choropleth" in shape.text
                for shape in slide.shapes
            )
        ]
        self.assertEqual(len(map_slides), 1)
        self.assertTrue(any(
            shape.shape_type == MSO_SHAPE_TYPE.PICTURE for shape in map_slides[0].shapes
        ))
        self.assertFalse(any(
            shape.has_text_frame and "Facility Locations" in shape.text
            for slide in deck.slides for shape in slide.shapes
        ))


class ChoroplethPermissionTests(unittest.TestCase):
    def setUp(self):
        self.user = {"roles": ["Regional Team Lead"]}
        self.master = [{
            "facility_name": "North Clinic",
            "short_name": "",
            "region": "North",
            "district": "One",
            "latitude": "1.0",
            "longitude": "32.0",
        }]
        self.bundles = [
            {
                "report": {
                    "id": 1, "window": "2026-01-01 to 2026-01-07",
                    "window_end": "2026-01-07", "comparison_eligible": True,
                },
                "rows": [{
                    "facility": "North Clinic", "region": "North", "district": "One",
                    "status": "Active", "rate": 0.8, "history_matchable": True,
                }],
            },
            {
                "report": {
                    "id": 2, "window": "2026-01-08 to 2026-01-14",
                    "window_end": "2026-01-14", "comparison_eligible": True,
                },
                "rows": [{
                    "facility": "North Clinic", "region": "North", "district": "One",
                    "status": "Dropped off", "rate": 0.4, "history_matchable": True,
                }],
            },
        ]
        self.boundaries = {
            2: [{
                "id": "D1",
                "properties": {"name": "One"},
                "geometry": polygon(32),
            }],
        }

    def app_patches(self):
        def scoped(rows, user, scope="output"):
            return [row for row in rows if row.get("region") == "North"]

        return [
            patch.object(app, "visible_report_ids", return_value={1, 2}),
            patch.object(app, "debrief_bundles", return_value=self.bundles),
            patch.object(app, "scope_rows", side_effect=scoped),
            patch.object(app, "database_master_facilities", return_value=self.master),
            patch.object(
                app, "get_targets",
                return_value={"daily_recording_rate_target": 0.7},
            ),
            patch.object(
                app, "database_administrative_boundaries",
                return_value=(self.boundaries, {"caveat": "Boundary rights require verification."}),
            ),
        ]

    def test_metrics_use_prior_non_overlapping_data_and_respect_scope(self):
        patches = self.app_patches()
        for item in patches:
            item.start()
        try:
            payload = app.submission_choropleth_payload(
                self.user,
                window_end="2026-01-14",
                metric="newly_dropped_count",
            )
            area = payload["areas"][0]
            self.assertEqual(area["value"], 1)
            self.assertEqual(area["denominator"], 1)
            self.assertEqual(payload["target"], 0.7)
            regional_map = app.submission_choropleth_payload(
                self.user, window_end="2026-01-14", region_filter="North"
            )
            self.assertEqual(len(regional_map["facility_points"]), 1)
            self.assertEqual(regional_map["facility_points"][0]["region"], "North")
            options = app.submission_choropleth_options(self.user)
            self.assertEqual(options["regions"], ["North"])
            self.assertEqual(options["windows"][0]["window_end"], "2026-01-14")
            drilldown = app.submission_choropleth_drilldown(
                self.user, "2026-01-14", "North", "One"
            )
            self.assertEqual(drilldown["flagged_count"], 1)
            self.assertEqual(drilldown["flagged"][0]["facility"], "North Clinic")
            with self.assertRaises(PermissionError):
                app.submission_choropleth_payload(
                    self.user, window_end="2026-01-14", region_filter="South"
                )
            with self.assertRaises(PermissionError):
                app.submission_choropleth_drilldown(
                    self.user, "2026-01-14", "North", "Two"
                )
            with self.assertRaises(PermissionError):
                app.submission_choropleth_payload(
                    self.user, window_end="2026-01-21"
                )
        finally:
            for item in reversed(patches):
                item.stop()

    def test_authenticated_png_endpoint_and_frontend_script_are_served(self):
        server = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        payload = {
            "level": "district", "metric": "active_share",
            "region_filter": "", "window_end": "2026-01-07",
        }
        png = b"\x89PNG\r\n\x1a\nmap"
        try:
            with patch.object(app, "user_for_token", return_value={"roles": ["Superuser"]}), \
                    patch.object(app, "submission_choropleth_payload", return_value=payload), \
                    patch.object(app, "choropleth_png", return_value=png), \
                    patch.object(app, "choropleth_facilities_csv", return_value=b"facility csv"):
                request = Request(
                    f"http://127.0.0.1:{server.server_port}/api/choropleth.png",
                    headers={"Cookie": "statgate_session=test"},
                )
                with urlopen(request) as response:
                    self.assertEqual(response.headers.get_content_type(), "image/png")
                    self.assertTrue(response.headers["Content-Disposition"].endswith(".png\""))
                    self.assertEqual(response.read(), png)
                with urlopen(f"http://127.0.0.1:{server.server_port}/choropleth.js") as response:
                    self.assertEqual(response.status, 200)
                    self.assertIn(b"statgate-choropleth-scope", response.read())
                facility_request = Request(
                    f"http://127.0.0.1:{server.server_port}/api/choropleth/facilities.csv",
                    headers={"Cookie": "statgate_session=test"},
                )
                with urlopen(facility_request) as response:
                    self.assertEqual(response.headers.get_content_type(), "text/csv")
                    self.assertEqual(response.read(), b"facility csv")
        finally:
            server.shutdown()
            server.server_close()
            thread.join()


if __name__ == "__main__":
    unittest.main()
