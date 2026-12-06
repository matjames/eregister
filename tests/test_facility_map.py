import csv
import io
import sys
import threading
import unittest
from pathlib import Path
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from PIL import Image
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "backend"))
test_argv = sys.argv
sys.argv = sys.argv[:1]
import app
sys.argv = test_argv
import debrief
from facility_map import (
    build_facility_map,
    build_facility_map_png,
    match_eregister_facilities,
    unresolved_facilities_csv,
)
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


class FacilityMapTests(unittest.TestCase):
    def test_map_only_joins_eregister_rows_and_reports_unresolved_locations(self):
        master_rows = [
            {"nhfr_identifier": "1", "facility_name": "North Clinic Health Centre III",
             "short_name": "North Clinic HC III", "region": "North", "district": "One District",
             "latitude": "1.25", "longitude": "32.5"},
            {"nhfr_identifier": "2", "facility_name": "No Coordinates Clinic", "short_name": "",
             "region": "North", "district": "One District", "latitude": "", "longitude": ""},
            {"nhfr_identifier": "3", "facility_name": "Duplicate Clinic", "short_name": "",
             "region": "North", "district": "One District", "latitude": "1.1", "longitude": "32.1"},
            {"nhfr_identifier": "4", "facility_name": "Duplicate Clinic", "short_name": "",
             "region": "North", "district": "One District", "latitude": "1.2", "longitude": "32.2"},
        ]
        report_rows = [
            {"facility": "North Clinic HC III", "region": "North", "district": "One",
             "status": "Active", "rate": 0.8},
            {"facility": "No Coordinates Clinic", "region": "North", "district": "One",
             "status": "Silent", "rate": None},
            {"facility": "Duplicate Clinic", "region": "North", "district": "One",
             "status": "At risk", "rate": 0.5},
            {"facility": "Not in master", "region": "North", "district": "One",
             "status": "Dropped off", "rate": 0.2},
        ]

        points, unresolved, counts = match_eregister_facilities(report_rows, master_rows)

        self.assertEqual(len(points), 1)
        self.assertEqual(points[0]["facility"], "North Clinic HC III")
        self.assertEqual((points[0]["latitude"], points[0]["longitude"]), (1.25, 32.5))
        self.assertEqual(counts, {
            "eregister_facilities": 4,
            "mapped": 1,
            "unmatched": 1,
            "missing_coordinates": 1,
            "ambiguous": 1,
        })
        self.assertEqual({row["map_issue"] for row in unresolved}, {
            "No exact master-list match",
            "Master-list match has no valid coordinates",
            "Ambiguous master-list match",
        })

    def test_map_popup_escapes_facility_text_and_reports_mapping_counts(self):
        html = build_facility_map(
            [{"facility": "<Clinic>", "region": "North", "district": "One", "status": "Active",
              "rate": 0.8, "latitude": 1.25, "longitude": 32.5}],
            {"eregister_facilities": 1, "mapped": 1, "unmatched": 0,
             "missing_coordinates": 0, "ambiguous": 0},
            "2026-01-01 to 2026-01-07",
            "/api/facility-map/unmatched.csv",
        ).decode("utf-8")

        self.assertIn("OpenStreetMap", html)
        self.assertIn("2026-01-01 to 2026-01-07", html)
        self.assertIn(r"\u003cClinic\u003e", html)
        self.assertIn("function safeText", html)
        self.assertNotIn('"<Clinic>"', html)

    def test_map_includes_boundary_layers_and_historical_source_caveat(self):
        boundaries = {
            1: [{
                "type": "Feature", "id": "UG1",
                "properties": {"name": "Northern", "level_label": "ADM1 - source region"},
                "geometry": {"type": "Polygon", "coordinates": [[[32, 1], [33, 1], [32, 1]]]},
            }],
        }
        html = build_facility_map(
            [],
            {"eregister_facilities": 0, "mapped": 0, "unmatched": 0,
             "missing_coordinates": 0, "ambiguous": 0},
            "2026-01-01 to 2026-01-07",
            "/api/facility-map/unmatched.csv",
            boundaries,
            {
                "boundary_vintage": "2020-08-24",
                "caveat": "135 district polygons; no parish layer.",
                "source_url": "https://data.humdata.org/dataset/example",
                "license": "CC BY 3.0 IGO",
                "license_url": "https://creativecommons.org/licenses/by/3.0/igo/",
            },
        ).decode("utf-8")

        self.assertIn("ADM1 - source region", html)
        self.assertIn("2020-08-24", html)
        self.assertIn("135 district polygons; no parish layer.", html)
        self.assertIn("not joined to eRegister totals", html)
        self.assertIn("boundary-layers", html)

    def test_unresolved_csv_neutralizes_spreadsheet_formulas(self):
        content = unresolved_facilities_csv([{
            "facility": "=2+2", "region": "North", "district": "One",
            "status": "Active", "rate": 0.8, "map_issue": "No exact master-list match",
        }]).decode("utf-8-sig")
        rows = list(csv.reader(io.StringIO(content)))

        self.assertEqual(rows[1][0], "'=2+2")

    def test_debrief_contains_one_scoped_submission_map_not_a_second_point_map(self):
        row = {
            "facility": "North Clinic HC III", "region": "North", "district": "One District",
            "status": "Active", "rate": 0.8, "history_matchable": True,
        }
        bundle = {
            "report": {"id": 1, "name": "week.xlsx", "window": "2026-01-01 to 2026-01-07",
                       "window_end": "2026-01-07"},
            "rows": [row],
        }
        boundaries = {
            2: [{
                "id": "D1",
                "properties": {"name": "One District"},
                "geometry": {
                    "type": "Polygon",
                    "coordinates": [[[32, 1], [33, 1], [33, 2], [32, 2], [32, 1]]],
                },
            }],
        }

        deck = Presentation(io.BytesIO(debrief.make_debrief(
            "district", "North", "One District", [bundle], [row], Path("missing-logo.png"),
            administrative_boundaries=boundaries,
            boundary_metadata={"caveat": "Reference boundaries only."},
        )))

        map_slides = [
            slide for slide in deck.slides
            if any(
                shape.has_text_frame and "Submission-Grade Choropleth" in shape.text
                for shape in slide.shapes
            )
        ]
        self.assertEqual(len(map_slides), 1)
        pictures = [shape for shape in map_slides[0].shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
        self.assertEqual(len(pictures), 1)
        with Image.open(io.BytesIO(pictures[0].image.blob)) as image:
            colors = {
                color for _, color in image.convert("RGB").getcolors(image.width * image.height)
            }
        self.assertIn((57, 131, 90), colors)
        self.assertFalse(any(
            shape.has_text_frame and "Facility Locations" in shape.text
            for slide in deck.slides for shape in slide.shapes
        ))

    def test_map_endpoint_scopes_to_latest_report_and_exports_unmatched_facilities(self):
        report = {
            "window": "2026-01-01 to 2026-01-07",
            "window_end": "2026-01-07",
            "rows": [
                {"facility": "Mapped Clinic", "region": "North", "district": "One",
                 "status": "Active", "rate": 0.8},
                {"facility": "Unmatched Clinic", "region": "North", "district": "One",
                 "status": "Silent", "rate": None},
                {"facility": "Outside Filter", "region": "South", "district": "Two",
                 "status": "Active", "rate": 0.7},
            ],
        }
        master = [{
            "nhfr_identifier": "1", "facility_name": "Mapped Clinic", "short_name": "",
            "region": "North", "district": "One District", "latitude": "1.25", "longitude": "32.5",
        }, {
            "nhfr_identifier": "2", "facility_name": "Master-only Clinic", "short_name": "",
            "region": "North", "district": "One District", "latitude": "1.3", "longitude": "32.6",
        }]
        server = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        try:
            with patch.object(app, "user_for_token", return_value={"roles": ["Superuser"]}), \
                    patch.object(app, "scope_rows", side_effect=lambda rows, user, scope="output": list(rows)), \
                    patch.object(app, "latest_data_for_user", return_value=report), \
            patch.object(app, "database_master_facilities", return_value=master), \
            patch.object(app, "database_administrative_boundaries", return_value=({}, {})):
                base_url = f"http://127.0.0.1:{server.server_port}"
                request = Request(
                    base_url + "/api/facility-map?region=North",
                    headers={"Cookie": "statgate_session=test"},
                )
                try:
                    with urlopen(request) as response:
                        map_html = response.read().decode("utf-8")
                        self.assertEqual(response.status, 200)
                except HTTPError as error:
                    self.fail(f"Map endpoint failed: {error.read().decode('utf-8')}")
                self.assertIn("Mapped Clinic", map_html)
                self.assertNotIn("Master-only Clinic", map_html)
                self.assertNotIn("Outside Filter", map_html)
                self.assertIn("Unmatched:</b> 1", map_html)

                download_request = Request(
                    base_url + "/api/facility-map?region=North&download=1",
                    headers={"Cookie": "statgate_session=test"},
                )
                with urlopen(download_request) as response:
                    self.assertIn("attachment;", response.headers.get("Content-Disposition", ""))
                    self.assertIn("<title>eRegister facility map</title>", response.read().decode("utf-8"))

                png_request = Request(
                    base_url + "/api/facility-map.png?region=North",
                    headers={"Cookie": "statgate_session=test"},
                )
                with urlopen(png_request) as response:
                    image = response.read()
                    self.assertEqual(response.headers.get_content_type(), "image/png")
                    self.assertIn(".png", response.headers.get("Content-Disposition", ""))
                self.assertTrue(image.startswith(b"\x89PNG\r\n\x1a\n"))

                csv_request = Request(
                    base_url + "/api/facility-map/unmatched.csv?region=North",
                    headers={"Cookie": "statgate_session=test"},
                )
                with urlopen(csv_request) as response:
                    exported = response.read().decode("utf-8-sig")
                    self.assertEqual(response.status, 200)
                self.assertIn("Unmatched Clinic", exported)
                self.assertNotIn("Mapped Clinic", exported)
                self.assertNotIn("Outside Filter", exported)
        finally:
            server.shutdown()
            server.server_close()
            thread.join()


if __name__ == "__main__":
    unittest.main()
