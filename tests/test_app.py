import csv
import gzip
import hashlib
import json
import sys
import tempfile
import threading
import unittest
import zipfile
from io import BytesIO
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import Request, urlopen
from xml.etree import ElementTree
from unittest.mock import patch

from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "backend"))
test_argv = sys.argv
sys.argv = sys.argv[:1]
import app
sys.argv = test_argv
from debrief import make_debrief
from preview import slide_svg
from pptx import Presentation


class StatGateDataTests(unittest.TestCase):
    def setUp(self):
        self.original_database_url = app.DATABASE_URL
        self.original_preview_db = app.PREVIEW_DB
        self.temp_dir = tempfile.TemporaryDirectory()
        app.DATABASE_URL = ""
        app.PREVIEW_DB = Path(self.temp_dir.name) / "statgate-test.db"
        app.init_db()

    def tearDown(self):
        app.DATABASE_URL = self.original_database_url
        app.PREVIEW_DB = self.original_preview_db
        self.temp_dir.cleanup()

    def test_preview_svg_scales_slide_shapes_to_viewbox(self):
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))

        svg = slide_svg(slide)

        self.assertIn('viewBox="0 0 1280 720"', svg)
        self.assertIn('x="128.0" y="96.0" width="256.0" height="96.0"', svg)

    def test_debrief_summary_uses_actual_rate_coverage_and_all_reported_rates(self):
        rows = [
            {"status": "Dropped off", "rate": 0.25},
            {"status": "Active", "rate": None},
            {"status": "Silent", "rate": 0.75},
        ]

        from debrief import summary
        result = summary(rows)

        self.assertEqual(result["recording"], 2)
        self.assertAlmostEqual(result["recording_share"], 2 / 3)
        self.assertEqual(result["median_rate"], 0.5)

    def test_debrief_uses_configured_target_and_filters_ambiguous_history(self):
        rows = [
            {"facility": " Clinic  A ", "region": "North", "district": "One", "status": "Active",
             "rate": 0.9, "history_matchable": True},
            {"facility": "Clinic B", "region": "North", "district": "One", "status": "Active",
             "rate": 0.4, "history_matchable": False},
        ]
        bundles = [{"report": {"id": 1, "window_end": "2026-01-04", "window": "2026-01-01 to 2026-01-04"},
                    "rows": rows}]
        slides = make_debrief("district", "North", "One", bundles, rows, Path("missing-logo.png"), 0.7)
        presentation = Presentation(BytesIO(slides))
        slide_text = "\n".join(shape.text for slide in presentation.slides
                               for shape in slide.shapes if shape.has_text_frame)
        self.assertIn("70% or more is the green (on-track) band", slide_text)

        from debrief import add_facility_heatmap
        presentation = Presentation()
        heatmap_slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        add_facility_heatmap(heatmap_slide, rows, bundles, "One District", 0, 1, 0.7)
        facility_table = next(shape.table for shape in heatmap_slide.shapes if shape.has_table)
        facility_names = [facility_table.cell(row, 0).text for row in range(1, len(facility_table.rows))]
        self.assertEqual(facility_names, [" Clinic  A "])

    def test_quality_checklist_identifies_unknown_and_missing_fields(self):
        records = [{
            "facility": "Example Clinic",
            "region": "North",
            "district": "One",
            "status": "Unknown",
            "raw_status": "Unclear status",
            "rate": None,
            "history_matchable": False,
        }]
        metadata = {
            "period_source": "Overview sheet",
            "facility_sheet": "Facilities Consistency",
            "field_presence": {
                "facility": True, "region": True, "district": True,
                "status": True, "rate": False, "ownership": False,
                "facility_level": False, "services_recorded": False,
            },
        }

        quality = app.import_quality(records, metadata)

        self.assertEqual(quality["verdict"], "Import with review")
        self.assertEqual(quality["unknown_status_labels"], ["Unclear status"])
        self.assertEqual(quality["missing_optional_fields"], ["Ownership", "Facility level", "Services recorded"])
        self.assertFalse(next(item for item in quality["checklist"] if item["label"] == "Required fields present")["ok"])

    def test_supplied_workbook_produces_period_and_schema_metadata(self):
        workbook = Path(__file__).resolve().parents[1] / "data" / "reports" / "eRegisters_Use_Consistency_Report_22-11-2026.xlsx"
        start, end, records, metadata = app.parse_xlsx(workbook.read_bytes(), workbook.name)
        quality = app.import_quality(records, metadata)

        self.assertEqual(end, "2026-11-22")
        self.assertEqual(metadata["period_source"], "Overview sheet")
        self.assertTrue(next(item for item in quality["checklist"] if item["label"] == "Facility consistency sheet present")["ok"])
        self.assertEqual(quality["facilities"], len(records))

    def test_followup_action_survives_report_replacement(self):
        record = {
            "source_row": 4, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "At risk", "rate": 0.6, "history_matchable": True,
        }
        app.save_report("first.xlsx", "2026-01-01", "2026-01-31", [record])
        first = app.followup_data()["facilities"][0]
        app.update_followup_action({
            "report_id": first["report_id"], "source_row": first["source_row"],
            "assigned_to": "District team", "due_date": "2026-02-05",
            "barrier": "Connectivity/network", "note": "Check register synchronization.", "state": "In progress",
        })

        replacement = dict(record, source_row=9, rate=0.7)
        app.save_report("replacement.xlsx", "2026-01-01", "2026-01-31", [replacement], replace=True)
        updated = app.followup_data()["facilities"][0]

        self.assertEqual(updated["assigned_to"], "District team")
        self.assertEqual(updated["due_date"], "2026-02-05")
        self.assertEqual(updated["note"], "Check register synchronization.")
        self.assertEqual(updated["barrier"], "Connectivity/network")
        self.assertEqual(updated["state"], "In progress")

    def test_reported_barrier_and_new_debrief_sections(self):
        previous = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "rate": 0.9, "days_since_last": 1, "history_matchable": True,
            "ownership": "GOV", "facility_level": "HC III", "services_recorded": 3,
        }
        current = {**previous, "status": "At risk", "last_status": "Active", "movement": "Worsened",
                   "rate": 0.6, "days_since_last": 8, "services_recorded": None}
        app.save_report("previous.xlsx", "2026-01-01", "2026-01-07", [previous])
        app.save_report("current.xlsx", "2026-01-08", "2026-01-14", [current])
        action = app.followup_data()["facilities"][0]
        app.update_followup_action({
            "report_id": action["report_id"], "source_row": action["source_row"],
            "assigned_to": "District team", "due_date": "2026-01-20",
            "barrier": "Connectivity/network", "note": "Confirm network coverage at facility.",
            "state": "In progress",
        })
        reports = app.debrief_bundles(include_overlaps=True)
        scoped = [{"report": report["report"], "rows": report["rows"]} for report in reports]
        deck = Presentation(BytesIO(make_debrief(
            "district", "North", "One", scoped, reports[-1]["rows"], Path("missing-logo.png"),
            comparison_bundles=scoped, followups=app.followup_data()["facilities"])))
        text_parts = []
        for slide in deck.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    text_parts.append(shape.text)
                if shape.has_table:
                    text_parts.extend(cell.text for row in shape.table.rows for cell in row.cells)
        text = "\n".join(text_parts)
        for title in ("Priority Facility Follow-up", "Data Coverage and Confidence",
                      "Status Movement and Repeat Risk", "Action Follow-through", "Mentorship Barriers",
                      "Daily Rate Target Attainment"):
            self.assertIn(title, text)
        self.assertIn("Connectivity/network", text)
        self.assertIn("District team", text)
        self.assertIn("Example Clinic", text)

    def test_followup_action_stays_visible_after_facility_is_no_longer_flagged(self):
        flagged = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "At risk", "rate": 0.6, "history_matchable": True,
        }
        app.save_report("first.xlsx", "2026-01-01", "2026-01-31", [flagged])
        first = app.followup_data()["facilities"][0]
        app.update_followup_action({
            "report_id": first["report_id"], "source_row": first["source_row"],
            "assigned_to": "District team", "due_date": "2026-02-05",
            "note": "Check register synchronization.", "state": "Resolved",
        })

        improved = {**flagged, "source_row": 8, "status": "Active", "rate": 0.85}
        app.save_report("second.xlsx", "2026-02-01", "2026-02-07", [improved])
        data = app.followup_data()

        self.assertEqual(len(data["facilities"]), 1)
        self.assertEqual(data["facilities"][0]["status"], "Active")
        self.assertFalse(data["facilities"][0]["is_priority"])
        self.assertIn("impact is not inferred", data["facilities"][0]["action_outcome"])
        self.assertEqual(data["summary"]["resolved"], 1)
        self.assertEqual(data["summary"]["priority_facilities"], 0)

    def test_saved_action_remains_editable_when_facility_is_absent_from_latest_report(self):
        flagged = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Silent", "history_matchable": True,
        }
        app.save_report("first.xlsx", "2026-01-01", "2026-01-31", [flagged])
        first = app.followup_data()["facilities"][0]
        app.update_followup_action({
            "report_id": first["report_id"], "source_row": first["source_row"],
            "assigned_to": "District team", "due_date": "2000-01-01",
            "note": "Confirm the facility is still operating.", "state": "Open",
        })
        app.save_report("second.xlsx", "2026-02-01", "2026-02-07", [])

        stale = app.followup_data()
        self.assertEqual(stale["facilities"][0]["status"], "Not in latest report")
        self.assertEqual(stale["summary"]["overdue"], 1)
        self.assertEqual(stale["summary"]["not_in_latest_report"], 1)
        app.update_followup_action({
            "identity_key": stale["facilities"][0]["identity_key"],
            "assigned_to": "District supervisor", "due_date": "2000-01-01",
            "note": "Escalated for verification.", "state": "In progress",
        })

        updated = app.followup_data()["facilities"][0]
        self.assertEqual(updated["assigned_to"], "District supervisor")
        self.assertEqual(updated["state"], "In progress")
        self.assertEqual(updated["note"], "Escalated for verification.")

    def test_followup_summary_separates_unassigned_open_and_overdue_items(self):
        records = [
            {"source_row": 1, "facility": "No Action Clinic", "region": "North", "district": "One",
             "status": "At risk", "history_matchable": True},
            {"source_row": 2, "facility": "Overdue Clinic", "region": "North", "district": "One",
             "status": "Silent", "history_matchable": True},
            {"source_row": 3, "facility": "Active Clinic", "region": "North", "district": "One",
             "status": "Dropped off", "history_matchable": True},
        ]
        app.save_report("first.xlsx", "2026-01-01", "2026-01-31", records)
        facilities = {row["facility"]: row for row in app.followup_data()["facilities"]}
        app.update_followup_action({
            "report_id": facilities["Overdue Clinic"]["report_id"],
            "source_row": facilities["Overdue Clinic"]["source_row"],
            "assigned_to": "District team", "due_date": "2000-01-01",
            "state": "Open",
        })
        app.update_followup_action({
            "report_id": facilities["Active Clinic"]["report_id"],
            "source_row": facilities["Active Clinic"]["source_row"],
            "assigned_to": "Facility in-charge", "state": "In progress",
        })

        summary = app.followup_data()["summary"]
        self.assertEqual(summary["priority_facilities"], 3)
        self.assertEqual(summary["no_action_logged"], 1)
        self.assertEqual(summary["unassigned"], 1)
        self.assertEqual(summary["open"], 1)
        self.assertEqual(summary["in_progress"], 1)
        self.assertEqual(summary["overdue"], 1)
        self.assertEqual(summary["resolved"], 0)

    def test_invalid_followup_state_is_rejected(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Silent", "history_matchable": True,
        }
        app.save_report("first.xlsx", "2026-01-01", "2026-01-31", [record])
        facility = app.followup_data()["facilities"][0]

        with self.assertRaisesRegex(ValueError, "valid follow-up state"):
            app.update_followup_action({
                "report_id": facility["report_id"], "source_row": facility["source_row"],
                "state": "Unknown",
            })
        with self.assertRaisesRegex(ValueError, "valid reported barrier"):
            app.update_followup_action({
                "report_id": facility["report_id"], "source_row": facility["source_row"],
                "barrier": "Assumed from low rate",
            })

    def test_followup_http_api_saves_action_and_rejects_bad_state(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Silent", "history_matchable": True,
        }
        app.save_report("first.xlsx", "2026-01-01", "2026-01-31", [record])
        server = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        try:
            base_url = f"http://127.0.0.1:{server.server_port}"
            with urlopen(f"{base_url}/api/actions") as response:
                facility = json.loads(response.read())["facilities"][0]
            payload = {
                "report_id": facility["report_id"], "source_row": facility["source_row"],
                "assigned_to": "District team", "due_date": "2026-02-05",
                "note": "Check synchronization.", "state": "In progress",
            }
            request = Request(f"{base_url}/api/actions", data=json.dumps(payload).encode(),
                              headers={"Content-Type": "application/json"}, method="POST")
            with urlopen(request) as response:
                self.assertEqual(json.loads(response.read())["ok"], True)
            with urlopen(f"{base_url}/api/actions") as response:
                saved = json.loads(response.read())["facilities"][0]
            self.assertEqual(saved["assigned_to"], "District team")
            self.assertEqual(saved["state"], "In progress")

            payload["state"] = "Invalid"
            request = Request(f"{base_url}/api/actions", data=json.dumps(payload).encode(),
                              headers={"Content-Type": "application/json"}, method="POST")
            with self.assertRaises(HTTPError) as error:
                urlopen(request)
            self.assertEqual(error.exception.code, 400)
        finally:
            server.shutdown()
            server.server_close()
            thread.join()

    def test_sop_page_and_endpoints_are_removed(self):
        server = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        try:
            base_url = f"http://127.0.0.1:{server.server_port}"
            with urlopen(base_url) as response:
                page = response.read()
            self.assertNotIn(b'data-view="sop"', page)
            self.assertNotIn(b'id="view-sop"', page)
            for path in ("/SOP.md", "/api/sop"):
                with self.assertRaises(HTTPError) as error:
                    urlopen(f"{base_url}{path}")
                self.assertEqual(error.exception.code, 404)
        finally:
            server.shutdown()
            server.server_close()
            thread.join()

    def test_overlapping_reports_are_reported_by_day_count(self):
        records = [{
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "history_matchable": True,
        }]
        app.save_report("first.xlsx", "2026-01-01", "2026-01-31", records)
        overlap = app.overlapping_reports("2026-01-25", "2026-02-07")

        self.assertEqual(len(overlap), 1)
        self.assertEqual(overlap[0]["overlap_days"], 7)

    def test_json_api_uses_gzip_when_requested(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True,
        }
        app.save_report("gzip.xlsx", "2026-01-01", "2026-01-31", [record])
        server = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        try:
            request = Request(f"http://127.0.0.1:{server.server_port}/api/data",
                              headers={"Accept-Encoding": "gzip"})
            with urlopen(request) as response:
                self.assertEqual(response.headers.get("Content-Encoding"), "gzip")
                self.assertEqual(response.headers.get("Vary"), "Accept-Encoding")
                self.assertIsInstance(json.loads(gzip.decompress(response.read())), dict)
        finally:
            server.shutdown()
            server.server_close()
            thread.join()

    def test_source_archive_keeps_selected_and_alternate_workbooks(self):
        canonical = b"canonical workbook bytes"
        alternate = b"alternate workbook bytes"
        report_row = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "history_matchable": True,
        }
        with tempfile.TemporaryDirectory() as source_dir:
            source_path = Path(source_dir)
            (source_path / "canonical.xlsx").write_bytes(canonical)
            (source_path / "alternate.xlsx").write_bytes(alternate)
            with patch.object(app, "REPORT_DIR", source_path), \
                    patch.object(app, "parse_xlsx", return_value=(
                        "2026-01-01", "2026-01-07", [report_row], {"period_source": "Overview sheet"})):
                app.save_report(
                    "canonical.xlsx", "2026-01-01", "2026-01-07", [report_row],
                    source_hash=hashlib.sha256(canonical).hexdigest(),
                    period_source="Overview sheet", source_content=canonical,
                )
                app.sync_report_sources()

        with app.db() as con:
            sources = [dict(row) for row in con.execute(
                "SELECT name,is_selected,import_status,source_bytes FROM statgate_report_sources ORDER BY name"
            )]
            row_count = con.execute("SELECT COUNT(*) AS n FROM statgate_report_source_rows").fetchone()["n"]

        self.assertEqual([source["name"] for source in sources], ["alternate.xlsx", "canonical.xlsx"])
        self.assertEqual(sources[0]["import_status"], "alternate_source")
        self.assertFalse(sources[0]["is_selected"])
        self.assertEqual(bytes(sources[0]["source_bytes"]), alternate)
        self.assertEqual(sources[1]["import_status"], "selected")
        self.assertTrue(sources[1]["is_selected"])
        self.assertEqual(bytes(sources[1]["source_bytes"]), canonical)
        self.assertEqual(row_count, 2)

    def test_master_facility_reference_is_loaded_from_database(self):
        master_path = Path(self.temp_dir.name) / "master-facility-list.csv"
        row = {column: "" for column in app.MASTER_FACILITY_COLUMNS}
        row.update({
            "nhfr_identifier": "100", "facility_name": "Example Health Centre",
            "short_name": "Example HC", "region": "North", "district": "One District",
            "latitude": "1.25", "longitude": "32.5",
        })
        with master_path.open("w", encoding="utf-8", newline="") as output:
            writer = csv.DictWriter(output, fieldnames=app.MASTER_FACILITY_COLUMNS)
            writer.writeheader()
            writer.writerow(row)

        with patch.object(app, "MASTER_FACILITY_FILE", master_path):
            app.sync_master_facilities()
            master_rows = app.database_master_facilities()

        self.assertEqual(len(master_rows), 1)
        self.assertEqual(master_rows[0]["facility_name"], "Example Health Centre")
        self.assertEqual(master_rows[0]["latitude"], "1.25")
        with app.db() as con:
            source = con.execute(
                "SELECT source_sha256,source_bytes FROM statgate_reference_files"
            ).fetchone()
        self.assertEqual(
            source["source_sha256"],
            hashlib.sha256(master_path.read_bytes()).hexdigest(),
        )
        self.assertEqual(bytes(source["source_bytes"]), master_path.read_bytes())

    def test_administrative_boundaries_are_archived_in_reference_database(self):
        layers = {
            1: [{
                "type": "Feature", "id": "UG1",
                "properties": {"level": 1, "name": "Northern"},
                "geometry": {"type": "Polygon", "coordinates": [[[32, 1], [33, 1], [32, 1]]]},
            }],
            2: [], 3: [], 4: [],
        }
        source_bytes = b"validated boundary archive"
        with patch.object(app, "parse_boundary_archive", return_value=layers):
            stored = app.import_administrative_boundaries(source_bytes)
            saved_layers, metadata = app.database_administrative_boundaries()

        self.assertFalse(stored["already_imported"])
        self.assertEqual(saved_layers[1][0]["properties"]["name"], "Northern")
        self.assertEqual(metadata["boundary_vintage"], app.BOUNDARY_VINTAGE)
        with app.db() as con:
            source = con.execute(
                "SELECT source_bytes,license FROM statgate_boundary_sources"
            ).fetchone()
            boundary_count = con.execute(
                "SELECT COUNT(*) AS n FROM statgate_administrative_boundaries"
            ).fetchone()["n"]
        self.assertEqual(bytes(source["source_bytes"]), source_bytes)
        self.assertEqual(source["license"], app.BOUNDARY_LICENSE)
        self.assertEqual(boundary_count, 1)

    def test_exact_duplicates_and_incomplete_rows_are_quarantined_not_deleted(self):
        complete = {
            "source_row": 2, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "clients": 10,
            "history_matchable": True,
        }
        duplicate = dict(complete, source_row=3)
        incomplete = {
            "source_row": 4, "facility": "", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.5, "clients": 4,
            "history_matchable": False,
        }
        records = [complete, duplicate, incomplete]
        quality = app.import_quality(records)
        app.save_report("cleaning.xlsx", "2026-01-01", "2026-01-31", records, quality=quality)
        with app.db() as con:
            report_id = con.execute("SELECT id FROM statgate_reports").fetchone()["id"]
            app.replace_report_rows(con, report_id, records)

        data = app.report_data()
        with app.db() as con:
            stored = con.execute("SELECT COUNT(*) AS n FROM statgate_facility_rows").fetchone()["n"]

        self.assertEqual(stored, 3)
        self.assertEqual(data["latest"]["facilities"], 1)
        self.assertEqual(len(data["latest"]["rows"]), 1)
        self.assertEqual(data["latest"]["clients_total"], 10)
        self.assertEqual(data["latest"]["quality"]["data_cleaning"], {
            "source_rows": 3, "analysis_rows": 1, "exact_duplicate_rows": 1, "quarantined_rows": 1,
        })

    def test_comparisons_keep_only_newest_non_overlapping_windows(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True,
        }
        app.save_report("jan.xlsx", "2026-01-01", "2026-01-31", [record])
        app.save_report("feb.xlsx", "2026-01-15", "2026-02-14", [record])
        app.save_report("mar.xlsx", "2026-02-15", "2026-03-16", [record])

        data = app.report_data()
        trend = app.performance_trend_data()
        bundles = app.debrief_bundles()
        presentation = Presentation(BytesIO(
            make_debrief("region", "North", "", bundles, bundles[-1]["rows"], Path("missing-logo.png"))))
        slide_text = "\n".join(shape.text for slide in presentation.slides
                               for shape in slide.shapes if shape.has_text_frame)

        self.assertEqual([report["name"] for report in data["reports"]], ["feb.xlsx", "mar.xlsx"])
        self.assertEqual(len(data["all_reports"]), 3)
        self.assertFalse(data["all_reports"][0]["comparison_eligible"])
        self.assertEqual(trend["excluded_overlapping_reports"], 1)
        self.assertEqual([period["window_end"] for period in trend["periods"]],
                         ["2026-01-31", "2026-02-14", "2026-02-21", "2026-02-28",
                          "2026-03-07", "2026-03-14", "2026-03-16"])
        missing_period = next(period for period in trend["periods"]
                              if period["window_end"] == "2026-02-21")
        self.assertTrue(missing_period["missing"])
        self.assertNotIn("proxy", missing_period)
        self.assertIsNone(missing_period["active_share"])
        self.assertFalse(missing_period["comparison_eligible"])
        self.assertTrue(next(period for period in trend["periods"]
                             if period["window_end"] == "2026-02-14")["active_share"] is not None)
        self.assertTrue(next(period for period in trend["periods"]
                             if period["window_end"] == "2026-02-14")["comparison_eligible"])
        self.assertTrue(next(period for period in trend["periods"]
                             if period["window_end"] == "2026-02-14")["baseline"])
        missing_coverage = next(period for period in data["periods"]
                                if period["window_end"] == "2026-02-21")
        self.assertIsNone(missing_coverage["coverage"])
        heatmap = app.facility_heatmap_data("North", "One")
        missing_heatmap_period = next(index for index, period in enumerate(heatmap["periods"])
                                      if period["window_end"] == "2026-02-21")
        self.assertTrue(heatmap["periods"][missing_heatmap_period]["missing"])
        self.assertNotIn("proxy", heatmap["periods"][missing_heatmap_period])
        self.assertIsNone(heatmap["facilities"][0]["rates"][missing_heatmap_period])
        self.assertEqual([bundle["report"]["name"] for bundle in bundles], ["feb.xlsx", "mar.xlsx"])
        self.assertNotIn("Not uploaded", slide_text)
        self.assertIn("rolling windows can overlap", slide_text.lower())

    def test_debrief_heatmap_keeps_overlapping_uploaded_reports(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True,
        }
        for name, start, end, rate in (
                ("jan.xlsx", "2026-01-01", "2026-01-31", 0.5),
                ("feb.xlsx", "2026-01-15", "2026-02-14", 0.6),
                ("mar.xlsx", "2026-02-15", "2026-03-16", 0.8)):
            app.save_report(name, start, end, [dict(record, rate=rate)])

        comparisons = app.debrief_bundles()
        all_reports = app.debrief_bundles(include_overlaps=True)
        scope = lambda bundles: [{"report": bundle["report"], "rows": bundle["rows"]}
                                 for bundle in bundles]
        all_scoped = scope(all_reports)
        deck = Presentation(BytesIO(make_debrief(
            "region", "North", "", all_scoped, all_reports[-1]["rows"],
            Path("missing-logo.png"), heatmap_bundles=all_scoped)))
        heatmap_slides = [slide for slide in deck.slides
                          if any("Facility Daily Recording Rate" in shape.text
                                 for shape in slide.shapes if shape.has_text_frame)]
        self.assertEqual(len(comparisons), 2)
        self.assertEqual(len(all_reports), 3)
        self.assertEqual(len(heatmap_slides), 1)
        headers = [cell.text for shape in heatmap_slides[0].shapes if shape.has_table
                   for cell in shape.table.rows[0].cells]
        self.assertEqual(headers, ["Facility", "31 Jan", "14 Feb", "16 Mar", "Latest status"])
        trend_slides = [slide for slide in deck.slides
                        if any("Performance" in shape.text for shape in slide.shapes if shape.has_text_frame)
                        and any(shape.has_chart for shape in slide.shapes)]
        self.assertTrue(trend_slides)
        from pptx.enum.chart import XL_CHART_TYPE
        doughnut = next(shape.chart for shape in trend_slides[0].shapes
                        if shape.has_chart and shape.chart.chart_type == XL_CHART_TYPE.DOUGHNUT)
        self.assertFalse(doughnut.has_legend)
        embedded_labels = doughnut.plots[0].data_labels
        self.assertFalse(embedded_labels.show_value)
        self.assertFalse(embedded_labels.show_category_name)
        self.assertFalse(embedded_labels.show_percentage)
        trend_chart = next(shape.chart for shape in trend_slides[0].shapes
                           if shape.has_chart and shape.chart.chart_type == XL_CHART_TYPE.LINE)
        self.assertEqual(len(trend_chart.series[0].points), 3)
        chart_labels = [shape for shape in trend_slides[0].shapes
                        if shape.name.startswith("_statgate_chart_label")]
        self.assertGreaterEqual(len(chart_labels), 12)
        chart_key = [shape for shape in trend_slides[0].shapes
                     if shape.name.startswith("statgate_chart_key_")]
        self.assertTrue(any(shape.text == "Active" for shape in chart_key))
        self.assertTrue(any(shape.text == "1" for shape in chart_key))
        from preview import slide_svg
        preview_svg = slide_svg(trend_slides[0])
        self.assertIn("FACILITIES", preview_svg)
        self.assertIn("100%", preview_svg)
        summary_slide = next(slide for slide in deck.slides
                             if any("Summary by Period" in shape.text
                                    for shape in slide.shapes if shape.has_text_frame))
        summary_table = next(shape.table for shape in summary_slide.shapes if shape.has_table)
        self.assertEqual(len(summary_table.rows) - 1, 3)

    def test_quality_history_returns_report_metadata_without_facility_rows(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True,
        }
        quality = app.import_quality([record], {
            "period_source": "Overview sheet",
            "field_presence": {key: True for key in ("facility", "region", "district", "status", "rate",
                                                      "ownership", "facility_level", "services_recorded")},
        })
        app.save_report("quality.xlsx", "2026-01-01", "2026-01-31", [record],
                        quality=quality, source_hash="a" * 64, period_source="Overview sheet")

        data = app.quality_history_data()

        self.assertEqual(len(data["all_reports"]), 1)
        report = data["all_reports"][0]
        self.assertEqual(report["name"], "quality.xlsx")
        self.assertEqual(report["quality"]["data_cleaning"]["source_rows"], 1)
        self.assertNotIn("rows", report)

    def test_dashboard_rows_are_compact_until_facility_details_are_requested(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True,
            "facility_history": "Historical values not needed for the dashboard overview.",
        }
        app.save_report("compact.xlsx", "2026-01-01", "2026-01-31", [record])

        data = app.report_data()
        overview = data["latest"]["rows"][0]
        details = app.latest_facility_data()["rows"][0]

        self.assertEqual(overview["facility"], record["facility"])
        self.assertNotIn("facility_history", overview)
        self.assertTrue(all("rows" not in report for report in data["all_reports"]))
        self.assertTrue(all("quality" not in report for report in data["reports"]))
        self.assertEqual(details["source_row"], record["source_row"])
        self.assertEqual(details["facility_history"], record["facility_history"])

    def test_legacy_report_checklist_marks_source_columns_unverified(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True,
        }
        app.save_report("historical.xlsx", "2026-01-01", "2026-01-31", [record])

        quality = app.report_data()["latest"]["quality"]
        required_fields = next(item for item in quality["checklist"] if item["label"] == "Required fields present")

        self.assertEqual(quality["verdict"], "Historical data only")
        self.assertTrue(required_fields["unverified"])
        self.assertIsNone(required_fields["ok"])

    def test_debrief_includes_glossary_and_source_fingerprint(self):
        record = {
            "source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
            "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True,
        }
        metadata = {
            "period_source": "Overview sheet",
            "facility_sheet": "Facilities Consistency",
            "duplicate_sources": ["duplicate.xlsx"],
            "field_presence": {key: True for key in ("facility", "region", "district", "status", "rate",
                                                      "ownership", "facility_level", "services_recorded")},
        }
        quality = app.import_quality([record], metadata)
        app.save_report("source.xlsx", "2026-01-01", "2026-01-31", [record],
                        source_hash="a" * 64, quality=quality, period_source="Overview sheet")
        bundles = app.debrief_bundles()
        slides = make_debrief("region", "North", "", bundles, bundles[-1]["rows"], Path("missing-logo.png"))
        presentation = Presentation(BytesIO(slides))
        slide_text = "\n".join(shape.text for slide in presentation.slides for shape in slide.shapes if shape.has_text_frame)

        self.assertIn("Glossary: What the Terms Mean", slide_text)
        self.assertIn("SHA-256 aaaaaaaaaaaa", slide_text)
        self.assertNotIn("workbooks shared the report end date", slide_text)
        glossary = ElementTree.fromstring(slide_svg(presentation.slides[1]))
        client_totals = next(
            text for text in glossary.iter("{http://www.w3.org/2000/svg}text")
            if text.text == "Client totals — counted for each reporting window."
        )
        self.assertLess(float(client_totals.attrib["y"]), 680)

    def test_weekly_facility_risk_and_status_movement_use_exact_weekly_history(self):
        periods = [
            ("2026-01-04", "Active", 0.85, "Active", 0.90),
            ("2026-01-11", "At risk", 0.65, "Active", 0.85),
            ("2026-01-18", "At risk", 0.60, "Active", 0.85),
            ("2026-01-25", "Silent", 0.50, "Active", 0.70),
        ]
        for index, (end, first_status, first_rate, second_status, second_rate) in enumerate(periods):
            report_end = app.datetime.strptime(end, "%Y-%m-%d").date()
            start = (report_end - app.timedelta(days=6)).isoformat()
            records = [
                {"source_row": 1, "facility": "Priority Clinic", "region": "North", "district": "One",
                 "status": first_status, "raw_status": first_status, "rate": first_rate, "history_matchable": True},
                {"source_row": 2, "facility": "Watch Clinic", "region": "North", "district": "One",
                 "status": second_status, "raw_status": second_status, "rate": second_rate,
                 "history_matchable": True},
            ]
            app.save_report(f"week-{index}.xlsx", start, end, records)

        latest = {row["facility"]: row for row in app.latest_facility_data()["rows"]}
        self.assertEqual(latest["Priority Clinic"]["consecutive_flagged_weeks"], 3)
        self.assertEqual(latest["Priority Clinic"]["status_movement"], "Worsened")
        self.assertEqual(latest["Priority Clinic"]["risk_band"], "Priority now")
        self.assertAlmostEqual(latest["Watch Clinic"]["rate_change_points"], -15.0)
        self.assertEqual(latest["Watch Clinic"]["risk_band"], "Watch next week")
        self.assertIn("fell 15.0 points", latest["Watch Clinic"]["risk_reason"])

        periods_by_end = {row["window_end"]: row for row in app.performance_trend_data()["periods"]}
        self.assertEqual(periods_by_end["2026-01-11"]["status_movement"],
                         {"improved": 0, "unchanged": 1, "worsened": 1})
        self.assertEqual(periods_by_end["2026-01-18"]["repeat_priority"], 1)
        self.assertEqual(periods_by_end["2026-01-25"]["repeat_priority"], 1)
        self.assertEqual(periods_by_end["2026-01-25"]["status_movement"],
                         {"improved": 0, "unchanged": 1, "worsened": 1})

    def test_facility_xlsx_line_list_is_valid_and_uses_safe_text_cells(self):
        workbook = app.build_facility_line_list_xlsx([{
            "facility": "=1+1 <Clinic>", "region": "North", "district": "One", "rate": 0.75,
            "status": "Active", "risk_band": "Stable", "risk_reason": "Rate is on target.",
            "consecutive_flagged_weeks": 0,
        }])

        with zipfile.ZipFile(BytesIO(workbook)) as package:
            self.assertEqual(package.testzip(), None)
            self.assertIn("xl/worksheets/sheet1.xml", package.namelist())
            for name in package.namelist():
                if name.endswith(".xml") or name.endswith(".rels"):
                    ElementTree.fromstring(package.read(name))
            sheet = ElementTree.fromstring(package.read("xl/worksheets/sheet1.xml"))

        namespace = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        cells = {cell.attrib["r"]: cell for cell in sheet.findall(".//x:c", namespace)}
        self.assertEqual(cells["A2"].attrib["t"], "inlineStr")
        self.assertEqual(cells["A2"].findtext("x:is/x:t", namespaces=namespace), "=1+1 <Clinic>")
        self.assertEqual(cells["K2"].findtext("x:v", namespaces=namespace), "0.75")
        self.assertIn('autoFilter', [node.tag.split("}")[-1] for node in sheet])

    def test_facility_xlsx_export_returns_only_selected_facilities(self):
        records = [
            {"source_row": 1, "facility": "North Clinic", "region": "North", "district": "One",
             "status": "Active", "raw_status": "Active", "rate": 0.9, "history_matchable": True},
            {"source_row": 2, "facility": "South Clinic", "region": "South", "district": "Two",
             "status": "At risk", "raw_status": "At risk", "rate": 0.5, "history_matchable": True},
        ]
        app.save_report("latest.xlsx", "2026-01-01", "2026-01-31", records)
        server = app.ThreadingHTTPServer(("127.0.0.1", 0), app.Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        try:
            request_url = f"http://127.0.0.1:{server.server_port}/api/facilities/export.xlsx?district=Two&risk=Priority%20now"
            with urlopen(request_url) as response:
                self.assertEqual(response.status, 200)
                self.assertIn("spreadsheetml.sheet", response.headers.get("Content-Type", ""))
                self.assertIn(".xlsx", response.headers.get("Content-Disposition", ""))
                workbook = BytesIO(response.read())
            with zipfile.ZipFile(workbook) as package:
                sheet = ElementTree.fromstring(package.read("xl/worksheets/sheet1.xml"))
        finally:
            server.shutdown()
            server.server_close()
            thread.join()

        namespace = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        rows = sheet.findall(".//x:sheetData/x:row", namespace)
        self.assertEqual(len(rows), 2)
        values = [cell.findtext("x:is/x:t", namespaces=namespace)
                  for cell in rows[1].findall("x:c", namespace)]
        self.assertEqual(values[0], "South Clinic")

    def test_weekly_movement_does_not_bridge_a_missing_report_week(self):
        record = {"source_row": 1, "facility": "Example Clinic", "region": "North", "district": "One",
                  "status": "Active", "raw_status": "Active", "rate": 0.8, "history_matchable": True}
        app.save_report("first.xlsx", "2026-01-01", "2026-01-04", [record])
        record = {**record, "status": "At risk", "raw_status": "At risk"}
        app.save_report("later.xlsx", "2026-01-15", "2026-01-18", [record])

        history = app.latest_facility_data()["rows"][0]
        periods = {row["window_end"]: row for row in app.performance_trend_data()["periods"]}
        self.assertEqual(history["status_movement"], "Unknown")
        self.assertIsNone(periods["2026-01-18"]["status_movement"])
        self.assertIsNone(periods["2026-01-18"]["repeat_priority"])


if __name__ == "__main__":
    unittest.main()
