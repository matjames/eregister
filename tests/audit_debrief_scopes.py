"""Generate and check every region and district debrief for the current database."""
from __future__ import annotations

import os
import sys
from datetime import datetime
from io import BytesIO
from pathlib import Path

from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "backend"))
os.environ["DATABASE_URL"] = ""

import app
from debrief import make_debrief


def main():
    app.init_db()
    bundles = app.debrief_bundles()
    if not bundles:
        raise SystemExit("No reports are available to build debriefs.")
    latest = bundles[-1]
    all_bundles = app.debrief_bundles(include_overlaps=True)
    national_rows = latest["rows"]
    regions = sorted({str(row.get("region") or "Unknown") for row in national_rows})
    districts = sorted({(str(row.get("region") or "Unknown"),
                         str(row.get("district") or "Unknown")) for row in national_rows})
    target = float(app.get_targets().get("daily_recording_rate_target", 0.8))
    followups = app.followup_data().get("facilities", [])
    logo = ROOT / "frontend" / "assets" / "statgate-logo.png"
    scopes = [("region", region, "") for region in regions]
    scopes.extend(("district", region, district) for region, district in districts)
    checks = 0

    for level, region, district in scopes:
        selected = []
        for bundle in bundles:
            rows = [row for row in bundle["rows"]
                    if str(row.get("region") or "Unknown") == region]
            if level == "district":
                rows = [row for row in rows
                        if str(row.get("district") or "Unknown") == district]
            selected.append({"report": bundle["report"], "rows": rows})
        heatmap_selected = []
        for bundle in all_bundles:
            rows = [row for row in bundle["rows"]
                    if str(row.get("region") or "Unknown") == region]
            if level == "district":
                rows = [row for row in rows
                        if str(row.get("district") or "Unknown") == district]
            heatmap_selected.append({"report": bundle["report"], "rows": rows})
        if not selected[-1]["rows"]:
            raise AssertionError(f"No latest data for {level} {region} {district}")

        boundaries, boundary_metadata = app.database_administrative_boundaries(
            heatmap_selected[-1]["rows"]
        )
        presentation = Presentation(BytesIO(make_debrief(
            level, region, district, heatmap_selected, national_rows, logo, target,
            heatmap_bundles=heatmap_selected, comparison_bundles=selected,
            followups=followups, administrative_boundaries=boundaries,
            boundary_metadata=boundary_metadata)))
        text = "\n".join(shape.text for slide in presentation.slides
                         for shape in slide.shapes if shape.has_text_frame)
        scope_label = region if level == "region" else district
        map_slides = [
            slide for slide in presentation.slides
            if any(
                shape.has_text_frame and "Submission-Grade Choropleth" in shape.text
                for shape in slide.shapes
            )
        ]
        if len(map_slides) != 1 or not any(
                shape.shape_type == MSO_SHAPE_TYPE.PICTURE for shape in map_slides[0].shapes):
            raise AssertionError(f"Scoped choropleth is missing from {level} debrief: {scope_label}")
        if scope_label not in text:
            raise AssertionError(f"Scope label missing from {level} debrief: {scope_label}")
        if "proxy" in text.casefold():
            raise AssertionError(f"Proxy values mentioned in {level} debrief: {scope_label}")
        if f"{target * 100:.0f}% or more is the green" not in text:
            raise AssertionError(f"Configured target missing from {level} debrief: {scope_label}")
        expected_dates = {
            datetime.strptime(str(bundle["report"]["window_end"]), "%Y-%m-%d").strftime("%d %b")
            for bundle in heatmap_selected
        }
        heatmap_pages = []
        for slide in presentation.slides:
            if not any("Facility Daily Recording Rate" in shape.text
                       for shape in slide.shapes if shape.has_text_frame):
                continue
            table = next((shape.table for shape in slide.shapes if shape.has_table), None)
            if table:
                heatmap_pages.append({cell.text for cell in list(table.rows[0].cells)[1:-1]})
        if not heatmap_pages or any(dates != expected_dates for dates in heatmap_pages):
            raise AssertionError(
                f"Heatmap pages do not show all report windows together for {level} {scope_label}: "
                f"expected {len(expected_dates)} columns on every page")
        expected_windows = len(heatmap_selected)
        trend_charts = [shape.chart for slide in presentation.slides
                        for shape in slide.shapes if shape.has_chart
                        and shape.chart.chart_type == XL_CHART_TYPE.LINE]
        if not trend_charts or any(len(chart.series[0].points) != expected_windows
                                   for chart in trend_charts):
            raise AssertionError(
                f"Incomplete trend history for {level} {scope_label}: "
                f"expected {expected_windows} report periods in every chart")
        period_tables = []
        for slide in presentation.slides:
            if any("Summary by Period" in shape.text for shape in slide.shapes
                   if shape.has_text_frame):
                period_tables.extend(shape.table for shape in slide.shapes if shape.has_table)
        if not period_tables or any(len(table.rows) - 1 != expected_windows
                                    for table in period_tables):
            raise AssertionError(
                f"Incomplete period summary for {level} {scope_label}: "
                f"expected {expected_windows} report periods")
        for slide_number, slide in enumerate(presentation.slides, 1):
            for shape in slide.shapes:
                if (shape.left < 0 or shape.top < 0
                        or shape.left + shape.width > presentation.slide_width + 20_000
                        or shape.top + shape.height > presentation.slide_height + 20_000):
                    raise AssertionError(
                        f"Shape outside slide: {level} {scope_label}, slide {slide_number}, {shape.name}")
            shapes = list(slide.shapes)
            for index, left_shape in enumerate(shapes):
                if left_shape.shape_type == MSO_SHAPE_TYPE.LINE:
                    continue
                for right_shape in shapes[index + 1:]:
                    if right_shape.shape_type == MSO_SHAPE_TYPE.LINE:
                        continue
                    if ((left_shape.has_chart and right_shape.name.startswith("_statgate_chart_label"))
                            or (right_shape.has_chart and left_shape.name.startswith("_statgate_chart_label"))):
                        continue
                    # Chart text is intentionally layered over its chart. The small
                    # dark halo copies on doughnut percentages are also deliberate.
                    if (left_shape.name.startswith("_statgate_chart_label_ring")
                            and right_shape.name.startswith("_statgate_chart_label_ring")
                            and abs(left_shape.left - right_shape.left) < 12_000
                            and abs(left_shape.top - right_shape.top) < 12_000):
                        continue
                    x_overlap = min(left_shape.left + left_shape.width, right_shape.left + right_shape.width) - max(left_shape.left, right_shape.left)
                    y_overlap = min(left_shape.top + left_shape.height, right_shape.top + right_shape.height) - max(left_shape.top, right_shape.top)
                    if x_overlap <= 30_000 or y_overlap <= 30_000:
                        continue
                    left_contains = (left_shape.left <= right_shape.left and left_shape.top <= right_shape.top
                                     and left_shape.left + left_shape.width >= right_shape.left + right_shape.width
                                     and left_shape.top + left_shape.height >= right_shape.top + right_shape.height)
                    right_contains = (right_shape.left <= left_shape.left and right_shape.top <= left_shape.top
                                      and right_shape.left + right_shape.width >= left_shape.left + left_shape.width
                                      and right_shape.top + right_shape.height >= left_shape.top + left_shape.height)
                    if left_contains or right_contains:
                        continue
                    raise AssertionError(
                        f"Content overlap: {level} {scope_label}, slide {slide_number}: "
                        f"{left_shape.name} {left_shape.text if left_shape.has_text_frame else ''!r} "
                        f"at ({left_shape.left},{left_shape.top},{left_shape.width},{left_shape.height}) overlaps "
                        f"{right_shape.name} {right_shape.text if right_shape.has_text_frame else ''!r} "
                        f"at ({right_shape.left},{right_shape.top},{right_shape.width},{right_shape.height})")
        checks += 1
        if checks % 40 == 0:
            print(f"Checked {checks}/{len(scopes)} debriefs", flush=True)

    print(f"All {checks} debriefs passed for report ending {latest['report']['window_end']} "
          f"with the {target:.0%} target ({len(regions)} regions, {len(districts)} districts).")


if __name__ == "__main__":
    main()
