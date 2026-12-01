# StatGate

StatGate reads the supplied eRegister Excel reports into PostgreSQL and serves a local dashboard.

## Start a local preview (no PostgreSQL required)

Run `python backend/app.py` from the project folder, then open <http://127.0.0.1:8000>. With no `DATABASE_URL` configured, StatGate uses `data/statgate-preview.db` and imports one selected workbook per reporting week from `data/reports/` on first start.

## Connect PostgreSQL

1. Copy `.env.example` to `.env` and set `DATABASE_URL` to your PostgreSQL connection string.
2. Install the PostgreSQL driver with `python -m pip install -r backend/requirements.txt`.
3. Run `python backend/app.py` from the project folder.

StatGate creates `statgate_reports` and the row-preserving `statgate_facility_rows` table in the configured database (and migrates existing facility rows). On first start with an empty StatGate schema, it imports the supplied workbooks. Weekly uploads first show a plain-language normalization checklist: period source, required columns and values, recognized statuses, repeated facility-location rows, and missing optional analysis fields. Fully identical duplicate rows and rows missing facility identity/location or status are retained in the source table but excluded from analysis; rows with the same facility/location but differing values are preserved and flagged rather than merged. The review also shows the source file fingerprint. A report for an existing period requires an explicit replace action. A reporting period that cannot be found in the Overview sheet or filename is rejected rather than being assigned the current date. Ambiguous facility identities are excluded from facility-history matching.

A dedicated **Performance rankings** view ranks regions nationally, districts within a selected region, and facilities within a district or selected area. It offers metric and direction controls, drill-down actions, downloadable SVG/PNG visuals, and CSV exports.

The dashboard distinguishes Active status share from recording coverage (a non-empty daily recording rate). It includes status mix, reporting coverage, regional status heatmaps, district rankings, facility-by-window rate heatmaps, prior-to-current status transitions, rate-change direction, days-since-last-record buckets, ownership/level segments, service counts, and clients per recorded day. Most visuals can be downloaded as SVG or PNG; tabular facility data can also be exported as CSV. Comparison charts and debrief history use selected report windows; all reports remain available in report history. The Weekly reports view shows source filenames, SHA-256 fingerprints, period source, quality checklists, and comparison status.

Facility tables and follow-up actions load when **Facility explorer** is opened, and report-quality history loads when **Weekly reports** is opened, keeping those views' data out of initial dashboard loading.

The Facility explorer includes a follow-up action register for At risk, Silent, and Dropped off facilities. Users can assign an owner, set a due date, record a note, and track Open, In progress, Resolved, or Not applicable status. Actions are stored in the configured StatGate database and follow a facility across report replacements when its normalized name and location remain the same.

The Overview includes an indicator guide and a configurable daily recording-rate reference (1%–100%, initially 80%). The reference is shared by the overview, trend chart, rankings, and facility early-warning rules. Active share and rate coverage are separate measures and are not classified using the daily-rate reference. Overview filter combinations can be saved in the current browser.

The Weekly reports view includes source-quality history and a change audit for successful report imports/replacements, reference changes, and follow-up edits. Audit entries retain timestamps, report filenames, reporting periods, source fingerprints, quality verdicts, and replacement context. Local preview creates this audit table automatically on startup; PostgreSQL receives the same schema migration.

## Debrief presentations

Open **Debrief presentations** in the dashboard to download a PowerPoint for a selected region or district. Trend comparisons use the newest report plus older non-overlapping windows; facility rate heatmaps show every uploaded report window, including overlapping rolling reports. Regional decks include district comparisons and facility heatmaps; district decks focus on the selected district. The briefing includes reporting trends, status and recording indicators, ranking, discussion prompts, and an action plan. The supplied presentation is kept as a design and content reference in `templates/reference/`.

PowerPoint generation uses `python-pptx`, installed with `backend/requirements.txt`.

## Tests

Run the focused backend checks with `python -m unittest discover -s tests`. They cover report-quality checks, source-row quarantine without deletion, period-comparison selection, follow-up validation, and action persistence across report replacement.
