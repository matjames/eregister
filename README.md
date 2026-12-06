# StatGate

StatGate reads the supplied eRegister Excel reports into PostgreSQL and serves a local dashboard.

## Start a local preview (no PostgreSQL required)

Run `python backend/app.py` from the project folder, then open <http://127.0.0.1:8000>. With no `DATABASE_URL` configured, StatGate uses `data/statgate-preview.db` and imports one selected workbook per reporting week from `data/reports/` on first start.

## Connect PostgreSQL

1. Copy `.env.example` to `.env` and set `DATABASE_URL` to your PostgreSQL connection string.
2. Install the PostgreSQL driver with `python -m pip install -r backend/requirements.txt`.
3. Run `python backend/app.py` from the project folder.

PostgreSQL stores application data in the private `statgate_reports`, `statgate_identity`, `statgate_operations`, `statgate_reference`, and `statgate_audit` schemas. The connection search path excludes `public`; StatGate schemas and their tables do not grant access to the PostgreSQL `PUBLIC` role. On migration, existing StatGate tables in `public` are moved into their private schemas; unexpected or conflicting StatGate tables stop startup rather than being silently left behind. The public schema itself is not altered for unrelated applications.

On first start with an empty database, StatGate imports the selected workbook for each reporting window into the analytics tables and archives every source workbook—including alternate files for a window—in `statgate_reports`. The archive contains the original bytes, fingerprint, import-quality metadata, and parsed source rows. The master facility CSV and its original bytes are stored in `statgate_reference` and are read from the database for maps and debriefs. Weekly uploads first show a plain-language normalization checklist: period source, required columns and values, recognized statuses, repeated facility-location rows, and missing optional analysis fields. Fully identical duplicate rows and rows missing facility identity/location or status are retained in the source table but excluded from analysis; rows with the same facility/location but differing values are preserved and flagged rather than merged. A report for an existing period requires an explicit replace action. A reporting period that cannot be found in the Overview sheet or filename is rejected rather than being assigned the current date. Ambiguous facility identities are excluded from facility-history matching.

## Accounts and access

On the first start after the access migration, StatGate prompts you to create the first Superuser account. There is no built-in password. Passwords are stored as salted PBKDF2 hashes and successful sign-ins use a 12-hour HttpOnly session cookie. User, role, group, organisation-unit scope, session, and report-visibility tables are migrated automatically for PostgreSQL and SQLite.

Superusers can manage all accounts and upload weekly workbooks. Regional Team Leads can manage Partner accounts. Every active signed-in account can view all report windows, facility records, maps, trends, and debriefs across all regions; legacy organisation-unit assignments do not filter report data. The original uploaded workbook is downloadable by Superusers; other signed-in accounts can download the facility line list for the complete selected report. Configure HTTPS at the deployment proxy before exposing StatGate outside a trusted local environment.

The account form stores OIDC/LDAP identifiers, but an identity-provider login flow is not active until an OIDC or LDAP provider is configured for the deployment. External-auth-only accounts cannot use the local password login.

A dedicated **Performance rankings** view ranks regions nationally, districts within a selected region, and facilities within a district or selected area. It offers metric and direction controls, drill-down actions, downloadable SVG/PNG visuals, and CSV exports.

The **Facility map** provides a single-map workspace with tabs for submission-grade district/report-region choropleths and operational facility locations. The choropleth overlays coordinate-matched facilities as status-colored points; point tooltips show facility, district, status, and recording rate, and clicking a point opens its area breakdown. It is built from all uploaded report rows and the privately stored master facility list, and shows unmapped areas as No data rather than zero. Available measures include active share and median recording rate against the configured target, flagged and newly dropped burden, clients per recorded day, and rate change. The map states each measure definition and band rule, supports region/district drill-down, and exports PNG, area CSV, mapped-facility CSV, or standalone HTML with reporting-window and source context. Regional and district debrief presentations include one active-share choropleth with facility points, not a second point-location map.

The current boundary source is the pinned [has2k1/uganda-boundaries UBOS 2024 census-derived release](https://github.com/has2k1/uganda-boundaries/tree/37ed9333f7c3d31e8e82fdef8cb59d7f9e4a32a6). It contains 146 low-resolution district polygons; report spellings are joined with explicit one-to-one aliases, and custom eRegister report regions are assembled from district polygons using current master-facility assignments. The repository notes manual geometry adjustments but does not state a data license, so confirm reuse rights before external redistribution. `python backend/import_boundaries.py` downloads the pinned archive and stores the source and compressed features in the private `statgate_reference` schema. The map keeps this provenance and caveat alongside downloads. Facility-point boundaries remain geographic context; report aggregates are derived from report data, not polygon properties.

The interactive facility-point map uses OpenStreetMap background tiles; tile requests do not include facility names, eRegister status, or coordinates.

Source reports, master-facility files, local database files, and logs are ignored by Git so those data files are not included in future repository pushes. Keep `.env` private and grant database access only to the StatGate application account and authorized administrators.

The dashboard distinguishes Active status share from recording coverage (a non-empty daily recording rate). It includes status mix, reporting coverage, regional status heatmaps, district rankings, facility-by-window rate heatmaps, prior-to-current status transitions, rate-change direction, days-since-last-record buckets, ownership/level segments, service counts, and clients per recorded day. Most visuals can be downloaded as SVG or PNG; tabular facility data can also be exported as CSV. Comparison charts and debrief history use selected report windows; all reports remain available in report history. The Weekly reports view shows source filenames, SHA-256 fingerprints, period source, quality checklists, and comparison status.

Facility tables and follow-up actions load when **Facility explorer** is opened, and report-quality history loads when **Weekly reports** is opened, keeping those views' data out of initial dashboard loading.

The Facility explorer includes a follow-up action register for At risk, Silent, and Dropped off facilities. Users can assign an owner, set a due date, record a note, and track Open, In progress, Resolved, or Not applicable status. Actions are stored in the configured StatGate database and follow a facility across report replacements when its normalized name and location remain the same.

The Overview includes an indicator guide and a configurable daily recording-rate reference (1%–100%, initially 80%). The reference is shared by the overview, trend chart, rankings, and facility early-warning rules. Active share and rate coverage are separate measures and are not classified using the daily-rate reference. Overview filter combinations can be saved in the current browser.

The Weekly reports view includes source-quality history and a change audit for successful report imports/replacements, reference changes, and follow-up edits. Audit entries retain timestamps, report filenames, reporting periods, source fingerprints, quality verdicts, and replacement context. Local preview creates this audit table automatically on startup; PostgreSQL receives the same schema migration.

## Debrief presentations

Open **Debrief presentations** in the dashboard to preview slides or download a PowerPoint for a selected region or district. Selecting a region displays its district choropleth with facility points and a district ranking table for the shared reporting window. Selecting a district on the map or in the rankings opens that district's facility list; selecting a map point focuses its facility record. The ranking can also open a district debrief. Trend comparisons use the newest report plus older non-overlapping windows; facility rate heatmaps show every uploaded report window, including overlapping rolling reports. Regional decks include district comparisons and facility heatmaps; district decks focus on the selected district. The briefing includes reporting trends, status and recording indicators, ranking, discussion prompts, and an action plan. The supplied presentation is kept as a design and content reference in `templates/reference/`.

PowerPoint generation uses `python-pptx`, installed with `backend/requirements.txt`.

## Data reconciliation

The Data section includes an operational reconciliation view using the selected reporting window and shared region/district filters. It summarizes utilization, map cleanup, missing coordinates, facility recording effort, district source comparisons, and actionable follow-up. District, facility, source-comparison, source-availability, and follow-up tables can be exported as CSV. Root-cause updates are stored in the operations schema and written to Access & audit logs. Schema tables and query definitions are ready for DHIS2/HMIS 105, weekly SMS, tablet inventory, and clinical outputs; those measures remain No data until source rows are imported. The report definition and SQL query templates are in `reports/eregister_reconciliation.yaml`.

All signed-in accounts can view all report windows and facility data across regions. Per-report visibility rules have been removed. Weekly report upload and replacement remain Superuser-only. Shared reporting window and area selectors keep the overview, rankings, maps, facility views, debriefs, and reconciliation aligned.

## Tests

Run the focused backend checks with `python -m unittest discover -s tests`. They cover report-quality checks, source-row quarantine without deletion, period-comparison selection, follow-up validation, and action persistence across report replacement.

## Subscriptions and billing

Subscriptions are optional and do not control report access. Plans are USD 20 monthly (UGX 86,500 indicative) or USD 199 yearly (UGX 859,000 indicative). The displayed conversion uses an indicative USD/UGX rate of 4,315.97 dated 2 December 2026; local amounts are rounded and fixed in each payment request.

In **Administration / Billing**, a Superuser can configure MTN and Airtel Mobile Money collection numbers and review optional payment references. A Superuser can approve or reject a request; this only updates billing records. Automated MTN/Airtel checkout is not configured.
