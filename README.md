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

Superusers can manage all accounts, assign report visibility, and upload weekly workbooks. Regional Team Leads can manage Partner accounts inside their assigned output scope. Partner and other read-only accounts only receive report rows within their assigned data-output organisation units. Organisation-unit scopes are expanded down the Uganda hierarchy. A new account needs at least one capture/maintenance unit and one output/analysis unit. The original uploaded workbook is downloadable by Superusers; regional and Partner accounts receive an Excel line list containing only their scoped facilities. Configure HTTPS at the deployment proxy before exposing StatGate outside a trusted local environment.

The account form stores OIDC/LDAP identifiers, but an identity-provider login flow is not active until an OIDC or LDAP provider is configured for the deployment. External-auth-only accounts cannot use the local password login.

A dedicated **Performance rankings** view ranks regions nationally, districts within a selected region, and facilities within a district or selected area. It offers metric and direction controls, drill-down actions, downloadable SVG/PNG visuals, and CSV exports.

The **Facility map** uses Python to join the latest eRegister facility rows to the privately stored master facility list by normalized facility name, region, district, and the master list's short-name alias. Only facilities present in the latest eRegister report are mapped. Missing or ambiguous matches are excluded rather than guessed and can be exported for review. Download the interactive HTML map or a PNG map from the dashboard. Maps in regional and district debriefs include the same facility locations and any loaded reference boundaries.

To load the supplied Uganda boundary reference, run `python backend/import_boundaries.py` with PostgreSQL configured. It downloads the UBOS/WHO boundary archive published via HDX/OCHA and stores the original archive and simplified GeoJSON features in the private `statgate_reference` schema. The source is licensed CC BY 3.0 IGO. Its polygons are dated 2020-08-24 and were reviewed in 2026; it contains four ADM1 regions and 135 ADM2 districts, does not include parish polygons, and does not match all current eRegister areas. The map labels the boundaries as a historical reference, keeps them separate from report totals, and does not calculate choropleths or facility counts from them. ADM3/ADM4 are shown using their source-level labels rather than being assumed to represent subcounties or parishes. See the [HDX dataset](https://data.humdata.org/dataset/6d6d1495-196b-49d0-86b9-dc9022cde8e7) for provenance and license details.

The interactive map uses OpenStreetMap background tiles; tile requests do not include facility names, eRegister status, or coordinates.

Source reports, master-facility files, local database files, and logs are ignored by Git so those data files are not included in future repository pushes. Keep `.env` private and grant database access only to the StatGate application account and authorized administrators.

The dashboard distinguishes Active status share from recording coverage (a non-empty daily recording rate). It includes status mix, reporting coverage, regional status heatmaps, district rankings, facility-by-window rate heatmaps, prior-to-current status transitions, rate-change direction, days-since-last-record buckets, ownership/level segments, service counts, and clients per recorded day. Most visuals can be downloaded as SVG or PNG; tabular facility data can also be exported as CSV. Comparison charts and debrief history use selected report windows; all reports remain available in report history. The Weekly reports view shows source filenames, SHA-256 fingerprints, period source, quality checklists, and comparison status.

Facility tables and follow-up actions load when **Facility explorer** is opened, and report-quality history loads when **Weekly reports** is opened, keeping those views' data out of initial dashboard loading.

The Facility explorer includes a follow-up action register for At risk, Silent, and Dropped off facilities. Users can assign an owner, set a due date, record a note, and track Open, In progress, Resolved, or Not applicable status. Actions are stored in the configured StatGate database and follow a facility across report replacements when its normalized name and location remain the same.

The Overview includes an indicator guide and a configurable daily recording-rate reference (1%–100%, initially 80%). The reference is shared by the overview, trend chart, rankings, and facility early-warning rules. Active share and rate coverage are separate measures and are not classified using the daily-rate reference. Overview filter combinations can be saved in the current browser.

The Weekly reports view includes source-quality history and a change audit for successful report imports/replacements, reference changes, and follow-up edits. Audit entries retain timestamps, report filenames, reporting periods, source fingerprints, quality verdicts, and replacement context. Local preview creates this audit table automatically on startup; PostgreSQL receives the same schema migration.

## Debrief presentations

Open **Debrief presentations** in the dashboard to download a PowerPoint for a selected region or district. Trend comparisons use the newest report plus older non-overlapping windows; facility rate heatmaps show every uploaded report window, including overlapping rolling reports. Regional decks include district comparisons and facility heatmaps; district decks focus on the selected district. The briefing includes reporting trends, status and recording indicators, ranking, discussion prompts, and an action plan.

PowerPoint generation uses `python-pptx`, installed with `backend/requirements.txt`.

## Tests

Run the focused backend checks with `python -m unittest discover -s tests`. They cover report-quality checks, source-row quarantine without deletion, period-comparison selection, follow-up validation, and action persistence across report replacement.

## Subscriptions and billing

Non-Superuser accounts require an active subscription. Plans are USD 20 monthly (UGX 86,500 indicative) or USD 199 yearly (UGX 859,000 indicative). The displayed conversion uses an indicative USD/UGX rate of 4,315.97 dated 2 December 2026; local amounts are rounded and fixed in each payment request. Confirm the current collection amounts before launch because foreign-exchange rates change.

Superusers are exempt from subscriptions. In **Administration ? Billing**, configure the official MTN and Airtel Mobile Money collection numbers. Users select a plan, pay through the configured number, and submit their transaction reference. A Superuser must verify the payment and approve the request before the subscription begins. This first billing version records and reviews Mobile Money references; automated MTN/Airtel checkout is not configured. Keep collection numbers correct and review each payment against the Mobile Money provider before approval.