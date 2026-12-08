# Smart Insights — Session Context

## What this is
A MyGeotab add-in hosted on GitHub Pages, registered via `config.json`.
Hosted at: https://bjornvandenwijngaert-tech.github.io/smart-insights/index.html
Registered under: `ActivityLink/` path in MyGeotab.
Support email: bjornvandenwijngaert@geotabsmb.com

---

## File structure
```
smart-insights/
  index.html        — App shell, modal HTML, CDN scripts
  config.json       — MyGeotab add-in registration
  src/
    app.js          — All logic (state, API calls, rendering, exports)
    styles.css      — All styling
    logo-data.js    — Auto-generated: Geotab logo as a base64 data URL constant
                      (GEOTAB_LOGO_DATAURL) used in PDF exports. Loaded before app.js.
    geotab-logo.png — Source Geotab wordmark (707x130, navy #27325D bg). Regenerate
                      logo-data.js from this if the logo is ever swapped.
  CONTEXT.md        — This file
```

---

## Tech stack
- **MyGeotab Add-in API** — `geotab.addin.smartInsights` lifecycle (initialize / focus / blur)
- **Chart.js 4.4.0** — Stacked-per-vehicle bars + per-vehicle lines in dashboard widgets
- **Leaflet 1.9.4 + OpenStreetMap tiles** — Infraction map (tab + drill-down mini-map)
- **SheetJS (xlsx 0.18.5)** — Excel export
- **jsPDF 2.5.1 + AutoTable 3.8.2** — PDF export
- All via CDN, no build step, no npm

---

## Current version: v2.14.6

### Changelog since v2.2.0
- **v2.14.6** — Legacy report results follow the asset picker's A–Z order in
  the preview, PDF and CSV. Shared with standalone Legacy v1.6.6.
- **v2.14.5** — The Legacy asset picker sorts names A–Z, ignoring case and
  surrounding whitespace and putting `Van 2` before `Van 10`. Shared with
  standalone Legacy v1.6.5.
- **v2.14.4** — The optional Legacy stop-zone column is labelled `Zone`
  (singular) in the preview, CSV and portrait PDF. The switch remains `Zones`;
  cell values, order and Zones-off outputs are unchanged. Standalone Legacy
  v1.6.4. CSV clients matching the old `Zones` column header must update to
  `Zone`. GitHub publication requested by the user on 2026-11-05.
- **v2.14.3** — Legacy Zones preference reads the canonical AddInData ID that
  MyGeotab returns. v2.14.2 used the same ID with a noncanonical final base64
  character, so a successful read found the user's saved record but rejected
  it as a namespace mismatch. Existing records are reused; no migration or
  extra Add is required. Shared standalone Legacy v1.6.3. Agent verified the
  error and the corrected consumer read-only: the existing record restored Zones
  on with one Get, no Add/Set/Remove. Independent plan r2/code review PASS
  (GPT 6 Sol), 253 tests and four PDF smokes pass. User will test saving after
  GitHub publication; no agent direct test write to the customer database.
- **v2.14.2** — Legacy Zones toggle now restores a per-User.id, per-database
  setting from a dedicated AddInData record (shared with standalone Legacy
  v1.6.2, across devices). No dashboard/shared/localStorage reuse. Permission,
  identity and storage failures are visible and never saved under another
  account or database; ambiguous writes are not retried automatically. The
  parent's existing dashboard persistence bug remains separate. Local tests
  pass; authenticated AddInData write/read is reserved for the user's own tests
  after publication. Do not access a live customer database for verification.
  GitHub publication requested by the user on 2026-11-05.
- **v2.14.1** — Legacy Trip History PDF tables use 5 mm left/right margins,
  providing 200 mm for eight columns (Zones off) or nine (Zones on). Decorative
  header/logo, totals bar/KPIs, footer, and page's vertical layout rules retain
  their existing positions. Text wrapping may naturally change page breaks.
  Standalone Legacy v1.6.1. All 228 regression checks and four real PDF
  rendering smokes pass; independent plan and code reviews PASS (GPT 6 Sol).
  Physical-printer verification is pending. GitHub publication requested by
  the user on 2026-11-05.
- **v2.14.0** — Optional Zones slider in Legacy (off by default). Existing
  customer zone names appear after Stop Location in preview/CSV/PDF only when
  enabled. Uses native GetAddresses containment at exact stop coordinates plus
  current Zone names, supporting overlapping zones. Lookup snapshots survive
  filtering; reruns refresh them, cancellations release exports and expose Retry.
  Both 8/9-column PDFs remain portrait A4 with wrapped addresses/zone names.
  Shared `legacy-trip-report/src/zones.js`; standalone Legacy v1.6.0. GitHub
  publication explicitly requested by the user on 2026-11-05.
- **v2.13.2** — Legacy resolves missing first-departure locations through a
  device/time-scoped `LogRecord` boundary lookup, then the existing `GetAddresses`
  batch. Preview and PDF Starting from rows share the completed start snapshot.
  Full-timeline predecessors, table totals, stop-only CSV and Activity are
  unchanged. Missing GPS and failed lookups have distinct labels. Live diagnosis
  confirmed both affected departures have GPS and resolvable addresses; tests
  cover exact identity/time, failures, pacing and stale callbacks. Standalone
  Legacy v1.5.2; user requested GitHub publication for live verification.
- **v2.13.1** — Legacy group choices show customer groups first, with SDK-known
  system branches behind an accessible Show/Hide system groups control. Company
  remains selectable and distinct from All groups. Dropdowns close on outside
  clicks or Escape; selection state is unchanged. Legacy's six on-screen summary
  tiles are removed; table/PDF totals and other reports' tiles remain unchanged.
  Filter hints move into the dropdown, with visible error-summary text and an
  external screen-reader live status. Scoped 34px controls align the toolbar.
  Standalone Legacy v1.5.1; GitHub publication requested by the user on 2026-11-04.
- **v2.13.0** — Legacy PDF returns to portrait A4, with a fixed 33mm address
  column and automatic line wrapping/row height. Group-aware Assets/Drivers
  multi-selection is available before Run, including search and all-except-one.
  Choices are page-memory only and survive runs; initialization/refresh resets
  them. Driver groups mean home `driverGroups`, not user data-access groups.
  The shared controller/CSS live in `legacy-trip-report/src/filters.{js,css}`;
  other reports retain their existing selectors. Filtered preview/KPIs/CSV/PDF
  share one result, preserve full-timeline predecessors/overnight exclusions,
  and use the completed report's date range. Catalogs refresh on each Run without
  resetting selections. Initialization guards units and clears old report DOM;
  report cancellation restores Run, and long PDF asset headings also wrap.
  Standalone Legacy v1.5.0.
  Local control-flow and real jsPDF/AutoTable rendering checks pass. Authenticated
  MyGeotab/native group matching and keyboard/browser verification are pending
  (Chrome relay disconnected). GitHub publication requested by the user on
  2026-11-04; authenticated MyGeotab/native validation is still outstanding.
- **v2.12.9** — Legacy Trip History presents dates as DD-MM-YYYY in the preview,
  CSV, PDF headings/range/created date and PDF filename. ISO day keys, date input
  values, API ranges and Trip History links are unchanged; other reports retain
  their current formatting. Standalone Legacy v1.4.3.
- **v2.12.8** — Legacy PDF removes the dedicated Stops column. Trip History is
  the final column: clickable links on trip rows, plain stop counts on daily,
  driver-period and vehicle-period totals. Landscape layout, numerical values
  and the preview/CSV are unchanged. Standalone Legacy v1.4.2.
- **v2.12.7** — Legacy Trip History PDF includes a separate, clickable Trip History
  column after Stops. Landscape A4 gives all nine columns room within the page;
  full-width rows span all nine. Each trip gets its own MyGeotab URI annotation,
  with no links on totals, synthetic rows or blank page-split continuations.
  Distance, Duration and totals are unchanged. Standalone Legacy v1.4.1.
- **v2.12.6** — Legacy Trip History has separate Distance and Duration (driving
  time) columns in the preview and PDF, with daily, driver-period and
  vehicle-period footers. Totals sum canonical kilometres/minutes before display
  conversion and retain seconds; overnight-stop exclusions are unchanged. The
  standalone Legacy v1.4.0 now reads the viewer's `User.isMetric`, like the parent,
  instead of always showing miles. CSV remains one row per trip with separate
  distance/driving-duration fields. Run `node --test tests/trip-report-drivers.test.cjs`.
- **v2.12.5** — Activity Report retrieves missing daily departure/
  arrival coordinates through a device/time-scoped LogRecord boundary search,
  then resolves displayed endpoints with MyGeotab GetAddresses. One completed
  location snapshot feeds all outputs and survives vehicle filtering. Guarded
  requests distinguish lookup failures from missing GPS and ignore obsolete runs.
  Standalone Activity Report v1.3.5. Local regression checks pass. Published at the
  user's request for live testing; customer/native verification remains pending.
- **v2.12.4** — Activity Report Excel export contains only the
  Activity Report worksheet. Removed the Summary worksheet and offscreen summary
  chart generation. Standalone Activity Report v1.3.4.
- **v2.12.3** — Activity Report daily data rows are plain; only
  vehicle-total data rows are bold in the add-in and Excel. Existing bold Excel
  headers remain. No changes to reporting selectors, daily grouping or formulas.
  Clarified that first fetched origins lack predecessor context rather than
  proving a source GPS gap. Live demo/native Trips History validation is pending
  confirmed database access. Standalone Activity Report v1.3.3.
- **v2.12.2** — Restore the Activity Report's original Engine On
  (total), Driving Time, Idle Time and Work/After-hours selectors. Their removal
  in v2.12.1 was an incorrect assumption during daily-only cleanup. One shared
  column model now drives daily rows, formats, layout and all exports for every
  selection combination, preserving saved choices. No trip itemisation returns.
  Standalone Activity Report v1.3.2.
- **v2.12.1** — Activity Report is daily totals only: exactly one
  row per vehicle/day and one vehicle-period total. Removed on-screen expansion
  and all individual-trip rows from Excel, including hidden rows. Excel has only
  vehicle/day outline levels, daily UTC endpoints, and SUM vehicle totals. Removed
  obsolete trip-detail column controls; Work/After-hours remains optional. Legacy
  Trip History is unchanged. Standalone Activity Report v1.3.1.
- **v2.12.0** — Activity Report now has a clean vehicle/day layout:
  one horizontal daily summary combining all drivers, a selected-period vehicle
  footer underneath, and optional trip detail. No driver/week headings or fleet
  cards. CSV/PDF match; Excel opens on visible daily rows with vehicle/day/trip
  outlines. Total Hours is the UTC elapsed first-start/latest-stop daily span;
  vehicle totals sum those spans. Stop/idle/driving use decimal hours; engine-on
  remains driving+idle, formatted h:mm. Hidden Excel UTC helpers keep overnight
  and DST formulas correct. Completed result data/range publish together and
  exports retain the completed range. Standalone Activity Report v1.3.0. Legacy
  Trip History retains its historical-driver grouping and resolution.
- **v2.11.0** — Activity Report preview uses collapsed vehicle/driver/day folds,
  matching Vehicle Activity Log's summary-first disclosure style. Excel retains
  the Summary/chart and combines all filtered vehicles on one Activity Report
  worksheet with nested outlines and bold vehicle totals visible initially.
  Day, driver and vehicle totals are numeric SUBTOTAL formulas; durations use
  `[h]:mm:ss`. Historical drivers and cross-driver start locations are preserved.
  Shared scoped CSS lives in `activity-report/src/activity.css`. Mirrored to the
  standalone Activity Report v1.2.0. Run `node --test tests/trip-report-drivers.test.cjs`.
- **v2.10.0** — Historical drivers in Legacy Trip History and Activity Report.
  Resolve the unique `Trip.driver.id` references through `Get User` with
  `UserSearch.userIds` (100 ids per batch, without active-user/driver-only
  filters). Names come from `firstName` + `lastName`, falling back to login.
  Group reports as **asset -> driver -> local day**, keyed by ids rather than
  display names. CSV now contains a singular per-trip `Driver`. PDFs repeat
  vehicle/driver/day context in table headers. Activity Excel retains one sheet
  per vehicle, with driver subsections, daily tables and a Driver column on each
  trip. Starting locations still follow the whole vehicle timeline through
  handovers. Unknown assignments and inaccessible driver names are distinct.
  Vehicle filters refresh the summary cards. Date input formatting is local,
  fixing the UTC/BST preset day shift. Mirrored to standalone Legacy v1.3.0 and
  Activity v1.1.0. Run `node --test tests/trip-report-drivers.test.cjs`.
- **v2.9.1** — **`esc()` now escapes single quotes.** Every attribute in
  `src/app.js` is written with single-quoted delimiters, and the rison Trip
  History URLs quote their date values with apostrophes, so the first `'` in the
  URL closed the `href` and truncated it at `dateRange:(endDate:` — the link
  opened a bare map. This is the same bug the Activity Report add-in hit in its
  v1.0.0–v1.1.0 and fixed the same way; it is a property of the escaper, not the
  URL grammar. Two `textContent` assignments that were wrapping error messages in
  `esc()` had the call removed — `textContent` needs no escaping, and with `'`
  now escaped they would have printed `&#39;` literally.
- **v2.9.0** — **Trip History deep links in the Legacy Trip History Report.**
  Every trip row now ends in a `Trip History` link that opens MyGeotab's Trips
  History page scoped to that vehicle, that day, with the replay player open and
  the matching trip card expanded. Ported from the Activity Report add-in
  (`~/repos/vehicle-activity-log`), which is where the URL shape was reverse
  engineered — the SDK guide's "Using MyGeotab URLs" examples are stale (2015-era
  `entityType` / `selectedEntities` are no longer read and produce a blank page).
  New helpers in `src/app.js`: `resolveHost()`, `cardDatePart()`,
  `tripHistoryUrl()`, `tripHistoryCell()`; new CSS class `.trip-history-link`.
  The host comes from `window.location` (add-in pages are injected, not iframed)
  with the session database as a fallback; when neither resolves the cell renders
  as disabled text rather than a link that lands on an empty page. Times in the
  link are browser-local, matching every other time this report prints. Mirrored
  into the standalone `legacy-trip-report/` add-in (v1.2.0). PDF and CSV exports
  are unchanged — the link is on-screen only.
- **v2.7.0** — **Legacy Trip History Report** (Reports tab, `legacy-trip-history`).
  Recreates a classic per-vehicle/per-day trip-log export (start time, distance,
  driving duration, reverse-geocoded stop address, arrival time, idle duration,
  stop duration, daily totals). Customer sets the range via a **length selector**
  (Daily / Weekly / Monthly / Custom) that auto-fills the existing from/to date
  inputs. Addresses are resolved via MyGeotab's own **`GetAddresses`** API
  (`Trip.stopPoint` \u2192 coordinates \u2192 `GetAddresses` \u2192 `ReverseGeocodeAddress`) \u2014
  **not** a third-party geocoder, so coordinates never leave Geotab's
  infrastructure and there's no external rate-limit bottleneck (450 req/min,
  batched up to 400 unique coordinates per call, deduped by ~1m precision so
  repeat stops like depots only cost one lookup). Exports as a branded PDF
  (`Export PDF` button, jsPDF + AutoTable) matching the reference format's
  structure: header, dark "Report Totals for" bar, 2\u00d73 KPI grid, then one
  table per vehicle per day with a "Starting from" lead-in row, an
  "(Ignition On)" gap row, trip rows, and a daily total row. Also has a flat
  CSV export and an in-app HTML preview.
  **Geotab logo branding**: both PDF exports (Legacy Trip History + drill-down)
  carry the Geotab wordmark top-right in the header. The logo PNG has a navy
  (#27325D) background, so both PDF header bars are drawn in that same navy
  (`GEOTAB_NAVY`) for a seamless fit (previously bright blue #0078D4; KPI boxes
  and table header rows stay accent-blue). Logo is embedded as a base64 data URL
  in `src/logo-data.js` (no external fetch, works offline). Helper:
  `drawPdfHeaderLogo()`. Excel export is intentionally left unbranded \u2014 the
  SheetJS Community build in use cannot embed images.
  **Known simplification**: the reference format splits a "Working Total" row
  (work-hours only) from a separate "Total" row (whole day incl. after-hours
  idling), using Trip's `Work*`/`AfterHours*` fields. v1 collapses this into a
  single combined "Total" row per day. Revisit if the customer needs that split.
  **Bug fixes (post-initial-build):**
  - `parseDurationToMins()` originally only handled ISO-8601 durations, but
    MyGeotab serializes TimeSpan as .NET strings ("hh:mm:ss" / "d.hh:mm:ss").
    That made every `stopDuration`/`idlingDuration` fail to parse \u2192 stop durations
    showed "\u2014" (looked like "no stops") and idle showed 0m everywhere. Parser now
    handles .NET TimeSpan, ISO-8601, and numeric-seconds formats.
  - The "(Ignition On)" lead-in row used to print the gap between the previous
    trip's stop and the day's first drive in the Idle column \u2014 which for an
    overnight park showed as e.g. "17h 08m idle". It now shows "\u2014": that gap is
    parked/overnight time, not idle, and Trip data exposes no pre-drive idle value.
  - NOTE: because Geotab's `StopDuration` runs to the *next* trip's start, the
    last trip before an overnight legitimately carries a very large stop duration,
    which inflates the "Average Stop Duration" KPI. Left as-is (accurate, matches
    the reference tool); revisit if the customer wants cross-day gaps excluded.

  **Distance / MPG units fix (app-wide).** `Trip.Distance` is in KILOMETRES per
  the MyGeotab SDK, but the whole codebase had been treating it as metres
  (`/1609.344` for miles, `/1000` for km, and `calcMpg` dividing by 1609.344).
  That made every distance and MPG figure ~1000x too small (a multi-hour drive
  showed ~0.01 mi). Fixed across ALL reports (Daily Trips, Monthly Carbon,
  Speeding, Daily Fuel Economy, Legacy Trip History) and every surface
  (in-app tables, CSV, PDF, Excel, drill-downs, dashboard widgets): km->mi now
  uses `* 0.621371`, `calcMpg()` takes km, and Daily Trips no longer divides by
  1000. Odometer conversions (`nextOdometerReading / 1000`) are left as-is \u2014
  Odometer genuinely is in metres. Speed (`maximumSpeed`->mph via `toMph`) was
  always correct and is unchanged.

  **Standalone extraction.** The Legacy Trip History Report also exists as a
  self-contained standalone add-in under `legacy-trip-report/` (its own
  config.json, index.html, src/app.js, styles.css, logo). It's a lift of the
  legacy-report functions from this file for pitching to Geotab / installing on
  its own. See `legacy-trip-report/CONTEXT.md`. KEEP THE TWO IN SYNC until they
  are formally split into separate repos.

  The **Activity Report** now has the same treatment under `activity-report/`
  (own config.json, index.html, src/app.js, styles.css, logo). Same rule: KEEP IT
  IN SYNC with the Activity Report functions in `src/app.js`. See
  `activity-report/CONTEXT.md`.

  **Scheduled email reports \u2014 investigated, not built (deferred).** A MyGeotab
  add-in is client-side only: it runs solely while a user has the page open, with
  no server, background process, or cron. Scheduled emailing is therefore
  impossible from the add-in alone \u2014 it needs a server-side backend (e.g. a Cloud
  Run Function on Cloud Scheduler that authenticates to the MyGeotab API, renders
  the PDF server-side, and emails via SendGrid), with the add-in optionally
  providing a schedule-config UI stored in AddInData. Deferred by customer choice;
  only the bug fixes above were shipped this round.
- **v2.3.0** — Dashboard widgets snap to avoid overlap while dragging (live snap on
  `mousemove`). `computeSnapPosition` is a pure function that reads every other
  widget's real geometry via `getBoundingClientRect()` (grid-local), finds the
  nearest free slot along the axis closest to the dragged tile's centre, 8px gap.
- **v2.4.0** — Dashboard layout persisted in MyGeotab **AddInData** (`addInId:
  "SmartInsightsDashboard"`) instead of localStorage, so the layout is shared across
  all users with add-in access and is per-database. First load migrates any old
  localStorage layout then clears it. localStorage remains a fallback for local dev
  (no `state.api`).
  **This did not fix the cross-database bleed.** The claim above was wrong. AddInData
  was put in front of localStorage but localStorage was never removed from the code
  paths that matter, and the migration path actively spreads the bleed. Still broken as
  of 2026-08-19. See "Open bugs" below before touching persistence.
- **v2.5.0** — Charts + map. All event widgets now render **stacked-per-vehicle bars**
  (distinct colour per vehicle) with **adaptive granularity** (per-day, or per-hour when
  the range ≤ 24h). Clicking a vehicle segment opens the drill-down pre-filtered to that
  vehicle + time bucket. Fuel economy is **per-vehicle lines** (MPG is an average, cannot
  stack). New **Map tab** plots infraction locations, and the drill-down has a **Table/Map
  toggle** for exception/speeding. Map uses **Leaflet + OpenStreetMap** (CDN).
- **v2.6.0** — **Incident replay** modal (`#incident-modal`). A "Replay" button on each
  exception drill-down row opens a per-event reconstruction: LogRecord path on a Leaflet
  map (grey cause/aftermath + red `activeFrom→activeTo` infraction segment, start/end +
  scrub marker) synced to a Chart.js **speed line** (event portion red). Hovering/tracing
  the speed graph moves the marker along the route; readout shows time · mph · INFRACTION.
  Window = event ±60s. Needs ≥2 GPS points, else shows a "not enough GPS data" message.

---

## Open bugs

### Dashboard layout bleeds between databases (open, high priority)

**Reported 2026-08-19, confirmed still present.** A dashboard layout built in one
database shows up in another. v2.4.0 claimed to fix this and did not. Treat the
changelog entry as unreliable and this section as the current truth.

Not yet reproduced against two live databases. What follows is read from the code in
`src/app.js:3515-3622`, so the mechanisms are real but which one is firing has not
been confirmed.

**Why AddInData alone did not fix it.** AddInData genuinely is per-database, so the
happy path is correct. The problem is that localStorage was left in place underneath
it, and the localStorage key carries no database identity:

```js
localStorage.setItem("smartinsights-dashboard", details);
```

Add-in pages are injected into the MyGeotab page, not iframed, so localStorage is
scoped to the MyGeotab origin (`my.geotab.com`). Every database on that server shares
one origin, therefore one key. Anything written there is visible to every database the
user opens on that server. This is the bleed vector and it is still live.

**Four candidate causes, in the order worth checking.**

1. **Stale `state.dashboardDataId` across a database switch** (`3544`, `3602`).
   The AddInData record id is cached on `state`. Switching database in the MyGeotab UI
   is client-side navigation and may not tear down the add-in's JS scope, which is
   shared across pages by design. If the id survives the switch, `saveDashboard` takes
   the `Set` branch and writes database B's layout into database A's record. This is
   the strongest suspect because it needs no localStorage involvement at all and it
   matches "persistent between databases" exactly.

2. **The migration path plants one database's layout into another** (`3606-3613`).
   On finding no AddInData record, the code restores whatever is in localStorage and
   then saves it as *this* database's record. One stale localStorage entry from
   database A therefore becomes database B's permanent saved layout. The
   `removeItem` on `3612` fires after the damage, and it is also ordered wrong: it runs
   synchronously while the `Add` on `3554` is still in flight, and if that `Add` fails
   the error handler on `3561` writes the key straight back.

3. **Silent localStorage fallbacks on any API failure** (`3561`, `3619`).
   A failed `Add` or `Get` drops to the shared key with only a `console.warn`. The user
   sees a layout that looks saved and has in fact been written somewhere every other
   database can read. Failures are invisible in normal use.

4. **`Get` takes `results[0]` unconditionally** (`3600-3602`).
   Concurrent first-saves by different users can create more than one record for the
   same `addInId`. Whichever comes back first wins, silently. Not the reported symptom
   but it will produce divergent layouts between users in the same database.

**Direction when this gets worked on** (not decided, do not treat as a plan):
namespace any localStorage key by database and clear the cached record id whenever the
database changes, rather than adding more fallbacks. The database name is already read
for the db badge. Bear in mind that removing the fallback entirely means a failed
AddInData call loses the layout, so the failure needs to become visible to the user
instead of a `console.warn`.

**Verification this needs, which no previous fix had.** Two real databases, a distinct
layout saved in each, then switch between them both with and without a full page
reload, and confirm each keeps its own. The v2.4.0 fix was reasoned about rather than
tested across databases, which is how a wrong claim reached the changelog.

---

## What's been built

### Three tabs
1. **Dashboard** — Draggable/resizable widgets. Exception-rule widgets (added from Suggestions) + 5 preset widget types (added via "+ Add Widget" picker)
2. **Reports** — 5 report types: Daily Trips, Monthly Carbon, Speeding >80mph, Daily Fuel Economy, **Legacy Trip History Report**. Each with summary KPIs, filterable table, CSV export, vehicle filter. Legacy Trip History additionally has a length selector (Daily/Weekly/Monthly/Custom) and a branded PDF export. (Upcoming Maintenance + Maintenance Spend removed — see Maintenance data constraint below.)
3. **Suggestions** — Top 8 exception rules ranked by violation count, with intelligence overlays

### Three preset dashboard widget types
| Type | Chart | Stats | Data source |
|------|-------|-------|-------------|
| Monthly Carbon Report | Bar (12 months CO₂ kg) | Total CO₂ / Fleet MPG / Best MPG | Trip.fuelUsed × 2.4 kg/L |
| Speeding >80mph | Bar (daily count, 30d) | Total / Per Day / Worst Day | Trip.maximumSpeed > 128.747 km/h |
| Daily Fuel Economy | Line (daily MPG, 30d) | Fleet MPG / Best Day / Worst Day | Trip.fuelUsed + Trip.distance |

(Upcoming Maintenance + Maintenance Spend removed from the picker — see Maintenance data constraint below.)

### Widget picker
- "+ Add Widget" button in dashboard toolbar opens a picker modal
- All 5 preset types available as cards with icon, name, description
- Existing Suggestions → "+ Dashboard" flow unchanged

### Suggestions tab intelligence
- Fetches 4 resources in parallel: devices, rules, current 30-day exceptions, previous 30-day exceptions
- **Fleet health score** (0–100) displayed at top: computed from violations-per-vehicle rate, colour-coded green/amber/red
- Each suggestion card shows:
  - SVG icon (category-matched, no emojis)
  - Severity badge: Critical (≥30 violations) / Warning (≥10) / Low (<10)
  - Trend badge: % change vs previous 30-day period (↑ bad / ↓ good / Stable)
  - Top 3 offending vehicles with mini bar chart
  - "+ Dashboard" button to pin to dashboard
- Colour-coded left border per severity

### Dashboard
- Widgets persist via `localStorage` (key: `smartinsights-dashboard`)
- **Edit Layout mode** (button in toolbar):
  - Activates drag and resize on widgets
  - Full-screen dot grid appears on `body` (`body.edit-mode-active`)
  - Remove (×) button on widgets only visible in edit mode
  - Dashed blue outline on dashboard canvas
- **View mode** (default):
  - Widgets are locked, no handles visible
  - Clicking the chart/stats area of a widget opens the drill-down modal
  - Header area click does NOT trigger drill-down
- Each widget has a stats bar: Total / Daily Avg / Worst Day

### Drill-down modal
Opens when any widget is clicked in view mode. Filters and columns are type-aware.
- **Exception type**: date range / vehicle / driver filters → Vehicle, Driver, Date, Time, Duration table
- **Carbon type**: date range / vehicle filters → Vehicle, Date, Distance, Fuel, MPG, CO₂ table
- **Speeding type**: date range / vehicle / driver filters → Vehicle, Driver, Date, Time, Max Speed, Distance table
- **Fuel Economy**: date range / vehicle filters → Vehicle, Date, Time, Distance, Fuel, MPG table
- (Maintenance Upcoming / Maintenance Spend drill-downs no longer reachable — options removed)
- **Export options** (enabled after data loads): Excel (.xlsx) two-tab workbook + PDF with blue header, KPI boxes, AutoTable, "Confidential" footer

---

## Design decisions & philosophy

### Colour palette (Geotab-aligned)
```
--accent:       #0078D4   (Geotab blue)
--accent-dark:  #005A9E
--accent-dim:   #E8F4FD
--critical:     #DC2626   (red)
--warning:      #D97706   (amber)
--low:          #059669   (green)
```

### Target customer
Small-to-mid fleet customers (Verizon Connect migration context).
**Key product philosophy**: These customers have no BI tools, no data analysts.
The add-in must do the interpretation work FOR them.
- Always show vehicle names, never device IDs
- Always show readable dates/times, never ISO strings
- PDF and Excel exports are formatted REPORTS, not raw data dumps
- Two layers: summary (at a glance) → detail (on demand, via drill-down)
- CSV intentionally excluded — it serves data pipeline use cases, not this audience

---

## Maintenance data constraint (why the two maintenance reports were removed)
Investigated 2026-07 against live DB `TRAI02`:
- MyGeotab's classic SDK has **no** `WorkOrder`, `MaintenanceReminder`, or
  `MaintenanceRecord` entity/method. The old code called `Get typeName:"MaintenanceReminder"`,
  which does not exist — so those reports never returned data on any real DB.
- **Work Order Management** is a next-gen (GreatLakes) first-party app
  (`solutionId: geotabWorkOrderManagement`, `app.geotab.com/apps/maintenance-work-request`,
  appMenuId `maintenanceWorkRequest`). Its records live in a next-gen maintenance
  service, not in classic `AddInData`. Querying `AddInData` as a normal user returns
  only UI/map-view prefs — the work order records are not exposed to a classic add-in
  via `api.call("Get", ...)`, GetFeed, or MultiCall.
- **Conclusion**: a classic add-in cannot read Work Order Management data today.
  Both maintenance widget/report options were removed (handler functions retained as
  dead code in app.js for quick restore). Revisit if Geotab ships a public Maintenance
  Center API. Proper support would warrant its own dedicated page — out of scope for
  the current (12-unit) customer.

## Known placeholders / next logical features
- Reports tab: Exceptions and Fuel reports marked `disabled` / "coming soon"
- Drill-down filters currently filter client-side after fetching all events for the date range
- Driver map (`state.driverMap`) is populated from `User` fetch but display name logic may need refinement depending on how driver names are stored in the customer's database
- The health score formula is simple (violations / devices / 50 * 100) — could be refined with weightings per severity

---

## API calls in use
All via `state.api.call(method, params, onSuccess, onError)` and `state.api.multiCall`.
```
Get → Device         (device list / names)
Get → User           (driver list for drill-down filter)
Get → Rule           (exception rule list + map rule filter; names cached in state.ruleNameMap)
Get → ExceptionEvent (violations — current/previous period, widget data, drill-down, map)
Get → Trip           (reports tab, speeding/carbon/fuel widgets)
Get → LogRecord      (GPS correlation for the map — batched via multiCall, 50/batch)
GetAddresses         (reverse geocode Trip.stopPoint coordinates for Legacy Trip
                       History Report; official MyGeotab API, not a third-party
                       geocoder — see v2.7.0 changelog)
Add/Set/Get → AddInData (dashboard layout persistence; addInId "SmartInsightsDashboard")
```
**Map data constraint**: ExceptionEvent/Trip carry NO coordinates. The map correlates
each event to the vehicle's GPS trail by querying LogRecord for that device in a ±3 min
window around the event time and taking the nearest point. Capped at 500 most-recent
events (`MAP_EVENT_CAP`), batched 50 per multiCall.

---

## Repo / deployment
- GitHub repo: bjornvandenwijngaert-tech/smart-insights
- Deployed via GitHub Pages
- Git remote is configured; the default branch is `main`. Publish only when the
  user explicitly requests it. For v2.12.6 the user requested a direct push to
  `main`, without an MR or CR. Preserve unrelated local work when publishing.
- config.json points directly to the Pages URL
- Cache-bust: all asset URLs include a `?v=X.Y.Z` query string — **increment on each release**
  (this maintenance-removal change needs a version bump + cache-bust before it takes effect)
