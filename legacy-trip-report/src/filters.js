"use strict";

var LEGACY_ASSET_NAME_ORDER = new Intl.Collator(undefined, { numeric: true, sensitivity: "accent" });

function compareLegacyAssetNames(a, b) {
  return LEGACY_ASSET_NAME_ORDER.compare(a.trim(), b.trim());
}

function legacyVehicleIds(byDevice) {
  return Object.keys(byDevice).sort(function (a, b) {
    return compareLegacyAssetNames(byDevice[a].name, byDevice[b].name) || a.localeCompare(b);
  });
}

// Shared by standalone Legacy and the parent app. Asset/driver/group choices
// stay in page memory; Zones is the one per-user setting backed by AddInData.
function legacyFilters() {
  if (!state.legacyFilters) state.legacyFilters = {
    mode: "assets", groups: [], zones: false, assets: { all: true, ids: {} }, drivers: { all: true, ids: {} },
    devices: [], users: [], groupMap: {}, ready: false, loading: false, error: false, showSystemGroups: false, waiters: []
  };
  return state.legacyFilters;
}
function cancelLegacyReport() {
  var interruptedZones = cancelLegacyZones();
  // Run is shared by every report type, including guarded non-Legacy requests.
  document.getElementById("run-report").disabled = false;
  document.getElementById("run-report").textContent = "Run";
  state.reportEpoch = (state.reportEpoch || 0) + 1;
  state.legacyLoading = false;
  if (interruptedZones && legacyIsActive() && state.legacyFullByDevice) applyLegacyFilters();
}
function clearLegacyResults() {
  state.legacyFullByDevice = null;
  state.legacyByDevice = null;
  state.legacyAddrMap = null;
  state.legacyStartLocations = null;
  state.legacyStopInfo = null;
  state.legacyReportRange = null;
  state.legacyVisibleResult = false;
  state.legacyZoneSnapshot = null;
  updateLegacyZoneControls();
  ["export-csv", "export-pdf-legacy"].forEach(function (id) { document.getElementById(id).classList.add("hidden"); });
}
function resetLegacyPage() {
  cancelLegacyReport();
  state.initializationEpoch = (state.initializationEpoch || 0) + 1;
  state.legacyIdentityStale = false;
  state.legacyFocusChecking = false;
  state.legacyPendingFocus = null;
  state.legacyViewerUserId = null; state.legacyViewerLogin = ""; state.legacyUnitsResolved = false;
  state.legacyFilters = null; // initialize is also the database/principal boundary
  clearLegacyResults();
  state.reportRaw = []; state.reportData = []; state.reportDriverMap = {}; state.deviceMap = {};
  state.server = ""; state.dbName = ""; state.hostVia = "";
  state.unitSystem = "Imperial"; state.fuelEconomyUnit = "MPGImperial";
  document.getElementById("db-name").textContent = "";
  document.getElementById("report-output").innerHTML = "<p class='report-placeholder'>Select a date range and click Run.</p>";
  document.getElementById("report-summary").innerHTML = "";
  document.getElementById("report-summary").classList.add("hidden");
  document.getElementById("main").classList.add("hidden");
  document.getElementById("loading").classList.remove("hidden");
  ["legacy-group-options", "legacy-entity-options"].forEach(function (id) {
    var element = document.getElementById(id); if (element) element.innerHTML = "";
  });
  ["legacy-group-search", "legacy-entity-search"].forEach(function (id) {
    var element = document.getElementById(id); if (element) element.value = "";
  });
  ["legacy-group-picker", "legacy-entity-picker"].forEach(function (id) {
    var element = document.getElementById(id); if (element) element.open = false;
  });
  var mode = document.getElementById("legacy-mode"); if (mode) mode.value = "assets";
  var groupSummary = document.getElementById("legacy-group-summary");
  if (groupSummary) { groupSummary.textContent = "All groups"; groupSummary.classList.remove("has-error"); }
  var entitySummary = document.getElementById("legacy-entity-summary"); if (entitySummary) entitySummary.textContent = "All assets";
  var all = document.getElementById("legacy-select-all");
  if (all) { all.checked = false; all.indeterminate = false; all.disabled = true; }
  ["export-format", "export-activity-btn", "report-vehicle"].forEach(function (id) {
    var element = document.getElementById(id); if (element) element.classList.add("hidden");
  });
}
// Used only by the parent's other report runners, not dashboard/API consumers.
function legacyGuardedReportCall(method, params, success, failure) {
  var epoch = state.reportEpoch;
  apiCall(method, params, function (value) {
    if (epoch === state.reportEpoch) success(value);
  }, function (err) { if (epoch === state.reportEpoch && failure) failure(err); });
}
function legacyIsActive() {
  var type = document.getElementById("report-type");
  return !type || type.value === "legacy-trip-history";
}
function legacyPickerSelection(prefix) {
  var catalog = legacyFilters();
  if (prefix !== "heatmap") return catalog;
  if (!catalog.heatmapSelection) catalog.heatmapSelection = {
    mode: "assets", groups: [], assets: { all: true, ids: {} }, showSystemGroups: false
  };
  return catalog.heatmapSelection;
}
function legacyPickerElement(prefix, name) {
  return document.getElementById((prefix || "legacy") + "-" + name);
}
function legacyGroupPickerMarkup(prefix, hint) {
  return `<details id='${prefix}-group-picker' class='legacy-picker'><summary id='${prefix}-group-summary'>All groups</summary>` +
    `<div class='legacy-picker-panel'><label>Find groups<input id='${prefix}-group-search' type='search' class='select'></label>` +
    `<label class='legacy-check'><input id='${prefix}-all-groups' type='checkbox' checked> All groups</label>` +
    `<div id='${prefix}-group-options' class='legacy-options'></div><p class='legacy-picker-hint'>${hint}</p>` +
    `<button id='${prefix}-filter-retry' type='button' class='btn btn-secondary hidden'>Retry filters</button></div></details>`;
}
function legacyEntityPickerMarkup(prefix) {
  return `<details id='${prefix}-entity-picker' class='legacy-picker'><summary id='${prefix}-entity-summary'>All assets</summary>` +
    `<div class='legacy-picker-panel'><label><span id='${prefix}-search-label'>Find assets</span><input id='${prefix}-entity-search' type='search' class='select'></label>` +
    `<label class='legacy-check'><input id='${prefix}-select-all' type='checkbox' disabled> Select all filtered</label>` +
    `<div id='${prefix}-entity-options' class='legacy-options'></div><p id='${prefix}-selection-count' role='status'></p></div></details>`;
}
function setupLegacyFilters() {
  if (state.legacyIdentityStale) { legacyPreferenceResume(); return; }
  var wrap = document.getElementById("legacy-filters");
  if (!wrap) return;
  if (wrap._legacyBound) {
    document.getElementById("legacy-mode").value = legacyFilters().mode;
    setupLegacyZones();
    legacyPreferenceStart();
    if (!state.legacyFocusChecking) loadLegacyCatalog(function () {});
    return;
  }
  wrap._legacyBound = true;
  wrap.innerHTML = legacyGroupPickerMarkup("legacy", "Groups include subgroups; driver groups are home groups.") +
    "<label class='legacy-mode-label'>Report by<select id='legacy-mode' class='select'><option value='assets'>Assets</option><option value='drivers'>Drivers</option></select></label>" +
    legacyEntityPickerMarkup("legacy") +
    "<label class='legacy-zone-toggle'><input id='legacy-zones' type='checkbox' role='switch'><span class='legacy-switch-track' aria-hidden='true'></span><span>Zones</span></label>" +
    "<span id='legacy-zone-status' class='legacy-zone-status' role='status'></span><button id='legacy-zone-retry' type='button' class='btn btn-secondary hidden'>Retry zones</button>" +
    "<span id='legacy-zone-preference-status' class='legacy-zone-status' role='status'></span>" +
    "<span id='legacy-filter-status' class='legacy-sr-only' role='status'></span>";
  setupLegacyZones();
  legacyPreferenceStart();
  document.getElementById("legacy-mode").value = legacyFilters().mode;
  document.getElementById("legacy-mode").addEventListener("change", function () {
    legacyFilters().mode = this.value;
    document.getElementById("legacy-entity-search").value = "";
    renderLegacyChoices(); applyLegacyFilters();
  });
  bindLegacyPickers("legacy", applyLegacyFilters);
  if (!state.legacyFocusChecking) loadLegacyCatalog(function () {});
}
function bindLegacyPickers(prefix, onChange) {
  function el(name) { return legacyPickerElement(prefix, name); }
  el("all-groups").addEventListener("change", function () {
    legacyPickerSelection(prefix).groups = []; renderLegacyGroups(prefix); renderLegacyChoices(prefix); onChange();
  });
  el("group-options").addEventListener("change", function (event) {
    var id = event.target.getAttribute("data-group"), f = legacyPickerSelection(prefix);
    if (!id) return;
    f.groups = f.groups.filter(function (value) { return value !== id; });
    if (event.target.checked) f.groups.push(id);
    el("all-groups").checked = !f.groups.length;
    updateLegacyGroupSummary(prefix); updateLegacySystemGroups(prefix); renderLegacyChoices(prefix); onChange();
  });
  el("group-options").addEventListener("click", function (event) {
    if (event.target.id !== prefix + "-system-toggle") return;
    var f = legacyPickerSelection(prefix);
    f.showSystemGroups = !f.showSystemGroups;
    updateLegacySystemGroups(prefix);
  });
  el("entity-options").addEventListener("change", function (event) {
    var id = event.target.getAttribute("data-entity");
    if (!id) return;
    setLegacySelected(id, event.target.checked, prefix); updateLegacySelection(prefix); onChange();
  });
  el("select-all").addEventListener("change", function () {
    var checked = this.checked;
    legacyVisibleEntities(prefix).forEach(function (entity) { setLegacySelected(entity.id, checked, prefix); });
    renderLegacyChoices(prefix); onChange();
  });
  el("group-search").addEventListener("input", function () { renderLegacyGroups(prefix); });
  el("entity-search").addEventListener("input", function () { renderLegacyChoices(prefix); });
  el("filter-retry").addEventListener("click", function () { loadLegacyCatalog(function () {}); });
  ["group-picker", "entity-picker"].forEach(function (name) {
    el(name).addEventListener("keydown", function (event) {
      if (event.key === "Escape") { this.open = false; this.querySelector("summary").focus(); }
    });
  });
  document.addEventListener("click", function (event) {
    ["group-picker", "entity-picker"].forEach(function (name) {
      var picker = el(name);
      if (picker && !picker.contains(event.target)) picker.open = false;
    });
  });
}
function renderLegacyCatalogState(prefix) {
  var f = legacyFilters();
  var message = f.loading ? "Loading filters..." : f.error ? "Filters unavailable. Retry to load filter choices." : "Filters ready.";
  legacyPickerElement(prefix, "filter-status").textContent = message;
  legacyPickerElement(prefix, "filter-retry").classList.toggle("hidden", !f.error);
  if (f.ready) { renderLegacyGroups(prefix); renderLegacyChoices(prefix); }
  else updateLegacyGroupSummary(prefix);
}
function loadLegacyCatalog(done, failure, refresh) {
  var f = legacyFilters();
  if (f.ready && !refresh) { done(); return; }
  f.waiters.push({ done: done, failure: failure });
  if (f.loading) return;
  f.loading = true; f.ready = false; f.error = false;
  renderLegacyCatalogState();
  if (state.legacyHeatmap) state.legacyHeatmap.syncFilters();
  var pending = 3, records = {}, settled = false;
  var timer = setTimeout(function () { fail(new Error("Filter lookup timed out.")); }, 20000);
  function current() { return state.legacyFilters === f && !settled; }
  function fail(err) {
    if (!current()) return;
    settled = true; clearTimeout(timer); f.loading = false; f.error = true;
    renderLegacyCatalogState();
    if (state.legacyHeatmap) state.legacyHeatmap.syncFilters();
    var waiters = f.waiters.splice(0);
    waiters.forEach(function (waiter) { if (waiter.failure) waiter.failure(err); });
  }
  ["Device", "User", "Group"].forEach(function (type) {
    if (!current()) return;
    apiCall("Get", { typeName: type, search: {}, resultsLimit: 5000 }, function (items) {
      if (!current()) return;
      if (records[type]) return;
      if (!Array.isArray(items) || items.length >= 5000) { fail(new Error("Filter catalog is incomplete.")); return; }
      records[type] = items;
      if (--pending) return;
      settled = true; clearTimeout(timer); f.loading = false; f.ready = true;
      f.devices = records.Device;
      f.users = records.User;
      f.groupMap = {};
      records.Group.forEach(function (group) { f.groupMap[group.id] = group; });
      renderLegacyCatalogState();
      if (state.legacyHeatmap) state.legacyHeatmap.syncFilters();
      f.waiters.splice(0).forEach(function (waiter) { waiter.done(); });
    }, fail);
  });
}
function legacyRefId(ref) { return typeof ref === "string" ? ref : ref && ref.id; }
function legacyDescendants(ids) {
  var map = legacyFilters().groupMap, result = {};
  function visit(id) {
    if (!id || result[id]) return;
    result[id] = true;
    ((map[id] && map[id].children) || []).forEach(function (child) { visit(legacyRefId(child)); });
  }
  ids.forEach(visit); return result;
}
function legacyCompanyGroups() {
  var f = legacyFilters(), seeds = ["GroupCompanyId"];
  f.devices.concat(f.users).forEach(function (entity) {
    (entity.groups || entity.driverGroups || []).forEach(function (ref) { seeds.push(legacyRefId(ref)); });
  });
  // Restricted users may receive a partial tree without Company. Retain visible
  // ancestors of actual memberships, never security/report/data-access groups.
  var allowed = legacyDescendants(seeds), changed = true;
  while (changed) {
    changed = false;
    Object.keys(f.groupMap).forEach(function (id) {
      if (!allowed[id] && (f.groupMap[id].children || []).some(function (child) { return allowed[legacyRefId(child)]; })) {
        allowed[id] = true; changed = true;
      }
    });
  }
  return Object.keys(f.groupMap).filter(function (id) { return allowed[id]; }).map(function (id) { return f.groupMap[id]; });
}
// Stable SDK KnownIds, not display names (which can be localized or renamed).
// Include known leaves for restricted users whose catalog omits their parents.
var LEGACY_SYSTEM_GROUP_ROOTS = [
  "GroupAssetInformationId", "GroupAssetPurposeId", "GroupAssetTypeId", "GroupPowertrainAndFuelTypeId",
  "GroupDriverActivityGroupId", "GroupBusinessGroupId", "GroupPersonalGroupId", "GroupDefectsId", "GroupColdChainId", "GroupShareableLinkGroupId",
  "GroupVehicleId", "GroupTrailerId", "GroupContainerId", "GroupEquipmentId", "GroupVehicleDefectsId", "GroupTrailerDefectsId",
  "GroupManuallyClassifiedPowertrainId", "GroupBatteryElectricVehicleId", "GroupInternalCombustionEngineId",
  "GroupElectricHybridPluginId", "GroupPluginHybridElectricVehicleId", "GroupFuelCellElectricVehicleId",
  "GroupBiodieselId", "GroupCompressedNaturalGasId", "GroupDieselId", "GroupEthanolId", "GroupGasolinePetrolId", "GroupOtherFuelId", "GroupPropaneLiquifiedPetroleumGasId"
];
function legacyGroupSections() {
  var system = legacyDescendants(LEGACY_SYSTEM_GROUP_ROOTS), sections = { custom: [], system: [] };
  // Company is a selectable built-in node, but its custom descendants stay first.
  system.GroupCompanyId = true;
  legacyCompanyGroups().sort(function (a, b) { return a.name.localeCompare(b.name) || a.id.localeCompare(b.id); }).forEach(function (group) {
    sections[system[group.id] ? "system" : "custom"].push(group);
  });
  return sections;
}
function legacyEntities(prefix) {
  var catalog = legacyFilters(), f = legacyPickerSelection(prefix), entities = [], seen = {}, historical = {};
  var assets = f.mode === "assets";
  var allowed = f.groups.length ? legacyDescendants(f.groups) : null;
  if (!assets && state.legacyFullByDevice) Object.keys(state.legacyFullByDevice).forEach(function (id) {
    state.legacyFullByDevice[id].trips.forEach(function (trip) { historical[reportDriverInfo(trip).key] = reportDriverInfo(trip); });
  });
  var source = assets ? catalog.devices : catalog.users;
  source.forEach(function (entity) {
    var id = assets ? entity.id : "id:" + entity.id;
    if (f.mode === "drivers" && !entity.isDriver && !(entity.driverGroups || []).length && !historical[id]) return;
    if (allowed && !(entity[assets ? "groups" : "driverGroups"] || []).some(function (ref) { return allowed[legacyRefId(ref)]; })) return;
    seen[id] = true;
    entities.push({ id: id, name: assets ? entity.name || entity.id : reportUserName(entity) || "Driver name unavailable (" + entity.id + ")" });
  });
  if (f.mode === "drivers" && !f.groups.length) {
    historical.unassigned = { key: "unassigned", name: "Unassigned / unknown driver" };
    Object.keys(historical).forEach(function (key) { if (!seen[key]) entities.push({ id: key, name: historical[key].name }); });
  }
  if (assets) {
    // Order by name before appending IDs to duplicate labels.
    entities.sort(function (a, b) {
      return compareLegacyAssetNames(a.name, b.name) || a.id.localeCompare(b.id);
    });
  }
  var counts = {};
  entities.forEach(function (entity) { counts[entity.name] = (counts[entity.name] || 0) + 1; });
  entities.forEach(function (entity) { if (counts[entity.name] > 1) entity.name += " (" + entity.id.replace(/^id:/, "") + ")"; });
  return assets ? entities : entities.sort(function (a, b) { return a.name.localeCompare(b.name) || a.id.localeCompare(b.id); });
}
function legacyVisibleEntities(prefix, entities) {
  var query = legacyPickerElement(prefix, "entity-search").value.toLocaleLowerCase();
  return (entities || legacyEntities(prefix)).filter(function (entity) { return entity.name.toLocaleLowerCase().indexOf(query) !== -1; });
}
function legacySelected(id, prefix) {
  var f = legacyPickerSelection(prefix), selection = f[f.mode];
  return selection.all ? !selection.ids[id] : !!selection.ids[id];
}
function setLegacySelected(id, checked, prefix) {
  var f = legacyPickerSelection(prefix), selection = f[f.mode];
  if (checked !== selection.all) selection.ids[id] = true;
  else delete selection.ids[id];
}
function updateLegacyGroupSummary(prefix) {
  var catalog = legacyFilters(), f = legacyPickerSelection(prefix);
  var summary = legacyPickerElement(prefix, "group-summary");
  summary.textContent = catalog.error ? "Groups unavailable" : catalog.loading ? "Loading groups..." : f.groups.length ? f.groups.length + " group(s)" : "All groups";
  summary.classList.toggle("has-error", catalog.error);
}
function updateLegacySystemGroups(prefix) {
  var f = legacyPickerSelection(prefix), query = legacyPickerElement(prefix, "group-search").value.toLocaleLowerCase();
  var system = legacyGroupSections().system;
  var count = system.filter(function (group) { return group.name.toLocaleLowerCase().indexOf(query) !== -1; }).length;
  var selected = system.filter(function (group) { return f.groups.indexOf(group.id) !== -1; }).length;
  var button = legacyPickerElement(prefix, "system-toggle");
  button.setAttribute("aria-expanded", String(f.showSystemGroups));
  button.textContent = (f.showSystemGroups ? "Hide" : "Show") + " system groups (" + count + (query ? (count === 1 ? " match" : " matches") : "") + ")" + (selected ? " — " + selected + " selected" : "");
  legacyPickerElement(prefix, "system-options").classList.toggle("hidden", !f.showSystemGroups);
}
function renderLegacyGroups(prefix = "legacy") {
  var f = legacyPickerSelection(prefix), query = legacyPickerElement(prefix, "group-search").value.toLocaleLowerCase();
  legacyPickerElement(prefix, "all-groups").checked = !f.groups.length;
  var sections = legacyGroupSections();
  function choices(groups) {
    return groups.filter(function (group) { return group.name.toLocaleLowerCase().indexOf(query) !== -1; }).map(function (group) {
      return "<label class='legacy-check'><input type='checkbox' data-group='" + esc(group.id) + "'" + (f.groups.indexOf(group.id) !== -1 ? " checked" : "") + "> " + esc(group.name) + "</label>";
    }).join("");
  }
  legacyPickerElement(prefix, "group-options").innerHTML = (choices(sections.custom) || "<p>No matching customer groups.</p>") +
    `<button type='button' id='${prefix}-system-toggle' class='btn btn-secondary legacy-system-toggle' aria-controls='${prefix}-system-options' aria-expanded='${f.showSystemGroups}'>Show system groups</button>` +
    `<div id='${prefix}-system-options' class='${f.showSystemGroups ? "" : "hidden"}'>` + (choices(sections.system) || "<p>No matching system groups.</p>") + "</div>";
  updateLegacySystemGroups(prefix);
  updateLegacyGroupSummary(prefix);
}
function renderLegacyChoices(prefix) {
  var f = legacyPickerSelection(prefix), eligible = legacyEntities(prefix), visible = legacyVisibleEntities(prefix, eligible);
  legacyPickerElement(prefix, "search-label").textContent = "Find " + f.mode;
  legacyPickerElement(prefix, "entity-search").setAttribute("aria-label", "Find " + f.mode);
  legacyPickerElement(prefix, "entity-options").innerHTML = visible.map(function (entity) {
    return "<label class='legacy-check'><input type='checkbox' data-entity='" + esc(entity.id) + "'" + (legacySelected(entity.id, prefix) ? " checked" : "") + "> " + esc(entity.name) + "</label>";
  }).join("") || "<p>No matching " + f.mode + ".</p>";
  updateLegacySelection(prefix, eligible, visible);
}
function updateLegacySelection(prefix, eligible = legacyEntities(prefix), visible = legacyVisibleEntities(prefix, eligible)) {
  var f = legacyPickerSelection(prefix);
  var count = eligible.filter(function (entity) { return legacySelected(entity.id, prefix); }).length;
  var selectedVisible = visible.filter(function (entity) { return legacySelected(entity.id, prefix); }).length;
  var all = legacyPickerElement(prefix, "select-all");
  all.checked = visible.length > 0 && selectedVisible === visible.length;
  all.indeterminate = selectedVisible > 0 && selectedVisible < visible.length;
  all.disabled = !legacyFilters().ready || !visible.length;
  legacyPickerElement(prefix, "entity-summary").textContent = count === eligible.length && count ? "All " + f.mode + " (" + count + ")" : count + " " + f.mode + " selected";
  legacyPickerElement(prefix, "selection-count").textContent = count + " of " + eligible.length + " " + f.mode + " selected";
}
function applyLegacyFilters() {
  if (!legacyIsActive() || state.legacyIdentityStale || state.legacyFocusChecking || state.legacyLoading || !state.legacyFullByDevice) return;
  var f = legacyFilters(), allowed = {}, byDevice = {}, trips = [];
  legacyEntities().forEach(function (entity) { if (legacySelected(entity.id)) allowed[entity.id] = true; });
  Object.keys(state.legacyFullByDevice).forEach(function (vid) {
    var full = state.legacyFullByDevice[vid];
    if (f.mode === "assets" && !allowed[vid]) return;
    var drivers = full.driverGroups.filter(function (group) { return f.mode === "assets" || allowed[group.key]; });
    var selectedTrips = full.trips.filter(function (trip) { return f.mode === "assets" || allowed[reportDriverInfo(trip).key]; });
    if (!selectedTrips.length) return;
    byDevice[vid] = { name: full.name, trips: selectedTrips, driverGroups: drivers };
    trips = trips.concat(selectedTrips);
  });
  state.reportData = trips; state.legacyByDevice = byDevice;
  // Legacy has no on-screen KPI tiles. Table and PDF totals remain unchanged.
  document.getElementById("report-summary").innerHTML = "";
  document.getElementById("report-summary").classList.add("hidden");
  renderLegacyTripHistoryOutput(byDevice, state.legacyAddrMap || {});
  state.legacyVisibleResult = !!trips.length;
  ["export-csv", "export-pdf-legacy"].forEach(function (id) { document.getElementById(id).classList.toggle("hidden", !trips.length); });
  updateLegacyZoneControls();
  if (legacyZonesEnabled() && !state.legacyZoneSnapshot) loadLegacyZones();
}
function legacyCoordinate(point) {
  return point && Number.isFinite(point.x) && Number.isFinite(point.y)
    && Math.abs(point.x) <= 180 && Math.abs(point.y) <= 90 ? { x: point.x, y: point.y } : null;
}
function legacyStartKey(trip) {
  var instant = Date.parse(trip.start), id = trip.device && trip.device.id;
  return id && Number.isFinite(instant) ? id + "|" + instant : "";
}
function legacyPreviousPoint(trip, previous) {
  return previous && Date.parse(previous.stop) <= Date.parse(trip.start) ? legacyCoordinate(previous.stopPoint) : null;
}
function legacyStartingAddress(row, addrMap) {
  var previous = legacyPreviousPoint(row.trip, row.prevTrip);
  if (previous) return addressForPoint(previous, addrMap);
  var start = state.legacyStartLocations && state.legacyStartLocations[legacyStartKey(row.trip)];
  if (!start) return "(location unknown)";
  if (!start.point) return start.status === "gps-error" ? "(location lookup failed)" : "(location unknown)";
  return (start.addressError ? "(address lookup failed) " : "") + addressForPoint(start.point, addrMap);
}
// Trip only supplies a stopPoint. The first fetched departure has no predecessor,
// so resolve its GPS at the actual start instant rather than reusing its arrival.
function resolveLegacyStartLocations(trips, call, done) {
  var byDevice = {}, starts = {}, jobs = [];
  trips.forEach(function (trip) {
    var id = trip.device && trip.device.id;
    if (id) (byDevice[id] || (byDevice[id] = [])).push(trip);
  });
  Object.keys(byDevice).forEach(function (id) {
    var timeline = byDevice[id].sort(function (a, b) { return Date.parse(a.start) - Date.parse(b.start); });
    timeline.forEach(function (trip, index) {
      var key = legacyStartKey(trip);
      if (!key || starts[key] || legacyPreviousPoint(trip, timeline[index - 1])) return;
      starts[key] = { point: null, status: "missing", addressError: false };
      jobs.push({ key: key, id: id, instant: Date.parse(trip.start) });
    });
  });
  var index = 0;
  function next() {
    if (index >= jobs.length) { done(starts); return; }
    var job = jobs[index++], entry = starts[job.key];
    // LogRecordSearch interpolates boundaries. No nearby/stale GPS guessing.
    call("Get", { typeName: "LogRecord", search: { deviceSearch: { id: job.id },
      fromDate: new Date(job.instant).toISOString(), toDate: new Date(job.instant + 1).toISOString()
    }, resultsLimit: 3 }, function (records) {
      if (!Array.isArray(records)) { entry.status = "gps-error"; next(); return; }
      records.some(function (record) {
        if (!record || Date.parse(record.dateTime) !== job.instant || (record.device && record.device.id !== job.id)) return false;
        entry.point = legacyCoordinate({ x: record.longitude, y: record.latitude });
        return !!entry.point; // interpolated results may have no id
      });
      if (entry.point) entry.status = "coordinate";
      next();
    }, function () { entry.status = "gps-error"; next(); }, 100);
  }
  next();
}
function runLegacyTripHistoryReport(from, to, done) {
  if (state.legacyIdentityStale || state.legacyFocusChecking) {
    document.getElementById("report-output").innerHTML = "<p class='placeholder'>Refresh the add-in after changing database or account.</p>";
    document.getElementById("run-report").disabled = true;
    return;
  }
  cancelLegacyReport(); clearLegacyResults();
  // Zone cancellation can render an interrupted prior result; a new run replaces it.
  document.getElementById("report-output").innerHTML = "<p class='placeholder'>Fetching data...</p>";
  state.reportRaw = []; state.reportData = []; state.legacyLoading = true;
  document.getElementById("run-report").disabled = true;
  document.getElementById("run-report").textContent = "Loading...";
  var epoch = state.reportEpoch;
  var finished = false, nextLocationRequestAt = 0;
  function current() { return !finished && epoch === state.reportEpoch && legacyIsActive(); }
  function complete() {
    finished = true; state.legacyLoading = false;
    document.getElementById("run-report").disabled = false;
    document.getElementById("run-report").textContent = "Run";
    done();
  }
  function fail(err) { if (current()) { reportError(err); complete(); } }
  function call(method, params, success, failure, interval) {
    if (!current()) return;
    if (interval) {
      var delay = nextLocationRequestAt - Date.now();
      if (delay > 0) { setTimeout(function () { call(method, params, success, failure, interval); }, delay); return; }
      nextLocationRequestAt = Date.now() + interval;
    }
    var settled = false;
    var timer = setTimeout(function () { settle(new Error("Report lookup timed out.")); }, 20000);
    function settle(err, value) {
      if (settled) return;
      settled = true; clearTimeout(timer);
      if (!current()) return;
      if (err) (failure || fail)(err); else success(value);
    }
    try { apiCall(method, params, function (value) { settle(null, value); }, function (err) { settle(err); }); }
    catch (err) { if (settled) throw err; settle(err); }
  }
  var fromDate = new Date(from + "T00:00:00").toISOString();
  var toDate = new Date(to + "T23:59:59").toISOString();
  loadLegacyCatalog(function () {
    if (!current()) return;
    var f = legacyFilters(), deviceMap = {};
    f.devices.forEach(function (device) { deviceMap[device.id] = device.name; });
    call("Get", { typeName: "Trip", search: { fromDate: fromDate, toDate: toDate } }, function (trips) {
      if (!current()) return;
      var unique = {}, users = {}, offset = 0;
      trips.forEach(function (trip) { var id = reportDriverId(trip); if (id && !isUnassignedDriver(id)) unique[id] = true; });
      var ids = Object.keys(unique);
      document.getElementById("report-output").innerHTML = "<p class='placeholder'>Resolving driver names...</p>";
      function nextDrivers() {
        if (!current()) return;
        if (offset < ids.length) {
          var batch = ids.slice(offset, offset + 100); offset += batch.length;
          call("Get", { typeName: "User", search: { userIds: batch } }, function (records) {
            if (!current()) return;
            (records || []).forEach(function (user) { if (batch.indexOf(user.id) !== -1) users[user.id] = user; });
            nextDrivers();
          }, nextDrivers);
          return;
        }
        // Assembly is local to this run. No global driver/stop map is mutated
        // until the guarded final callback publishes the completed snapshot.
        document.getElementById("report-output").innerHTML = "<p class='placeholder'>Resolving departure locations...</p>";
        resolveLegacyStartLocations(trips, call, function (starts) {
        if (!current()) return;
        var points = {}, addrMap = {}, keys, position = 0;
        trips.forEach(function (trip) { if (trip.stopPoint && trip.stopPoint.x != null && trip.stopPoint.y != null) points[coordKey(trip.stopPoint)] = trip.stopPoint; });
        Object.keys(starts).forEach(function (key) {
          var point = starts[key].point;
          if (point && !points[coordKey(point)]) points[coordKey(point)] = point;
        });
        keys = Object.keys(points);
        document.getElementById("report-output").innerHTML = "<p class='placeholder'>Resolving stop addresses...</p>";
        function nextAddresses() {
          if (!current()) return;
          if (position < keys.length) {
            var chunk = keys.slice(position, position + 400); position += chunk.length;
            call("GetAddresses", { coordinates: chunk.map(function (key) { return points[key]; }) }, function (addresses) {
              if (!current()) return;
              if (!Array.isArray(addresses)) { addressFailure(); return; }
              addresses.forEach(function (address, i) { if (chunk[i]) addrMap[chunk[i]] = formatReverseGeocodeAddress(address); });
              nextAddresses();
            }, addressFailure, 150);
            function addressFailure() {
              Object.keys(starts).forEach(function (key) {
                var entry = starts[key];
                if (entry.point && chunk.indexOf(coordKey(entry.point)) !== -1) entry.addressError = true;
              });
              nextAddresses();
            }
            return;
          }
          state.reportDriverMap = {};
          Object.keys(users).forEach(function (id) {
            var user = users[id], name = reportUserName(user);
            if (name) state.reportDriverMap[id] = { name: name, login: user.name || "" };
            var existing = f.users.findIndex(function (candidate) { return candidate.id === id; });
            if (existing === -1) f.users.push(user); else f.users[existing] = user;
          });
          state.deviceMap = deviceMap; state.reportRaw = trips;
          state.legacyFullByDevice = buildLegacyByDevice(trips, deviceMap);
          state.legacyStartLocations = starts;
          state.legacyAddrMap = addrMap; state.legacyReportRange = { from: from, to: to };
          state.legacyLoading = false;
          renderLegacyChoices(); applyLegacyFilters(); complete();
        }
        nextAddresses();
        });
      }
      nextDrivers();
    }, fail);
  }, fail, true); // refresh memberships/catalogs, never the user's selection IDs
}
