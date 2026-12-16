"use strict";

var setupLegacyHeatmap = (function () {
  const MINUTE = 60000;
  const HOUR = 60 * MINUTE;
  const TRIP_LIMIT = 25000;
  const IGNITION_LIMIT = 50000;
  const LOOKUP_BATCH = 50;
  const FILTER_PREFIX = "heatmap";
  const activityLabels = { driving: "Travel", idle: "Idle", off: "Stop" };
  const durationLabels = { driving: "Duration", idle: "Idle duration", off: "Ignition off duration" };
  const clock = new Intl.DateTimeFormat(undefined, { hour: "2-digit", minute: "2-digit", hourCycle: "h23" });
  const endOfDayClock = new Intl.DateTimeFormat(undefined, { hour: "2-digit", minute: "2-digit", hourCycle: "h24" });
  const detailClock = new Intl.DateTimeFormat(undefined, {
    hour: "2-digit", minute: "2-digit", second: "2-digit", hourCycle: "h23", timeZoneName: "short"
  });

  function dayWindow(value) {
    const midnight = new Date(value + "T00:00:00");
    if (!Number.isFinite(midnight.getTime())) return null;
    const nextMidnight = new Date(midnight.getFullYear(), midnight.getMonth(), midnight.getDate() + 1);
    return {
      start: midnight.getTime(), end: nextMidnight.getTime(),
      search: { fromDate: midnight.toISOString(), toDate: new Date(nextMidnight - 1).toISOString() }
    };
  }

  function durationMs(value) {
    const mins = parseDurationToMins(value);
    return Number.isFinite(mins) && mins >= 0 ? Math.round(mins * MINUTE) : null;
  }

  function linkedStop(drive, next, day) {
    const arrival = drive.end;
    const nextStart = Date.parse(drive.trip.nextTripStart);
    const reportedStop = durationMs(drive.trip.stopDuration);
    const idle = durationMs(drive.trip.idlingDuration);
    const stopEnd = Math.min(
      reportedStop === null ? Infinity : arrival + reportedStop,
      Number.isFinite(nextStart) ? nextStart : Infinity,
      next ? next.start : Infinity
    );
    // Some last trips report idle time without a measured stop end. Show the
    // reported idle as an estimate, but don't infer time with the ignition off.
    const openEnded = !Number.isFinite(stopEnd);
    const end = openEnded ? arrival + (idle || 0) : stopEnd;
    const overnight = end - arrival > OVERNIGHT_MIN_HOURS * HOUR && localDayKey(arrival) !== localDayKey(end);
    if (overnight && arrival < day.start && end >= day.end) return null;
    const startInDay = Math.max(arrival, day.start);
    const endInDay = Math.min(end, day.end);
    if (endInDay <= startInDay) return null;
    return {
      trip: drive.trip, start: startInDay, end: endInDay, arrival,
      idle: idle === null ? null : Math.min(idle, end - arrival),
      overnight, openEnded, clipped: startInDay !== arrival || endInDay !== end
    };
  }

  function prepareRows(trips, names, day) {
    const assets = new Map();
    for (const trip of trips) {
      const id = trip.device && trip.device.id;
      const start = Date.parse(trip.start);
      const end = Date.parse(trip.stop);
      if (!id || !Number.isFinite(start) || !Number.isFinite(end) || end < start) continue;
      if (!assets.has(id)) assets.set(id, { id, name: names[id] || trip.device.name || "Unknown asset", drives: [] });
      assets.get(id).drives.push({ trip, start, end });
    }
    const rows = [];
    for (const asset of assets.values()) {
      const drives = asset.drives.sort((a, b) => a.start - b.start);
      const stops = [];
      const segments = [];
      drives.forEach((drive, index) => {
        const start = Math.max(drive.start, day.start);
        const end = Math.min(drive.end, day.end);
        if (end > start) segments.push({ type: "driving", start, end, trip: drive.trip });
        const stop = linkedStop(drive, drives[index + 1], day);
        if (stop) stops.push(stop);
      });
      if (stops.length || segments.length) rows.push({ id: asset.id, name: asset.name, stops, segments });
    }
    return rows.sort((a, b) => compareLegacyAssetNames(a.name, b.name) || a.id.localeCompare(b.id));
  }

  function ignitionChanges(records, day) {
    const changes = [];
    for (const record of records) {
      const time = Date.parse(record.dateTime);
      // StatusData can return a real record from before the window or a synthetic
      // opening sample as the seed. A synthetic closing sample is not a change.
      if (!Number.isFinite(time) || time >= day.end || (!record.id && time !== day.start)) continue;
      const value = record.data;
      if (value !== 0 && value !== 1 && value !== "0" && value !== "1") continue;
      changes.push({ time, on: Number(value) === 1, real: Boolean(record.id) });
    }
    return changes.sort((a, b) => a.time - b.time || Number(a.real) - Number(b.real));
  }

  function stopSegment(stop, type, start, end, estimated) {
    return { type, start, end, estimated, trip: stop.trip, totalStop: stop.overnight || stop.openEnded ? null : stop.end - stop.start };
  }

  function estimatedStop(stop) {
    if (stop.idle === null) return [];
    // The trip gives a duration but not where idle fell within this stop. Place
    // it at arrival for display and never count it again towards ignition off.
    const idleEnd = Math.min(stop.arrival + stop.idle, stop.end);
    const segments = [];
    if (idleEnd > stop.start) segments.push(stopSegment(stop, "idle", stop.start, idleEnd, true));
    const offStart = Math.max(idleEnd, stop.start);
    if (!stop.overnight && !stop.openEnded && offStart < stop.end) {
      segments.push(stopSegment(stop, "off", offStart, stop.end, true));
    }
    return segments;
  }

  function addStops(row, records, day) {
    const changes = ignitionChanges(records, day);
    let index = 0;
    let on = null;
    for (const stop of row.stops) {
      while (index < changes.length && changes[index].time <= stop.start) on = changes[index++].on;
      if (on === null || stop.openEnded) {
        row.segments.push(...estimatedStop(stop));
        if (stop.idle === null) row.unclassified = true;
        continue;
      }
      const measured = [];
      let start = stop.start;
      while (index < changes.length && changes[index].time < stop.end) {
        const change = changes[index++];
        if (change.on === on) continue;
        if (change.time > start) measured.push(stopSegment(stop, on ? "idle" : "off", start, change.time, false));
        start = change.time;
        on = change.on;
      }
      measured.push(stopSegment(stop, on ? "idle" : "off", start, stop.end, false));
      // A lone ignition value that contradicts the trip total may be stale.
      // For a partial-day stop the full trip total cannot validate the slice.
      const contrary = !stop.clipped && stop.idle !== null && measured.length === 1 &&
        (measured[0].type === "idle" ? stop.idle < stop.end - stop.start : stop.idle > 0);
      row.segments.push(...(contrary ? estimatedStop(stop) : measured.filter(segment => !stop.overnight || segment.type === "idle")));
    }
    row.segments.sort((a, b) => a.start - b.start);
  }

  function request(method, params) {
    return new Promise((resolve, reject) => apiCall(method, params, resolve, reject));
  }

  function multiCall(calls) {
    return new Promise((resolve, reject) => state.api.multiCall(calls, resolve, reject));
  }

  async function loadTrips(day, selected, current) {
    const ids = selected ? [...selected] : [];
    function tripParams(id) {
      const search = { ...day.search, includeOverlappedTrips: true };
      if (id) search.deviceSearch = { id };
      return { typeName: "Trip", resultsLimit: TRIP_LIMIT, search };
    }
    // TripSearch only accepts one device ID. For large selections, try one
    // fleet query first, then fall back to targeted searches if it hits the cap.
    if (!selected || ids.length === 1 || ids.length > LOOKUP_BATCH) {
      const trips = await request("Get", tripParams(ids.length === 1 ? ids[0] : null));
      if (!Array.isArray(trips)) throw new Error("Invalid trip results.");
      if (trips.length < TRIP_LIMIT) return trips;
      if (!selected || ids.length === 1) return null;
    }
    const trips = [];
    for (let offset = 0; offset < ids.length; offset += LOOKUP_BATCH) {
      if (!current()) return;
      const calls = ids.slice(offset, offset + LOOKUP_BATCH).map(id => ["Get", tripParams(id)]);
      const results = await multiCall(calls);
      if (!Array.isArray(results) || results.length !== calls.length || results.some(result => !Array.isArray(result))) {
        throw new Error("Incomplete trip results.");
      }
      for (const result of results) {
        if (trips.length + result.length >= TRIP_LIMIT) return null;
        trips.push(...result);
      }
    }
    return trips;
  }

  async function loadIgnition(rows, day, current) {
    const assets = rows.filter(row => row.stops.some(stop => !stop.openEnded));
    const records = new Map();
    for (let offset = 0; offset < assets.length && current(); offset += LOOKUP_BATCH) {
      const batch = assets.slice(offset, offset + LOOKUP_BATCH);
      const calls = batch.map(row => ["Get", {
        typeName: "StatusData", resultsLimit: IGNITION_LIMIT,
        search: { ...day.search, deviceSearch: { id: row.id }, diagnosticSearch: { id: "DiagnosticIgnitionId" } }
      }]);
      try {
        const results = await multiCall(calls);
        results.forEach((result, i) => {
          if (Array.isArray(result) && result.length < IGNITION_LIMIT) records.set(batch[i].id, result);
        });
      } catch {
        // A failed batch should leave the trips visible with estimates marked.
      }
    }
    return records;
  }

  function timelineTicks(rows, day) {
    let first = day.end;
    let last = day.start;
    for (const row of rows) {
      for (const segment of row.segments) {
        first = Math.min(first, segment.start);
        last = Math.max(last, segment.end);
      }
    }

    // Use local clock marks so the grid stays aligned across daylight-saving changes.
    const ticks = [{ time: day.start, major: true }];
    for (let time = day.start + MINUTE; time < day.end; time += MINUTE) {
      const minute = new Date(time).getMinutes();
      if (minute === 0 || minute === 30) ticks.push({ time, major: minute === 0 });
    }
    ticks.push({ time: day.end, major: true });
    const hours = ticks.filter(tick => tick.major).map(tick => tick.time);
    const firstHour = hours.findLastIndex(time => time <= first);
    const lastHour = hours.findIndex(time => time >= last);
    // Include one hour beyond the rounded-up end if it fits in this day.
    const start = hours[firstHour];
    const end = hours[Math.min(lastHour + 1, hours.length - 1)];
    return ticks.filter(tick => tick.time >= start && tick.time <= end);
  }

  function renderTimeline(rows, day) {
    const ticks = timelineTicks(rows, day);
    const start = ticks[0].time;
    const end = ticks[ticks.length - 1].time;
    const percent = time => (time - start) * 100 / (end - start);
    const grid = ticks.slice(0, -1).map(({ time, major }) => {
      const left = `${percent(time)}%`;
      const right = `calc(${left} + ${major ? 2 : 1}px)`;
      const color = major ? "var(--heatmap-hour-line)" : "var(--heatmap-half-hour-line)";
      return `transparent ${left}, ${color} ${left} ${right}, transparent ${right}`;
    });
    grid.push("transparent calc(100% - 2px), var(--heatmap-hour-line) calc(100% - 2px)");
    const hours = ticks.filter(tick => tick.major).map(tick => tick.time);
    // Reserve space for the closest labels even when a clock change shortens a gap.
    const shortestGap = hours.slice(1).reduce((gap, time, i) => Math.min(gap, time - hours[i]), end - start);
    const labelSpaces = (end - start) / shortestGap;
    const tickLabel = time => (time === day.end ? endOfDayClock : clock).format(time);
    const axis = hours.map(time => `<span style="left:${percent(time)}%">${esc(tickLabel(time))}</span>`).join("");
    const rangeLabel = `Timeline (local time, ${tickLabel(start)} to ${tickLabel(end)})`;
    const body = rows.map((row, index) => {
      const first = row.segments[0].start;
      const last = row.segments.reduce((end, segment) => Math.max(end, segment.end), first);
      const totals = { idle: 0, off: 0 };
      const estimated = { idle: false, off: false };
      const bars = row.segments.map((segment, position) => {
        if (segment.type !== "driving") {
          totals[segment.type] += segment.end - segment.start;
          estimated[segment.type] ||= segment.estimated;
        }
        const label = `${activityLabels[segment.type]}: ${clock.format(segment.start)}–${clock.format(segment.end)}${segment.estimated ? " (estimated)" : ""}`;
        return `<button type="button" tabindex="-1" class="heatmap-segment heatmap-${segment.type}" data-row="${index}" data-segment="${position}" aria-haspopup="dialog" aria-label="${esc(label)}" title="${esc(label)}" style="left:${percent(segment.start)}%;width:${percent(segment.end) - percent(segment.start)}%"></button>`;
      }).join("");
      const values = [clock.format(first), clock.format(last), fmtDurWhole((last - first) / MINUTE)];
      for (const type of ["idle", "off"]) {
        const duration = totals[type] || !row.unclassified ? fmtDurPrecise(totals[type] / MINUTE) : "—";
        values.push(duration + (estimated[type] ? "*" : ""));
      }
      return `<tr><th scope="row">${esc(row.name)}</th><td class="heatmap-timeline-cell"><div class="heatmap-track">${bars}</div></td>` +
        values.map(value => `<td class="heatmap-value">${esc(value)}</td>`).join("") +
        `<td><button type="button" class="btn btn-secondary btn-sm" data-row="${index}" data-segment="0" aria-haspopup="dialog" aria-label="Browse activity for ${esc(row.name)}">Details</button></td></tr>`;
    }).join("");
    const scale = `--heatmap-label-spaces:${labelSpaces}; --heatmap-grid:linear-gradient(to right, ${grid.join(", ")})`;
    return `<table class="dd-table heatmap-table" aria-label="Asset activity for ${esc(fmtLegacyDate(localDayKey(day.start)))}" style="${scale}">` +
      `<thead><tr><th scope="col">Asset</th><th scope="col" class="heatmap-timeline-cell" aria-label="${esc(rangeLabel)}"><div class="heatmap-axis" aria-hidden="true">${axis}</div></th>` +
      `<th scope="col">Start</th><th scope="col">End</th><th scope="col">Total span</th><th scope="col">Idle</th><th scope="col">Ignition off</th><th scope="col">Activity</th></tr></thead><tbody>${body}</tbody></table>`;
  }

  return function () {
    const get = id => document.getElementById(id);
    const tabs = [get("legacy-daily-tab"), get("legacy-heatmap-tab")];
    if (tabs[0].heatmapController) {
      tabs[0].heatmapController.reset();
      return tabs[0].heatmapController;
    }
    const panels = [get("legacy-daily-panel"), get("legacy-heatmap-panel")];
    const form = get("heatmap-filters");
    const date = get("heatmap-day");
    const pickers = get("heatmap-pickers");
    const run = get("heatmap-run");
    const status = get("heatmap-status");
    const output = get("heatmap-output");
    const dialog = get("heatmap-details");
    const close = get("heatmap-close");
    const previous = get("heatmap-previous");
    const next = get("heatmap-next");
    const replay = get("heatmap-replay");
    const access = get("heatmap-access");
    const detailBody = get("heatmap-detail-body");
    let addressRequests;
    let generation = 0;
    let identityCleared = false;
    let day;
    let rows = [];
    let detailRow;
    let detailIndex;
    let detailTrigger;

    function isBlocked() { return state.legacyIdentityStale || state.legacyFocusChecking; }

    pickers.innerHTML = legacyGroupPickerMarkup(FILTER_PREFIX, "Groups include subgroups.") + legacyEntityPickerMarkup(FILTER_PREFIX);
    bindLegacyPickers(FILTER_PREFIX, () => {
      if (day) status.textContent = "Asset filters changed. Click Run to update the Heatmap.";
    });
    pickers.addEventListener("keydown", event => {
      if (event.key === "Enter" && event.target.type === "search") event.preventDefault();
    });

    function clearHeatmap() {
      generation++;
      if (dialog.open) dialog.close();
      detailTrigger = null;
      detailRow = null;
      detailBody.innerHTML = "";
      replay.removeAttribute("href");
      addressRequests = new Map();
      day = null;
      rows = [];
      for (const type of ["group", "entity"]) {
        get(`heatmap-${type}-picker`).open = false;
        get(`heatmap-${type}-search`).value = "";
        get(`heatmap-${type}-options`).innerHTML = "";
      }
      get("heatmap-group-summary").textContent = "All groups";
      get("heatmap-entity-summary").textContent = "All assets";
      get("heatmap-selection-count").textContent = "";
      date.value = fmtDateInput(new Date());
      output.innerHTML = "";
      status.textContent = "Select a day and assets, then click Run.";
      run.disabled = date.disabled = pickers.disabled = false;
    }

    function syncIdentity() {
      if (state.legacyIdentityStale && !identityCleared) {
        clearHeatmap();
        identityCleared = true;
      }
      const blocked = Boolean(isBlocked());
      if (blocked && dialog.open) dialog.close();
      form.classList.toggle("hidden", blocked);
      output.hidden = status.hidden = blocked;
      access.hidden = !blocked;
      if (blocked) access.textContent = state.legacyIdentityStale ?
        "Database or account changed. Refresh the add-in to view activity." : "Checking account…";
    }

    function syncFilters() {
      if (state.legacyIdentityStale) return;
      renderLegacyCatalogState(FILTER_PREFIX);
      run.disabled = date.disabled || legacyFilters().loading;
    }

    function selectTab(index) {
      tabs.forEach((item, i) => {
        item.setAttribute("aria-selected", String(i === index));
        item.tabIndex = i === index ? 0 : -1;
        panels[i].hidden = i !== index;
      });
    }

    tabs.forEach((tab, index) => {
      tab.addEventListener("click", () => selectTab(index));
      tab.addEventListener("keydown", event => {
        const target = { ArrowLeft: 1 - index, ArrowRight: 1 - index, Home: 0, End: 1 }[event.key];
        if (target === undefined) return;
        event.preventDefault();
        tabs[target].focus();
        tabs[target].click();
      });
    });

    form.addEventListener("submit", async event => {
      event.preventDefault();
      if (isBlocked() || run.disabled) return;
      const selectedDay = dayWindow(date.value);
      if (!selectedDay) return;
      const requestGeneration = generation;
      const epoch = state.initializationEpoch;
      const current = () => requestGeneration === generation && epoch === state.initializationEpoch;
      const canRequest = () => current() && !isBlocked();
      const catalog = legacyFilters();
      const choice = legacyPickerSelection(FILTER_PREFIX);
      const filtered = choice.groups.length > 0 || Object.keys(choice.assets.ids).length > 0;
      if (filtered && !catalog.ready) {
        status.textContent = "Couldn’t verify the selected assets. Retry filters before running.";
        return;
      }
      const selected = filtered ? new Set(legacyEntities(FILTER_PREFIX)
        .filter(entity => legacySelected(entity.id, FILTER_PREFIX)).map(entity => entity.id)) : null;
      output.innerHTML = "";
      rows = [];
      day = null;
      if (selected && !selected.size) {
        status.textContent = "No assets selected. Choose at least one asset or change the groups.";
        return;
      }
      run.disabled = true;
      date.disabled = true;
      pickers.disabled = true;
      status.textContent = "Loading activity…";
      try {
        const [trips, devices] = await Promise.all([
          loadTrips(selectedDay, selected, canRequest),
          catalog.ready ? catalog.devices : request("Get", { typeName: "Device", search: {} }).catch(() => catalog.devices)
        ]);
        if (!current()) return;
        if (!canRequest() || trips === undefined) {
          status.textContent = "Click Run to reload activity after checking your account.";
          return;
        }
        if (trips === null) {
          status.textContent = "Too many trips to show for this day. Select fewer assets and try again.";
          return;
        }
        const names = Object.fromEntries(devices.map(device => [device.id, device.name]));
        const visibleTrips = selected ? trips.filter(trip => trip.device && selected.has(trip.device.id)) : trips;
        const prepared = prepareRows(visibleTrips, names, selectedDay);
        const ignition = await loadIgnition(prepared, selectedDay, canRequest);
        if (!current()) return;
        if (!canRequest()) {
          status.textContent = "Click Run to reload activity after checking your account.";
          return;
        }
        for (const row of prepared) addStops(row, ignition.get(row.id) || [], selectedDay);
        const estimated = prepared.some(row => row.segments.some(segment => segment.estimated));
        const incomplete = prepared.some(row => row.unclassified);
        rows = prepared.filter(row => row.segments.length);
        day = selectedDay;
        const dayLabel = fmtLegacyDate(localDayKey(day.start));
        const message = rows.length ? `${dayLabel} · ${rows.length} ${rows.length === 1 ? "asset" : "assets"} with activity.` : `No trip activity found for ${dayLabel}.`;
        status.textContent = message + (estimated ? " * Includes estimates from trip totals." : "") +
          (incomplete ? " Some stops could not be classified." : "") + (!catalog.ready ? " Asset filters are unavailable." : "");
        if (rows.length) output.innerHTML = renderTimeline(rows, day);
      } catch {
        if (current()) status.textContent = "Couldn’t load activity. Click Run to try again.";
      } finally {
        if (current()) {
          date.disabled = pickers.disabled = false;
          run.disabled = legacyFilters().loading;
        }
      }
    });

    async function showAddress(point, field) {
      if (!point || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return;
      const key = coordKey(point);
      const cached = state.legacyAddrMap && state.legacyAddrMap[key];
      if (cached) { field.textContent = cached; return; }
      const cache = addressRequests;
      if (!cache.has(key)) {
        cache.set(key, request("GetAddresses", { coordinates: [{ x: point.x, y: point.y }] })
          .then(results => formatReverseGeocodeAddress(results[0])).catch(() => {
            cache.delete(key);
            return null;
          }));
      }
      // This element belongs only to the currently rendered detail. If the user
      // browses to another segment, a late address reply can't overwrite it.
      field.textContent = await cache.get(key) || addressForPoint(point, {});
    }

    function showDetails() {
      const segment = detailRow.segments[detailIndex];
      const { trip, type, start, end } = segment;
      const title = get("heatmap-detail-title");
      title.innerHTML = `<span class="heatmap-swatch heatmap-${type}" aria-hidden="true"></span>${activityLabels[type]} information`;
      const stats = [["Time", `${detailClock.format(start)} – ${detailClock.format(end)}`],
        [durationLabels[type], fmtDurPrecise((end - start) / MINUTE)]];
      if (type === "driving" && Number.isFinite(trip.distance)) stats.push(["Trip distance", fmtDist(trip.distance, 2)]);
      if (type === "off" && segment.totalStop !== null) stats.push(["Total stop duration", fmtDurPrecise(segment.totalStop / MINUTE)]);
      const body = detailBody;
      body.innerHTML = `<p class="heatmap-detail-context">${esc(detailRow.name)} · ${esc(fmtLegacyDate(localDayKey(day.start)))} · ${detailIndex + 1} of ${detailRow.segments.length}</p>` +
        `<dl>${stats.map(([label, value]) => `<dt>${label}</dt><dd>${esc(value)}</dd>`).join("")}` +
        (type === "driving" ? "" : `<dt>Address</dt><dd data-stop-address>${esc(trip.stopPoint && Number.isFinite(trip.stopPoint.x) && Number.isFinite(trip.stopPoint.y) ? addressForPoint(trip.stopPoint, {}) : "Location unavailable")}</dd>`) +
        `</dl>${segment.estimated ? `<p class="heatmap-note">Timing is estimated from the trip totals.</p>` : ""}`;
      const address = body.querySelector("[data-stop-address]");
      if (address) showAddress(trip.stopPoint, address);
      const url = tripHistoryUrl(detailRow.id, trip);
      replay.hidden = !url;
      if (url) replay.href = url;
      else replay.removeAttribute("href");
      previous.disabled = detailIndex === 0;
      next.disabled = detailIndex === detailRow.segments.length - 1;
      if (document.activeElement === previous && previous.disabled) next.focus();
      if (document.activeElement === next && next.disabled) previous.focus();
    }

    output.addEventListener("click", event => {
      const segment = event.target.closest("button[data-segment]");
      if (isBlocked() || !segment) return;
      detailTrigger = segment;
      detailRow = rows[Number(segment.dataset.row)];
      detailIndex = Number(segment.dataset.segment);
      showDetails();
      dialog.showModal();
    });
    previous.addEventListener("click", () => { detailIndex--; showDetails(); });
    next.addEventListener("click", () => { detailIndex++; showDetails(); });
    close.addEventListener("click", () => dialog.close());
    dialog.addEventListener("close", () => { if (detailTrigger && detailTrigger.isConnected) detailTrigger.focus(); });

    function reset() {
      identityCleared = false;
      clearHeatmap();
      selectTab(0);
      syncIdentity();
    }
    reset();
    return tabs[0].heatmapController = { reset, syncIdentity, syncFilters };
  };
})();
