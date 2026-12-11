import { RATE_TYPES, CLASSES, COLORS, clean, key, number, readEdl, readTape, readVendors, prepare, calculate } from "./cost-engine.mjs";
import { reportTabs, sheetRequests } from "./cost-sheet.mjs";

const $ = id => document.getElementById(id);
const esc = input => String(input ?? "").replace(/[&<>"']/g, c => ({
  "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;"
})[c]);
const money = new Intl.NumberFormat("en-US", {style:"currency", currency:"USD"});
const state = {
  events:null, tape:null, grid:[], live:[], local:[], custom:[], settings:new Map(),
  corrections:new Map(), adjustments:new Map(), excluded:new Set(), reviewed:new Set(),
  generation:0, assetLimit:35, overlapLimit:25, tokens:new Map()
};
const config = window.tlrVendorGrid;
const sheets = "https://sheets.googleapis.com/v4/spreadsheets";
const drive = "https://www.googleapis.com/drive/v3/files";
const scopes = {
  read:"https://www.googleapis.com/auth/spreadsheets.readonly",
  write:"https://www.googleapis.com/auth/spreadsheets",
  drive:"https://www.googleapis.com/auth/drive.readonly"
};

function authorize(scope) {
  const existing = [state.tokens.get(scope), scope === scopes.read && state.tokens.get(scopes.write)]
    .find(token => token?.expires > Date.now());
  if (existing) return Promise.resolve(existing);
  if (!window.google?.accounts?.oauth2) throw Error("Google sign-in has not loaded. Retry when it is available.");
  return new Promise((resolve, reject) => {
    const client = google.accounts.oauth2.initTokenClient({
      client_id:config.clientId, scope,
      error_callback:error => reject(Error(error.message || error.type || "Google sign-in was interrupted.")),
      callback(response) {
        if (response.error) return reject(Error(response.error_description || response.error));
        if (!google.accounts.oauth2.hasGrantedAllScopes(response, scope)) return reject(Error("The requested Google permission is required."));
        const token = {value:response.access_token, expires:Date.now() + (Number(response.expires_in || 3600) - 60) * 1000};
        state.tokens.set(scope, token);
        resolve(token);
      }
    });
    client.requestAccessToken({prompt:""});
  });
}

async function googleFetch(url, token, json, extraHeaders = {}) {
  const options = {headers:{Authorization:"Bearer " + token.value, ...extraHeaders}};
  if (json) {
    options.method = "POST";
    options.headers["Content-Type"] = "application/json";
    options.body = JSON.stringify(json);
  }
  const response = await fetch(url, options);
  if (response.status === 401) token.expires = 0;
  if (!response.ok) {
    const failure = await response.json().catch(() => null);
    throw Error(failure?.error?.message || "Google returned HTTP " + response.status);
  }
  return response;
}

function googleFile(value) {
  const url = new URL(value);
  const native = url.hostname === "docs.google.com" && url.pathname.match(/^\/spreadsheets\/d\/([\w-]+)/);
  const id = native?.[1] || (url.hostname === "drive.google.com" &&
    (url.pathname.match(/\/file\/d\/([\w-]+)/)?.[1] || url.searchParams.get("id")));
  if (!id || !/^[\w-]+$/.test(id)) throw Error("Paste a valid Google Sheets or Drive file link.");
  return {id, native:Boolean(native), resourceKey:url.searchParams.get("resourcekey") || ""};
}

function workbook(buffer) {
  if (!window.XLSX) throw Error("The Excel reader could not load.");
  const wb = XLSX.read(buffer, {type:"array"});
  return {
    tabs:wb.SheetNames,
    read:async name => XLSX.utils.sheet_to_json(wb.Sheets[name], {header:1, raw:false, defval:"", blankrows:true})
  };
}

async function sheetsWorkbook(id, token) {
  const url = sheets + "/" + id;
  const meta = await (await googleFetch(url + "?fields=properties(title),sheets(properties(title))", token)).json();
  return {
    name:meta.properties.title,
    tabs:meta.sheets.map(sheet => sheet.properties.title),
    read:name => sheetValues(id, name, token)
  };
}

async function sheetValues(id, name, token) {
  const range = "'" + name.replaceAll("'", "''") + "'";
  const url = sheets + "/" + id + "/values/" + encodeURIComponent(range) + "?valueRenderOption=FORMATTED_VALUE";
  return (await (await googleFetch(url, token)).json()).values || [];
}

async function driveWorkbook(file, token) {
  const url = drive + "/" + file.id;
  const headers = file.resourceKey ? {"X-Goog-Drive-Resource-Keys":file.id + "/" + file.resourceKey} : {};
  const response = await googleFetch(url + "?supportsAllDrives=true&fields=id,name,mimeType", token, null, headers);
  const item = await response.json();
  if (item.mimeType === "application/vnd.google-apps.spreadsheet") {
    return sheetsWorkbook(file.id, token);
  }
  if (!/\.(xlsx|xlsm|xls)$/i.test(item.name)) throw Error("Choose a cleaned Excel workbook or native Google Sheet.");
  const data = await googleFetch(url + "?alt=media&supportsAllDrives=true", token, null, headers);
  return {...workbook(await data.arrayBuffer()), name:item.name};
}

function findTab(book, names) {
  return names.map(name => book.tabs.find(tab => key(tab) === key(name))).find(Boolean);
}

async function loadBook(kind, book) {
  const isEdl = kind === "edl";
  const target = findTab(book, isEdl ? ["EDL - Cleaned", "Cleaned EDL", "EDL - COST TRACKER", "COST TRACKER"] : ["TAPE LOG"])
    || (isEdl && book.tabs.length === 1 ? book.tabs[0] : "");
  if (!target) throw Error(isEdl ? "Could not find the EDL - Cleaned tab." : "Could not find the Tape Log tab.");
  const values = await book.read(target);
  if (isEdl) {
    state.events = readEdl(values);
    state.excluded.clear();
    state.adjustments.clear();
    state.corrections.clear();
    state.reviewed.clear();
    state.settings.clear();
    $("reportTitle").value = clean(book.name).replace(/\.(xlsx?|xlsm)$/i, "") + " - Archival Cost Report";
  } else {
    const tape = readTape(values);
    if (!tape.size) throw Error("The Tape Log contains no recognized ARC entries.");
    const baseTab = findTab(book, ["VENDOR INFO AND RATES"]);
    const customTab = findTab(book, ["CUSTOM VENDORS"]);
    const local = baseTab ? readVendors(await book.read(baseTab)) : [];
    const custom = customTab ? readVendors(await book.read(customTab)) : [];
    state.tape = tape;
    state.local = local;
    state.custom = custom;
    state.corrections.clear();
    state.reviewed.clear();
    state.settings.clear();
  }
  $(kind + "Loaded").textContent = book.name + " · " + target +
    " · " + (isEdl ? state.events.length + " events" : state.tape.size + " ARC entries");
  rebuildGrid();
  update();
}

function rebuildGrid() {
  const rows = new Map();
  for (const item of [...state.local, ...state.live, ...state.custom]) {
    const id = key(item.name);
    const prior = rows.get(id);
    const merged = prior ? Object.fromEntries(Object.entries(item).map(([field,value]) =>
      [field, value === "" || value === null ? prior[field] : value])) : item;
    rows.set(id, merged);
  }
  state.grid = [...rows.values()];
  $("gridLoaded").textContent = state.live.length ? state.live.length + " live vendor records loaded" :
    state.grid.length ? state.grid.length + " vendor records from the Tracker" : "Awaiting Vendor Grid";
}

async function run(task, status = $("costStatus")) {
  if (state.busy) return;
  state.busy = true;
  const controls = [...document.querySelectorAll(".cost-shell input,.cost-shell select,.cost-shell button")]
    .filter(control => !control.disabled);
  controls.forEach(control => { control.disabled = true; });
  status.classList.remove("cost-warning");
  status.textContent = "Working…";
  try {
    await task();
    if (status.textContent === "Working…") status.textContent = "";
  } catch (error) {
    status.classList.add("cost-warning");
    status.textContent = error.message || String(error);
  } finally {
    state.busy = false;
    controls.forEach(control => { control.disabled = false; });
    if (state.result) updateExportButton();
  }
}

for (const [kind, id] of [["edl", "loadEdl"], ["tape", "loadTape"]]) {
  $(id).addEventListener("click", () => run(async () => {
    const file = googleFile($(kind + "Link").value);
    if (kind === "tape" && !file.native) throw Error("Paste a native Google Sheets link for the Archive Tracker.");
    const token = await authorize(file.native ? scopes.read : scopes.drive + " " + scopes.read);
    await loadBook(kind, file.native ? await sheetsWorkbook(file.id, token) : await driveWorkbook(file, token));
  }));
  $(kind + "File").addEventListener("change", event => {
    const file = event.target.files[0];
    if (file) void run(async () => loadBook(kind, {...workbook(await file.arrayBuffer()), name:file.name}));
    event.target.value = "";
  });
}

$("loadGrid").addEventListener("click", () => run(async () => {
  const token = await authorize(scopes.read);
  const live = readVendors(await sheetValues(config.spreadsheetId, config.tab, token));
  if (!live.length) throw Error("The live Vendor Grid contains no vendor records.");
  state.live = live;
  for (const [id, settings] of state.settings) if (!settings.reviewed) state.settings.delete(id);
  rebuildGrid();
  update();
}));

function vendorDefaults(asset) {
  const row = asset.grid || {};
  return {...row, mode:row.mode || "By media", status:row.status || "", reviewed:false};
}

function field(label, name, value, choices, attributes = "") {
  const control = choices
    ? '<select name="' + name + '"><option value="">Choose…</option>' + choices.map(v =>
      '<option' + (String(value) === String(v) ? ' selected' : '') + '>' + esc(v) + '</option>').join("") + '</select>'
    : '<input name="' + name + '" value="' + esc(value) + '" ' + attributes + '>';
  return '<label><span>' + esc(label) + '</span>' + control + '</label>';
}

function check(label, name, value) {
  return '<label class="cost-check"><input name="' + name + '" type="checkbox"' + (value ? ' checked' : '') + '> ' + esc(label) + '</label>';
}

const currency = 'type="number" min="0" step="any" inputmode="decimal"';
const alertList = reasons => reasons.length ? '<ul class="cost-warning">' + [...new Set(reasons)]
  .map(reason => '<li>' + esc(reason) + '</li>').join("") + '</ul>' : "";
const mediaRates = RATE_TYPES.filter(type => type !== "Flat Fee");

function vendorForm(asset, settings) {
  const name = asset.vendor;
  const hints = state.result.missing.filter(issue => issue.vendor === name).map(issue => issue.reason);
  return '<details class="cost-item"' + (state.openVendor === asset.vendorId ? " open" : "") + '><summary>' + esc(name) +
    ' <small>· ' + esc(settings.reviewed ? settings.status : "Review needed") + '</small></summary>' + alertList(hints) +
    '<form data-vendor="' + esc(asset.vendorId) + '">' +
    (asset.grid?.notes ? '<p><small>' + esc(asset.grid.notes) + '</small></p>' : '') +
    '<div class="cost-fields">' +
    field("Vendor billing", "mode", settings.mode, ["By media", "Flat Fee", "No Cost"]) +
    field("Vendor-wide flat fee ($)", "flat", settings.flat, null, currency) +
    field("Footage billing", "footageType", settings.footageType, mediaRates) +
    field("Footage rate ($)", "footageRate", settings.footageRate, null, currency) +
    field("Still billing", "stillType", settings.stillType, mediaRates) +
    field("Still rate ($)", "stillRate", settings.stillRate, null, currency) +
    field("Vendor minimum (seconds)", "minimum", settings.minimum, null, currency) +
    field("Vendor minimum ($)", "minimumCost", settings.minimumCost, null, currency) +
    field("Flat mastering fee ($)", "mastering", settings.mastering, null, currency) +
    field("Licensing discount (%)", "discount", settings.discount, null, currency + ' max="100"') +
    field("Rate status", "status", settings.status, ["Confirmed", "Estimated", "Unconfirmed"]) +
    field("Episode pricing notes", "notes", settings.notes) + '</div>' +
    check("Count every separate editorial usage for per-second assets", "repeat", settings.repeat) +
    (!state.vendorsWithGrid.has(asset.vendorId) ? check("Confirm episode-only vendor", "manual", settings.manual) : "") +
    '<button type="submit">Apply and review vendor rates</button></form></details>';
}

function assetForm(asset, issues) {
  return '<details class="cost-item"' + (state.openAsset === asset.assetId ? " open" : "") + '><summary>' +
    esc(asset.arc || asset.example) + ' <small>· ' + esc(asset.vendor || "Vendor needed") + ' · ' +
    asset.count + ' usage' + (asset.count === 1 ? '' : 's') + '</small></summary>' +
    '<p><small>' + esc(asset.example) + '</small></p>' + alertList(issues) +
    '<form data-asset="' + esc(asset.assetId) + '"><div class="cost-fields">' +
    field("Tape Log ARC", "arc", asset.arc) +
    field("Vendor (name or code)", "vendor", asset.vendor, null, 'list="vendorNames"') +
    field("Media type", "media", asset.media, ["Footage", "Still"]) +
    field("Clearance", "classification", asset.classification, CLASSES) +
    field("Original source filename", "original", asset.original) +
    field("Custom asset cost ($)", "custom", asset.custom, null, currency) +
    field("Source frame rate override", "fps", asset.fps, ["24", "30", "60"]) + '</div>' +
    check("Confirm manually logged archival if this ARC is absent from the Tape Log", "manual", asset.manual) +
    check("Use ARC for billing when the original filename is unavailable", "fallback", asset.fallback) +
    check("Mark as non-archival", "skip", asset.skip) +
    '<button type="submit">Apply asset information</button></form></details>';
}

function renderAssets() {
  const needle = key($("assetSearch").value);
  const issues = new Map();
  for (const issue of state.result.missing) {
    if (!issue.asset) continue;
    if (!issues.has(issue.asset)) issues.set(issue.asset, []);
    issues.get(issue.asset).push(issue.reason);
  }
  const matching = [...state.assets.values()].filter(asset =>
    (issues.has(asset.assetId) || $("showAssets").checked || needle || asset.assetId === state.openAsset) &&
    key([asset.arc, asset.example, asset.vendor].join(" ")).includes(needle));
  $("assetCards").innerHTML = '<datalist id="vendorNames">' + state.grid.map(row =>
    '<option value="' + esc(row.name) + '"></option>').join("") + '</datalist>' +
    (matching.length ? matching.slice(0, state.assetLimit).map(asset => assetForm(asset, issues.get(asset.assetId) || [])).join("") :
    '<p><small>' + (needle ? "No matching assets." : "No missing asset information.") + '</small></p>') +
    (matching.length > state.assetLimit ? '<button id="moreAssets" type="button">Show more assets (' + matching.length + ')</button>' : "");
}

function table(values, colors, limit = Infinity, formats = {}) {
  return '<table><thead><tr>' + values[0].map(value => '<th scope="col">' + esc(value) + '</th>').join("") +
    '</tr></thead><tbody>' + values.slice(1, limit + 1).map((row, index) =>
      '<tr' + (colors?.[index + 1] ? ' class="clearance-row" style="background:' + colors[index + 1] + '"' : '') +
      '>' + row.map((value, column) => {
        const format = formats[column];
        const display = typeof value !== "number" || !format ? value :
          format.type === "CURRENCY" ? money.format(value) : value.toFixed(4);
        return '<td>' + esc(display) + '</td>';
      }).join("") + '</tr>').join("") + '</tbody></table>';
}

function reviewClip(row) {
  return esc(row.asset.arc || row.reel) + " · " + esc(row.asset.vendor || "Vendor needed") + " · EDL row " + row.id;
}

function timingForm(row) {
  return '<form data-timing="' + row.id + '"><div class="cost-fields">' +
    field("Billable source IN", "srcIn", row.adjustedIn || row.srcIn) +
    field("Billable source OUT", "srcOut", row.adjustedOut || row.srcOut) +
    '</div><button type="submit">Apply source timecodes</button></form>';
}

function renderSpotCheck() {
  const result = state.result;
  const pending = result.overlaps.filter(pair => !state.reviewed.has(pair.first.id + "-" + pair.second.id));
  $("sequenceFps").options[0].textContent = "Auto (" + result.sequenceFps + " fps)";
  const timingReasons = [...result.missing.filter(issue => issue.row), ...result.notes];
  const timing = new Map();
  for (const entry of timingReasons) {
    if (!timing.has(entry.row.id)) timing.set(entry.row.id, {row:entry.row, reasons:[]});
    timing.get(entry.row.id).reasons.push(entry.reason);
  }
  $("spotNotes").innerHTML = '<p>' + pending.length + ' of ' + result.overlaps.length + ' active overlaps to review.</p>' +
    pending.slice(0, state.overlapLimit).map(({first, second, start, end}) =>
      '<article class="cost-item"><strong>' + esc(start + " – " + end) + '</strong><p>' + reviewClip(first) + '<br>' +
      reviewClip(second) + '</p><div class="cost-actions"><button type="button" data-keep="' + first.id + '-' + second.id +
      '">Keep both</button><button type="button" data-exclude="' + first.id + '">Exclude row ' + first.id +
      '</button><button type="button" data-exclude="' + second.id + '">Exclude row ' + second.id + '</button></div>' +
      [first, second].filter(row => row.basis === "Per Second").map(row =>
        '<details><summary>Adjust billable usage for row ' + row.id + '</summary>' + timingForm(row) + '</details>').join("") + '</article>'
    ).join("") +
    (pending.length > state.overlapLimit ? '<button type="button" id="moreOverlaps">Show more overlaps</button>' : "") +
    '<details' + (state.openTiming ? ' open' : '') + '><summary>Timecode observations (' + timing.size + ')</summary><div class="cost-stack">' +
    [...timing.values()].map(({row, reasons}) =>
      '<article class="cost-item"><strong>' + reviewClip(row) + '</strong>' + alertList(reasons) +
      (row.basis === "Per Second" ? timingForm(row) : "") + '</article>'
    ).join("") + '</div></details>';
  $("excludedDetails").hidden = !state.excluded.size;
  $("excludedEvents").innerHTML = state.events.filter(row => state.excluded.has(row.id)).map(row =>
    '<div class="cost-actions"><span>Row ' + row.id + ' · ' + esc(row.reel) +
    '</span><button type="button" data-restore="' + row.id + '">Restore</button></div>').join("");
  state.pendingOverlaps = pending.length;
}

function updateExportButton() {
  const blocked = state.result.missing.length + state.pendingOverlaps + state.unreviewedVendors;
  $("exportReport").disabled = Boolean(blocked || state.busy);
  if (!blocked && $("exportStatus").classList.contains("cost-warning")) return;
  $("exportStatus").textContent = blocked ?
    [state.result.missing.length + " unresolved items", state.unreviewedVendors + " vendors to review",
      state.pendingOverlaps + " overlaps to review"].join(" · ") : "";
}

function update() {
  if (!state.events || !state.tape) return;
  state.generation++;
  $("exportStatus").classList.remove("cost-warning");
  $("reportLink").hidden = true;
  state.assets = prepare(state.events, state.tape, state.grid, state.corrections);
  const active = new Set(state.events.filter(row => !state.excluded.has(row.id)).map(row => row.assetId));
  const distinct = new Map();
  state.vendorsWithGrid = new Set();
  for (const asset of state.assets.values()) {
    if (asset.skip || !asset.vendorId || !active.has(asset.assetId)) continue;
    distinct.set(asset.vendorId, asset);
    if (asset.grid) state.vendorsWithGrid.add(asset.vendorId);
    if (!state.settings.has(asset.vendorId)) state.settings.set(asset.vendorId, vendorDefaults(asset));
  }
  state.result = calculate(state.events, state.assets, state.settings, state.excluded,
    Number($("sequenceFps").value), state.adjustments);
  state.unreviewedVendors = [...distinct.keys()].filter(id => !state.settings.get(id).reviewed).length;
  $("vendorCards").innerHTML = [...distinct.values()].sort((a,b) => a.vendor.localeCompare(b.vendor)).map(asset =>
    vendorForm(asset, state.settings.get(asset.vendorId))).join("") ||
    '<p><small>No vendors identified. Resolve the asset information below.</small></p>';
  renderAssets();
  renderSpotCheck();
  $("estimate").textContent = (state.result.missing.length || state.unreviewedVendors || state.pendingOverlaps ?
    "Provisional " : "Estimated total ") + money.format(state.result.total);
  $("reports").hidden = false;
  $("review").hidden = false;
  $("spotCheck").hidden = false;
  const tabs = reportTabs(state.result);
  $("summaryPreview").innerHTML = table(tabs[1].values, null, Infinity, tabs[1].formats);
  $("trackerPreview").innerHTML = table(tabs[0].values, tabs[0].colors, 60, tabs[0].formats) +
    (tabs[0].values.length > 61 ? "<p>First 60 events. The export includes all events.</p>" : "");
  updateExportButton();
}

$("vendorCards").addEventListener("submit", event => {
  event.preventDefault();
  const id = event.target.dataset.vendor;
  const values = Object.fromEntries(new FormData(event.target));
  state.settings.set(id, {...values, repeat:!!values.repeat, manual:!!values.manual, reviewed:true});
  state.openVendor = id;
  update();
});

$("assetCards").addEventListener("submit", event => {
  event.preventDefault();
  const id = event.target.dataset.asset;
  const info = Object.fromEntries(new FormData(event.target));
  const previous = state.assets.get(id);
  info.arc = clean(info.arc).toUpperCase().replace(/_$/, "");
  const arcChanged = info.arc !== previous.arc;
  for (const property of ["vendor", "media", "classification", "original", "custom"]) {
    if ((arcChanged && clean(info[property]) === clean(previous[property])) || !clean(info[property])) delete info[property];
  }
  for (const property of ["manual", "fallback", "skip"]) info[property] = Boolean(info[property]);
  state.corrections.set(id, info);
  state.openAsset = id;
  update();
  $("assetCards").querySelector("details[open]")?.scrollIntoView({block:"nearest"});
});
$("assetSearch").addEventListener("input", () => { state.assetLimit = 35; renderAssets(); });
$("showAssets").addEventListener("change", () => { state.assetLimit = 35; renderAssets(); });
$("assetCards").addEventListener("click", event => {
  if (event.target.id === "moreAssets") { state.assetLimit += 35; renderAssets(); }
});
$("sequenceFps").addEventListener("change", update);
$("spotNotes").addEventListener("submit", event => {
  event.preventDefault();
  state.openTiming = true;
  state.adjustments.set(Number(event.target.dataset.timing), Object.fromEntries(new FormData(event.target)));
  update();
});
$("spotCheck").addEventListener("click", event => {
  const {keep, exclude, restore} = event.target.dataset;
  if (keep) state.reviewed.add(keep);
  if (exclude) state.excluded.add(Number(exclude));
  if (restore) state.excluded.delete(Number(restore));
  if (keep || exclude || restore) update();
  if (event.target.id === "moreOverlaps") { state.overlapLimit += 25; renderSpotCheck(); }
});

$("exportReport").addEventListener("click", () => run(async () => {
  if (state.result.missing.length || state.pendingOverlaps || state.unreviewedVendors) throw Error("Complete the reviews before export.");
  const title = clean($("reportTitle").value);
  if (!title) throw Error("Enter a report name.");
  const token = await authorize(scopes.write);
  const tabs = reportTabs(state.result);
  if (state.export?.generation !== state.generation || state.export?.title !== title) {
    const response = await googleFetch(sheets + "?fields=spreadsheetId,spreadsheetUrl", token, {
      properties:{title},
      sheets:tabs.map(tab => ({properties:{sheetId:tab.id, title:tab.name, gridProperties:{
        rowCount:Math.max(2, tab.values.length), columnCount:tab.values[0].length, frozenRowCount:1
      }}}))
    });
    state.export = {...await response.json(), generation:state.generation, title};
  }
  const destination = sheets + "/" + state.export.spreadsheetId + ":batchUpdate";
  const encoder = new TextEncoder();
  let batch = [], bytes = 0;
  for (const request of sheetRequests(tabs)) {
    const size = encoder.encode(JSON.stringify(request)).length + 1;
    if (batch.length && bytes + size > 1700000) {
      await googleFetch(destination, token, {requests:batch});
      batch = [];
      bytes = 0;
    }
    batch.push(request);
    bytes += size;
  }
  if (batch.length) await googleFetch(destination, token, {requests:batch});
  $("reportLink").href = state.export.spreadsheetUrl;
  $("reportLink").hidden = false;
}, $("exportStatus")));

const incoming = new URLSearchParams(location.search).get("edl");
if (incoming) $("edlLink").value = incoming;

