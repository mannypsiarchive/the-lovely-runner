import {
  RATE_TYPES, CLASSES, clean, key, number, readEdl, readTape, readTrackerVendors,
  prepare, calculate, mediaPricing, resolveArc
} from "./cost-engine.mjs?v=1.1";
import { reportTabs, sheetRequests } from "./cost-sheet.mjs?v=1.1";

const $ = id => document.getElementById(id);
const esc = input => String(input ?? "").replace(/[&<>"']/g, c => ({
  "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;"
})[c]);
const money = new Intl.NumberFormat("en-US", {style:"currency", currency:"USD"});
const state = {
  step:0, events:null, tape:null, grid:[], settings:new Map(), corrections:new Map(),
  adjustments:new Map(), excluded:new Set(), overlapDecisions:new Map(), assetId:"",
  overlapId:"", generation:0, tokens:new Map()
};
const config = window.tlrVendorGrid;
const sheets = "https://sheets.googleapis.com/v4/spreadsheets";
const drive = "https://www.googleapis.com/drive/v3/files";
const scopes = {
  read:"https://www.googleapis.com/auth/spreadsheets.readonly",
  write:"https://www.googleapis.com/auth/spreadsheets",
  drive:"https://www.googleapis.com/auth/drive.readonly"
};
const panels = [...document.querySelectorAll("[data-step]")];
const trackerTab = "Vendor Info and Rates";
const waitForInputs = "Add the cleaned EDL and Archive Tracker to proceed.";
const paidTypes = RATE_TYPES.filter(type => type !== "No Cost");
const currency = 'type="number" min="0" step="any" inputmode="decimal"';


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
  if (kind === "edl") {
    const target = findTab(book, ["EDL - Cleaned", "Cleaned EDL", "EDL - COST TRACKER", "COST TRACKER"])
      || (book.tabs.length === 1 ? book.tabs[0] : "");
    if (!target) throw Error("Could not find the EDL - Cleaned tab.");
    state.events = readEdl(await book.read(target));
    $("edlLoaded").textContent = book.name + " · " + state.events.length + " events";
    $("reportTitle").value = clean(book.name).replace(/\.(xlsx?|xlsm)$/i, "") + " - Archival Cost Report";
    $("sequenceFps").value = "";
  } else {
    const tapeTab = findTab(book, ["Tape Log"]);
    const vendorTab = findTab(book, [trackerTab]);
    if (!tapeTab || !vendorTab) throw Error("The Archive Tracker needs both Tape Log and Vendor Info and Rates tabs.");
    const [tapeRows, vendorRows] = await Promise.all([book.read(tapeTab), book.read(vendorTab)]);
    const tape = readTape(tapeRows);
    if (!tape.size) throw Error("The Tape Log contains no recognized ARC entries.");
    const grid = readTrackerVendors(vendorRows);
    if (!grid.length) throw Error("Vendor Info and Rates contains no vendors.");
    state.tape = tape;
    state.grid = grid;
    $("tapeLoaded").textContent = book.name + " · Tape Log and Vendor Info and Rates connected";
    $("vendorNames").innerHTML = grid.map(row => '<option value="' + esc(row.name) + '"></option>').join("");
  }
  state.settings.clear();
  state.corrections.clear();
  state.excluded.clear();
  state.adjustments.clear();
  state.overlapDecisions.clear();
  state.overlapId = "";
  state.assetId = "";
  state.assetPosition = 0;
  state.overlapPosition = 0;
  state.undoArchival = null;
  state.openVendors = null;
  stepMessage("");
  refresh();
}

async function run(task, status) {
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
    updateNav();
    if (state.step === 5) updateExportButton();
  }
}

for (const [kind, id] of [["edl", "loadEdl"], ["tape", "loadTape"]]) {
  const status = $(kind + "Status");
  $(id).addEventListener("click", () => run(async () => {
    const file = googleFile($(kind + "Link").value);
    if (kind === "tape" && !file.native) throw Error("Paste a Google Sheets link for the Archive Tracker.");
    const token = await authorize(file.native ? scopes.read : scopes.drive + " " + scopes.read);
    await loadBook(kind, file.native ? await sheetsWorkbook(file.id, token) : await driveWorkbook(file, token));
  }, status));
  $(kind + "File").addEventListener("change", event => {
    const file = event.target.files[0];
    if (file) void run(async () => loadBook(kind, {...workbook(await file.arrayBuffer()), name:file.name}), status);
    event.target.value = "";
  });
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

const alertList = reasons => reasons.length ? '<ul class="cost-warning">' + [...new Set(reasons)]
  .map(reason => '<li>' + esc(reason) + '</li>').join("") + '</ul>' : "";

function mediaFields(vendor, media) {
  const { type, rate } = mediaPricing(vendor, media);
  const name = media.toLowerCase();
  return field(media + " Type", name + "Type", type, RATE_TYPES) +
    field(media + " Rate ($)", name + "Rate", rate, null, currency);
}

function vendorForm(asset, media, terms) {
  const hasFootage = media.has("Footage");
  const hasStill = media.has("Still");
  const hints = state.result.missing.filter(issue => issue.vendor === asset.vendor).map(issue => issue.reason);
  const inherited = hasStill && mediaPricing(terms, "Still").inherited;
  return '<details class="cost-item"' + (state.openVendors?.has(asset.vendorId) || hints.length ? " open" : "") + '><summary>' +
    esc(asset.vendor) + ' <small>· ' + ([hasFootage && "Footage", hasStill && "Stills"].filter(Boolean).join(" and ") || "Media type pending") +
    '</small></summary>' + alertList(hints) + '<form data-vendor="' + esc(asset.vendorId) +
    '" data-inherited-still="' + Boolean(inherited) + '">' +
    '<div class="cost-fields">' +
    (hasFootage ? mediaFields(terms, "Footage") : "") + (hasStill ? mediaFields(terms, "Still") : "") +
    field("Mastering Fee ($)", "mastering", terms.mastering, null, currency) + '</div>' +
    (hasFootage ? '<div data-footage-minimum class="cost-fields">' +
    field("Footage Order Minimum (seconds)", "minimum", terms.minimum, null, currency) +
    field("Footage Order Minimum ($)", "minimumCost", terms.minimumCost, null, currency) + '</div>' : "") +
    '<div data-repeat>' + check("Count every separate editorial use for per-second assets", "repeat", terms.repeat) + '</div>' +
    '<p data-custom-note hidden><small>Custom rates come from individual assets in the Tape Log. Add any missing amount in Unresolved Assets.</small></p>' +
    (inherited ? '<p data-flat-note><small>The footage flat fee also covers stills with no separate rate.</small></p>' : "") +
    '<label><span>Episode Pricing Notes</span><textarea name="notes">' + esc(terms.notes) + '</textarea></label>' +
    '<div class="cost-actions"><button type="submit">Apply vendor rates</button></div></form></details>';
}

function updateVendorControls(form, change) {
  const input = name => form.elements.namedItem(name);
  if (change?.name === "stillType" || change?.name === "stillRate") form.dataset.inheritedStill = "false";
  if (form.dataset.inheritedStill === "true" && change?.name?.startsWith("footage")) {
    const terms = state.settings.get(form.dataset.vendor) || state.vendorCards.get(form.dataset.vendor).terms;
    const still = mediaPricing({...terms, footageType:input("footageType").value, footageRate:input("footageRate").value}, "Still");
    input("stillType").value = still.type;
    input("stillRate").value = still.rate ?? "";
    input("stillRate").dataset.paidValue = still.rate ?? "";
  }
  const footageType = input("footageType")?.value;
  const stillType = input("stillType")?.value;
  for (const [type, rate] of [[footageType,input("footageRate")],[stillType,input("stillRate")]]) {
    if (!rate) continue;
    const custom = type === "Custom Cost";
    const allowed = paidTypes.includes(type) && !custom;
    if (!allowed) {
      if (!rate.disabled) rate.dataset.paidValue = rate.value === "0" ? "" : rate.value;
      rate.value = custom ? "" : "0";
      rate.placeholder = custom ? "Set per asset" : "";
    } else if (rate.disabled) {
      rate.value = rate.dataset.paidValue ?? "";
      rate.placeholder = "";
    }
    rate.disabled = !allowed;
  }
  const minimum = form.querySelector("[data-footage-minimum]");
  if (minimum) minimum.hidden = footageType !== "Per Second";
  form.querySelector("[data-repeat]").hidden = footageType !== "Per Second" && stillType !== "Per Second";
  form.querySelector("[data-custom-note]").hidden = footageType !== "Custom Cost" && stillType !== "Custom Cost";
  const flatNote = form.querySelector("[data-flat-note]");
  if (flatNote) flatNote.hidden = form.dataset.inheritedStill !== "true" || stillType !== "Flat Fee";
}

function renderVendors() {
  if (!state.result) {
    $("estimate").textContent = "";
    $("vendorCards").textContent = waitForInputs;
    return;
  }
  const cards = new Map();
  for (const row of state.result.rows) {
    if (!row.archival || !row.asset.vendorId) continue;
    const asset = row.asset;
    if (!cards.has(asset.vendorId)) cards.set(asset.vendorId, {
      asset, media:new Set(), terms:state.settings.get(asset.vendorId) || asset.grid || {}
    });
    if (asset.media) cards.get(asset.vendorId).media.add(asset.media);
  }
  state.vendorCards = cards;
  $("estimate").textContent = (state.result.missing.length ? "Provisional " : "Estimated total ") + money.format(state.result.total);
  $("vendorCards").innerHTML = [...cards.values()].sort((a,b) => a.asset.vendor.localeCompare(b.asset.vendor))
    .map(({asset,media,terms}) => vendorForm(asset,media,terms)).join("") || "<p>No vendors identified yet.</p>";
  $("vendorCards").querySelectorAll("form").forEach(form => updateVendorControls(form));
}

function saveVendor(form) {
  const id = form.dataset.vendor;
  const terms = state.settings.get(id) || state.vendorCards.get(id).terms;
  const data = Object.fromEntries(new FormData(form));
  if (form.dataset.inheritedStill === "true") {
    delete data.stillType;
    delete data.stillRate;
  }
  for (const name of ["footage", "still"]) {
    if (data[name + "Type"] !== undefined && data[name + "Rate"] === undefined)
      data[name + "Rate"] = data[name + "Type"] === "No Cost" ? 0 : "";
  }
  state.settings.set(id, {...terms, ...data, repeat:!!data.repeat});
  form.dataset.dirty = "";
}

$("vendorCards").addEventListener("input", event => {
  const form = event.target.closest("form");
  if (!form) return;
  form.dataset.dirty = "true";
  updateVendorControls(form, event.target);
});
$("vendorCards").addEventListener("submit", event => {
  event.preventDefault();
  rememberVendorCards();
  saveVendor(event.target);
  refresh();
});
function rememberVendorCards() {
  state.openVendors = new Set([...$("vendorCards").querySelectorAll("details[open] form")].map(form => form.dataset.vendor));
}



function itemPicker(items, preferred, position, identify) {
  const match = items.findIndex(item => identify(item) === preferred);
  const index = match === -1 ? Math.min(position || 0, items.length - 1) : match;
  return {item:items[index], index};
}

const itemNav = (name, index, count) => '<div class="cost-actions cost-review-pager">' +
  '<button type="button" data-page="-1"' + (index === 0 ? ' disabled' : '') + '>Previous ' + name + '</button>' +
  '<span>' + (index + 1) + ' of ' + count + '</span>' +
  '<button type="button" data-page="1"' + (index + 1 === count ? ' disabled' : '') + '>Next ' + name + '</button></div>';

function renderAssets() {
  if (!state.result) {
    $("assetCards").textContent = waitForInputs;
    return;
  }
  const byAsset = new Map();
  for (const issue of state.result.missing.filter(issue => issue.asset)) {
    if (!byAsset.has(issue.asset)) byAsset.set(issue.asset, []);
    byAsset.get(issue.asset).push(issue.reason);
  }
  const assets = [...byAsset.keys()].map(id => state.assets.get(id));
  const current = itemPicker(assets,state.assetId,state.assetPosition,asset=>asset.assetId);
  state.assetQueue = assets;
  state.assetPosition = Math.max(0, current.index);
  const undo = state.undoArchival ? '<p class="cost-skip-note"><button type="button" data-undo-archival>Undo last non-archival mark</button></p>' : "";
  if (!current.item) {
    $("assetCards").innerHTML = "<p>No unresolved assets.</p>" + undo;
    return;
  }
  const asset = current.item;
  state.assetId = asset.assetId;
  const reasons = byAsset.get(asset.assetId);
  const identityPending = !asset.vendor || !asset.arc || (!asset.matched && !asset.manual);
  const extra = !identityPending ?
    (!asset.media ? field("Media", "media", "", ["Footage","Still"]) : "") +
    (!asset.classification ? field("Clearance", "classification", "", CLASSES) : "") +
    (reasons.some(reason => /custom costs?/i.test(reason)) ?
      field("Custom Asset Cost ($)", "custom", asset.custom, null, currency) : "") : "";
  const digits = asset.arc.match(/ARC(\d+)$/)?.[1] || "";
  $("assetCards").innerHTML = itemNav("asset",current.index,assets.length) +
    '<article class="cost-item"><p class="cost-item-title"><strong>' + esc(asset.example) + '</strong></p>' +
    alertList(reasons) + '<form id="assetForm" data-asset="' + esc(asset.assetId) + '">' +
    '<div class="cost-fields">' + field("ARC", "arc", digits, null, 'inputmode="numeric" placeholder="3443" required') +
    field("Vendor", "vendor", asset.vendor, null, 'list="vendorNames" required') + extra + '</div>' +
    (reasons.some(reason => /original filename/i.test(reason)) ?
      '<p><small>Apply will use the ARC to identify this asset when its source filename is missing.</small></p>' : '') +
    '<div class="cost-actions"><button type="submit">Apply</button>' +
    '<button type="button" data-non-archival>Mark as Non-Archival</button></div></form></article>' + undo;
}

$("assetCards").addEventListener("submit", event => {
  event.preventDefault();
  const id = event.target.dataset.asset;
  const asset = state.assets.get(id);
  const values = Object.fromEntries(new FormData(event.target));
  const vendor = clean(values.vendor);
  const arc = resolveArc(values.arc, asset.arc, state.tape, vendor);
  if (!arc || !vendor) {
    stepMessage("Enter the ARC digits and a vendor.");
    return;
  }
  const updates = {...state.corrections.get(id), arc, vendor, manual:true, fallback:true, skip:false};
  for (const name of ["media","classification","custom"]) {
    if (clean(values[name])) updates[name] = values[name];
  }
  state.corrections.set(id,updates);
  stepMessage("");
  refresh();
});

$("assetCards").addEventListener("click", event => {
  if (event.target.hasAttribute("data-non-archival")) {
    const id = state.assetId;
    state.undoArchival = {id, previous:state.corrections.get(id)};
    state.corrections.set(id,{...state.corrections.get(id), skip:true});
    refresh();
  }
  if (event.target.hasAttribute("data-undo-archival")) {
    const {id,previous} = state.undoArchival;
    if (previous) state.corrections.set(id,previous);
    else state.corrections.delete(id);
    state.undoArchival = null;
    state.assetId = id;
    refresh();
  }
  if (event.target.dataset.page) {
    state.assetPosition += Number(event.target.dataset.page);
    state.assetId = state.assetQueue[state.assetPosition]?.assetId || "";
    renderAssets();
  }
});

const overlapKey = pair => [pair.first.id,pair.second.id].sort((a,b)=>a-b).join("-");
const overlapPending = pair => !state.overlapDecisions.has(overlapKey(pair));
const overlapLabel = pair => state.overlapDecisions.get(overlapKey(pair)) || "To review";

function clipDescription(row) {
  return '<div><strong>' + esc(row.asset.arc || row.reel) + '</strong><p>' + esc(row.reel) + '</p>' +
    '<p><small>' + esc(row.asset.vendor || "Vendor needed") + ' · Num ' + esc(row.event) + ' · ' +
    esc(row.dstIn + " – " + row.dstOut) + '</small></p></div>';
}

function timingForm(row) {
  return '<form data-timing="' + row.id + '"><div class="cost-fields">' +
    field("Billable Source In", "srcIn", row.adjustedIn || row.srcIn) +
    field("Billable Source Out", "srcOut", row.adjustedOut || row.srcOut) +
    '</div><button type="submit">Apply Source Timecodes</button></form>';
}

function renderSpot() {
  if (!state.result) {
    $("overlapReview").textContent = waitForInputs;
    $("timingDetails").hidden = true;
    $("excludedDetails").hidden = true;
    return;
  }
  const { overlaps, sequenceFps, missing, notes } = state.result;
  $("sequenceFps").options[0].textContent = "Auto (" + sequenceFps + " fps)";
  const current = itemPicker(overlaps,state.overlapId,state.overlapPosition,overlapKey);
  state.overlapPosition = Math.max(0,current.index);
  const pair = current.item;
  if (!pair) {
    $("overlapReview").innerHTML = "<p>No active overlaps to review.</p>";
  } else {
    state.overlapId = overlapKey(pair);
    const {first,second,start,end} = pair;
    $("overlapReview").innerHTML = itemNav("overlap",current.index,overlaps.length) +
      '<article class="cost-item"><p class="cost-item-title"><strong>' + esc(start + " – " + end) + '</strong> · ' +
      esc(overlapLabel(pair)) + '</p><div class="cost-clip-details">' + clipDescription(first) + clipDescription(second) + '</div>' +
      '<div class="cost-actions"><button type="button" data-overlap="keep">Keep Both</button>' +
      '<button type="button" data-exclude="' + first.id + '">Exclude Num ' + esc(first.event) + '</button>' +
      '<button type="button" data-exclude="' + second.id + '">Exclude Num ' + esc(second.event) + '</button>' +
      '<button type="button" data-overlap="skip">Skip Overlap</button></div>' +
      [first,second].filter(row => row.basis === "Per Second").map(row =>
        '<details><summary>Adjust billable usage for Num ' + esc(row.event) + '</summary>' + timingForm(row) + '</details>').join("") +
      '</article><p><small>' + overlaps.filter(overlapPending).length + ' overlaps left to review.</small></p>';
  }
  const timing = new Map();
  for (const issue of [...missing.filter(issue => issue.row), ...notes]) {
    if (!timing.has(issue.row.id)) timing.set(issue.row.id, {row:issue.row, reasons:[]});
    timing.get(issue.row.id).reasons.push(issue.reason);
  }
  $("timingSummary").textContent = "Timecode observations (" + timing.size + ")";
  $("timingDetails").hidden = !timing.size;
  $("timingNotes").innerHTML = [...timing.values()].map(({row,reasons}) =>
    '<article class="cost-item">' + clipDescription(row) + alertList(reasons) +
    (row.basis === "Per Second" ? timingForm(row) : "") + '</article>').join("");
  $("excludedDetails").hidden = !state.excluded.size;
  $("excludedEvents").innerHTML = state.events.filter(row=>state.excluded.has(row.id)).map(row =>
    '<div class="cost-actions"><span>Num ' + esc(row.event) + ' · ' + esc(row.reel) +
    '</span><button type="button" data-restore="' + row.id + '">Restore</button></div>').join("");
}

const spot = panels[4];
spot.addEventListener("submit", event => {
  const id = event.target.dataset.timing;
  if (!id) return;
  event.preventDefault();
  state.adjustments.set(Number(id),Object.fromEntries(new FormData(event.target)));
  refresh();
});
spot.addEventListener("click", event => {
  const {page, overlap, exclude, restore} = event.target.dataset;
  const overlaps = state.result?.overlaps || [];
  if (page) {
    state.overlapPosition += Number(page);
    state.overlapId = overlaps[state.overlapPosition] ? overlapKey(overlaps[state.overlapPosition]) : "";
    renderSpot();
  }
  if (overlap) {
    state.overlapDecisions.set(state.overlapId,overlap === "keep" ? "Both kept" : "Skipped");
    const remaining = overlaps.filter(overlapPending);
    const next = remaining.find(pair=>overlaps.indexOf(pair) > state.overlapPosition) || remaining[0];
    if (next) state.overlapId = overlapKey(next);
    refresh();
  }
  if (exclude || restore) {
    if (exclude) state.excluded.add(Number(exclude));
    else state.excluded.delete(Number(restore));
    refresh();
  }
});
$("sequenceFps").addEventListener("change",refresh);

function table(values, colors, limit = Infinity, formats = {}) {
  return '<table><thead><tr>' + values[0].map(value => '<th scope="col">' + esc(value) + '</th>').join("") +
    '</tr></thead><tbody>' + values.slice(1, limit + 1).map((row, index) =>
      '<tr' + (colors?.[index + 1] ? ' class="clearance-row" style="background:' + colors[index + 1] + '"' : '') +
      '>' + row.map((value,column) => {
        const format = formats[column];
        const display = typeof value !== "number" || !format ? value :
          format.type === "CURRENCY" ? money.format(value) : value.toFixed(4);
        return '<td>' + esc(display) + '</td>';
      }).join("") + '</tr>').join("") + '</tbody></table>';
}

function canExport() {
  return state.result && !state.result.missing.length && !state.result.overlaps.some(overlapPending);
}

function updateExportButton() {
  $("exportReport").disabled = state.busy || !canExport();
}

function renderReport() {
  $("reportContents").hidden = !state.result;
  if (!state.result) {
    $("reportReview").textContent = waitForInputs;
    return;
  }
  const [tracker, summary] = reportTabs(state.result);
  $("summaryPreview").innerHTML = table(summary.values,null,Infinity,summary.formats);
  $("trackerPreview").innerHTML = table(tracker.values,tracker.colors,60,tracker.formats) +
    (tracker.values.length > 61 ? "<p>First 60 events. The export includes all events.</p>" : "");
  const vendor = new Set(state.result.missing.filter(issue=>issue.vendor).map(issue=>issue.vendor)).size;
  const assets = new Set(state.result.missing.filter(issue=>issue.asset).map(issue=>issue.asset)).size;
  const timing = new Set(state.result.missing.filter(issue=>issue.row).map(issue=>issue.row.id)).size;
  const overlaps = state.result.overlaps.filter(overlapPending).length;
  const skipped = state.result.overlaps.filter(pair=>overlapLabel(pair) === "Skipped").length;
  const pending = [
    vendor && (vendor + " vendors in Vendor Review"),
    assets && (assets + " assets in Unresolved Assets"),
    timing && (timing + " timecode issues in Final EDL Spot Check"),
    overlaps && (overlaps + " overlaps in Final EDL Spot Check")
  ].filter(Boolean);
  $("reportReview").textContent = pending.length ? "Before export, review " + pending.join(" · ") + "." :
    skipped === 1 ? "1 skipped overlap is included in this estimate." :
    skipped ? skipped + " skipped overlaps are included in this estimate." : "Ready to export.";
  $("reportReview").classList.toggle("cost-warning",Boolean(pending.length));
  updateExportButton();
}

function refresh() {
  state.generation++;
  $("reportLink").hidden = true;
  $("exportStatus").textContent = "";
  if (state.events && state.tape) {
    state.assets = prepare(state.events,state.tape,state.grid,state.corrections);
    state.result = calculate(state.events,state.assets,state.settings,state.excluded,
      Number($("sequenceFps").value),state.adjustments);
  }
  drawStep();
}

function stepMessage(message) {
  $("stepStatus").textContent = message;
}

function updateNav() {
  $("backStep").disabled = state.step === 0 || state.busy;
  $("nextStep").hidden = state.step === panels.length - 1;
  $("skipStep").hidden = state.step === panels.length - 1;
  $("skipStep").disabled = Boolean(state.busy);
  $("nextStep").disabled = Boolean(state.busy);
}

function drawStep() {
  panels.forEach((panel,index) => { panel.hidden = index !== state.step; });
  [...$("costSteps").children].forEach((item,index) => {
    if (index === state.step) item.setAttribute("aria-current","step");
    else item.removeAttribute("aria-current");
  });
  updateNav();
  [null,null,renderVendors,renderAssets,renderSpot,renderReport][state.step]?.();
}

function navigate(change, skip = false) {
  if (state.busy) return;
  if (change > 0 && !skip) {
    if (state.step === 0 && !state.events) {
      stepMessage("Choose a cleaned EDL before continuing.");
      return;
    }
    if (state.step === 1 && !state.tape) {
      stepMessage("Connect an Archive Tracker before continuing.");
      return;
    }
    if (state.step === 4 && state.result?.overlaps.some(overlapPending)) {
      stepMessage("Review the remaining overlaps or choose Skip to keep them in the estimate.");
      return;
    }
  }
  let changed = false;
  if (state.step === 2) {
    rememberVendorCards();
    for (const form of $("vendorCards").querySelectorAll('form[data-dirty="true"]')) {
      if (!form.reportValidity()) return;
      saveVendor(form);
      changed = true;
    }
  }
  if (state.step === 4 && skip) {
    for (const pair of state.result?.overlaps.filter(overlapPending) || []) {
      state.overlapDecisions.set(overlapKey(pair),"Skipped");
      changed = true;
    }
  }
  state.step = Math.max(0,Math.min(state.step + change,panels.length - 1));
  stepMessage("");
  if (changed) refresh();
  else drawStep();
  panels[state.step].querySelector("h2").focus();
}

$("backStep").addEventListener("click",()=>navigate(-1));
$("nextStep").addEventListener("click",()=>navigate(1));
$("skipStep").addEventListener("click",()=>navigate(1,true));

$("exportReport").addEventListener("click",()=>run(async()=>{
  if (!canExport()) throw Error("Complete the pending reviews before export.");
  const title = clean($("reportTitle").value);
  if (!title) throw Error("Enter a report name.");
  const token = await authorize(scopes.write);
  const tabs = reportTabs(state.result);
  if (state.export?.generation !== state.generation || state.export?.title !== title) {
    const response = await googleFetch(sheets + "?fields=spreadsheetId,spreadsheetUrl", token, {
      properties:{title},
      sheets:tabs.map(tab => ({properties:{sheetId:tab.id, title:tab.name, gridProperties:{
        rowCount:Math.max(2,tab.values.length), columnCount:tab.values[0].length, frozenRowCount:1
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
      await googleFetch(destination,token,{requests:batch});
      batch = [];
      bytes = 0;
    }
    batch.push(request);
    bytes += size;
  }
  if (batch.length) await googleFetch(destination,token,{requests:batch});
  $("reportLink").href = state.export.spreadsheetUrl;
  $("reportLink").hidden = false;
},$("exportStatus")));

const incoming = new URLSearchParams(location.search).get("edl");
if (incoming) $("edlLink").value = incoming;
drawStep();

