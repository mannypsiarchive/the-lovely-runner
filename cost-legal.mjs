import {
  RATE_TYPES, CLASSES, clean, key, number, readEdl, readTape, readTrackerVendors,
  prepare, calculate, mediaPricing, resolveArc
} from "./cost-engine.mjs?v=1.7";
import { reportTabs, planCostTabs, vendorReportTitle, costSourceLabel, noCostVendorTerms } from "./cost-sheet.mjs?v=1.8";
import { readPreviousLegal, readGenericLegalFlags, legalEntities, legalRows, defaultLegalFlag,
  LEGAL_CLASSES, legalClassification, costClassification, formatLegalSourceName } from "./legal-engine.mjs?v=1.7";

const $ = id => document.getElementById(id);
const esc = input => String(input ?? "").replace(/[&<>"']/g, c => ({
  "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;"
})[c]);
const money = new Intl.NumberFormat("en-US", {style:"currency", currency:"USD"});
const rateMoney = new Intl.NumberFormat("en-US", {style:"currency", currency:"USD", maximumFractionDigits:6});
const state = {
  step:0, events:null, tape:null, trackerId:"", grid:[], genericLegalFlags:new Map(), previousLegal:[], previousLegalExternal:false, legalOverrides:new Map(), legalDirty:false, output:null, settings:new Map(), corrections:new Map(),
  adjustments:new Map(), excluded:new Set(), overlapDecisions:new Map(), assetId:"",
  overlapId:"", tokens:new Map(), appliedVendors:new Set()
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
  const required = scope.split(" ");
  const existing = [...state.tokens.values()].find(token => token.expires > Date.now() &&
    required.every(item => token.scopes.has(item) || (item === scopes.read && token.scopes.has(scopes.write))));
  if (existing) return Promise.resolve(existing);
  if (!window.google?.accounts?.oauth2) throw Error("Google sign-in has not loaded. Retry when it is available.");
  return new Promise((resolve, reject) => {
    const client = google.accounts.oauth2.initTokenClient({
      client_id:config.clientId, scope,
      error_callback:error => reject(Error(error.message || error.type || "Google sign-in was interrupted.")),
      callback(response) {
        if (response.error) return reject(Error(response.error_description || response.error));
        if (!google.accounts.oauth2.hasGrantedAllScopes(response, scope)) return reject(Error("The requested Google permission is required."));
        const token = {value:response.access_token, scopes:new Set(required),
          expires:Date.now() + (Number(response.expires_in || 3600) - 60) * 1000};
        state.tokens.set(scope, token);
        resolve(token);
      }
    });
    client.requestAccessToken({prompt:""});
  });
}

async function googleRequest(url, token, options, accepted = []) {
  const response = await fetch(url,{...options, headers:{Authorization:"Bearer " + token.value,...options.headers}});
  if (response.status === 401) token.expires = 0;
  if (!response.ok && !accepted.includes(response.status)) {
    const failure = await response.json().catch(() => null);
    throw Error(failure?.error?.message || "Google returned HTTP " + response.status);
  }
  return response;
}

function googleFetch(url, token, json, extraHeaders = {}) {
  const options = {headers:{...extraHeaders}};
  if (json) {
    options.method = "POST";
    options.headers["Content-Type"] = "application/json";
    options.body = JSON.stringify(json);
  }
  return googleRequest(url,token,options);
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
    id,
    tabs:meta.sheets.map(sheet => sheet.properties.title),
    read:(name, renderOption) => sheetValues(id, name, token, renderOption)
  };
}

async function sheetValues(id, name, token, renderOption = "FORMATTED_VALUE") {
  const range = "'" + name.replaceAll("'", "''") + "'";
  const url = sheets + "/" + id + "/values/" + encodeURIComponent(range) + "?valueRenderOption=" + renderOption;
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
  return excelWorkbook(await data.blob(),item.name);
}

async function excelWorkbook(blob,name) {
  return {...workbook(await blob.arrayBuffer()), blob, name};
}

function findTab(book, names) {
  const normalize = value => key(value).replace(/[^a-z0-9]/g,"");
  return names.map(name => book.tabs.find(tab => normalize(tab) === normalize(name))).find(Boolean);
}

function resetLegalOutput() {
  state.output = null;
  state.legalDirty = false;
  $("legalSheetLink").hidden = true;
  $("continueCost").hidden = true;
  $("finishLegal").hidden = true;
  $("generateLegal").textContent = "Create Legal Flags Google Sheet";
  $("legalExportStatus").textContent = "";
}

async function loadBook(kind, book) {
  if (kind === "edl") {
    const target = findTab(book, ["EDL - Cleaned", "Cleaned EDL", "EDL - COST TRACKER", "COST TRACKER"])
      || (book.tabs.length === 1 ? book.tabs[0] : "");
    if (!target) throw Error("Could not find the EDL - Cleaned tab.");
    state.events = readEdl(await book.read(target));
    state.edl = {id:book.id, name:book.name, tabs:book.tabs};
    resetLegalOutput();
    state.legalOverrides.clear();
    state.previousLegal = [];
    state.previousLegalExternal = false;
    $("legalLoaded").textContent = "No previous Legal Flags connected";
    state.tape = null; state.trackerId = ""; state.grid = []; state.genericLegalFlags = new Map();
    state.settings.clear(); state.corrections.clear(); state.excluded.clear(); state.adjustments.clear(); state.overlapDecisions.clear();
    state.result = null; state.assets = new Map(); state.costAssets = new Map(); state.step = 0;
    $("cutType").value = "Rough Cut"; $("cutTypeOther").value = ""; $("cutTypeOtherLabel").hidden = true;
    $("tapeLoaded").textContent = "Awaiting Archive Tracker";
    $("edlLoaded").textContent = book.name + " · " + state.events.length + (state.events.length === 1 ? " event" : " events");
    $("sequenceFps").value = "";
  } else {
    resetLegalOutput();
    if (state.trackerId && state.trackerId !== book.id) state.legalOverrides.clear();
    const tapeTab = findTab(book, ["Tape Log"]);
    const vendorTab = findTab(book, [trackerTab]);
    if (!tapeTab || !vendorTab) throw Error("The Archive Tracker needs both Tape Log and Vendor Info and Rates tabs.");
    const [tapeRows, vendorRows, tapeFormulas] = await Promise.all([book.read(tapeTab), book.read(vendorTab), book.read(tapeTab,"FORMULA")]);
    const tape = readTape(tapeRows,tapeFormulas);
    if (!tape.size) throw Error("The Tape Log contains no recognized ARC entries.");
    const grid = readTrackerVendors(vendorRows);
    if (!grid.length) throw Error("Vendor Info and Rates contains no vendors.");
    state.tape = tape;
    state.trackerId = book.id;
    state.grid = grid;
    const vendorsListTab = findTab(book,["Vendors List","AEFS - Vendors List","AEFS – Vendors List"]);
    state.genericLegalFlags = vendorsListTab ? readGenericLegalFlags(await book.read(vendorsListTab)) : new Map();
    $("genericFlagStatus").textContent = !vendorsListTab ?
      "Vendors List tab not found. Legal Flags will require a manual source-level entry when no Licensing Status is available." :
      "Generic Legal Flags loaded from column E for " + state.genericLegalFlags.size + " vendor(s).";
    $("tapeLoaded").textContent = book.name + " · Tape Log and Vendor Info and Rates connected";
    $("vendorNames").innerHTML = grid.map(row => '<option value="' + esc(row.name) + '"></option>').join("");
    const legalTab = findTab(book,["LEGAL FLAGS","Legal Flags"]);
    if (legalTab && !state.previousLegalExternal) {
      try {
        state.previousLegal = readPreviousLegal(await book.read(legalTab));
        state.previousLegalExternal = false;
        $("legalLoaded").textContent = book.name + " · " + state.previousLegal.length + " historical records loaded (read-only)";
        $("legalStatus").textContent = "";
      } catch (error) {
        state.previousLegal = [];
        $("legalLoaded").textContent = "No previous Legal Flags connected";
        $("legalStatus").textContent = "The tracker’s LEGAL FLAGS tab could not be read: " + error.message;
      }
    } else if (!state.previousLegalExternal) {
      state.previousLegal = [];
      $("legalLoaded").textContent = "No previous Legal Flags connected";
    }
  }
  if (kind === "tape") {
    state.settings.clear(); state.appliedVendors.clear(); state.corrections.clear();
    state.excluded.clear(); state.adjustments.clear(); state.overlapDecisions.clear();
    state.overlapId = ""; state.assetId = ""; state.assetPosition = 0; state.overlapPosition = 0;
    state.undoArchival = null; state.openVendors = null;
  }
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
    console.error("Lovely Runner workflow action failed",error);
    status.classList.add("cost-warning");
    status.textContent = error.message || String(error);
  } finally {
    state.busy = false;
    controls.forEach(control => { control.disabled = false; });
    updateNav();
  if (state.step === 7) updateExportButton();
  }
}

$("loadEdl").addEventListener("click",()=>run(async()=>{
  const file = googleFile($("edlLink").value);
  const token = await authorize(file.native ? scopes.read : scopes.drive + " " + scopes.read);
  await loadBook("edl",file.native ? await sheetsWorkbook(file.id,token) : await driveWorkbook(file,token));
},$("edlStatus")));
$("loadTape").addEventListener("click",()=>run(async()=>{
  const file = googleFile($("tapeLink").value);
  if (!file.native) throw Error("Paste the Archive Tracker’s Google Sheets link.");
  const token = await authorize(scopes.read);
  await loadBook("tape",await sheetsWorkbook(file.id,token));
},$("tapeStatus")));
$("loadLegal").addEventListener("click",()=>run(async()=>{
  const file = googleFile($("legalLink").value);
  const token = await authorize(file.native ? scopes.read : scopes.drive + " " + scopes.read);
  const book = file.native ? await sheetsWorkbook(file.id,token) : await driveWorkbook(file,token);
  const tab = findTab(book,["LEGAL FLAGS","Legal Flags","Legal Flag","Legal Review"])
    || (book.tabs.length === 1 ? book.tabs[0] : "");
  if (!tab) throw Error("Choose a workbook with a LEGAL FLAGS tab, or a single-tab Legal Flags workbook.");
  state.previousLegal = readPreviousLegal(await book.read(tab));
  state.previousLegalExternal = true;
  if (state.output) state.legalDirty = true;
  $("legalLoaded").textContent = book.name + " · " + state.previousLegal.length + " historical records loaded (read-only)";
  refresh();
},$("legalStatus")));
$("cutType").addEventListener("change",()=>{$("cutTypeOtherLabel").hidden=$("cutType").value!=="Other"; state.legalDirty=true; updateLegalPreview();});
$("cutTypeOther").addEventListener("input",()=>{state.legalDirty=true;updateLegalPreview();});

function field(label, name, value, choices, attributes = "") {
  const control = choices
    ? '<select name="' + name + '"><option value="">Choose…</option>' + choices.map(v =>
      '<option' + (String(value) === String(v) ? ' selected' : '') + '>' + esc(v) + '</option>').join("") + '</select>'
    : '<input name="' + name + '" value="' + esc(value) + '" ' + attributes + '>';
  return '<label><span>' + esc(label) + '</span>' + control + '</label>';
}

function renderLegalReview() {
  if (!state.events || !state.tape) { $("legalReviewCards").textContent = waitForInputs; return; }
  const {sources,arcs} = legalEntities(state.events,state.assets,state.previousLegal,state.legalOverrides);
  const classificationSelect = (value,inherit=false) =>
    '<select data-legal-prop="classification">' + (inherit ? '<option value="">Inherit source</option>' : '<option value="">Choose…</option>') +
    LEGAL_CLASSES.map(item=>'<option value="' + esc(item) + '"' + (item===value?' selected':'') + '>' + esc(item) + '</option>').join("") + '</select>';
  const input = (name,value,placeholder="") => '<input data-legal-prop="' + name + '" value="' + esc(value) + '" placeholder="' + esc(placeholder) + '">';
  const history = item => !item.history.length ? '<p><small>No matching previous approval found.' +
    (item.hasClipConflict ? ' One or more individual clips have conflicting history; expand Individual Clip Review.' : '') + '</small></p>' :
    '<ul>' + item.history.map(row=>'<li>' + esc([row.flag,row.response,row.notes].filter(Boolean).join(' · ') || 'Historical record') +
      (row.row ? ' <small>(row ' + row.row + ')</small>' : '') + '</li>').join('') + '</ul>';
  const sourceCards = sources.map(source=>{
    const id = 'source:' + source.id, saved = state.legalOverrides.get(id) || {};
    const ignored = Boolean(saved.ignoreNonArchival);
    const sourceArcs = arcs.filter(arc=>arc.sourceId===source.id);
    const inferred = sourceArcs.map(arc=>legalClassification(arc.classification,source.source)).find(Boolean) || "";
    const generic = state.genericLegalFlags.get(source.id) || "";
    const defaultFlag = defaultLegalFlag(source,currentCutType(),generic);
    const flag = saved.flag ?? (defaultFlag.required ? "" : defaultFlag.value);
    const sourceEvents = source.events.slice().sort((a,b)=>String(a.dstIn||"").localeCompare(String(b.dstIn||""))||a.id-b.id);
    const clipCards = sourceEvents.map(event=>{
      const asset = state.assets.get(event.assetId);
      const arc = sourceArcs.find(item=>item.id===(asset.arc||event.arc||event.assetId));
      const clipId = "event:" + event.id;
      const clipSaved = state.legalOverrides.get(clipId) || state.legalOverrides.get(arc?.id) || {};
      const clipDefault = defaultLegalFlag(arc,currentCutType());
      const effectiveClass = clipSaved.classification || saved.classification || legalClassification(arc?.classification,source.source) || inferred;
      const defaultClipFlag = clipSaved.flag ?? (clipDefault.approved ? clipDefault.value : "");
      const fairUse = effectiveClass === "Fair Use Material";
      return '<details class="cost-item legal-clip" data-legal-container data-legal-id="' + esc(clipId) + '"><summary>' +
        'Num ' + esc(event.event) + ' · ' + esc(arc?.arc || event.arc || "") + ' · ' + esc(event.reel || "") + ' · ' + esc(event.dstIn + '–' + event.dstOut) + '</summary>' +
        '<details><summary>Previous legal history' + (arc?.conflict ? ' · CONFLICT' : '') + '</summary>' + history(arc || source) + '</details>' +
        '<div class="cost-fields"><label><span>Clip classification override</span>' + classificationSelect(clipSaved.classification || "",true) + '</label>' +
        '<label><span>Clip Legal Flag override</span>' + input('flag',defaultClipFlag,'Leave blank to use source Legal Flag') + '</label>' +
        (fairUse ? '<label><span>Fair Use Show Time In</span>' + input('showIn',clipSaved.showIn ?? event.dstIn) + '</label>' +
          '<label><span>Fair Use Show Time Out</span>' + input('showOut',clipSaved.showOut ?? event.dstOut) + '</label>' : '') + '</div></details>';
    }).join('');
    return '<article class="cost-item legal-source" data-legal-container data-legal-id="' + esc(id) + '"><h3>' + esc(source.source) + '</h3>' +
      '<div class="cost-fields"><label><span>Source Name</span>' + input('sourceName',saved.sourceName ?? source.source,'') + '</label>' +
      '<label><span>Source classification</span>' + classificationSelect(saved.classification || inferred) + '</label>' +
      '<label><span>Source Legal Flag' + (defaultFlag.required && !saved.flag && !ignored ? ' *' : '') + '</span>' + input('flag',flag,'Generic legal flag from Vendors List') +
      (defaultFlag.required && !saved.flag && !ignored ? '<small>' + esc(defaultFlag.message) + '</small>' : '') + '</label></div>' +
      (source.id === 'unassigned source' ? '<label class="cost-check"><input type="checkbox" data-ignore-source="true"' + (ignored ? ' checked' : '') + '> Ignore this unassigned source as non-archival</label>' : '') +
      (generic ? '<p><small>Generic Legal Flag from Vendors List, column E: ' + esc(generic) + '</small></p>' : '') +
      '<details><summary>Previous legal history' + (source.conflict || source.hasClipConflict ? ' · CONFLICT' : '') + '</summary>' + history(source) + '</details>' +
      '<details class="legal-clip-list"><summary>Individual Clip Review (' + sourceEvents.length + ' EDL clip(s))</summary>' +
      (clipCards || '<p>No individual clips available.</p>') + '</details></article>';
  }).join('');
  $("legalReviewCards").innerHTML = sourceCards || '<p>No archival sources found.</p>';
}
function currentCutType() { return $("cutType").value === "Other" ? clean($("cutTypeOther").value) : $("cutType").value; }
function updateLegalPreview() {
  if (!state.events || !state.tape) return;
  const legal = legalRows(state.events,state.assets,state.previousLegal,state.legalOverrides,currentCutType(),state.genericLegalFlags);
  $("legalPreview").innerHTML = table(legal.rows,legal.colors);
  $("generateLegal").disabled = state.busy || !legal.rows.length || !currentCutType() || legal.requiredMissing > 0;
  if (legal.requiredMissing) $("legalExportStatus").textContent = legal.requiredMissing + " Legal Flag field(s) need an entry (marked *).";
  else if (state.output && state.legalDirty) $("legalExportStatus").textContent = "Legal review changes are not yet saved. Update Legal Flags before continuing.";
  else if (!state.busy) $("legalExportStatus").textContent = "";
}
$("legalReviewCards").addEventListener("input",event=>{
  const control = event.target.closest('[data-legal-prop]');
  const id = control?.closest('[data-legal-container]')?.dataset.legalId;
  if (!control || !id) return;
  state.legalOverrides.set(id,{...(state.legalOverrides.get(id)||{}),[control.dataset.legalProp]:control.value});
  state.legalDirty = true;
  updateLegalPreview();
});
$("legalReviewCards").addEventListener("change",event=>{
  if (!event.target.matches('[data-ignore-source]')) return;
  const container = event.target.closest('[data-legal-container]');
  const id = container?.dataset.legalId;
  if (!id) return;
  state.legalOverrides.set(id,{...(state.legalOverrides.get(id)||{}),ignoreNonArchival:event.target.checked});
  state.legalDirty = true;
  refresh();
});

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
    esc(costSourceLabel(asset.vendor,asset.classification)) + ' <small>· ' + ([hasFootage && "Footage", hasStill && "Stills"].filter(Boolean).join(" and ") || "Media type pending") +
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
    '<div class="cost-actions"><button type="submit">Apply vendor rates</button></div>' +
    '<p class="cost-applied" role="status" data-applied>' +
    (state.appliedVendors.has(asset.vendorId) ? "Vendor rates applied" : "") + '</p></form></details>';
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
      asset, media:new Set(), classifications:new Set(), terms:state.settings.get(asset.vendorId) || asset.grid || {}
    });
    if (asset.media) cards.get(asset.vendorId).media.add(asset.media);
    if (asset.classification) cards.get(asset.vendorId).classifications.add(asset.classification);
  }
  state.vendorCards = cards;
  $("estimate").textContent = (state.result.missing.length ? "Provisional " : "Estimated total ") + money.format(state.result.total);
  $("vendorCards").innerHTML = [...cards.values()].sort((a,b) => a.asset.vendor.localeCompare(b.asset.vendor))
    .map(({asset,media,terms,classifications}) => {
      const reviewedTerms = state.settings.has(asset.vendorId) ? terms : noCostVendorTerms(terms,[...classifications]);
      return vendorForm(asset,media,reviewedTerms);
    }).join("") || "<p>No vendors identified yet.</p>";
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
  state.appliedVendors.delete(form.dataset.vendor);
  form.querySelector("[data-applied]").textContent = "";
  updateVendorControls(form, event.target);
});
$("vendorCards").addEventListener("submit", event => {
  event.preventDefault();
  rememberVendorCards();
  const id = event.target.dataset.vendor;
  saveVendor(event.target);
  refresh();
  state.appliedVendors.add(id);
  const updated = [...$("vendorCards").querySelectorAll("form")].find(form => form.dataset.vendor === id);
  updated?.querySelector('button[type="submit"]').focus();
  if (updated) updated.querySelector("[data-applied]").textContent = "Vendor rates applied";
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

const spot = panels[6];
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

function table(values, colors, limit = Infinity, formats = {}, sectionRows = new Set()) {
  return '<table><thead><tr>' + values[0].map(value => '<th scope="col">' + esc(value) + '</th>').join("") +
    '</tr></thead><tbody>' + values.slice(1, limit + 1).map((row, index) =>
      '<tr' + (sectionRows.has(index + 1) ? ' class="cost-total-row"' : colors?.[index + 1] ? ' class="clearance-row" style="background:' + colors[index + 1] + '"' : '') +
      '>' + row.map((value,column) => {
        const format = formats[column];
        const display = typeof value !== "number" || !format ? value :
          format.type === "CURRENCY" ? (format.pattern.endsWith("####") ? rateMoney : money).format(value) : value.toFixed(4);
        return '<td>' + esc(display).replaceAll('\n', '<br>') + '</td>';
      }).join("") + '</tr>').join("") + '</tbody></table>';
}

function hexColor(hex) {
  return Object.fromEntries(["red","green","blue"].map((name,index)=>[name,parseInt(hex.slice(1+index*2,3+index*2),16)/255]));
}

async function createLegalOutput() {
  if (!state.events || !state.tape) throw Error("Load the cleaned EDL and Archive Tracker first.");
  const cutType = currentCutType();
  if (!cutType) throw Error("Enter the cut type before generating Legal Flags.");
  const legal = legalRows(state.events,state.assets,state.previousLegal,state.legalOverrides,cutType,state.genericLegalFlags);
  if (legal.requiredMissing) throw Error(legal.requiredMissing + " Legal Flag field(s) still need an entry (marked *).");
  const columns = legal.rows[0].length;
  const finalColumn = String.fromCharCode(64 + columns);
  $("legalExportStatus").textContent = state.output ? "Updating the Legal Flags Google Sheet…" : "Creating the Legal Flags Google Sheet…";
  const token = await authorize(scopes.write);
  const title = (state.edl.name || "Episode") + " - Legal Flags";
  let id = state.output?.id, sheetId = state.output?.sheetId, outputName = state.output?.name;
  if (!id) {
    const created = await (await googleFetch(sheets + "?fields=spreadsheetId,properties(title),sheets(properties(sheetId,title))",token,{
      properties:{title}, sheets:[{properties:{title:"LEGAL FLAGS",gridProperties:{rowCount:legal.rows.length,columnCount:columns,frozenRowCount:1}}}]
    })).json();
    id = created.spreadsheetId; sheetId = created.sheets?.[0]?.properties?.sheetId; outputName = created.properties?.title || title;
    if (!id || sheetId === undefined) throw Error("Google Sheets did not return the new Legal Flags sheet.");
    state.output = {id,name:outputName,sheetId};
    $("legalSheetLink").href = "https://docs.google.com/spreadsheets/d/" + id + "/edit#gid=" + sheetId;
    $("legalSheetLink").hidden = false;
    $("generateLegal").textContent = "Retry Legal Flags Sheet Write";
  } else {
    await googleFetch(sheets + "/" + id + "/values:batchClear",token,{ranges:["'LEGAL FLAGS'!A:" + finalColumn]});
  }
  const range = "'LEGAL FLAGS'!A1:" + finalColumn + legal.rows.length;
  await googleFetch(sheets + "/" + id + "/values:batchUpdate",token,{
    valueInputOption:"RAW",data:[{range,majorDimension:"ROWS",values:legal.rows}]
  });
  const requests = [{updateSheetProperties:{properties:{sheetId,gridProperties:{frozenRowCount:1}},fields:"gridProperties.frozenRowCount"}}];
  legal.rows.slice(1).forEach((row,index)=>{
    if (!/^https?:\/\//i.test(row[7] || "")) return;
    const url = row[7].replaceAll('"','""');
    requests.push({updateCells:{range:{sheetId,startRowIndex:index+1,endRowIndex:index+2,startColumnIndex:7,endColumnIndex:8},rows:[{values:[{userEnteredValue:{formulaValue:'=HYPERLINK("' + url + '","Open Source")'}}]}],fields:"userEnteredValue"}});
  });
  requests.push({repeatCell:{range:{sheetId,startRowIndex:1,endRowIndex:Math.max(legal.rows.length,2),startColumnIndex:0,endColumnIndex:columns},
    cell:{userEnteredFormat:{backgroundColor:hexColor("#ffffff"),wrapStrategy:"WRAP"}},fields:"userEnteredFormat.backgroundColor,userEnteredFormat.wrapStrategy"}});
  requests.push({repeatCell:{range:{sheetId,startRowIndex:0,endRowIndex:1,startColumnIndex:0,endColumnIndex:columns},
    cell:{userEnteredFormat:{backgroundColor:hexColor("#202952"),textFormat:{bold:true,foregroundColor:hexColor("#ffffff")}}},fields:"userEnteredFormat"}});
  legal.colors.forEach((color,index)=>{
    if (!color) return;
    requests.push({repeatCell:{range:{sheetId,startRowIndex:index,endRowIndex:index+1,startColumnIndex:0,endColumnIndex:columns},
      cell:{userEnteredFormat:{backgroundColor:hexColor(color),wrapStrategy:"WRAP"}},fields:"userEnteredFormat.backgroundColor,userEnteredFormat.wrapStrategy"}});
  });
  requests.push(...[70,300,260,140,140,240,320,220].map((pixelSize,index)=>({
    updateDimensionProperties:{range:{sheetId,dimension:"COLUMNS",startIndex:index,endIndex:index+1},properties:{pixelSize},fields:"pixelSize"}
  })));
  await sendBatchRequests(sheets + "/" + id + ":batchUpdate",token,requests,(done,total)=>{
    $("legalExportStatus").textContent = "Writing Legal Flags formatting and source links (" + done + "/" + total + ")…";
  });
  state.output = {id,name:outputName,sheetId};
  state.legalDirty = false;
  $("legalSheetLink").href = "https://docs.google.com/spreadsheets/d/" + id + "/edit#gid=" + sheetId;
  $("legalSheetLink").hidden = false;
  $("continueCost").hidden = false;
  $("finishLegal").hidden = false;
  $("generateLegal").textContent = "Update Legal Flags Sheet";
  $("legalExportStatus").textContent = "Legal Flags created in a new Google Sheet. Your source EDL, Archive Tracker, and previous Legal Flags were not changed.";
}

$("generateLegal").addEventListener("click",()=>run(createLegalOutput,$("legalExportStatus")));
$("continueCost").addEventListener("click",()=>{
  if (state.legalDirty) { $("legalExportStatus").textContent = "Update Legal Flags before continuing so the sheet matches your review."; return; }
  showStep(4);
});
$("finishLegal").addEventListener("click",()=>{
  if (state.output) window.open("https://docs.google.com/spreadsheets/d/" + state.output.id + "/edit#gid=" + state.output.sheetId,"_blank","noopener");
  $("legalExportStatus").textContent = "Legal review complete. Your new Legal Flags Google Sheet is ready.";
});

function exportBlockers() {
  const groups = [
    {step:0,label:"Cleaned EDL",reasons:state.events ? [] : ["Select the cleaned EDL from Google Drive."]},
    {step:1,label:"Archive Tracker",reasons:state.tape ? [] : ["Connect the Archive Tracker’s Google Sheet."]},
    {step:2,label:"Legal Source Review",reasons:[]},
    {step:3,label:"Legal Flags",reasons:state.output ? [] : ["Create the Legal Flags Google Sheet before continuing to Cost Review."]},
    {step:4,label:"Vendor Review",reasons:[]},
    {step:5,label:"Unresolved Assets",reasons:[]},
    {step:6,label:"Final EDL Spot Check",reasons:[]}
  ];
  for (const issue of state.result?.missing || []) {
    if (issue.vendor) groups[4].reasons.push(issue.vendor + " · " + issue.reason);
    else if (issue.asset) {
      const asset = state.assets.get(issue.asset);
      groups[5].reasons.push((asset.arc || asset.example) + " · " + issue.reason);
    } else if (issue.row) groups[6].reasons.push("Num " + issue.row.event + " · " + issue.reason);
  }
  const count = state.result?.overlaps.filter(overlapPending).length || 0;
  if (count) groups[6].reasons.push(count === 1 ? "1 overlap remains to review." : count + " overlaps remain to review.");
  return groups.filter(group=>group.reasons.length);
}

function canExport() {
  return Boolean(state.output && state.result && !state.result.missing.length && !state.result.overlaps.some(overlapPending));
}

function updateExportButton() {
  $("exportReport").disabled = state.busy || !canExport();
  $("exportReport").title = canExport() ? "" : "Complete the items listed below before writing the cost tabs.";
}

function renderReport() {
  const blockers = exportBlockers();
  $("exportBlockers").classList.toggle("cost-export-review",Boolean(blockers.length));
  $("exportBlockers").innerHTML = blockers.map(({step,label,reasons}) => {
    const unique = [...new Set(reasons)];
    return '<div class="cost-item"><strong>' + esc(label) + '</strong><ul class="cost-warning">' +
      unique.slice(0,4).map(reason=>'<li>' + esc(reason) + '</li>').join("") +
      (unique.length > 4 ? '<li>' + (unique.length - 4) + ' more in this step</li>' : "") +
      '</ul><button type="button" data-review-step="' + step + '">Go to ' + esc(label) + '</button></div>';
  }).join("");
  if (!state.busy && !canExport()) {
    $("exportStatus").textContent = "Cost tabs are not ready to write yet. Resolve the review items listed below; the export button will enable when they are complete.";
  }
  $("reportContents").hidden = !state.result;
  const destination = state.output ? "Cost tabs will be appended to the new Legal Flags Google Sheet: " + state.output.name + "." :
    "Create Legal Flags first; Cost Tracker and Cost by Source will be appended to that same new Google Sheet.";
  const skipped = state.result?.overlaps.filter(pair=>overlapLabel(pair) === "Skipped").length || 0;
  const skipNote = skipped === 1 ? "1 skipped overlap is included in this estimate." :
    skipped ? skipped + " skipped overlaps are included in this estimate." : "";
  $("reportReview").textContent = [destination,skipNote].filter(Boolean).join(" ");
  if (state.result) {
    const [tracker,summary,vendors] = reportTabs(state.result);
    $("summaryPreview").innerHTML = table(summary.values,null,Infinity,summary.formats,summary.sectionRows);
    $("trackerPreview").innerHTML = table(tracker.values,tracker.colors,60,tracker.formats) +
      (tracker.values.length > 61 ? "<p>First 60 events. The export includes all events.</p>" : "");
    $("vendorReportPreview").hidden = vendors.values.length <= 1;
    $("vendorPreview").innerHTML = table(vendors.values,vendors.colors,Infinity,vendors.formats,vendors.sectionRows);
  }
  updateExportButton();
}

$("exportBlockers").addEventListener("click",event=>{
  const step = Number(event.target.dataset.reviewStep);
  if (state.busy || !Number.isInteger(step)) return;
  showStep(step);
});

function refresh() {
  $("reportLink").hidden = true;
  $("exportStatus").textContent = "";
  if (state.events && state.tape) {
    state.assets = prepare(state.events,state.tape,state.grid,state.corrections);
    const costCorrections = new Map(state.corrections);
    for (const asset of state.assets.values()) {
      const sourceOverride = state.legalOverrides.get("source:" + key(asset.vendor || "Unassigned source")) || {};
      const updates = {...(costCorrections.get(asset.assetId)||{})};
      if (sourceOverride.ignoreNonArchival) { asset.skip = true; updates.skip = true; }
      if (sourceOverride.sourceName && sourceOverride.sourceName !== asset.vendor) updates.vendor = sourceOverride.sourceName;
      const classification = costClassification(sourceOverride.classification);
      if (classification) updates.classification = classification;
      if (Object.keys(updates).length) costCorrections.set(asset.assetId,updates);
    }
    state.costAssets = prepare(state.events,state.tape,state.grid,costCorrections);
    state.result = calculate(state.events,state.costAssets,state.settings,state.excluded,
      Number($("sequenceFps").value),state.adjustments);
  } else {
    state.assets = new Map(); state.costAssets = new Map(); state.result = null;
  }
  drawStep();
}

function stepMessage(message) {
  $("stepStatus").textContent = message;
}

function updateNav() {
  $("backStep").disabled = state.step === 0 || state.busy;
  $("nextStep").hidden = state.step === panels.length - 1 || state.step === 3;
  $("skipStep").hidden = state.step !== 6;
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
  [null,null,renderLegalReview,updateLegalPreview,renderVendors,renderAssets,renderSpot,renderReport][state.step]?.();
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
    if (state.step === 3 && !state.output) {
      stepMessage("Create the Legal Flags Google Sheet, then choose Finish or Continue to Cost Review.");
      return;
    }
    if (state.step === 6 && state.result?.overlaps.some(overlapPending)) {
      stepMessage("Review the remaining overlaps or choose Skip to keep them in the estimate.");
      return;
    }
  }
  let changed = false;
  if (state.step === 4) {
    rememberVendorCards();
    for (const form of $("vendorCards").querySelectorAll('form[data-dirty="true"]')) {
      if (!form.reportValidity()) return;
      saveVendor(form);
      changed = true;
    }
  }
  if (state.step === 2) changed = true;
  if (state.step === 6 && skip) {
    for (const pair of state.result?.overlaps.filter(overlapPending) || []) {
      state.overlapDecisions.set(overlapKey(pair),"Skipped");
      changed = true;
    }
  }
  showStep(state.step + change,changed);
}

function showStep(step,recalculate = false) {
  state.step = Math.max(0,Math.min(step,panels.length - 1));
  stepMessage("");
  if (recalculate) refresh();
  else drawStep();
  panels[state.step].querySelector("h2").focus();
}

$("backStep").addEventListener("click",()=>navigate(-1));
$("nextStep").addEventListener("click",()=>navigate(1));
$("skipStep").addEventListener("click",()=>navigate(1,true));

async function writeCostTabs(id,result,token) {
  const workbookUrl = sheets + "/" + id;
  const fields = "sheets(properties(sheetId,title,index,sheetType,gridProperties(rowCount,columnCount)),developerMetadata(metadataKey,metadataValue))";
  const workbook = await (await googleFetch(workbookUrl + "?fields=" + encodeURIComponent(fields),token)).json();
  const {summaryId,requests} = planCostTabs(workbook.sheets || [],result);
  const destination = workbookUrl + ":batchUpdate";
  await sendBatchRequests(destination,token,requests,(done,total)=>{
    $("exportStatus").textContent = "Writing cost tabs to Google Sheets (" + done + "/" + total + ")…";
  });
  return summaryId;
}

async function sendBatchRequests(destination,token,requests,onProgress=()=>{}) {
  const encoder = new TextEncoder(), batches = [];
  let batch = [], bytes = 0;
  for (const request of requests) {
    const size = encoder.encode(JSON.stringify(request)).length + 1;
    if (batch.length && bytes + size > 1500000) {
      batches.push(batch); batch = []; bytes = 0;
    }
    batch.push(request); bytes += size;
  }
  if (batch.length) batches.push(batch);
  for (let index=0; index<batches.length; index++) {
    await googleFetch(destination,token,{requests:batches[index]});
    onProgress(index+1,batches.length);
  }
}

$("exportReport").addEventListener("click",()=>run(async()=>{
  if (!canExport()) throw Error("Create Legal Flags and complete the pending cost reviews before exporting.");
  const perSecond = state.result.rows.some(row=>row.archival && row.basis === "Per Second");
  $("exportStatus").textContent = "Preparing cost tabs for the Legal Flags Google Sheet…";
  const token = await authorize(scopes.write);
  $("exportStatus").textContent = "Appending cost tabs to the Legal Flags Google Sheet…";
  const summaryId = await writeCostTabs(state.output.id,state.result,token);
  $("reportLink").href = "https://docs.google.com/spreadsheets/d/" + state.output.id + "/edit#gid=" + summaryId;
  $("reportLink").hidden = false;
  const added = perSecond ? "Cost by Source, Cost Tracker, and Vendor Report" : "Cost by Source and Cost Tracker";
  $("exportStatus").textContent = added + " added to " + state.output.name + ". The cleaned EDL and source trackers remain unchanged.";
},$("exportStatus")));

const incoming = new URLSearchParams(location.search).get("edl");
if (incoming) $("edlLink").value = incoming;
drawStep();


