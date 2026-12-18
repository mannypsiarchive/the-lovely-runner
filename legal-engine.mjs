import { clean, key, arcOf, clearance, CLASSES, COLORS } from "./cost-engine.mjs?v=1.7";

export const LEGAL_CLASSES = [
  "A+E Materials Release",
  "Public Domain Material",
  "Fair Use Material",
  "Third Party Agreement"
];

const norm = value => key(value).replace(/[^a-z0-9]/g, "");
const historyArc = value => arcOf(value) || (/^\d+$/.test(clean(value)) ? "ARC" + clean(value).padStart(4,"0") : "");
const isApproval = row => {
  const response = clean(row.response);
  if (response) return /approved|authorized|cleared/i.test(response) && !/not approved|unapproved|denied|rejected|declined|on hold/i.test(response);
  return /approved at (RC|FC)/i.test(row.flag);
};
const isDenial = row => /not approved|unapproved|denied|rejected|declined|on hold/i.test(row.response + " " + row.flag);
const ALIASES = {
  arc:["ARC", "ARC Number", "Archival ID", "Tape/ARC", "ARC #", "ARC ID"],
  source:["Source", "Source Name", "Vendor", "Vendor/Source", "Vendor/Source Name", "Licensor", "Licensor Name", "Rights Holder"],
  flag:["Legal Flag", "Legal Flags", "Flag", "Legal Status", "Approval", "Clearance", "Classification", "Type"],
  response:["Legal Response", "Legal Review", "PR&C Response", "PR&C Legal Response", "PRC Response", "Decision", "Response", "Approval/Response", "Status", "Approval Status", "Previous Approval / Response"],
  notes:["Legal Notes", "Notes", "Historical Notes", "Comments", "PR&C Notes", "Historical Legal Notes"],
  showIn:["Show In", "Show TC In", "Program In", "Show Time In", "FU Show Time In", "Record In"],
  showOut:["Show Out", "Show TC Out", "Program Out", "Show Time Out", "FU Show Time Out", "Record Out"],
  cutType:["Cut Type", "Cut", "Version"],
  conflict:["Historical Conflict", "Conflicting Response"]
};

export function readPreviousLegal(values) {
  const headerIndex = values.findIndex(row =>
    row.some(cell => ALIASES.arc.some(alias => norm(alias) === norm(cell))) ||
    row.some(cell => ALIASES.source.some(alias => norm(alias) === norm(cell)))
  );
  if (headerIndex < 0) throw Error("Previous Legal Flags needs a Source or ARC column header.");
  const headers = values[headerIndex];
  const columns = Object.fromEntries(Object.entries(ALIASES).map(([name, aliases]) =>
    [name, headers.findIndex(cell => aliases.some(alias => norm(alias) === norm(cell)))]));
  return values.slice(headerIndex + 1).map((row,index) => ({
    row:headerIndex + index + 2,
    arc:historyArc(columns.arc >= 0 ? row[columns.arc] : ""),
    source:clean(columns.source >= 0 ? row[columns.source] : ""),
    flag:clean(columns.flag >= 0 ? row[columns.flag] : ""),
    response:clean(columns.response >= 0 ? row[columns.response] : ""),
    notes:clean(columns.notes >= 0 ? row[columns.notes] : ""),
    showIn:clean(columns.showIn >= 0 ? row[columns.showIn] : ""),
    showOut:clean(columns.showOut >= 0 ? row[columns.showOut] : ""),
    cutType:clean(columns.cutType >= 0 ? row[columns.cutType] : ""),
    conflict:clean(columns.conflict >= 0 ? row[columns.conflict] : "")
  })).filter(row => row.arc || row.source);
}

// The Vendors List's Generic Legal Flag is fixed in column E; vendor/source names are in column A.
export function readGenericLegalFlags(values) {
  const isNameHeader = value => ["vendor","vendorname","vendorsource","vendorsourcename","source","sourcename"].includes(norm(value));
  const headerIndex = values.findIndex(row =>
    row.some(isNameHeader) && /generic.*legal.*flag/i.test(clean(row[4]))
  );
  const start = headerIndex >= 0 ? headerIndex + 1 : 0;
  const sourceColumn = headerIndex >= 0 ? values[headerIndex].findIndex(isNameHeader) : 0;
  const flags = new Map();
  for (const row of values.slice(start)) {
    const source = clean(row[sourceColumn]), flag = clean(row[4]);
    if (source && flag && !isNameHeader(source)) flags.set(key(source),flag);
  }
  return flags;
}

export function legalClassification(value, sourceName = "") {
  const normalized = norm(value);
  if (/publicdomain/.test(normalized)) return LEGAL_CLASSES[1];
  if (/fairuse/.test(normalized)) return LEGAL_CLASSES[2];
  if (/aematerialsrelease/.test(normalized) || /a\+e\s+media\s+resources/i.test(sourceName)) return LEGAL_CLASSES[0];
  if (/thirdpartyagreement|licensablearchival|licensed|^e$/.test(normalized)) return LEGAL_CLASSES[3];
  return "";
}

export function costClassification(value) {
  if (value === LEGAL_CLASSES[1]) return CLASSES[1];
  if (value === LEGAL_CLASSES[2]) return CLASSES[2];
  if (value === LEGAL_CLASSES[0] || value === LEGAL_CLASSES[3]) return CLASSES[0];
  return "";
}

export function formatLegalSourceName(name, classification) {
  const source = clean(name).replace(/^(?:Fair Use|Public Domain)\s*-\s*/i, "");
  if (classification === LEGAL_CLASSES[1]) return "Public Domain - " + source;
  if (classification === LEGAL_CLASSES[2]) return "Fair Use - " + source;
  return source;
}

export function legalEntities(events, assets, previous = [], overrides = new Map()) {
  const sourceMap = new Map(), arcMap = new Map();
  for (const event of events.filter(row => row.archival)) {
    const asset = assets.get(event.assetId);
    const baseSource = clean(asset?.vendor || event.vendor || "Unassigned source");
    const sourceOverride = overrides.get("source:" + key(baseSource)) || {};
    if (!asset || (asset.skip && !sourceOverride.ignoreNonArchival)) continue;
    const sourceId = key(baseSource);
    const source = clean(sourceOverride.sourceName || baseSource);
    const arc = asset.arc || event.arc || "";
    const id = arc || event.assetId;
    if (!sourceMap.has(sourceId)) sourceMap.set(sourceId,{id:sourceId,source,assets:new Set(),events:[],licensingStatuses:new Set()});
    const sourceEntity = sourceMap.get(sourceId);
    sourceEntity.assets.add(id);
    sourceEntity.events.push(event);
    sourceEntity.licensingStatuses.add(clean(asset.licensingStatus));
    if (!arcMap.has(id)) arcMap.set(id,{id,arc,source,sourceId,events:[],asset});
    arcMap.get(id).events.push(event);
  }
  const sourceHistory = rows => rows.filter(row => !row.arc);
  const historicFor = (arc,source) => {
    const exact = previous.filter(row => row.arc && row.arc === arc);
    if (exact.length) return exact;
    const compact = previous.filter(row => /^ARC\d+$/.test(row.arc) && arc.endsWith(row.arc) && key(row.source) === key(source));
    if (compact.length) return compact;
    return sourceHistory(previous).filter(row => key(row.source) === key(source));
  };
  const analyze = (id,arc,source) => {
    const history = historicFor(arc,source);
    const responses = [...new Set(history.map(row => [row.flag,row.response].filter(Boolean).join(" · ")).filter(Boolean))];
    const notes = [...new Set(history.map(row => row.notes).filter(Boolean))];
    const flags = [...new Set(history.map(row => row.flag).filter(Boolean))];
    const conflict = responses.length > 1 || flags.length > 1 || history.some(row => /conflict/i.test(row.conflict)) ||
      history.some(row => /approved|authorized|cleared/i.test(row.flag + " " + row.response) && isDenial(row));
    const prior = overrides.get(id) || {};
    return {history,priorFlag:flags.length === 1 ? flags[0] : "",conflict,responses,notes,
      flag:prior.flag ?? (flags.length === 1 ? flags[0] : ""),
      classification:prior.classification ?? (flags.length === 1 ? clearance(flags[0]) : "")};
  };
  const sources = [...sourceMap.values()].sort((a,b) => a.source.localeCompare(b.source)).map(source => ({
    ...source,assets:[...source.assets],...analyze("source:" + source.id,"",source.source)
  }));
  const arcs = [...arcMap.values()].sort((a,b) => a.source.localeCompare(b.source) || a.arc.localeCompare(b.arc)).map(item => {
    const review = analyze(item.id,item.arc,item.source);
    return {...item,...review,classification:item.asset.classification || review.classification || ""};
  });
  for (const source of sources) source.hasClipConflict = arcs.some(arc=>arc.sourceId===source.id && arc.conflict);
  return {sources,arcs};
}

function stageCode(value) {
  const stage = norm(value);
  if (stage === "rc" || stage.includes("roughcut")) return "RC";
  if (stage === "fc" || stage.includes("finecut")) return "FC";
  return "";
}

export function defaultLegalFlag(item,currentCut,genericFlag = "") {
  if (stageCode(currentCut) !== "RC") {
    if (item.conflict || item.hasClipConflict) return {value:"* REQUIRED - resolve conflicting Legal responses",required:true,
      message:"* Required: historical Legal responses conflict. Resolve before export."};
  }
  if (clean(genericFlag)) return {value:clean(genericFlag),required:false};
  if (stageCode(currentCut) !== "RC") {
    const approval = (item.history || []).find(isApproval);
    if (approval) {
      const embedded = (approval.response + " " + approval.flag).match(/approved\s+at\s+(RC|FC)/i)?.[1]?.toUpperCase();
      const code = stageCode(approval.cutType) || embedded || stageCode(currentCut) || "FC";
      return {value:"Approved at " + code,required:false,approved:true};
    }
  }
  const statuses = item.licensingStatuses ? [...item.licensingStatuses].filter(Boolean) : [];
  const status = clean(item.asset?.licensingStatus || (statuses.length === 1 ? statuses[0] : ""));
  if (status) return {value:/^E\b/i.test(status) ? status.replace(/^e/i,"E") : "E - " + status,required:false};
  return {value:"* REQUIRED - enter Legal Flag",required:true,message:"* Required: no Generic Legal Flag or Licensing Status is available."};
}

function timeValue(value) {
  const match = clean(value).match(/^(\d+):([0-5]\d):([0-5]\d)[;:](\d+)$/);
  return match ? (((Number(match[1])*60+Number(match[2]))*60+Number(match[3]))*100+Number(match[4])) : Infinity;
}

export function legalRows(events,assets,previous,overrides,cutType,genericFlags = new Map()) {
  const {sources,arcs} = legalEntities(events,assets,previous,overrides);
  const sourceById = new Map(sources.map(source=>[source.id,source]));
  const arcByEvent = new Map(arcs.flatMap(arc=>arc.events.map(event=>[event.id,arc])));
  const sourceClassDefaults = new Map(sources.map(source=>[
    source.id, legalClassification(arcs.find(arc=>arc.sourceId===source.id)?.classification,source.source)
  ]));
  const outputEvents = events.filter(event=>event.archival && !assets.get(event.assetId)?.skip)
    .sort((a,b)=>timeValue(a.dstIn)-timeValue(b.dstIn) || a.id-b.id);
  const rows = [["Num","File Name","Source","Time In","Time Out","Legal Flag","Legal Flag Response","Source Link"]];
  const colors = [null];
  const requiredSources = new Set();
  for (const event of outputEvents) {
    const asset = assets.get(event.assetId);
    const baseSource = clean(asset.vendor || event.vendor || "Unassigned source");
    const sourceId = key(baseSource);
    const source = sourceById.get(sourceId);
    const sourceOverride = overrides.get("source:" + sourceId) || {};
    const reviewedSourceName = clean(sourceOverride.sourceName || source?.source || baseSource);
    const generic = genericFlags.get(sourceId) || "";
    const sourceDefault = defaultLegalFlag(source || {},cutType,generic);
    const sourceFlag = sourceOverride.flag ?? (sourceDefault.required ? "" : sourceDefault.value);
    if (sourceDefault.required && !sourceOverride.flag) requiredSources.add(sourceId);
    const arc = arcByEvent.get(event.id);
    const arcOverride = {...(overrides.get(arc?.id || asset.arc || event.assetId) || {}),
      ...(overrides.get("event:" + event.id) || {})};
    const inferred = legalClassification(asset.classification,reviewedSourceName);
    const sourceClass = sourceOverride.classification || sourceClassDefaults.get(sourceId) || inferred;
    const classification = arcOverride.classification || sourceClass;
    const clipDefault = arc ? defaultLegalFlag(arc,cutType) : sourceDefault;
    const flag = arcOverride.flag ?? (clipDefault.approved ? clipDefault.value : sourceFlag || clipDefault.value);
    const history = arc?.history || source?.history || [];
    const priorResponse = stageCode(cutType) === "RC" ? "" : [...new Set(history.flatMap(row=>[row.flag,row.response,row.notes]).filter(Boolean))].join(" | ");
    const showIn = arcOverride.showIn ?? event.dstIn;
    const showOut = arcOverride.showOut ?? event.dstOut;
    const outputSourceName = formatLegalSourceName(reviewedSourceName,classification);
    rows.push([event.event,event.reel,outputSourceName,showIn,showOut,flag,priorResponse,asset.sourceLink || ""]);
    const colorClass = classification === LEGAL_CLASSES[1] ? CLASSES[1] : classification === LEGAL_CLASSES[2] ? CLASSES[2] :
      classification === LEGAL_CLASSES[0] || classification === LEGAL_CLASSES[3] ? CLASSES[0] : "";
    colors.push(COLORS[CLASSES.indexOf(colorClass)] || "#ffffff");
  }
  return {rows,colors,sources,arcs,requiredMissing:requiredSources.size};
}

export const legalHeader = ["Num","File Name","Source","Time In","Time Out","Legal Flag","Legal Flag Response","Source Link"];
