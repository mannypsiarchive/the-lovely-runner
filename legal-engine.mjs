import { clean, key, arcOf, clearance, CLASSES, COLORS } from "./cost-engine.mjs?v=1.5";

const norm = value => key(value).replace(/[^a-z0-9]/g, "");
const historyArc = value => arcOf(value) || (/^\d+$/.test(clean(value)) ? "ARC" + clean(value).padStart(4,"0") : "");
const isApproval = row => {
  const response = clean(row.response);
  if (response) return /approved|authorized|cleared/i.test(response) && !/not approved|unapproved|denied|rejected|declined|on hold/i.test(response);
  return /approved at (RC|FC)/i.test(row.flag);
};
const isDenial = row => /not approved|unapproved|denied|rejected|declined|on hold/i.test(row.response + " " + row.flag);
const ALIASES = {
  arc:["ARC", "ARC Number", "Archival ID", "Tape/ARC", "ARC #"],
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
  return values.slice(headerIndex + 1).map((row, index) => ({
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

export function legalEntities(events, assets, previous = [], overrides = new Map()) {
  const sourceMap = new Map();
  const arcMap = new Map();
  for (const event of events.filter(row => row.archival)) {
    const asset = assets.get(event.assetId);
    if (!asset || asset.skip) continue;
    const baseSource = clean(asset.vendor || event.vendor || "Unassigned source");
    const sourceId = key(baseSource);
    const sourceEdit = overrides.get("source:" + sourceId) || {};
    const source = clean(sourceEdit.sourceName || baseSource);
    const arc = asset.arc || event.arc || "";
    const id = arc || event.assetId;
    if (!sourceMap.has(sourceId)) sourceMap.set(sourceId, {id:sourceId, source, assets:new Set(), events:[], licensingStatuses:new Set()});
    const entity = sourceMap.get(sourceId);
    entity.assets.add(id);
    entity.events.push(event);
    entity.licensingStatuses.add(clean(asset.licensingStatus));
    if (!arcMap.has(id)) arcMap.set(id, {id, arc, source, sourceId, events:[], asset});
    arcMap.get(id).events.push(event);
  }
  const sourceHistory = rows => rows.filter(row => !row.arc);
  const historicFor = (arc, source) => {
    const exact = previous.filter(row => row.arc && row.arc === arc);
    if (exact.length) return exact;
    const compact = previous.filter(row => /^ARC\d+$/.test(row.arc) && arc.endsWith(row.arc) && key(row.source) === key(source));
    if (compact.length) return compact;
    return sourceHistory(previous).filter(row => key(row.source) === key(source));
  };
  const analyze = (id, arc, source) => {
    const history = historicFor(arc, source);
    const responses = [...new Set(history.map(row => [row.flag, row.response].filter(Boolean).join(" · ")).filter(Boolean))];
    const notes = [...new Set(history.map(row => row.notes).filter(Boolean))];
    const flags = [...new Set(history.map(row => row.flag).filter(Boolean))];
    const conflict = responses.length > 1 || flags.length > 1 || history.some(row=>/conflict/i.test(row.conflict)) ||
      history.some(row=>/approved|authorized|cleared/i.test(row.flag + " " + row.response) && isDenial(row));
    const prior = overrides.get(id) || {};
    return {history, priorFlag:flags.length === 1 ? flags[0] : "", conflict, responses, notes,
      flag:prior.flag ?? (flags.length === 1 ? flags[0] : ""), classification:prior.classification ??
        (flags.length === 1 ? clearance(flags[0]) : "")};
  };
  const sources = [...sourceMap.values()].sort((a,b) => a.source.localeCompare(b.source)).map(source => ({
    ...source, assets:[...source.assets], ...analyze("source:" + source.id, "", source.source)
  }));
  const arcs = [...arcMap.values()].sort((a,b) => a.source.localeCompare(b.source) || a.arc.localeCompare(b.arc)).map(item => {
    const review = analyze(item.id,item.arc,item.source);
    return {...item,...review,classification:item.asset.classification || review.classification || ""};
  });
  return {sources, arcs};
}

export function legalRows(events, assets, previous, overrides, cutType) {
  const {sources, arcs} = legalEntities(events, assets, previous, overrides);
  const rows = [["Source", "ARC", "Classification", "Legal Flag", "Cut Type", "Fair Use Show In", "Fair Use Show Out", "Previous Approval / Response", "Historical Conflict", "Historical Legal Notes"]];
  const colors = [null];
  let requiredMissing = 0;
  for (const source of sources) {
    const override = overrides.get("source:" + source.id) || {};
    const classification = override.classification || "";
    const defaultFlag = defaultLegalFlag(source,cutType);
    const flag = override.flag ?? (defaultFlag.required ? "" : defaultFlag.value || source.flag || "");
    const fairUse = classification === "Fair Use" || /^(fu|fair use)$/i.test(flag);
    rows.push([source.source,"",classification,flag,cutType || "",
      fairUse ? [...new Set(source.events.map(row=>row.dstIn).filter(Boolean))].join(", ") : "",
      fairUse ? [...new Set(source.events.map(row=>row.dstOut).filter(Boolean))].join(", ") : "",
      [...new Set(source.responses)].join(" | "),source.conflict ? "CONFLICT" : "",[...new Set(source.notes)].join(" | ")]);
    colors.push(COLORS[CLASSES.indexOf(classification)] || "#ffffff");
  }
  for (const arc of arcs) {
    const override = overrides.get(arc.id) || {};
    const sourceOverride = overrides.get("source:" + arc.sourceId) || {};
    const classification = override.classification || sourceOverride.classification || arc.classification || "";
    const defaultFlag = defaultLegalFlag(arc,cutType);
    const flag = override.flag ?? (sourceOverride.flag || defaultFlag.value || arc.flag || "");
    const uses = arc.events;
    const fairUse = classification === "Fair Use" || /^(fu|fair use)$/i.test(flag);
    const inTC = fairUse ? (override.showIn ?? [...new Set(uses.map(row=>row.dstIn).filter(Boolean))].join(", ")) : "";
    const outTC = fairUse ? (override.showOut ?? [...new Set(uses.map(row=>row.dstOut).filter(Boolean))].join(", ")) : "";
    rows.push([arc.source, arc.arc, classification, flag, cutType || "", inTC, outTC,
      [...new Set(arc.responses)].join(" | "), arc.conflict ? "CONFLICT" : "", [...new Set(arc.notes)].join(" | ")]);
    if (defaultFlag.required && !override.flag && !sourceOverride.flag) requiredMissing++;
    colors.push(COLORS[CLASSES.indexOf(classification)] || "#ffffff");
  }
  return {rows, colors, sources, arcs, requiredMissing};
}

function stageCode(value) {
  const stage = norm(value);
  if (stage === "rc" || stage.includes("roughcut")) return "RC";
  if (stage === "fc" || stage.includes("finecut")) return "FC";
  return "";
}

export function defaultLegalFlag(item,currentCut) {
  if (stageCode(currentCut) !== "RC") {
    if (item.conflict) return {value:"* REQUIRED - resolve conflicting Legal responses",required:true,
      message:"* Required: historical Legal responses conflict. Resolve before export."};
    const approval = item.history.find(isApproval);
    if (approval) {
      const embedded = (approval.response + " " + approval.flag).match(/approved\s+at\s+(RC|FC)/i)?.[1]?.toUpperCase();
      const code = stageCode(approval.cutType) || embedded || stageCode(currentCut) || "FC";
      return {value:"Approved at " + code,required:false};
    }
  }
  const statuses = item.licensingStatuses ? [...item.licensingStatuses].filter(Boolean) : [];
  const status = clean(item.asset?.licensingStatus || (statuses.length === 1 ? statuses[0] : ""));
  if (status) return {value:/^E\b/i.test(status) ? status.replace(/^e/i,"E") : "E - " + status,required:false};
  return {value:"* REQUIRED - enter Legal Flag",required:true,
    message:"* Required: Licensing Status is blank in the Tape Log."};
}

export const legalHeader = ["Source", "ARC", "Classification", "Legal Flag", "Cut Type", "Fair Use Show In", "Fair Use Show Out", "Previous Approval / Response", "Historical Conflict", "Historical Legal Notes"];
