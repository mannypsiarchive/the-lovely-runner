export const RATE_TYPES = ["Per Second", "Per Asset", "Flat Fee", "Custom Cost", "No Cost"];
export const CLASSES = ["Licensable Archival", "Public Domain", "Fair Use"];
export const COLORS = ["#cfe8ff", "#d9ead3", "#fce1c5"];
export const clean = value => String(value ?? "").trim();
export const key = value => clean(value).toLowerCase().replace(/\s+/g, " ");
const headerKey = value => key(value).replace(/[^a-z0-9]/g, "");
export const arcOf = value => clean(value).match(/^(?:[A-Z0-9]{2,8})?ARC\d+(?=\b|_)/i)?.[0].toUpperCase() || "";
const filenameKey = value => key(value).split(/[/\\]/).pop();
const groups = (rows, by) => {
  const result = new Map();
  for (const row of rows) {
    const id = by(row);
    if (!result.has(id)) result.set(id, []);
    result.get(id).push(row);
  }
  return result;
};

export function number(value) {
  const text = clean(value);
  if (!/^\$?\s*(?:\d+|\d{1,3}(?:,\d{3})+|\.\d+)(?:\.\d+)?$/.test(text)) return null;
  const amount = Number(text.replace(/[$,]/g, ""));
  return Number.isFinite(amount) && amount >= 0 ? amount : null;
}

function records(values, aliases, required, label) {
  const headers = values.findIndex(row => required.every(name =>
    row.some(cell => aliases[name].some(alias => headerKey(alias) === headerKey(cell)))));
  if (headers < 0) throw Error(label + " is missing recognized " + required.join(", ") + " headers.");
  const columns = Object.fromEntries(Object.entries(aliases).map(([name, names]) => [
    name, names.map(alias => values[headers].findIndex(cell => headerKey(cell) === headerKey(alias))).filter(i => i >= 0)
  ]));
  return values.slice(headers + 1).map((row, index) => ({
    sheetRow: headers + index + 2,
    ...Object.fromEntries(Object.entries(columns).map(([name, indices]) => [
      name, indices.map(i => clean(row[i])).find(Boolean) || ""
    ]))
  }));
}

export function readEdl(values) {
  const rows = records(values, {
    event: ["Num", "Event", "Event Number", "Event #"],
    reel: ["Reel", "File Name", "Clip Name"],
    category: ["Type", "Category", "Classification"],
    vendor: ["Source", "Vendor"],
    track: ["Tracks", "Track"],
    srcIn: ["Src In", "Source In"], srcOut: ["Src Out", "Source Out"],
    dstIn: ["Dst In", "Prog In", "Time In", "Record In", "Destination In"],
    dstOut: ["Dst Out", "Prog Out", "Time Out", "Record Out", "Destination Out"],
    duration: ["Src Dur", "Src Duration", "Source Duration", "Duration"],
    arcColumn: ["ARC Number", "ARC", "Archival ID"]
  }, ["reel", "track", "srcIn", "srcOut", "dstIn", "dstOut"], "The cleaned EDL");
  const events = rows.filter(row => row.reel && (row.event || row.track || row.dstIn)).map(row => {
    const arc = arcOf(row.arcColumn) || arcOf(row.reel);
    const category = key(row.category || (/^(production shot footage|effect|graphics|ai generated material|texted element|other)$/i.test(row.vendor) ? row.vendor : ""));
    row.category ||= category ? row.vendor : "";
    return {
      ...row, arc, id: row.sheetRow,
      assetId: arc || key(row.reel),
      archival: Boolean(arc) || /archiv|fair use|public domain|materials release|third.party/.test(category)
        || !category
    };
  });
  if (!events.length) throw Error("The cleaned EDL has headers but no events.");
  return events;
}

export function clearance(value) {
  const type = headerKey(value);
  if (/^pd$|publicdomain/.test(type)) return CLASSES[1];
  if (/^fu$|fairuse/.test(type)) return CLASSES[2];
  if (["e", "c", "tp", "tpa", "mr", "thirdparty", "thirdpartyagreement", "materialsrelease",
    "licensablearchival", "licensed", "editorial", "creative", "commercial"].includes(type)) return CLASSES[0];
  return "";
}

export function readTape(values, formulaValues = []) {
  const rows = records(values, {
    arc: ["ARC Number", "ARC", "Archival ID"],
    finalName: ["Final File Name", "Renamed File Name", "File Name"],
    original: ["Original Source Filename", "Original File Name", "Source File Name"],
    vendor: ["Vendor/Source", "Vendor Name", "Vendor", "Source"], code: ["Vendor Code"],
    media: ["STILL(S)/FTG(F)", "Still/Footage", "Media Type", "Still or Footage"],
    classification: ["Archival Class", "Clearance Classification", "Clearance"],
    licensingStatus: ["Licensing Status", "License Status", "Licensing", "Rights Status"],
    custom: ["Custom Cost", "Asset Cost", "Individual Cost", "Pond5 Cost"]
  }, ["finalName", "vendor"], "The Tape Log");
  return groups(rows.map(row => ({
    ...row, arc: arcOf(row.arc) || arcOf(row.finalName),
    sourceLink: tapeSourceLink(formulaValues[row.sheetRow - 1]?.[14] || values[row.sheetRow - 1]?.[14]),
    media: /^(f|ftg|video|footage|audio)$/i.test(row.media) ? "Footage" :
      /^(s|still|stills|photo|image)$/i.test(row.media) ? "Still" : "",
    classification: clearance(row.classification),
    licensingStatus: row.licensingStatus,
    custom: number(row.custom)
  })).filter(row => row.arc), row => row.arc);
}

function tapeSourceLink(value) {
  const text = clean(value);
  const hyperlink = text.match(/^\s*=HYPERLINK\(\s*"((?:[^"]|"")+)"/i);
  const link = hyperlink ? hyperlink[1].replaceAll('""','"') : text;
  return /^https?:\/\//i.test(link) ? link : "";
}

export function rateType(value) {
  return ({
    persecond: "Per Second", persec: "Per Second", perasset: "Per Asset", flatfee: "Flat Fee",
    custom: "Custom Cost", customcost: "Custom Cost", nocost: "No Cost", gratis: "No Cost", free: "No Cost"
  })[headerKey(value)] || "";
}

const vendorAliases = {
  name: ["Vendor Name", "Vendor", "Vendor/Source", "Source"],
  code: ["Vendor Code", "Code"],
  notes: ["Vendor Rate Information", "Pricing Notes", "Rate Notes"],
  footageType: ["Footage Rate Type", "Footage Fee Basis"],
  footageRate: ["Footage Archival Rate", "Footage Rate", "Footage Fee"],
  stillType: ["Still Rate Type", "Still Fee Basis"],
  stillRate: ["Still Archival Rate", "Still Rate", "Still Fee"],
  minimum: ["Footage Order Minimum Seconds", "Footage Order Minimum", "Minimum Seconds", "Minimum Amount"],
  minimumCost: ["Footage Order Minimum Dollars", "Minimum License Fee", "Minimum Cost", "Minimum Dollars", "Vendor Minimum Dollars"],
  mastering: ["Mastering Fee", "Flat Mastering Fee"],
  repeat: ["Repeat Usage Billing", "Repeat Billing"]
};

export function readVendors(values) {
  return records(values, vendorAliases, ["name"], "Vendor Info and Rates").filter(row => row.name).map(row => {
    const free = /^(gratis|no cost|free)$/i.test(row.notes);
    return {
      ...row,
      footageType: rateType(row.footageType) || (free ? "No Cost" : ""),
      stillType: rateType(row.stillType) || (free ? "No Cost" : ""),
      footageRate: number(row.footageRate), stillRate: number(row.stillRate),
      minimum: number(row.minimum.replace(/\s+seconds?$/i, "")),
      minimumCost: number(row.minimumCost), mastering: number(row.mastering),
      repeat: /^(yes|every|count every usage|true)$/i.test(row.repeat)
    };
  });
}

export function readTrackerVendors(values) {
  const header = values.findIndex(row => vendorAliases.name.some(alias => headerKey(row[0]) === headerKey(alias)));
  if (header < 0) throw Error("Vendor Info and Rates needs a Vendor header in column A.");
  const columns = [0, 1, 13, 14, 15, 16, 17];
  const labels = ["name", "code", "notes", "footageType", "footageRate", "stillType", "stillRate"].map(name => vendorAliases[name][0]);
  for (const name of ["minimum", "minimumCost", "mastering", "repeat"]) {
    const captions = vendorAliases[name].map(headerKey);
    const index = values[header].findIndex((cell, i) => !columns.includes(i) &&
      captions.includes(headerKey(clean(cell).replaceAll("$", " dollars "))));
    if (index < 0) continue;
    columns.push(index);
    labels.push(vendorAliases[name][0]);
  }
  return readVendors([labels, ...values.slice(header + 1).map(row => columns.map(i => row[i]))]);
}

export function mediaPricing(vendor, media) {
  const still = media === "Still";
  const type = vendor[still ? "stillType" : "footageType"] || "";
  const rate = number(vendor[still ? "stillRate" : "footageRate"]);
  const footageRate = number(vendor.footageRate);
  if (still && vendor.footageType === "Flat Fee" && footageRate !== null &&
      ((!type && (rate === null || rate === 0)) || (type === "Flat Fee" && rate === null))) {
    return {type:"Flat Fee", rate:footageRate, inherited:true};
  }
  return {type, rate:type === "No Cost" ? 0 : rate};
}

const tcPattern = /^(\d{2}):([0-5]\d):([0-5]\d)([:;])(\d{2})$/;
export function fpsFrom(values) {
  const max = values.reduce((highest, value) => {
    const match = tcPattern.exec(value);
    const frame = Number(match?.[5]);
    return match && frame < 60 ? Math.max(highest, frame, match[4] === ";" ? 24 : 0) : highest;
  }, 0);
  return [24, 30, 60].find(fps => max < fps);
}

export function frames(timecode, fps) {
  const parts = tcPattern.exec(timecode);
  if (!parts || Number(parts[5]) >= fps) return null;
  const [, h, m, s, separator, f] = parts;
  const minutes = Number(h) * 60 + Number(m);
  const nominal = (minutes * 60 + Number(s)) * fps + Number(f);
  if (separator === ":") return nominal;
  if (fps === 24) return null;
  const dropped = fps / 15;
  if (Number(s) === 0 && minutes % 10 && Number(f) < dropped) return null;
  return nominal - dropped * (minutes - Math.floor(minutes / 10));
}

function tapeValue(rows, prop, normalize = key) {
  const values = new Map(rows.map(row => row[prop]).filter(value => value != null && value !== "")
    .map(value => [normalize(value), value]));
  return values.size > 1 ? "" : values.values().next().value ?? "";
}

const hasTapeDetails = row => row.vendor || row.original || row.media || row.classification || row.licensingStatus;

export function resolveArc(input, current, tape, vendor) {
  const value = clean(input).toUpperCase();
  if (/^[A-Z0-9]+ARC\d+$/.test(value)) return value;
  const digits = value.match(/^(?:ARC)?(\d+)$/)?.[1];
  if (!digits) return "";
  const suffix = "ARC" + digits.padStart(4, "0");
  const prefix = current.match(/^(.*?)ARC\d+$/)?.[1] || "";
  const sameShow = prefix + suffix;
  if (prefix && tape.get(sameShow)?.some(hasTapeDetails)) return sameShow;
  const candidates = [...tape].filter(([arc, rows]) => arc.endsWith(suffix) && rows.some(hasTapeDetails));
  const vendorMatches = candidates.filter(([, rows]) => rows.some(row => key(row.vendor) === key(vendor) || key(row.code) === key(vendor)));
  if (vendorMatches.length === 1) return vendorMatches[0][0];
  if (!prefix && candidates.length === 1) return candidates[0][0];
  return sameShow;
}

function fromReel(reel, arc) {
  if (!arc) return {};
  const [, ...parts] = reel.split("_");
  if (key(parts[0]) === "hires") parts.shift();
  parts.shift();
  const classification = clearance(parts[0]);
  if (classification) parts.shift();
  return {media:({s:"Still", f:"Footage"})[key(parts[0])] || "", classification};
}

export function prepare(events, tape, grid, corrections) {
  const vendors = groups(grid, row => key(row.name));
  const codes = groups(grid.filter(row => row.code), row => key(row.code));
  const assets = new Map();
  for (const [assetId, uses] of groups(events.filter(row => row.archival), row => row.assetId)) {
    const correction = corrections.get(assetId) || {};
    const arc = correction.arc ?? uses[0].arc;
    const matches = (tape.get(arc) || []).filter(hasTapeDetails);
    const reel = fromReel(uses[0].reel, uses[0].arc);
    const tapeCode = tapeValue(matches, "code");
    const source = correction.vendor ?? (tapeValue(matches, "vendor") ||
      (tapeCode && codes.get(key(tapeCode))?.[0]?.name) || uses[0].vendor || "");
    const candidates = vendors.get(key(source)) || codes.get(key(source)) || [];
    const vendor = candidates[0]?.name || source;
    assets.set(assetId, {
      assetId, arc, vendor, vendorId: key(vendor), grid: candidates[0],
      media: correction.media ?? (tapeValue(matches, "media") || reel.media || ""),
      classification: correction.classification ?? (tapeValue(matches, "classification") ||
        clearance(uses[0].category) || reel.classification || ""),
      licensingStatus: tapeValue(matches,"licensingStatus"),
      original: correction.original ?? tapeValue(matches, "original", filenameKey),
      custom: correction.custom ?? tapeValue(matches, "custom", value => value),
      customConflict: correction.custom === undefined && new Set(matches.map(row => row.custom).filter(value => value !== null)).size > 1,
      fps: correction.fps || "",
      fallback: correction.fallback || false, matched: matches.length > 0,
      manual: correction.manual || false, skip: correction.skip || false,
      example: uses[0].reel, count: uses.length
    });
  }
  return assets;
}

function applySourceUnion(rows) {
  let end = -Infinity;
  for (const row of [...rows].sort((a, b) => a.start - b.start || a.order - b.order)) {
    const left = row.start > end + 2 ? row.start : end;
    row.billFrames = Math.max(0, row.end - left);
    end = Math.max(end, row.end);
  }
}

function editorialPassages(rows) {
  const passages = [];
  let active = [];
  for (const row of rows) {
    active = active.filter(previous => previous.to + 1 >= row.from);
    const joined = new Set(active.filter(previous => previous.to > row.from ||
      (row.start >= previous.start && row.start >= previous.end - 2 && row.start <= previous.end + 2))
      .map(previous => previous.passage));
    const passage = joined.values().next().value || new Set();
    if (!joined.size) passages.push(passage);
    for (const other of joined) {
      if (other === passage) continue;
      for (const previous of other) {
        previous.passage = passage;
        passage.add(previous);
      }
      other.clear();
    }
    row.passage = passage;
    passage.add(row);
    active.push(row);
  }
  return passages;
}

export function calculate(events, assets, settings, excluded, sequenceOverride, adjustments = new Map()) {
  const missing = [];
  const notes = [];
  const overlaps = [];
  const sequenceFps = sequenceOverride || fpsFrom(events.flatMap(row => [row.dstIn, row.dstOut]));
  const included = events.filter(row => !excluded.has(row.id));
  const assetUses = groups(events.filter(row => row.archival), row => assets.get(row.assetId)?.arc || row.assetId);
  const assetFps = new Map([...assetUses].map(([id, uses]) => [
    id, Number(uses.map(row => assets.get(row.assetId)?.fps).find(Boolean)) ||
      fpsFrom(uses.flatMap(row => [row.srcIn, row.srcOut, adjustments.get(row.id)?.srcIn, adjustments.get(row.id)?.srcOut]))
  ]));
  const rows = included.map(event => {
    const asset = event.archival ? assets.get(event.assetId) : null;
    const archival = Boolean(asset && !asset.skip);
    return {
      ...event, asset, archival, cost: 0, billFrames: 0, seconds: 0,
      from: frames(event.dstIn, sequenceFps), to: frames(event.dstOut, sequenceFps),
      fps: archival ? assetFps.get(asset.arc || event.assetId) : null,
      basis: archival ? "" : asset?.skip ? "Reviewed as non-archival" : event.category || "Non-archival"
    };
  }).sort((a, b) => (a.from ?? Infinity) - (b.from ?? Infinity) || a.id - b.id);
  rows.forEach((row, order) => { row.order = order; });

  const archivalRows = rows.filter(row => row.archival);
  const assetIssues = (asset, reason) => missing.push({asset: asset.assetId, reason});
  const vendorIssues = (vendor, reason) => missing.push({vendor, reason});
  const activeAssets = new Set(archivalRows.map(row => row.asset));
  for (const asset of activeAssets) {
    if (!asset.arc && !asset.manual) assetIssues(asset, "Identify this archival entry or confirm it is non-archival.");
    else if (!asset.matched && !asset.manual) assetIssues(asset, "ARC missing from the Tape Log.");
    if (!asset.vendorId) assetIssues(asset, "Choose a vendor.");
    if (!asset.classification) assetIssues(asset, "Choose a clearance classification.");
    if (!asset.media) assetIssues(asset, "Choose still or footage.");
  }
  const validDestination = row => row.from !== null && row.to !== null && row.to > row.from;
  const video = archivalRows.filter(row => /(?:^|[^A-Z])V(?:\d|[^A-Z]|$)|^VA/i.test(row.track)
    && validDestination(row));
  let active = [];
  for (const row of video) {
    active = active.filter(previous => previous.to > row.from);
    for (const previous of active) {
      overlaps.push({first: previous, second: row, start: row.dstIn,
        end: previous.to <= row.to ? previous.dstOut : row.dstOut});
    }
    active.push(row);
  }

  const sources = [];
  for (const [vendorId, uses] of groups(archivalRows.filter(row => row.asset.vendorId), row => row.asset.vendorId)) {
    const vendor = settings.get(vendorId) || uses.find(row => row.asset.grid)?.asset.grid;
    const name = uses[0].asset.vendor;
    if (!vendor) {
      vendorIssues(name, "Set this vendor's pricing in Vendor Review.");
      continue;
    }
    const chargedFlatFees = new Set();
    for (const row of uses) {
      if (!validDestination(row)) notes.push({row, reason: "Invalid destination timecode or empty destination range."});
      if (!row.asset.media) continue;
      const media = row.asset.media === "Still" ? "stills" : "footage";
      const {type, rate} = mediaPricing(vendor, row.asset.media);
      row.basis = type;
      row.rate = rate;
      if (!type || !RATE_TYPES.includes(type)) vendorIssues(name, "Choose the billing type for " + media + ".");
      if (["Per Asset", "Per Second", "Flat Fee"].includes(type) && rate === null)
        vendorIssues(name, "Enter the rate for " + media + ".");
      if (type === "Flat Fee" && rate !== null && !chargedFlatFees.has(rate)) {
        row.cost = rate;
        row.billableUnits = 1;
        chargedFlatFees.add(rate);
      }
    }

    const byAsset = uses.filter(row => ["Per Asset", "Custom Cost"].includes(row.basis));
    for (const row of byAsset) {
      if (!row.asset.original && !row.asset.fallback) assetIssues(row.asset, "Enter the original filename or confirm ARC-based billing.");
    }
    for (const group of groups(byAsset, row => JSON.stringify(
      row.asset.original ? ["file", filenameKey(row.asset.original)] : ["arc", row.asset.arc || row.assetId]
    )).values()) {
      const manualCosts = [...new Set(group.map(row => number(row.asset.custom)).filter(value => value !== null))];
      const bases = new Set(group.map(row => row.basis));
      const rates = [...new Set(group.map(row => row.rate))];
      if (bases.size > 1 || (group[0].basis === "Per Asset" && rates.length > 1)) {
        group.forEach(row => assetIssues(row.asset, "This source file has different billing methods or rates. Check the media type and vendor rates."));
      } else if (group[0].basis === "Custom Cost" && (manualCosts.length !== 1 || group.some(row => row.asset.customConflict))) {
        group.forEach(row => assetIssues(row.asset, manualCosts.length || row.asset.customConflict ? "This original file has conflicting custom costs." : "Enter the custom cost for this asset."));
      } else {
        group[0].cost = group[0].basis === "Custom Cost" ? manualCosts[0] : rates[0] ?? 0;
        if (group[0].basis === "Custom Cost") group[0].rate = manualCosts[0];
        if (group[0].rate !== null) group[0].billableUnits = 1;
      }
    }

    const timed = uses.filter(row => row.basis === "Per Second").filter(row => {
      const override = adjustments.get(row.id) || {};
      row.adjustedIn = override.srcIn || row.srcIn;
      row.adjustedOut = override.srcOut || row.srcOut;
      row.start = frames(row.adjustedIn, row.fps);
      row.end = frames(row.adjustedOut, row.fps);
      if (row.start === null || row.end === null || row.end <= row.start) {
        missing.push({row, reason:"Enter a valid source IN and OUT for this usage."});
        return false;
      }
      if (!validDestination(row) && vendor.repeat) {
        missing.push({row, reason:"Count Every Usage requires valid destination timecodes. Correct the EDL or choose unique footage billing."});
        return false;
      }
      const listed = frames(row.duration, row.fps);
      if (listed !== null && Math.abs(listed - (row.end - row.start)) > 2)
        notes.push({row, reason:"Listed duration differs from source IN and OUT by more than two source frames."});
      return true;
    });
    for (const byArc of groups(timed, row => row.asset.arc || row.assetId).values()) {
      if (vendor.repeat) editorialPassages(byArc).forEach(applySourceUnion);
      else applySourceUnion(byArc);
      for (const row of byArc) {
        row.seconds = row.billFrames / row.fps;
        row.cost = row.seconds * (row.rate ?? 0);
      }
    }

    const total = uses.reduce((sum, row) => sum + row.cost, 0);
    const seconds = timed.reduce((sum, row) => sum + row.seconds, 0);
    const footage = timed.filter(row => row.asset.media === "Footage");
    const footageSeconds = footage.reduce((sum, row) => sum + row.seconds, 0);
    const footageLicensing = footage.reduce((sum, row) => sum + row.cost, 0);
    const minimumSeconds = number(vendor.minimum) ?? 0;
    const minimumCost = number(vendor.minimumCost) ?? 0;
    const timeAdjustment = (minimumSeconds - footageSeconds) * (footage[0]?.rate ?? 0);
    const minimum = footage.length ? Math.max(timeAdjustment, minimumCost - footageLicensing, 0) : 0;
    const mastering = number(vendor.mastering) ?? 0;
    const distinctAssets = new Set(uses.map(row => row.basis !== "Per Second" && row.asset.original ?
      "file:" + filenameKey(row.asset.original) : "arc:" + (row.asset.arc || row.assetId)));
    sources.push({name, count:uses.length, assets:distinctAssets.size, seconds, licensing:total, minimum, mastering,
      total:total + minimum + mastering, notes:vendor.notes || ""});
  }
  const uniqueMissing = [...new Map(missing.map(item =>
    [JSON.stringify([item.asset, item.vendor, item.row?.id, item.reason]), item])).values()];
  return {rows, sources: sources.sort((a,b) => a.name.localeCompare(b.name)), sequenceFps, missing:uniqueMissing,
    notes, overlaps, total:sources.reduce((sum, source) => sum + source.total, 0)};
}

