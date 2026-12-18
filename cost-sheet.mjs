import { CLASSES, COLORS, key } from "./cost-engine.mjs?v=1.7";

const currency = {type:"CURRENCY", pattern:'"$"#,##0.00;("$"#,##0.00)'};
const decimal = {type:"NUMBER", pattern:"0.0000"};
const usdRate = {type:"CURRENCY", pattern:'"$"#,##0.00####'};
const rateLabel = new Intl.NumberFormat("en-US", {style:"currency",currency:"USD",maximumFractionDigits:6});
const quantityLabel = new Intl.NumberFormat("en-US", {maximumFractionDigits:4});
const total = (sources, field) => sources.reduce((sum, item) => sum + item[field], 0);
export const vendorReportTitle = "VENDOR REPORT";

export function costSourceLabel(name, classification) {
  const source = String(name || "").replace(/^(?:Fair Use|Public Domain)\s*-\s*/i, "");
  if (classification === "Fair Use") return "Fair Use - " + source;
  if (classification === "Public Domain") return "Public Domain - " + source;
  return source;
}

export function noCostVendorTerms(terms, classifications) {
  const classes = [...new Set(classifications.filter(Boolean))];
  if (!classes.length || !classes.every(value => value === "Fair Use" || value === "Public Domain")) return terms;
  return {...terms,footageType:"No Cost",footageRate:0,stillType:"No Cost",stillRate:0};
}

function rowColor(row, asset) {
  if (["graphics", "ai generated material"].includes(key(row.category))) return "#fff2cc";
  return COLORS[CLASSES.indexOf(asset?.classification)] || "#ffffff";
}

function reportTrack(track) {
  if (/(?:^|[^A-Z])V(?:\d|[^A-Z]|$)|^VA/i.test(track)) return "V";
  if (/(?:^|[^A-Z])A(?:\d|[^A-Z]|$)/i.test(track)) return "A";
  return "";
}

function summarizeBilling(rows) {
  const lines = new Map();
  for (const row of rows) {
    const seconds = row.basis === "Per Second";
    const quantity = seconds ? row.seconds : row.billableUnits;
    if (!quantity || row.rate == null) continue;
    const unit = seconds ? "second" : row.basis === "Flat Fee" ? "flat fee" : "asset";
    const lineKey = row.basis === "Custom Cost" ? "custom" : JSON.stringify([unit,row.rate]);
    if (!lines.has(lineKey)) lines.set(lineKey,{quantity:0,unit,rates:new Set()});
    const entry = lines.get(lineKey);
    entry.quantity += quantity;
    entry.rates.add(row.rate);
  }

  const units = [];
  const rates = [];
  for (const {quantity,unit,rates:amounts} of lines.values()) {
    units.push(quantityLabel.format(quantity) + " " + unit + (quantity === 1 ? "" : "s"));
    rates.push(amounts.size === 1 ? amounts.values().next().value : "Varies by asset");
  }
  return [units.join("\n"), rates.length <= 1 ? (rates[0] ?? "") :
    rates.map(rate=>typeof rate === "number" ? rateLabel.format(rate) : rate).join("\n")];
}

export function reportTabs(result) {
  const tracker = {
    id:101, name:"COST TRACKER",
    values:[["Num", "File Name", "Source", "Media", "Track", "Src In", "Src Out", "Prog In", "Prog Out",
      "Src Duration", "Source File Name", "Billing Method", "Billable Duration", "Rate", "Cost"]],
    colors:[null], formats:{12:decimal, 13:usdRate, 14:currency},
    widths:[76,380,225,70,60,96,96,96,96,108,240,130,124,92,110]
  };
  const byVendor = new Map();
  const vendorClasses = new Map();
  for (const row of result.rows) {
    const asset = row.archival ? row.asset : null;
    const media = ({Footage:"F", Still:"S"})[asset?.media] || "";
    const rate = asset && row.rate !== null && row.rate !== undefined ? row.rate : "";
    const billing = row.basis === "Per Second";
    const values = [row.event,row.reel,asset ? costSourceLabel(asset.vendor,asset.classification) : (row.asset?.skip ? "Non-Archival" : row.category),
      media,reportTrack(row.track),row.srcIn,row.srcOut,row.dstIn,row.dstOut,row.duration,
      asset?.original || "",asset ? row.basis : "",billing ? row.seconds : "",rate,row.cost];
    const color = rowColor(row,asset);
    tracker.values.push(values);
    tracker.colors.push(color);
    if (!asset?.vendor) continue;
    const vendor = key(asset.vendor);
    if (!vendorClasses.has(vendor)) vendorClasses.set(vendor,new Set());
    vendorClasses.get(vendor).add(asset.classification);
    if (!byVendor.has(vendor)) byVendor.set(vendor,{name:asset.vendor,rows:[],timed:[]});
    const entry = byVendor.get(vendor);
    entry.rows.push(row);
    if (billing) entry.timed.push({row,values,color});
  }

  const summary = {
    id:102, name:"COST BY SOURCE",
    values:[["Source","Billable Quantity","Price per Unit","Licensing Cost","Minimum Adjustment",
      "Mastering Fees","Total","Episode Cost Notes"]],
    formats:{2:usdRate,3:currency,4:currency,5:currency,6:currency},
    wrapCols:[0,1,2,7], widths:[248,150,125,122,155,132,115,350]
  };
  const data = result.sources;
  for (const item of data) {
    const [quantity,price] = summarizeBilling(byVendor.get(key(item.name))?.rows || []);
    const classes = vendorClasses.get(key(item.name)) || new Set();
    const displayClass = classes.size === 1 ? [...classes][0] : "";
    summary.values.push([costSourceLabel(item.name,displayClass),quantity,price,item.licensing,item.minimum,item.mastering,item.total,item.notes]);
  }
  summary.sectionRows = new Set([summary.values.length]);
  summary.values.push(["Episode total","","",total(data,"licensing"),
    total(data,"minimum"),total(data,"mastering"),result.total,""]);

  const vendors = {
    ...tracker,id:103,name:vendorReportTitle,values:[tracker.values[0]],
    colors:[null],sectionRows:new Set()
  };
  for (const {name,timed} of [...byVendor.values()].sort((a,b)=>a.name.localeCompare(b.name))) {
    if (!timed.length) continue;
    const section = Array(tracker.values[0].length).fill("");
    section[1] = name;
    section[11] = "Per-second licensing subtotal";
    section[12] = total(timed.map(item=>item.row),"seconds");
    section[14] = total(timed.map(item=>item.row),"cost");
    vendors.sectionRows.add(vendors.values.length);
    vendors.values.push(section,...timed.map(item=>item.values));
    vendors.colors.push(null,...timed.map(item=>item.color));
  }
  return [tracker,summary,vendors];
}

function rgb(hex) {
  return Object.fromEntries(["red","green","blue"].map((channel, i) =>
    [channel, parseInt(hex.slice(1 + i * 2, 3 + i * 2), 16) / 255]));
}

export function sheetRequests(tabs) {
  return tabs.flatMap(tab => {
    const sheetId = tab.id;
    const rows = tab.values.map((row, index) => ({
      values:row.map((value, column) => {
        const header = index === 0;
        const summary = tab.sectionRows?.has(index);
        const background = header ? "#202952" : summary ? "#e7eaf7" : tab.colors?.[index];
        const format = {};
        if (background) format.backgroundColor = rgb(background);
        if (header || summary) format.textFormat = {bold:true, ...(header ? {foregroundColor:rgb("#ffffff")} : {})};
        if (!header && tab.formats[column]) format.numberFormat = tab.formats[column];
        if (tab.wrapCols?.includes(column)) format.wrapStrategy = "WRAP";
        const cell = {userEnteredValue:typeof value === "number" ? {numberValue:value} : {stringValue:String(value ?? "")}};
        if (Object.keys(format).length) cell.userEnteredFormat = format;
        return cell;
      })
    }));
    const requests = [];
    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 300) {
      requests.push({updateCells:{start:{sheetId,rowIndex,columnIndex:0},
        rows:rows.slice(rowIndex, rowIndex + 300), fields:"userEnteredValue,userEnteredFormat"}});
    }
    if (tab.name === "COST TRACKER") requests.push({setBasicFilter:{filter:{range:{
      sheetId, startRowIndex:0, endRowIndex:tab.values.length, startColumnIndex:0,endColumnIndex:tab.values[0].length
    }}}});
    return requests.concat(tab.widths.map((pixelSize, i) => ({
      updateDimensionProperties:{range:{sheetId, dimension:"COLUMNS", startIndex:i, endIndex:i + 1},
        properties:{pixelSize}, fields:"pixelSize"}
    })));
  });
}




const reportTag = "lovelyRunnerCostTab";
const summaryLayout = "lovelyRunnerCostSummaryLayout";

function hasMetadata(sheet, metadataKey, metadataValue) {
  return sheet?.developerMetadata?.some(item => item.metadataKey === metadataKey && item.metadataValue === metadataValue);
}

function marker(metadataKey,metadataValue,sheetId) {
  return {createDeveloperMetadata:{developerMetadata:{metadataKey,metadataValue,location:{sheetId},visibility:"DOCUMENT"}}};
}

function clearCells(sheetId,startRowIndex,endRowIndex,startColumnIndex,endColumnIndex) {
  return {updateCells:{range:{sheetId,startRowIndex,endRowIndex,startColumnIndex,endColumnIndex},
    fields:"userEnteredValue,userEnteredFormat"}};
}

export function planCostTabs(workbookSheets,result) {
  const [tracker,summary,vendors] = reportTabs(result);
  const reports = [summary,tracker];
  const byTitle = new Map(workbookSheets.map(sheet=>[key(sheet.properties.title),sheet]));
  const priorVendorReport = byTitle.get(key(vendorReportTitle));
  if (vendors.values.length > 1 || hasMetadata(priorVendorReport,reportTag,vendorReportTitle)) {
    if (vendors.values.length === 1) {
      const row = Array(tracker.values[0].length).fill("");
      row[1] = "No per-second usage";
      vendors.values.push(row);
    }
    reports.push(vendors);
  }
  const found = reports.map(tab=>byTitle.get(key(tab.name)));
  for (const [i,sheet] of found.entries()) {
    if (!sheet) continue;
    if (!hasMetadata(sheet,reportTag,reports[i].name) ||
        (sheet.properties.sheetType && sheet.properties.sheetType !== "GRID")) {
      throw Error('The EDL already has a tab named "' + sheet.properties.title +
        '". Rename that tab in Google Sheets before adding the cost tabs.');
    }
  }

  const order = [...workbookSheets].sort((a,b)=>(a.properties.index ?? 0) - (b.properties.index ?? 0))
    .map(sheet=>sheet.properties.sheetId);
  const usedIds = new Set(order);
  const prepare = [];
  const clear = [];
  let nextId = 1000;
  for (const [i,tab] of reports.entries()) {
    const sheet = found[i];
    const grid = sheet?.properties.gridProperties;
    const rowCount = Math.max(2,tab.values.length,grid?.rowCount || 0);
    const width = tab.values[0].length;
    const columnCount = Math.max(width,grid?.columnCount || 0);
    const gridProperties = {rowCount,columnCount,frozenRowCount:1};
    const following = found.slice(i+1).filter(Boolean).map(item=>order.indexOf(item.properties.sheetId));
    const before = Math.min(order.length,...following);

    if (!sheet) {
      while (usedIds.has(nextId)) nextId++;
      tab.id = nextId++;
      const index = i > 0 ? order.indexOf(reports[i-1].id) + 1 : before;
      order.splice(index,0,tab.id);
      prepare.push({addSheet:{properties:{sheetId:tab.id,title:tab.name,index,gridProperties}}},
        marker(reportTag,tab.name,tab.id));
      if (tab === summary) prepare.push(marker(summaryLayout,"8",tab.id));
      continue;
    }

    const sheetId = sheet.properties.sheetId;
    tab.id = sheetId;
    const properties = {sheetId,gridProperties};
    const fields = ["gridProperties.rowCount","gridProperties.columnCount","gridProperties.frozenRowCount"];
    const current = order.indexOf(sheetId);
    if (current > before) {
      properties.index = before;
      fields.push("index");
      order.splice(current,1);
      order.splice(before,0,sheetId);
    }
    prepare.push({updateSheetProperties:{properties,fields:fields.join(",")}});
    if (rowCount > tab.values.length)
      clear.push(clearCells(sheetId,tab.values.length,rowCount,0,width));
    if (tab === summary && !hasMetadata(sheet,summaryLayout,"8")) {
      if (columnCount >= 9) clear.push(clearCells(sheetId,0,rowCount,8,9));
      clear.push(marker(summaryLayout,"8",sheetId));
    }
  }
  return {summaryId:summary.id, requests:[...prepare,...sheetRequests(reports),...clear]};
}

