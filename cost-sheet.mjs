import { CLASSES, COLORS, key } from "./cost-engine.mjs?v=1.2";

const currency = {type:"CURRENCY", pattern:'"$"#,##0.00;("$"#,##0.00)'};
const decimal = {type:"NUMBER", pattern:"0.0000"};
const usdRate = {type:"CURRENCY", pattern:'"$"#,##0.00####'};
const total = (sources, field) => sources.reduce((sum, item) => sum + item[field], 0);

function rowColor(row, asset) {
  if (["graphics", "ai generated material"].includes(key(row.category))) return "#fff2cc";
  return COLORS[CLASSES.indexOf(asset?.classification)] || "#ffffff";
}

function reportTrack(track) {
  if (/(?:^|[^A-Z])V(?:\d|[^A-Z]|$)|^VA/i.test(track)) return "V";
  if (/(?:^|[^A-Z])A(?:\d|[^A-Z]|$)/i.test(track)) return "A";
  return "";
}

export function reportTabs(result) {
  const tracker = {
    id:101, name:"COST TRACKER",
    values:[["Num", "File Name", "Source", "Media", "Track", "Src In", "Src Out", "Prog In", "Prog Out",
      "Src Duration", "Source File Name", "Billing Method", "Billable Duration", "Rate", "Cost"]],
    colors:[null], formats:{12:decimal, 13:usdRate, 14:currency},
    widths:[76,380,225,70,60,96,96,96,96,108,240,130,124,92,110]
  };
  for (const row of result.rows) {
    const asset = row.archival ? row.asset : null;
    const media = ({Footage:"F", Still:"S"})[asset?.media] || "";
    const rate = asset && row.rate !== null && row.rate !== undefined ? row.rate : "";
    tracker.values.push([row.event, row.reel, asset?.vendor || (row.asset?.skip ? "Non-Archival" : row.category),
      media, reportTrack(row.track), row.srcIn, row.srcOut, row.dstIn, row.dstOut, row.duration,
      asset?.original || "", asset ? row.basis : "", row.basis === "Per Second" ? row.seconds : "", rate, row.cost]);
    tracker.colors.push(rowColor(row, asset));
  }
  const summary = {
    id:102, name:"COST BY SOURCE",
    values:[["Source", "EDL Events", "Unique Assets", "Billable Seconds", "Licensing", "Minimum Adjustment",
      "Mastering", "Total", "Episode Pricing Notes"]],
    formats:{3:decimal, 4:currency, 5:currency, 6:currency, 7:currency},
    widths:[248,96,104,118,108,144,108,115,330]
  };
  const data = result.sources;
  summary.values.push(["Episode total", total(data,"count"), total(data,"assets"), total(data,"seconds"),
    total(data,"licensing"), total(data,"minimum"), total(data,"mastering"), result.total, ""]);
  for (const item of data) summary.values.push([item.name, item.count, item.assets, item.seconds, item.licensing,
    item.minimum, item.mastering, item.total, item.notes]);
  return [tracker, summary];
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
        const summary = tab.name === "COST BY SOURCE" && index === 1;
        const background = header ? "#202952" : summary ? "#e7eaf7" : tab.colors?.[index];
        const format = {};
        if (background) format.backgroundColor = rgb(background);
        if (header || summary) format.textFormat = {bold:true, ...(header ? {foregroundColor:rgb("#ffffff")} : {})};
        if (!header && tab.formats[column]) format.numberFormat = tab.formats[column];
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

export function planCostTabs(workbookSheets, result) {
  const [tracker, summary] = reportTabs(result);
  const reports = [summary, tracker];
  const byTitle = new Map(workbookSheets.map(sheet => [key(sheet.properties.title), sheet]));
  const found = reports.map(tab => byTitle.get(key(tab.name)));
  for (const [i, sheet] of found.entries()) {
    if (!sheet) continue;
    const managed = sheet.developerMetadata?.some(metadata =>
      metadata.metadataKey === reportTag && metadata.metadataValue === reports[i].name);
    if (!managed || (sheet.properties.sheetType && sheet.properties.sheetType !== "GRID")) {
      throw Error('The EDL already has a tab named "' + sheet.properties.title +
        '". Rename that tab in Google Sheets before adding the cost tabs.');
    }
  }

  const usedIds = new Set(workbookSheets.map(sheet => sheet.properties.sheetId));
  const prepare = [];
  const clear = [];
  let nextId = 1000;
  for (const [i, tab] of reports.entries()) {
    const sheet = found[i];
    const grid = sheet?.properties.gridProperties;
    const rowCount = Math.max(2, tab.values.length, grid?.rowCount || 0);
    const columnCount = Math.max(tab.values[0].length, grid?.columnCount || 0);
    const gridProperties = {rowCount, columnCount, frozenRowCount:1};

    if (!sheet) {
      while (usedIds.has(nextId)) nextId++;
      const sheetId = nextId++;
      tab.id = sheetId;
      const index = i === 0 ? found[1]?.properties.index : found[0]?.properties.index + 1;
      const properties = {sheetId, title:tab.name, gridProperties};
      if (Number.isInteger(index)) properties.index = index;
      prepare.push({addSheet:{properties}}, {createDeveloperMetadata:{developerMetadata:{
        metadataKey:reportTag, metadataValue:tab.name, location:{sheetId}, visibility:"DOCUMENT"
      }}});
      continue;
    }

    const sheetId = sheet.properties.sheetId;
    tab.id = sheetId;
    const properties = {sheetId, gridProperties};
    const fields = ["gridProperties.rowCount","gridProperties.columnCount","gridProperties.frozenRowCount"];
    if (i === 0 && found[1] && sheet.properties.index > found[1].properties.index) {
      properties.index = found[1].properties.index;
      fields.push("index");
    }
    prepare.push({updateSheetProperties:{properties,fields:fields.join(",")}});
    if (rowCount > tab.values.length) {
      clear.push({updateCells:{
        range:{sheetId,startRowIndex:tab.values.length,endRowIndex:rowCount,
          startColumnIndex:0,endColumnIndex:tab.values[0].length},
        fields:"userEnteredValue,userEnteredFormat"
      }});
    }
  }
  return {summaryId:summary.id, requests:[...prepare, ...sheetRequests(reports), ...clear]};
}


