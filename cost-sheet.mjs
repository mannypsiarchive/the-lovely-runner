import { CLASSES, COLORS } from "./cost-engine.mjs";

const currency = {type:"CURRENCY", pattern:'"$"#,##0.00;("$"#,##0.00)'};
const decimal = {type:"NUMBER", pattern:"0.0000"};
const usdRate = {type:"CURRENCY", pattern:'"$"#,##0.00####'};
const total = (sources, field) => sources.reduce((sum, item) => sum + item[field], 0);

export function reportTabs(result) {
  const tracker = {
    id:101, name:"COST TRACKER",
    values:[["Event", "File name", "Source", "Clearance", "Media", "Track", "Program IN", "Program OUT",
      "Source IN", "Source OUT", "EDL duration", "ARC", "Original source filename", "Source fps",
      "Billing method", "Billable seconds", "Rate", "Licensing cost", "Billable source IN", "Billable source OUT", "EDL row"]],
    colors:[null], formats:{15:decimal, 16:usdRate, 17:currency},
    widths:[76,380,225,147,88,63,94,94,94,94,94,130,240,85,121,111,90,112,118,120,78]
  };
  for (const row of result.rows) {
    const asset = row.archival ? row.asset : null;
    tracker.values.push([row.event, row.reel, asset?.vendor || row.category, asset?.classification || "",
      asset?.media || "", row.track, row.dstIn, row.dstOut, row.srcIn, row.srcOut, row.duration, asset?.arc || "",
      asset?.original || "", row.fps || "", row.basis, row.basis === "Per Second" ? row.seconds : "",
      ["Per Second","Per Asset"].includes(row.basis) ? row.rate ?? "" : "", row.cost,
      row.adjustedIn && row.adjustedIn !== row.srcIn ? row.adjustedIn : "",
      row.adjustedOut && row.adjustedOut !== row.srcOut ? row.adjustedOut : "", row.id]);
    tracker.colors.push(COLORS[CLASSES.indexOf(asset?.classification)] || null);
  }
  const summary = {
    id:102, name:"COST BY SOURCE",
    values:[["Source", "EDL events", "Unique assets", "Billable seconds", "Licensing", "Minimum adjustment",
      "Discount", "Mastering", "Total", "Rate status", "Pricing notes"]],
    formats:{3:decimal, 4:currency, 5:currency, 6:currency, 7:currency, 8:currency},
    widths:[248,96,104,118,108,144,108,108,115,104,330]
  };
  const data = result.sources;
  summary.values.push(["Episode total", total(data,"count"), total(data,"assets"), total(data,"seconds"), total(data,"licensing"),
    total(data,"minimum"), total(data,"discount"), total(data,"mastering"), result.total, "", ""]);
  for (const item of data) summary.values.push([item.name, item.count, item.assets, item.seconds, item.licensing,
    item.minimum, item.discount, item.mastering, item.total, item.status, item.notes]);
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

