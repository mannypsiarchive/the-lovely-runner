import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { CLASSES, COLORS, arcOf, calculate, fpsFrom, frames, key, prepare, readEdl, readTape, readVendors, readTrackerVendors, resolveArc } from "./cost-engine.mjs";
import { reportTabs, sheetRequests, planCostTabs, costSourceLabel, noCostVendorTerms } from "./cost-sheet.mjs";

const EDL = ["Num","Reel","Type","Tracks","Src In","Src Out","Dst In","Dst Out","Src Dur"];
const TAPE = ["ARC","Final File Name","Vendor/Source","Source File Name","STILL(S)/FTG(F)","Archival Class","Pond5 Cost"];
const GRID = ["Vendor","Footage Rate Type","Footage Archival Rate","Still Rate Type","Still Archival Rate","Vendor Flat Fee","Minimum Seconds","Mastering Fee","Rate Status"];
const time = (frame, fps = 24) => "00:00:" + String(Math.floor(frame / fps)).padStart(2,"0") + ":" + String(frame % fps).padStart(2,"0");
const event = (n, arc, srcIn, srcOut, dstIn, dstOut, track = "V") =>
  [n,arc + "_test","Archival",track,time(srcIn),time(srcOut),time(dstIn),time(dstOut)];
const asset = (arc,vendor, file, media = "F", classification = "E", custom = "") =>
  [arc,arc + "_test",vendor,file,media,classification,custom];
const exact = (actual,expected) => assert.ok(Math.abs(actual - expected) < 1e-8, actual + " vs " + expected);

function setup(edl, tape, grid) {
  const events = readEdl([EDL,...edl]);
  const vendors = readVendors([GRID,...grid]);
  const corrections = new Map();
  const settings = new Map(vendors.map(row=>[key(row.name), row]));
  const excluded = new Set();
  return {settings, corrections, excluded, run:() => calculate(events,
    prepare(events,readTape([TAPE,...tape]),vendors,corrections),settings,excluded,24)};
}

test("frame rates are inferred independently, with invalid and drop-frame values checked", () => {
  assert.equal(fpsFrom(["00:00:10:23"]),24);
  assert.equal(fpsFrom(["00:00:10:24"]),30);
  assert.equal(fpsFrom(["00:00:10:30"]),60);
  assert.equal(fpsFrom(["00:00:10:60"]),24);
  assert.equal(frames("00:00:10:60",60),null);
  assert.equal(frames("00:00:59;29",30) + 1,frames("00:01:00;02",30));
});

test("source union retains audio, bridges a two-frame gap, and bills separate repeats only when selected", () => {
  const edl = [event(1,"ARC1",0,12,0,12),event(2,"ARC1",4,8,4,8,"A1"),
    event(3,"ARC1",14,24,12,22),event(4,"ARC1",27,30,24,27,"A1"),event(5,"ARC1",0,12,72,84),
    event(6,"ARC2",0,12,84,96)];
  const {run,settings} = setup(edl,[asset("ARC1","News","one"),asset("ARC2","News","one")],
    [["News","Per Second",120,"","",null,2,38,"Confirmed"]]);
  let report = run();
  assert.equal(report.missing.length,0);
  assert.equal(report.overlaps.length,0);
  exact(report.sources[0].seconds, (24 + 3 + 12) / 24);
  exact(report.sources[0].licensing,195);
  exact(report.sources[0].minimum,45);
  exact(report.total,278);
  assert.equal(report.rows[1].cost,0);
  settings.set("news",{...settings.get("news"),repeat:true});
  report = run();
  exact(report.sources[0].seconds, (24 + 3 + 12 + 12) / 24);
  exact(report.sources[0].minimum,0);
  exact(report.total,293);
});

test("episode charges deduplicate custom and per-asset costs, apply a single flat fee, and preserve clearance colors", () => {
  const edl = [
    event(1,"ARC1",0,12,0,12),event(2,"ARC2",0,12,1,12),event(3,"ARC3",0,12,12,24),
    event(4,"ARC4",0,12,24,36),event(5,"ARC5",0,12,36,48),event(6,"ARC6",0,12,48,60),
    event(7,"ARC7",0,12,60,72),event(8,"ARC8",0,12,72,84)
  ];
  const tape = [
    asset("ARC1","Stock","a/one.mov"),asset("ARC2","Stock","one.mov"),
    asset("ARC3","Access","file","F","FU",75),asset("ARC4","Access","file","F","FU",75),
    asset("ARC5","Flat","stills","S","PD"),asset("ARC6","Flat","footage","F","PD"),
    asset("ARC7","Complimentary","free"),asset("ARC8","Access","another","F","FU",25)
  ];
  const grid = [
    ["Stock","Per Asset",56,null,null,null,null,null,"Confirmed"],
    ["Access","Custom Cost",null,null,null,null,null,null,"Estimated"],
    ["Flat","Flat Fee",2500,"Flat Fee",2500,null,null,60,"Confirmed"],
    ["Complimentary","No Cost",null,"No Cost",null,null,null,null,"Confirmed"]
  ];
  const {run,corrections,excluded}=setup(edl,tape,grid);
  let report=run();
  assert.equal(report.overlaps.length,1);
  assert.equal(report.missing.length,0);
  assert.deepEqual(report.rows.map(r=>r.cost),[56,0,75,0,2500,0,0,25]);
  assert.equal(report.total,2716);
  const tabs=reportTabs(report);
  assert.deepEqual(tabs[0].colors.slice(1,7),[COLORS[0],COLORS[0],COLORS[2],COLORS[2],COLORS[1],COLORS[1]]);
  const requests=sheetRequests(tabs);
  assert.equal(requests[0].updateCells.rows[3].values[14].userEnteredValue.numberValue,75);
  assert.ok(requests[0].updateCells.rows[3].values.every(cell=>cell.userEnteredFormat.backgroundColor));
  corrections.set("ARC4",{custom:90});
  assert.ok(run().missing.some(issue=>/conflicting custom costs/.test(issue.reason)));
  corrections.delete("ARC4");
  excluded.add(2);
  report=run();
  assert.equal(report.overlaps.length,0);
  assert.equal(report.total,2716);
  assert.equal(report.rows.find(row=>row.arc==="ARC2").cost,56);
});

test("unresolved costs require review and missing filenames can use an explicit ARC fallback", () => {
  const {run,settings,corrections}=setup([event(1,"ARC1",0,12,0,12)],
    [asset("ARC1","New", "", "F", "FU")],[]);
  assert.match(run().missing[0].reason,/pricing/);
  settings.set("new",{mode:"By media",footageType:"Per Asset",footageRate:25,status:"Estimated",manual:true});
  assert.match(run().missing[0].reason,/original filename/);
  corrections.set("ARC1",{fallback:true});
  assert.equal(run().missing.length,0);
  assert.equal(run().rows[0].asset.classification,CLASSES[2]);
  assert.equal(run().total,25);
});

function occupiedFrameCount(intervals) {
  const used = new Set();
  for (const [start,end] of intervals) {
    for (let f=start; f<end; f++) used.add(f);
  }
  const ordered=[...used].sort((a,b)=>a-b);
  return ordered.length + ordered.slice(1).reduce((total,f,i)=>{
    const gap = f - ordered[i] - 1;
    return total + (gap <= 2 ? gap : 0);
  },0);
}

if (process.env.TLR_ABC_EDL) test("independent frame enumeration of the ABC source-timecode example", () => {
  const material = readFileSync(process.env.TLR_ABC_EDL,"utf8");
  const edl=material.split(/\r?\n/).filter(line=>line.includes("ABC Video News Source")).map((line,i)=>{
    const [reel,, ,track,srcIn,srcOut,dstIn,dstOut,dur] = line.split("|").slice(1,-1).map(v=>v.trim());
    return [i+1,reel,"Archival",track,srcIn,srcOut,dstIn,dstOut,dur];
  });
  assert.equal(edl.length,56);
  const firstByArc = Object.groupBy(edl,row=>arcOf(row[1]));
  const clock = tc => {
    const [h,m,s,f]=tc.split(":").map(Number);
    return f+30*s+1800*m+108000*h;
  };
  const spans = Object.entries(firstByArc).map(([arc,rows])=>
    [arc,occupiedFrameCount(rows.map(row=>[clock(row[4]),clock(row[5])]))]);
  const expectedFrames=spans.reduce((sum,[,n])=>sum+n,0);
  const grid=[["ABC","Per Second",110,null,null,null,null,null,"Confirmed"]];
  const {run,settings}=setup(edl,spans.map(([arc])=>asset(arc,"ABC",arc)),grid);
  const unique=run();
  assert.equal(unique.missing.length,0);
  assert.ok(unique.rows.every(row=>row.fps===30));
  exact(unique.sources[0].seconds,expectedFrames/30);
  exact(unique.total,expectedFrames*110/30);
  settings.set("abc",{...settings.get("abc"),repeat:true});
  const repeat=run();
  assert.equal(repeat.missing.length,0);
  // Build passage components independently by comparing every pair on the 24 fps sequence.
  const destinationClock = tc => {
    const [h,m,s,f] = tc.split(":").map(Number);
    return f + 24*s + 1440*m + 86400*h;
  };
  let expectedRepeat = 0;
  for (const rows of Object.values(firstByArc)) {
    const ranges = rows.map(row=>({src:[clock(row[4]),clock(row[5])], dst:[destinationClock(row[6]),destinationClock(row[7])]}))
      .sort((a,b)=>a.dst[0]-b.dst[0]);
    const labels = ranges.map((_,i)=>i);
    ranges.forEach((right,j)=>ranges.slice(0,j).forEach((left,i)=>{
      const destinationGap=right.dst[0]-left.dst[1], sourceGap=right.src[0]-left.src[1];
      if (destinationGap < 0 || (destinationGap <= 1 && Math.abs(sourceGap) <= 2 && right.src[0] >= left.src[0])) {
        const previous=labels[j], next=labels[i];
        labels.forEach((label,k)=>{if (label===previous) labels[k]=next;});
      }
    }));
    expectedRepeat += Object.values(Object.groupBy(ranges,(_,i)=>labels[i])).reduce((sum,passage)=>
      sum+occupiedFrameCount(passage.map(range=>range.src)),0);
  }
  exact(repeat.sources[0].seconds,expectedRepeat/30);
  exact(repeat.total,expectedRepeat*110/30);
  console.log({spans, expectedFrames, uniqueSeconds:unique.sources[0].seconds, uniqueCost:unique.total,
    repeatSeconds:repeat.sources[0].seconds, repeatCost:repeat.total});
});


test("Tracker pricing comes from columns A and N:R, with optional footage minimum fields", () => {
  const header = Array(23).fill("");
  header[0] = "Vendor Name";
  header[1] = "Vendor Code";
  header[3] = "Footage Rate Type";
  header[4] = "Footage Archival Rate";
  header[18] = "Footage Order Minimum (seconds)";
  header[19] = "Footage Order Minimum ($)";
  header[20] = "Mastering Fee";
  const row = Array(23).fill("");
  [row[0], row[1], row[3], row[4]] = ["Stock", "STK", "No Cost", 999];
  [row[13], row[14], row[15], row[16], row[17]] = ["Episode pricing note", "Per Asset", 56, "Flat Fee", 250];
  [row[18], row[19], row[20]] = [30, "$1,500", 75];
  const [vendor] = readTrackerVendors([[],header,row]);
  assert.deepEqual([vendor.name,vendor.code,vendor.notes,vendor.footageType,vendor.footageRate,
    vendor.stillType,vendor.stillRate,vendor.minimum,vendor.minimumCost,vendor.mastering],
  ["Stock","STK","Episode pricing note","Per Asset",56,"Flat Fee",250,30,1500,75]);
});

test("flat fees combine by distinct amount and the footage flat rate covers a still with no separate terms", () => {
  const tape = [asset("ARC1","Stock","one"),asset("ARC2","Stock","two","S"),asset("ARC3","Stock","three","S")];
  const footage = event(1,"ARC1",0,12,0,12);
  const still = event(2,"ARC2",0,12,12,24);
  const another = event(3,"ARC3",0,12,24,36);
  const grid = [["Stock","Flat Fee",250,"Flat Fee",250]];
  const {run,settings} = setup([footage,still,another],tape,grid);
  assert.deepEqual(run().rows.map(row=>row.cost),[250,0,0]);
  settings.set("stock",{...settings.get("stock"),stillRate:400});
  assert.deepEqual(run().rows.map(row=>row.cost),[250,400,0]);
  settings.set("stock",{...settings.get("stock"),stillType:"",stillRate:null});
  assert.equal(run().total,250);
  const onlyStills = setup([still,another],tape,[["Stock","Flat Fee",250,"N/A",0]]);
  assert.equal(onlyStills.run().missing.length,0);
  assert.deepEqual(onlyStills.run().rows.map(row=>row.cost),[250,0]);
  onlyStills.settings.set("stock",{...onlyStills.settings.get("stock"),stillType:"No Cost",stillRate:0});
  assert.equal(onlyStills.run().total,0);
  onlyStills.settings.set("stock",{...onlyStills.settings.get("stock"),stillType:"Per Asset",stillRate:75});
  assert.equal(onlyStills.run().total,150);
});

test("a footage order minimum applies only to per-second footage even when stills also bill by time", () => {
  const tape = [asset("ARC1","Stock","one"),asset("ARC2","Stock","two","S")];
  const footage = event(1,"ARC1",0,24,0,24);
  const still = event(2,"ARC2",0,48,24,72);
  const rates = [["Stock","Per Second",100,"Per Second",20,null,3,20]];
  const mixed = setup([footage,still],tape,rates);
  mixed.settings.set("stock",{...mixed.settings.get("stock"),minimumCost:350});
  assert.equal(mixed.run().sources[0].minimum,250);
  assert.equal(mixed.run().total,410);
  const onlyStills = setup([still],tape,rates);
  onlyStills.settings.set("stock",{...onlyStills.settings.get("stock"),minimumCost:350});
  assert.equal(onlyStills.run().sources[0].minimum,0);
  assert.equal(onlyStills.run().total,60);
});

test("four ARC digits resolve the current show or a unique vendor match", () => {
  const log = readTape([TAPE,asset("ABCDARC3443","Alpha","a","S"),asset("EFGHARC3443","Beta","b")]);
  assert.equal(resolveArc("3443","ABCDARC9999",log,"Alpha"),"ABCDARC3443");
  assert.equal(resolveArc("3443","ARC9999",log,"Beta"),"EFGHARC3443");
  assert.equal(resolveArc("3443","ABCDARC9999",new Map(),"New"),"ABCDARC3443");
  assert.equal(resolveArc("An ARC","ABCDARC9999",log,"Alpha"),"");
});

test("report headers match the edit order, and graphics and AI are yellow while production is white", () => {
  const visual = event(1,"ARC1",0,12,0,12,"A2");
  const graphics = [2,"Graphics_01","Graphics","V2",time(0),time(12),time(12),time(24)];
  const ai = [3,"AI_01","AI Generated Material","V",time(0),time(12),time(24),time(36)];
  const production = [4,"P001","Production Shot Footage","V1",time(0),time(12),time(36),time(48)];
  const other = [5,"OTHER","Other","V",time(0),time(12),time(48),time(60)];
  const {run}=setup([visual,graphics,ai,production,other],[asset("ARC1","Stock","one","S","PD")],
    [["Stock","","","No Cost",0]]);
  const [tracker] = reportTabs(run());
  assert.deepEqual(tracker.values[0],["Num","File Name","Source","Media","Track","Src In","Src Out","Prog In","Prog Out",
    "Src Duration","Source File Name","Billing Method","Billable Duration","Rate","Cost"]);
  assert.deepEqual(tracker.values[1].slice(2,5),["Public Domain - Stock","S","A"]);
  assert.deepEqual(tracker.colors,[null,COLORS[1],"#fff2cc","#fff2cc","#ffffff","#ffffff"]);
  assert.equal(run().missing.length,0);
  assert.equal(sheetRequests([tracker])[0].updateCells.rows[4].values[0].userEnteredFormat.backgroundColor.red,1);
});

test("Tape Log source links are read from column O, including HYPERLINK formulas",()=>{
  const header=["ARC Number","Final File Name","Vendor/Source",,,,,,,,,,,,,"Link"];
  const row=["ARC1","ARC1.mov","Stock",,,,,,,,,,,,,"Open"];
  const formula=[[],[,,,,,,,,,,,,,, '=HYPERLINK("https://example.com/source","Open")']];
  assert.equal(readTape([header,row],formula).get("ARC1")[0].sourceLink,"https://example.com/source");
  row[14]="https://example.com/plain";
  assert.equal(readTape([header,row]).get("ARC1")[0].sourceLink,"https://example.com/plain");
});

test("reviewed Fair Use and Public Domain sources are labeled and default to No Cost",()=>{
  assert.equal(costSourceLabel("IMDb","Fair Use"),"Fair Use - IMDb");
  assert.equal(costSourceLabel("Public Domain - NARA","Public Domain"),"Public Domain - NARA");
  assert.deepEqual(noCostVendorTerms({footageType:"Per Second",footageRate:120},["Fair Use"]),
    {footageType:"No Cost",footageRate:0,stillType:"No Cost",stillRate:0});
  const regular={footageType:"Per Second",footageRate:120};
  assert.equal(noCostVendorTerms(regular,["Licensable Archival"]),regular);
});


test("a vendor's custom rate never fills a missing individual Tape Log cost", () => {
  const {run} = setup([event(1,"ARC1",0,12,0,12)],
    [asset("ARC1","Stock","one")],[["Stock","Custom Cost",250]]);
  assert.match(run().missing[0].reason,/custom cost/);
});


const worksheet = (sheetId,title,index,rows=100,tag="") => ({
  properties:{sheetId,title,index,sheetType:"GRID",gridProperties:{rowCount:rows,columnCount:30}},
  developerMetadata:tag ? [{metadataKey:"lovelyRunnerCostTab",metadataValue:tag}] : []
});
const smallReport = {rows:[],sources:[],total:0};

test("the selected EDL keeps its tabs and receives Cost by Source before Cost Tracker", () => {
  const sheets = [worksheet(0,"EDL",0),worksheet(1000,"EDL - Cleaned",1)];
  const plan = planCostTabs(sheets,smallReport);
  const added = plan.requests.filter(request=>request.addSheet).map(request=>request.addSheet.properties);
  assert.deepEqual(added.map(tab=>tab.title),["COST BY SOURCE","COST TRACKER"]);
  assert.deepEqual(added.map(tab=>tab.sheetId),[1001,1002]);
  assert.equal(plan.summaryId,1001);
  assert.deepEqual(plan.requests.filter(request=>request.createDeveloperMetadata?.developerMetadata.metadataKey==="lovelyRunnerCostTab")
    .map(request=>request.createDeveloperMetadata.developerMetadata.location.sheetId),[1001,1002]);
  assert.ok(!plan.requests.some(request=>request.updateSheetProperties || request.deleteSheet));
});

test("an export retry updates only its two managed tabs and clears stale report rows", () => {
  const sheets = [
    worksheet(1,"EDL",0),worksheet(2,"EDL - Cleaned",1),
    worksheet(15,"COST TRACKER",2,120,"COST TRACKER"),worksheet(20,"COST BY SOURCE",3,200,"COST BY SOURCE")
  ];
  const plan = planCostTabs(sheets,smallReport);
  assert.equal(plan.summaryId,20);
  assert.equal(plan.requests.filter(request=>request.addSheet).length,0);
  const updated = plan.requests.filter(request=>request.updateSheetProperties)
    .map(request=>request.updateSheetProperties.properties);
  assert.deepEqual(updated.map(tab=>tab.sheetId),[20,15]);
  assert.equal(updated[0].index,2);
  const cleared = plan.requests.filter(request=>request.updateCells?.range?.startColumnIndex===0)
    .map(request=>request.updateCells.range);
  assert.deepEqual(cleared.map(range=>[range.sheetId,range.startRowIndex,range.endRowIndex,range.endColumnIndex]),
    [[20,2,200,8],[15,1,120,15]]);
});

test("a missing report half is inserted next to its managed partner", () => {
  const cleaned = worksheet(1,"EDL - Cleaned",0);
  const tracker = worksheet(2,"COST TRACKER",1,120,"COST TRACKER");
  const summary = worksheet(3,"COST BY SOURCE",1,120,"COST BY SOURCE");
  assert.deepEqual(planCostTabs([cleaned,tracker],smallReport).requests
    .filter(request=>request.addSheet).map(request=>[request.addSheet.properties.title,request.addSheet.properties.index]),
    [["COST BY SOURCE",1]]);
  assert.deepEqual(planCostTabs([cleaned,summary],smallReport).requests
    .filter(request=>request.addSheet).map(request=>[request.addSheet.properties.title,request.addSheet.properties.index]),
    [["COST TRACKER",2]]);
});

test("export refuses to overwrite an existing user-owned Cost Tracker tab", () => {
  const sheets = [worksheet(1,"EDL - Cleaned",0),worksheet(2,"Cost Tracker",1)];
  assert.throws(()=>planCostTabs(sheets,smallReport),/already has a tab named "Cost Tracker"/);
});


test("Cost by Source shows billed units and unit prices, with vendor fees added once", () => {
  const edl=[event(1,"ARC1",0,24,0,24),event(2,"ARC1",0,24,24,48),event(3,"ARC2",0,12,48,60),
    event(4,"ARC3",0,12,60,72),event(5,"ARC4",0,12,72,84),event(6,"ARC5",0,12,84,96),
    event(7,"ARC6",0,12,96,108),event(8,"ARC7",0,12,108,120)];
  const tape=[asset("ARC1","Mixed","clip"),asset("ARC2","Mixed","photo","S"),asset("ARC3","Mixed","photo","S"),
    asset("ARC4","Flat","flat one"),asset("ARC5","Flat","flat two","S"),
    asset("ARC6","Custom","piece one","F","E",20),asset("ARC7","Custom","piece two","F","E",30)];
  const rates=[["Mixed","Per Second",100,"Per Asset",75,null,2,50],
    ["Flat","Flat Fee",250,"Flat Fee",250],["Custom","Custom Cost"]];
  const {run}=setup(edl,tape,rates);
  const result=run();
  assert.equal(result.missing.length,0);
  const [tracker,summary,vendors] = reportTabs(result);
  assert.deepEqual(summary.values[0],["Source","Billable Quantity","Price per Unit","Licensing Cost",
    "Minimum Adjustment","Mastering Fees","Total","Episode Cost Notes"]);
  assert.deepEqual(summary.values.find(row=>row[0]==="Mixed").slice(1,7),
    ["1 second\n1 asset","$100.00\n$75.00",175,100,50,325]);
  assert.deepEqual(summary.values.find(row=>row[0]==="Flat").slice(1,4),["1 flat fee",250,250]);
  assert.deepEqual(summary.values.find(row=>row[0]==="Custom").slice(1,4),["2 assets","Varies by asset",50]);
  assert.deepEqual(summary.values.at(-1),["Episode total","","",475,100,50,625,""]);
  assert.deepEqual([...summary.sectionRows],[summary.values.length-1]);
  const summarySheet = sheetRequests([summary])[0].updateCells.rows;
  assert.equal(summarySheet.at(-1).values[0].userEnteredFormat.textFormat.bold,true);
  assert.equal(summarySheet[1].values[0].userEnteredFormat.textFormat,undefined);
  assert.deepEqual(vendors.values[0],tracker.values[0]);
  assert.deepEqual([...vendors.sectionRows],[1]);
  assert.equal(vendors.values[1][1],"Mixed");
  assert.equal(vendors.values[1][14],100);
  assert.deepEqual(vendors.values.slice(2).map(row=>[row[0],row[14]]),[["1",100],["2",0]]);
  assert.equal(sheetRequests([summary])[0].updateCells.rows[0].values[1].userEnteredFormat.wrapStrategy,"WRAP");
  const tabs=planCostTabs([worksheet(1,"EDL - Cleaned",0)],result).requests.filter(request=>request.addSheet);
  assert.deepEqual(tabs.map(tab=>tab.addSheet.properties.title),["COST BY SOURCE","COST TRACKER","VENDOR REPORT"]);
});

test("v1.2 summary notes column is cleared once when migrating the report", () => {
  const old = worksheet(4,"COST BY SOURCE",1,100,"COST BY SOURCE");
  const plan=planCostTabs([old],smallReport);
  const migrated=plan.requests.findIndex(request=>request.updateCells?.range?.startColumnIndex===8);
  const stamped=plan.requests.findIndex(request=>request.createDeveloperMetadata?.developerMetadata.metadataKey==="lovelyRunnerCostSummaryLayout");
  assert.ok(migrated >= 0 && stamped > migrated);
  old.developerMetadata.push({metadataKey:"lovelyRunnerCostSummaryLayout",metadataValue:"8"});
  assert.ok(!planCostTabs([old],smallReport).requests.some(request=>request.updateCells?.range?.startColumnIndex===8));
});

test("Vendor Report is optional and clears stale data when per-second usage disappears", () => {
  const prior=worksheet(6,"VENDOR REPORT",2,50,"VENDOR REPORT");
  const plan=planCostTabs([prior],smallReport);
  assert.ok(plan.requests.some(request=>request.updateCells?.range?.sheetId===6));
  const rows=plan.requests.find(request=>request.updateCells?.start?.sheetId===6).updateCells.rows;
  assert.equal(rows[1].values[1].userEnteredValue.stringValue,"No per-second usage");
  const unrelated=worksheet(7,"Vendor Report",2);
  assert.ok(!planCostTabs([unrelated],smallReport).requests.some(request=>request.updateSheetProperties?.properties.sheetId===7));
});

