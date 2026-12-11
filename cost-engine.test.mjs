import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { CLASSES, COLORS, arcOf, calculate, fpsFrom, frames, key, prepare, readEdl, readTape, readVendors } from "./cost-engine.mjs";
import { reportTabs, sheetRequests } from "./cost-sheet.mjs";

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
    ["Flat",null,null,null,null,2500,null,60,"Confirmed"],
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
  assert.equal(requests[0].updateCells.rows[3].values[17].userEnteredValue.numberValue,75);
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

