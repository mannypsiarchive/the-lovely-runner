import test from "node:test";
import assert from "node:assert/strict";
import { readPreviousLegal, readGenericLegalFlags, legalEntities, legalRows, LEGAL_CLASSES } from "./legal-engine.mjs";
import { readTape, prepare } from "./cost-engine.mjs";

const events = [
  {id:3,event:"3",assetId:"FOR7ARC0002",arc:"FOR7ARC0002",archival:true,reel:"shot-c.mov",vendor:"Old Source",dstIn:"01:03:00:00",dstOut:"01:03:03:00"},
  {id:1,event:"1",assetId:"FOR7ARC0001",arc:"FOR7ARC0001",archival:true,reel:"shot-a.mov",vendor:"Old Source",dstIn:"01:00:00:00",dstOut:"01:00:05:00"},
  {id:2,event:"2",assetId:"FOR7ARC0001",arc:"FOR7ARC0001",archival:true,reel:"shot-b.mov",vendor:"Old Source",dstIn:"01:02:00:00",dstOut:"01:02:04:00"}
];
const assets = new Map([
  ["FOR7ARC0001",{assetId:"FOR7ARC0001",arc:"FOR7ARC0001",vendor:"Old Source",classification:""}],
  ["FOR7ARC0002",{assetId:"FOR7ARC0002",arc:"FOR7ARC0002",vendor:"Old Source",classification:""}]
]);
const eventRow = (rows,arc,event) => rows.find(row=>row[0]===event);

test("reads legal history and gives exact ARC responses precedence over source history",()=>{
  const previous = readPreviousLegal([
    ["Source","ARC","Legal Flag","Approval Status","Historical Legal Notes"],
    ["Old Source","","PD","Approved","Source-wide approval"],
    ["Old Source","FOR7ARC0001","FU","Approved with limits","ARC-specific approval"],
    ["Old Source","FOR7ARC0001","FU","Denied","Conflicting response"]
  ]);
  assert.equal(previous.length,3);
  const review = legalEntities(events,assets,previous,new Map());
  const arc1 = review.arcs.find(row=>row.arc==="FOR7ARC0001");
  const arc2 = review.arcs.find(row=>row.arc==="FOR7ARC0002");
  assert.equal(arc1.history.length,2);
  assert.equal(arc1.conflict,true);
  assert.equal(arc2.history.length,1);
  assert.equal(arc2.priorFlag,"PD");
  assert.equal(arc2.classification,"Public Domain");
});

test("source and clip edits produce an EDL-ordered legal flags table",()=>{
  const overrides = new Map([
    ["source:old source",{sourceName:"Reviewed Source",classification:"Fair Use Material",flag:"GENERIC FU"}],
    ["FOR7ARC0001",{classification:"Fair Use Material",flag:"FU"}],
    ["FOR7ARC0002",{classification:"Public Domain Material",flag:"PD"}]
  ]);
  const output = legalRows(events,assets,[],overrides,"Fine Cut");
  assert.deepEqual(output.rows[0], ["Num","File Name","Source","Time In","Time Out","Legal Flag","Legal Flag Response","Source Link"]);
  assert.deepEqual(output.rows.slice(1).map(row=>row[0]),["1","2","3"]);
  const arc1 = eventRow(output.rows,"FOR7ARC0001","1");
  const arc2 = eventRow(output.rows,"FOR7ARC0001","2");
  const arc3 = eventRow(output.rows,"FOR7ARC0002","3");
  assert.equal(arc1[2],"Fair Use - Reviewed Source");
  assert.equal(arc1[5],"FU");
  assert.equal(arc1[6],"");
  assert.equal(arc1[3],"01:00:00:00");
  assert.equal(arc2[4],"01:02:04:00");
  assert.equal(arc3[2],"Public Domain - Reviewed Source");
  assert.equal(output.colors.length,output.rows.length);
});

test("Rough Cut uses Generic Legal Flag first, then Tape Log Licensing Status; Fine Cut applies historical approvals",()=>{
  const oldApproval = readPreviousLegal([
    ["Source","ARC","Legal Flag","Legal Response","Cut Type"],
    ["Old Source","FOR7ARC0001","Approved at RC","Approved","Rough Cut"]
  ]);
  const licensedAssets = new Map([...assets].map(([id,asset])=>[id,{...asset,licensingStatus:"Licensed for series"}]));
  const generic = new Map([["old source","Vendors List generic"]]);
  const roughGeneric = legalRows(events,licensedAssets,oldApproval,new Map(),"Rough Cut",generic);
  assert.equal(eventRow(roughGeneric.rows,"FOR7ARC0001","1")[5],"Vendors List generic");
  const roughLicense = legalRows(events,licensedAssets,oldApproval,new Map(),"Rough Cut");
  assert.equal(eventRow(roughLicense.rows,"FOR7ARC0001","1")[5],"E - Licensed for series");
  const fine = legalRows(events,licensedAssets,oldApproval,new Map(),"Fine Cut",generic);
  assert.equal(eventRow(fine.rows,"FOR7ARC0001","1")[5],"Approved at RC");
  assert.equal(eventRow(fine.rows,"FOR7ARC0001","1")[6].includes("Approved"),true);
});

test("missing source-level Generic Legal Flag and Licensing Status requires manual entry",()=>{
  const oneEvent = [events[1]];
  const oneAsset = new Map([["FOR7ARC0001",{...assets.get("FOR7ARC0001"),licensingStatus:""}]]);
  const pending = legalRows(oneEvent,oneAsset,[],new Map(),"Rough Cut");
  assert.equal(pending.rows[1][5],"* REQUIRED - enter Legal Flag");
  assert.equal(pending.requiredMissing,1);
  const completed = legalRows(oneEvent,oneAsset,[],new Map([
    ["source:old source",{flag:"Reviewed manually"}]
  ]),"Rough Cut");
  assert.equal(completed.requiredMissing,0);
});

test("source classification and Legal Flag are inherited while clip overrides remain optional",()=>{
  const overrides = new Map([
    ["source:old source",{classification:"Public Domain Material",flag:"E - Source level terms"}],
    ["FOR7ARC0001",{classification:"Fair Use Material",flag:"FU"}]
  ]);
  const result = legalRows(events,assets,[],overrides,"Rough Cut");
  const arc1 = eventRow(result.rows,"FOR7ARC0001","1");
  const arc2 = eventRow(result.rows,"FOR7ARC0002","3");
  assert.equal(arc1[2],"Fair Use - Old Source");
  assert.equal(arc1[5],"FU");
  assert.equal(arc2[2],"Public Domain - Old Source");
  assert.equal(arc2[5],"E - Source level terms");
  assert.equal(result.requiredMissing,0);
  assert.deepEqual(LEGAL_CLASSES,["A+E Materials Release","Public Domain Material","Fair Use Material","Third Party Agreement"]);
});

test("Generic Legal Flag is read from column E of Vendors List",()=>{
  const flags=readGenericLegalFlags([
    ["Vendor Name","Code","Status","Notes","Generic Legal Flag"],
    ["Example Source","EX","Active","","E - Licensing status"]
  ]);
  assert.equal(flags.get("example source"),"E - Licensing status");
});

test("Tape Log Licensing Status flows through the tracker reader and asset preparation",()=>{
  const tape = readTape([
    ["ARC Number","Final File Name","Vendor/Source","Licensing Status"],
    ["FOR7ARC0001","FOR7ARC0001_LIC_F.mov","Example Source","Worldwide, all media"]
  ]);
  assert.equal(tape.get("FOR7ARC0001")[0].licensingStatus,"Worldwide, all media");
  const prepared = prepare([{id:1,assetId:"FOR7ARC0001",arc:"FOR7ARC0001",archival:true,reel:"FOR7ARC0001_LIC_F.mov",vendor:""}],tape,[],new Map());
  assert.equal(prepared.get("FOR7ARC0001").licensingStatus,"Worldwide, all media");
});

test("unassigned sources may be ignored as non-archival without creating a legal flag blocker",()=>{
  const unassignedEvents=[{...events[0],assetId:"unknown-reel",arc:"",vendor:""}];
  const unassignedAssets=new Map([["unknown-reel",{assetId:"unknown-reel",vendor:"",skip:true,licensingStatus:""}]]);
  const overrides=new Map([["source:unassigned source",{ignoreNonArchival:true}]]);
  const result=legalRows(unassignedEvents,unassignedAssets,[],overrides,"Rough Cut");
  assert.equal(result.rows.length,1);
  assert.equal(result.requiredMissing,0);
});

test("Rough Cut leaves Legal Flag Response blank and Fine Cut carries history without separate history columns",()=>{
  const previous=readPreviousLegal([["Source","ARC","Legal Flag","Legal Response","Historical Legal Notes"],
    ["Old Source","FOR7ARC0001","Approved at RC","Approved","Approved with limits"]]);
  const rough=legalRows([events[1]],assets,previous,new Map(),"Rough Cut");
  const fine=legalRows([events[1]],assets,previous,new Map(),"Fine Cut");
  assert.equal(rough.rows[1][6],"");
  assert.match(fine.rows[1][6],/Approved with limits/);
  assert.equal(fine.rows[0].length,8);
});

test("Fine Cut conflicts and contradictory historical responses need an explicit source flag",()=>{
  const previous = readPreviousLegal([
    ["Source","ARC","Legal Flag","Legal Response","Cut Type"],
    ["Old Source","FOR7ARC0001","Approved at RC","Approved","Rough Cut"],
    ["Old Source","FOR7ARC0001","Denied","Denied","Rough Cut"]
  ]);
  const oneEvent=[events[1]], oneAsset=new Map([["FOR7ARC0001",{...assets.get("FOR7ARC0001"),licensingStatus:"Licensed"}]]);
  const result=legalRows(oneEvent,oneAsset,previous,new Map(),"Fine Cut");
  assert.match(result.rows[1][5],/^\* REQUIRED - resolve conflicting/);
  assert.equal(result.requiredMissing,1);
  const contradictory=readPreviousLegal([
    ["Source","ARC","Legal Flag","Legal Response","Cut Type"],
    ["Old Source","FOR7ARC0001","Approved at RC","Denied","Rough Cut"]
  ]);
  assert.equal(legalEntities(oneEvent,oneAsset,contradictory,new Map()).arcs[0].conflict,true);
});
