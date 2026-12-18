import test from "node:test";
import assert from "node:assert/strict";
import { readPreviousLegal, legalEntities, legalRows } from "./legal-engine.mjs";
import { readTape, prepare } from "./cost-engine.mjs";

const events = [
  {id:1,assetId:"FOR7ARC0001",arc:"FOR7ARC0001",archival:true,vendor:"Old Source",dstIn:"01:00:00:00",dstOut:"01:00:05:00"},
  {id:2,assetId:"FOR7ARC0001",arc:"FOR7ARC0001",archival:true,vendor:"Old Source",dstIn:"01:02:00:00",dstOut:"01:02:04:00"},
  {id:3,assetId:"FOR7ARC0002",arc:"FOR7ARC0002",archival:true,vendor:"Old Source",dstIn:"01:03:00:00",dstOut:"01:03:03:00"}
];
const assets = new Map([
  ["FOR7ARC0001",{assetId:"FOR7ARC0001",arc:"FOR7ARC0001",vendor:"Old Source",classification:""}],
  ["FOR7ARC0002",{assetId:"FOR7ARC0002",arc:"FOR7ARC0002",vendor:"Old Source",classification:""}]
]);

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

test("source and ARC edits flow to Legal Flags with cut type and Fair Use show timecodes",()=>{
  const overrides = new Map([
    ["source:old source",{sourceName:"Reviewed Source",classification:"Fair Use",flag:"FU"}],
    ["FOR7ARC0001",{classification:"Fair Use",flag:"FU",showIn:"01:00:00:00, 01:02:00:00",showOut:"01:00:05:00, 01:02:04:00"}],
    ["FOR7ARC0002",{classification:"Public Domain",flag:"PD"}]
  ]);
  const output = legalRows(events,assets,[],overrides,"Fine Cut");
  const sourceRow = output.rows.find(row=>row[0]==="Reviewed Source"&&!row[1]);
  const arc1 = output.rows.find(row=>row[1]==="FOR7ARC0001");
  const arc2 = output.rows.find(row=>row[1]==="FOR7ARC0002");
  assert.equal(sourceRow[2],"Fair Use");
  assert.equal(arc1[0],"Reviewed Source");
  assert.equal(arc1[4],"Fine Cut");
  assert.equal(arc1[5],"01:00:00:00, 01:02:00:00");
  assert.equal(arc1[6],"01:00:05:00, 01:02:04:00");
  assert.equal(arc2[2],"Public Domain");
  assert.equal(output.rows[0][0],"Source");
  assert.equal(output.colors.length,output.rows.length);
});

test("Rough Cut ignores prior approvals and defaults to E plus Tape Log Licensing Status",()=>{
  const oldApproval = readPreviousLegal([
    ["Source","ARC","Legal Flag","Legal Response","Cut Type"],
    ["Old Source","FOR7ARC0001","Approved at RC","Approved","Rough Cut"]
  ]);
  const licensedAssets = new Map([...assets].map(([id,asset])=>[id,{...asset,licensingStatus:"Licensed for series"}]));
  const rough = legalRows(events,licensedAssets,oldApproval,new Map(),"Rough Cut");
  assert.equal(rough.rows.find(row=>row[1]==="FOR7ARC0001")[3],"E - Licensed for series");
  const fine = legalRows(events,licensedAssets,oldApproval,new Map(),"Fine Cut");
  assert.equal(fine.rows.find(row=>row[1]==="FOR7ARC0001")[3],"Approved at RC");
  const approvalWithoutStatus = legalRows([events[0]],new Map([["FOR7ARC0001",{...assets.get("FOR7ARC0001"),licensingStatus:""}]]),oldApproval,new Map(),"Fine Cut");
  assert.equal(approvalWithoutStatus.rows.find(row=>row[1]==="FOR7ARC0001")[3],"Approved at RC");
  assert.equal(approvalWithoutStatus.requiredMissing,0);
});

test("blank Licensing Status requires a manually entered Legal Flag",()=>{
  const oneEvent = [events[0]];
  const oneAsset = new Map([["FOR7ARC0001",{...assets.get("FOR7ARC0001"),licensingStatus:""}]]);
  const pending = legalRows(oneEvent,oneAsset,[],new Map(),"Rough Cut");
  assert.equal(pending.rows.find(row=>row[1]==="FOR7ARC0001")[3],"* REQUIRED - enter Legal Flag");
  assert.ok(pending.requiredMissing > 0);
  const completed = legalRows(oneEvent,oneAsset,[],new Map([
    ["source:old source",{flag:"Reviewed manually"}],
    ["FOR7ARC0001",{flag:"Reviewed manually"}]
  ]),"Rough Cut");
  assert.equal(completed.requiredMissing,0);
});

test("source-level classification and flag default to ARCs while ARC overrides take precedence",()=>{
  const overrides = new Map([
    ["source:old source",{classification:"Public Domain",flag:"E - Source level terms"}],
    ["FOR7ARC0001",{classification:"Fair Use",flag:"FU"}]
  ]);
  const result = legalRows(events,assets,[],overrides,"Rough Cut");
  const arc1 = result.rows.find(row=>row[1]==="FOR7ARC0001");
  const arc2 = result.rows.find(row=>row[1]==="FOR7ARC0002");
  assert.equal(arc1[2],"Fair Use");
  assert.equal(arc1[3],"FU");
  assert.equal(arc2[2],"Public Domain");
  assert.equal(arc2[3],"E - Source level terms");
  assert.equal(result.requiredMissing,0);
});

test("Tape Log Licensing Status is available to Legal Flag defaults",()=>{
  const tape = readTape([
    ["ARC Number","Final File Name","Vendor/Source","Licensing Status"],
    ["FOR7ARC0001","FOR7ARC0001_LIC_F.mov","Example Source","Worldwide, all media"]
  ]);
  assert.equal(tape.get("FOR7ARC0001")[0].licensingStatus,"Worldwide, all media");
  const prepared = prepare([{assetId:"FOR7ARC0001",arc:"FOR7ARC0001",archival:true,reel:"FOR7ARC0001_LIC_F.mov",vendor:""}],tape,[],new Map());
  assert.equal(prepared.get("FOR7ARC0001").licensingStatus,"Worldwide, all media");
});

test("Fine Cut conflicts block automatic approval and require an explicit flag",()=>{
  const previous = readPreviousLegal([
    ["Source","ARC","Legal Flag","Legal Response","Cut Type"],
    ["Old Source","FOR7ARC0001","Approved at RC","Approved","Rough Cut"],
    ["Old Source","FOR7ARC0001","Denied","Denied","Rough Cut"]
  ]);
  const oneEvent=[events[0]], oneAsset=new Map([["FOR7ARC0001",{...assets.get("FOR7ARC0001"),licensingStatus:"Licensed"}]]);
  const result=legalRows(oneEvent,oneAsset,previous,new Map(),"Fine Cut");
  assert.match(result.rows.find(row=>row[1]==="FOR7ARC0001")[3],/^\* REQUIRED - resolve conflicting/);
  assert.ok(result.requiredMissing>0);
});

test("a contradictory approval and response in one historical record is treated as a conflict",()=>{
  const previous=readPreviousLegal([
    ["Source","ARC","Legal Flag","Legal Response","Cut Type"],
    ["Old Source","FOR7ARC0001","Approved at RC","Denied","Rough Cut"]
  ]);
  const review=legalEntities([events[0]],assets,previous,new Map()).arcs[0];
  assert.equal(review.conflict,true);
  const result=legalRows([events[0]],assets,previous,new Map(),"Fine Cut");
  assert.match(result.rows.find(row=>row[1]==="FOR7ARC0001")[3],/^\* REQUIRED - resolve conflicting/);
});
