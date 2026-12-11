const fs=require("node:fs"),vm=require("node:vm"),assert=require("node:assert/strict");
const ctx=vm.createContext({SETTINGS:{dashboardSheet:"Dashboard",payoutSheet:"Payouts",finalSheet:"Final Payout"},TEST_CALC_RECEIPT:"calc",TEST_WORKSPACE_MODE:"mode",Utilities:{getUuid:()=>"revision"},testCurrentRdReceipt_:()=>({rows:3,importId:"x"}),testReadPayoutWindow_:()=>({start:1,end:2}),testReportSelection_:()=>({war:"123"})});
const sheets={Dashboard:{getRange:r=>({getValue:()=>r==="I13"?100:20})},Payouts:{getLastRow:()=>3,getLastColumn:()=>22,getRange:(r,c,n,w)=>({getValues:()=>[[],[],["1","A"]]})}, "Final Payout":{getLastRow:()=>2,getRange:(r,c,n,w)=>{assert.equal(w,6);return {getValues:()=>[[],[1,"A",100,0,0,100]]}}}};
ctx.requireTestFactionContext_=()=>({ss:{getSheetByName:n=>sheets[n]},spec:{id:"40664"},props:{getProperty:k=>k==="calc"?"x":null}});
vm.runInContext(fs.readFileSync("TEST Website Export.gs","utf8"),ctx);
const data=ctx.buildTestPayoutComparisonExport_();
assert.equal(data.factionId,"40664");assert.equal(data.pool,100);assert.equal(data.receipt.calculated,true);assert.equal(data.receipt.coverage,"not_certified");assert.equal(data.finalPayout[1].length,6);
assert.ok(!JSON.stringify(data).includes("token"));
console.log("TEST export scope and private field checks passed");
