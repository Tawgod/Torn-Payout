const assert=require("node:assert/strict");
const fs=require("node:fs"),vm=require("node:vm");
const ctx=vm.createContext({});
vm.runInContext(fs.readFileSync("Payout Math.gs","utf8"),ctx);
const f=ctx.payoutRespectBreakdown_;
function close(a,b){assert.ok(Math.abs(a-b)<1e-9)}
for(const scale of [null,undefined,0,1,1.25,1.75,2]){
 const p=f(10.69,scale);
 close(p.unscaledRespect,10.69/(scale>0?scale:1));
 close(p.unscaledRespect+p.bonusRespect,10.69);
 assert.equal(p.baseRespect,10.69);
 assert.equal(p.milestoneRespect,0);
}
let total=0;
for(const v of [10,20,40,80,160,320,640,1280,2560,5120,10240,20480,40960]){
 const p=f(v,v);assert.equal(p.unscaledRespect,0);assert.equal(p.bonusRespect,0);
 assert.equal(p.milestoneRespect,v);assert.equal(p.baseRespect,0);total+=p.milestoneRespect;
}
assert.equal(total,81910);
assert.equal(f(0,10).isMilestone,false);
assert.equal(f(-1,10).bonusRespect,0);
assert.equal(f(5,3).baseRespect,5);
const dash=fs.readFileSync("Dashboard.gs","utf8"),calc=fs.readFileSync("Calculator.gs","utf8");
assert.ok(dash.includes("totalBonusRespectToStrip += respectParts.milestoneRespect"));
assert.ok(calc.includes("stats[e.aId].res -= respectParts.milestoneRespect"));
assert.ok(fs.readFileSync("Web Portal Bridge.gs","utf8").includes('respect_breakdown_version: "chain-scale-v2"'));
console.log("Respect decomposition and legacy weight compatibility passed.");
