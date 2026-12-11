const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const math = fs.readFileSync("Payout Math.gs", "utf8");
const ctx = vm.createContext({});
vm.runInContext(math, ctx);
const breakdown = ctx.payoutRespectBreakdown_;
for (const scale of [null,undefined,0,1,1.75,2]) {
  const p=breakdown(10.69,scale);
  assert.equal(p.baseRespect,10.69);
  assert.equal(p.bonusRespect,0);
  assert.equal(p.isMilestone,false);
}
let total=0;
for(const value of [10,20,40,80,160,320,640,1280,2560,5120,10240,20480,40960]){
  const p=breakdown(value,value);
  assert.equal(p.baseRespect,0);
  assert.equal(p.bonusRespect,value);
  assert.equal(p.isMilestone,true);
  total+=p.bonusRespect;
}
assert.equal(total,81910);
assert.equal(breakdown(0,100).isMilestone,false);
assert.equal(breakdown(-1,10).bonusRespect,0);
assert.equal(breakdown(5,3).baseRespect,5);
const dash=fs.readFileSync("Dashboard.gs","utf8");
const awards=fs.readFileSync("Awards.gs","utf8");
const bridge=fs.readFileSync("Web Portal Bridge.gs","utf8");
const calc=fs.readFileSync("Calculator.gs","utf8");
assert.ok(dash.includes("payoutRespectBreakdown_(respect, cBonus).baseRespect"));
assert.ok(dash.includes("if (respectParts.isMilestone)"));
assert.ok(awards.includes("if (respectParts.isMilestone) bonusHits.push"));
assert.ok(bridge.includes("if (respectParts.isMilestone)"));
assert.ok(calc.includes("stats[e.aId].res -= respectParts.bonusRespect"));
assert.ok(!dash.includes("respect / (cBonus > 1 ? cBonus : 1)"));
assert.ok(!awards.includes("respect / (cBonus > 1 ? cBonus : 1)"));
console.log("Milestone respect fixture and consumer wiring passed.");
