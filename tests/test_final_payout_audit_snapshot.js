"use strict";
const {prepareFinalPayoutAuditSnapshot}=require("../railway-api/finalPayoutAuditSnapshot");
function runSnapshotFixtures(prepare){
  const scope={environmentId:"test",familyId:"fam",guildId:"1",factionId:"2",registryRevision:"r"};
  const ref={id:"war",revision:"r1",sourceRevision:"s1",calculationRuleVersion:"legacy-int"};
  const header=["Member ID","Name","War Payout ($)","Bounty Refunds ($)","Misc. Adjustments ($)","Total Final Payout ($)","One-Click Pay Link","Payment Status"];
  const rows=[[10,"A",100.75,20,-5,115.75,"private-link",false],["11","B",0,0,"",0,"",true]];
  const approval={id:"approval",reportId:"war",revision:"r1",sourceRevision:"s1",environmentId:"test",factionId:"2",approvedBy:"99",approvedAt:"2026-12-01T00:00:00Z",status:"approved"};
  const obligationRefs=[{memberId:"10",obligationId:"o1",reportId:"war",reportRevision:"r1",environmentId:"test",factionId:"2",expectedAmount:115}];
  const input={scope,reportRef:ref,header,rows,approval,obligationRefs,paymentWindow:{start:"2026-12-01T00:00:00Z",end:"2026-12-02T00:00:00Z"}};
  const run=over=>prepare({...input,...over}),checks=[],check=(name,fn)=>{try{if(!fn())throw Error("assertion");checks.push({name,passed:true})}catch(e){checks.push({name,passed:false,error:e.message})}},denies=fn=>{try{fn();return false}catch{return true}};
  check("integer payment matches existing INT, no link copied",()=>{const x=run({});return x.summary.expectedTotal===115&&x.summary.fractionalRows===1&&x.report.members[0].calculation.unroundedTotal===115.75&&!JSON.stringify(x).includes("private-link")});
  check("zero payout retained",()=>run({}).report.members[1].expectedAmount===0&&run({}).report.members[1].obligationId===null);
  check("reject stale approval",()=>denies(()=>run({approval:{...approval,revision:"old"}})));
  check("reject missing obligation",()=>denies(()=>run({obligationRefs:[]})));
  check("reject wrong expected amount",()=>denies(()=>run({obligationRefs:[{...obligationRefs[0],expectedAmount:116}]})));
  check("reject zero-value obligation",()=>denies(()=>run({obligationRefs:[...obligationRefs,{...obligationRefs[0],memberId:"11",obligationId:"zero",expectedAmount:0}]})));
  check("reject mismatched totals",()=>denies(()=>run({rows:[[10,"A",100,20,-5,125,"",false],rows[1]]})));
  check("reject negative total",()=>denies(()=>run({rows:[[10,"A",0,0,-5,-5,"",false],rows[1]]})));
  check("reject duplicate recipient",()=>denies(()=>run({rows:[...rows,rows[0]]})));
  check("reject formatted currency instead of numeric cells",()=>denies(()=>run({rows:[[10,"A","$100",20,-5,115,"",false],rows[1]]})));
  check("reject duplicate header",()=>denies(()=>run({header:[...header,"Member ID"]})));
  check("reject invalid checkbox",()=>denies(()=>run({rows:[[...rows[0].slice(0,7),"TRUE"],rows[1]]})));
  check("no input mutation",()=>{const before=JSON.stringify(input);run({});return before===JSON.stringify(input)});
  return checks;
}
const checks=runSnapshotFixtures(prepareFinalPayoutAuditSnapshot);console.log(checks);if(checks.some(x=>!x.passed))process.exitCode=1;
