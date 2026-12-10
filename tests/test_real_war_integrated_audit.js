"use strict";
const modules=Object.assign({},require("../railway-api/realWarWorkspace"),require("../railway-api/realWarWorkspaceView"),require("../railway-api/completedPayoutAudit"),require("../railway-api/warResearch"),require("../railway-api/realWarOperations"),require("../railway-api/finalPayoutAuditSnapshot"));
async function runIntegratedRealWarFixtures(modules){
  const {prepareFinalPayoutAuditSnapshot,auditCompletedPayout,createRealWarWorkspace,createWarResearch,createRealWarOperations,renderRealWarOperations,renderRealWarWorkspace}=modules;
  const scope={environmentId:"test",familyId:"family",guildId:"1",factionId:"2",registryRevision:"r1"};
  const ctx={actualTornId:"10",grants:["reports.view","reports.view_transparency","reports.view_extended","reports.reconcile.view","war.intelligence.view","war.intelligence.observation"]};
  const reportRef={id:"war",revision:"rev1",sourceRevision:"sheet1",calculationRuleVersion:"legacy-int"};
  const paymentWindow={start:"2026-12-01T00:00:00Z",end:"2026-12-02T00:00:00Z"};
  const snapshot=prepareFinalPayoutAuditSnapshot({scope,reportRef,header:["Member ID","Name","War Payout ($)","Bounty Refunds ($)","Misc. Adjustments ($)","Total Final Payout ($)","Payment Status"],rows:[["10","A",100.5,0,0,100.5,true],["11","B",50,0,0,50,false],["12","C",0,0,0,0,false]],approval:{id:"ap1",reportId:"war",revision:"rev1",sourceRevision:"sheet1",environmentId:"test",factionId:"2",approvedBy:"99",approvedAt:paymentWindow.start,status:"approved"},obligationRefs:[{memberId:"10",obligationId:"o1",reportId:"war",reportRevision:"rev1",environmentId:"test",factionId:"2",expectedAmount:100},{memberId:"11",obligationId:"o2",reportId:"war",reportRevision:"rev1",environmentId:"test",factionId:"2",expectedAmount:50}],paymentWindow});
  const t=(eventId,recipientId,amount)=>({eventId,recipientId,amount,environmentId:"test",factionId:"2",payerId:"99",source:"official_giveFunds",sourceRevision:"official1",direction:"faction_to_member",occurredAt:paymentWindow.start});
  const a=(eventId,memberId,amount,obligationId)=>({eventId,memberId,amount,obligationId,allocationId:"a"+eventId,reportId:"war",reportRevision:"rev1",factionId:"2",environmentId:"test",status:"confirmed"});
  const evidence={environmentId:"test",factionId:"2",revision:"e1",availability:"available",completeness:"complete",coverage:{...paymentWindow,gaps:[]},transactions:[t("tx1","10",100),t("tx2","11",50)]};
  const allocations={environmentId:"test",factionId:"2",revision:"l1",completeness:"complete",records:[a("tx1","10",100,"o1")]};
  const report={scope,id:"war",revision:"rev1",kind:"historical",published:true,endedAt:paymentWindow.start,opponent:"Example",completeness:"complete",rosterCompleteness:"complete",freshness:"fresh",pool:150,totalHits:20,members:[{id:"10",name:"A",metrics:{warHits:10},estimatedPayout:100,finalPayout:100},{id:"11",name:"B",metrics:{warHits:10},estimatedPayout:50,finalPayout:50},{id:"12",name:"C",metrics:{warHits:0},estimatedPayout:0,finalPayout:0}]};
  const authorize=async(c,s,cap)=>s.factionId==="2"&&c.grants.includes(cap);
  const workspace=createRealWarWorkspace({authorize,loadReport:async()=>report,loadHistory:async()=>[report],loadOwnBalance:async()=>null});
  const research=createWarResearch({authorize,loadReports:async()=>[report],loadOpponents:async()=>[{scope,opponentId:"3",recordId:"opp",revision:"opp1",name:"Example",mode:"past",observations:[]}]});
  const make=(l=allocations)=>createRealWarOperations({workspace,research,auditCompletedPayout,authorize,loadAuditInputs:async()=>({...snapshot,evidence,allocations:l})});
  const q={tab:"audit",reportId:"war",revision:"rev1"};
  const checks=[],check=async(name,f)=>{try{if(!await f())throw Error("assertion failed");checks.push({name,passed:true})}catch(e){checks.push({name,passed:false,error:e.message})}};
  await check("sheet snapshot to actual audit to rendered exception",async()=>{const v=await make().view(ctx,scope,q);const html=renderRealWarOperations(v,renderRealWarWorkspace);return !v.audit.complete&&v.audit.totals.verified===100&&v.audit.candidateEvidence[0].eventId==="tx2"&&html.includes("Audit incomplete")});
  await check("all verified after confirmed allocation; zero has no obligation",async()=>{const v=await make({...allocations,records:[...allocations.records,a("tx2","11",50,"o2")]}).view(ctx,scope,q);return v.audit.complete&&v.audit.rows[2].status==="no_payment_due"&&renderRealWarOperations(v,renderRealWarWorkspace).includes("All expected payouts verified")});
  await check("base current member transparency cannot expose audit",async()=>{const member={actualTornId:"10",grants:["reports.view","reports.view_transparency"]};const v=await make().view(member,scope,{tab:"payouts",reportId:"war"});return v.members.length===3&&!v.visible.includes("audit")&&!renderRealWarOperations(v,renderRealWarWorkspace).includes("Payout audit")});
  await check("actual historical comparison",async()=>{const v=await make().view(ctx,scope,{tab:"historical-participation",reportIds:["war"],groups:[{key:"Squad",memberIds:["10","12"]}]});return v.comparison.groups[0].mean===5&&renderRealWarOperations(v,renderRealWarWorkspace).includes("Squad")});
  await check("actual opponent history view",async()=>{const v=await make().view(ctx,scope,{tab:"past-opponents"});return v.intelligence.records[0].opponentId==="3"&&renderRealWarOperations(v,renderRealWarWorkspace).includes("Example")});
  return checks;
}
runIntegratedRealWarFixtures(modules).then(c=>{console.log(c);if(c.some(x=>!x.passed))process.exitCode=1;});
