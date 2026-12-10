"use strict";
const {createRealWarOperations,renderRealWarOperations}=require("../railway-api/realWarOperations");
async function runOperationFixtures(create,render){
  const scope={environmentId:"test",familyId:"fam",guildId:"1",factionId:"2",registryRevision:"r1"};
  const ctx={actualTornId:"10",grants:["reports.view","reports.reconcile.view","reports.view_extended","war.intelligence.view"]};
  let loads=0;
  const inputs={scope,report:{id:"war",revision:"r1",environmentId:"test",factionId:"2"},evidence:{transactions:[{eventId:"x",recipientId:"10",payerId:"20",amount:100,occurredAt:"2026-12-01T00:00:00Z",private:"secret"}]}};
  const audit={complete:false,coverageComplete:true,reportId:"war",reportRevision:"r1",evidenceRevision:"e1",allocationRevision:"a1",totals:{expected:100,verified:0,outstanding:100,overpaid:0},rows:[{name:"<script>",expectedAmount:100,verifiedAmount:0,difference:-100,status:"needs_review",checkboxDisagrees:false,evidenceIds:[],candidateIds:["x"]}],issues:[]};
  const make=(overrides={})=>create({workspace:{view:async()=>({tab:"dashboard",visible:["dashboard"]}),homeCards:()=>null},research:{compare:async()=>({metric:"warHits",groups:[],rows:[],wars:[]}),opponents:async(_c,_s,q)=>({mode:q.mode,records:[],note:"stored"})},authorize:async(c,s,cap)=>c.grants.includes(cap),loadAuditInputs:async()=>{loads++;return inputs},auditCompletedPayout:()=>audit,...overrides});
  const checks=[],check=async(name,fn)=>{try{if(!await fn())throw Error("assertion");checks.push({name,passed:true})}catch(e){checks.push({name,passed:false,error:e.message})}},denies=async fn=>{try{await fn();return false}catch{return true}};
  const q={tab:"audit",reportId:"war",revision:"r1"};
  await check("member audit forbidden before load",async()=>{const before=loads;return await denies(()=>make().view({...ctx,grants:["reports.view"]},scope,q))&&loads===before});
  await check("audit resource binding",()=>denies(()=>make().view(ctx,scope,{...q,revision:"wrong"})));
  await check("audit without pinned revision denied",()=>denies(()=>make().view(ctx,scope,{tab:"audit",reportId:"war"})));
  await check("audit candidate projection strips private",async()=>{const v=await make().view(ctx,scope,q);return v.audit.candidateEvidence[0].amount===100&&!JSON.stringify(v).includes("secret")});
  await check("audit revoked after load denied",async()=>{let decisions=0;return denies(()=>make({authorize:async(c,s,cap,res)=>cap!=="reports.reconcile.view"||!res||++decisions===1}).view(ctx,scope,q))});
  await check("base tab includes authorized extras",async()=>{const v=await make().view(ctx,scope);return v.visible.includes("audit")&&v.visible.includes("past-opponents")});
  await check("historical comparison dispatch",async()=>!!(await make().view(ctx,scope,{tab:"historical-participation"})).comparison);
  await check("past opponent dispatch",async()=>(await make().view(ctx,scope,{tab:"past-opponents"})).intelligence.mode==="past");
  await check("render escaped and incomplete",async()=>{const v=await make().view(ctx,scope,q),html=render(v,()=>"<p>base</p>");return !html.includes("<script>")&&html.includes("&lt;script&gt;")&&html.includes("Audit incomplete")&&html.includes("not counted as payments")});
  return checks;
}
runOperationFixtures(createRealWarOperations,renderRealWarOperations).then(c=>{console.log(c);if(c.some(x=>!x.passed))process.exitCode=1;});
