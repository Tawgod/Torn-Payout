"use strict";
const {createWarResearch}=require("../railway-api/warResearch");
async function runResearchFixtures(create){
  const scope={environmentId:"test",familyId:"fam",guildId:"1",factionId:"2",registryRevision:"r1"};
  const ctx={actualTornId:"10",grants:["reports.view_extended","war.intelligence.view","war.intelligence.observation"]};
  const report=(id,members,complete=true)=>({id,scope,revision:"r"+id,kind:"historical",endedAt:"2026-12-01T00:00:00Z",opponent:"Example",completeness:complete?"complete":"partial",rosterCompleteness:complete?"complete":"unknown",members});
  const m=(id,v)=>({id,metrics:{warHits:v}});
  const rr=[report("w1",[m("10",10),m("11",20)]),report("w2",[m("10",30)])];
  const obs={scope,opponentId:"3",observationId:"o",subjectId:"20",sourceRef:"source",observedAt:"2026-12-01T00:00:00Z",revision:"o1",kind:"battle_stats_estimate",class:"derived_estimate",methodVersion:"m1",confidence:"low",lower:100,upper:200,freshness:"stale",secret:"hidden"};
  const opp={scope,opponentId:"3",recordId:"p",revision:"p1",mode:"upcoming",name:"Opponent",observations:[obs]};
  const make=(overrides={})=>create({authorize:async(c,s,cap)=>c.grants.includes(cap),loadReports:async()=>rr,loadOpponents:async()=>[opp],...overrides});
  const query={reportIds:["w1","w2"],groups:[{key:"A",memberIds:["10","11"]}],metric:"warHits",benchmark:15};
  const checks=[],check=async(name,fn)=>{try{if(!await fn())throw Error("assertion");checks.push({name,passed:true})}catch(e){checks.push({name,passed:false,error:e.message})}},denies=async fn=>{try{await fn();return false}catch{return true}};
  await check("multi-war observed mean and historical absence",async()=>{const r=await make().compare(ctx,scope,query);return r.rows[0].mean===20&&r.rows[1].notOnRoster===1&&r.groups[0].mean===20&&r.groups[0].observations===3});
  await check("partial report not counted as zero",async()=>{const r=await make({loadReports:async()=>[rr[0],report("w2",[m("10",30)],false)]}).compare(ctx,scope,query);return r.rows[0].mean===10&&r.rows[0].missing===1&&r.rows[1].unverifiedRoster===1});
  await check("unknown metric rejected",()=>denies(()=>make().compare(ctx,scope,{...query,metric:"private"})));
  await check("unauthorized comparison denied before load",async()=>{let calls=0;const w=make({loadReports:async()=>{calls++;return rr}});return await denies(()=>w.compare({...ctx,grants:[]},scope,query))&&calls===0});
  await check("cross-faction report rejected",()=>denies(()=>make({loadReports:async()=>[rr[0],{...rr[1],scope:{...scope,factionId:"4"}}]}).compare(ctx,scope,query)));
  await check("duplicate report revision selection rejected",()=>denies(()=>make({loadReports:async()=>[rr[0],rr[0]]}).compare(ctx,scope,query)));
  await check("estimate provenance, stale label, no secret",async()=>{const r=await make().opponents(ctx,scope);return r.records[0].observations[0].class==="derived_estimate"&&r.records[0].observations[0].freshness==="stale"&&!JSON.stringify(r).includes("secret")});
  await check("observation-specific deny",async()=>{const r=await make().opponents({...ctx,grants:["war.intelligence.view"]},scope);return r.records[0].observations.length===0});
  await check("foreign intelligence rejected",()=>denies(()=>make({loadOpponents:async()=>[{...opp,scope:{...scope,factionId:"4"}}]}).opponents(ctx,scope)));
  await check("wrong opponent observation rejected",()=>denies(()=>make({loadOpponents:async()=>[{...opp,observations:[{...obs,opponentId:"4"}]}]}).opponents(ctx,scope)));
  await check("past selection not mixed with upcoming",()=>denies(()=>make().opponents(ctx,scope,{mode:"past"})));
  await check("invalid estimate range rejected",()=>denies(()=>make({loadOpponents:async()=>[{...opp,observations:[{...obs,lower:300}]}]}).opponents(ctx,scope)));
  await check("no mutation",async()=>{const before=JSON.stringify({rr,opp});await make().compare(ctx,scope,query);await make().opponents(ctx,scope);return before===JSON.stringify({rr,opp})});
  return checks;
}
runResearchFixtures(createWarResearch).then(c=>{console.log(c);if(c.some(x=>!x.passed))process.exitCode=1;});
