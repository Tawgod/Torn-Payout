const assert=require("node:assert/strict");
const n=require("../railway-api/nativePayout");
const {createNativeDraftHistory,createPgDraftRepository}=require("../railway-api/nativeDraftHistory");
const scope={environmentId:"test",familyId:"family",guildId:"1",factionId:"40664",registryRevision:"r1"},ctx={actualTornId:"9"};
const start="2026-12-12T00:00:00Z",end="2026-12-12T01:00:00Z";
const input={schema:"rob-native-payout-v1",mode:"chain",factionId:"40664",start,end,roster:[{id:"1",name:"A"}],chainReports:[{id:"10",factionId:"40664",members:[{id:"1",respect:2,leave:1,mug:0,hosp:0}]}],attacks:[n.attackHeaders,[1,start,"2026-12-12T00:01:00Z",1,"A",40664,3,"Other",9,"Hospitalized",2,1,1,1,1,1,1,0,0]],rules:{tierSeconds:[180,120,60],pushWindows:[]}};
const request={sourceRevision:"source1",expectedRevision:0,weights:Object.fromEntries(n.metrics.map(k=>[k,k==="chainHits"?1:0])),finance:{revenue:100,expenses:[],cutFraction:0},refunds:{"1":5}};
let records=[],fetches=0;
const repository={append:async(s,k,v,snapshot,actor)=>{if(records.length!==v)return null;const item={reportKey:k,revision:v+1,snapshot:JSON.parse(JSON.stringify(snapshot)),actorId:actor};records.push(item);return item;},get:async(s,k,v)=>records.find(r=>r.reportKey===k&&r.revision===v),list:async()=>records.map(r=>({reportKey:r.reportKey,revision:r.revision}))};
const adapters={authorize:async()=>true,loadSourceReceipt:async()=>{fetches++;return {scope,revision:"source1",input}},repository};
(async()=>{
 const history=createNativeDraftHistory(adapters);
 const one=await history.save(ctx,scope,request);assert.equal(one.reportKey,"chain:10");assert.equal(one.snapshot.preview.total,105);
 assert.equal(one.snapshot.coverage,"not_certified");assert.equal(one.snapshot.sourceDigest.length,64);assert.equal(Object.hasOwn(one.snapshot,"attacks"),false);
 await assert.rejects(()=>history.save(ctx,scope,request),/conflict/);
 const two=await history.save(ctx,scope,{...request,expectedRevision:1,finance:{revenue:200,expenses:[],cutFraction:0}});assert.equal(two.revision,2);
 const before=fetches;assert.equal((await history.recall(ctx,scope,"chain:10",1)).snapshot.preview.total,105);assert.equal(fetches,before);
 assert.equal((await history.list(ctx,scope)).length,2);
 await assert.rejects(()=>createNativeDraftHistory({...adapters,authorize:async(c,s,cap)=>cap!=="reports.edit"}).save(ctx,scope,request),/Forbidden/);
 await assert.rejects(()=>history.save(ctx,{...scope,factionId:"46442"},request),/mismatch/);
 await assert.rejects(()=>history.recall(ctx,{...scope,factionId:"46442"},"chain:10",1),/scope/);
 await assert.rejects(()=>history.save(ctx,scope,{...request,refunds:{"99":1}}),/member/);
 const calls=[];const pg=createPgDraftRepository({query:async(sql,params)=>{calls.push({sql,params});return {rows:[]}}});
 assert.equal(await pg.append(scope,"chain:10",0,one.snapshot,"9"),null);
 await pg.get(scope,"chain:10",1);await pg.list(scope,25);
 for(const c of calls){assert.deepEqual(c.params.slice(0,5),["test","family","1","40664","r1"]);assert.ok(!/\b(UPDATE|DELETE)\b/.test(c.sql))}
 assert.match(calls[0].sql,/ON CONFLICT DO NOTHING/);assert.match(calls[0].sql,/MAX\(revision\)/);
 console.log("Native draft immutable revision, no raw duplication, conflict, recall, authorization and SQL contract fixtures passed");
})().catch(e=>{console.error(e);process.exitCode=1});
