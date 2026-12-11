const assert=require("node:assert/strict"),{createNativePayoutSource}=require("../railway-api/nativePayoutSource");
const scope={environmentId:"test",guildId:"1",familyId:"f",registryRevision:"1",factionId:"40664"},ctx={actualTornId:"2"};
const request={mode:"chain",start:"2026-12-12T00:00:00Z",end:"2026-12-12T01:00:00Z",chainIds:["10"],rules:{tierSeconds:[180,120,60],pushWindows:[]}};
const attack={attack_id:1,started_at:request.start,ended_at:"2026-12-12T00:01:00Z",attacker_id:2,attacker_name:"A",attacker_faction_id:40664,defender_id:3,defender_faction_id:9,result:"Hospitalized",respect_gain:2,respect_loss:0,fair_fight:1,war_bonus:1,retaliation:1,group_attack:1,overseas:1,chain_bonus:1,warlord_bonus:1,modifiers_complete:true};
const adapters={authorize:async()=>true,readTorn:async(s,r)=>r.selections==="basic"?{ID:40664,members:{"2":{name:"A"}}}:{chainreport:{factionID:40664,start:1797033600,end:1797033660,members:{"2":{respect:2,leave:1,mug:0,hosp:0}}}},readWarehouse:async()=>({ok:true,source:"rob_shared_attack_warehouse",faction_id:40664,attacks:[attack]})};
// Use fixture UTC window directly, avoiding a fixed calendar conversion.
const old=adapters.readTorn;adapters.readTorn=async(s,r)=>{const x=await old(s,r);if(x.chainreport){x.chainreport.start=Date.parse(request.start)/1000;x.chainreport.end=Date.parse(request.end)/1000;}return x;};
(async()=>{const a=await createNativePayoutSource(adapters).load(ctx,scope,request);assert.equal(a.metrics.rows[0].metrics.chainHits,1);assert.equal(a.coverage,"not_certified");
await assert.rejects(()=>createNativePayoutSource({...adapters,authorize:async()=>false}).load(ctx,scope,request),/Forbidden/);
await assert.rejects(()=>createNativePayoutSource({...adapters,readWarehouse:async()=>({ok:true,source:"rob_shared_attack_warehouse",faction_id:46442,attacks:[]})}).load(ctx,scope,request),/scope/);
await assert.rejects(()=>createNativePayoutSource(adapters).load(ctx,scope,{...request,warId:"99"}),/cannot/);
const wire={...attack,started_at:"2026-12-12T00:00:00.123456+00:00",ended_at:"2026-12-12T00:01:00.123456+00:00"};
for(const k of ["respect_gain","respect_loss","fair_fight","war_bonus","retaliation","group_attack","overseas","chain_bonus","warlord_bonus"])wire[k]=String(attack[k]);
wire.warlord_bonus="0.000";
const read=async row=>({ok:true,source:"rob_shared_attack_warehouse",faction_id:40664,attacks:[row]});
const decimal=await createNativePayoutSource({...adapters,readWarehouse:()=>read(wire)}).load(ctx,scope,request);
assert.equal(decimal.input.attacks[1][10],2);assert.equal(decimal.input.attacks[1][17],0);assert.equal(decimal.metrics.rows[0].metrics.warlordHits,0);
for(const value of [null,"","NaN"," 1 ","1e2"])await assert.rejects(()=>createNativePayoutSource({...adapters,readWarehouse:()=>read({...wire,respect_gain:value})}).load(ctx,scope,request),/numeric attack evidence/);
console.log("13 native source adapter assertions passed");})().catch(e=>{console.error(e);process.exitCode=1});
