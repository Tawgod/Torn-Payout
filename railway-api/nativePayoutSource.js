"use strict";
const {build,attackHeaders}=require("./nativePayout");
// Inject existing trusted, scope-enforcing server adapters. No new Torn API
// key, client-supplied URL, archive write, or payment action.
function createNativePayoutSource({authorize,readTorn,readWarehouse}){
  if(![authorize,readTorn,readWarehouse].every(x=>typeof x==="function"))throw Error("Trusted source adapters required");
  const id=v=>{const s=String(v??"");if(!/^[1-9]\d{0,15}$/.test(s))throw Error("Invalid report ID");return s;};
  const entries=(v,label)=>{if(!v||typeof v!=="object"||Array.isArray(v)||!Object.keys(v).length)throw Error("Missing "+label);return Object.entries(v);};
  const ts=v=>{const t=new Date(v);if(!Number.isFinite(t.getTime()))throw Error("Invalid attack timestamp");return t.toISOString();};
  const num=v=>{if(typeof v!=="number"||!Number.isFinite(v))throw Error("Missing numeric official report evidence");return v;};
  // PostgreSQL NUMERIC values arrive as decimal strings on the ROB wire.
  const wireNumber=v=>{if(typeof v==="string"&&/^-?\d+(?:\.\d+)?$/.test(v))v=Number(v);if(typeof v!=="number"||!Number.isFinite(v)||Math.abs(v)>Number.MAX_SAFE_INTEGER)throw Error("Missing or invalid numeric attack evidence");return v;};
  async function load(ctx,scope,request){
    if(!ctx?.actualTornId||!scope?.factionId||!scope.environmentId||!scope.guildId||!scope.familyId||!scope.registryRevision)throw Error("Trusted scope required");
    const factionId=id(scope.factionId);
    if(!["40664","46442"].includes(factionId)||!["war","chain"].includes(request?.mode))throw Error("Invalid report scope");
    if(request.factionId&&String(request.factionId)!==factionId)throw Error("Faction mismatch");
    if(await authorize(ctx,scope,"reports.view_raw",null)!==true||await authorize(ctx,scope,"reports.simulate",null)!==true)throw Error("Forbidden");
    const start=Date.parse(request.start),end=Date.parse(request.end);
    if(!Number.isFinite(start)||!Number.isFinite(end)||end<=start||end-start>90*86400000)throw Error("Invalid report window");
    const chainIds=(request.chainIds||[]).map(id);
    if(!chainIds.length||chainIds.length>20||new Set(chainIds).size!==chainIds.length)throw Error("Select distinct official chain reports (max 20)");
    const warId=request.mode==="war"?id(request.warId):"";
    if(request.mode==="chain"&&request.warId)throw Error("Paid chain cannot specify a war");
    const basic=await readTorn(scope,{scope:"faction",id:"",selections:"basic"});
    if(id(basic.ID??basic.id??basic.faction_id)!==factionId)throw Error("Roster faction mismatch");
    const roster=entries(basic.members,"roster").map(([k,m])=>({id:id(k),name:m.name}));
    let warReport=null,opponentId="",warEnd=null;
    if(warId){
      const response=await readTorn(scope,{scope:"torn",id:warId,selections:"rankedwarreport"});
      const war=response.rankedwarreport,fac=war?.factions;
      const keys=entries(fac,"war factions").map(([k])=>id(k));
      if(keys.length!==2||!keys.includes(factionId))throw Error("War report faction mismatch");
      opponentId=keys.find(k=>k!==factionId);
      warReport={id:warId,factionId,opponentId,members:entries(fac[factionId].members,"war members").map(([k,m])=>({id:id(k),name:m.name,attacks:num(m.attacks),score:num(m.score)}))};
      const ended=Number(war.war?.end??war.end);if(Number.isFinite(ended)&&ended>0)warEnd=new Date(ended*1000).toISOString();
    }
    const chainReports=[];
    for(const chainId of chainIds){
      const c=(await readTorn(scope,{scope:"torn",id:chainId,selections:"chainreport"})).chainreport;
      if(!c||id(c.factionID??c.faction_id??c.faction?.id)!==factionId)throw Error("Chain faction mismatch");
      const cs=Number(c.start)*1000,ce=Number(c.end)*1000;
      if(!Number.isFinite(cs)||!Number.isFinite(ce)||cs<start||ce>end||ce<cs)throw Error("Chain report outside selected window");
      chainReports.push({id:chainId,factionId,members:entries(c.members,"chain members").map(([k,m])=>({id:id(k),respect:num(m.respect),leave:num(m.leave),mug:num(m.mug),hosp:num(m.hosp)}))});
    }
    const attacks=[attackHeaders.slice()],seen=new Set();
    let cursor=null;
    for(let i=0;i<20;i++){
      const page=await readWarehouse(scope,{from:Math.floor(start/1000),to:Math.ceil(end/1000),limit:5000,...(cursor?{cursor_started:cursor.started,cursor_id:cursor.attack_id}:{})});
      if(!page||page.ok!==true||page.source!=="rob_shared_attack_warehouse"||String(page.faction_id)!==factionId||!Array.isArray(page.attacks))throw Error("Warehouse scope or contract mismatch");
      for(const a of page.attacks){
        if(a.modifiers_complete!==true)throw Error("Incomplete attack modifiers");
        const ended=Date.parse(a.ended_at);if(!Number.isFinite(ended))throw Error("Invalid attack timestamp");if(ended<start||ended>end)continue;
        attacks.push([id(a.attack_id),ts(a.started_at),ts(a.ended_at),a.attacker_id??"",a.attacker_name||"Unknown",a.attacker_faction_id??"",a.defender_id??"",a.defender_name||"Unknown",a.defender_faction_id??"",a.result,wireNumber(a.respect_gain),wireNumber(a.fair_fight),wireNumber(a.war_bonus),wireNumber(a.retaliation),wireNumber(a.group_attack),wireNumber(a.overseas),wireNumber(a.chain_bonus),wireNumber(a.warlord_bonus),wireNumber(a.respect_loss)]);
        if(attacks.length>50001)throw Error("Attack window too large");
      }
      if(!page.next_cursor){
        if(await authorize(ctx,scope,"reports.view_raw",null)!==true||await authorize(ctx,scope,"reports.simulate",null)!==true)throw Error("Forbidden");
        const input={schema:"rob-native-payout-v1",mode:request.mode,factionId,start:new Date(start).toISOString(),end:new Date(end).toISOString(),warId,opponentId,warEnd,roster,warReport,chainReports,attacks,rules:request.rules};
        return {input,metrics:build(input),coverage:"not_certified"};
      }
      cursor=page.next_cursor;
      const key=String(cursor.started)+"|"+id(cursor.attack_id);
      if(!Number.isFinite(Date.parse(cursor.started))||seen.has(key))throw Error("Warehouse cursor repeated");
      seen.add(key);
    }
    throw Error("Warehouse pagination incomplete");
  }
  return {load};
}
module.exports={createNativePayoutSource};
