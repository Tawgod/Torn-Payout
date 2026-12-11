"use strict";
const {FIELDS:RESPECT_FIELDS,projectRespect}=require("./respectProjection");
// Isolated candidate. Inject trusted server adapters only; no live routes or effects.
function createRealWarWorkspace({authorize, loadReport, loadHistory, loadOwnBalance}) {
  if (![authorize,loadReport,loadHistory,loadOwnBalance].every(f=>typeof f==="function")) throw Error("Trusted adapters required");
  const id=v=>typeof v==="string"&&/^[1-9][0-9]*$/.test(v);
  const num=v=>typeof v==="number"&&Number.isFinite(v);
  const money=v=>num(v)?v:null;
  const label=v=>typeof v==="string"?v:"";
  const metricKeys=["warHits","warAssists","warLosses","warInterruptions","chainHits","chainSaves","retaliations","netRespect","warAbroadHits","warScore","tier1Saves","tier2Saves","tier3Saves","warlordHits","pushes"];
  const tabs=[["dashboard","reports.view"],["payouts","reports.view"],["final-payouts","reports.view_extended"],["expenses","reports.view_extended"],["raw-data","reports.view_raw"],["participation","reports.view_extended"],["simulation","reports.simulate"],["criteria","reports.edit"],["history","reports.view"]];
  const scopeEqual=(a,b)=>a&&b&&["environmentId","familyId","guildId","factionId","registryRevision"].every(k=>a[k]===b[k]);
  const validScope=s=>s&&id(s.guildId)&&id(s.factionId)&&["environmentId","familyId","registryRevision"].every(k=>typeof s[k]==="string"&&s[k].length>0);
  const members=r=>{
    if(!Array.isArray(r.members)||r.members.length>500)throw Error("Invalid member projection");
    const seen=new Set();
    return r.members.map(m=>{
      if(!id(m.id)||seen.has(m.id))throw Error("Invalid or duplicate member");
      seen.add(m.id);
      return m;
    });
  };
  const publicMember=m=>({name:label(m.name),estimatedPayout:money(m.estimatedPayout),warHits:money(m.metrics?.warHits),chainHits:money(m.metrics?.chainHits)});
  const detail=m=>({id:m.id,...publicMember(m),metrics:Object.fromEntries(metricKeys.map(k=>[k,money(m.metrics?.[k])])),warPayout:money(m.warPayout),bountyRefund:money(m.bountyRefund),adjustment:money(m.adjustment),finalPayout:money(m.finalPayout),paymentStatus:["unverified","verified","partial","unknown"].includes(m.paymentStatus)?m.paymentStatus:"unknown"});
  function validReport(r,scope){
    if(!r||!scopeEqual(r.scope,scope)||typeof r.revision!=="string"||!r.revision||!["current","historical"].includes(r.kind))throw Error("Report scope/revision mismatch");
    return r;
  }
  function simulation(r,rows,weights){
    if(r.completeness!=="complete"||r.freshness!=="fresh"||!num(r.pool)||r.pool<0)throw Error("Simulation requires complete current calculation inputs");
    if(!r.weights||typeof r.weights!=="object"||!weights||typeof weights!=="object"||Array.isArray(weights))throw Error("Weights unavailable");
    const keys=Object.keys(r.weights);
    if(!keys.length||keys.some(k=>!metricKeys.includes(k))||Object.keys(weights).some(k=>!keys.includes(k)))throw Error("Invalid weight metric");
    const effective={...r.weights,...weights};
    if(Object.values(effective).some(v=>!num(v)||v<0||v>1000))throw Error("Invalid weight");
    const scores=rows.map(m=>{
      if(!keys.every(k=>num(m.metrics?.[k])&&m.metrics[k]>=0))throw Error("Incomplete simulation metrics");
      return keys.reduce((s,k)=>s+m.metrics[k]*effective[k],0);
    });
    const total=scores.reduce((a,b)=>a+b,0);
    if(!num(total)||total<=0)throw Error("No positive contribution");
    return {label:"Hypothetical weight-only preview; not payable; exact Sheet parity pending",revision:r.revision,weights:effective,pool:r.pool,rows:rows.map((m,i)=>({id:m.id,name:label(m.name),baseline:money(m.estimatedPayout),estimate:r.pool*(scores[i]/total),delta:num(m.estimatedPayout)?r.pool*(scores[i]/total)-m.estimatedPayout:null}))};
  }
  function comparison(rows,ids,metric,version){
    if(![...metricKeys,...RESPECT_FIELDS].includes(metric)||!Array.isArray(ids)||ids.length>100||new Set(ids).size!==ids.length||ids.some(v=>!id(v)))throw Error("Invalid comparison");
    const selected=ids.map(v=>rows.find(m=>m.id===v));
    if(selected.some(v=>!v))throw Error("Member outside report");
    const value=m=>RESPECT_FIELDS.includes(metric)?projectRespect(version,m.metrics)[metric]:money(m.metrics?.[metric]);
    const observed=rows.map(value).filter(num);
    const mean=observed.length?observed.reduce((s,v)=>s+v,0)/observed.length:null;
    return {metric,reference:"Faction report mean; descriptive, not a performance judgment",mean,observedCount:observed.length,rows:(selected.length?selected:rows).map(m=>({id:m.id,name:label(m.name),value:value(m),difference:mean!==null&&num(value(m))?value(m)-mean:null}))};
  }
  async function view(ctx,scope,request={}){
    if(!ctx||!id(ctx.actualTornId)||!validScope(scope))throw Error("Invalid trusted context");
    const allowed=async(cap,resource)=>await authorize(ctx,scope,cap,resource)===true;
    const tab=request.tab||"dashboard";
    const spec=tabs.find(t=>t[0]===tab);
    if(!spec||!await allowed("reports.view",null)||!await allowed(spec[1],null))throw Error("Forbidden");
    const visible=[];
    for(const t of tabs)if(await allowed(t[1],null))visible.push(t[0]);
    if(tab==="history"){
      const records=await loadHistory(scope,ctx.actualTornId);
      if(!Array.isArray(records)||records.length>100)throw Error("Invalid history");
      const history=[];
      for(const rec of records){
        validReport(rec,scope);
        if(rec.kind!=="historical"||!rec.published||!await allowed("reports.view",rec))continue;
        const own=members(rec).find(m=>m.id===ctx.actualTornId);
        history.push({id:label(rec.id),opponent:label(rec.opponent),endedAt:label(rec.endedAt),revision:rec.revision,ownPayout:money(own?.finalPayout),ownPaymentStatus:own?detail(own).paymentStatus:"unknown"});
      }
      return {tab,visible,history};
    }
    const r=validReport(await loadReport(scope,request.reportId||null),scope);
    if(!await allowed(spec[1],r))throw Error("Forbidden resource");
    if(r.kind==="historical"&&!r.published&&!await allowed("reports.view_extended",r))throw Error("Unpublished");
    const rows=members(r);
    const base={tab,visible,report:{id:label(r.id),opponent:label(r.opponent),revision:r.revision,kind:r.kind,observedAt:label(r.observedAt),completeness:label(r.completeness),freshness:label(r.freshness),status:r.published?"published":"provisional"}};
    if(tab==="dashboard"||tab==="payouts"){
      // Explicitly approved member transparency projection, never a raw sheet.
      if(!await allowed("reports.view_transparency",r))throw Error("Transparency projection unavailable");
      const summary={totalHits:money(r.totalHits),payoutPool:money(r.pool)};
      if(tab==="dashboard")return {...base,summary,members:rows.map(m=>({...publicMember(m),respect:projectRespect(r.respectBreakdownVersion,m.metrics)}))};
      const showBonus=request.showBonus===true||request.showBonus==="1";
      return {...base,summary,showBonus,members:rows.map(m=>{
        const p=projectRespect(r.respectBreakdownVersion,m.metrics),net=money(m.metrics?.netRespect);
        const reconciled=net!==null&&p.rawRespect!==null&&p.bonusRespect!==null&&Math.abs(p.rawRespect+p.bonusRespect-net)<=1e-6*Math.max(1,Math.abs(net));
        // Do not send milestone or gross respect in the payout projection.
        const respect={rawRespect:reconciled?p.rawRespect:null,netRespect:net};
        if(showBonus)respect.bonusRespect=reconciled?p.bonusRespect:null;
        return {...publicMember(m),respect};
      })};
    }
    if(tab==="final-payouts")return {...base,members:rows.map(detail)};
    if(tab==="expenses")return {...base,expenses:(Array.isArray(r.expenses)?r.expenses:[]).slice(0,500).map(e=>({category:label(e.category),amount:money(e.amount)}))};
    if(tab==="raw-data"){
      if(!Array.isArray(r.attacks)||r.attacks.length>500)throw Error("Bounded raw page unavailable");
      return {...base,nextCursor:label(r.nextCursor),attacks:r.attacks.map(a=>({id:label(a.id),startedAt:label(a.startedAt),endedAt:label(a.endedAt),attacker:label(a.attacker),defender:label(a.defender),result:label(a.result),respect:money(a.respect),chainBonus:money(a.chainBonus),respectBreakdown:projectRespect(r.respectBreakdownVersion,a.respectBreakdown)}))};
    }
    if(tab==="participation")return {...base,comparison:comparison(rows,request.memberIds||[],request.metric||"warHits",r.respectBreakdownVersion)};
    if(tab==="simulation")return {...base,simulation:simulation(r,rows,request.weights||{})};
    // Criteria read-only candidate: no save, publish, payment or Sheet effects.
    return {...base,criteria:Object.fromEntries(Object.entries(r.weights||{}).filter(([k,v])=>metricKeys.includes(k)&&num(v))),editingEnabled:false};
  }
  async function homeCards(ctx,scope){
    if(!ctx||!id(ctx.actualTornId)||!validScope(scope))throw Error("Invalid trusted context");
    const result={recentPayout:null,bankBalance:null};
    if(await authorize(ctx,scope,"reports.view",null)===true){
      const h=await view(ctx,scope,{tab:"history"});
      // Source order is not authority: choose latest valid timestamp among published reports.
      const sorted=h.history.filter(x=>x.ownPayout!==null&&Number.isFinite(Date.parse(x.endedAt))).sort((a,b)=>Date.parse(b.endedAt)-Date.parse(a.endedAt));
      result.recentPayout=sorted[0]||null;
    }
    if(await authorize(ctx,scope,"banking.own.read",{ownerId:ctx.actualTornId})===true){
      const b=await loadOwnBalance(scope,ctx.actualTornId);
      if(b&&scopeEqual(b.scope,scope)&&b.ownerId===ctx.actualTornId)result.bankBalance={amount:money(b.amount),observedAt:label(b.observedAt),freshness:label(b.freshness)};
    }
    return result;
  }
  return {view,homeCards};
}
module.exports={createRealWarWorkspace};
