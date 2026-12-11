"use strict";
const {FIELDS:RESPECT_FIELDS,projectRespect}=require("./respectProjection");
// Read-only stored report and intelligence projections. No collectors or game actions.
function createWarResearch({authorize,loadReports,loadOpponents}) {
  if(![authorize,loadReports,loadOpponents].every(x=>typeof x==="function"))throw Error("Trusted adapters required");
  const id=v=>typeof v==="string"&&/^[1-9]\d*$/.test(v);
  const str=v=>typeof v==="string"&&v.length>0&&v.length<=256;
  const text=v=>typeof v==="string"?v.slice(0,256):"";
  const finite=v=>typeof v==="number"&&Number.isFinite(v);
  const utc=v=>typeof v==="string"&&/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3})?Z$/.test(v)&&Number.isFinite(Date.parse(v));
  const same=(a,b)=>a&&b&&["environmentId","familyId","guildId","factionId","registryRevision"].every(k=>a[k]===b[k]);
  const metrics=["warHits","chainHits","warAssists","warLosses","warInterruptions","retaliations","chainSaves","netRespect",...RESPECT_FIELDS,"warScore","warlordHits","pushes"];
  async function gate(ctx,scope,cap,resource){
    if(!id(ctx?.actualTornId)||!id(scope?.guildId)||!id(scope?.factionId)||!["environmentId","familyId","registryRevision"].every(k=>str(scope[k]))||await authorize(ctx,scope,cap,resource)!==true)throw Error("Forbidden");
  }
  async function compare(ctx,scope,query={}){
    await gate(ctx,scope,"reports.view_extended",null);
    const {reportIds,groups,metric="warHits",benchmark=null}=query;
    if(!Array.isArray(reportIds)||reportIds.length<1||reportIds.length>50||new Set(reportIds).size!==reportIds.length||reportIds.some(x=>!str(x))||!Array.isArray(groups)||!groups.length||groups.length>20||!metrics.includes(metric)||benchmark!==null&&(!finite(benchmark)||benchmark<0))throw Error("Invalid comparison query");
    const keys=new Set(), allIds=new Set();
    for(const g of groups){
      if(!str(g.key)||keys.has(g.key)||!Array.isArray(g.memberIds)||!g.memberIds.length||g.memberIds.length>100||new Set(g.memberIds).size!==g.memberIds.length||g.memberIds.some(x=>!id(x)))throw Error("Invalid group");
      keys.add(g.key);for(const m of g.memberIds)allIds.add(m);
    }
    if(allIds.size>500)throw Error("Too many members");
    const reports=await loadReports(scope,reportIds);
    if(!Array.isArray(reports)||reports.length!==reportIds.length)throw Error("Requested reports unavailable");
    const seen=new Set(),byMember=new Map([...allIds].map(x=>[x,{id:x,values:[],missing:0,notOnRoster:0,unverifiedRoster:0}]));
    const wars=[];
    for(const r of reports){
      if(!same(r.scope,scope)||!reportIds.includes(r.id)||seen.has(r.id)||!str(r.revision)||r.kind!=="historical"||!utc(r.endedAt)||!Array.isArray(r.members)||r.members.length>500)throw Error("Invalid report scope or revision");
      await gate(ctx,scope,"reports.view_extended",{id:r.id,revision:r.revision,scope:r.scope});
      seen.add(r.id);
      const roster=new Map();
      for(const m of r.members){
        if(!id(m.id)||roster.has(m.id))throw Error("Invalid historical roster");
        roster.set(m.id,m);
      }
      const coverage=r.completeness==="complete"&&r.rosterCompleteness==="complete";
      wars.push({id:r.id,revision:r.revision,opponent:text(r.opponent),endedAt:r.endedAt,complete:coverage});
      for(const [memberId,b] of byMember){
        const m=roster.get(memberId);
        if(!m){if(coverage)b.notOnRoster++;else b.unverifiedRoster++;continue}
        const value=RESPECT_FIELDS.includes(metric)?projectRespect(r.respectBreakdownVersion,m.metrics)[metric]:m.metrics?.[metric];
        if(!coverage||!finite(value)){b.missing++;continue}
        b.values.push({reportId:r.id,value});
      }
    }
    const rows=[...byMember.values()].map(b=>{
      const total=b.values.length?b.values.reduce((s,v)=>s+v.value,0):null;
      const mean=total===null?null:total/b.values.length;
      return {...b,total,mean,observedWars:b.values.length,benchmarkDifference:benchmark===null||mean===null?null:mean-benchmark};
    });
    const map=new Map(rows.map(x=>[x.id,x]));
    return {metric,benchmark,reference:"Per observed complete member-war, not availability-adjusted; missing values are not zero",wars,rows,groups:groups.map(g=>{
      const members=g.memberIds.map(x=>map.get(x)),observations=members.reduce((s,m)=>s+m.observedWars,0),total=observations?members.reduce((s,m)=>s+(m.total??0),0):null;
      return {key:g.key,memberIds:g.memberIds.slice(),observations,total,mean:observations?total/observations:null,missing:members.reduce((s,m)=>s+m.missing+m.unverifiedRoster,0),notOnRoster:members.reduce((s,m)=>s+m.notOnRoster,0)};
    })};
  }
  async function opponents(ctx,scope,query={}){
    await gate(ctx,scope,"war.intelligence.view",null);
    const mode=query.mode||"upcoming";
    if(!["upcoming","past"].includes(mode)||query.opponentId!==undefined&&!id(query.opponentId))throw Error("Invalid opponent query");
    const records=await loadOpponents(scope,{mode,opponentId:query.opponentId});
    if(!Array.isArray(records)||records.length>100)throw Error("Bounded opponent results required");
    const out=[];
    for(const r of records){
      if(!same(r.scope,scope)||!id(r.opponentId)||!str(r.recordId)||!str(r.revision)||r.mode!==mode||query.opponentId&&r.opponentId!==query.opponentId)throw Error("Opponent resource mismatch");
      await gate(ctx,scope,"war.intelligence.view",{id:r.recordId,revision:r.revision,opponentId:r.opponentId,scope:r.scope});
      const entry={recordId:r.recordId,revision:r.revision,opponentId:r.opponentId,name:text(r.name),mode,startAt:utc(r.startAt)?r.startAt:null,endAt:utc(r.endAt)?r.endAt:null,result:["win","loss","draw","unknown"].includes(r.result)?r.result:"unknown",observations:[]};
      if(!Array.isArray(r.observations)||r.observations.length>500)throw Error("Bounded observations required");
      for(const o of r.observations){
        if(!same(o.scope,scope)||o.opponentId!==r.opponentId||!str(o.observationId)||!id(o.subjectId)||!str(o.sourceRef)||!utc(o.observedAt)||!str(o.revision))throw Error("Observation provenance mismatch");
        if(await authorize(ctx,scope,"war.intelligence.observation",{id:o.observationId,revision:o.revision,subjectId:o.subjectId,opponentId:r.opponentId,scope:o.scope})!==true)continue;
        const common={observationId:o.observationId,subjectId:o.subjectId,subjectName:text(o.subjectName),sourceRef:o.sourceRef,observedAt:o.observedAt,revision:o.revision,freshness:["fresh","stale","unknown"].includes(o.freshness)?o.freshness:"unknown"};
        if(o.kind==="battle_stats_estimate"&&o.class==="derived_estimate"&&str(o.methodVersion)&&["low","medium","high","unknown"].includes(o.confidence)){
          const lower=finite(o.lower)&&o.lower>=0?o.lower:null,upper=finite(o.upper)&&o.upper>=0?o.upper:null;
          if(lower!==null&&upper!==null&&upper<lower)throw Error("Invalid estimate range");
          entry.observations.push({...common,kind:o.kind,class:o.class,lower,upper,methodVersion:o.methodVersion,confidence:o.confidence});
        }else if(o.kind==="equipment"&&["official_observation","internal_record"].includes(o.class)){
          entry.observations.push({...common,kind:o.kind,class:o.class,itemName:text(o.itemName),verification:o.class==="official_observation"?"official":"unverified"});
        }else if(o.kind==="activity"&&["official_observation","internal_record"].includes(o.class)){
          entry.observations.push({...common,kind:o.kind,class:o.class,activity:text(o.activity),verification:o.class==="official_observation"?"official":"unverified"});
        }
      }
      out.push(entry);
    }
    return {mode,records:out,note:"Stored observations only; estimates are not confirmed stats; no live refresh or target actions."};
  }
  return {compare,opponents};
}
module.exports={createWarResearch};
