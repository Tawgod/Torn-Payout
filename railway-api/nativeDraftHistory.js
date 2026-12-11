"use strict";
const crypto=require("node:crypto");
const native=require("./nativePayout");
const {prepareDraft}=require("./payoutPreparation");
const str=v=>typeof v==="string"&&v.length>0&&v.length<=256;
const id=v=>typeof v==="string"&&/^[1-9]\d{0,15}$/.test(v);
const same=(a,b)=>a&&b&&["environmentId","familyId","guildId","factionId","registryRevision"].every(k=>a[k]===b[k]);
const validKey=v=>typeof v==="string"&&v.length<=1800&&/^(?:war:[1-9]\d{0,15}|chain:[1-9]\d{0,15}(?:,[1-9]\d{0,15})*)$/.test(v);
const canonical=v=>Array.isArray(v)?v.map(canonical):v&&typeof v==="object"?Object.fromEntries(Object.keys(v).sort().map(k=>[k,canonical(v[k])])):v;
const digest=v=>crypto.createHash("sha256").update(JSON.stringify(canonical(v))).digest("hex");
const RULE_VERSION="native-payout-v1/2026-12-11-wire";
function scopeCheck(ctx,s){
  if(!id(ctx?.actualTornId)||!id(s?.guildId)||!id(s?.factionId)||!["40664","46442"].includes(s.factionId)||!["environmentId","familyId","registryRevision"].every(k=>str(s[k])))throw Error("Trusted payout scope required");
}
function reportKey(metrics){
  return metrics.mode==="war"?"war:"+metrics.warId:"chain:"+[...metrics.chainIds].sort((a,b)=>Number(a)-Number(b)).join(",");
}
function safeMoneyMap(value,rows,label){
  if(value===undefined)return {};
  if(!value||typeof value!=="object"||Array.isArray(value)||Object.keys(value).some(k=>!rows.some(r=>r.id===k)))throw Error("Invalid "+label+" member");
  for(const n of Object.values(value))if(typeof n!=="number"||!Number.isFinite(n)||Math.abs(n)>Number.MAX_SAFE_INTEGER||(label==="refund"&&n<0))throw Error("Invalid "+label+" amount");
  return value;
}
// Store immutable *drafts*, not obligations, approvals, or payment confirmations.
// The source receipt must be issued/read by the existing trusted server adapter.
// Never accept a browser-supplied source body as a server receipt.
function createNativeDraftHistory({authorize,loadSourceReceipt,repository}){
  if(typeof authorize!=="function"||typeof loadSourceReceipt!=="function"||!repository||!["append","get","list"].every(k=>typeof repository[k]==="function"))throw Error("Trusted draft adapters required");
  const allowed=async(ctx,s,cap,ref)=>{if(await authorize(ctx,s,cap,ref)!==true)throw Error("Forbidden");};
  async function save(ctx,s,request){
    scopeCheck(ctx,s);
    await allowed(ctx,s,"reports.edit",null);await allowed(ctx,s,"reports.view_raw",null);
    if(!str(request?.sourceRevision)||!Number.isSafeInteger(request.expectedRevision)||request.expectedRevision<0||request.expectedRevision>=2147483647)throw Error("Source and expected revision required");
    const receipt=await loadSourceReceipt(ctx,s,request.sourceRevision);
    if(!same(receipt?.scope,s)||receipt.revision!==request.sourceRevision||String(receipt.input?.factionId)!==s.factionId)throw Error("Source receipt mismatch");
    const raw=JSON.stringify(receipt.input);
    if(Buffer.byteLength(raw)>20*1024*1024)throw Error("Source package too large");
    const metrics=native.build(receipt.input),key=reportKey(metrics);
    if(!validKey(key))throw Error("Invalid report identity");
    const ref={id:key,revision:String(request.expectedRevision),sourceRevision:receipt.revision};
    await allowed(ctx,s,"reports.edit",ref);
    const weights=request.weights;
    if(!weights||typeof weights!=="object"||Array.isArray(weights)||Object.keys(weights).length!==native.metrics.length||!native.metrics.every(k=>Object.hasOwn(weights,k)))throw Error("All metric weights required");
    const finance=request.finance;
    if(!finance||!Array.isArray(finance.expenses)||finance.expenses.length>100||finance.expenses.some(e=>!str(e?.category)))throw Error("Bounded expense inputs required");
    const financial=native.pool(finance),refunds=safeMoneyMap(request.refunds,metrics.rows,"refund"),adjustments=safeMoneyMap(request.adjustments,metrics.rows,"adjustment");
    const rows=metrics.rows.map(r=>({...r,bountyRefund:refunds[r.id]??0,adjustment:adjustments[r.id]??0}));
    const preview=prepareDraft({revision:receipt.revision,completeness:"complete",freshness:"fresh",pool:financial.pool,weights},rows,{});
    const snapshot={scope:{...s},reportKey:key,state:"draft",sourceRevision:receipt.revision,sourceDigest:digest(receipt.input),calculationRuleVersion:RULE_VERSION,mode:metrics.mode,warId:metrics.warId,chainIds:metrics.chainIds,window:metrics.window,attackCount:metrics.attackCount,coverage:"not_certified",rules:receipt.input.rules,financial,finance:{revenue:finance.revenue,expenses:financial.expenses,cutFraction:finance.cutFraction,maxCut:finance.maxCut??null},weights:preview.weights,rows,preview,warnings:metrics.warnings,milestoneTotal:metrics.milestoneTotal};
    // Keep calculation inputs/results and a digest, not a second raw attack archive.
    if(Buffer.byteLength(JSON.stringify(snapshot))>2*1024*1024)throw Error("Draft too large");
    await allowed(ctx,s,"reports.edit",ref);await allowed(ctx,s,"reports.view_raw",ref);
    const result=await repository.append(s,key,request.expectedRevision,snapshot,ctx.actualTornId);
    if(!result)throw Error("Draft revision conflict; reopen the latest report");
    return result;
  }
  async function recall(ctx,s,key,revision){
    scopeCheck(ctx,s);
    if(!validKey(key)||!Number.isSafeInteger(revision)||revision<=0)throw Error("Exact draft revision required");
    const ref={id:key,revision:String(revision)};
    await allowed(ctx,s,"reports.edit",ref);
    const result=await repository.get(s,key,revision);
    if(!result)return null;
    if(result.reportKey!==key||result.revision!==revision||!same(result.snapshot?.scope,s)||result.snapshot.state!=="draft")throw Error("Draft scope mismatch");
    await allowed(ctx,s,"reports.edit",ref);
    return result;
  }
  async function list(ctx,s,limit=25){
    scopeCheck(ctx,s);await allowed(ctx,s,"reports.edit",null);
    if(!Number.isSafeInteger(limit)||limit<1||limit>100)throw Error("Invalid history limit");
    const result=await repository.list(s,limit);
    const visible=[];
    for(const r of result)if(validKey(r.reportKey)&&await authorize(ctx,s,"reports.edit",{id:r.reportKey,revision:String(r.revision)})===true)visible.push(r);
    return visible;
  }
  return {save,recall,list};
}
// Existing Payout PostgreSQL pool; the separate additive migration must be
// applied and tested before mounting. No DDL or other side effects at startup.
function createPgDraftRepository(pool){
  if(!pool||typeof pool.query!=="function")throw Error("Existing PostgreSQL pool required");
  const args=s=>[s.environmentId,s.familyId,s.guildId,s.factionId,s.registryRevision];
  const map=r=>r?{reportKey:r.report_key,revision:Number(r.revision),savedAt:r.saved_at,actorId:String(r.actor_id),snapshot:r.snapshot}:null;
  async function append(s,key,expected,snapshot,actor){
    const r=await pool.query(
      "INSERT INTO payout_native_draft_revisions (environment_id,family_id,guild_id,faction_id,registry_revision,report_key,revision,actor_id,snapshot) "+
      "SELECT $1,$2,$3,$4,$5,$6,$7::integer+1,$8,$9::jsonb WHERE COALESCE((SELECT MAX(revision) FROM payout_native_draft_revisions WHERE environment_id=$1 AND family_id=$2 AND guild_id=$3 AND faction_id=$4 AND registry_revision=$5 AND report_key=$6),0)=$7::integer "+
      "ON CONFLICT DO NOTHING RETURNING report_key,revision,saved_at,actor_id,snapshot",
      [...args(s),key,expected,actor,JSON.stringify(snapshot)]);
    return map(r.rows[0]);
  }
  async function get(s,key,revision){
    const r=await pool.query("SELECT report_key,revision,saved_at,actor_id,snapshot FROM payout_native_draft_revisions WHERE environment_id=$1 AND family_id=$2 AND guild_id=$3 AND faction_id=$4 AND registry_revision=$5 AND report_key=$6 AND revision=$7",[...args(s),key,revision]);
    return map(r.rows[0]);
  }
  async function list(s,limit){
    const r=await pool.query("SELECT report_key,revision,saved_at,snapshot->>'mode' AS mode,snapshot->>'sourceRevision' AS source_revision FROM (SELECT DISTINCT ON (report_key) report_key,revision,saved_at,snapshot FROM payout_native_draft_revisions WHERE environment_id=$1 AND family_id=$2 AND guild_id=$3 AND faction_id=$4 AND registry_revision=$5 ORDER BY report_key,revision DESC) latest ORDER BY saved_at DESC,report_key LIMIT $6",[...args(s),limit]);
    return r.rows.map(x=>({reportKey:x.report_key,revision:Number(x.revision),savedAt:x.saved_at,mode:x.mode,sourceRevision:x.source_revision}));
  }
  return {append,get,list};
}
module.exports={createNativeDraftHistory,createPgDraftRepository};
