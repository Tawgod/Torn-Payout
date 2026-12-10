"use strict";
// Composes existing isolated workspace with audit and research views. Not mounted.
function createRealWarOperations({workspace,research,auditCompletedPayout,authorize,loadAuditInputs}){
  if(!workspace||typeof workspace.view!=="function"||!research||typeof research.compare!=="function"||typeof research.opponents!=="function"||![auditCompletedPayout,authorize,loadAuditInputs].every(f=>typeof f==="function"))throw Error("Trusted adapters required");
  const id=v=>typeof v==="string"&&/^[1-9]\d*$/.test(v);
  const str=v=>typeof v==="string"&&v.length>0&&v.length<=256;
  const same=(a,b)=>a&&b&&["environmentId","familyId","guildId","factionId","registryRevision"].every(k=>a[k]===b[k]);
  const extra=[["audit","reports.reconcile.view"],["historical-participation","reports.view_extended"],["upcoming-opponents","war.intelligence.view"],["past-opponents","war.intelligence.view"]];
  async function view(ctx,scope,request={}){
    if(!id(ctx?.actualTornId)||!id(scope?.guildId)||!id(scope?.factionId)||!["environmentId","familyId","registryRevision"].every(k=>str(scope[k])))throw Error("Invalid trusted context");
    const allowed=async(cap,resource)=>await authorize(ctx,scope,cap,resource)===true;
    if(!await allowed("reports.view",null))throw Error("Forbidden");
    const tab=request.tab||"dashboard";
    const chosen=extra.find(t=>t[0]===tab);
    const extraVisible=[];
    for(const [name,cap] of extra)if(await allowed(cap,null))extraVisible.push(name);
    if(!chosen){
      const model=await workspace.view(ctx,scope,request);
      return {...model,visible:[...new Set([...(model.visible||[]),...extraVisible])]};
    }
    if(!extraVisible.includes(tab))throw Error("Forbidden");
    // Keep navigation independent from the report's availability.
    const baseTabs=[["dashboard","reports.view"],["payouts","reports.view"],["final-payouts","reports.view_extended"],["expenses","reports.view_extended"],["raw-data","reports.view_raw"],["participation","reports.view_extended"],["simulation","reports.simulate"],["criteria","reports.edit"],["history","reports.view"]];
    const visible=[];
    for(const [name,cap] of baseTabs)if(await allowed(cap,null))visible.push(name);
    visible.push(...extraVisible);
    if(tab==="audit"){
      if(!str(request.reportId)||!str(request.revision))throw Error("Exact finalized report revision required");
      const ref={id:request.reportId,revision:request.revision,scope};
      if(!await allowed(chosen[1],ref))throw Error("Forbidden report");
      const inputs=await loadAuditInputs(scope,ref);
      if(!same(inputs?.scope,scope)||inputs.report?.id!==ref.id||inputs.report?.revision!==ref.revision||inputs.report.factionId!==scope.factionId||inputs.report.environmentId!==scope.environmentId)throw Error("Audit report mismatch");
      const result=auditCompletedPayout(inputs);
      if(!await allowed(chosen[1],ref))throw Error("Forbidden report");
      const candidates=new Set(result.rows.flatMap(r=>r.candidateIds));
      // Keep possible evidence separate from verified payments. No raw news text, keys or payment links.
      const candidateEvidence=inputs.evidence.transactions.filter(t=>candidates.has(t.eventId)).map(t=>({eventId:t.eventId,recipientId:t.recipientId,amount:t.amount,payerId:t.payerId,occurredAt:t.occurredAt}));
      return {tab,visible,audit:{...result,candidateEvidence}};
    }
    if(tab==="historical-participation")return {tab,visible,comparison:await research.compare(ctx,scope,request)};
    return {tab,visible,intelligence:await research.opponents(ctx,scope,{mode:tab==="upcoming-opponents"?"upcoming":"past",opponentId:request.opponentId})};
  }
  return {view,homeCards:workspace.homeCards};
}
function renderRealWarOperations(model,renderBase){
  const esc=v=>String(v??"—").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const cash=v=>typeof v==="number"&&Number.isFinite(v)?"$"+v.toLocaleString("en-US",{maximumFractionDigits:2}):"—";
  const labels={"dashboard":"Dashboard","payouts":"Payouts","final-payouts":"Final payouts","expenses":"Expenses","raw-data":"Raw data","participation":"Participation","simulation":"Weight simulator","criteria":"Payout criteria","history":"History","audit":"Payout audit","historical-participation":"Historical participation","upcoming-opponents":"Upcoming opponents","past-opponents":"Past opponents"};
  const extra=["audit","historical-participation","upcoming-opponents","past-opponents"];
  const nav=`<nav aria-label="Real War views">${(model.visible||[]).filter(k=>Object.hasOwn(labels,k)).map(k=>`<a${k===model.tab?' aria-current="page"':''} href="?tab=${encodeURIComponent(k)}">${labels[k]}</a>`).join(" · ")}</nav>`;
  const table=(headers,rows)=>`<div class="rw-scroll"><table><thead><tr>${headers.map(h=>`<th scope="col">${esc(h)}</th>`).join("")}</tr></thead><tbody>${rows.map(r=>`<tr>${r.map(c=>`<td>${esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
  if(!extra.includes(model.tab))return nav+renderBase(model);
  let body="";
  if(model.tab==="audit"){
    const a=model.audit;
    body=`<h3>Completed payout audit</h3><p>${a.complete?"All expected payouts verified":"Audit incomplete — review discrepancies"}</p><p>Report ${esc(a.reportId)} · Revision ${esc(a.reportRevision)} · Evidence ${esc(a.evidenceRevision)} · Allocation ${esc(a.allocationRevision)} · Coverage ${a.coverageComplete?"complete":"not verified"}</p>${table(["Expected","Verified","Outstanding","Overpaid"],[[cash(a.totals.expected),cash(a.totals.verified),cash(a.totals.outstanding),cash(a.totals.overpaid)]])}${table(["Member","Expected","Verified","Difference","Status","Checkbox mismatch","Evidence"],a.rows.map(r=>[r.name,cash(r.expectedAmount),cash(r.verifiedAmount),cash(r.difference),r.status,r.checkboxDisagrees?"Yes":"No",r.evidenceIds.join(", ")]))}<h4>Possible matches — not counted as payments</h4>${table(["Transaction","Recipient","Payer","Amount","UTC"],(a.candidateEvidence||[]).map(t=>[t.eventId,t.recipientId,t.payerId,cash(t.amount),t.occurredAt]))}<h4>Evidence exceptions</h4>${table(["Issue","Reference"],a.issues.map(i=>[i.code,i.ref]))}<p>Read-only. Correct discrepancies manually through authorized Banking workflows. Never retry an uncertain payment blindly.</p>`;
  }else if(model.tab==="historical-participation"){
    const c=model.comparison;
    body=`<h3>Historical participation</h3><p>${esc(c.metric)} · ${esc(c.reference)}</p>${table(["Group","Observed member-wars","Total","Mean","Missing","Not on roster"],c.groups.map(g=>[g.key,g.observations,g.total,g.mean,g.missing,g.notOnRoster]))}${table(["Member ID","Observed wars","Total","Mean","Missing","Not on roster","Unknown roster","Benchmark difference"],c.rows.map(r=>[r.id,r.observedWars,r.total,r.mean,r.missing,r.notOnRoster,r.unverifiedRoster,r.benchmarkDifference]))}${table(["Report","Opponent","End UTC","Coverage"],c.wars.map(w=>[w.id,w.opponent,w.endedAt,w.complete?"Complete":"Incomplete"]))}`;
  }else{
    const intel=model.intelligence;
    body=`<h3>${esc(labels[model.tab])}</h3><p>${esc(intel.note)}</p>${intel.records.map(r=>`<article><h4>${esc(r.name)} [${esc(r.opponentId)}]</h4><p>${esc(r.startAt)} · ${esc(r.result)}</p>${table(["Subject","Observation","Value","Class","Age status","Observed UTC","Source"],r.observations.map(o=>[o.subjectName||o.subjectId,o.kind,o.kind==="battle_stats_estimate"?`${o.lower??"?"}–${o.upper??"?"} (${o.confidence}; ${o.methodVersion})`:o.itemName||o.activity,o.class,o.freshness,o.observedAt,o.sourceRef]))}</article>`).join("")}`;
  }
  return `<section class="rw-workspace"><h2>Real War</h2>${nav}${body}</section>`;
}
module.exports={createRealWarOperations,renderRealWarOperations};
