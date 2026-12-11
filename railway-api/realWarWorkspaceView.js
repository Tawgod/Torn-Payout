"use strict";
// Safe HTML fragment for server-authorized projection; not mounted as a route.
function renderRealWarWorkspace(model) {
  const esc=v=>String(v??"—").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
  const money=v=>typeof v==="number"&&Number.isFinite(v)?"$"+v.toLocaleString("en-US",{maximumFractionDigits:2}):"Unavailable";
  const respect=v=>typeof v==="number"&&Number.isFinite(v)?v.toLocaleString("en-US",{maximumFractionDigits:2}):"Unavailable";
  const respectCols=["Raw before chain","Ordinary bonus","Milestones","Total generated"];
  const respectRow=r=>[r?.rawRespect,r?.bonusRespect,r?.milestoneRespect,r?.grossRespect].map(respect);
  const labels={"dashboard":"Dashboard","payouts":"Payouts","final-payouts":"Final payouts","expenses":"Expenses","raw-data":"Raw data","participation":"Participation","simulation":"Weight simulator","criteria":"Payout criteria","history":"History"};
  const table=(headers,rows)=>`<div class="rw-scroll"><table><thead><tr>${headers.map(h=>`<th scope="col">${esc(h)}</th>`).join("")}</tr></thead><tbody>${rows.map(row=>`<tr>${row.map(c=>`<td>${esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
  const heading=`<header><h2>Real War · Payouts</h2><p>Development preview — no changes to the live sheet</p></header>`;
  const tabs=`<nav aria-label="Payout tabs">${(model.visible||[]).filter(k=>Object.hasOwn(labels,k)).map(k=>`<a${k===model.tab?' aria-current="page"':''} href="?tab=${encodeURIComponent(k)}${model.report?.id&&k!=="history"?"&amp;reportId="+encodeURIComponent(model.report.id):""}">${labels[k]}</a>`).join("")}</nav>`;
  const status=model.report?`<p class="rw-status">${esc(model.report.opponent)} · ${esc(model.report.status)} · ${esc(model.report.completeness)} / ${esc(model.report.freshness)} · As of ${esc(model.report.observedAt)} · Revision ${esc(model.report.revision)}</p>`:"";
  let body="";
  if(model.tab==="dashboard")body=`<h3>Current payout summary</h3><p>War payout pool: ${esc(money(model.summary?.payoutPool))} · Hits: ${esc(model.summary?.totalHits)}</p>${table(["Member","War hits","Chain hits",...respectCols,"Estimated payout"],(model.members||[]).map(m=>[m.name,m.warHits,m.chainHits,...respectRow(m.respect),money(m.estimatedPayout)]))}`;
  else if(model.tab==="payouts"){
    const show=model.showBonus===true;
    const control=`<form method="get" class="rw-respect-options"><input type="hidden" name="tab" value="payouts">${model.report?.id?`<input type="hidden" name="reportId" value="${esc(model.report.id)}">`:""}<label><input type="checkbox" name="showBonus" value="1"${show?" checked":""}> Show bonus respect</label> <button type="submit">Apply display</button></form>`;
    body=`<h3>Payouts</h3><p>Respect detail is shown when it reconciles to weighted Net Respect. Milestone awards are listed in the Dashboard.</p>${control}${table(["Member","War hits","Chain hits","Raw respect",...(show?["Bonus respect"]:[]),"Net respect","Estimated payout"],(model.members||[]).map(m=>[m.name,m.warHits,m.chainHits,respect(m.respect?.rawRespect),...(show?[respect(m.respect?.bonusRespect)]:[]),respect(m.respect?.netRespect),money(m.estimatedPayout)]))}`;
  }
  else if(model.tab==="final-payouts")body=table(["Member","War payout","Bounty refund","Adjustment","Final payout","Verification"],(model.members||[]).map(m=>[m.name,money(m.warPayout),money(m.bountyRefund),money(m.adjustment),money(m.finalPayout),m.paymentStatus]));
  else if(model.tab==="expenses")body=table(["Expense","Amount"],(model.expenses||[]).map(e=>[e.category,money(e.amount)]));
  else if(model.tab==="raw-data")body=table(["Attack","Start (UTC)","End (UTC)","Attacker","Defender","Result","Reported respect","Chain modifier",...respectCols],(model.attacks||[]).map(a=>[a.id,a.startedAt,a.endedAt,a.attacker,a.defender,a.result,a.respect,a.chainBonus,...respectRow(a.respectBreakdown)]));
  else if(model.tab==="history")body=table(["Opponent","End (UTC)","My payout","Verification"],(model.history||[]).map(h=>[h.opponent,h.endedAt,money(h.ownPayout),h.ownPaymentStatus]));
  else if(model.tab==="participation")body=`<h3>Participation comparison</h3><p>${esc(model.comparison?.metric)} · ${esc(model.comparison?.reference)} · Mean ${esc(model.comparison?.mean)}</p>${table(["Member","Value","Difference from mean"],(model.comparison?.rows||[]).map(m=>[m.name,m.value,m.difference]))}`;
  else if(model.tab==="simulation")body=`<h3>Hypothetical payout weights</h3><p>${esc(model.simulation?.label)}</p>${table(["Criterion","Weight"],Object.entries(model.simulation?.weights||{}))}${table(["Member","Baseline","Scenario","Change"],(model.simulation?.rows||[]).map(m=>[m.name,money(m.baseline),money(m.estimate),money(m.delta)]))}<p>Change weights through the isolated preview adapter; no submit-to-sheet action is enabled.</p>`;
  else if(model.tab==="criteria")body=`<h3>Authorized criteria view</h3><p>Editing disabled until the secured write adapter is accepted.</p>${table(["Criterion","Weight"],Object.entries(model.criteria||{}))}`;
  return `<section class="rw-workspace">${heading}${tabs}${status}${body||"<p>No report available.</p>"}</section>`;
}
module.exports={renderRealWarWorkspace};
