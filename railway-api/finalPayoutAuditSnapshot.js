"use strict";
// Normalizes an approved, pinned Final Payout table, not a live Sheet writer.
function prepareFinalPayoutAuditSnapshot({scope,reportRef,header,rows,approval,obligationRefs,paymentWindow}){
  const id=v=>typeof v==="string"&&/^[1-9]\d*$/.test(v);
  const str=v=>typeof v==="string"&&v.length>0&&v.length<=256;
  const finite=v=>typeof v==="number"&&Number.isFinite(v)&&Math.abs(v)<=Number.MAX_SAFE_INTEGER;
  const utc=v=>typeof v==="string"&&/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3})?Z$/.test(v)&&Number.isFinite(Date.parse(v));
  if(!scope||!id(scope.factionId)||!id(scope.guildId)||!str(scope.environmentId)||!str(scope.familyId)||!str(scope.registryRevision)||!str(reportRef?.id)||!str(reportRef?.revision)||!str(reportRef?.sourceRevision)||!str(reportRef?.calculationRuleVersion))throw Error("Pinned scoped report required");
  // The authorization adapter supplies the actual approval receipt; this pure
  // function cannot authenticate an approval or create a financial obligation.
  if(!approval||approval.reportId!==reportRef.id||approval.revision!==reportRef.revision||approval.sourceRevision!==reportRef.sourceRevision||approval.environmentId!==scope.environmentId||approval.factionId!==scope.factionId||!str(approval.id)||!id(approval.approvedBy)||!utc(approval.approvedAt)||approval.status!=="approved")throw Error("Revision-bound approval required");
  if(!utc(paymentWindow?.start)||!utc(paymentWindow?.end)||Date.parse(paymentWindow.start)>Date.parse(paymentWindow.end))throw Error("Explicit payment window required");
  if(!Array.isArray(header)||!Array.isArray(rows)||rows.length>500||!Array.isArray(obligationRefs)||obligationRefs.length>500)throw Error("Bounded final payout rows required");
  const required=["Member ID","Name","War Payout ($)","Bounty Refunds ($)","Misc. Adjustments ($)","Total Final Payout ($)","Payment Status"];
  const indexes=Object.fromEntries(required.map(h=>{if(header.filter(x=>x===h).length!==1)throw Error("Missing or ambiguous header: "+h);return [h,header.indexOf(h)]}));
  const obligations=new Map(),seenObligations=new Set();
  for(const o of obligationRefs){
    if(!id(o.memberId)||!str(o.obligationId)||o.reportId!==reportRef.id||o.reportRevision!==reportRef.revision||o.factionId!==scope.factionId||o.environmentId!==scope.environmentId||!Number.isSafeInteger(o.expectedAmount)||o.expectedAmount<=0||obligations.has(o.memberId)||seenObligations.has(o.obligationId))throw Error("Invalid obligation reference");
    obligations.set(o.memberId,o);seenObligations.add(o.obligationId);
  }
  const members=[],seen=new Set();let expectedTotal=0,displayTotal=0,fractionalRows=0;
  for(const row of rows){
    if(!Array.isArray(row))throw Error("Invalid row");
    if(row.every(x=>x===null||x===undefined||x===""))continue;
    const value=h=>row[indexes[h]];
    const rawId=value("Member ID"),memberId=typeof rawId==="number"&&Number.isSafeInteger(rawId)?String(rawId):rawId;
    if(!id(memberId)||seen.has(memberId)||typeof value("Name")!=="string"||!value("Name"))throw Error("Invalid or duplicate member row");
    seen.add(memberId);
    const war=value("War Payout ($)"),bounty=value("Bounty Refunds ($)"),rawAdj=value("Misc. Adjustments ($)"),adjustment=rawAdj===""||rawAdj===null||rawAdj===undefined?0:rawAdj,total=value("Total Final Payout ($)");
    if(![war,bounty,adjustment,total].every(finite)||war<0||bounty<0||total<0||Math.abs(war+bounty+adjustment-total)>1e-6)throw Error("Invalid final payout total");
    // Existing Final Payout link uses INT(F) for positive amounts. This
    // preserves the observed formula, not display rounding or a new rule.
    const expectedAmount=Math.floor(total);
    const o=obligations.get(memberId);
    if(expectedAmount>0?(!o||o.expectedAmount!==expectedAmount):Boolean(o))throw Error("Obligation amount mismatch");
    const markedPaid=value("Payment Status");
    if(markedPaid!==true&&markedPaid!==false)throw Error("Invalid payment checkbox");
    if(expectedAmount!==total)fractionalRows++;
    expectedTotal+=expectedAmount;displayTotal+=total;
    if(!Number.isSafeInteger(expectedTotal)||!finite(displayTotal))throw Error("Total overflow");
    members.push({memberId,name:value("Name"),obligationId:o?.obligationId??null,expectedAmount,markedPaid,calculation:{warPayout:war,bountyRefund:bounty,adjustment,unroundedTotal:total}});
  }
  if(!members.length||members.filter(m=>m.expectedAmount>0).length!==obligations.size)throw Error("Incomplete obligation/roster set");
  return {scope:{...scope},report:{environmentId:scope.environmentId,factionId:scope.factionId,id:reportRef.id,revision:reportRef.revision,state:"finalized",sourceRevision:reportRef.sourceRevision,calculationRuleVersion:reportRef.calculationRuleVersion,approvalRef:approval.id,paymentWindow:{...paymentWindow},members},summary:{expectedTotal,displayTotal,fractionalRows,roundingRule:"Existing positive payment link INT(total); fractional difference retained"}};
}
module.exports={prepareFinalPayoutAuditSnapshot};
