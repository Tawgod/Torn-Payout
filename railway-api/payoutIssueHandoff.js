"use strict";
// Manual handoff only. No automatic transfer, batch issue, retry or new ledger.
// Adapters must be trusted server implementations of existing Security/Banking
// contracts. This module is deliberately not mounted on legacy portal tokens.
const {auditCompletedPayout}=require("./completedPayoutAudit");
function createManualPayoutHandoff({authorize,loadApprovedSnapshot,loadAuditInputs,claimHandoff}){
  if(![authorize,loadApprovedSnapshot,loadAuditInputs,claimHandoff].every(f=>typeof f==="function"))throw Error("Trusted issuance adapters required");
  const id=v=>typeof v==="string"&&/^[1-9][0-9]*$/.test(v);
  const same=(a,b)=>a&&b&&["environmentId","familyId","guildId","factionId","registryRevision"].every(k=>a[k]===b[k]);
  async function open(ctx,scope,ref,memberId){
    if(!id(ctx?.actualTornId)||!id(scope?.guildId)||!id(scope?.factionId)||!id(memberId)||!ref?.id||!ref?.revision)throw Error("Invalid issue request");
    if(await authorize(ctx,scope,"reports.issue",ref)!==true)throw Error("Forbidden");
    const snap=await loadApprovedSnapshot(scope,ref);
    if(!same(snap?.scope,scope)||snap.report?.id!==ref.id||snap.report?.revision!==ref.revision||snap.report?.state!=="finalized"||!snap.report.approvalRef)throw Error("Approved report mismatch");
    const rows=snap.report.members.filter(m=>m.memberId===memberId);
    if(rows.length!==1)throw Error("Member not in approved report");
    const m=rows[0];
    if(!m.obligationId||!Number.isSafeInteger(m.expectedAmount)||m.expectedAmount<=0)throw Error("No payable obligation");
    const inputs=await loadAuditInputs(scope,ref);
    if(!same(inputs?.scope,scope)||inputs.allocations?.completeness!=="complete")throw Error("Payment evidence incomplete");
    if(snap.report.factionId!==scope.factionId||snap.report.environmentId!==scope.environmentId)throw Error("Approved report mismatch");
    const audit=auditCompletedPayout({report:snap.report,evidence:inputs.evidence,allocations:inputs.allocations});
    if(audit.coverageComplete!==true||audit.issues.length!==0)throw Error("Payment evidence incomplete");
    const matches=audit.rows.filter(r=>r.memberId===memberId);
    if(matches.length!==1)throw Error("Payment evidence missing");
    const row=matches[0];
    if(row.status!=="unpaid"||row.expectedAmount!==m.expectedAmount||row.obligationId!==m.obligationId||row.verifiedAmount!==0||!Array.isArray(row.candidateIds)||row.candidateIds.length!==0)throw Error("Payment already made, ambiguous or partially settled; reconcile first");
    if(await authorize(ctx,scope,"reports.issue",ref)!==true)throw Error("Forbidden");
    // Atomic existing-obligation claim must check current approval, evidence
    // revisions, actor authority, no prior/unknown handoff and scope. A claim
    // is not payment confirmation. Never return a URL after failed/unknown claim.
    const claim=await claimHandoff({ctx,scope,ref,memberId,obligationId:m.obligationId,amount:m.expectedAmount,approvalRef:snap.report.approvalRef,evidenceRevision:audit.evidenceRevision,allocationRevision:audit.allocationRevision});
    if(!claim||claim.status!=="claimed"||!claim.id||claim.obligationId!==m.obligationId||claim.amount!==m.expectedAmount)throw Error("Handoff unavailable; reconcile before attempting again");
    return {handoffId:claim.id,memberId,amount:m.expectedAmount,status:"awaiting_manual_payment",url:"https://www.torn.com/factions.php?step=your#/tab=controls&addMoneyTo="+memberId+"&money="+m.expectedAmount,note:"Confirm the faction, recipient and amount in Torn. Opening this link is not payment proof."};
  }
  return {open};
}
module.exports={createManualPayoutHandoff};
