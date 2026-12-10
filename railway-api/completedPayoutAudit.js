"use strict";
// Pure, read-only audit. Inputs must originate from trusted scoped adapters.
function auditCompletedPayout(input) {
  const id=v=>typeof v==="string"&&/^[1-9]\d*$/.test(v);
  const str=v=>typeof v==="string"&&v.length>0&&v.length<=256;
  const utc=v=>typeof v==="string"&&/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3})?Z$/.test(v)&&Number.isFinite(Date.parse(v));
  const amt=v=>Number.isSafeInteger(v)&&v>=0;
  const sum=(a,b)=>{const c=a+b;if(!Number.isSafeInteger(c))throw Error("Amount overflow");return c};
  const {report,evidence,allocations}=input||{};
  if(!report||!id(report.factionId)||!str(report.environmentId)||!str(report.id)||!str(report.revision)||report.state!=="finalized"||!utc(report.paymentWindow?.start)||!utc(report.paymentWindow?.end)||Date.parse(report.paymentWindow.start)>Date.parse(report.paymentWindow.end)||!Array.isArray(report.members)||report.members.length>500||!report.members.length)throw Error("Finalized pinned payout required");
  const matchScope=x=>x&&x.environmentId===report.environmentId&&x.factionId===report.factionId;
  if(!matchScope(evidence)||!matchScope(allocations)||!str(evidence.revision)||!str(allocations.revision)||!Array.isArray(evidence.transactions)||evidence.transactions.length>20000||!Array.isArray(allocations.records)||allocations.records.length>20000)throw Error("Scoped evidence and allocation snapshots required");
  const start=Date.parse(report.paymentWindow.start),end=Date.parse(report.paymentWindow.end);
  const coverageComplete=evidence.completeness==="complete"&&evidence.availability==="available"&&utc(evidence.coverage?.start)&&utc(evidence.coverage?.end)&&Date.parse(evidence.coverage.start)<=start&&Date.parse(evidence.coverage.end)>=end&&Array.isArray(evidence.coverage.gaps)&&evidence.coverage.gaps.length===0;
  const members=new Map();
  for(const m of report.members){
    if(!id(m.memberId)||members.has(m.memberId)||!amt(m.expectedAmount)||(m.expectedAmount>0?(!str(m.obligationId)||[...members.values()].some(x=>x.obligationId===m.obligationId)):m.obligationId!==null))throw Error("Invalid or duplicate finalized obligation");
    members.set(m.memberId,{memberId:m.memberId,name:typeof m.name==="string"?m.name:"",obligationId:m.obligationId,expectedAmount:m.expectedAmount,markedPaid:m.markedPaid===true,verifiedAmount:0,evidenceIds:[],candidateIds:[],issues:[]});
  }
  const issues=[], txs=new Map(), conflicted=new Set();
  function issue(code,ref){issues.push({code,ref:typeof ref==="string"?ref:""});}
  // Adapter must supply canonical official event identity, exact recipient and direction;
  // no text/name/checkbox inference. Invalid in-window source records prevent completion.
  for(const t of evidence.transactions){
    if(!matchScope(t)||!str(t.eventId)||!id(t.recipientId)||!amt(t.amount)||t.amount===0||!utc(t.occurredAt)||t.direction!=="faction_to_member"||t.source!=="official_giveFunds"||!id(t.payerId)||!str(t.sourceRevision)){
      issue("INVALID_OR_AMBIGUOUS_EVIDENCE",t?.eventId);continue;
    }
    const time=Date.parse(t.occurredAt);
    if(time<start||time>end)continue;
    const old=txs.get(t.eventId);
    if(old){
      if(["recipientId","payerId","amount","occurredAt","sourceRevision"].some(k=>old[k]!==t[k])){conflicted.add(t.eventId);issue("CONFLICTING_EVENT",t.eventId);}
      continue;
    }
    txs.set(t.eventId,t);
  }
  // Allocation snapshot includes every existing claim on each event (including other modules).
  // An event cannot be credited merely because amount and recipient match.
  const byEvent=new Map(), allocIds=new Set(), badEvents=new Set();
  for(const a of allocations.records){
    if(!matchScope(a)||!str(a.allocationId)||!str(a.eventId)||!str(a.obligationId)||!str(a.reportId)||!str(a.reportRevision)||!id(a.memberId)||!amt(a.amount)||a.amount===0||!["confirmed","pending","disputed"].includes(a.status)){
      issue("INVALID_ALLOCATION",a?.eventId);if(str(a?.eventId))badEvents.add(a.eventId);continue;
    }
    if(allocIds.has(a.allocationId)){issue("DUPLICATE_ALLOCATION",a.eventId);badEvents.add(a.eventId);continue;}
    allocIds.add(a.allocationId);
    const group=byEvent.get(a.eventId)||[];group.push(a);byEvent.set(a.eventId,group);
  }
  for(const [eventId,group] of byEvent){
    const current=group.filter(a=>a.reportId===report.id&&a.reportRevision===report.revision);
    const prior=group.filter(a=>a.reportId===report.id&&a.reportRevision!==report.revision);
    if(prior.length){
      issue("PRIOR_REPORT_REVISION_ALLOCATION",eventId);
      for(const a of prior)members.get(a.memberId)?.issues.push("PRIOR_REPORT_REVISION_ALLOCATION");
    }
    if(!current.length)continue;
    const t=txs.get(eventId);
    if(!t||conflicted.has(eventId)||badEvents.has(eventId)||group.length!==1||group[0].status!=="confirmed"||group[0].amount!==t.amount){
      issue("ALLOCATION_UNVERIFIED_OR_REUSED",eventId);
      for(const a of current)members.get(a.memberId)?.issues.push("ALLOCATION_UNVERIFIED_OR_REUSED");
      continue;
    }
    const a=current[0],m=members.get(a.memberId);
    if(!m||a.obligationId!==m.obligationId||a.memberId!==t.recipientId){issue("ALLOCATION_RECIPIENT_OR_OBLIGATION_MISMATCH",eventId);if(m)m.issues.push("ALLOCATION_MISMATCH");continue;}
    m.verifiedAmount=sum(m.verifiedAmount,t.amount);m.evidenceIds.push(eventId);
  }
  const otherTransfers=[];
  for(const [eventId,t] of txs){
    if(conflicted.has(eventId)||badEvents.has(eventId))continue;
    const group=byEvent.get(eventId)||[];
    if(group.length)continue;
    const m=members.get(t.recipientId);
    if(m)m.candidateIds.push(eventId);
    else otherTransfers.push({eventId,recipientId:t.recipientId,amount:t.amount});
  }
  const complete=coverageComplete&&allocations.completeness==="complete"&&issues.length===0;
  const rows=[...members.values()].map(m=>{
    const difference=m.verifiedAmount-m.expectedAmount;
    const status=m.issues.length?"needs_review":difference>0?"overpaid":m.candidateIds.length?"needs_review":!complete?"unverified":difference===0?(m.expectedAmount===0?"no_payment_due":"matched"):m.verifiedAmount===0?"unpaid":"underpaid";
    return {...m,difference,status,checkboxDisagrees:m.expectedAmount>0&&m.markedPaid!==(status==="matched")};
  });
  const totals=rows.reduce((s,m)=>({expected:sum(s.expected,m.expectedAmount),verified:sum(s.verified,m.verifiedAmount),outstanding:sum(s.outstanding,Math.max(0,-m.difference)),overpaid:sum(s.overpaid,Math.max(0,m.difference))}),{expected:0,verified:0,outstanding:0,overpaid:0});
  return {reportId:report.id,reportRevision:report.revision,evidenceRevision:evidence.revision,allocationRevision:allocations.revision,coverageComplete,complete:complete&&rows.every(r=>["matched","no_payment_due"].includes(r.status)),totals,rows,issues,otherTransfers,unallocatedCandidateCount:rows.reduce((s,r)=>s+r.candidateIds.length,0),note:"Confirmed allocation only; checkbox is not payment proof. No transfers or balance changes."};
}
module.exports={auditCompletedPayout};
