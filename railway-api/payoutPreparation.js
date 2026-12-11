/* Shared pure payout preparation. Browser preview is never payment authority. */
(function(root,factory){
  const api=factory();
  if(typeof module==="object"&&module.exports)module.exports=api;
  else root.ROBPayoutPreparation=api;
})(typeof globalThis!=="undefined"?globalThis:this,function(){
  "use strict";
  const metrics=Object.freeze(["warHits","warAssists","warLosses","warInterruptions","chainHits","chainSaves","retaliations","netRespect","warAbroadHits","warScore","tier1Saves","tier2Saves","tier3Saves","warlordHits","pushes"]);
  const num=v=>typeof v==="number"&&Number.isFinite(v);
  const money=v=>num(v)&&Math.abs(v)<=Number.MAX_SAFE_INTEGER;
  function simulateWeights(report,rows,weights){
    if(report.completeness!=="complete"||report.freshness!=="fresh"||!money(report.pool)||report.pool<0)throw Error("Simulation requires complete current calculation inputs");
    if(!report.weights||typeof report.weights!=="object"||!weights||typeof weights!=="object"||Array.isArray(weights))throw Error("Weights unavailable");
    const keys=Object.keys(report.weights);
    if(!keys.length||keys.some(k=>!metrics.includes(k))||Object.keys(weights).some(k=>!keys.includes(k)))throw Error("Invalid weight metric");
    const effective={...report.weights,...weights};
    if(Object.values(effective).some(v=>!num(v)||v<0||v>1000))throw Error("Invalid weight");
    if(!Array.isArray(rows)||!rows.length||rows.length>500)throw Error("Invalid members");
    const seen=new Set();
    const scores=rows.map(m=>{
      if(typeof m.id!=="string"||!m.id||seen.has(m.id))throw Error("Invalid or duplicate member");
      seen.add(m.id);
      if(!keys.every(k=>num(m.metrics?.[k])&&m.metrics[k]>=0))throw Error("Incomplete simulation metrics");
      return keys.reduce((s,k)=>s+m.metrics[k]*effective[k],0);
    });
    const total=scores.reduce((a,b)=>a+b,0);
    if(!num(total)||total<=0)throw Error("No positive contribution");
    return {label:"Hypothetical weight-only preview; not payable; exact Sheet parity pending",revision:report.revision,weights:effective,pool:report.pool,rows:rows.map((m,i)=>({id:m.id,name:typeof m.name==="string"?m.name:"",baseline:num(m.estimatedPayout)?m.estimatedPayout:null,estimate:report.pool*(scores[i]/total),delta:num(m.estimatedPayout)?report.pool*(scores[i]/total)-m.estimatedPayout:null}))};
  }
  function prepareDraft(report,rows,weights,adjustments={}){
    const simulation=simulateWeights(report,rows,weights);
    if(!adjustments||typeof adjustments!=="object"||Array.isArray(adjustments)||Object.keys(adjustments).some(k=>!rows.some(m=>m.id===k)))throw Error("Unknown adjustment member");
    let total=0,unroundedTotal=0;
    const items=simulation.rows.map((r,i)=>{
      const member=rows[i],refund=member.bountyRefund,adjustment=Object.hasOwn(adjustments,r.id)?adjustments[r.id]:(member.adjustment??0);
      if(!money(refund)||refund<0||!money(adjustment))throw Error("Invalid reimbursement or adjustment");
      const value=r.estimate+refund+adjustment;
      if(!money(value)||value<0)throw Error("Negative or invalid final payout");
      const payable=Math.floor(value);
      total+=payable;unroundedTotal+=value;
      if(!Number.isSafeInteger(total)||!money(unroundedTotal))throw Error("Payout total overflow");
      return {id:r.id,name:r.name,warPayout:r.estimate,bountyRefund:refund,adjustment,unroundedTotal:value,previewAmount:payable,roundingDifference:value-payable};
    });
    return {kind:"preview",revision:report.revision,weights:simulation.weights,pool:simulation.pool,items,total,unroundedTotal,roundingDifference:unroundedTotal-total};
  }
  return Object.freeze({simulateWeights,prepareDraft});
});
