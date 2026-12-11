/* Read-only comparison input: exact numeric Sheet values, never payment authority. */
(function(root,factory){const api=factory();if(typeof module==="object"&&module.exports)module.exports=api;else root.ROBPayoutComparison=api;})(typeof globalThis!=="undefined"?globalThis:this,function(){
"use strict";
const METRICS=["warHits","warAssists","warLosses","warInterruptions","chainHits","chainSaves","retaliations","netRespect","warAbroadHits","warScore","tier1Saves","tier2Saves","tier3Saves","warlordHits","pushes"];
const HEADS=["War Hits","War Assists","War Losses","War Interruptions","Outside / Chain Hits","Chain Saves","Retaliations","Net Respect","War Abroad Hits","War Score"];
const normalize=s=>String(s??"").trim().toLowerCase().replace(/\s*\/\s*/g,"/");
const factions={"40664":"Ironsides","46442":"The Resolute"};
function numeric(v,label,blank=false){
  if(v===""||v===null||v===undefined){if(blank)return 0;throw Error("Missing "+label);}
  if(typeof v==="string"){
    const s=v.trim().replace(/^\$\s*/,"").replace(/,/g,"");
    if(!/^-?(?:\d+(?:\.\d*)?|\.\d+)$/.test(s))throw Error("Invalid "+label);
    v=Number(s);
  }
  if(typeof v!=="number"||!Number.isFinite(v)||Math.abs(v)>Number.MAX_SAFE_INTEGER)throw Error("Invalid "+label);
  return v;
}
function id(v){const s=String(v??"").trim().replace(/,/g,"");if(!/^[1-9]\d{0,15}$/.test(s))throw Error("Invalid member ID");return s;}
function nonempty(row){return Array.isArray(row)&&row.some(v=>v!==""&&v!==null&&v!==undefined);}
function parseTSV(text){
  if(typeof text!=="string"||text.length>2000000)throw Error("Input too large.");
  const out=[];let row=[],field="",quoted=false,after=false;
  for(let i=0;i<text.length;i++){
    const c=text[i];
    if(quoted){if(c==='"'){if(text[i+1]==='"'){field+='"';i++;}else{quoted=false;after=true;}}else field+=c;continue;}
    if(c==='"'&&!field&&!after){quoted=true;continue;}
    if(c==="\t"||c==="\n"||c==="\r"){
      row.push(field);field="";after=false;
      if(c!=="\t"){if(c==="\r"&&text[i+1]==="\n")i++;out.push(row);row=[];}
    }else{if(after)throw Error("Malformed quoted cell");field+=c;}
  }
  if(quoted)throw Error("Unclosed quoted cell");
  if(row.length||field)out.push([...row,field]);
  return out;
}
function parseComparison(input,expectedFaction){
  if(!input||input.schema!=="rob-payout-comparison-v1"||!Object.hasOwn(factions,String(input.factionId)))throw Error("Unsupported comparison format or faction.");
  const factionId=String(input.factionId);
  if(expectedFaction&&factionId!==String(expectedFaction))throw Error("Comparison faction does not match your current website faction.");
  const p=input.payouts;
  if(!Array.isArray(p)||p.length<3||p.length>500||p.some(r=>!Array.isArray(r)||r.length>30))throw Error("Expected Payouts rows 1–500.");
  const headers=p[1].map(normalize);
  if(headers[0]!=="member id"||headers[1]!=="name"||headers[3]!=="payout"||HEADS.some((h,i)=>headers[i+4]!==normalize(h)))throw Error("Payouts headers do not match the established layout.");
  for(let i=14;i<=16;i++)if(!headers[i]||!/(?:saves|tier)/.test(headers[i]))throw Error("Missing tier metric header.");
  const extended=headers[17]==="warlord hits"&&headers[18]==="pushes";
  const scoreIndex=headers.indexOf("total points");
  if(!(extended?scoreIndex===19:scoreIndex===17||scoreIndex===19))throw Error("Unsupported Total Points layout.");
  const keys=METRICS.slice(0,extended?15:13),weights={};
  keys.forEach((k,i)=>{const v=numeric(p[0][i+4],"weight "+k,true);if(v<0||v>1000)throw Error("Invalid weight "+k);weights[k]=v;});
  const pool=numeric(input.pool,"net payout pool");if(pool<0)throw Error("Negative pool.");
  const rows=[],seen=new Set();
  for(const row of p.slice(2)){
    if(!nonempty(row))continue;
    const memberId=id(row[0]);if(seen.has(memberId)||typeof row[1]!=="string"||!row[1].trim())throw Error("Duplicate member or missing name.");
    seen.add(memberId);
    const metrics={};keys.forEach((k,i)=>{const v=numeric(row[i+4],k);if(v<0)throw Error("Negative metric "+k);metrics[k]=v;});
    let raw=null,bonus=null;
    if(headers[20]==="raw respect (before chain)"&&headers[21]==="ordinary bonus respect"){
      try{const a=numeric(row[20],"raw"),b=numeric(row[21],"bonus");if(a>=0&&b>=0&&Math.abs(a+b-metrics.netRespect)<=1e-6*Math.max(1,metrics.netRespect)){raw=a;bonus=b;}}catch(_e){}
    }
    const estimatedPayout=numeric(row[3],"sheet payout"),sheetPoints=numeric(row[scoreIndex],"sheet points");
    if(estimatedPayout<0||sheetPoints<0)throw Error("Negative sheet result.");
    rows.push({id:memberId,name:row[1].trim(),metrics,raw,bonus,milestone:null,bountyRefund:0,adjustment:0,estimatedPayout,sheetPoints,finalBaseline:null});
  }
  if(!rows.length)throw Error("No payout members.");
  const final=input.finalPayout||[];
  if(!Array.isArray(final)||final.length>501||final.some(r=>!Array.isArray(r)||r.length>15))throw Error("Invalid Final Payout table.");
  let finalComplete=false;
  if(final.length>1){
    const h=final[0].map(normalize),required=["member id","name","war payout ($)","bounty refunds ($)","misc. adjustments ($)","total final payout ($)"];
    if(required.some((k,i)=>h[i]!==k))throw Error("Invalid Final Payout headers.");
    const map=new Map(rows.map(r=>[r.id,r])),done=new Set();
    for(const row of final.slice(1)){
      if(!nonempty(row))continue;
      const k=id(row[0]),r=map.get(k);if(!r||done.has(k))throw Error("Final Payout member mismatch.");
      done.add(k);
      const war=numeric(row[2],"final war payout"),refund=numeric(row[3],"refund"),adjustment=numeric(row[4],"adjustment",true),total=numeric(row[5],"final total");
      if(refund<0||total<0||Math.abs(war-r.estimatedPayout)>.51||Math.abs(war+refund+adjustment-total)>1.51)throw Error("Final Payout totals differ from Payouts; refresh both.");
      r.bountyRefund=refund;r.adjustment=adjustment;r.finalBaseline=total;
    }
    if(done.size!==rows.length)throw Error("Final Payout member list incomplete.");
    finalComplete=true;
  }
  const precision=input.precision==="exact_numeric"?"exact_numeric":"displayed_values";
  const provenance=String(input.provenance||"manual_copy").slice(0,100);
  const receipt=input.receipt||null;
  let milestoneTotal=null;try{if(input.milestoneTotal!==null&&input.milestoneTotal!==undefined&&input.milestoneTotal!=="")milestoneTotal=numeric(input.milestoneTotal,"milestones");}catch(_e){}
  return {factionId,factionName:factions[factionId],report:{revision:String(input.revision||"manual-copy").slice(0,200),completeness:"complete",freshness:"fresh",pool,weights},rows,finalComplete,precision,provenance,receipt,milestoneTotal,warId:String(input.warId||"").slice(0,50),window:input.window||null};
}
function compare(model,draft){
  const rows=model.rows.map((r,i)=>{
    const d=draft.items[i];if(d.id!==r.id)throw Error("Comparison row mismatch");
    const points=Object.keys(draft.weights).reduce((a,k)=>a+r.metrics[k]*draft.weights[k],0);
    return {id:r.id,name:r.name,points,sheetPoints:r.sheetPoints,pointsDelta:points-r.sheetPoints,sheetWar:r.estimatedPayout,webWar:d.warPayout,warDelta:d.warPayout-r.estimatedPayout,sheetFinal:r.finalBaseline===null?null:Math.floor(r.finalBaseline),webFinal:model.finalComplete?d.previewAmount:null,finalDelta:r.finalBaseline===null?null:d.previewAmount-Math.floor(r.finalBaseline)};
  });
  return {rows,warDifference:rows.reduce((a,r)=>a+r.warDelta,0),maxAbsoluteWarDifference:Math.max(...rows.map(r=>Math.abs(r.warDelta))),pointMismatches:rows.filter(r=>Math.abs(r.pointsDelta)>1e-6).length,finalMismatches:model.finalComplete?rows.filter(r=>r.finalDelta!==0).length:null};
}
return Object.freeze({parseTSV,parseComparison,compare,metrics:METRICS});
});
