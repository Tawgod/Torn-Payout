/* Native payout attribution, extracted from Calculator.gs at 321ea6d340698e00f6864b9a9e9998848add8db1.
 * Official reports supply baseline metrics; raw attacks supply secondary metrics.
 * Browser/server shared, no Sheets services or payment effects. */
(function(root,factory){const api=factory();if(typeof module==="object"&&module.exports)module.exports=api;else root.ROBNativePayout=api;})(typeof globalThis!=="undefined"?globalThis:this,function(){
"use strict";
// Respect split v2: gross API respect = unscaled + ordinary chain bonus + milestone.
function payoutRespectBreakdown_(rawRespect, chainBonus) {
  let raw = Number(rawRespect);
  if (!Number.isFinite(raw)) raw = 0;
  const supplied = typeof chainBonus === "number" || (typeof chainBonus === "string" && chainBonus.trim() !== "");
  let multiplier = Number(chainBonus);
  const observedMultiplier = supplied && Number.isFinite(multiplier) && multiplier > 0;
  if (!Number.isFinite(multiplier) || multiplier <= 0) multiplier = 1;
  const milestone = [10,20,40,80,160,320,640,1280,2560,5120,10240,20480,40960].includes(multiplier) && raw > 0;
  const milestoneRespect = milestone ? raw : 0;
  const ordinaryRespect = raw - milestoneRespect;
  // Other modifiers (fair fight, war, retaliation, etc.) remain part of
  // unscaled earned respect. Do not reverse-engineer Torn's level-only base.
  const unscaledRespect = multiplier > 1 && multiplier <= 2 && raw > 0
    ? ordinaryRespect / multiplier : ordinaryRespect;
  return {
    rawRespect: raw, // legacy wire field: actual total received, including milestones
    chainBonus: multiplier,
    baseRespect: ordinaryRespect, // existing payout-weight input, unchanged
    ordinaryRespect,
    unscaledRespect,
    bonusRespect: Math.max(0, ordinaryRespect - unscaledRespect),
    milestoneRespect,
    isMilestone: milestone,
    // Unknown or inconsistent observations must not be certified as a split.
    splitKnown: raw === 0 || (raw > 0 && observedMultiplier &&
      (milestone ? Math.abs(raw - multiplier) < 1e-6 : multiplier >= 1 && multiplier <= 2))
  };
}

// Reuse legacy New-Version Warlord/Push counting on accepted positive hits.
// Parse UTC from the existing dynamic Push Settings block, not fixed cells.
function payoutPushWindows_(rows){
  const windows=[];
  for(const [time,date,minutes] of rows||[]){
    if(time===""||date===""||minutes==="")continue;
    const d=date instanceof Date?date.toISOString().slice(0,10):String(date).trim();
    const t=time instanceof Date?time.toISOString().slice(11,19):String(time).trim();
    if(!/^\d{4}-\d{2}-\d{2}$/.test(d)||!/^\d{1,2}:\d{2}(?::\d{2})?$/.test(t))continue;
    const parts=t.split(":").map(Number);
    if(parts[0]>23||parts[1]>59||(parts[2]||0)>59)continue;
    const start=Date.parse(d+"T"+String(parts[0]).padStart(2,"0")+":"+String(parts[1]).padStart(2,"0")+":"+String(parts[2]||0).padStart(2,"0")+"Z");
    const n=Number(minutes);
    if(Number.isFinite(start)&&Number.isFinite(n)&&n>0)windows.push({start,end:start+n*60000});
  }
  return windows;
}
function payoutExtraHitMetrics_(hit,targetFactionId,windows){
  if(!(hit.respect>0)||!Number.isFinite(hit.time))return {warlord:0,push:0};
  return {warlord:hit.warlord>1?1:0,push:targetFactionId&&hit.dFac===targetFactionId&&windows.some(w=>hit.time>=w.start&&hit.time<=w.end)?1:0};
}

const KEYS=["warHits","warAssists","warLosses","warInterruptions","chainHits","chainSaves","retaliations","netRespect","warAbroadHits","warScore","tier1Saves","tier2Saves","tier3Saves","warlordHits","pushes"];
const HEADER=["Attack ID","Start Time","End Time","Attacker ID","Attacker Name","Attacker Faction","Defender ID","Defender Name","Defender Faction","Result","Respect","Fair Fight","War Bonus","Retaliation","Group Attack","Overseas","Chain Bonus","Warlord Bonus","Respect Lost"];
const id=v=>{const s=String(v??"").trim();if(!/^[1-9]\d{0,15}$/.test(s))throw Error("Invalid ID");return s;};
const opt=v=>v===null||v===undefined||v===""||v===0||v==="0"?"":id(v);
const n=(v,label,min=0)=>{if(typeof v!=="number"||!Number.isFinite(v)||v<min||Math.abs(v)>Number.MAX_SAFE_INTEGER)throw Error("Invalid "+label);return v;};
const epoch=v=>{if(typeof v!=="string"||!/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,6})?Z$/.test(v))throw Error("UTC timestamp required");const t=Date.parse(v);if(!Number.isFinite(t))throw Error("Invalid timestamp");return t;};
const count=(v,label)=>{n(v,label);if(!Number.isSafeInteger(v))throw Error("Invalid "+label);return v;};
function build(input){
  if(!input||input.schema!=="rob-native-payout-v1"||!["war","chain"].includes(input.mode))throw Error("Select war or paid chain.");
  const myFactionId=id(input.factionId),targetFactionId=input.mode==="war"?id(input.opponentId):"";
  if(!["40664","46442"].includes(myFactionId)||targetFactionId===myFactionId||input.mode==="chain"&&input.opponentId)throw Error("Invalid faction or opponent");
  const start=epoch(input.start),end=epoch(input.end);
  if(end<start||end-start>90*86400000)throw Error("Invalid report window.");
  const warEndMs=input.warEnd?epoch(input.warEnd):null;
  if(input.mode==="chain"&&(input.warId||warEndMs))throw Error("Paid chain cannot contain war metadata.");
  if(input.mode==="war"&&!input.warId)throw Error("Ranked war ID required.");
  const rules=input.rules||{},payPostWar=rules.payPostWar!==false;
  if(!payPostWar&&input.mode==="war"&&warEndMs===null)throw Error("War end required when post-war chain pay is disabled.");
  const limit=k=>rules[k]===undefined||rules[k]===null||rules[k]===""?999999:count(rules[k],k);
  const globalHitLimit=limit("globalHitLimit"),personalWarLimit=limit("personalWarLimit"),factionChainLimit=limit("factionChainLimit");
  if(!Array.isArray(rules.tierSeconds)||rules.tierSeconds.length!==3||rules.tierSeconds.some(x=>!Number.isFinite(x)||x<0||x>300))throw Error("Three chain save tier thresholds required.");
  if(!Array.isArray(rules.pushWindows)||rules.pushWindows.some(w=>!Number.isFinite(w.start)||!Number.isFinite(w.end)||w.end<w.start))throw Error("Invalid push windows.");
  const initStats=name=>({name,wh:0,wa:0,wl:0,wi:0,ch:0,cs:0,ret:0,res:0,abr:0,ws:0,t0:0,t1:0,t2:0,wlh:0,ph:0});
  const stats=Object.create(null),roster=new Set(),warnings=[];
  if(!Array.isArray(input.roster)||!input.roster.length||input.roster.length>500)throw Error("Faction roster required.");
  for(const m of input.roster){const k=id(m.id);if(roster.has(k)||typeof m.name!=="string"||!m.name.trim())throw Error("Invalid roster");roster.add(k);stats[k]=initStats(m.name);}
  const get=(k,name)=>stats[k]||(stats[k]=initStats(name||"ID "+k));
  const war=input.warReport;
  if(input.mode==="war"){
    if(!war||id(war.factionId)!==myFactionId||id(war.opponentId)!==targetFactionId||id(war.id)!==id(input.warId)||!Array.isArray(war.members)||!war.members.length)throw Error("Matching official war report required.");
    const seen=new Set();
    for(const m of war.members){const k=id(m.id);if(seen.has(k))throw Error("Duplicate war member");seen.add(k);const r=get(k,m.name);r.wh=count(m.attacks,"war hits");r.ws=n(m.score,"war score");}
  }else if(war)throw Error("Unexpected war report.");
  if(!Array.isArray(input.chainReports)||!input.chainReports.length||input.chainReports.length>100)throw Error("At least one official chain report required.");
  const chainIds=new Set(),chainTotals=new Map();
  for(const report of input.chainReports){
    const reportId=id(report.id),ids=report.combinedIds===undefined?[reportId]:report.combinedIds.map(id);
    if(!ids.length||ids.length>100||!ids.includes(reportId)||new Set(ids).size!==ids.length||ids.some(k=>chainIds.has(k))||id(report.factionId)!==myFactionId||!Array.isArray(report.members)||!report.members.length)throw Error("Duplicate or mismatched chain report.");
    if(ids.length>1)warnings.push("Official chain member totals supplied as a combined report; individual chain totals not independently verified.");
    ids.forEach(k=>chainIds.add(k));const memberIds=new Set();
    for(const m of report.members){const k=id(m.id);if(memberIds.has(k))throw Error("Duplicate chain member");memberIds.add(k);const r=get(k,m.name),hits=count(m.leave,"leave")+count(m.mug,"mug")+count(m.hosp,"hospitalize");r.res+=n(m.respect,"official respect");chainTotals.set(k,(chainTotals.get(k)||0)+hits);}
  }
  for(const [k,hits] of chainTotals)stats[k].ch=Math.max(0,hits-stats[k].wh);
  if(!Array.isArray(input.attacks)||input.attacks.length<2||input.attacks.length>50001||HEADER.some((h,i)=>input.attacks[0][i]!==h))throw Error("19-column raw attack source required.");
  const rdEvents=[],seen=new Map(),splits=new Map();
  for(const row of input.attacks.slice(1)){
    if(!Array.isArray(row)||row.length!==19)throw Error("Invalid attack row.");
    const aid=id(row[0]),time=epoch(row[2]),started=epoch(row[1]),aFac=opt(row[5]),dFac=opt(row[8]),aId=opt(row[3]),dId=opt(row[6]);
    if(time<start||time>end||started>time||aFac!==myFactionId&&dFac!==myFactionId)throw Error("Attack outside selected faction/window.");
    const sig=JSON.stringify(row);if(seen.has(aid)){if(seen.get(aid)!==sig)throw Error("Conflicting duplicate attack.");continue;}seen.set(aid,sig);
    const respect=n(row[10],"respect"),p=payoutRespectBreakdown_(respect,row[16]);
    for(const col of [11,12,13,14,15,16])n(row[col],"attack modifier",Number.MIN_VALUE);
    // ROB and legacy rows may use zero for a non-Warlord attack.
    n(row[17],"Warlord modifier");
    if(typeof row[9]!=="string"||!row[9])throw Error("Missing attack result.");
    if(aFac===myFactionId){
      if(!aId)throw Error("Missing faction attacker.");
      get(aId,row[4]);const x=splits.get(aId)||{raw:0,bonus:0,milestone:0,known:true};
      x.raw+=p.unscaledRespect;x.bonus+=p.bonusRespect;x.milestone+=p.milestoneRespect;x.known=x.known&&p.splitKnown;splits.set(aId,x);
    }
    rdEvents.push({id:aid,time,aId,aFac,dId,dFac,result:row[9].toLowerCase(),respect,retMult:row[13],cBonus:row[16],overseasMult:row[15],warlord:row[17]});
  }
  if(!rdEvents.length)throw Error("No attack evidence.");
  rdEvents.sort((a,b)=>a.time-b.time||Number(a.id)-Number(b.id));
let factionHits = rdEvents.filter(e => e.aFac === myFactionId && e.respect > 0);
    factionHits.sort((a, b) => a.time - b.time);
    let activeChains = [];
    let currentChain = [];
    
    for (let hit of factionHits) {
      if (currentChain.length === 0) { currentChain.push(hit); }
      else {
        if (hit.time - currentChain[currentChain.length - 1].time <= 300000) { currentChain.push(hit); } 
        else {
          if (currentChain.length >= 10) activeChains.push({start: currentChain[0].time, end: currentChain[currentChain.length-1].time});
          currentChain = [hit];
        }
      }
    }
    if (currentChain.length >= 10) activeChains.push({start: currentChain[0].time, end: currentChain[currentChain.length-1].time});

    let totalOfficialHits = 0;
    for (let id in stats) { totalOfficialHits += stats[id].wh + stats[id].ch; }
    let hitsToRemove = totalOfficialHits - globalHitLimit;
    let cutoffTimestamp = Infinity; 

    if (hitsToRemove > 0) {
      rdEvents.sort((a, b) => b.time - a.time); 
      for (let e of rdEvents) {
        if (hitsToRemove <= 0) { cutoffTimestamp = e.time; break; }
        if (e.aFac === myFactionId && e.respect > 0 && stats[e.aId]) {
          let isWarHit = (targetFactionId !== "" && e.dFac === targetFactionId);
          if (isWarHit && stats[e.aId].wh > 0) { 
            stats[e.aId].wh--; hitsToRemove--;
            if (e.overseasMult > 1 && stats[e.aId].abr > 0) stats[e.aId].abr--;
            stats[e.aId].res = Math.max(0, stats[e.aId].res - e.respect); 
          } 
          else if (!isWarHit && stats[e.aId].ch > 0) { 
            stats[e.aId].ch--; hitsToRemove--; 
            stats[e.aId].res = Math.max(0, stats[e.aId].res - e.respect); 
          } 
        }
      }
    }

    rdEvents.sort((a, b) => a.time - b.time); 
    let pendingInterrupts = {};
    let validHitsForSaves = [];

    for (let e of rdEvents) {
      if (e.time > cutoffTimestamp) continue;

      if (e.aFac === myFactionId && stats[e.aId]) {
        let isTrimmedForPostWar = false;

        if (e.respect > 0) {
          const respectParts = payoutRespectBreakdown_(e.respect, e.cBonus);
          stats[e.aId].res -= respectParts.milestoneRespect;
          if (stats[e.aId].res < 0) stats[e.aId].res = 0;
        }

        if (!payPostWar && warEndMs && e.time > warEndMs) {
          let inActiveChain = activeChains.some(c => e.time >= c.start && e.time <= c.end);
          if (inActiveChain && e.respect > 0) {
            stats[e.aId].ch = Math.max(0, stats[e.aId].ch - 1);
            const respectParts = payoutRespectBreakdown_(e.respect, e.cBonus);
            stats[e.aId].res = Math.max(0, stats[e.aId].res - respectParts.baseRespect); 
            isTrimmedForPostWar = true; 
          }
        }

        if (e.respect > 0 && !isNaN(e.time) && !isTrimmedForPostWar) {
          validHitsForSaves.push(e);
        }

        if (targetFactionId !== "" && e.dFac === targetFactionId) {
          const successfulWarHit = e.respect > 0 &&
            (e.result.includes("hospitalized") || e.result.includes("attacked") || e.result.includes("mugged"));

          if (e.result.includes("assist")) {
            stats[e.aId].wa += 1;
          }

          if (successfulWarHit && e.overseasMult > 1) {
            stats[e.aId].abr += 1;
          }

          if (e.result.includes("lost") || e.result.includes("escape") || e.result.includes("draw") || e.result.includes("timeout") || e.result.includes("stalemate")) {
            stats[e.aId].wl += 1;
          } else if (e.retMult > 1) {
            stats[e.aId].ret += 1;
          }
        }
      }

      if (targetFactionId !== "") {
        if (e.aFac === targetFactionId && e.result.includes("interrupted")) {
          pendingInterrupts[e.aId] = true; 
        }
        if (e.aFac === myFactionId && e.dFac === targetFactionId && pendingInterrupts[e.dId]) {
          if (e.result.includes("hospitalized") || e.result.includes("attacked") || e.result.includes("mugged")) {
            if (stats[e.aId]) stats[e.aId].wi += 1; 
            pendingInterrupts[e.dId] = false; 
          }
        }
      }
    }


const saveTiers=rules.tierSeconds.map((secs,originalIndex)=>({requiredGap:300-secs,originalIndex})).filter(t=>rules.tierSeconds[t.originalIndex]>0);
// Sort Descending: check hardest saves first
    saveTiers.sort((a, b) => b.requiredGap - a.requiredGap);
    
    let lastHitTime = null;

    const pushWindows=rules.pushWindows;
    for (let hit of validHitsForSaves) {
      const extra=payoutExtraHitMetrics_(hit,targetFactionId,pushWindows);
      stats[hit.aId].wlh+=extra.warlord;
      stats[hit.aId].ph+=extra.push;
      if (lastHitTime !== null) {
        let gap = (hit.time - lastHitTime) / 1000;
        if (gap <= 300 && stats[hit.aId]) {
          for (let tier of saveTiers) {
            if (gap >= tier.requiredGap) {
              stats[hit.aId].cs += 1; // Increment Raw Total Saves
              stats[hit.aId][`t${tier.originalIndex}`] += 1; // Increment Specific Tier Count
              break; 
            }
          }
        }
      }
      lastHitTime = hit.time;
    }
  // ---> 5. ENFORCE LIMITS <---
  // War hit cap remains per-member.
  for (let id in stats) {
    if (stats[id].wh > personalWarLimit) {
      let overflowHits = stats[id].wh - personalWarLimit;
      stats[id].ch += overflowHits;
      stats[id].wh = personalWarLimit;
      stats[id].abr = Math.min(stats[id].abr, stats[id].wh);
    }
  }

  // Max Chain Hits is faction-wide, not per-member. Remove the newest
  // qualifying non-war hits first until the faction total reaches the cap.
  let factionChainTotal = 0;
  for (let id in stats) factionChainTotal += Math.max(0, Number(stats[id].ch) || 0);

  if (factionChainTotal > factionChainLimit) {
    let chainToRemove = factionChainTotal - factionChainLimit;
    const chainEvents=rdEvents.filter(e=>e.aFac===myFactionId&&stats[e.aId]&&e.respect>0&&(!targetFactionId||e.dFac!==targetFactionId)&&/hospitalized|attacked|mugged/.test(e.result)).map(e=>({time:e.time,aId:e.aId}));
    chainEvents.sort((a, b) => b.time - a.time);
    for (let i = 0; i < chainEvents.length && chainToRemove > 0; i++) {
      const id = chainEvents[i].aId;
      if (stats[id] && stats[id].ch > 0) {
        stats[id].ch--;
        chainToRemove--;
      }
    }

    // If historical/official totals exceed what RD can reconcile, finish the
    // cap deterministically without allowing the faction total to exceed it.
    if (chainToRemove > 0) {
      warnings.push('Chain cap required legacy deterministic fallback.');
      const ids = Object.keys(stats).sort();
      for (let i = ids.length - 1; i >= 0 && chainToRemove > 0; i--) {
        const id = ids[i];
        const take = Math.min(stats[id].ch, chainToRemove);
        stats[id].ch -= take;
        chainToRemove -= take;
      }
    }
  }


  if(Object.keys(stats).length>500)throw Error("Too many report members.");
  const rows=Object.keys(stats).map(k=>{
    const s=stats[k],x=splits.get(k),metrics=Object.fromEntries(KEYS.map((m,i)=>[m,[s.wh,s.wa,s.wl,s.wi,s.ch,s.cs,s.ret,s.res,s.abr,s.ws,s.t0,s.t1,s.t2,s.wlh,s.ph][i]]));
    const reconciled=x?.known&&Math.abs(x.raw+x.bonus-s.res)<=1e-6*Math.max(1,s.res);
    return {id:k,name:s.name+(roster.has(k)?"":" (Left Faction)"),metrics,raw:reconciled?x.raw:null,bonus:reconciled?x.bonus:null,milestone:x?.known?x.milestone:null,bountyRefund:0,adjustment:0};
  });
  const allKnown=[...splits.values()].every(x=>x.known);
  warnings.push("Preview only: source coverage, metric parity and official totals require verification.");
  return {mode:input.mode,factionId:myFactionId,warId:input.mode==="war"?id(input.warId):"",chainIds:[...chainIds],window:{start,end},rows,attackCount:rdEvents.length,milestoneTotal:allKnown?[...splits.values()].reduce((a,x)=>a+x.milestone,0):null,warnings};
}
function pool(input){
  const revenue=n(input.revenue,"revenue"),expenses=(input.expenses||[]).map(e=>({category:String(e.category||"Expense"),amount:n(e.amount,"expense")}));
  const net=revenue-expenses.reduce((a,e)=>a+e.amount,0);
  if(net<0)throw Error("Expenses exceed revenue.");
  const fraction=n(input.cutFraction,"faction deduction");if(fraction>1)throw Error("Invalid faction deduction.");
  const cap=input.maxCut===null||input.maxCut===undefined?Infinity:n(input.maxCut,"max cut");
  const deduction=Math.min(net*fraction,cap);
  return {revenue,expenses,net,deduction,pool:net-deduction};
}
return Object.freeze({build,pool,metrics:KEYS,attackHeaders:HEADER});
});
