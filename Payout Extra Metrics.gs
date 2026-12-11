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
