// Derived report for the currently loaded RD window; never changes payment rows.
function buildRespectBreakdownRows_(data, factionId) {
  const result={status:"Unavailable — no loaded attack rows", rows:[], total:null};
  if (!Array.isArray(data)||data.length<2||!/^\d+$/.test(String(factionId))) return result;
  const hm=headerMapFromRow_(data[0]);
  const idx=n=>headerIndex_(hm,n,true);
  const aid=idx("Attack ID"),mid=idx("Attacker ID"),name=idx("Attacker Name");
  const fac=idx(["Attacker Faction","Attacker Faction ID"]),respect=idx("Respect");
  const mod=headerIndex_(hm,"Chain Bonus",false);
  const clean=v=>String(v??"").replace(/,/g,"").trim();
  const seen=new Map(), members=new Map();
  let incomplete=false;
  for (const row of data.slice(1)) {
    if (clean(row[fac])!==String(factionId)) continue;
    const id=clean(row[aid]),memberId=clean(row[mid]),raw=row[respect];
    if (!/^\d+$/.test(id)||!/^\d+$/.test(memberId)||raw===null||raw===""||!Number.isFinite(Number(raw))||Number(raw)<0) {incomplete=true;continue;}
    const key=JSON.stringify([memberId,Number(raw),mod>=0?row[mod]:null]);
    if (seen.has(id)) {if(seen.get(id)!==key) incomplete=true;continue;}
    seen.set(id,key);
    const p=payoutRespectBreakdown_(raw,mod>=0?row[mod]:null);
    const m=members.get(memberId)||{id:memberId,name:clean(row[name])||"ID "+memberId,raw:0,bonus:0,milestone:0,ordinary:0,gross:0,known:true};
    m.raw+=p.unscaledRespect;m.bonus+=p.bonusRespect;m.milestone+=p.milestoneRespect;m.ordinary+=p.ordinaryRespect;m.gross+=p.rawRespect;
    m.known=m.known&&p.splitKnown;members.set(memberId,m);
  }
  const list=[...members.values()].sort((a,b)=>b.gross-a.gross||a.id.localeCompare(b.id));
  const aggregate={id:"",name:"Faction total",raw:0,bonus:0,milestone:0,ordinary:0,gross:0,known:!incomplete&&list.length>0};
  for(const m of list){for(const key of ["raw","bonus","milestone","ordinary","gross"])aggregate[key]+=m[key];aggregate.known=aggregate.known&&m.known;}
  const safeName=v=>/^[=+\-@]/.test(v)?"'"+v:v;
  const output=m=>[m.id,safeName(m.name),m.known&&!incomplete?m.raw:"Unavailable",m.known&&!incomplete?m.bonus:"Unavailable",m.known&&!incomplete?m.milestone:"Unavailable",m.known&&!incomplete?m.ordinary:"Unavailable",incomplete?"Unavailable":m.gross,m.known&&!incomplete?"Loaded rows only":"Incomplete"];
  return {status:!list.length?"Unavailable — no matching faction rows":aggregate.known?"Loaded RD rows only — not payout cap-adjusted":"Incomplete — missing or conflicting inputs",rows:list.map(output),total:list.length?output(aggregate):null};
}
function refreshRespectBreakdown_(ss, data, factionId) {
  const title="Respect Breakdown";
  const marker="ROB respect breakdown — generated report v2";
  let sheet=ss.getSheetByName(title);
  if(sheet && sheet.getRange("A1").getDisplayValue()!==marker) {
    // Never overwrite an existing owner-created sheet.
    ss.toast("Respect Breakdown tab exists with unrecognized ownership; left unchanged.","Respect reporting",5);
    return;
  }
  let report;
  try { report=buildRespectBreakdownRows_(data,factionId); }
  catch (_e) { report={status:"Unavailable — required RD headers missing or invalid",rows:[],total:null}; }
  if(!sheet)sheet=ss.insertSheet(title);
  const rows=[[marker,"","","","","","",""],[report.status,"Faction "+String(factionId||"unknown"),"Generated UTC",new Date().toISOString(),"","","",""],["Member ID","Name","Raw before chain","Ordinary bonus","Milestone respect","Ordinary total","Total generated","Coverage"],...(report.total?[report.total]:[]),...report.rows];
  if(sheet.getMaxRows()<rows.length)sheet.insertRowsAfter(sheet.getMaxRows(),rows.length-sheet.getMaxRows());
  sheet.getRange(1,1,Math.max(rows.length,sheet.getLastRow()),8).clearContent();
  sheet.getRange(1,1,rows.length,8).setValues(rows);
  sheet.getRange(3,1,1,8).setFontWeight("bold").setBackground("#d9e7f4");
  if(rows.length>3)sheet.getRange(4,3,rows.length-3,5).setNumberFormat("#,##0.00");
  sheet.setFrozenRows(3);
}
