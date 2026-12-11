// TEST-only provenance. Source coverage is never asserted just because a window loaded.
const TEST_RD_RECEIPT="PAYOUT_TEST_RD_RECEIPT";
const TEST_OFFICIAL_RECEIPT="PAYOUT_TEST_OFFICIAL_RECEIPT";
const TEST_WORKSPACE_MODE="PAYOUT_TEST_WORKSPACE_MODE";
const TEST_CALC_RECEIPT="PAYOUT_TEST_CALC_RECEIPT";
function testDateParts_(v){
  if(v===null||v===undefined||v==="")throw Error("Select both payout dates.");
  let d;
  if(Object.prototype.toString.call(v)==="[object Date]")d=v;
  else if(typeof v==="number"&&Number.isFinite(v)&&v>=20000&&v<=100000)d=new Date(Math.floor(v-25569)*86400000);
  else if(/^\d{4}-\d{2}-\d{2}$/.test(String(v).trim())){
    const s=String(v).trim();d=new Date(s+"T00:00:00Z");
    if(!Number.isFinite(d.getTime())||d.toISOString().slice(0,10)!==s)throw Error("Invalid payout date.");
  }else throw Error("Invalid payout date. Choose a date in the Dashboard.");
  if(!Number.isFinite(d.getTime()))throw Error("Invalid payout date.");
  return Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),d.getUTCDate());
}
function testTimeMillis_(v,end){
  if(v===null||v===undefined||v==="")return end?86399000:0;
  if(Object.prototype.toString.call(v)==="[object Date]"&&Number.isFinite(v.getTime()))return v.getUTCHours()*3600000+v.getUTCMinutes()*60000+v.getUTCSeconds()*1000;
  if(typeof v==="number"&&Number.isFinite(v)&&v>=0&&v<1)return Math.min(86399000,Math.round(v*86400)*1000);
  const m=String(v).trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if(!m||Number(m[1])>23||Number(m[2])>59||Number(m[3]||0)>59)throw Error("Invalid payout time. Use HH:mm:ss UTC.");
  return Number(m[1])*3600000+Number(m[2])*60000+Number(m[3]||0)*1000;
}
function testWindowFromInputs_(startDate,startTime,endDate,endTime){
  const start=testDateParts_(startDate)+testTimeMillis_(startTime,false),end=testDateParts_(endDate)+testTimeMillis_(endTime,true)+999;
  if(end<start||end-start>90*86400000)throw Error("Payout window invalid or exceeds 90 days.");
  return {start,end};
}
function testReadPayoutWindow_(dash){
  const input=label=>{const hit=findLabelCellInRange_(dash,"E2:F8",label);if(!hit)throw Error("Missing Dashboard "+label);return hit.value;};
  return testWindowFromInputs_(input("Start Date"),input("Start Time"),input("End Date"),input("End Time"));
}
function testReportSelection_(dash){
  const war=String(labelValue_(dash,"War Report ID","")||"").trim();
  const chains=[...new Set(String(labelValue_(dash,"Chain Report ID","")||"").split(",").map(s=>s.trim()).filter(Boolean))].sort();
  if((war&&!/^\d+$/.test(war))||chains.some(id=>!/^\d+$/.test(id)))throw Error("Invalid report ID.");
  return {war,chains};
}
function testReceiptMatches_(receipt,key,window,source){
  return !!receipt&&receipt.key===key&&receipt.start===window.start&&receipt.end===window.end&&receipt.source===source&&Number.isInteger(receipt.rows)&&receipt.rows>=0;
}
function testParseProperty_(props,key){try{return JSON.parse(props.getProperty(key)||"null");}catch(_e){return null;}}
function testCurrentRdReceipt_(ctx){
  try{
    const dash=ctx.ss.getSheetByName(SETTINGS.dashboardSheet),window=testReadPayoutWindow_(dash);
    const r=testParseProperty_(ctx.props,TEST_RD_RECEIPT);
    if(!testReceiptMatches_(r,ctx.key,window,testAttackSource_(ctx.ss)))return null;
    const rd=ctx.ss.getSheetByName(SETTINGS.rdSheet);
    if(!rd||rd.getLastRow()!==r.rows+1)return null;
    return r;
  }catch(_e){return null;}
}
function assertTestWorkingMode_(ctx){
  if(ctx.props.getProperty(TEST_WORKSPACE_MODE)==="archive")throw Error("Historical snapshot is read-only. Use TEST faction → Start fresh working report before recalculation.");
}
function assertTestCalculationReady_(){
  const ctx=requireTestFactionContext_();assertTestWorkingMode_(ctx);
  const r=testCurrentRdReceipt_(ctx);
  if(!r)throw Error("Attack data is not verified for the selected faction, source and time window. Fetch official reports or pull raw attack data first.");
  const sel=testReportSelection_(ctx.ss.getSheetByName(SETTINGS.dashboardSheet));
  if(sel.war||sel.chains.length){
    const official=testParseProperty_(ctx.props,TEST_OFFICIAL_RECEIPT);
    if(!official||official.importId!==r.importId||official.war!==sel.war||JSON.stringify(official.chains)!==JSON.stringify(sel.chains))throw Error("Selected official reports have not been refreshed for this attack import.");
  }
  return ctx;
}
function testNormalizeImportedAttacks_(data,headers,factionId,window){
  if(!Array.isArray(data)||!data.length||!headers.every((h,i)=>String(data[0][i]).trim()===h))throw Error("Invalid attack column contract.");
  const rows=[],seen=new Map();let duplicates=0;
  for(const original of data.slice(1)){
    const row=original.slice(0,headers.length);
    if(row.length!==headers.length)throw Error("Incomplete attack row.");
    const id=testFactionCleanId_(row[0]),a=testFactionCleanId_(row[5]),d=testFactionCleanId_(row[8]),end=testAttackEndEpoch_(row[2]);
    if(!/^\d+$/.test(id)||!Number.isFinite(end)||(a!==String(factionId)&&d!==String(factionId)))throw Error("Attack row outside selected faction or invalid identity.");
    if(end<window.start||end>window.end)continue;
    const start=testAttackEndEpoch_(row[1]);
    if(!Number.isFinite(start)||start>end)throw Error("Invalid attack start timestamp.");
    row[0]=id;row[1]=new Date(start);row[2]=new Date(end);
    // Source IDs and display names remain data, never executable formulas.
    for(const i of [4,7,9])if(typeof row[i]==="string"&&/^[=+\-@]/.test(row[i]))row[i]="'"+row[i];
    const sig=JSON.stringify(row);
    if(seen.has(id)){if(seen.get(id)!==sig)throw Error("Conflicting duplicate attack "+id+"; import stopped.");duplicates++;continue;}
    seen.set(id,sig);rows.push(row);
  }
  rows.sort((a,b)=>a[2]-b[2]||Number(a[0])-Number(b[0]));
  return {rows:[headers.slice(),...rows],duplicates};
}
function recordTestRdReceipt_(ctx,window,source,rows,duplicates){
  const r={key:ctx.key,start:window.start,end:window.end,source,rows,duplicates,importId:Utilities.getUuid(),loadedAt:new Date().toISOString()};
  ctx.props.setProperty(TEST_RD_RECEIPT,JSON.stringify(r));ctx.props.deleteProperty(TEST_OFFICIAL_RECEIPT);ctx.props.deleteProperty(TEST_CALC_RECEIPT);
  return r;
}
function invalidateTestRd_(ctx){
  ctx.props.deleteProperty(TEST_RD_RECEIPT);ctx.props.deleteProperty(TEST_OFFICIAL_RECEIPT);ctx.props.deleteProperty(TEST_CALC_RECEIPT);
}
function testArchivePayload_(archive,key){
  if(!archive||String(archive.faction_key||"")!==key)throw Error("Archived report faction mismatch.");
  const p=archive.payout;
  if(!p||!Array.isArray(p.headers)||p.headers.length<4||p.headers.length>100||!Array.isArray(p.top_row)||!Array.isArray(p.rows)||p.rows.length>2000||!p.rows.length)throw Error("Archived payout structure is incomplete.");
  const width=Math.max(p.headers.length,p.top_row.length,...p.rows.map(row=>Array.isArray(row)?row.length:Infinity));
  if(width>100||!Number.isFinite(width))throw Error("Invalid archived payout rows.");
  const labels=p.headers.map(x=>String(x||"").trim().toLowerCase());
  if(labels[0]!=="member id"||labels[1]!=="name")throw Error("Unrecognized archived payout layout.");
  const safe=v=>{if(v===null||v===undefined)return "";if(typeof v==="string")return /^[=+\-@]/.test(v)?"'"+v:v;if(typeof v==="number"&&Number.isFinite(v)||typeof v==="boolean")return v;throw Error("Invalid archived cell.");};
  const pad=row=>Array.from({length:width},(_,i)=>safe(row[i]));
  return {topRow:pad(p.top_row),headers:pad(p.headers),rows:p.rows.map(pad),colCount:width};
}
function startFreshTestWorkingReport(){
  const ctx=requireTestFactionContext_(),ui=SpreadsheetApp.getUi();
  if(ctx.props.getProperty(TEST_WORKSPACE_MODE)!=="archive"){ctx.ss.toast("Already in working-report mode.","TEST payout",3);return;}
  if(ui.alert("Start fresh TEST report","Clear the currently viewed archived payout and derived local reports? The stored Railway archive is unchanged.",ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  return withTestWorkspaceLock_(()=>{
    const current=requireTestFactionContext_();
    if(current.key!==ctx.key||current.props.getProperty(TEST_WORKSPACE_MODE)!=="archive")throw Error("Workspace changed; reopen.");
    invalidateTestRd_(current);
    for(const name of ["RD","Official War Report","Official Chain Report","Final Payout","Awards","Payout Reconciliation"]){
      const sh=current.ss.getSheetByName(name);if(sh)sh.clearContents();
    }
    const payout=current.ss.getSheetByName(SETTINGS.payoutSheet);
    if(payout&&payout.getLastRow()>2)payout.getRange(3,1,payout.getLastRow()-2,payout.getLastColumn()).clearContent();
    const dash=current.ss.getSheetByName(SETTINGS.dashboardSheet);
    for(const label of ["War Report ID","Chain Report ID","Start Date","Start Time","End Date","End Time","War ID","Enemy Faction ID","Enemy Faction Name","Official War Start","Official War End","Total Revenue","- Temp Cost","- Revives","- Xanax","- Other Cost"])setDashboardValueByLabel_(dash,label,"");
    current.props.deleteProperty(TEST_WORKSPACE_MODE);
    resetPayoutRespectPresentation_(current.ss);
    dash.getRange("C31").setValue("Working report — choose new reports and time window");
    dash.getRange("C33").setValue("New import required");
  });
}

function recordTestCalculation_(ctx){
  const r=testCurrentRdReceipt_(ctx);
  if(!r)throw Error("Attack window changed during calculation; calculate again.");
  ctx.props.setProperty(TEST_CALC_RECEIPT,r.importId);
}
function assertTestCalculated_(){
  const ctx=assertTestCalculationReady_(),r=testCurrentRdReceipt_(ctx);
  if(ctx.props.getProperty(TEST_CALC_RECEIPT)!==r.importId)throw Error("Calculate Payout Metrics before generating Final Payouts.");
  return ctx;
}
function handleTestReportEdit_(e){
  if(!e?.range)return;
  const sheet=e.range.getSheet(),name=sheet.getName(),props=PropertiesService.getDocumentProperties();
  if(name===SETTINGS.rdSheet){invalidateTestRd_({props});return;}
  if(name==="Official War Report"||name==="Official Chain Report"){props.deleteProperty(TEST_OFFICIAL_RECEIPT);props.deleteProperty(TEST_CALC_RECEIPT);return;}
  if(name===SETTINGS.dashboardSheet){
    const touches=(r,c)=>e.range.getRow()<=r&&e.range.getLastRow()>=r&&e.range.getColumn()<=c&&e.range.getLastColumn()>=c;
    if(touches(32,3)||[3,4,5,6,7,8].some(r=>touches(r,6))){
      invalidateTestRd_({props});sheet.getRange("C33").setValue("Selection changed — import required");
    }
    props.deleteProperty(TEST_CALC_RECEIPT);
  }
  if(name===SETTINGS.payoutSheet&&e.range.getLastRow()>=3)props.deleteProperty(TEST_CALC_RECEIPT);
}
function checkTestWorkspaceReadiness(){
  const ctx=requireTestFactionContext_(),ui=SpreadsheetApp.getUi(),dash=ctx.ss.getSheetByName(SETTINGS.dashboardSheet);
  const out=["Faction: "+ctx.spec.name,"Mode: "+(ctx.props.getProperty(TEST_WORKSPACE_MODE)==="archive"?"Historical read-only":"Working report")];
  try{const w=testReadPayoutWindow_(dash);out.push("UTC window: "+new Date(w.start).toISOString()+" to "+new Date(w.end).toISOString());}catch(e){out.push(e.message);}
  const r=testCurrentRdReceipt_(ctx);out.push(r?"Attack rows: "+r.rows+" (coverage not certified)":"Attack import: required");
  try{assertTestCalculated_();out.push("Calculation receipt: current");}catch(e){out.push(e.message);}
  ui.alert("TEST workspace readiness",out.join("\n"),ui.ButtonSet.OK);
}
