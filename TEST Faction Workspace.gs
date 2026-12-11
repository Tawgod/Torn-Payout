// TEST-only bound workbook; never deploy this source to either original.
const PAYOUT_TEST_BOOK="1Joj-Pc5kHqpx1Uqxu_v0xsx7hGqt5kuwJ_blNxqxooI";
const PAYOUT_TEST_READY="ROB TEST FACTION SWITCH V1";
const PAYOUT_TEST_FACTIONS=Object.freeze({ironsides:{id:"40664",name:"Ironsides",legacyDataId:"1bej0H7TAtC88geS_u1y8mZw3uq-kM7-91E03MZHaTds"},resolute:{id:"46442",name:"The Resolute",legacyDataId:"1kfsedYzh7OQh1QpyYQs8KA8VTan-PfKYmjCpFkRq6yY"}});
const PAYOUT_TEST_TABS=["Dashboard","Payouts","Roster","RD","Bounties","Final Payout","Official War Report","Official Chain Report","War Archive","History","RD Manual","Awards","Respect Breakdown","Payout Reconciliation","Web Payout Preview","Bonus","Adjustments","Outside Hits"];
let payoutTestInternalSwitch_=false;
let payoutTestLockDepth_=0;
function withTestWorkspaceLock_(fn){
  requireTestWorkbook_();
  if(payoutTestLockDepth_)return fn();
  const lock=LockService.getScriptLock();if(!lock.tryLock(15000))throw Error("Another TEST operation is in progress.");
  payoutTestLockDepth_++;
  try{return fn();}finally{payoutTestLockDepth_--;lock.releaseLock();}
}
function isPayoutTestWorkbook_(){const s=SpreadsheetApp.getActiveSpreadsheet();return !!s&&s.getId()===PAYOUT_TEST_BOOK;}
function requireTestWorkbook_(){if(!isPayoutTestWorkbook_())throw Error("Restricted to the verified Ironsides TEST workbook.");return SpreadsheetApp.getActiveSpreadsheet();}
function testFactionSpec_(key){if(!Object.prototype.hasOwnProperty.call(PAYOUT_TEST_FACTIONS,key))throw Error("Unsupported TEST faction.");return PAYOUT_TEST_FACTIONS[key];}
function testFactionKeyForName_(name){return Object.keys(PAYOUT_TEST_FACTIONS).find(k=>PAYOUT_TEST_FACTIONS[k].name===name)||"";}
function testFactionCleanId_(v){return String(v??"").replace(/,/g,"").trim();}
function requireTestFactionContext_(){
  const ss=requireTestWorkbook_(),props=PropertiesService.getDocumentProperties();
  if(props.getProperty("PAYOUT_TEST_SWITCH_PENDING")&&!payoutTestInternalSwitch_)throw Error("TEST switch interrupted/in progress. Use Recover interrupted switch.");
  const key=String(props.getProperty("ARCHIVE_FACTION_KEY")||"").trim().toLowerCase(),spec=testFactionSpec_(key),cfg=ss.getSheetByName(SETTINGS.configSheet);
  if(!cfg||testFactionCleanId_(cfg.getRange("B7").getValue())!==spec.id)throw Error("TEST faction ID and Railway namespace disagree; no data operation performed.");
  return {ss,props,key,spec,cfg};
}
function requireTestSwitchReady_(ss){if(ss.getSheetByName(SETTINGS.configSheet).getRange("D1").getValue()!==PAYOUT_TEST_READY)throw Error("TEST bridge version not verified; switching disabled.");}
function blockTestExternalWrite_(){requireTestWorkbook_();throw Error("TEST workbook cannot publish payouts, write live archives, acknowledge bounties or change live bridge configuration.");}
function testReadPath_(path,method,key){
  if(String(method||"get").toLowerCase()!=="get")throw Error("TEST Railway access is read-only.");
  const parts=String(path||"").split("?");
  if(parts.length!==2||!/^\/api\/(?:torn|torn-news|rob-attack-warehouse|wars(?:\/\d+)?|records\/\d+|war-bounty-payouts(?:-reconciliation)?)$/.test(parts[0]))throw Error("TEST Railway endpoint not allowlisted.");
  const f=parts[1].split("&").map(p=>p.split("=")).filter(p=>decodeURIComponent(p[0])==="faction");
  if(f.length!==1||decodeURIComponent(f[0][1]||"")!==key)throw Error("TEST Railway request faction mismatch.");
}
function testFactionBasicRows_(json,key){
  const spec=testFactionSpec_(key);
  if(!json||json.error||testFactionCleanId_(json.ID??json.id??json.faction_id)!==spec.id)throw Error("Railway returned a different or unavailable faction; no switch.");
  const members=json.members;
  if(!members||typeof members!=="object"||Array.isArray(members))throw Error("Expected a faction roster.");
  const rows=Object.entries(members).map(([id,m])=>{
    if(!/^[1-9]\d*$/.test(id)||!m||typeof m!=="object")throw Error("Invalid member record.");
    const safe=v=>{const t=String(v??"");return /^[=+\-@]/.test(t)?"'"+t:t;};
    const ts=Number(m.last_action?.timestamp);
    return [id,safe(m.name||"Unknown"),Number(m.level)||0,safe(m.position||"Member"),Number(m.days_in_faction)||0,safe(m.status?.state||"Unknown"),Number.isFinite(ts)&&ts>0?new Date(ts*1000):"Unknown"];
  });
  if(!rows.length||rows.length>500)throw Error("Unexpected roster size.");
  return rows.sort((a,b)=>String(a[1]).localeCompare(String(b[1])));
}
function fetchTestFactionRoster_(key,props){
  testFactionSpec_(key);
  const url=String(props.getProperty("ARCHIVE_API_URL")||"").replace(/\/+$/,""),token=props.getProperty("ARCHIVE_API_TOKEN");
  if(!/^https:\/\//i.test(url)||!token)throw Error("Existing Railway TEST configuration unavailable.");
  const path="/api/torn?faction="+encodeURIComponent(key)+"&scope=faction&selections=basic";
  testReadPath_(path,"get",key);
  const r=UrlFetchApp.fetch(url+path,{method:"get",headers:{Authorization:"Bearer "+token},muteHttpExceptions:true,followRedirects:false});
  if(r.getResponseCode()!==200)throw Error("Railway faction read failed (HTTP "+r.getResponseCode()+"). No switch.");
  return testFactionBasicRows_(JSON.parse(r.getContentText()),key);
}
function ensureTestFactionSelector_(ss){
  const dash=ss.getSheetByName(SETTINGS.dashboardSheet);if(!dash)return false;
  const range=dash.getRange("B29:C33"),current=range.getValues();
  if(current[0][0]!=="TEST faction workspace"&&current.some(r=>r.some(v=>v!==""&&v!==null)))return false;
  if(current[3][0]!=="Attack data source"&&current.slice(3).some(r=>r.some(v=>v!==""&&v!==null)))return false;
  const props=PropertiesService.getDocumentProperties(),key=String(props.getProperty("ARCHIVE_FACTION_KEY")||"").trim().toLowerCase(),spec=testFactionSpec_(key),selected=current[1][1];
  const source=PAYOUT_TEST_ATTACK_SOURCES.includes(current[3][1])?current[3][1]:PAYOUT_TEST_ATTACK_SOURCES[0];
  range.setValues([["TEST faction workspace",spec.name],["Select TEST faction",testFactionKeyForName_(selected)?selected:spec.name],["Faction switch status",props.getProperty("PAYOUT_TEST_SWITCH_PENDING")?"Recovery required":"Choose faction; Faction Tools → TEST faction → Apply selection"],["Attack data source",source],["Attack source status",current[4][1]||"Not yet loaded — TEST coverage only"]]);
  dash.getRange("B29:C29").setBackground("#4c1130").setFontColor("white").setFontWeight("bold").setWrap(true);
  dash.getRange("B30:C33").setBackground("#ead1dc").setWrap(true);
  dash.getRange("C32").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(PAYOUT_TEST_ATTACK_SOURCES,true).setAllowInvalid(false).build());
  dash.getRange("C30").setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(Object.values(PAYOUT_TEST_FACTIONS).map(x=>x.name),true).setAllowInvalid(false).build());
  return true;
}
function handleTestFactionEdit_(e){
  if(!e||!e.range)return false;
  const sh=e.range.getSheet();
  if(sh.getName()!==SETTINGS.configSheet||e.range.getColumn()>2||e.range.getLastColumn()<2)return false;
  const touches=row=>e.range.getRow()<=row&&e.range.getLastRow()>=row;
  if(!touches(2)&&!touches(7))return false;
  const ss=requireTestWorkbook_(),props=PropertiesService.getDocumentProperties();
  const spec=testFactionSpec_(String(props.getProperty("ARCHIVE_FACTION_KEY")||"").trim().toLowerCase());
  if(!props.getProperty("PAYOUT_TEST_SWITCH_PENDING")){
    if(touches(7))sh.getRange("B7").setValue(Number(spec.id));
    if(touches(2))sh.getRange("B2").setValue(spec.legacyDataId);
  }
  ss.toast("Use the Dashboard TEST faction/source selectors instead of editing Config B2 or B7.","TEST faction",5);return true;
}
function testSnapshotProperty_(key){return "PAYOUT_TEST_SNAPSHOT_"+key;}
function testSnapshotSheet_(ss,item,key){
  const sh=ss.getSheetById(item.id);
  if(!sh||sh.getName()!==item.name||!item.name.startsWith("_TEST_SAVE_"+key+"_")||!sh.isSheetHidden())throw Error("TEST snapshot missing or changed.");
  return sh;
}
function readTestSnapshot_(ss,props,key){
  const raw=props.getProperty(testSnapshotProperty_(key));if(!raw)return null;
  const s=JSON.parse(raw);
  if(s.key!==key||!s.tabs||!Array.isArray(s.config)||s.config.length!==3)throw Error("Invalid TEST snapshot.");
  for(const [name,item] of Object.entries(s.tabs)){if(!PAYOUT_TEST_TABS.includes(name))throw Error("Unexpected snapshot tab.");testSnapshotSheet_(ss,item,key);}
  for(const name of ["Dashboard","Payouts","Roster","RD"])if(!s.tabs[name])throw Error("Incomplete TEST snapshot.");
  return s;
}
function testEncodeCell_(v){return v instanceof Date?{date:v.toISOString()}:{value:v};}
function testDecodeCell_(v){return Object.prototype.hasOwnProperty.call(v,"date")?new Date(v.date):v.value;}
function saveTestSnapshot_(ctx){
  const {ss,props,key,cfg}=ctx,tabs=PAYOUT_TEST_TABS.map(n=>ss.getSheetByName(n)).filter(Boolean),old=readTestSnapshot_(ss,props,key),cells=s=>s.getMaxRows()*s.getMaxColumns();
  if(ss.getSheets().reduce((a,s)=>a+cells(s),0)+tabs.reduce((a,s)=>a+cells(s),0)>8500000)throw Error("TEST snapshot would approach workbook cell limit; no data changed.");
  const snap={key,tabs:{},config:cfg.getRange("B4:B6").getValues().flat().map(testEncodeCell_),reportState:Object.fromEntries([TEST_RD_RECEIPT,TEST_OFFICIAL_RECEIPT,TEST_WORKSPACE_MODE,TEST_CALC_RECEIPT].map(k=>[k,props.getProperty(k)]))},created=[];
  try{
    for(const source of tabs){
      const copy=source.copyTo(ss);created.push(copy);
      copy.setName("_TEST_SAVE_"+key+"_"+Date.now()+"_"+source.getName());copy.hideSheet();
      snap.tabs[source.getName()]={id:copy.getSheetId(),name:copy.getName()};
    }
    for(const name of ["Dashboard","Payouts","Roster","RD"])if(!snap.tabs[name])throw Error("Required working tab missing.");
    for(const item of Object.values(snap.tabs))testSnapshotSheet_(ss,item,key);
    props.setProperty(testSnapshotProperty_(key),JSON.stringify(snap));return {snap,old};
  }catch(err){for(const sheet of created)try{ss.deleteSheet(sheet);}catch(_e){}throw err;}
}
function deleteOldTestSnapshot_(ss,old,key){if(old)for(const item of Object.values(old.tabs))try{ss.deleteSheet(testSnapshotSheet_(ss,item,key));}catch(_e){}}
function restoreTestSnapshot_(ss,props,snapshot){
  for(const name of PAYOUT_TEST_TABS){
    const item=snapshot.tabs[name];let target=ss.getSheetByName(name);
    if(!item){if(target)target.clearContents();continue;}
    const source=testSnapshotSheet_(ss,item,snapshot.key);if(!target)target=ss.insertSheet(name);
    const nr=source.getMaxRows(),nc=source.getMaxColumns();
    if(target.getMaxRows()<nr)target.insertRowsAfter(target.getMaxRows(),nr-target.getMaxRows());
    if(target.getMaxColumns()<nc)target.insertColumnsAfter(target.getMaxColumns(),nc-target.getMaxColumns());
    target.getRange(1,1,target.getMaxRows(),target.getMaxColumns()).breakApart();
    target.clear();
    source.getRange(1,1,nr,nc).copyTo(target.getRange(1,1,nr,nc),SpreadsheetApp.CopyPasteType.PASTE_NORMAL,false);
    target.setFrozenRows(source.getFrozenRows());target.setFrozenColumns(source.getFrozenColumns());target.setHiddenGridlines(source.hasHiddenGridlines());
    // The active tabs keep their standard dimensions. Preserve only the
    // nonstandard dashboard/payout widths and known visibility controls.
    if(name==="Dashboard"||name==="Payouts"){
      for(let c=1;c<=Math.min(nc,26);c++)target.setColumnWidth(c,source.getColumnWidth(c));
    }
    if(name==="Payouts")for(const c of [1,20,22])if(c<=nc){
      if(source.isColumnHiddenByUser(c))target.hideColumns(c);else target.showColumns(c);
    }
  }
  const cfg=ss.getSheetByName(SETTINGS.configSheet);
  cfg.getRange("B4:B6").setValues(snapshot.config.map(x=>[testDecodeCell_(x)]));
  cfg.getRange("B2").setValue(testFactionSpec_(snapshot.key).legacyDataId);
  cfg.getRange("B7").setValue(Number(testFactionSpec_(snapshot.key).id));props.setProperty("ARCHIVE_FACTION_KEY",snapshot.key);
  for(const k of [TEST_RD_RECEIPT,TEST_OFFICIAL_RECEIPT,TEST_WORKSPACE_MODE,TEST_CALC_RECEIPT]){const v=snapshot.reportState?.[k];if(v)props.setProperty(k,v);else props.deleteProperty(k);}
}
function writeTestRoster_(ss,rows){
  let sh=ss.getSheetByName(SETTINGS.rosterSheet);if(!sh)sh=ss.insertSheet(SETTINGS.rosterSheet);
  sh.clearContents();sh.getRange(1,1,1,SETTINGS.rosterHeaders.length).setValues([SETTINGS.rosterHeaders]).setFontWeight("bold");
  sh.getRange(2,1,rows.length,SETTINGS.rosterHeaders.length).setValues(rows);sh.getRange(2,7,rows.length,1).setNumberFormat("m/d/yyyy h:mm am/pm");sh.setFrozenRows(1);
}
function initializeTestFaction_(ctx,key,roster){
  const {ss,props,cfg}=ctx;
  invalidateTestRd_(ctx);props.deleteProperty(TEST_WORKSPACE_MODE);
  for(const name of PAYOUT_TEST_TABS){
    const sh=ss.getSheetByName(name);if(!sh)continue;
    if(["Dashboard","Payouts","Official War Report","Official Chain Report","Awards","Respect Breakdown","Payout Reconciliation","Web Payout Preview"].includes(name)){sh.getDataRange().breakApart();sh.clearContents();}
    else if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).clearContent();
  }
  cfg.getRange("B4:B6").clearContent();cfg.getRange("B2").setValue(testFactionSpec_(key).legacyDataId);cfg.getRange("B7").setValue(Number(testFactionSpec_(key).id));props.setProperty("ARCHIVE_FACTION_KEY",key);
  writeTestRoster_(ss,roster);
  const rd=ss.getSheetByName(SETTINGS.rdSheet);if(rd)rd.getRange(1,1,1,ROB_ATTACK_WAREHOUSE_HEADERS.length).setValues([ROB_ATTACK_WAREHOUSE_HEADERS]);
  buildDashboard(true);buildPayoutTab();
  const p=ss.getSheetByName(SETTINGS.payoutSheet),defaults=PAYOUT_PRESETS[testFactionSpec_(key).id].presets["Real War"].weights.slice();
  p.getRange("E1:S1").setValues([[...defaults,0,0]]);ensurePayoutRespectColumns_(p);resetPayoutRespectPresentation_(ss);
}
function finalizeTestFactionSwitch_(ss,props){
  if(!ensureTestFactionSelector_(ss))throw Error("TEST selector area occupied.");
  const key=String(props.getProperty("ARCHIVE_FACTION_KEY")),dash=ss.getSheetByName(SETTINGS.dashboardSheet);
  dash.getRange("C29:C31").setValues([[testFactionSpec_(key).name],[testFactionSpec_(key).name],[props.getProperty(TEST_WORKSPACE_MODE)==="archive"?"Archived payout — read-only values":"Ready — TEST only; Railway reads"]]);
  syncPayoutRespectVisibility_(ss);SpreadsheetApp.flush();props.setProperty("PAYOUT_TEST_CONTEXT_REVISION",String(Date.now()));props.deleteProperty("PAYOUT_TEST_SWITCH_PENDING");
}
function applySelectedTestFaction(){
  const initial=requireTestFactionContext_();requireTestSwitchReady_(initial.ss);
  const selected=testFactionKeyForName_(initial.ss.getSheetByName(SETTINGS.dashboardSheet).getRange("C30").getValue());testFactionSpec_(selected);
  if(selected===initial.key){initial.ss.toast("Already viewing "+initial.spec.name+".","TEST faction",3);return;}
  const ui=SpreadsheetApp.getUi();
  if(ui.alert("Switch TEST faction","Save current local test workspace and switch to "+testFactionSpec_(selected).name+"? A previously saved workspace will be restored. No live archive or payment writes.",ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  const lock=LockService.getScriptLock();if(!lock.tryLock(15000))throw Error("Another TEST operation is in progress.");
  try{
    const ctx=requireTestFactionContext_();
    if(ctx.key!==initial.key||testFactionKeyForName_(ctx.ss.getSheetByName(SETTINGS.dashboardSheet).getRange("C30").getValue())!==selected)throw Error("Selection changed; confirm again.");
    const roster=fetchTestFactionRoster_(selected,ctx.props),prior=readTestSnapshot_(ctx.ss,ctx.props,selected);
    ctx.props.setProperty("PAYOUT_TEST_SWITCH_PENDING",JSON.stringify({source:ctx.key,target:selected,stage:"snapshotting"}));
    payoutTestInternalSwitch_=true;payoutTestLockDepth_++;
    let saved;
    try{saved=saveTestSnapshot_(ctx);}catch(err){ctx.props.deleteProperty("PAYOUT_TEST_SWITCH_PENDING");throw err;}
    ctx.props.setProperty("PAYOUT_TEST_SWITCH_PENDING",JSON.stringify({source:ctx.key,target:selected,stage:"restoring"}));
    if(prior)restoreTestSnapshot_(ctx.ss,ctx.props,prior);else initializeTestFaction_(ctx,selected,roster);
    requireTestFactionContext_();finalizeTestFactionSwitch_(ctx.ss,ctx.props);deleteOldTestSnapshot_(ctx.ss,saved.old,ctx.key);
    ctx.ss.toast("TEST workspace switched to "+testFactionSpec_(selected).name+".","TEST faction",5);
  }finally{payoutTestInternalSwitch_=false;payoutTestLockDepth_=0;lock.releaseLock();}
}
function recoverTestFactionSwitch(){
  const ss=requireTestWorkbook_(),props=PropertiesService.getDocumentProperties(),lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error("Another TEST operation is in progress.");
  try{
    const raw=props.getProperty("PAYOUT_TEST_SWITCH_PENDING");if(!raw){ss.toast("No interrupted TEST switch.","TEST faction",3);return;}
    const pending=JSON.parse(raw);
    if(pending.stage==="snapshotting"){
      // No active working tabs were changed before the restoring stage.
      props.deleteProperty("PAYOUT_TEST_SWITCH_PENDING");requireTestFactionContext_();ensureTestFactionSelector_(ss);return;
    }
    const snapshot=readTestSnapshot_(ss,props,pending.source);if(!snapshot)throw Error("Source snapshot unavailable; leave working data unchanged.");
    payoutTestInternalSwitch_=true;payoutTestLockDepth_++;restoreTestSnapshot_(ss,props,snapshot);requireTestFactionContext_();finalizeTestFactionSwitch_(ss,props);
    ss.toast("Previous TEST workspace recovered.","TEST faction",5);
  }finally{payoutTestInternalSwitch_=false;payoutTestLockDepth_=0;lock.releaseLock();}
}
function verifyBothTestFactionConnections(){
  const {props}=requireTestFactionContext_(),result=[];
  for(const key of Object.keys(PAYOUT_TEST_FACTIONS)){try{result.push(testFactionSpec_(key).name+": verified "+fetchTestFactionRoster_(key,props).length+" roster members");}catch(_e){result.push(testFactionSpec_(key).name+": unavailable / identity not verified");}}
  const ui=SpreadsheetApp.getUi();ui.alert("TEST Railway connection check",result.join("\n"),ui.ButtonSet.OK);
}

// Public reports can be requested by arbitrary ID, so verify ownership before
// any local RD/report refresh. No heuristic enemy-based faction fallback.
function assertTestWarReport_(json,factionId){
  const report=json?.rankedwarreport;
  if(!report||!report.factions||!Object.prototype.hasOwnProperty.call(report.factions,String(factionId)))throw Error("War report does not include the selected TEST faction.");
  return json;
}
function assertTestChainReport_(json,factionId){
  const r=json?.chainreport;
  if(!r||testFactionCleanId_(r.factionID??r.faction_id??r.faction?.id)!==String(factionId)||!r.members||typeof r.members!=="object"||!Object.keys(r.members).length)throw Error("Chain report faction or member data is not verified.");
  return json;
}
