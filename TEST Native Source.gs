// Read-only source export and isolated web result projection. TEST workbook only.
function testNativeNumber_(v,label,blank=false){
  if(blank&&(v===""||v===null||v===undefined))return 0;
  if(typeof v!=="number"||!Number.isFinite(v))throw Error("Missing numeric "+label);
  return v;
}
function testNativeId_(v){const s=String(v??"").replace(/,/g,"").trim();if(!/^[1-9]\d*$/.test(s))throw Error("Invalid report or member ID");return s;}
function testNativeTable_(sheet,required){
  if(!sheet)throw Error("Required source sheet missing.");
  const data=sheet.getDataRange().getValues();
  const i=data.findIndex(row=>required.every(k=>row.map(x=>String(x).trim().toLowerCase()).includes(k.toLowerCase())));
  if(i<0)throw Error("Required source headers missing.");
  const headers=data[i].map(v=>String(v).trim().toLowerCase());
  return data.slice(i+1).filter(row=>row.some(v=>v!==""&&v!==null)).map(row=>Object.fromEntries(required.map(k=>[k,row[headers.indexOf(k.toLowerCase())]])));
}
function buildTestNativeSource_(){
  const ctx=assertTestCalculationReady_(),ss=ctx.ss,dash=ss.getSheetByName(SETTINGS.dashboardSheet),window=testReadPayoutWindow_(dash),sel=testReportSelection_(dash);
  if(!sel.chains.length)throw Error("Select at least one official chain report for this version.");
  const factionId=ctx.spec.id,roster=testNativeTable_(ss.getSheetByName(SETTINGS.rosterSheet),["Member ID","Name"]).map(m=>({id:testNativeId_(m["Member ID"]),name:String(m.Name)}));
  let warReport=null,opponentId="",warEnd=null;
  if(sel.war){
    const sheet=ss.getSheetByName("Official War Report");
    const all=testNativeTable_(sheet,["Faction ID","Member ID","Member Name","Total Attacks","War Score"]);
    const factions=[...new Set(all.map(m=>testNativeId_(m["Faction ID"])))];
    if(factions.length!==2||!factions.includes(factionId))throw Error("Official war scope mismatch");
    opponentId=factions.find(f=>f!==factionId);
    warReport={id:sel.war,factionId,opponentId,members:all.filter(m=>testNativeId_(m["Faction ID"])===factionId).map(m=>({id:testNativeId_(m["Member ID"]),name:String(m["Member Name"]),attacks:testNativeNumber_(m["Total Attacks"],"war hits"),score:testNativeNumber_(m["War Score"],"war score")}))};
    const v=sheet.getRange("B4").getValue();
    const t=v instanceof Date?v.getTime():Date.parse(String(v)+" GMT");
    if(Number.isFinite(t))warEnd=new Date(t).toISOString();
  }
  const chainMembers=testNativeTable_(ss.getSheetByName("Official Chain Report"),["Member ID","Respect","Leave","Mug","Hosp"]).map(m=>({id:testNativeId_(m["Member ID"]),respect:testNativeNumber_(m.Respect,"respect"),leave:testNativeNumber_(m.Leave,"leave"),mug:testNativeNumber_(m.Mug,"mug"),hosp:testNativeNumber_(m.Hosp,"hosp")}));
  const rd=ss.getSheetByName(SETTINGS.rdSheet);
  if(rd.getLastRow()<2||rd.getLastRow()>50001)throw Error("No bounded raw attack window.");
  const rows=rd.getRange(1,1,rd.getLastRow(),19).getValues();
  if(!ROB_ATTACK_WAREHOUSE_HEADERS.every((h,i)=>rows[0][i]===h))throw Error("Raw attack column mismatch.");
  const attacks=[rows[0],...rows.slice(1).map(row=>{
    const out=row.slice();
    for(const i of [1,2]){const t=testAttackEndEpoch_(out[i]);if(!Number.isFinite(t))throw Error("Invalid attack timestamp");out[i]=new Date(t).toISOString();}
    return out;
  })];
  const hit=findLabelCell_(dash,"Watch Time Limit");
  if(!hit)throw Error("Watch tier block missing.");
  const tierSeconds=dash.getRange(hit.labelRange.getRow()+1,hit.labelRange.getColumn(),3,1).getDisplayValues().flat().map(v=>{
    if(!v)return 0;const parts=v.split(":").map(Number);if(parts.some(x=>!Number.isFinite(x)))throw Error("Invalid tier threshold");
    return parts.length===3?parts[0]*3600+parts[1]*60+parts[2]:parts.length===2?parts[0]*60+parts[1]:parts[0]*60;
  });
  const limit=label=>{const v=labelValue_(dash,label,"");return v===""?null:testNativeNumber_(Number(v),label);};
  const rules={tierSeconds,pushWindows:payoutPushWindows_(readPushSettingsFromDashboard_(dash)),globalHitLimit:limit("Total Hits (Max Limit)"),personalWarLimit:limit("Max War Hits"),factionChainLimit:limit("Max Chain Hits (Faction Total)"),payPostWar:String(labelValue_(dash,"Pay Post-War Chain?","Yes")).toLowerCase()==="yes"};
  return {schema:"rob-native-payout-v1",mode:sel.war?"war":"chain",factionId,warId:sel.war,opponentId,warEnd,start:new Date(window.start).toISOString(),end:new Date(window.end).toISOString(),roster,warReport,chainReports:[{id:sel.chains[0],combinedIds:sel.chains,factionId,members:chainMembers}],attacks,rules,source:"TEST workbook verified source selection; coverage not certified"};
}
function exportTestNativeSource(){
  const data=withTestWorkspaceLock_(()=>buildTestNativeSource_());
  const safe=JSON.stringify(data).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
  const html=HtmlService.createHtmlOutput('<p>Raw source only. No Payouts calculations, payment links, or API keys. Keep private. Load in Real War → Prepare war / chain.</p><textarea id="data" style="width:98%;height:240px" readonly>'+safe+'</textarea><button onclick="save()">Download source JSON</button><script>function save(){const u=URL.createObjectURL(new Blob([document.getElementById("data").value],{type:"application/json"}));const a=document.createElement("a");a.href=u;a.download="rob-native-source.json";a.click();URL.revokeObjectURL(u);}</script>').setWidth(600).setHeight(380);
  SpreadsheetApp.getUi().showModalDialog(html,"Export native report source");
}
function testPreviewValues_(data,factionId){
  if(!data||data.schema!=="rob-payout-comparison-v1"||String(data.factionId)!==String(factionId)||data.provenance!=="Native web TEST preview — not approved")throw Error("Expected matching native web TEST preview.");
  if(data.warId)testNativeId_(data.warId);
  if(!Array.isArray(data.chainIds)||!data.chainIds.length||data.chainIds.length>100)throw Error("Missing chain identity.");
  data.chainIds.forEach(testNativeId_);
  const p=data.payouts,f=data.finalPayout;
  if(!Array.isArray(p)||p.length<3||p.length>500||!Array.isArray(f)||f.length!==p.length-1)throw Error("Invalid preview dimensions.");
  if(p[1][0]!=="Member ID"||p[1][3]!=="Payout"||p[1][19]!=="Total Points"||f[0][0]!=="Member ID"||f[0][5]!=="Total Final Payout ($)")throw Error("Unexpected preview headers.");
  const ids=new Set(),finals=new Map();
  for(const row of f.slice(1)){if(!Array.isArray(row)||row.length!==6)throw Error("Invalid final preview row.");const id=testNativeId_(row[0]);if(finals.has(id))throw Error("Duplicate final member.");for(const v of row.slice(2))testNativeNumber_(v,"final payout");finals.set(id,row);}
  const safe=v=>typeof v==="string"&&/^[=+\-@]/.test(v)?"'"+v:v===null?"":v;
  const output=[["Member ID","Name","War payout","Bounty refunds","Adjustment","Unrounded final","Preview payable","Total points"]];
  for(const row of p.slice(2)){
    if(!Array.isArray(row)||row.length!==22)throw Error("Invalid payout preview row.");
    const id=testNativeId_(row[0]),fr=finals.get(id);if(ids.has(id)||!fr)throw Error("Preview member mismatch.");ids.add(id);
    if(Math.abs(testNativeNumber_(row[3],"payout")-fr[2])>1e-6||Math.abs(fr[2]+fr[3]+fr[4]-fr[5])>1e-5||fr[3]<0||fr[5]<0)throw Error("Inconsistent preview amount.");
    output.push([id,safe(String(row[1])),fr[2],fr[3],fr[4],fr[5],Math.floor(fr[5]),testNativeNumber_(row[19],"points")]);
  }
  return output;
}
function importWebPreview(raw){
  return withTestWorkspaceLock_(()=>{
    const ctx=requireTestFactionContext_();if(typeof raw!=="string"||raw.length>2000000)throw Error("Invalid preview payload.");
    const data=JSON.parse(raw),values=testPreviewValues_(data,ctx.spec.id),name="Web Payout Preview",marker="ROB TEST web preview — NOT APPROVED";
    const pool=testNativeNumber_(data.pool,"pool");if(pool<0)throw Error("Invalid pool.");
    let sh=ctx.ss.getSheetByName(name);
    if(sh&&sh.getLastRow()>0&&sh.getRange("A1").getValue()!==marker)throw Error("Existing sheet is not a recognized TEST preview; left untouched.");
    if(!sh)sh=ctx.ss.insertSheet(name);
    const rows=[[marker,"","","","","","",""],["Faction",ctx.spec.name,"War ID",String(data.warId||""),"Chain IDs",String((data.chainIds||[]).join(",")),"Net pool",pool],...values];
    if(sh.getMaxRows()<rows.length)sh.insertRowsAfter(sh.getMaxRows(),rows.length-sh.getMaxRows());
    sh.getRange(1,1,Math.max(sh.getLastRow(),rows.length),8).clearContent();
    sh.getRange(1,1,rows.length,8).setValues(rows);
    sh.getRange("A1:H1").setBackground("#4c1130").setFontColor("white").setFontWeight("bold");
    sh.getRange("A3:H3").setFontWeight("bold");sh.setFrozenRows(3);
    sh.getRange(4,3,values.length-1,5).setNumberFormat("#,##0.00");
    return "Loaded "+(values.length-1)+" members into Web Payout Preview only. No payment authority.";
  });
}
function showImportWebPreview(){
  requireTestWorkbook_();
  const h=HtmlService.createHtmlOutput('<p>Paste the native website comparison JSON. Only the dedicated Web Payout Preview tab will be updated.</p><textarea id="data" style="width:98%;height:210px"></textarea><button onclick="run()">Import TEST preview</button><p id="status"></p><script>function run(){google.script.run.withSuccessHandler(x=>document.getElementById("status").textContent=x).withFailureHandler(e=>document.getElementById("status").textContent=e.message).importWebPreview(document.getElementById("data").value)}</script>').setWidth(600).setHeight(350);
  SpreadsheetApp.getUi().showModalDialog(h,"Import web payout preview");
}
