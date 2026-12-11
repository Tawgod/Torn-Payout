// Presentation only: weighted E:S and Total Points T never move.
const PAYOUT_RESPECT_VIEW = Object.freeze({
  marker:"Respect details (display only)", rawHeader:"Raw respect (before chain)",
  bonusHeader:"Ordinary bonus respect", rawCol:21, bonusCol:22,
  dashboardMarker:"RESPECT SUMMARY — LOADED ATTACKS", checkboxLabel:"Show bonus on Payouts",
  checkbox:"C27"
});
function payoutRespectColumnsOwned_(sheet) {
  if(!sheet||sheet.getMaxColumns()<22)return false;
  const v=sheet.getRange(1,21,2,2).getValues(),cfg=PAYOUT_RESPECT_VIEW;
  return v[0][0]===cfg.marker&&v[1][0]===cfg.rawHeader&&v[1][1]===cfg.bonusHeader;
}
function ensurePayoutRespectColumns_(sheet) {
  if(!sheet||sheet.getMaxColumns()<22)return false;
  const cfg=PAYOUT_RESPECT_VIEW;
  if(!payoutRespectColumnsOwned_(sheet)){
    const range=sheet.getRange(1,21,Math.max(2,sheet.getLastRow()),2);
    if(range.getValues().some(row=>row.some(v=>v!==""&&v!==null))||
       range.getFormulas().some(row=>row.some(Boolean)))return false;
    sheet.getRange("U1:V2").setValues([[cfg.marker,""],[cfg.rawHeader,cfg.bonusHeader]]);
    sheet.getRange("U2:V2").setBackground("#d9e7f4").setFontWeight("bold").setWrap(true);
    sheet.getRange("U1").setNote("Display only. Use Dashboard → Show bonus on Payouts. Values appear only when loaded respect reconciles to Net Respect; payment weights stay in E:S.");
    sheet.getRange("V2").setNote("Ordinary chain scaling only; milestone awards are in the Dashboard and Awards.");
    sheet.setColumnWidth(21,155);sheet.setColumnWidth(22,145);
    sheet.hideColumns(22);
  }
  sheet.showColumns(21);
  return true;
}
function payoutRespectDashboardOwned_(sheet){
  const cfg=PAYOUT_RESPECT_VIEW;
  return !!sheet&&sheet.getRange("B21").getValue()===cfg.dashboardMarker&&sheet.getRange("B27").getValue()===cfg.checkboxLabel;
}
function ensurePayoutRespectDashboard_(sheet){
  if(!sheet)return false;
  const cfg=PAYOUT_RESPECT_VIEW;
  if(payoutRespectDashboardOwned_(sheet))return true;
  const range=sheet.getRange("B21:C27");
  if(range.getValues().some(row=>row.some(v=>v!==""&&v!==null))||
     range.getFormulas().some(row=>row.some(Boolean)))return false;
  range.setValues([[cfg.dashboardMarker,""],["Raw respect before chain","Unavailable"],["Ordinary bonus respect","Unavailable"],["Milestone respect","Unavailable"],["Total generated respect","Unavailable"],["Respect data coverage","No loaded report"],[cfg.checkboxLabel,false]]);
  sheet.getRange("B21:C21").setBackground("#3c78d8").setFontColor("white").setFontWeight("bold").setWrap(true);
  sheet.getRange("B22:C27").setBackground("#cfe2f3").setWrap(true);
  sheet.getRange("C22:C25").setNumberFormat("#,##0.00");
  sheet.getRange(cfg.checkbox).insertCheckboxes().setValue(false).setNote("Presentation only: displays the ordinary bonus column on Payouts. Does not affect weights, calculations, or payments.");
  return true;
}
function syncPayoutRespectVisibility_(ss){
  const dash=ss.getSheetByName(SETTINGS.dashboardSheet),payout=ss.getSheetByName(SETTINGS.payoutSheet);
  if(!payoutRespectColumnsOwned_(payout))return false;
  const show=payoutRespectDashboardOwned_(dash)&&dash.getRange(PAYOUT_RESPECT_VIEW.checkbox).getValue()===true;
  if(show)payout.showColumns(22);else payout.hideColumns(22);
  return true;
}
function handlePayoutRespectDisplayEdit_(e){
  if(!e||!e.range)return false;
  const sheet=e.range.getSheet();
  if(sheet.getName()!==SETTINGS.dashboardSheet||e.range.getA1Notation()!==PAYOUT_RESPECT_VIEW.checkbox||!payoutRespectDashboardOwned_(sheet))return false;
  syncPayoutRespectVisibility_(e.source||SpreadsheetApp.getActiveSpreadsheet());
  return true;
}
function refreshRespectSummaryDashboard_(ss,report){
  const dash=ss.getSheetByName(SETTINGS.dashboardSheet);
  if(!ensurePayoutRespectDashboard_(dash))return false;
  const t=report&&report.total;
  dash.getRange("C22:C26").setValues([[t?t[2]:"Unavailable"],[t?t[3]:"Unavailable"],[t?t[4]:"Unavailable"],[t?t[6]:"Unavailable"],[report?report.status:"No loaded report"]]);
  syncPayoutRespectVisibility_(ss);
  return true;
}
// Only report per-member values that reconcile to the already-calculated
// weighted Net Respect. Loaded RD alone is not proof of capped/official totals.
function payoutRespectDisplayRows_(payoutRows,report){
  const byId=new Map((report?.rows||[]).map(row=>[String(row[0]),row]));
  return payoutRows.map(row=>{
    const id=String(row[0]??"").replace(/,/g,"").trim();
    if(!/^\d+$/.test(id))return ["",""];
    const net=row[11],r=byId.get(id);
    if(typeof net!=="number"||!Number.isFinite(net)||!r||
      ![r[2],r[3],r[5]].every(v=>typeof v==="number"&&Number.isFinite(v))||
      Math.abs(r[2]+r[3]-net)>1e-6*Math.max(1,Math.abs(net)))return ["Unavailable","Unavailable"];
    return [r[2],r[3]];
  });
}
function refreshPayoutRespectPresentation_(ss,payout,report){
  if(!ensurePayoutRespectColumns_(payout))return false;
  const n=payout.getLastRow()-2;
  if(n>0){
    const rows=payout.getRange(3,1,n,12).getValues();
    payout.getRange(3,21,n,2).setValues(payoutRespectDisplayRows_(rows,report)).setNumberFormat("#,##0.00");
  }
  refreshRespectSummaryDashboard_(ss,report);
  syncPayoutRespectVisibility_(ss);
  return true;
}
function resetPayoutRespectPresentation_(ss,{preserveArchivedValues=false}={}){
  try{
    const dash=ss.getSheetByName(SETTINGS.dashboardSheet),payout=ss.getSheetByName(SETTINGS.payoutSheet);
    if(payoutRespectDashboardOwned_(dash)){
      dash.getRange("C22:C26").setValues([["Unavailable"],["Unavailable"],["Unavailable"],["Unavailable"],["No current verified report"]]);
      dash.getRange(PAYOUT_RESPECT_VIEW.checkbox).setValue(false);
    }
    if(payoutRespectColumnsOwned_(payout)){
      if(!preserveArchivedValues&&payout.getLastRow()>2)payout.getRange(3,21,payout.getLastRow()-2,2).clearContent();
      payout.hideColumns(22);
    }
    const report=ss.getSheetByName("Respect Breakdown");
    if(report&&report.getRange("A1").getValue()==="ROB respect breakdown — generated report v2"){
      if(report.getLastRow()>3)report.getRange(4,1,report.getLastRow()-3,8).clearContent();
      report.getRange("A2:D2").setValues([["Unavailable — no current verified report","","",""]]);
    }
  }catch(_e){ss.toast("Could not reset derived respect presentation; review the report before reuse.","Respect reporting",5);}
}

// Explicit local-only menu action: does not rebuild Payouts, fetch Torn,
// publish reports, change weights or initiate payments.
function refreshPayoutRespectDisplay() {return withTestWorkspaceLock_(()=>refreshPayoutRespectDisplayTestImpl_());}
function refreshPayoutRespectDisplayTestImpl_() {
  const ctx=requireTestFactionContext_();assertTestWorkingMode_(ctx);
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const payout=ss.getSheetByName(SETTINGS.payoutSheet),rd=ss.getSheetByName(SETTINGS.rdSheet||"RD");
  const cfg=ss.getSheetByName(SETTINGS.configSheet);
  if(!payout||!cfg)throw Error("Payouts and Config required");
  const faction=String(cfg.getRange(SETTINGS.factionIdCell||"B7").getValue()).replace(/,/g,"").trim();
  const data=rd&&rd.getLastRow()>1?rd.getDataRange().getValues():[];
  const report=buildRespectBreakdownRows_(data,faction);
  if(!refreshPayoutRespectPresentation_(ss,payout,report))throw Error("Respect display columns occupied; left unchanged");
  refreshRespectBreakdown_(ss,data,faction);
  ss.toast("Respect display refreshed. Existing payout amounts unchanged.","Respect reporting",5);
}
