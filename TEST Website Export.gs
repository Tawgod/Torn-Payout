// Export exact evaluated values for private, local-browser comparison only.
// Does not call Torn, change cells, expose keys, payment links or checkboxes.
function buildTestPayoutComparisonExport_(){
  const ctx=requireTestFactionContext_(),ss=ctx.ss;
  const dash=ss.getSheetByName(SETTINGS.dashboardSheet),p=ss.getSheetByName(SETTINGS.payoutSheet);
  if(!dash||!p||p.getLastRow()<3||p.getLastRow()>500)throw Error("Payouts must contain 1–498 calculated members.");
  const pool=labelValue_(dash,"PAYOUT TOTAL",null);
  if(typeof pool!=="number"||!Number.isFinite(pool)||pool<0)throw Error("Calculate a numeric payout pool first.");
  const data=p.getRange(1,1,p.getLastRow(),Math.min(22,p.getLastColumn())).getValues();
  const f=ss.getSheetByName(SETTINGS.finalSheet);
  let finalPayout=[];
  if(f&&f.getLastRow()>1){
    if(f.getLastRow()>499)throw Error("Final Payout exceeds comparison limit.");
    finalPayout=f.getRange(1,1,f.getLastRow(),6).getValues();
  }
  const receipt=testCurrentRdReceipt_(ctx);
  const calculated=!!receipt&&ctx.props.getProperty(TEST_CALC_RECEIPT)===receipt.importId;
  let window=null;try{window=testReadPayoutWindow_(dash);}catch(_e){}
  let selection={};try{selection=testReportSelection_(dash);}catch(_e){}
  const milestone=dash.getRange("C24").getValue();
  return {schema:"rob-payout-comparison-v1",factionId:ctx.spec.id,pool,payouts:data,finalPayout,precision:"exact_numeric",provenance:"TEST workbook export",revision:Utilities.getUuid(),exportedAt:new Date().toISOString(),warId:selection.war||"",window,milestoneTotal:typeof milestone==="number"?milestone:null,receipt:{calculated,attackRows:receipt?receipt.rows:null,coverage:"not_certified",mode:ctx.props.getProperty(TEST_WORKSPACE_MODE)||"working"}};
}
function exportTestPayoutComparison(){
  const data=withTestWorkspaceLock_(()=>buildTestPayoutComparisonExport_());
  // Encode JSON for a text-only textarea; never interpolate unescaped HTML.
  const safe=JSON.stringify(data).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
  const html=HtmlService.createHtmlOutput('<p>Copy this private comparison export into Real War → Import / compare. No API keys, payment links or payment status included.</p><textarea id="data" style="width:98%;height:240px" readonly>'+safe+'</textarea><p><button type="button" onclick="document.getElementById(\'data\').select()">Select all</button> <button type="button" onclick="save()">Download JSON</button></p><script>function save(){const u=URL.createObjectURL(new Blob([document.getElementById("data").value],{type:"application/json"}));const a=document.createElement("a");a.href=u;a.download="torn-test-payout-comparison.json";a.click();URL.revokeObjectURL(u);}</script>').setWidth(600).setHeight(420);
  SpreadsheetApp.getUi().showModalDialog(html,"Export TEST payout comparison");
}
