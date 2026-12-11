// TEST only: validate the entire selected window before replacing local RD.
function importWarData(silentMode) {return withTestWorkspaceLock_(()=>importWarDataTestImpl_(silentMode));}
function importWarDataTestImpl_(silentMode){
  const ctx=requireTestFactionContext_();assertTestWorkingMode_(ctx);
  const ss=ctx.ss,dashSheet=ss.getSheetByName(SETTINGS.dashboardSheet);
  try{
    const window=testReadPayoutWindow_(dashSheet),source=testAttackSource_(ss),startUnix=window.start,endUnix=window.end;
    let rawData;
    if(robAttackWarehouseEnabled_()){
      rawData=loadWarDataFromRobWarehouse_(ctx.spec.id,startUnix,endUnix);
    }else{
      rawData=loadTestLegacyAttackWindow_(ctx,startUnix,endUnix);
    }
    if (!rawData || rawData.length === 0) return false;
    const normalized=testNormalizeImportedAttacks_(rawData,ROB_ATTACK_WAREHOUSE_HEADERS,ctx.spec.id,window);
    let rd=ss.getSheetByName(SETTINGS.rdSheet);
    if(!rd)rd=ss.insertSheet(SETTINGS.rdSheet);
    const rows=normalized.rows,n=rows.length,w=ROB_ATTACK_WAREHOUSE_HEADERS.length,oldLast=rd.getLastRow();
    if(rd.getMaxRows()<n)rd.insertRowsAfter(rd.getMaxRows(),n-rd.getMaxRows());
    if(rd.getMaxColumns()<w)rd.insertColumnsAfter(rd.getMaxColumns(),w-rd.getMaxColumns());
    invalidateTestRd_(ctx);
    rd.getRange(1,1,n,w).setValues(rows);
    if(oldLast>n)rd.getRange(n+1,1,oldLast-n,Math.max(w,rd.getLastColumn())).clearContent();
    if(rd.getLastColumn()>w)rd.getRange(1,w+1,n,rd.getLastColumn()-w).clearContent();
    if(n>1)rd.getRange(2,2,n-1,2).setNumberFormat("yyyy-mm-dd hh:mm:ss");
    SpreadsheetApp.flush();
    recordTestRdReceipt_(ctx,window,source,n-1,normalized.duplicates);
    if(dashSheet.getRange("B33").getValue()==="Attack source status")dashSheet.getRange("C33").setValue("Loaded "+(n-1)+" unique attacks; coverage not certified");
    ss.toast("Loaded "+(n-1)+" unique attacks; "+normalized.duplicates+" exact duplicates removed.","TEST attack import",5);
    return true;
  }catch(err){
    invalidateTestRd_(ctx);
    if(dashSheet&&dashSheet.getRange("B33").getValue()==="Attack source status")dashSheet.getRange("C33").setValue("Import failed — recalculation blocked");
    ss.toast(String(err.message||err),"TEST attack import",8);
    return false;
  }
}
