// Existing four-day audit, now headless, bounded and safe for a clock trigger.
// Do not enable this and the ROB warehouse nightly audit for the same faction.
const RAW_DATA_AUDIT_MAX_PAGES = 30;
const RAW_DATA_AUDIT_DELAY_MS = 5000;

function rawAuditLocalDay_(now) {
  const hour=Number(Utilities.formatDate(now,"America/Chicago","H"));
  return hour>=2 && hour<5 ? Utilities.formatDate(now,"America/Chicago","yyyy-MM-dd") : null;
}

function runDailyRawDataAudit() {
  const now=new Date();
  const day=rawAuditLocalDay_(now);
  if(!day) return;
  return auditRecentAttacks_(true,day,now);
}

function auditRecentAttacks() {
  // Explicit manual run remains available; no UI calls inside the shared audit.
  return auditRecentAttacks_(false,null,new Date());
}

function auditRecentAttacks_(scheduled, day, now) {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(0)) return {status:"busy"};
  const props=PropertiesService.getScriptProperties();
  let state;
  try {
    if(scheduled && props.getProperty("RAW_DATA_DAILY_AUDIT_ENABLED")!=="true")
      return {status:"disabled"};
    if(scheduled && props.getProperty("RAW_DATA_AUDIT_DAY")===day)
      return {status:"already_attempted"};
    const sheet=rawDataSheet_(scheduled);
    if(scheduled) props.setProperty("RAW_DATA_AUDIT_DAY",day);
    const known=rawIds_(sheet,null);
    const actualHead=rawMaxId_(known);
    const priorHead=rawPositiveId_(props.getProperty("RAW_DATA_TRACKER_HEAD"));
    // Reconcile a possible append-before-checkpoint crash before daily writes.
    if(actualHead!==null && (priorHead===null || actualHead>priorHead)) {
      rawGap_(props,priorHead,actualHead);
      props.setProperty("RAW_DATA_TRACKER_HEAD",String(actualHead));
    }
    const gapLower=rawPositiveId_(props.getProperty("RAW_DATA_GAP_LOWER"));
    const gapUpper=rawPositiveId_(props.getProperty("RAW_DATA_GAP_UPPER"));
    const saved=props.getProperty("RAW_DATA_AUDIT_STATE");
    state=saved ? JSON.parse(saved) : null;
    if(!state || state.status!=="pending") {
      state={status:"needs_anchor",cutoff:Math.floor(now.getTime()/1000)-4*86400,
             anchor:null,cursor:null,head:null,seen:0,added:0};
    }
    let attempts=0;
    const began=Date.now();
    if(state.status==="needs_anchor") {
      attempts++;
      const bracket=rawValidatedPage_(fetchRawDataAttacksPage_(null,state.cutoff-3601),null);
      if(bracket.rows.length>1 || (bracket.rows.length && bracket.rows[0].ended>=state.cutoff) ||
          (!bracket.rows.length && bracket.next!==null))
        throw new Error("Historical bracket unavailable");
      const older=bracket.oldest;
      state.anchor=gapLower===null?older:(older===null?gapLower:Math.min(older,gapLower));
      state.status="pending";
      props.setProperty("RAW_DATA_AUDIT_STATE",JSON.stringify(state));
    }
    while(attempts<RAW_DATA_AUDIT_MAX_PAGES && Date.now()-began<220000) {
      if(scheduled && rawAuditLocalDay_(new Date())!==day) break;
      if(attempts) Utilities.sleep(RAW_DATA_AUDIT_DELAY_MS);
      if(scheduled && rawAuditLocalDay_(new Date())!==day) break;
      attempts++;
      const page=rawValidatedPage_(fetchRawDataAttacksPage_(state.cursor),state.cursor);
      if(!page.rows.length) {
        state.status=state.anchor===null && page.next===null?"source_exhausted":"unverified";
        break;
      }
      if(state.head===null) state.head=rawPositiveId_(page.rows[0].id);
      const append=[];
      let overlap=false;
      for(const atk of page.rows) {
        const id=rawPositiveId_(atk.id);
        if(id===state.anchor) overlap=true;
        if((state.anchor===null || id>=state.anchor) && !known.has(id)) {
          append.push(rawAttackToWarehouseRow_(atk));
          known.add(id);
        }
      }
      rawAppend_(sheet,append);
      state.seen+=page.rows.length;
      state.added+=append.length;
      if(overlap) { state.status="traversed"; }
      else if(state.anchor!==null && (page.oldest<state.anchor || page.next===null)) {
        state.status="unverified";
      } else if(page.next===null || page.oldest<=1) {
        state.status="source_exhausted";
      } else {
        state.cursor=page.oldest-1;
      }
      props.setProperty("RAW_DATA_AUDIT_STATE",JSON.stringify(state));
      if(state.status!=="pending") break;
    }
    if(state.status==="traversed" && gapLower!==null && gapUpper!==null &&
        state.anchor!==null && state.anchor<=gapLower && state.head>=gapUpper) {
      props.deleteProperty("RAW_DATA_GAP_LOWER");props.deleteProperty("RAW_DATA_GAP_UPPER");
    }
    // A read of the actual sheet is necessary after a crash. Audit inserts can
    // include new head records, so checkpoint the actual known maximum.
    const max=rawMaxId_(known);
    if(max!==null) {
      if(state.status!=="traversed" || state.anchor===null ||
          (priorHead!==null && state.anchor>priorHead)) rawGap_(props,priorHead,max);
      props.setProperty("RAW_DATA_TRACKER_HEAD",String(max));
    }
    props.setProperty("RAW_DATA_AUDIT_STATE",JSON.stringify(state));
    const result={status:state.status,seen:state.seen,added:state.added,
                  attempts,lower:state.anchor,upper:state.head};
    console.log("Raw-data audit "+JSON.stringify(result));
    return result;
  } catch(e) {
    console.error("Raw-data audit deferred: "+String(e && e.name || "Error"));
    return {status:"error"};
  } finally { lock.releaseLock(); }
}

// Explicit owner activation only; never called by routine or audit.
function installDailyRawDataAuditTrigger() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if(!ss || !ss.getSheetByName("Data")) throw new Error("Open the authoritative raw-data workbook");
  const props=PropertiesService.getScriptProperties();
  const existing=props.getProperty("RAW_DATA_SPREADSHEET_ID");
  if(existing && existing!==ss.getId()) throw new Error("Different raw-data workbook already configured");
  rawDataSheet_(false);
  props.setProperty("RAW_DATA_SPREADSHEET_ID",ss.getId());
  const triggers=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==="runDailyRawDataAudit");
  if(triggers.length>1) throw new Error("Duplicate audit triggers require review");
  if(!triggers.length) ScriptApp.newTrigger("runDailyRawDataAudit").timeBased().everyDays(1)
    .atHour(2).nearMinute(30).inTimezone("America/Chicago").create();
  // Leave enable flag unchanged; owner explicitly approves API budget/activation.
}
