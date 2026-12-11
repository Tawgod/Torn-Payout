// Read-only compatibility source for the TEST workbook. No source-sheet writes,
// no fallback on a failed ROB request, and no certification of history completeness.
const PAYOUT_TEST_ATTACK_SOURCES=["Existing data sheet (read-only)","Railway ROB warehouse"];
function testAttackSource_(ss){
  const sh=ss.getSheetByName(SETTINGS.dashboardSheet);
  const value=sh?.getRange("C32").getValue();
  if(value===""||value===null||value===undefined)return PAYOUT_TEST_ATTACK_SOURCES[0];
  if(!PAYOUT_TEST_ATTACK_SOURCES.includes(value))throw Error("Unrecognized TEST attack source.");
  return value;
}
function testAttackEndEpoch_(v){
  if(v===""||v===null||v===undefined)return null;
  if(Object.prototype.toString.call(v)==="[object Date]")return Number.isFinite(v.getTime())?v.getTime():NaN;
  if(typeof v==="number")return Number.isFinite(v)?Math.round((v-25569)*86400000):NaN;
  const s=String(v).trim();
  if(!/^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2}| UTC)?$/.test(s))return NaN;
  const t=s.replace(" ","T").replace(/ UTC$/,"Z");
  return Date.parse(/(?:Z|[+-]\d{2}:?\d{2})$/.test(t)?t:t+"Z");
}
function readTestLegacyWindow_(sheet,factionId,start,end,headers,limits={}){
  const scanLimit=limits.scanLimit||500000,matchLimit=limits.matchLimit||50000,chunk=limits.chunk||20000,readSize=limits.readSize||5000,runLimit=limits.runLimit||500;
  if(!Number.isFinite(start)||!Number.isFinite(end)||end<start||end-start>90*86400000)throw Error("TEST window invalid or exceeds 90 days.");
  if(sheet.getLastColumn()<headers.length)throw Error("TEST source has incomplete attack columns.");
  const observed=sheet.getRange(1,1,1,headers.length).getValues()[0];
  if(!headers.every((h,i)=>String(observed[i]).trim()===h))throw Error("TEST source header mismatch.");
  const last=sheet.getLastRow();
  if(last-1>scanLimit)throw Error("TEST source exceeds bounded scan; configure ROB warehouse.");
  const runs=[];let current=null,count=0;
  // Read a single timestamp column in bounded chunks; dates may be out of order.
  for(let row=2;row<=last;row+=chunk){
    const values=sheet.getRange(row,3,Math.min(chunk,last-row+1),1).getValues();
    for(let i=0;i<values.length;i++){
      const n=row+i,t=testAttackEndEpoch_(values[i][0]);
      if(t!==null&&!Number.isFinite(t))throw Error("Malformed attack timestamp in TEST source.");
      if(t===null||t<start||t>end){current=null;continue;}
      count++;if(count>matchLimit)throw Error("TEST window too large; reduce date range.");
      if(current&&current.start+current.count===n&&current.count<readSize)current.count++;
      else{current={start:n,count:1};runs.push(current);if(runs.length>runLimit)throw Error("TEST window too fragmented; reduce date range.");}
    }
  }
  const rows=[headers.slice()];
  for(const run of runs){
    const values=sheet.getRange(run.start,1,run.count,headers.length).getValues();
    for(const row of values){
      const t=testAttackEndEpoch_(row[2]);
      if(t===null||!Number.isFinite(t)||t<start||t>end)throw Error("TEST source changed during read; retry.");
      const id=testFactionCleanId_(row[0]),a=testFactionCleanId_(row[5]),d=testFactionCleanId_(row[8]);
      if(!/^\d+$/.test(id)||(a!==String(factionId)&&d!==String(factionId)))throw Error("Attack record does not match selected TEST faction.");
      row[2]=new Date(t);rows.push(row);
    }
  }
  return rows;
}
function loadTestLegacyAttackWindow_(ctx,start,end){
  const spec=testFactionSpec_(ctx.key);
  const backend=SpreadsheetApp.openById(spec.legacyDataId);
  if(backend.getId()!==spec.legacyDataId)throw Error("TEST source identity mismatch.");
  const sheet=backend.getSheetByName("Data");
  if(!sheet)throw Error("Verified source Data tab unavailable.");
  return readTestLegacyWindow_(sheet,spec.id,start,end,ROB_ATTACK_WAREHOUSE_HEADERS);
}
