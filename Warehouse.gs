function rawDataApiKey_() {
  const key = String(PropertiesService.getScriptProperties().getProperty("TORN_API_KEY") || "").trim();
  if (!key) throw new Error("Missing TORN_API_KEY in Apps Script Script Properties.");
  return key;
}

function fetchRawDataAttacksPage_(toId, beforeEpoch) {
  let url = "https://api.torn.com/v2/faction/attacks?limit=" + (beforeEpoch == null ? 100 : 1) +
            "&sort=DESC&sortby=" + (beforeEpoch == null ? "id" : "timestamp") + "&comment=" +
            encodeURIComponent("Payout Raw Data");
  const to = beforeEpoch == null ? toId : beforeEpoch;
  if (to !== "" && to !== null && to !== undefined) {
    url += "&to=" + encodeURIComponent(String(to));
  }
  const response = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    headers: { Authorization: "ApiKey " + rawDataApiKey_() }
  });
  const status = response.getResponseCode();
  let json;
  try {
    json = JSON.parse(response.getContentText());
  } catch (_e) {
    throw new Error("Torn API returned invalid JSON while loading payout raw data.");
  }
  if (status >= 400 || json.error) {
    throw new Error("Torn API raw-data request failed (HTTP " + status + ").");
  }
  return json;
}

function rawAttackToWarehouseRow_(atk) {
  const modifiers = (atk && atk.modifiers) || {};
  // IMPORTANT: payout Chain Bonus is the respect multiplier in modifiers.chain.
  // The top-level attack.chain value is a chain counter and may be null starting
  // Jan 1, 2027; it is intentionally not used for payout bonus calculations.
  return [
    atk.id || atk.code || "",
    new Date(Number(atk.started || 0) * 1000),
    new Date(Number(atk.ended || 0) * 1000),
    atk.attacker?.id || "",
    atk.attacker?.name || "Unknown/Stealthed",
    atk.attacker?.faction?.id || "",
    atk.defender?.id || "",
    atk.defender?.name || "Unknown/Stealthed",
    atk.defender?.faction?.id || "",
    atk.result || "",
    Number(atk.respect_gain || 0),
    Number(modifiers.fair_fight || 1),
    Number(modifiers.war || 1),
    Number(modifiers.retaliation || 1),
    Number(modifiers.group || 1),
    Number(modifiers.overseas || 1),
    Number(modifiers.chain || 1),
    Number(modifiers.warlord || 0),
    Number(atk.respect_loss || 0)
  ];
}

// ScriptProperties hold only a cursor and possible-gap bounds, not attack rows.
// The normal tracker uses bounded recent rows, and the daily audit reads the
// used ID column once. Both use the same script lock and existing key.
function rawPositiveId_(value) {
  const s = String(value == null ? "" : value).trim();
  if (!/^[1-9]\d*$/.test(s)) return null;
  const n = Number(s);
  return Number.isSafeInteger(n) ? n : null;
}

function rawValidatedPage_(json, cursor) {
  const rows = json && json.attacks;
  const links = json && json._metadata && json._metadata.links;
  if (!Array.isArray(rows) || rows.length > 100 || !links ||
      !Object.prototype.hasOwnProperty.call(links,"next") ||
      (links.next !== null && (typeof links.next !== "string" || !links.next.trim()))) {
    throw new Error("Invalid attack page metadata");
  }
  let previous = cursor == null ? Infinity : cursor + 1;
  const fields = ["fair_fight","war","retaliation","group","overseas","chain","warlord"];
  for (const row of rows) {
    const id = row && typeof row === "object" ? rawPositiveId_(row.id) : null;
    if (id === null || id >= previous ||
        !Number.isInteger(row.started) || !Number.isInteger(row.ended) ||
        row.started <= 0 || row.ended < row.started ||
        !Object.prototype.hasOwnProperty.call(row,"chain") ||
        (row.chain !== null && (!Number.isInteger(row.chain) || row.chain < 0)) ||
        !Number.isFinite(row.respect_gain) || !Number.isFinite(row.respect_loss) ||
        !row.modifiers || !fields.every(k => Number.isFinite(row.modifiers[k]))) {
      throw new Error("Invalid or incomplete attack record");
    }
    previous = id;
  }
  return {rows, next:links.next, oldest:rows.length ? previous : null};
}

function rawDataSheet_(scheduled) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("RAW_DATA_SPREADSHEET_ID");
  if (scheduled && !id) throw new Error("No approved raw-data spreadsheet configured");
  const ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss && ss.getSheetByName("Data");
  if (!sheet) throw new Error("Raw-data sheet unavailable");
  const headers = ["Attack ID","Start Time","End Time","Attacker ID","Attacker Name",
    "Attacker Faction ID","Defender ID","Defender Name","Defender Faction ID","Result",
    "Respect","Fair Fight","War Bonus","Retaliation","Group Attack","Overseas","Chain Bonus",
    "Warlord Bonus","Respect Lost"];
  if (sheet.getLastRow() === 0 && !scheduled) {
    sheet.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  const actual = sheet.getRange(1,1,1,19).getValues()[0];
  if (!headers.every((h,i) => actual[i] === h ||
      ((i===5 || i===8) && actual[i] === h.replace(" ID","")))) {
    throw new Error("Raw-data header does not match the 19-column payout contract");
  }
  return sheet;
}

function rawIds_(sheet, tailLimit) {
  const last=sheet.getLastRow();
  if(last<2) return new Set();
  const first=tailLimit ? Math.max(2,last-tailLimit+1) : 2;
  return new Set(sheet.getRange(first,1,last-first+1,1).getValues()
    .map(row=>rawPositiveId_(row[0])).filter(id=>id!==null));
}

function rawMaxId_(ids) {
  let max=null;
  for(const id of ids) if(max===null || id>max) max=id;
  return max;
}

function rawGap_(props, lower, upper) {
  if(lower===null || upper===null || upper<=lower) return;
  const oldLower=rawPositiveId_(props.getProperty("RAW_DATA_GAP_LOWER"));
  const oldUpper=rawPositiveId_(props.getProperty("RAW_DATA_GAP_UPPER"));
  props.setProperties({RAW_DATA_GAP_LOWER:String(oldLower===null?lower:Math.min(lower,oldLower)),
    RAW_DATA_GAP_UPPER:String(oldUpper===null?upper:Math.max(upper,oldUpper))});
}

function rawAppend_(sheet, rows) {
  if(!rows.length) return;
  rows.sort((a,b)=>a[2]-b[2] || Number(a[0])-Number(b[0]));
  sheet.getRange(sheet.getLastRow()+1,1,rows.length,19).setValues(rows);
  SpreadsheetApp.flush();
}

function runBackendTracker() {
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(0)) return;
  try {
    const sheet=rawDataSheet_(false);
    const props=PropertiesService.getScriptProperties();
    let head=rawPositiveId_(props.getProperty("RAW_DATA_TRACKER_HEAD"));
    // One-time bootstrap from the used ID column only.
    const known=rawIds_(sheet,head===null?null:500);
    if(head===null) head=rawMaxId_(known);
    const oldLower=props.getProperty("RAW_DATA_GAP_LOWER");
    const oldUpper=props.getProperty("RAW_DATA_GAP_UPPER");
    let latest=head, cursor=null, overlap=false;
    const append=[];
    for(let n=0;n<2;n++) {
      const page=rawValidatedPage_(fetchRawDataAttacksPage_(cursor),cursor);
      if(!page.rows.length) break;
      for(const atk of page.rows) {
        const id=rawPositiveId_(atk.id);
        if(latest===null || id>latest) latest=id;
        if(id===head) overlap=true;
        if((head===null || id>head) && !known.has(id)) {
          append.push(rawAttackToWarehouseRow_(atk));
          known.add(id);
        }
      }
      if(overlap || head===null || page.next===null || page.oldest<=1 ||
          (head!==null && page.oldest<head)) break;
      cursor=page.oldest-1;
    }
    if(!overlap) rawGap_(props,head,latest);
    // Preserve a conservative old gap if append/checkpoint is interrupted.
    rawAppend_(sheet,append);
    if(latest!==null) props.setProperty("RAW_DATA_TRACKER_HEAD",String(latest));
    // A prior unresolved gap is never cleared by normal polling.
    if(overlap && oldLower && oldUpper) props.setProperties({
      RAW_DATA_GAP_LOWER:oldLower,RAW_DATA_GAP_UPPER:oldUpper});
    console.log("Raw-data recent sync: added="+append.length+" overlap="+overlap);
  } finally { lock.releaseLock(); }
}
