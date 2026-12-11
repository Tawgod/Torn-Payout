function fetchActiveWarDetails() {return withTestWorkspaceLock_(()=>fetchActiveWarDetailsTestImpl_());}
function fetchActiveWarDetailsTestImpl_() {
  requireTestFactionContext_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dashSheet = ss.getSheetByName(SETTINGS.dashboardSheet);
  if (!dashSheet) {
    ss.toast("Please run 'Rebuild Dashboard' first.", "System", 5);
    return;
  }

  const myFactionId=requireTestFactionContext_().spec.id;

  let factionRes;
  try {
    factionRes = tornApiRequest_("faction", "", "basic");
  } catch (e) {
    ss.toast("Railway/Torn API error: " + e.message, "System", 5);
    return;
  }

  if (testFactionCleanId_(factionRes.ID??factionRes.id??factionRes.faction_id)!==myFactionId)throw Error("Railway faction identity mismatch.");
  if (factionRes.error) {
    ss.toast(`Torn API Error: ${factionRes.error.error}`, "System", 5);
    return;
  }

  let enemyId = null, warStartUnix = null, activeWarId = null;

  if (factionRes.ranked_wars && Object.keys(factionRes.ranked_wars).length > 0) {
    activeWarId = Object.keys(factionRes.ranked_wars)[0]; 
    const warData = factionRes.ranked_wars[activeWarId];
    
    const factionIds = Object.keys(warData.factions);
    enemyId = factionIds.find(id => id !== myFactionId);
    warStartUnix = warData.war.start;
  }

  if (enemyId && warStartUnix && activeWarId) {
    setLabelValue_(dashSheet, "Enemy Faction ID", enemyId);

    const startHit = findLabelCell_(dashSheet, "Official War Start");
    if (startHit) {
      startHit.valueRange.setValue(new Date(warStartUnix * 1000));
      startHit.valueRange.setNumberFormat("m/d/yyyy h:mm:ss am/pm");
    }

    setLabelValue_(dashSheet, "War ID", activeWarId);
    setLabelValue_(dashSheet, "War Report ID", activeWarId);

    // Clear only the named end-of-war fields; layout changes won't redirect writes.
    setLabelValue_(dashSheet, "Outcome (Result)", "Ongoing");
    setLabelValue_(dashSheet, "Caches / Items Won", "");
    setLabelValue_(dashSheet, "Est. Cache Value", "");

    ss.toast(`Setup Complete! Target: ${enemyId}`, "War Tracker", 5);
  } else {
    ss.toast("No active Ranked War found.", "War Tracker", 5);
  }
}