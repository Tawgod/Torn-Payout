// ==========================================
// LOG WAR DATA TO HISTORY
// ==========================================
function logWarToHistory() {
  requireTestFactionContext_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dashSheet = ss.getSheetByName(SETTINGS.dashboardSheet);
  
  if (!dashSheet) {
    SpreadsheetApp.getUi().alert("Error: Dashboard not found.");
    return;
  }

  // --- TRULY Indestructible Scanner (Case & Space Insensitive) ---
  let allData = dashSheet.getDataRange().getValues();
  const findVal = (label) => {
    let cleanLabel = label.toLowerCase().trim();
    for (let r = 0; r < allData.length; r++) {
      for (let c = 0; c < allData[r].length; c++) {
        let currentCell = allData[r][c] ? allData[r][c].toString().toLowerCase().trim() : "";
        if (currentCell === cleanLabel && c + 1 < allData[r].length) {
          return allData[r][c+1];
        }
      }
    }
    return "";
  };

  // Grab all essential data in the new order
  let warId = findVal("War ID") || "Unknown";
  let enemyName = findVal("Enemy Faction Name") || "Unknown";
  let enemyId = findVal("Enemy Faction ID") || "";
  let start = findVal("Official War Start") || "";
  let end = findVal("Official War End") || "";
  let outcome = findVal("Outcome (Result)") || "Unknown";
  let termed = findVal("Termed?") || "No"; // Moved next to outcome
  let score = findVal("War Score") || 0;
  let hits = findVal("Total War Hits") || 0;
  
  // Financials
  let revenue = findVal("Total Revenue") || 0;
  let payoutTotal = findVal("PAYOUT TOTAL") || 0;
  let factionProfit = findVal("Actual Faction Deduction") || 0; // Added Faction Profit
  
  let caches = findVal("Caches / Items Won") || "";
  let warReportId = findVal("War Report ID") || warId || "";
  let chainReportId = findVal("Chain Report ID") || "";
  
  const cleanChainIds = String(chainReportId || "").split(",").map(v => v.trim()).filter(v => /^\d+$/.test(v));
  const hasWar = !(warId === "No Data" || warId === "" || warId === "Unknown");
  if (!hasWar && !cleanChainIds.length) {
    SpreadsheetApp.getUi().alert("No War ID or Chain Report ID found on the Dashboard. Fetch official reports first.");
    return;
  }
  const historyRecordId = hasWar ? warId : "Chain " + cleanChainIds.join(", ");

  // Find the exact History Sheet
  let historySheet = ss.getSheetByName("History");
  
  if (!historySheet) {
    historySheet = ss.insertSheet("History");
    // New Header Layout
    let headers = [
      "Log Date", "War ID", "Enemy Name", "Enemy ID", "Outcome", "Termed", 
      "Score", "Hits", "Start", "End", "Total Revenue", "Payout Total", 
      "Faction Profit", "Caches Won", "War Report", "Chain Report"
    ];
    historySheet.appendRow(headers);
    historySheet.getRange("A1:P1").setBackground("#4a86e8").setFontColor("white").setFontWeight("bold");
    historySheet.setFrozenRows(1);
  }

  // Keep report-link headers current even on older History tabs.
  historySheet.getRange("B1").setValue("War / Chain ID");
  historySheet.getRange("O1:P1").setValues([["War Report", "Chain Report"]])
    .setBackground("#4a86e8").setFontColor("white").setFontWeight("bold");

  // Append the row mapping perfectly to the headers
  historySheet.appendRow([
    new Date(), historyRecordId, enemyName, enemyId, outcome, termed, score, hits, 
    start, end, revenue, payoutTotal, factionProfit, caches, "", ""
  ]);

  let lastRow = historySheet.getLastRow();
  
  // Format the 3 currency columns (K, L, and M are columns 11, 12, 13)
  historySheet.getRange(lastRow, 11, 1, 3).setNumberFormat('"$ "#,##0');

  const cleanWarReportId = String(warReportId || "").replace(/,/g, "").trim();
  if (/^\d+$/.test(cleanWarReportId)) {
    historySheet.getRange(lastRow, 15).setFormula(
      '=HYPERLINK("https://www.torn.com/war.php?step=rankreport&rankID=' + cleanWarReportId + '","Open War Report")'
    );
  }

  const chainIds = cleanChainIds;
  if (chainIds.length === 1) {
    historySheet.getRange(lastRow, 16).setFormula(
      '=HYPERLINK("https://www.torn.com/war.php?step=chainreport&chainID=' + chainIds[0] + '","Open Chain Report")'
    );
  } else if (chainIds.length > 1) {
    historySheet.getRange(lastRow, 16).setValue(chainIds.join(", "));
    historySheet.getRange(lastRow, 16).setNote(
      "Multiple chain reports: " + chainIds.map(id => "https://www.torn.com/war.php?step=chainreport&chainID=" + id).join("\n")
    );
  }
  
  // Force text wrapping across the entire data range so caches don't overflow
  historySheet.getDataRange().setWrap(true);

  SpreadsheetApp.getUi().alert(`✅ Success!\n\nWar against [${enemyName}] has been permanently logged to the History tab.`);
}