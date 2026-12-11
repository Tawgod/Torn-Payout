// ==========================================
// PAYOUT MATH (Live Weights + Static Headers)
// ==========================================
function runPayoutMath() {return withTestWorkspaceLock_(()=>runPayoutMathTestImpl_());}
function runPayoutMathTestImpl_() {
  const ctx=assertTestCalculationReady_();ctx.props.deleteProperty(TEST_CALC_RECEIPT);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const payoutSheet = ss.getSheetByName(SETTINGS.payoutSheet);
  const rosterSheet = ss.getSheetByName(SETTINGS.rosterSheet);
  const configSheet = ss.getSheetByName(SETTINGS.configSheet);
  const dashSheet = ss.getSheetByName(SETTINGS.dashboardSheet);
  const rdSheet = ss.getSheetByName(SETTINGS.rdSheet);

  const officialWarSheet = ss.getSheetByName("Official War Report");
  const officialChainSheet = ss.getSheetByName("Official Chain Report");

  if (!payoutSheet || !rosterSheet || !configSheet || !dashSheet) return;

  const myFactionId = configSheet.getRange(SETTINGS.factionIdCell || "B7").getValue().toString().trim();

  const cleanId = (val) => (val === null || val === undefined) ? "" : val.toString().replace(/,/g, "").trim();
  const safeStr = (val) => (val === null || val === undefined) ? "" : val.toString().trim();

  // --- 1. GET ENEMY ID, STRICT LIMITS & DASHBOARD TOGGLES ---
  const globalHitLimit = parseInt(labelValue_(dashSheet, "Total Hits (Max Limit)", "")) || 999999;
  const personalWarLimit = parseInt(labelValue_(dashSheet, "Max War Hits", "")) || 999999;
  const factionChainLimit = parseInt(
    labelValue_(dashSheet, "Max Chain Hits (Faction Total)",
      labelValue_(dashSheet, "Max Chain Hits", ""))
  ) || 999999;

  let dashData = dashSheet.getDataRange().getValues();
  let targetFactionId = cleanId(labelValue_(dashSheet, "Enemy Faction ID", ""));
  let payPostWarStr = safeStr(labelValue_(dashSheet, "Pay Post-War Chain?", "Yes"));
  let officialWarEndStr = safeStr(labelValue_(dashSheet, "Official War End", ""));

  if (!targetFactionId) {
    ss.toast("No Enemy Faction ID found. Running in Chain-Only mode.", "Notice", 4);
  }

  let payPostWar = (payPostWarStr.toLowerCase() === "yes");
  let warEndMs = null;
  if (officialWarEndStr && officialWarEndStr.toLowerCase() !== "ongoing" && officialWarEndStr.toLowerCase() !== "n/a") {
      let d = new Date(officialWarEndStr + " GMT");
      if (!isNaN(d.getTime())) warEndMs = d.getTime();
  }

  // --- 2. PREPARE PAYOUT SHEET ---
  const lastPayoutRow = Math.max(3, payoutSheet.getLastRow());
  const existingIds = payoutSheet.getRange(3, 1, lastPayoutRow - 2, 1).getValues().flat().map(id => cleanId(id));
  
  // Retain the existing 15-metric layout. Do not repurpose R/S.
  const extraHeaders=payoutSheet.getRange("R2:S2").getDisplayValues()[0];
  const hasExtraMetrics=extraHeaders[0]==="Warlord Hits"&&extraHeaders[1]==="Pushes";
  if(!hasExtraMetrics&&extraHeaders.some(Boolean))throw Error("Unrecognized R/S metrics; no calculation performed");
  payoutSheet.getRange(3, 5, lastPayoutRow - 2, hasExtraMetrics?15:13).clearContent();
  let stats = {};
  let respectDisplayReport = null;
  try {
    if (payoutRespectColumnsOwned_(payoutSheet) && lastPayoutRow > 2) payoutSheet.getRange(3,21,lastPayoutRow-2,2).clearContent();
  } catch (_e) { ss.toast("Optional respect detail could not be cleared; verify its freshness.","Respect reporting",5); }

  const initStats = (name) => ({ 
    name: name, wh: 0, wa: 0, wl: 0, wi: 0, ch: 0, cs: 0, ret: 0, res: 0, abr: 0, ws: 0, t0: 0, t1: 0, t2: 0, wlh: 0, ph: 0 
  });

  // --- 3. EXCLUSIVELY LOAD OFFICIAL BASELINE TOTALS ---
  if (officialWarSheet) {
    const warData = officialWarSheet.getDataRange().getValues();
    let startRow = -1;
    let warHeaderMap = null;
    for (let i = 0; i < warData.length; i++) {
      const candidate = headerMapFromRow_(warData[i]);
      if (candidate["faction id"] !== undefined && candidate["member id"] !== undefined) {
        startRow = i + 1;
        warHeaderMap = candidate;
        break;
      }
    }
    if (startRow !== -1 && warHeaderMap) {
      const facCol = headerIndex_(warHeaderMap, "Faction ID", true);
      const memCol = headerIndex_(warHeaderMap, "Member ID", true);
      const nameCol = headerIndex_(warHeaderMap, "Member Name", true);
      const attacksCol = headerIndex_(warHeaderMap, ["Total Attacks", "Attacks"], true);
      const scoreCol = headerIndex_(warHeaderMap, "War Score", true);
      for (let i = startRow; i < warData.length; i++) {
        let facId = cleanId(warData[i][facCol]);
        let memId = cleanId(warData[i][memCol]);
        if (facId === myFactionId && memId !== "") {
          if (!stats[memId]) stats[memId] = initStats(safeStr(warData[i][nameCol]));
          stats[memId].wh += parseInt(warData[i][attacksCol]) || 0;
          stats[memId].ws += parseFloat(warData[i][scoreCol]) || 0;
        }
      }
    }
  }

  if (officialChainSheet && officialChainSheet.getLastRow() > 6) {
    const chainData = officialChainSheet.getDataRange().getValues();
    let startRow = -1;
    let chainHeaderMap = null;
    for(let i = 0; i < chainData.length; i++) {
      const candidate = headerMapFromRow_(chainData[i]);
      if(candidate["member id"] !== undefined && candidate["total attacks"] !== undefined) {
        startRow = i + 1;
        chainHeaderMap = candidate;
        break;
      }
    }
    if (startRow !== -1 && chainHeaderMap) {
      const memCol = headerIndex_(chainHeaderMap, "Member ID", true);
      const respectCol = headerIndex_(chainHeaderMap, "Respect", true);
      const leaveCol = headerIndex_(chainHeaderMap, "Leave", true);
      const mugCol = headerIndex_(chainHeaderMap, "Mug", true);
      const hospCol = headerIndex_(chainHeaderMap, "Hosp", true);
      for (let i = startRow; i < chainData.length; i++) {
        let memId = cleanId(chainData[i][memCol]);
        if (memId === "" || memId === "API ERROR:") continue;
        if (!stats[memId]) stats[memId] = initStats(`ID: ${memId}`);
        let s = stats[memId];
        
        s.res += parseFloat(chainData[i][respectCol]) || 0; 
        
        // Chain-report Assist/Overseas values are deliberately NOT mapped to
        // War Assists or War Abroad Hits. Those are derived from RD rows for
        // the ranked-war opponent below.
        // War Abroad Hits are derived from RD attack rows below where the
        // defender is the ranked-war opponent and the Overseas modifier > 1.
        let chainSuccesses = (parseInt(chainData[i][leaveCol]) || 0) + (parseInt(chainData[i][mugCol]) || 0) + (parseInt(chainData[i][hospCol]) || 0);
        s.ch += Math.max(0, chainSuccesses - s.wh); 
      }
    }
  }

  // --- 4. ADVANCED RD PARSING ---
  if (rdSheet) {
    let rdData = rdSheet.getDataRange().getValues();
    if (rdData.length < 2) throw new Error("RD sheet has no attack rows.");
    const rdHeaders = headerMapFromRow_(rdData[0]);
    try { respectDisplayReport = buildRespectBreakdownRows_(rdData,myFactionId); } catch (_e) {}
    const tCol = headerIndex_(rdHeaders, ["End Time", "Timestamp", "End"], true);
    const aIdCol = headerIndex_(rdHeaders, "Attacker ID", true);
    const aNameCol = headerIndex_(rdHeaders, "Attacker Name", true);
    const aFacCol = headerIndex_(rdHeaders, ["Attacker Faction", "Attacker Faction ID"], true);
    const dIdCol = headerIndex_(rdHeaders, "Defender ID", true);
    const dFacCol = headerIndex_(rdHeaders, ["Defender Faction", "Defender Faction ID"], true);
    const resltCol = headerIndex_(rdHeaders, "Result", true);
    const resCol = headerIndex_(rdHeaders, "Respect", true);
    const retCol = headerIndex_(rdHeaders, "Retaliation", false);
    const cBonusCol = headerIndex_(rdHeaders, "Chain Bonus", false);
    const overseasCol = headerIndex_(rdHeaders, "Overseas", false);
    const warlordCol = headerIndex_(rdHeaders, ["Warlord Bonus","Warlord"], false);

    let rdEvents = [];

    for (let i = 1; i < rdData.length; i++) {
      let attackerId = cleanId(rdData[i][aIdCol]);
      let aFac = cleanId(rdData[i][aFacCol]);
      if (attackerId !== "" && aFac === myFactionId && !stats[attackerId]) {
        stats[attackerId] = initStats(safeStr(rdData[i][aNameCol]) || `ID: ${attackerId}`);
      }
      rdEvents.push({
        time: new Date(rdData[i][tCol]).getTime(),
        aId: attackerId, aFac: aFac, 
        dId: cleanId(rdData[i][dIdCol]), dFac: cleanId(rdData[i][dFacCol]), 
        result: safeStr(rdData[i][resltCol]).toLowerCase(), 
        respect: payoutRespectBreakdown_(rdData[i][resCol], cBonusCol >= 0 ? rdData[i][cBonusCol] : 1).rawRespect,
        retMult: retCol >= 0 ? (parseFloat(rdData[i][retCol]) || 1) : 1,
        cBonus: payoutRespectBreakdown_(rdData[i][resCol], cBonusCol >= 0 ? rdData[i][cBonusCol] : 1).chainBonus,
        overseasMult: overseasCol >= 0 ? (parseFloat(rdData[i][overseasCol]) || 1) : 1,
        warlord: warlordCol >= 0 ? (parseFloat(rdData[i][warlordCol]) || 1) : 1
      });
    }

    let factionHits = rdEvents.filter(e => e.aFac === myFactionId && e.respect > 0);
    factionHits.sort((a, b) => a.time - b.time);
    let activeChains = [];
    let currentChain = [];
    
    for (let hit of factionHits) {
      if (currentChain.length === 0) { currentChain.push(hit); }
      else {
        if (hit.time - currentChain[currentChain.length - 1].time <= 300000) { currentChain.push(hit); } 
        else {
          if (currentChain.length >= 10) activeChains.push({start: currentChain[0].time, end: currentChain[currentChain.length-1].time});
          currentChain = [hit];
        }
      }
    }
    if (currentChain.length >= 10) activeChains.push({start: currentChain[0].time, end: currentChain[currentChain.length-1].time});

    let totalOfficialHits = 0;
    for (let id in stats) { totalOfficialHits += stats[id].wh + stats[id].ch; }
    let hitsToRemove = totalOfficialHits - globalHitLimit;
    let cutoffTimestamp = Infinity; 

    if (hitsToRemove > 0) {
      rdEvents.sort((a, b) => b.time - a.time); 
      for (let e of rdEvents) {
        if (hitsToRemove <= 0) { cutoffTimestamp = e.time; break; }
        if (e.aFac === myFactionId && e.respect > 0 && stats[e.aId]) {
          let isWarHit = (targetFactionId !== "" && e.dFac === targetFactionId);
          if (isWarHit && stats[e.aId].wh > 0) { 
            stats[e.aId].wh--; hitsToRemove--;
            if (e.overseasMult > 1 && stats[e.aId].abr > 0) stats[e.aId].abr--;
            stats[e.aId].res = Math.max(0, stats[e.aId].res - e.respect); 
          } 
          else if (!isWarHit && stats[e.aId].ch > 0) { 
            stats[e.aId].ch--; hitsToRemove--; 
            stats[e.aId].res = Math.max(0, stats[e.aId].res - e.respect); 
          } 
        }
      }
    }

    rdEvents.sort((a, b) => a.time - b.time); 
    let pendingInterrupts = {};
    let validHitsForSaves = [];

    for (let e of rdEvents) {
      if (e.time > cutoffTimestamp) continue;

      if (e.aFac === myFactionId && stats[e.aId]) {
        let isTrimmedForPostWar = false;

        if (e.respect > 0) {
          const respectParts = payoutRespectBreakdown_(e.respect, e.cBonus);
          stats[e.aId].res -= respectParts.milestoneRespect;
          if (stats[e.aId].res < 0) stats[e.aId].res = 0;
        }

        if (!payPostWar && warEndMs && e.time > warEndMs) {
          let inActiveChain = activeChains.some(c => e.time >= c.start && e.time <= c.end);
          if (inActiveChain && e.respect > 0) {
            stats[e.aId].ch = Math.max(0, stats[e.aId].ch - 1);
            const respectParts = payoutRespectBreakdown_(e.respect, e.cBonus);
            stats[e.aId].res = Math.max(0, stats[e.aId].res - respectParts.baseRespect); 
            isTrimmedForPostWar = true; 
          }
        }

        if (e.respect > 0 && !isNaN(e.time) && !isTrimmedForPostWar) {
          validHitsForSaves.push(e);
        }

        if (targetFactionId !== "" && e.dFac === targetFactionId) {
          const successfulWarHit = e.respect > 0 &&
            (e.result.includes("hospitalized") || e.result.includes("attacked") || e.result.includes("mugged"));

          if (e.result.includes("assist")) {
            stats[e.aId].wa += 1;
          }

          if (successfulWarHit && e.overseasMult > 1) {
            stats[e.aId].abr += 1;
          }

          if (e.result.includes("lost") || e.result.includes("escape") || e.result.includes("draw") || e.result.includes("timeout") || e.result.includes("stalemate")) {
            stats[e.aId].wl += 1;
          } else if (e.retMult > 1) {
            stats[e.aId].ret += 1;
          }
        }
      }

      if (targetFactionId !== "") {
        if (e.aFac === targetFactionId && e.result.includes("interrupted")) {
          pendingInterrupts[e.aId] = true; 
        }
        if (e.aFac === myFactionId && e.dFac === targetFactionId && pendingInterrupts[e.dId]) {
          if (e.result.includes("hospitalized") || e.result.includes("attacked") || e.result.includes("mugged")) {
            if (stats[e.aId]) stats[e.aId].wi += 1; 
            pendingInterrupts[e.dId] = false; 
          }
        }
      }
    }

    // =========================================
    // D. MULTI-TIER CHAIN SAVES LOGIC (O/P/Q Parser)
    // =========================================
    let allTiers = [];
    let saveTiers = [];
    let tierRowStart = -1;
    let tierCol = -1;
    
    // Find where "Watch Time Limit" is located on the dashboard
    for (let r = 0; r < dashData.length; r++) {
      for (let c = 0; c < dashData[r].length; c++) {
        let val = dashData[r][c] ? dashData[r][c].toString().toLowerCase().trim() : "";
        if (val === "watch time limit") {
          tierRowStart = r + 2; 
          tierCol = c + 1;      
          break;
        }
      }
      if (tierRowStart !== -1) break;
    }

    let dashName = dashSheet.getName();

    if (tierRowStart !== -1) {
      let row1 = tierRowStart;
      let row2 = tierRowStart + 1;
      let row3 = tierRowStart + 2;

      // Link Weights to O1:Q1 directly as live formulas (Weights are decimals so they are safe)
      payoutSheet.getRange("O1:Q1").setFormulas([[
        `=IFERROR(VALUE('${dashName}'!F${row1}), 0)`, 
        `=IFERROR(VALUE('${dashName}'!F${row2}), 0)`, 
        `=IFERROR(VALUE('${dashName}'!F${row3}), 0)`
      ]]);
      
      // FIXED: Grab exact visual text for Labels to prevent Google Sheets from doing decimal math
      let label1 = dashSheet.getRange(row1, tierCol).getDisplayValue();
      let label2 = dashSheet.getRange(row2, tierCol).getDisplayValue();
      let label3 = dashSheet.getRange(row3, tierCol).getDisplayValue();

      payoutSheet.getRange("O2:Q2").setValues([[
        label1 ? label1 + " Saves" : "Tier 1",
        label2 ? label2 + " Saves" : "Tier 2",
        label3 ? label3 + " Saves" : "Tier 3"
      ]]);

      for (let i = 0; i < 3; i++) {
        let timeVal = dashSheet.getRange(tierRowStart + i, tierCol).getDisplayValue();
        if (timeVal && timeVal.toString().trim() !== "") {
          let cleanStr = timeVal.toString().replace(/[^\d.:]/g, '');
          let secs = 0;
          let parts = cleanStr.split(":");
          if (parts.length === 3) secs = (parseInt(parts[0], 10)||0)*3600 + (parseInt(parts[1], 10)||0)*60 + (parseInt(parts[2], 10)||0);
          else if (parts.length === 2) secs = (parseInt(parts[0], 10)||0)*60 + (parseInt(parts[1], 10)||0);
          else if (!isNaN(parseFloat(cleanStr))) secs = parseFloat(cleanStr) * 60;
          
          if (secs > 0) {
            saveTiers.push({ requiredGap: 300 - secs, originalIndex: i });
          }
        }
      }
    }

    // MATCH HEADER FORMATTING: Copy exact styling from Column N headers to O, P, and Q
    if (payoutSheet.getLastRow() >= 2) {
      payoutSheet.getRange("N1:N2").copyTo(payoutSheet.getRange("O1:Q2"), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      payoutSheet.getRange("O1:Q2").setHorizontalAlignment("center"); 
    }
    
    // Sort Descending: check hardest saves first
    saveTiers.sort((a, b) => b.requiredGap - a.requiredGap);
    
    let lastHitTime = null;

    const pushWindows=payoutPushWindows_(readPushSettingsFromDashboard_(dashSheet));
    for (let hit of validHitsForSaves) {
      const extra=payoutExtraHitMetrics_(hit,targetFactionId,pushWindows);
      stats[hit.aId].wlh+=extra.warlord;
      stats[hit.aId].ph+=extra.push;
      if (lastHitTime !== null) {
        let gap = (hit.time - lastHitTime) / 1000;
        if (gap <= 300 && stats[hit.aId]) {
          for (let tier of saveTiers) {
            if (gap >= tier.requiredGap) {
              stats[hit.aId].cs += 1; // Increment Raw Total Saves
              stats[hit.aId][`t${tier.originalIndex}`] += 1; // Increment Specific Tier Count
              break; 
            }
          }
        }
      }
      lastHitTime = hit.time;
    }
  }

  // ---> 5. ENFORCE LIMITS <---
  // War hit cap remains per-member.
  for (let id in stats) {
    if (stats[id].wh > personalWarLimit) {
      let overflowHits = stats[id].wh - personalWarLimit;
      stats[id].ch += overflowHits;
      stats[id].wh = personalWarLimit;
      stats[id].abr = Math.min(stats[id].abr, stats[id].wh);
    }
  }

  // Max Chain Hits is faction-wide, not per-member. Remove the newest
  // qualifying non-war hits first until the faction total reaches the cap.
  let factionChainTotal = 0;
  for (let id in stats) factionChainTotal += Math.max(0, Number(stats[id].ch) || 0);

  if (factionChainTotal > factionChainLimit && rdSheet) {
    let chainToRemove = factionChainTotal - factionChainLimit;
    const rdDataForCap = rdSheet.getDataRange().getValues();
    const capHeaders = headerMapFromRow_(rdDataForCap[0] || []);
    const capTimeCol = headerIndex_(capHeaders, ["End Time", "Timestamp", "End"], true);
    const capAIdCol = headerIndex_(capHeaders, "Attacker ID", true);
    const capAFacCol = headerIndex_(capHeaders, ["Attacker Faction", "Attacker Faction ID"], true);
    const capDFacCol = headerIndex_(capHeaders, ["Defender Faction", "Defender Faction ID"], true);
    const capResultCol = headerIndex_(capHeaders, "Result", true);
    const capRespectCol = headerIndex_(capHeaders, "Respect", true);

    const chainEvents = [];
    for (let i = 1; i < rdDataForCap.length; i++) {
      const aId = cleanId(rdDataForCap[i][capAIdCol]);
      const aFac = cleanId(rdDataForCap[i][capAFacCol]);
      const dFac = cleanId(rdDataForCap[i][capDFacCol]);
      const result = safeStr(rdDataForCap[i][capResultCol]).toLowerCase();
      const respect = parseFloat(rdDataForCap[i][capRespectCol]) || 0;
      if (aFac !== myFactionId || !stats[aId] || respect <= 0) continue;
      if (targetFactionId && dFac === targetFactionId) continue;
      const success = result.includes("hospitalized") || result.includes("attacked") || result.includes("mugged");
      if (!success) continue;
      chainEvents.push({
        time: new Date(rdDataForCap[i][capTimeCol]).getTime(),
        aId: aId
      });
    }

    chainEvents.sort((a, b) => b.time - a.time);
    for (let i = 0; i < chainEvents.length && chainToRemove > 0; i++) {
      const id = chainEvents[i].aId;
      if (stats[id] && stats[id].ch > 0) {
        stats[id].ch--;
        chainToRemove--;
      }
    }

    // If historical/official totals exceed what RD can reconcile, finish the
    // cap deterministically without allowing the faction total to exceed it.
    if (chainToRemove > 0) {
      const ids = Object.keys(stats).sort();
      for (let i = ids.length - 1; i >= 0 && chainToRemove > 0; i--) {
        const id = ids[i];
        const take = Math.min(stats[id].ch, chainToRemove);
        stats[id].ch -= take;
        chainToRemove -= take;
      }
    }
  }

  // --- 6. OUTPUT & "LEFT FACTION" INJECTION (Now 13 Columns E through Q) ---
  const output = existingIds.map(id => {
    let s = stats[id] || initStats(id);
    return [s.wh, s.wa, s.wl, s.wi, s.ch, s.cs, s.ret, s.res, s.abr, s.ws, s.t0, s.t1, s.t2,...(hasExtraMetrics?[s.wlh,s.ph]:[])];
  });

  if (output.length > 0) payoutSheet.getRange(3, 5, output.length, hasExtraMetrics?15:13).setValues(output);
  
  let missingPlayers = [];
  let missingStats = [];
  
  for (let id in stats) {
    if (!existingIds.includes(id) && id !== "" && id !== "API ERROR:") {
      missingPlayers.push([id, `${stats[id].name} (Left Faction)`]);
      missingStats.push([stats[id].wh, stats[id].wa, stats[id].wl, stats[id].wi, stats[id].ch, stats[id].cs, stats[id].ret, stats[id].res, stats[id].abr, stats[id].ws, stats[id].t0, stats[id].t1, stats[id].t2,...(hasExtraMetrics?[stats[id].wlh,stats[id].ph]:[])]);
    }
  }

  let maxCols = Math.max(17, payoutSheet.getLastColumn()); 

  if (missingPlayers.length > 0) {
    let targetRow = payoutSheet.getLastRow() + 1;

    payoutSheet.getRange(targetRow, 1, missingPlayers.length, 2).setValues(missingPlayers);
    payoutSheet.getRange(targetRow, 5, missingStats.length, hasExtraMetrics?15:13).setValues(missingStats);
    payoutSheet.getRange(targetRow, 1, missingPlayers.length, hasExtraMetrics?19:17).setBackground("#fce8e6").setFontStyle("italic");

    if (payoutSheet.getLastRow() >= 3) {
      let r1c1Formulas = payoutSheet.getRange(3, 1, 1, maxCols).getFormulasR1C1()[0];
      for (let c = 0; c < maxCols; c++) {
        // Exclude Name, ID, and Raw Data Columns (E through Q, which are indices 4 to 16)
        let isRawDataCol = (c === 0 || c === 1 || (c >= 4 && c <= (hasExtraMetrics?18:16)));
        if (!isRawDataCol && r1c1Formulas[c] !== "") {
          let newFormulaBlock = [];
          for (let r = 0; r < missingPlayers.length; r++) newFormulaBlock.push([r1c1Formulas[c]]);
          payoutSheet.getRange(targetRow, c + 1, missingPlayers.length, 1).setFormulasR1C1(newFormulaBlock);
        }
      }
    }
  }

  // ==========================================
  // MATCH DATA FORMATTING & WHOLE NUMBERS
  // ==========================================
  let finalLastRow = payoutSheet.getLastRow();

  if (finalLastRow >= 3) {
    payoutSheet.getRange(3, 14, finalLastRow - 2, 1).copyTo(
      payoutSheet.getRange(3, 15, finalLastRow - 2, 3), 
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT, 
      false
    );
    // Center the text and force whole numbers (no decimals)
    payoutSheet.getRange(3, 15, finalLastRow - 2, 3)
      .setHorizontalAlignment("center")
      .setNumberFormat("0");

    // ==========================================
    // AUTOMATIC FORMULA REWRITER (Targets Column T and all others)
    // ==========================================
    let formulaRange = payoutSheet.getRange(3, 1, finalLastRow - 2, maxCols);
    let formulas = formulaRange.getFormulas();
    const changedFormulas=[];
    
    for (let r = 0; r < formulas.length; r++) {
      for (let c = 0; c < formulas[r].length; c++) {
        let f = formulas[r][c];
        if (f) {
          let orig = f;
          let rowNum = r + 3;
          
          let newMath = `(($O$1*O${rowNum}) + ($P$1*P${rowNum}) + ($Q$1*Q${rowNum}))`;
          
          f = f.replace(/\*\s*\$?J\$?1(?!\d)/gi, '');
          f = f.replace(/\$?J\$?1(?!\d)\s*\*/gi, '');

          let jRegex = new RegExp(`([^A-Z])\\$?J\\$?${rowNum}(?!\\d)`, "gi");
          f = f.replace(jRegex, `$1${newMath}`);
          
          let jRegexStart = new RegExp(`^\\=\\$?J\\$?${rowNum}(?!\\d)`, "gi");
          f = f.replace(jRegexStart, `=${newMath}`);

          if (f !== orig) {
            changedFormulas.push([r+3,c+1,f]);
          }
        }
      }
    }
    
    for(const [r,c,f] of changedFormulas)payoutSheet.getRange(r,c).setFormula(f);
  }

  // Repair only recognized legacy payout formulas, never literal amounts or custom formulas.
  const poolCell=findLabelCell_(dashSheet,"PAYOUT TOTAL");
  if(!poolCell)throw Error("Payout pool label missing.");
  if(payoutSheet.getLastRow()>2){
    const formulas=payoutSheet.getRange(3,4,payoutSheet.getLastRow()-2,1).getFormulas();
    const poolRef=poolCell.valueRange.getA1Notation().replace(/([A-Z]+)(\d+)/,"$$1$$2");
    for(let i=0;i<formulas.length;i++){
      const f=formulas[i][0],r=i+3;
      const expected=`=IFERROR(IF(C${r}>0, C${r} * '${dashSheet.getName()}'!$I$13, 0), 0)`;
      if(f.replace(/\s/g,"")===expected.replace(/\s/g,""))payoutSheet.getRange(r,4).setFormula(`=IFERROR(IF(C${r}>0,C${r}*'${dashSheet.getName()}'!${poolRef},0),0)`);
    }
  }
  // Visually disable J1 so it stops causing confusion
  payoutSheet.getRange("J1").clearContent().setBackground("#e6e8eb");

  try { refreshPayoutRespectPresentation_(ss,payoutSheet,respectDisplayReport); }
  catch (_e) { ss.toast("Optional respect display unavailable; weighted payout calculations unchanged.","Respect reporting",5); }

  let finalMsg = targetFactionId 
    ? (payPostWar ? "Payout calculated! Multi-tier math updated in formulas." : "Payout calculated! Post-War hits removed & formulas updated.") 
    : "Chain-Only Payout calculated! (Multi-tier saves mapped)";
  SpreadsheetApp.flush();recordTestCalculation_(ctx);
  ss.toast(finalMsg, "Success", 5);
}