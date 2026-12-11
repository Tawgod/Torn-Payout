// Respect split v2: gross API respect = unscaled + ordinary chain bonus + milestone.
function payoutRespectBreakdown_(rawRespect, chainBonus) {
  let raw = Number(rawRespect);
  if (!Number.isFinite(raw)) raw = 0;
  const supplied = typeof chainBonus === "number" || (typeof chainBonus === "string" && chainBonus.trim() !== "");
  let multiplier = Number(chainBonus);
  const observedMultiplier = supplied && Number.isFinite(multiplier) && multiplier > 0;
  if (!Number.isFinite(multiplier) || multiplier <= 0) multiplier = 1;
  const milestone = [10,20,40,80,160,320,640,1280,2560,5120,10240,20480,40960].includes(multiplier) && raw > 0;
  const milestoneRespect = milestone ? raw : 0;
  const ordinaryRespect = raw - milestoneRespect;
  // Other modifiers (fair fight, war, retaliation, etc.) remain part of
  // unscaled earned respect. Do not reverse-engineer Torn's level-only base.
  const unscaledRespect = multiplier > 1 && multiplier <= 2 && raw > 0
    ? ordinaryRespect / multiplier : ordinaryRespect;
  return {
    rawRespect: raw, // legacy wire field: actual total received, including milestones
    chainBonus: multiplier,
    baseRespect: ordinaryRespect, // existing payout-weight input, unchanged
    ordinaryRespect,
    unscaledRespect,
    bonusRespect: Math.max(0, ordinaryRespect - unscaledRespect),
    milestoneRespect,
    isMilestone: milestone,
    // Unknown or inconsistent observations must not be certified as a split.
    splitKnown: raw === 0 || (raw > 0 && observedMultiplier &&
      (milestone ? Math.abs(raw - multiplier) < 1e-6 : multiplier >= 1 && multiplier <= 2))
  };
}
