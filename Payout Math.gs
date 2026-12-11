function payoutRespectBreakdown_(rawRespect, chainBonus) {
  let raw = Number(rawRespect);
  if (!Number.isFinite(raw)) raw = 0;

  let multiplier = Number(chainBonus);
  if (!Number.isFinite(multiplier) || multiplier <= 0) multiplier = 1;

  // Ordinary chain scaling (1–2x) is earned respect. Only Torn's flat
  // milestone bonus hits are excluded from the ordinary respect total.
  const milestone = [10,20,40,80,160,320,640,1280,2560,5120,10240,20480,40960].includes(multiplier);
  const base = milestone && raw > 0 ? 0 : raw;
  return {
    rawRespect: raw,
    chainBonus: multiplier,
    baseRespect: base,
    bonusRespect: Math.max(0, raw - base),
    isMilestone: milestone && raw > 0
  };
}
