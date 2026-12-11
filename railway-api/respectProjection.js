"use strict";
// Report adapter must supply verified v2 fields. Do not reinterpret legacy
// bonusRespect, which previously meant a different quantity.
const VERSION="chain-scale-v2";
const FIELDS=["rawRespect","bonusRespect","milestoneRespect","grossRespect"];
function projectRespect(version,metrics){
  const missing=()=>Object.fromEntries(FIELDS.map(k=>[k,null]));
  if(version!==VERSION||!metrics||!FIELDS.every(k=>typeof metrics[k]==="number"&&Number.isFinite(metrics[k])&&metrics[k]>=0))return missing();
  const {rawRespect,bonusRespect,milestoneRespect,grossRespect}=metrics;
  if(Math.abs(rawRespect+bonusRespect+milestoneRespect-grossRespect)>1e-6*Math.max(1,grossRespect))return missing();
  return {rawRespect,bonusRespect,milestoneRespect,grossRespect};
}
module.exports={VERSION,FIELDS,projectRespect};
