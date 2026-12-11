"use strict";
const crypto=require("node:crypto");
// Process-local, bounded cache for exact, admitted reporting reads only.
// Never used for attacks, balances, transaction evidence, login or writes.
// The caller must perform current key admission BEFORE every invocation.
function createReportingReadCache({now=Date.now,maxEntries=64,maxBytes=8*1024*1024,maxInFlight=16}={}){
  const entries=new Map(),pending=new Map();let bytes=0;
  const drop=k=>{const e=entries.get(k);if(e){bytes-=e.size;entries.delete(k);}};
  const clone=v=>JSON.parse(JSON.stringify(v));
  function eligible(q){
    if(!q.apiKey||!["40664","46442"].includes(String(q.factionId))||!Array.isArray(q.selections)||q.selections.length!==1)return false;
    const s=q.selections[0];
    return q.scope==="faction"&&!q.id&&["basic","rankedwars","chains"].includes(s)||
      q.scope==="torn"&&/^[1-9]\d*$/.test(String(q.id||""))&&["rankedwarreport","chainreport"].includes(s);
  }
  function ttl(q,r){
    if(!r||r.ok!==true||r.status!==200||!r.body||r.body.error)return 0;
    const b=r.body,f=String(q.factionId),s=q.selections[0];
    if(s==="basic")return String(b.ID??b.id??b.faction_id)===f&&b.members&&Object.keys(b.members).length?30000:0;
    // List reads are only coalesced while in flight. No durable stale listing.
    if(s==="rankedwars"||s==="chains")return 0;
    if(s==="chainreport"){
      const c=b.chainreport;
      return c&&String(c.factionID??c.faction_id??c.faction?.id)===f&&Number(c.end)>0&&Number(c.end)*1000<=now()&&c.members&&Object.keys(c.members).length?300000:0;
    }
    const w=b.rankedwarreport;
    return w&&w.factions&&Object.hasOwn(w.factions,f)&&Number(w.war?.end??w.end)>0&&Number(w.war?.end??w.end)*1000<=now()?300000:0;
  }
  async function read(q,fetcher){
    if(!eligible(q))return fetcher();
    const fingerprint=crypto.createHash("sha256").update(q.apiKey).digest("hex");
    const k=JSON.stringify([String(q.factionId),q.connectionId??null,fingerprint,q.scope,q.id||"",q.selections[0]]);
    const existing=entries.get(k);
    if(existing&&existing.until>now())return clone(existing.value);
    drop(k);
    if(pending.has(k))return clone(await pending.get(k));
    if(pending.size>=maxInFlight)return fetcher();
    const task=Promise.resolve().then(fetcher).then(result=>{
      const lifetime=ttl(q,result);
      if(lifetime){
        const serialized=JSON.stringify(result),size=Buffer.byteLength(serialized);
        if(size<=maxBytes){
          for(const [key,value] of entries)if(value.until<=now())drop(key);
          while(entries.size&&(entries.size>=maxEntries||bytes+size>maxBytes))drop(entries.keys().next().value);
          if(maxEntries>0&&bytes+size<=maxBytes){entries.set(k,{value:JSON.parse(serialized),size,until:now()+lifetime});bytes+=size;}
        }
      }
      return result;
    }).finally(()=>pending.delete(k));
    pending.set(k,task);
    return clone(await task);
  }
  return {read};
}
module.exports={createReportingReadCache};
