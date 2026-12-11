// Test-only Apps Script deploy. Never receives a production script ID.
const fs=require("node:fs");
const cp=require("node:child_process");
const SCRIPT="1k8GY6kOejRDWjJqrpF2_txw0SkeCo5ETX4aarGgqqfK_VJAoe3PCQw3d";
const BOOK="1Joj-Pc5kHqpx1Uqxu_v0xsx7hGqt5kuwJ_blNxqxooI";
const BASE="a02c676a97315b10ae006720c3a1931d0aa00fa9";
const DEPLOYMENT="AKfycbwWMNOC3o9HA3wMoEB6L1UM7ovTqAWO2T3EPgskXRqtu8MAERiO-scIVCmO1oUTqJ9VNA";
const root="https://script.googleapis.com/v1/projects/"+SCRIPT;
async function main(){
 const rc=JSON.parse(process.env.CLASPRC_JSON||"{}");
 const account=rc.tokens?.default||rc.token||rc;
 const token=account.token||account;
 const settings=account.oauth2ClientSettings||rc.oauth2ClientSettings||{};
 const refresh=token.refresh_token,client=settings.clientId||settings.client_id||account.client_id||rc.client_id,secret=settings.clientSecret||settings.client_secret||account.client_secret||rc.client_secret;
 let access=token.access_token;
 if(refresh&&client&&secret){
   const result=await fetch("https://oauth2.googleapis.com/token",{method:"POST",body:new URLSearchParams({client_id:client,client_secret:secret,refresh_token:refresh,grant_type:"refresh_token"})});
   if(!result.ok)throw Error("TEST OAuth refresh failed: "+result.status);
   access=(await result.json()).access_token;
 }
 if(!access)throw Error("No usable TEST Apps Script authorization");
 const api=async(url,method="GET",body)=>{
   const res=await fetch(url,{method,headers:{Authorization:"Bearer "+access,"Content-Type":"application/json"},...(body?{body:JSON.stringify(body)}:{})});
   if(!res.ok)throw Error("TEST script "+method+" failed: "+res.status);
   return res.json();
 };
 const project=await api(root);
 if(project.scriptId!==SCRIPT||project.parentId!==BOOK)throw Error("TEST workbook binding not proven; no write");
 console.log("Verified test script parent workbook; original excluded.");
 const deployments=await api(root+"/deployments");
 if(deployments.nextPageToken)throw Error("TEST deployment inventory incomplete");
 const web=(deployments.deployments||[]).filter(d=>d.deploymentConfig?.versionNumber>0&&(d.entryPoints||[]).some(e=>e.entryPointType==="WEB_APP"));
 if(web.length!==1||web[0].deploymentId!==DEPLOYMENT)throw Error("Unexpected TEST web deployment inventory; no write");
 const oldDeployment=web[0].deploymentConfig;
 console.log("Verified the only active versioned TEST web app; previous version "+oldDeployment.versionNumber);
 const content=await api(root+"/content");
 const norm=x=>String(x??"").replace(/\r\n/g,"\n").trimEnd();
 const oldFiles=new Map(content.files.map(f=>[f.name,{name:f.name,type:f.type,source:f.source}]));
 const wanted=new Map(oldFiles);
 const changes=cp.execFileSync("git",["diff","--name-only",BASE,"HEAD","--","*.gs","appsscript.json"],{encoding:"utf8"}).trim().split("\n").filter(Boolean);
 if(!changes.length||changes.some(p=>p.includes("/")||!p.endsWith(".gs")))throw Error("Unexpected source change set");
 for(const path of changes){
   const name=path.slice(0,-3),current=oldFiles.get(name),next=fs.readFileSync(path,"utf8");
   let previous=null;
   try{previous=cp.execFileSync("git",["show",BASE+":"+path],{encoding:"utf8",stdio:["ignore","pipe","ignore"]});}catch{}
   if(current&&norm(current.source)===norm(next))continue;
   if(previous!==null&&(!current||current.type!=="SERVER_JS"||norm(current.source)!==norm(previous)))throw Error("Independent TEST source differs: "+name+"; no write");
   if(previous===null&&current)throw Error("New source name already exists: "+name+"; no write");
   wanted.set(name,{name,type:"SERVER_JS",source:next});
 }
 const alreadyMatches=[...wanted].every(([n,f])=>norm(oldFiles.get(n)?.source)===norm(f.source));
 if(alreadyMatches)console.log("TEST HEAD already matches candidate; checking web version.");
 if(!alreadyMatches){
 const version=await api(root+"/versions","POST",{description:"TEST pre-integration recovery snapshot"});
 if(!Number.isInteger(version.versionNumber))throw Error("TEST rollback version not established");
 console.log("TEST rollback version "+version.versionNumber);
 // Re-read immediately before updating to avoid replacing concurrent edits.
 const latest=await api(root+"/content");
 const signature=files=>JSON.stringify(files.map(f=>[f.name,f.type,norm(f.source)]).sort((a,b)=>a[0].localeCompare(b[0])));
 if(signature(latest.files)!==signature(content.files))throw Error("TEST content changed after preflight; no write");
 await api(root+"/content","PUT",{files:[...wanted.values()]});
 const verified=await api(root+"/content");
 if(signature(verified.files)!==signature([...wanted.values()]))throw Error("TEST readback mismatch; inspect rollback version");
 console.log("TEST HEAD updated and exact source readback verified; "+changes.length+" candidate paths.");
 }
 const release=await api(root+"/versions","POST",{description:"TEST faction workspace isolation and switch"});
 if(!Number.isInteger(release.versionNumber))throw Error("TEST release version not established");
 await api(root+"/deployments/"+DEPLOYMENT,"PUT",{deploymentConfig:{versionNumber:release.versionNumber,manifestFileName:oldDeployment.manifestFileName||"appsscript",description:"Torn Payout TEST multi-faction bridge"}});
 const readback=await api(root+"/deployments/"+DEPLOYMENT);
 if(readback.deploymentId!==DEPLOYMENT||readback.deploymentConfig.versionNumber!==release.versionNumber)throw Error("TEST bridge version readback mismatch");
 console.log("Verified TEST bridge version "+release.versionNumber+"; original excluded.");
}
main().catch(e=>{console.error(e.message);process.exitCode=1});
