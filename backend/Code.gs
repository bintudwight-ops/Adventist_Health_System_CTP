/**
 * ADVENTIST HEALTH SYSTEM SL – Computer Training Program
 * Google Apps Script backend
 *
 * 1) Create a Google Sheet, open Extensions > Apps Script, paste this file.
 * 2) Run setup() once and authorise. Then open the website and click "Register": the FIRST person to
 *    register (while the USERS sheet is empty) automatically becomes the Main Admin and is approved at once.
 * 3) Deploy > New deployment > Web app > Execute as: Me, Access: Anyone. Copy the URL into js/config.js.
 *    After ANY change to this file: Deploy > Manage deployments > Edit > New version > Deploy.
 *
 * If you already have student records from the old version, set LEGACY_YEAR below BEFORE the first
 * request. Records without a year are assigned to it automatically (one time only).
 */
const FULL = ["Microsoft Windows","Microsoft Word","Microsoft Excel","Microsoft Access","Microsoft PowerPoint","Microsoft Publisher","Internet"];
const SHORT = ["Windows","Word","Excel","Access","PowerPoint","Publisher","Internet"];
const USER_H = ["User ID","Full Name","Username","Password Hash","Role","Account Status","Registration Date","Approved By","Approval Date","Profile Picture","Profile Updated","Responsibilities"];
const STU_H = (function(){const h=["Student ID","Student Name"];SHORT.forEach((s,i)=>{h.push(FULL[i],s+" Interpretation")});h.push("Final Grade","Final Interpretation","Access PIN","Year");SHORT.forEach(s=>h.push(s+" Reference Exam"));h.push("Certificate Verification Token","Profile Picture");return h;})();
const YEAR_H = ["Year","Course Period","Issue Date","Signatory 1 Name","Signatory 1 Title","Signatory 2 Name","Signatory 2 Title","Certificate Template","Outstanding Student Positions","Signatory 3 Name","Signatory 3 Title","Certificate Signatories","Statement Signatories","Award Signatories","Certificate Issue Date","Statement Issue Date","Award Issue Date","Statement Signatory 1 Name","Statement Signatory 1 Title","Statement Signatory 2 Name","Statement Signatory 2 Title","Award Signatory 1 Name","Award Signatory 1 Title","Award Signatory 2 Name","Award Signatory 2 Title","Award Template","Certificate Document Title","Statement Document Title","Award Document Title"];
const POSITION_H = ["Position ID","Academic Year","Program","Position Number","Position Title","Certificate Title","Active","Allow Ties"];
const AWARD_H = ["Award ID","Academic Year","Program","Position ID","Position Number","Position Title","Certificate Title","Student ID","Student Name","Score","Status","Certificate Number","Verification Token","Award Date","Reviewed By","Review Date"];
const ACTIVITY_H = ["Timestamp","Actor","Action","Details"];
const BIN_H = ["Bin ID","Deleted At","Deleted By","Student ID","Student Name","Year","Record"];
const PENDING_H = ["Pending ID","Submitted At","Submitted By","Student ID","Student Name","Year","Program","Score","Reference"];
const BIN_DAYS = 30;
const AWARD_PROGRAM = "COMPUTER TRAINING PROGRAM";
const STAFF = ["Main Admin","Admin","Tutor"];
const RESP_ALLOWED = ["Enter Grades"];   // responsibilities the Main Admin can assign
const LEGACY_YEAR = "";            // e.g. "2023". Leave empty to use the current year.
const PASS_MARK = 50;               // a certificate needs all 7 grades AND a final grade at or above this mark
const NCOL = 29;                    // columns used in the STUDENTS sheet (A..AC)
const MIN_YEAR = 2026;
const MAX_YEAR = 2060;

const SS=()=>SpreadsheetApp.getActiveSpreadsheet();
function ensure(name,h){
  let sh=SS().getSheetByName(name)||SS().insertSheet(name);
  if(sh.getMaxColumns&&sh.getMaxColumns()<h.length)sh.insertColumnsAfter(sh.getMaxColumns(),h.length-sh.getMaxColumns());
  const cur=sh.getRange(1,1,1,h.length).getValues()[0];
  if(cur.join("|")!==h.join("|")){sh.getRange(1,1,1,h.length).setValues([h]).setFontWeight("bold").setBackground("#0b2a5b").setFontColor("#fff");sh.setFrozenRows(1);}
  return sh;
}
function setup(){
  ensure("USERS",USER_H);
  const st=ensure("STUDENTS",STU_H);
  const yr=ensure("YEARS",YEAR_H);
  ensure("SETTINGS",["Key","Value"]);
  ensure("AWARD_POSITIONS",POSITION_H);
  ensure("AWARDS",AWARD_H);
  ensure("ACTIVITY_LOG",ACTIVITY_H);
  ensure("RECYCLE_BIN",BIN_H).getRange("D:F").setNumberFormat("@");
  ensure("PENDING_GRADES",PENDING_H).getRange("D:F").setNumberFormat("@");
  st.getRange("A:A").setNumberFormat("@"); st.getRange("S:T").setNumberFormat("@"); st.getRange("U:AA").setNumberFormat("0.##"); st.getRange("AB:AB").setNumberFormat("@"); st.getRange("AC:AC").setNumberFormat("@");
  yr.getRange("A:AC").setNumberFormat("@");
  if(yr.getLastRow()<2){
    const current=Number(new Date().getFullYear());
    const y=String(current>=MIN_YEAR&&current<=MAX_YEAR?current:MIN_YEAR);
    yr.appendRow([y,"January to December, "+y,"","","Chief Medical Officer","","Program Director","1","0","","",3,2,2,"","","","","","","","","","","",2,"Certificate of Completion","Statement of Result","Certificate of Academic Excellence"]);
  }
  seedAwardPositions_();
  migrate_();
}
/* one-time upgrade: give old records (no year) a year */
function migrate_(){
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty("v2")) return;
  const current=Number(new Date().getFullYear());
  const y=String(LEGACY_YEAR|| (current>=MIN_YEAR&&current<=MAX_YEAR?current:MIN_YEAR)),sh=SS().getSheetByName("STUDENTS"),n=sh.getLastRow();
  if(n>1){
    const rng=sh.getRange(2,20,n-1,1),v=rng.getValues();let used=false;
    rng.setValues(v.map(r=>{if(String(r[0])===""){used=true;return [y];}return r;}));
    if(used&&!years_().some(o=>o.year===y)) SS().getSheetByName("YEARS").appendRow([y,"January to December, "+y,"","","Chief Medical Officer","","Program Director","1","0","","",3,2,2,"","","","","","","","","","","",2,"Certificate of Completion","Statement of Result","Certificate of Academic Excellence"]);
  }
  p.setProperty("v2","1");
}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
/* run setup() at most once every 6 hours instead of on every request */
function ensureReady_(){const c=CacheService.getScriptCache();if(c.get("ready_v4"))return;setup();c.put("ready_v4","1",21600);}
function doGet(e){
  const token=String(e&&e.parameter&&e.parameter.verify||"").trim();
  if(token){ensureReady_();return verifyCertificate_(e,token);}
  return out({ok:true,data:"AHS API running"});
}
function doPost(e){
  try{
    const r=JSON.parse(e.postData.contents); ensureReady_();
    const f=ROUTES[r.action]; if(!f) throw new Error("Unknown action.");
    return out({ok:true,data:f(r)});
  }catch(err){return out({ok:false,error:err.message});}
}
const ROUTES={login,register,firstRun,studentResult,studentProfileUpdate,yearList,yearsFull,saveYear,deleteYear,stats,users,approve,deleteUser,saveResponsibilities,verify,students,saveGrade,deleteStudent,profile,certificateTemplate,saveCertificateTemplate,gradingStatus,setGradingStatus,reportData,awardSetup,saveAwardSetup,issueAwards,activityLog,bootstrap,logout,resetPassword,recycleBin,restoreStudent,purgeBin,pendingGrades,reviewPending,setTutorApproval};

/* ---------- helpers ---------- */
const hex=s=>Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(b=>("0"+(b&255).toString(16)).slice(-2)).join("");
function makeHash(pw){const salt=Utilities.getUuid();return salt+"$"+hex(salt+pw);}
function checkHash(pw,stored){const p=String(stored).split("$");return p.length===2&&hex(p[0]+pw)===p[1];}
function interp(s){return s===""||s===null?"Incomplete Grade":s>=75?"Distinction":s>=65?"Credit":s>=50?"Pass":"Fail";}
function users_(){const v=SS().getSheetByName("USERS").getDataRange().getValues();v.shift();return v;}
function findUser(u){const x=String(u||"").trim().toLowerCase();return users_().map((r,i)=>({r,row:i+2})).filter(o=>String(o.r[2]).toLowerCase()===x)[0]||null;}
function auth(r,roles){
  const c=CacheService.getScriptCache().get("t_"+r.token);
  if(!r.token||!c) throw new Error("Session expired. Please log in again.");
  const s=JSON.parse(c);
  const u=findUser(s.username); if(!u||u.r[5]!=="Approved") throw new Error("Account not active.");
  if(roles.indexOf(s.role)<0) throw new Error("Access denied.");
  return s;
}
function responsibilities_(u){
  return String(u&&u[11]||"").split(",").map(x=>x.trim()).filter(x=>RESP_ALLOWED.indexOf(x)>=0);
}
function hasPermission_(s,permission){
  if(s.role==="Main Admin") return true;
  const u=findUser(s.username);
  return u&&responsibilities_(u.r).indexOf(permission)>=0;
}
function setting_(key,fallback){
  const sh=SS().getSheetByName("SETTINGS");if(!sh)return fallback;
  const v=sh.getDataRange().getValues();const row=v.find(x=>String(x[0])===key);
  return row?String(row[1]):fallback;
}
function setSetting_(key,value){
  const sh=SS().getSheetByName("SETTINGS"),v=sh.getDataRange().getValues();
  const idx=v.findIndex((x,i)=>i>0&&String(x[0])===key);
  if(idx<0) sh.appendRow([key,String(value)]);else sh.getRange(idx+1,1,1,2).setValues([[key,String(value)]]);
}
function obj(r,withPin){
  const original=SHORT.map((_,i)=>r[2+2*i]===""?null:Number(r[2+2*i]));
  const references=SHORT.map((_,i)=>r[20+i]===""||r[20+i]==null?null:Number(r[20+i]));
  const scores=original.map((s,i)=>s!==null&&s<PASS_MARK&&references[i]!==null?Math.round((s+references[i])/2*100)/100:s);
  const referenceModules=SHORT.filter((_,i)=>references[i]!==null&&original[i]!==null&&original[i]<PASS_MARK);
  const o={id:String(r[0]),name:r[1],year:String(r[19]||""),scores,originalScores:original,references,referenceModules,final:r[16]===""?"Incomplete":r[16],finalInterp:r[17]||"Incomplete Grade",picture:String(r[28]||"")};
  return o;
}
/* a certificate exists only when all 7 grades are in and every grade reaches the pass mark */
function eligible_(o){return o.final!=="Incomplete"&&Number(o.final)>=PASS_MARK&&o.scores.every(s=>s!==null&&Number(s)>=PASS_MARK);}
function stuRecords_(){
  const v=SS().getSheetByName("STUDENTS").getDataRange().getValues();
  v.shift();
  return v.map((row,i)=>({row,sheetRow:i+2})).filter(x=>String(x.row[0])!=="");
}
function stuRows(){return stuRecords_().map(x=>x.row);}
/* private verification codes remain available for previously issued document links */
function awardsForYear_(year){
  const v=SS().getSheetByName("AWARDS").getDataRange().getValues();v.shift();
  return v.filter(x=>String(x[1])===String(year));
}
function ensureTokens_(records){
  if(records.every(x=>String(x.row[27]||"").trim()))return;
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=SS().getSheetByName("STUDENTS"),n=sh.getLastRow();
    if(n<2)return;
    const rng=sh.getRange(2,28,n-1,1),v=rng.getValues();
    records.forEach(x=>{
      const i=x.sheetRow-2;
      if(!String(v[i][0]||"").trim())v[i][0]=Utilities.getUuid().replace(/-/g,"");
      x.row[27]=String(v[i][0]);
    });
    rng.setNumberFormat("@");rng.setValues(v);
  }finally{lock.releaseLock();}
}
function rankLabel_(rank){const n=Number(rank),tail=n%100;return n+(tail>=11&&tail<=13?"th":({1:"st",2:"nd",3:"rd"}[n%10]||"th"));}
function logActivity_(actor,action,details){
  SS().getSheetByName("ACTIVITY_LOG").appendRow([new Date(),String(actor||"System"),String(action),String(details)]);
}
function positionRecords_(year){
  const sh=SS().getSheetByName("AWARD_POSITIONS"),v=sh.getDataRange().getValues();v.shift();
  return v.filter(x=>String(x[1])===String(year)&&String(x[2])===AWARD_PROGRAM).map(x=>({
    id:String(x[0]),year:String(x[1]),program:String(x[2]),number:Number(x[3]),title:String(x[4]),
    certificateTitle:String(x[5]),active:String(x[6])==="TRUE"||x[6]===true,
    allowTies:String(x[7])==="TRUE"||x[7]===true
  })).sort((a,b)=>a.number-b.number);
}
function seedAwardPositions_(){
  const sh=SS().getSheetByName("AWARD_POSITIONS"),years=years_(),values=sh.getDataRange().getValues();
  years.forEach(y=>{
    if(values.some((r,i)=>i>0&&String(r[1])===y.year&&String(r[2])===AWARD_PROGRAM))return;
    [1,2,3].forEach(n=>{
      const title=rankLabel_(n)+" Position";
      sh.appendRow([Utilities.getUuid(),y.year,AWARD_PROGRAM,n,title,title+" – Best Performing Student","TRUE","FALSE"]);
    });
  });
}
function approvedAwards_(year){
  const sh=SS().getSheetByName("AWARDS"),v=sh.getDataRange().getValues();v.shift();
  return v.filter(x=>String(x[1])===String(year)&&String(x[2])===AWARD_PROGRAM&&String(x[10])==="Approved");
}
function approvedAwardMap_(year){
  const result={};
  approvedAwards_(year).forEach(row=>{result[String(row[7])]={
    rank:Number(row[4]),position:rankLabel_(Number(row[4])),positionTitle:String(row[5]),
    certificateTitle:String(row[6]),score:Number(row[9]),certificateNumber:String(row[11]),
    verifyToken:String(row[12]),awardedOn:dateText_(row[13]),program:String(row[2])
  };});
  return result;
}
function awardForStudent_(year,id){
  return approvedAwardMap_(year)[String(id)]||null;
}
function rankingCandidates_(year){
  const positions=positionRecords_(year).filter(p=>p.active),positionByRank={};
  positions.forEach(p=>positionByRank[p.number]=p);
  const students=stuRows().filter(x=>String(x[19])===String(year)).map(x=>obj(x,false)).filter(eligible_)
    .sort((a,b)=>Number(b.final)-Number(a.final)||String(a.id).localeCompare(String(b.id),undefined,{numeric:true}));
  const out=[];let priorScore=null,tieRank=0,tieAllowed=false;
  students.forEach((s,i)=>{
    const score=Number(s.final),sameScore=i>0&&score===priorScore;
    if(!sameScore){tieRank=i+1;tieAllowed=!!(positionByRank[tieRank]&&positionByRank[tieRank].allowTies);}
    const rank=sameScore&&tieAllowed?tieRank:i+1;
    priorScore=score;
    const p=positionByRank[rank];
    if(p)out.push({position:p,student:s});
  });
  return out;
}
function html_(value){
  return String(value===null||value===undefined?"":value).replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
}
function verificationPage_(valid,title,content){
  const color=valid?"#166534":"#991b1b",mark=valid?"VERIFIED":"NOT VERIFIED";
  return HtmlService.createHtmlOutput(`<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${html_(title)} | AHS</title><style>
    *{box-sizing:border-box}body{margin:0;padding:24px;background:#f1f5f9;color:#172033;font:16px/1.5 Arial,sans-serif}
    main{max-width:760px;margin:20px auto;background:#fff;border:1px solid #dbe2ea;border-radius:14px;padding:24px;box-shadow:0 12px 32px #0f172a18}
    h1{margin:0 0 12px;font-size:1.55rem;color:#0b2a5b}.status{display:inline-block;margin:0 0 18px;padding:6px 12px;border-radius:20px;background:${valid?"#dcfce7":"#fee2e2"};color:${color};font-weight:800}
    .meta{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:10px;margin-bottom:18px}
    .meta div{padding:10px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px}.meta small{display:block;color:#64748b;font-size:.74rem;text-transform:uppercase;font-weight:700}
    table{width:100%;border-collapse:collapse;margin:12px 0}th,td{text-align:left;padding:10px;border-bottom:1px solid #e2e8f0}th{background:#0b2a5b;color:#fff}.number{text-align:right}
    .final{font-weight:800;background:#f8fafc}.foot{margin-top:20px;color:#64748b;font-size:.8rem}
    @media(max-width:520px){body{padding:10px}main{padding:17px;margin:8px auto}h1{font-size:1.3rem}th,td{padding:8px 6px;font-size:.88rem}}
    </style></head><body><main><h1>${html_(title)}</h1><p class="status">${mark}</p>${content}<p class="foot">Adventist Health System SL · Waterloo Hospital · Computer Training Program</p></main></body></html>`)
    .setTitle(title+" | AHS")
    .addMetaTag("viewport","width=device-width, initial-scale=1");
}
function verifyCertificate_(e,token){
  const kind=String(e&&e.parameter&&e.parameter.type||"");
  if(kind==="award"){
    const sheet=SS().getSheetByName("AWARDS"),values=sheet.getDataRange().getValues();values.shift();
    const award=values.find(x=>String(x[12]||"").trim()===token&&String(x[10])==="Approved");
    if(!award)return verificationPage_(false,"Award not verified","<p>This award certificate could not be verified. It may be invalid or revoked.</p>");
    const content=`<div class="meta"><div><small>Student name</small><b>${html_(award[8])}</b></div><div><small>Programme</small><b>${html_(award[2])}</b></div><div><small>Academic session</small><b>${html_(award[1])}</b></div><div><small>Position</small><b>${html_(award[5])}</b></div><div><small>Certificate number</small><b>${html_(award[11])}</b></div><div><small>Date awarded</small><b>${html_(dateText_(award[13]))}</b></div></div><p>This award was approved by the Master Admin.</p>`;
    return verificationPage_(true,html_(award[6]),content);
  }
  const rows=stuRows(),row=rows.find(x=>String(x[27]||"").trim()===token);
  if(!row||!eligible_(obj(row,false))||kind!=="certificate"){
    return verificationPage_(false,"Certificate not verified","<p>This certificate could not be verified. It may be invalid, revoked, or unavailable.</p>");
  }
  const st=obj(row,false),number="AHS/"+st.year+"/"+st.id;
  const scores=st.scores.map((score,i)=>`<tr><td>${html_(FULL[i])}</td><td class="number">${html_(score)}</td><td>${html_(interp(score))}</td></tr>`).join("");
  const content=`<div class="meta"><div><small>Student name</small><b>${html_(st.name)}</b></div><div><small>Student ID</small><b>${html_(st.id)}</b></div><div><small>Academic year</small><b>${html_(st.year)}</b></div><div><small>Certificate number</small><b>${html_(number)}</b></div></div><h2>Verified Results</h2><table><thead><tr><th>Program</th><th class="number">Score</th><th>Result</th></tr></thead><tbody>${scores}<tr class="final"><td>Final grade</td><td class="number">${html_(st.final)}</td><td>${html_(st.finalInterp)}</td></tr></tbody></table>`;
  return verificationPage_(true,"Certificate of Completion",content);
}
/* public: read-only verification for holders of a valid document link */
function verify(r){
  const code=String(r.code||"").trim(),type=String(r.type||"");
  const bad="This document could not be verified. It may be invalid, withdrawn or altered.";
  if(code.length<20||["stmt","cert","award"].indexOf(type)<0)throw new Error(bad);
  let record,award=null;
  if(type==="award"){
    const v=SS().getSheetByName("AWARDS").getDataRange().getValues();
    award=v.filter((x,i)=>i>0&&String(x[12]||"").trim()===code&&String(x[10])==="Approved")[0];
    if(!award)throw new Error(bad);
    record=stuRecords_().filter(x=>same_(x.row[0],award[7])&&String(x.row[19])===String(award[1]))[0];
  }else{
    record=stuRecords_().filter(x=>String(x.row[27]||"").trim()===code)[0];
  }
  if(!record)throw new Error(bad);
  const o=obj(record.row,false);
  if(type==="cert"&&!eligible_(o))throw new Error(bad);
  const st={id:o.id,name:o.name,year:o.year,scores:o.scores,final:o.final,finalInterp:o.finalInterp,verifyToken:String(record.row[27]||"")};
  if(award){
    st.name=String(award[8]);
    st.bestAward={rank:Number(award[4]),position:rankLabel_(Number(award[4])),positionTitle:String(award[5]),certificateTitle:String(award[6]),score:Number(award[9]),certificateNumber:String(award[11]),verifyToken:String(award[12]),awardedOn:dateText_(award[13]),program:String(award[2])};
  }
  return {type:type,student:st,year:years_().filter(y=>y.year===o.year)[0]||{year:o.year}};
}
function recompute(row){
  let sum=0,all=true,hasFail=false;
  SHORT.forEach((_,i)=>{
    const s=row[2+2*i],ref=row[20+i];
    if(s===""){all=false;return;}
    const original=Number(s);
    let effective=original;
    if(original<PASS_MARK&&ref!==""&&ref!==null&&ref!==undefined){
      effective=Math.round((original+Number(ref))/2*100)/100;
    }else if(original<PASS_MARK){
      hasFail=true;
    }
    row[3+2*i]=interp(effective);
    sum+=effective;
    if(effective<PASS_MARK)hasFail=true;
  });
  const avg=Math.round(sum/7*100)/100;
  const complete=all&&!hasFail&&avg>=PASS_MARK;
  row[16]=complete?avg:"Incomplete";row[17]=complete?interp(avg):"Incomplete Grade";
}
const same_=(a,b)=>String(a).trim().toLowerCase()===String(b).trim().toLowerCase();

/* ---------- academic years & certificate settings ---------- */
function dateText_(v){
  if(v instanceof Date) return Utilities.formatDate(v,Session.getScriptTimeZone(),"yyyy-MM-dd");
  return String(v||"").trim();
}
function years_(){
  const sh=SS().getSheetByName("YEARS");if(!sh)return [];
  const v=sh.getDataRange().getValues();v.shift();
  return v.filter(x=>String(x[0]).trim()!=="").map(x=>{
    const issued=dateText_(x[2]);
    const count=x=>Math.min(3,Math.max(1,Number(x)||1));
    return {year:String(x[0]).trim(),period:String(x[1]||""),issued,
      s1Name:String(x[3]||""),s1Title:String(x[4]||""),s2Name:String(x[5]||""),s2Title:String(x[6]||""),
      template:String(Number(x[7])>=1&&Number(x[7])<=10?Number(x[7]):1),bestPositions:Math.min(3,Math.max(0,Number(x[8])||0)),
      s3Name:String(x[9]||""),s3Title:String(x[10]||""),
      certSignatories:3,statementSignatories:2,awardSignatories:2,
      certIssueDate:dateText_(x[14])||issued,statementIssueDate:dateText_(x[15])||issued,awardIssueDate:dateText_(x[16])||issued,
      statementS1Name:String(x[17]||x[3]||""),statementS1Title:String(x[18]||x[4]||""),
      statementS2Name:String(x[19]||x[5]||""),statementS2Title:String(x[20]||x[6]||""),
      awardS1Name:String(x[21]||x[3]||""),awardS1Title:String(x[22]||x[4]||""),
      awardS2Name:String(x[23]||x[5]||""),awardS2Title:String(x[24]||x[6]||""),
      awardTemplate:String(Number(x[25])>=1&&Number(x[25])<=10?Number(x[25]):2),
      certDocumentTitle:String(x[26]||"Certificate of Completion"),
      statementDocumentTitle:String(x[27]||"Statement of Result"),
      awardDocumentTitle:String(x[28]||"Certificate of Academic Excellence")};
  })
    .sort((a,b)=>b.year.localeCompare(a.year));
}
/* public: only the list of years, so students can choose one */
function yearList(){return years_().filter(y=>Number(y.year)>=MIN_YEAR&&Number(y.year)<=MAX_YEAR).map(y=>y.year);}
function yearsFull(r){auth(r,STAFF);return years_().filter(y=>Number(y.year)>=MIN_YEAR&&Number(y.year)<=MAX_YEAR);}
function clean_(v,max){return String(v||"").replace(/[\r\n\t]+/g," ").trim().replace(/^[=+@\s]+/,"").slice(0,max);}
function saveYear(r){
  auth(r,["Main Admin"]);
  const y=clean_(r.year,4);
  if(!/^\d{4}$/.test(y)) throw new Error("Year must be 4 digits, for example 2024.");
  const yn=Number(y);
  if(yn<MIN_YEAR||yn>MAX_YEAR) throw new Error("Academic year must be between "+MIN_YEAR+" and "+MAX_YEAR+".");
  const issued=clean_(r.issued,10);
  if(issued&&!/^\d{4}-\d{2}-\d{2}$/.test(issued)) throw new Error("Invalid issue date.");
  const savedYear=years_().find(x=>x.year===y);
  const certIssueDate=clean_(r.certIssueDate,10)||(savedYear?savedYear.certIssueDate:issued||"");
  const statementIssueDate=clean_(r.statementIssueDate,10)||(savedYear?savedYear.statementIssueDate:issued||"");
  const awardIssueDate=clean_(r.awardIssueDate,10)||(savedYear?savedYear.awardIssueDate:issued||"");
  [certIssueDate,statementIssueDate,awardIssueDate].forEach(v=>{if(v&&!/^\d{4}-\d{2}-\d{2}$/.test(v)) throw new Error("Invalid document issue date.");});
  const certSignatories=3;
  const statementSignatories=2;
  const awardSignatories=2;
  const tn=Number(r.template);
  if(tn<1||tn>10) throw new Error("Choose a valid certificate template.");
  const awardTemplate=Number(r.awardTemplate||savedYear&&savedYear.awardTemplate||2);
  if(awardTemplate<1||awardTemplate>10) throw new Error("Choose a valid best performance certificate template.");
  const bestPositions=Number(r.bestPositions===undefined?(savedYear?savedYear.bestPositions:0):r.bestPositions);
  if(!Number.isInteger(bestPositions)||bestPositions<0||bestPositions>3) throw new Error("Outstanding student positions must be 0 to 3.");
  const statementS1Name=clean_(r.statementS1Name,80)||(savedYear?savedYear.statementS1Name:clean_(r.s1Name,80));
  const statementS1Title=clean_(r.statementS1Title,80)||(savedYear?savedYear.statementS1Title:clean_(r.s1Title,80));
  const statementS2Name=clean_(r.statementS2Name,80)||(savedYear?savedYear.statementS2Name:clean_(r.s2Name,80));
  const statementS2Title=clean_(r.statementS2Title,80)||(savedYear?savedYear.statementS2Title:clean_(r.s2Title,80));
  const awardS1Name=clean_(r.awardS1Name,80)||(savedYear?savedYear.awardS1Name:clean_(r.s1Name,80));
  const awardS1Title=clean_(r.awardS1Title,80)||(savedYear?savedYear.awardS1Title:clean_(r.s1Title,80));
  const awardS2Name=clean_(r.awardS2Name,80)||(savedYear?savedYear.awardS2Name:clean_(r.s2Name,80));
  const awardS2Title=clean_(r.awardS2Title,80)||(savedYear?savedYear.awardS2Title:clean_(r.s2Title,80));
  const certDocumentTitle=clean_(r.certDocumentTitle,100)||(savedYear?savedYear.certDocumentTitle:"Certificate of Completion");
  const statementDocumentTitle=clean_(r.statementDocumentTitle,100)||(savedYear?savedYear.statementDocumentTitle:"Statement of Result");
  const awardDocumentTitle=clean_(r.awardDocumentTitle,100)||(savedYear?savedYear.awardDocumentTitle:"Certificate of Academic Excellence");
  const row=[y,clean_(r.period,80)||("January to December, "+y),issued,
    clean_(r.s1Name,80),clean_(r.s1Title,80),clean_(r.s2Name,80),clean_(r.s2Title,80),
    String(tn),String(bestPositions),clean_(r.s3Name,80),clean_(r.s3Title,80),
    certSignatories,statementSignatories,awardSignatories,certIssueDate,statementIssueDate,awardIssueDate,
    statementS1Name,statementS1Title,statementS2Name,statementS2Title,
    awardS1Name,awardS1Title,awardS2Name,awardS2Title,
    String(awardTemplate),certDocumentTitle,statementDocumentTitle,awardDocumentTitle];
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=SS().getSheetByName("YEARS"),v=sh.getDataRange().getValues();
    const idx=v.findIndex((x,i)=>i>0&&String(x[0]).trim()===y);
    if(idx<0) sh.appendRow(row); else sh.getRange(idx+1,1,1,29).setValues([row]);
  }finally{lock.releaseLock();}
  seedAwardPositions_();
  return years_().find(x=>x.year===y)||{year:y};
}
function deleteYear(r){
  const session=auth(r,["Main Admin"]);
  const y=clean_(r.year,4);
  if(years_().length<2) throw new Error("At least one year must remain.");
  if(stuRows().some(x=>String(x[19])===y)) throw new Error("This year still has student records and cannot be deleted.");
  if(awardsForYear_(y).length)throw new Error("This year has award records and cannot be deleted.");
  const sh=SS().getSheetByName("YEARS"),v=sh.getDataRange().getValues();
  const idx=v.findIndex((x,i)=>i>0&&String(x[0]).trim()===y);
  if(idx<0) throw new Error("Year not found.");
  sh.deleteRow(idx+1);
  const ps=SS().getSheetByName("AWARD_POSITIONS"),pv=ps.getDataRange().getValues();
  for(let i=pv.length-1;i>0;i--)if(String(pv[i][1])===y)ps.deleteRow(i+1);
  logActivity_(session.name,"Deleted academic year",y);
  return true;
}
/* ---------- best performance awards: 1st only, 1st-2nd, or 1st-3rd ---------- */
function awardYear_(r){
  const year=clean_(r.year,4);
  if(!years_().some(y=>y.year===year))throw new Error("Select a valid academic year.");
  return year;
}
const sameAward_=(row,c)=>Number(row[4])===c.position.number&&same_(row[7],c.student.id)&&Number(row[9])===Number(c.student.final);
function awardSetupData_(year){
  const positions=positionRecords_(year),top=positions.filter(p=>p.number<=3),active=top.filter(p=>p.active);
  const candidates=rankingCandidates_(year),approved=approvedAwards_(year);
  const winners=candidates.map(c=>{
    const a=approved.filter(x=>sameAward_(x,c))[0];
    return {number:c.position.number,studentId:c.student.id,studentName:c.student.name,score:Number(c.student.final),issued:!!a,certificateNumber:a?String(a[11]):""};
  });
  return {
    places:active.length?Math.max.apply(null,active.map(p=>p.number)):0,
    allowTies:top.some(p=>p.allowTies),
    titles:[1,2,3].map(n=>{const p=top.filter(x=>x.number===n)[0];return p?p.certificateTitle:rankLabel_(n)+" Position – Best Performing Student";}),
    winners:winners,
    /* issued certificates that no longer match the results or the setting */
    outdated:approved.filter(x=>!candidates.some(c=>sameAward_(x,c))).map(x=>({number:Number(x[4]),studentId:String(x[7]),studentName:String(x[8]),score:Number(x[9]),certificateNumber:String(x[11])}))
  };
}
function awardSetup(r){
  auth(r,["Main Admin"]);
  return awardSetupData_(awardYear_(r));
}
function saveAwardSetup(r){
  const session=auth(r,["Main Admin"]),year=awardYear_(r),places=Number(r.places);
  if([0,1,2,3].indexOf(places)<0)throw new Error("Choose 1st only, 1st and 2nd, or 1st, 2nd and 3rd.");
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=SS().getSheetByName("AWARD_POSITIONS"),v=sh.getDataRange().getValues(),done={};
    for(let i=1;i<v.length;i++){
      if(String(v[i][1])!==year||String(v[i][2])!==AWARD_PROGRAM)continue;
      const n=Number(v[i][3]),row=v[i].slice(0,POSITION_H.length);
      row[6]=n<=places&&!done[n]?"TRUE":"FALSE";
      row[7]=r.allowTies===true?"TRUE":"FALSE";
      if(n<=3&&!done[n]){row[5]=clean_((r.titles||[])[n-1],120)||row[5];done[n]=true;}
      sh.getRange(i+1,1,1,POSITION_H.length).setValues([row]);
    }
    [1,2,3].forEach(n=>{
      if(done[n])return;
      const title=rankLabel_(n)+" Position";
      sh.appendRow([Utilities.getUuid(),year,AWARD_PROGRAM,n,title,clean_((r.titles||[])[n-1],120)||title+" – Best Performing Student",n<=places?"TRUE":"FALSE",r.allowTies===true?"TRUE":"FALSE"]);
    });
    logActivity_(session.name,"Saved award setting",year+" · "+(places?"places 1 to "+places:"no award")+(r.allowTies===true?" · ties share":""));
  }finally{lock.releaseLock();}
  return awardSetupData_(year);
}
/* issue certificates to the current winners and withdraw any that no longer apply */
function issueAwards(r){
  const session=auth(r,["Main Admin"]),year=awardYear_(r);
  const yearSettings=years_().find(y=>y.year===year);
  const awardDate=yearSettings&&yearSettings.awardIssueDate?yearSettings.awardIssueDate:new Date();
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=SS().getSheetByName("AWARDS"),candidates=rankingCandidates_(year),values=sh.getDataRange().getValues(),kept=[];
    for(let i=1;i<values.length;i++){
      const row=values[i];
      if(String(row[1])!==year||String(row[2])!==AWARD_PROGRAM)continue;
      if(String(row[10])==="Pending"){sh.getRange(i+1,11).setValue("Replaced");continue;}
      if(String(row[10])!=="Approved")continue;
      const match=candidates.filter(c=>sameAward_(row,c)&&kept.indexOf(c)<0)[0];
      if(match){
        kept.push(match);
        sh.getRange(i+1,6,1,2).setValues([[match.position.title,match.position.certificateTitle]]);
      }else{
        sh.getRange(i+1,11).setValue("Revoked");
        logActivity_(session.name,"Withdrew award certificate",year+" · "+row[5]+" · "+row[8]+" ("+row[7]+")");
      }
    }
    candidates.filter(c=>kept.indexOf(c)<0).forEach(c=>{
      const certNo="AHS/"+year+"/BP"+c.position.number+"/"+c.student.id+"/"+Utilities.getUuid().replace(/-/g,"").slice(0,10).toUpperCase();
      const token=Utilities.getUuid().replace(/-/g,"");
      sh.appendRow([Utilities.getUuid(),year,AWARD_PROGRAM,c.position.id,c.position.number,c.position.title,c.position.certificateTitle,c.student.id,c.student.name,Number(c.student.final),"Approved",certNo,token,awardDate,session.name,new Date()]);
      logActivity_(session.name,"Issued award certificate",year+" · "+c.position.title+" · "+c.student.name+" ("+c.student.id+")");
    });
  }finally{lock.releaseLock();}
  return awardSetupData_(year);
}
function activityLog(r){
  auth(r,["Main Admin"]);
  const sh=SS().getSheetByName("ACTIVITY_LOG"),last=sh.getLastRow();
  if(last<2)return [];
  return sh.getRange(Math.max(2,last-199),1,Math.min(200,last-1),4).getValues().reverse().map(x=>({
    timestamp:x[0]?Utilities.formatDate(new Date(x[0]),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"):"",
    actor:String(x[1]),action:String(x[2]),details:String(x[3])
  }));
}

/* ---------- auth & users ---------- */
function login(r){
  const cache=CacheService.getScriptCache(),k="f_"+String(r.username).toLowerCase(),fails=Number(cache.get(k)||0);
  if(fails>=5) throw new Error("Too many failed attempts. Try again in 10 minutes.");
  const u=findUser(r.username);
  let ok=false;
  if(u&&u.r[4]==="Main Admin"&&String(u.r[3]).indexOf("$")<0){
    // Main Admin typed manually in the sheet: accept plain password once, then store it hashed
    ok=String(u.r[3])===String(r.password);
    if(ok) SS().getSheetByName("USERS").getRange(u.row,4).setValue(makeHash(String(r.password)));
  }else if(u){ ok=checkHash(r.password,u.r[3]); }
  if(!u||!ok||u.r[4]!==r.role){cache.put(k,String(fails+1),600);throw new Error("Invalid username, password or role.");}
  if(u.r[5]==="Pending") throw new Error("Your account is awaiting approval from the Main Admin.");
  if(u.r[5]!=="Approved") throw new Error("Your account is not active.");
  const token=Utilities.getUuid();
  cache.put("t_"+token,JSON.stringify({username:u.r[2],role:u.r[4],name:u.r[1]}),21600);
  cache.remove(k);
  return {token,name:u.r[1],role:u.r[4],username:u.r[2],picture:String(u.r[9]||""),responsibilities:responsibilities_(u.r)};
}
/* true while the USERS sheet has no Main Admin: the next registration becomes that role */
function firstRun(){return !users_().some(x=>String(x[4])==="Main Admin");}
function register(r){
  const name=clean_(r.fullName,100),un=clean_(r.username,80),pw=String(r.password||"");
  if(!name||!un||pw.length<6) throw new Error("Please complete all fields (password min 6 characters).");
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const first=!users_().some(x=>String(x[4])==="Main Admin"); // checked inside the lock so only one person can become Main Admin
    if(!first&&["Admin","Tutor"].indexOf(r.role)<0) throw new Error("Invalid role.");
    if(findUser(un)) throw new Error("This username is already taken.");
    const sh=SS().getSheetByName("USERS"),now=new Date();
    if(first) sh.appendRow(["U-"+Date.now(),name,un,makeHash(pw),"Main Admin","Approved",now,"System",now]);
    else sh.appendRow(["U-"+Date.now(),name,un,makeHash(pw),r.role,"Pending",now,"",""]);
    return first?"Main Admin account created successfully! You can now sign in.":"Registration successful! Your account is awaiting approval from the Main Admin.";
  }finally{lock.releaseLock();}
}
function users(r){
  auth(r,["Main Admin"]);
  return users_().filter(x=>x[4]!=="Main Admin").map(x=>({id:x[0],name:x[1],username:x[2],role:x[4],status:x[5],date:x[6]?Utilities.formatDate(new Date(x[6]),"UTC","yyyy-MM-dd"):"",by:x[7],appr:x[8]?Utilities.formatDate(new Date(x[8]),"UTC","yyyy-MM-dd"):"",responsibilities:responsibilities_(x)}));
}
function saveResponsibilities(r){
  auth(r,["Main Admin"]);
  const o=users_().map((x,i)=>({x,row:i+2})).filter(o=>o.x[0]===r.id)[0];
  if(!o||o.x[4]==="Main Admin") throw new Error("User not found.");
  const allowed=RESP_ALLOWED;
  const selected=(r.responsibilities||[]).filter(x=>allowed.indexOf(x)>=0);
  SS().getSheetByName("USERS").getRange(o.row,12).setValue(selected.join(", "));
  return true;
}
function logout(r){if(r.token)CacheService.getScriptCache().remove("t_"+r.token);return true;}
function resetPassword(r){
  const s=auth(r,["Main Admin"]),pw=String(r.password||"");
  if(pw.length<6)throw new Error("Password must be at least 6 characters.");
  const o=users_().map((x,i)=>({x,row:i+2})).filter(o=>o.x[0]===r.id)[0];
  if(!o||o.x[4]==="Main Admin")throw new Error("User not found.");
  SS().getSheetByName("USERS").getRange(o.row,4).setValue(makeHash(pw));
  CacheService.getScriptCache().remove("f_"+String(o.x[2]).toLowerCase());
  logActivity_(s.name,"Reset password",String(o.x[2]));
  return true;
}
/* everything the app needs after sign-in, in one request */
function bootstrap(r){
  const s=auth(r,STAFF),u=findUser(s.username);
  return {
    me:{name:u.r[1],username:u.r[2],role:u.r[4],picture:String(u.r[9]||""),responsibilities:responsibilities_(u.r)},
    open:setting_("GradingOpen","Open")==="Open",
    years:yearsFull(r),students:students(r),stats:stats(r),
    pending:s.role==="Main Admin"?pendingList_().length:0
  };
}
function profile(r){
  const s=auth(r,STAFF),u=findUser(s.username);
  if(!u) throw new Error("Account not found.");
  if(r.profileUpdate){
    const name=clean_(r.name,100),username=clean_(r.username,80);
    if(!name||!username) throw new Error("Name and username are required.");
    const existing=findUser(username);
    if(existing&&existing.row!==u.row) throw new Error("This username is already taken.");
    if(r.password){
      if(!r.oldPassword) throw new Error("Enter your old password to change password.");
      if(String(r.password).length<6) throw new Error("Password must be at least 6 characters.");
      if(String(r.password)!==String(r.confirmPassword||r.password)) throw new Error("New password and confirmation do not match.");
      const stored=String(u.r[3]);
      let oldValid=false;
      if(stored.indexOf("$")<0) oldValid=stored===String(r.oldPassword);
      else oldValid=checkHash(String(r.oldPassword),stored);
      if(!oldValid) throw new Error("Old password is incorrect.");
    }
    const sh=SS().getSheetByName("USERS");
    sh.getRange(u.row,2).setValue(name);
    sh.getRange(u.row,3).setValue(username);
    if(r.password){
      if(String(r.password).length<6) throw new Error("Password must be at least 6 characters.");
      sh.getRange(u.row,4).setValue(makeHash(String(r.password)));
    }
    if(r.picture!==undefined){
      if(String(r.picture||"").length>45000) throw new Error("Profile picture is too large. Please choose a smaller image.");
      sh.getRange(u.row,10).setValue(String(r.picture||""));
      sh.getRange(u.row,11).setValue(new Date());
    }
    const cache=CacheService.getScriptCache();
    cache.put("t_"+r.token,JSON.stringify({username:username,role:s.role,name:name}),21600);
    return {name:name,username:username,role:s.role,picture:String(r.picture!==undefined?r.picture:u.r[9]||"")};
  }
  return {name:u.r[1],username:u.r[2],role:u.r[4],picture:String(u.r[9]||"")};
}
function certificateTemplate(r){
  if(r&&r.token) auth(r,STAFF);
  const sh=SS().getSheetByName("SETTINGS");
  if(!sh)return {template:"1"};
  const v=sh.getDataRange().getValues();const row=v.find(x=>String(x[0])==="CertificateTemplate");
  const n=Number(row&&row[1]||1);
  return {template:String(n>=1&&n<=10?n:1)};
}
function saveCertificateTemplate(r){
  auth(r,["Main Admin"]);
  const n=Number(r.template);
  if(n<1||n>10) throw new Error("Choose a valid certificate template.");
  const sh=SS().getSheetByName("SETTINGS"),v=sh.getDataRange().getValues();
  const idx=v.findIndex((x,i)=>i>0&&String(x[0])==="CertificateTemplate");
  if(idx<0) sh.appendRow(["CertificateTemplate",String(n)]);
  else sh.getRange(idx+1,1,1,2).setValues([["CertificateTemplate",String(n)]]);
  return {template:String(n)};
}
function approve(r){
  const s=auth(r,["Main Admin"]);
  const o=users_().map((x,i)=>({x,row:i+2})).filter(o=>o.x[0]===r.id)[0];
  if(!o||o.x[4]==="Main Admin") throw new Error("User not found.");
  if(o.x[5]!=="Pending") throw new Error("Only pending accounts can be approved.");
  SS().getSheetByName("USERS").getRange(o.row,6,1,4).setValues([["Approved",o.x[6],s.name,new Date()]]);
  return true;
}
function deleteUser(r){
  const s=auth(r,["Main Admin"]);
  const o=users_().map((x,i)=>({x,row:i+2})).filter(o=>o.x[0]===r.id)[0];
  if(!o) throw new Error("User not found.");
  if(o.x[4]==="Main Admin") throw new Error("The Main Admin account cannot be deleted.");
  SS().getSheetByName("USERS").deleteRow(o.row);return true;
}
function stats(r){
  const s=auth(r,STAFF),st=stuRows(),u=users_();
  const ids={};st.forEach(x=>ids[String(x[0]).toLowerCase()]=1);
  const o={students:Object.keys(ids).length,results:st.reduce((a,x)=>a+SHORT.filter((_,i)=>x[2+2*i]!=="").length,0)};
  if(s.role==="Main Admin"){o.admins=u.filter(x=>x[4]==="Admin").length;o.tutors=u.filter(x=>x[4]==="Tutor").length;o.pending=u.filter(x=>x[5]==="Pending").length;}
  return o;
}

/* ---------- students & grades ---------- */
function students(r){
  auth(r,STAFF);
  const records=stuRecords_(),awards={};
  ensureTokens_(records);
  return records.map(record=>{
    const o=obj(record.row,true);
    o.verifyToken=String(record.row[27]||"");
    if(!Object.prototype.hasOwnProperty.call(awards,o.year))awards[o.year]=approvedAwardMap_(o.year);
    o.bestAward=awards[o.year][o.id]||null;
    return o;
  });
}
function studentResult(r){
  let id=String(r.id||"").trim().toUpperCase(),year=String(r.year||"").trim();
  if(!id) throw new Error("Enter your Student ID.");
  if(!/^CS\d+$/.test(id)) throw new Error("Student ID must start with CS and contain a number.");
  if(!year) throw new Error("Please select the year.");
  const yn=Number(year);
  if(yn<MIN_YEAR||yn>MAX_YEAR) throw new Error("Academic year must be between "+MIN_YEAR+" and "+MAX_YEAR+".");
  const records=stuRecords_(),mine=records.filter(x=>same_(x.row[0],id));
  if(!mine.length) throw new Error("This Student ID Number does not exist in the system. Please check your ID Number and try again.");
  const found=mine.filter(x=>String(x.row[19])===year)[0];
  if(!found) throw new Error("No result has been published for this Student ID in "+year+". Please check the year and try again.");
  ensureTokens_([found]);
  const row=found.row,o=obj(row,false),yearSettings=years_().find(y=>y.year===year);
  o.verifyToken=String(row[27]||"");
  o.yearInfo=yearSettings||null;
  if(eligible_(o))o.cert=yearSettings||null;
  o.bestAward=awardForStudent_(year,o.id);
  if(o.bestAward)o.cert=yearSettings||null;
  return o;
}
function studentProfileUpdate(r){
  const id=String(r.id||"").trim().toUpperCase(),year=String(r.year||"").trim();
  if(!/^CS\d+$/.test(id)) throw new Error("Invalid Student ID.");
  if(!year) throw new Error("Please select the year.");
  const record=stuRecords_().find(x=>same_(x.row[0],id)&&String(x.row[19])===year);
  if(!record) throw new Error("Student result not found.");
  if(String(r.picture||"").length>45000) throw new Error("Profile picture is too large. Please choose a smaller image.");
  const sh=SS().getSheetByName("STUDENTS");
  sh.getRange(record.sheetRow,29).setValue(String(r.picture||""));
  return {picture:String(r.picture||"")};
}
function gradeInput_(r){
  const d={id:String(r.id||"").trim().toUpperCase(),name:clean_(r.name,100),year:String(r.year||"").trim(),program:String(r.program||""),overwrite:!!r.overwrite,rename:!!r.rename};
  d.pi=FULL.indexOf(d.program);
  if(!d.id) throw new Error("Student ID is required.");
  if(!/^CS\d+$/.test(d.id)) throw new Error("Student ID must start with CS and contain a number, for example CS100.");
  if(!d.year||!years_().some(y=>y.year===d.year)) throw new Error("Please select a valid year.");
  const yn=Number(d.year);
  if(yn<MIN_YEAR||yn>MAX_YEAR) throw new Error("Academic year must be between "+MIN_YEAR+" and "+MAX_YEAR+".");
  if(d.pi<0) throw new Error("Please select a program.");
  const mark=(v,label)=>{
    if(v===""||v===null||v===undefined)return "";
    const t=String(v).trim();
    if(!/^\d{1,3}$/.test(t)||Number(t)>100) throw new Error(label+" must be a whole number between 0 and 100.");
    return Number(t);
  };
  d.score=mark(r.score,"Score");d.reference=mark(r.reference,"Reference exam score");
  return d;
}
/* finds the record, and says whether the caller has to confirm something first */
function findGrade_(d){
  const sh=SS().getSheetByName("STUDENTS"),v=sh.getDataRange().getValues();
  const idx=v.findIndex((x,i)=>i>0&&same_(x[0],d.id)&&String(x[19])===d.year);
  let row;
  if(idx<0){
    if(!d.name) throw new Error("Student name is required for a new student.");
    if(d.score==="") throw new Error("Please enter a score.");
    row=new Array(NCOL).fill("");row[0]=d.id;row[1]=d.name;row[19]=d.year;
  }else{
    row=v[idx].slice(0,NCOL);while(row.length<NCOL)row.push("");
    if(!d.overwrite&&d.name&&!d.rename&&!same_(row[1],d.name)) return {nameMismatch:String(row[1])};
    if(!d.overwrite&&d.score!==""&&row[2+2*d.pi]!=="") return {duplicate:true};
  }
  return {sh:sh,idx:idx,row:row};
}
function writeGrade_(d){
  const f=findGrade_(d);
  if(!f.sh)return f;
  const row=f.row,pi=d.pi;
  if(d.name) row[1]=d.name;
  row[2+2*pi]=d.score;
  if(d.score==="")row[3+2*pi]="";
  row[20+pi]=d.score!==""&&d.score<PASS_MARK?d.reference:"";
  recompute(row);
  if(f.idx<0) f.sh.appendRow(row); else f.sh.getRange(f.idx+1,1,1,NCOL).setValues([row]);
  return {saved:true};
}
function saveGrade(r){
  const s=auth(r,STAFF);
  if(s.role!=="Main Admin"&&!hasPermission_(s,"Enter Grades")) throw new Error("You are not assigned to enter grades.");
  if(s.role!=="Main Admin"&&setting_("GradingOpen","Open")!=="Open") throw new Error("The grading portal is currently closed.");
  const d=gradeInput_(r);
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    if(s.role!=="Tutor"||setting_("TutorApproval","Off")!=="On")return writeGrade_(d);
    const f=findGrade_(d);
    if(!f.sh)return f;
    const sh=SS().getSheetByName("PENDING_GRADES"),v=sh.getDataRange().getValues();
    for(let i=v.length-1;i>0;i--)if(same_(v[i][3],d.id)&&String(v[i][5])===d.year&&v[i][6]===d.program)sh.deleteRow(i+1);
    sh.appendRow([Utilities.getUuid(),new Date(),s.name,d.id,d.name||f.row[1],d.year,d.program,d.score,d.reference]);
    return {pending:true};
  }finally{lock.releaseLock();}
}
function pendingList_(){
  const v=SS().getSheetByName("PENDING_GRADES").getDataRange().getValues();v.shift();
  return v.filter(x=>x[0]).map(x=>({id:String(x[0]),at:stamp_(x[1]),by:String(x[2]),studentId:String(x[3]),name:String(x[4]),year:String(x[5]),program:String(x[6]),score:x[7],reference:x[8]}));
}
function stamp_(v){return v?Utilities.formatDate(new Date(v),Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"):"";}
function pendingGrades(r){
  auth(r,["Main Admin"]);
  return {approval:setting_("TutorApproval","Off")==="On",list:pendingList_()};
}
function setTutorApproval(r){
  const s=auth(r,["Main Admin"]);
  setSetting_("TutorApproval",r.on?"On":"Off");
  logActivity_(s.name,"Tutor grade approval",r.on?"On":"Off");
  return pendingGrades(r);
}
function reviewPending(r){
  const s=auth(r,["Main Admin"]),ids=[].concat(r.ids||[]).map(String),approve=r.approve===true;
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=SS().getSheetByName("PENDING_GRADES"),v=sh.getDataRange().getValues();
    for(let i=v.length-1;i>0;i--){
      const x=v[i];if(ids.indexOf(String(x[0]))<0)continue;
      if(approve)writeGrade_(gradeInput_({id:x[3],name:x[4],year:x[5],program:x[6],score:x[7],reference:x[8],overwrite:true}));
      sh.deleteRow(i+1);
      logActivity_(s.name,approve?"Approved tutor grade":"Rejected tutor grade",x[3]+" · "+x[6]+" · "+x[7]+" (by "+x[2]+")");
    }
  }finally{lock.releaseLock();}
  return pendingGrades(r);
}
/* ---------- recycle bin ---------- */
function deleteStudent(r){
  const s=auth(r,STAFF);
  if(s.role==="Tutor") throw new Error("Tutors cannot delete student records.");
  if(s.role!=="Main Admin"&&!hasPermission_(s,"Enter Grades")) throw new Error("You are not assigned to enter or delete grades.");
  if(s.role!=="Main Admin"&&setting_("GradingOpen","Open")!=="Open") throw new Error("The grading portal is currently closed.");
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=SS().getSheetByName("STUDENTS"),v=sh.getDataRange().getValues();
    const idx=v.findIndex((x,i)=>i>0&&same_(x[0],r.id)&&String(x[19])===String(r.year));
    if(idx<0) throw new Error("Record not found.");
    const row=v[idx].slice(0,NCOL);
    SS().getSheetByName("RECYCLE_BIN").appendRow([Utilities.getUuid(),new Date(),s.name,row[0],row[1],String(row[19]),JSON.stringify(row)]);
    sh.deleteRow(idx+1);
  }finally{lock.releaseLock();}
  return true;
}
/* removes entries older than BIN_DAYS, then lists the rest */
function binList_(){
  const sh=SS().getSheetByName("RECYCLE_BIN"),v=sh.getDataRange().getValues(),limit=Date.now()-BIN_DAYS*864e5,list=[];
  for(let i=v.length-1;i>0;i--){
    if(!v[i][0])continue;
    const t=new Date(v[i][1]).getTime();
    if(t<limit){sh.deleteRow(i+1);continue;}
    list.push({binId:String(v[i][0]),at:stamp_(v[i][1]),by:String(v[i][2]),id:String(v[i][3]),name:String(v[i][4]),year:String(v[i][5]),daysLeft:Math.max(1,Math.ceil((t-limit)/864e5))});
  }
  return list;
}
function recycleBin(r){auth(r,["Main Admin"]);return binList_();}
function restoreStudent(r){
  const s=auth(r,["Main Admin"]);
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const bin=SS().getSheetByName("RECYCLE_BIN"),v=bin.getDataRange().getValues();
    const idx=v.findIndex((x,i)=>i>0&&String(x[0])===String(r.binId));
    if(idx<0)throw new Error("That record is no longer in the recycle bin.");
    const row=JSON.parse(v[idx][6]);
    if(stuRows().some(x=>same_(x[0],row[0])&&String(x[19])===String(row[19])))throw new Error("A record for "+row[0]+" already exists in "+row[19]+". Delete or rename it first.");
    SS().getSheetByName("STUDENTS").appendRow(row);
    bin.deleteRow(idx+1);
    logActivity_(s.name,"Restored student record",row[0]+" · "+row[19]);
  }finally{lock.releaseLock();}
  return binList_();
}
/* r.binId removes one entry for good; without it the whole bin is emptied */
function purgeBin(r){
  const s=auth(r,["Main Admin"]);
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=SS().getSheetByName("RECYCLE_BIN"),v=sh.getDataRange().getValues();
    for(let i=v.length-1;i>0;i--)if(!r.binId||String(v[i][0])===String(r.binId))sh.deleteRow(i+1);
    logActivity_(s.name,r.binId?"Permanently deleted a record":"Emptied recycle bin","");
  }finally{lock.releaseLock();}
  return binList_();
}

function gradingStatus(r){
  auth(r,STAFF);
  return {open:setting_("GradingOpen","Open")==="Open"};
}
function setGradingStatus(r){
  auth(r,["Main Admin"]);
  setSetting_("GradingOpen",r.open?"Open":"Closed");
  return {open:r.open===true};
}
function reportData(r){
  auth(r,["Main Admin"]);
  const year=String(r.year||"");
  const all=stuRows().map(x=>obj(x,false)),list=all.filter(o=>!year||o.year===year);
  const round=n=>Math.round(n*10)/10,pct=(a,b)=>b?Math.round(a/b*100):0;
  const avg=a=>a.length?round(a.reduce((x,y)=>x+y,0)/a.length):0;
  const programs=FULL.map((name,i)=>{
    const sc=list.map(o=>o.scores[i]).filter(x=>x!==null),pass=sc.filter(x=>x>=PASS_MARK).length;
    return {name:name,short:SHORT[i],total:sc.length,pass:pass,failed:sc.length-pass,missing:list.length-sc.length,
      percentage:pct(pass,sc.length),average:avg(sc),high:sc.length?Math.max.apply(null,sc):0,low:sc.length?Math.min.apply(null,sc):0,
      distinction:sc.filter(x=>x>=75).length,credit:sc.filter(x=>x>=65&&x<75).length,passOnly:sc.filter(x=>x>=PASS_MARK&&x<65).length,
      references:list.filter(o=>o.references[i]!==null).length};
  });
  const eligible=list.filter(o=>eligible_(o));
  const grades={Distinction:0,Credit:0,Pass:0};
  eligible.forEach(o=>grades[interp(Number(o.final))]++);
  const top=eligible.slice().sort((a,b)=>Number(b.final)-Number(a.final)||a.name.localeCompare(b.name)).slice(0,10).map((s,i)=>({rank:i+1,id:s.id,name:s.name,average:Number(s.final)}));
  const attention=list.filter(o=>!eligible_(o)).map(o=>({id:o.id,name:o.name,year:o.year,
    failed:SHORT.filter((_,i)=>o.scores[i]!==null&&o.scores[i]<PASS_MARK),
    missing:SHORT.filter((_,i)=>o.scores[i]===null)})).sort((a,b)=>b.failed.length-a.failed.length||b.missing.length-a.missing.length);
  const trend=years_().map(y=>y.year).sort().map(y=>{
    const rows=all.filter(o=>o.year===y),done=rows.filter(o=>eligible_(o));
    return {year:y,students:rows.length,eligible:done.length,passRate:pct(done.length,rows.length),average:avg(done.map(o=>Number(o.final)))};
  }).filter(t=>t.students);
  return {year:year||"All Years",programs:programs,totalStudents:list.length,eligible:eligible.length,incomplete:list.length-eligible.length,
    withFail:attention.filter(a=>a.failed.length).length,average:avg(eligible.map(o=>Number(o.final))),grades:grades,
    top:top,attention:attention,trend:trend,overallPass:pct(eligible.length,list.length)};
}
