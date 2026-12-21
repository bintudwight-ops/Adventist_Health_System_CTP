const P=["Microsoft Windows","Microsoft Word","Microsoft Excel","Microsoft Access","Microsoft PowerPoint","Microsoft Publisher","Internet"];
const SH=["Windows","Word","Excel","Access","PowerPoint","Publisher","Internet"];
const PASS_MARK=50;
const $=i=>document.getElementById(i);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const interp=s=>s===null||s===""||s===undefined?"Incomplete Grade":s>=75?"Distinction":s>=65?"Credit":s>=50?"Pass":"Fail";
const badge=t=>`<span class="b ${String(t).split(" ")[0]}">${esc(t)}</span>`;
const isDone=st=>st.final!=="Incomplete";
const failedPrograms=st=>P.filter((p,i)=>st.scores[i]!==null&&Number(st.scores[i])<PASS_MARK);
const isIncomplete=st=>!isDone(st)||failedPrograms(st).length>0;
const isEligible=st=>isDone(st)&&Number(st.final)>=PASS_MARK&&!failedPrograms(st).length;   // every program must be graded and pass
const originalScore=(st,i)=>Array.isArray(st.originalScores)&&st.originalScores[i]!==undefined?st.originalScores[i]:st.scores[i];
const hadReference=(st,i)=>{
  const original=Array.isArray(st.originalScores)?st.originalScores[i]:st.scores[i];
  const reference=Array.isArray(st.references)?st.references[i]:null;
  const flagged=Array.isArray(st.referenceModules)&&st.referenceModules.includes(SH[i]);
  return (reference!==null&&reference!==undefined&&Number(original)<PASS_MARK&&Number(st.scores[i])>=PASS_MARK)
    ||(flagged&&Number(st.scores[i])>=PASS_MARK);
};
const staffScoreCell=(st,i,value)=>{
  if(hadReference(st,i))return `<span class="reference-score-content"><b>${esc(value)}</b><small>REFERENCE · ${esc(String(interp(value)).toUpperCase())}</small></span>`;
  return esc(value);
};
let S=JSON.parse(sessionStorage.getItem("ahs")||"null"),students=[],YR=[],cur=null,page="home",yfInit=false,yearsLoaded=false,isFirst=false,gradingOpen=true;
let applyPendingAppUpdate=()=>{};

/* ---------- libraries (kept inside the app, loaded only when needed) ---------- */
const LIBS={html2canvas:["html2canvas.min.js"],pdf:["jspdf.umd.min.js","jspdf.plugin.autotable.min.js"]},libLoads={};
function loadScript(file){
  return libLoads[file]||(libLoads[file]=new Promise((ok,no)=>{
    const s=document.createElement("script");s.src="assets/vendor/"+file;
    s.onload=ok;s.onerror=()=>{delete libLoads[file];s.remove();no(new Error("A required file did not load. Check your connection and try again."));};
    document.head.appendChild(s);
  }));
}
async function need(...names){for(const n of names)for(const f of LIBS[n])await loadScript(f);}
/* save or share a file. Phones (and installed iPhone apps) use the share sheet. */
async function saveFile(blob,name){
  const touch=matchMedia("(pointer:coarse)").matches;
  if(touch&&navigator.canShare){
    const file=new File([blob],name,{type:blob.type});
    if(navigator.canShare({files:[file]})){
      try{await navigator.share({files:[file],title:name});return;}
      catch(e){
        if(e.name==="AbortError")return;
        if(e.name==="NotAllowedError"){   // preparing the file took too long: ask for one more tap
          if(await ask("Your file is ready.",{type:"info",title:"File ready",yes:"Save / Share",danger:false}))await navigator.share({files:[file],title:name}).catch(()=>{});
          return;
        }
      }
    }
  }
  const a=document.createElement("a"),url=URL.createObjectURL(blob);
  a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);
}
const canvasBlob=(c,type="image/png",q)=>new Promise((ok,no)=>c.toBlob(b=>b?ok(b):no(new Error("The picture is too large for this device.")),type,q));

/* ---------- loader, API, dialogs ---------- */
let loadCount=0;
function loading(d){loadCount=Math.max(0,loadCount+d);$("loader").classList.toggle("on",loadCount>0);}
const READS=new Set(["firstRun","yearList","yearsFull","students","stats","users","gradingStatus","reportData","awardSetup","activityLog","bootstrap","login","studentResult","studentProfileUpdate","verify","recycleBin","pendingGrades","profile","logout"]);
let studentsAt=0;
const stale=()=>{studentsAt=0;};
async function api(action,data={}){
  if(!CONFIG.API_URL||CONFIG.API_URL.includes("PASTE")) throw new Error("Set your Apps Script URL in js/config.js first.");
  const ctl=new AbortController(),timer=setTimeout(()=>ctl.abort(),45000);
  loading(1);
  try{
    let r;
    try{r=await fetch(CONFIG.API_URL,{method:"POST",body:JSON.stringify({action,token:S&&S.token,...data}),signal:ctl.signal});}
    catch(e){throw new Error(navigator.onLine===false?"You are offline. Please check your internet connection and try again.":e.name==="AbortError"?"The server took too long to respond. Please try again.":"Could not reach the server. Please check your internet connection and try again.");}
    let j;try{j=await r.json();}catch(e){throw new Error("The server sent an unexpected response. Please try again.");}
    if(!j.ok){
      const error=j.error||"Request failed.";
      if(/Session expired/.test(error)&&S)doLogout();
      if(/^Unknown action\.?$/i.test(error.trim()))throw new Error(`Apps Script does not recognize "${action}". Deploy the current backend/Code.gs as a new version, then verify API_URL in js/config.js.`);
      throw new Error(error);
    }
    if(!READS.has(action))stale();
    return j.data;
  }finally{clearTimeout(timer);loading(-1);}
}
async function busy(btn,fn){const t=btn.textContent;btn.disabled=true;btn.textContent="Please wait…";try{return await fn();}finally{btn.disabled=false;btn.textContent=t;}}

/* Dialog boxes: type = success | error | warning | info. Returns a promise that resolves with the clicked button's value. */
const DLG={success:{icon:"✓",title:"Success"},error:{icon:"✕",title:"Error"},warning:{icon:"!",title:"Please confirm"},info:{icon:"i",title:"Notice"}};
let dlgResolve=null,dlgClose=null,dlgSeq=0,dlgTimer=null,dlgKey="",dlgFocus=null;
function dialog(o){
  const type=DLG[o.type]?o.type:"info",key=type+"|"+o.message;
  if(!o.buttons&&dlgResolve&&dlgKey===key) return Promise.resolve(true);   // same message already on screen
  if(dlgResolve){const r=dlgResolve;dlgResolve=null;r(false);}
  clearTimeout(dlgTimer);
  const seq=++dlgSeq;dlgKey=key;
  const btns=o.buttons||[{label:"OK",value:true,cls:type==="error"?"btn red":type==="success"?"btn ok":"btn"}];
  const box=$("dlgBox");
  box.className="dlgbox "+type;
  box.innerHTML=`<div class="dlg-icon">${DLG[type].icon}</div><h3 id="dlgTitle">${esc(o.title||DLG[type].title)}</h3><p id="dlgMsg">${esc(o.message||"")}</p><div class="dlg-actions">${btns.map((b,i)=>`<button type="button" class="${b.cls||"btn"}" data-i="${i}">${esc(b.label)}</button>`).join("")}</div>${o.auto?`<div class="dlg-timer"><i style="animation-duration:${o.auto}ms"></i></div>`:""}`;
  if(!dlgFocus)dlgFocus=document.activeElement;
  $("dlg").classList.remove("hidden");
  return new Promise(resolve=>{
    dlgResolve=resolve;
    dlgClose=v=>{
      if(seq!==dlgSeq||!dlgResolve)return;
      clearTimeout(dlgTimer);dlgResolve=null;dlgKey="";$("dlg").classList.add("hidden");
      const f=dlgFocus;dlgFocus=null;try{if(f&&f.focus&&document.contains(f))f.focus();}catch(e){}
      resolve(v);
    };
    box.querySelectorAll("button").forEach(b=>b.onclick=()=>dlgClose(btns[+b.dataset.i].value));
    if(o.auto)dlgTimer=setTimeout(()=>dlgClose(true),o.auto);
    const last=box.querySelector("button:last-of-type");if(last)last.focus();
  });
}
$("dlg").onclick=e=>{if(e.target===$("dlg")&&dlgClose&&$("dlgBox").querySelectorAll("button").length===1)dlgClose(true);};
addEventListener("keydown",e=>{
  if(e.key!=="Escape")return;
  if(dlgResolve&&dlgClose)dlgClose(false);
  else if(!$("modal").classList.contains("hidden"))closeModal();
});
function toast(m,bad,ms=2600){return dialog({type:bad?"error":"success",message:m,auto:bad?0:ms});}
function fail(id,x){const el=$(id);if(el)el.textContent=x.message;dialog({type:"error",message:x.message});}
function ask(message,o={}){return dialog({type:o.type||"warning",title:o.title,message,buttons:[{label:o.no||"Cancel",value:false,cls:"btn ghost"},{label:o.yes||"Yes, continue",value:true,cls:o.danger===false?"btn":"btn red"}]});}
const lockScroll=()=>document.body.classList.toggle("noscroll",!!document.querySelector(".modal:not(.hidden)"));
["modal","certModal","dlg"].forEach(id=>new MutationObserver(lockScroll).observe($(id),{attributes:true,attributeFilter:["class"]}));
addEventListener("offline",()=>dialog({type:"warning",title:"You are offline",message:"Your internet connection was lost. Saving and loading data will not work until you are back online."}));
addEventListener("online",()=>toast("You are back online."));

function view(id){document.querySelectorAll(".view").forEach(v=>v.classList.add("hidden"));$(id).classList.remove("hidden");window.scrollTo(0,0);id==="v-landing"?Slides.start():Slides.stop();if(id==="v-login")AuthSlides.start("loginSlides");else AuthSlides.stop("loginSlides");if(id==="v-register")AuthSlides.start("registerSlides");else AuthSlides.stop("registerSlides");if(id==="v-student")AuthSlides.start("studentSlides");else AuthSlides.stop("studentSlides");if(id==="v-app"&&innerWidth>900)AuthSlides.start("appSlides");else AuthSlides.stop("appSlides");}
function modal(html,className=""){
  $("mbox").className="mbox"+(className?" "+className:"");
  $("mbox").innerHTML=`<div class="mhead"><img class="mlogo" src="${esc(CONFIG.LOGO)}" alt="" onerror="this.style.display='none'"><div><b>${esc(CONFIG.SCHOOL)}</b><small>${esc(CONFIG.PROGRAM)}</small></div><button type="button" class="modal-close" id="modalClose" aria-label="Close">×</button></div><div class="mbody">${html}</div>`;
  $("mbox").scrollTop=0;$("modal").classList.remove("hidden");$("modalClose").onclick=closeModal;
}
function closeModal(){$("modal").classList.add("hidden");}
$("mbox").onkeydown=e=>{   // Enter submits the form
  const t=e.target;
  if(e.key!=="Enter"||t.tagName!=="INPUT"||["file","checkbox","radio","button"].includes(t.type))return;
  const p=$("mbox").querySelector(".row .btn:not(.ghost)");
  if(p&&!p.disabled){e.preventDefault();p.click();}
};
function confirmBox(msg,yes){ask(msg,{title:"Please confirm"}).then(v=>{if(v)yes();});}
const ord=n=>{const v=n%100;return n+(v>=11&&v<=13?"th":({1:"st",2:"nd",3:"rd"}[n%10]||"th"));};
function fmtLong(iso){const m=/^(\d{4})-(\d{2})-(\d{2})/.exec(iso||"");if(!m)return"";const mon=new Date(Date.UTC(+m[1],+m[2]-1,+m[3])).toLocaleString("en-GB",{month:"long",timeZone:"UTC"});return `${ord(+m[3])} ${mon}, ${m[1]}`;}
const todayLong=()=>{const d=new Date();return `${ord(d.getDate())} ${d.toLocaleString("en-GB",{month:"long"})}, ${d.getFullYear()}`;};

const paint=el=>{if(el.dataset.src){el.style.backgroundImage=`url("${el.dataset.src}")`;delete el.dataset.src;}};
/* ---------- landing slideshow: zoom in for N seconds, then zoom out while the next picture fades in ---------- */
const Slides=(()=>{
  let timer=null,i=-1,els=[],chips=[],built=false;
  function build(){
    if(built)return;built=true;const box=$("slides");
    CONFIG.SLIDES.forEach(s=>{const d=document.createElement("div");d.className="sl";d.dataset.src=s.src;box.appendChild(d);els.push(d);});
    if($("chips")){$("chips").innerHTML=CONFIG.SLIDES.map(s=>`<span>${esc(s.label)}</span>`).join("");chips=[...$("chips").children];}
  }
  function step(){
    const prev=els[i];i=(i+1)%els.length;const next=els[i];
    if(prev&&prev!==next)prev.classList.remove("zin","on");         // previous picture zooms out and fades away
    paint(next);next.classList.add("on");
    requestAnimationFrame(()=>requestAnimationFrame(()=>next.classList.add("zin")));   // next picture starts zooming in
    chips.forEach((c,k)=>c.classList.toggle("act",k===i));
    timer=setTimeout(step,(CONFIG.SLIDE_SECONDS||5)*1000);
  }
  return{
    start(){return;},
    stop(){clearTimeout(timer);timer=null;}
  };
})();

/* Shared image slideshow for the splash and staff authentication screens */
const AuthSlides=(()=>{
  const timers=new Map();
  function build(id){
    const box=$(id);if(!box||box.dataset.ready)return;
    box.dataset.ready="1";
    CONFIG.SLIDES.forEach(s=>{
      const el=document.createElement("div");
      el.className="sl";
      el.dataset.src=s.src;
      box.appendChild(el);
    });
  }
  function start(id){
    return;
    build(id);
    if(timers.has(id))return;
    const els=[...$(id).querySelectorAll(".sl")];if(!els.length)return;
    let i=-1;
    const step=()=>{
      if(i>=0)els[i].classList.remove("on","zin");
      i=(i+1)%els.length;
      paint(els[i]);els[i].classList.add("on");
      requestAnimationFrame(()=>requestAnimationFrame(()=>els[i].classList.add("zin")));
      const timer=timers.get(id);
      if(timer)clearTimeout(timer);
    };
    step();
    const schedule=()=>{timers.set(id,setTimeout(()=>{step();schedule();},(CONFIG.SLIDE_SECONDS||5)*1000));};
    schedule();
  }
  function stop(id){const t=timers.get(id);if(t){clearTimeout(t);timers.delete(id);}}
  return{start,stop};
})();

/* ---------- boot ---------- */
$("sProg").innerHTML=["All Programs",...P].map(p=>`<option>${p}</option>`).join("");
$("yr").textContent=new Date().getFullYear();
function boot(){
  checkFirst();
  $("splash").style.opacity=0;
  setTimeout(()=>$("splash").classList.add("hidden"),500);
  const q=new URLSearchParams(location.search);
  if(q.get("v")){view("v-landing");showVerification(q.get("d"),q.get("v"));}
  else S?enterApp():view("v-landing");
  roleChange();
}
setTimeout(()=>boot(),5000);

/* ---------- landing / login ---------- */
function openAuth(page,role="Main Admin"){
  $("lRole").value=role;roleChange();showAuthPage(page);
  if(innerWidth>700){
    document.getElementById("v-login").classList.remove("hidden");
  }else{
    view("v-login");
  }
}
function closeAuth(){document.getElementById("v-login").classList.add("hidden");}
function goLogin(role){openAuth("login",role);}
$("lpStaff").onclick=()=>goLogin("Main Admin");
$("lpStudentPortal").onclick=()=>goLogin("Student");
$("lpLogin").onclick=()=>{openAuth("register");regMode();};
if($("authClose"))$("authClose").onclick=closeAuth;
if($("authBack"))$("authBack").onclick=()=>view("v-landing");
if($("loginClose"))$("loginClose").onclick=()=>view("v-landing");
async function loadYearOptions(){
  const sel=$("sYear");
  try{const y=await api("yearList");sel.innerHTML=y.length?y.map(v=>`<option>${esc(v)}</option>`).join(""):`<option value="">No year available yet</option>`;yearsLoaded=y.length>0;}
  catch(x){sel.innerHTML=`<option value="">Could not load years</option>`;}
}
function roleChange(){
  const role=$("lRole").value,st=role==="Student";
  $("lStaff").classList.toggle("hidden",st);$("lStud").classList.toggle("hidden",!st);
  $("lRoleBox").classList.toggle("hidden",st);
  $("regLink").classList.toggle("hidden",st);$("lErr").textContent="";
  $("lTitle").textContent=st?"Student Portal":"Log In";
  $("lSub").textContent=st?"Enter your Student ID and year to view your grades and documents.":"Sign in to continue";
  $("lBtn").textContent=st?"Open My Dashboard":"Login";
  $("lBtn").className=st?"btn gold":"btn";
  $("authWelcomeTitle").textContent=st?"Student Portal":"Welcome Back!";
  $("authWelcomeText").textContent=st?"View your grades, overall result and available certificates.":"Sign in to continue to the Computer Training Program.";
  if(st&&!yearsLoaded)loadYearOptions();
}
$("lRole").onchange=roleChange;
$("sYear").addEventListener("focus",()=>{if(!yearsLoaded)loadYearOptions();});
$("sId").addEventListener("input",()=>{const digits=$("sId").value.replace(/^CS/i,"").replace(/\D/g,"");$("sId").value="CS"+digits;});
$("sId").addEventListener("keydown",e=>{if($("sId").selectionStart<2&&(e.key==="Backspace"||e.key==="Delete"))e.preventDefault();});
function showAuthPage(page){
  const signingUp=page==="register";
  const studentLogin=!signingUp&&$("lRole").value==="Student";
  $("regForm").classList.toggle("hidden",!signingUp);
  $("loginForm").classList.toggle("hidden",signingUp);
  $("authWelcomeTitle").textContent=signingUp?"Join Our Community":studentLogin?"Student Portal":"Welcome Back!";
  $("authWelcomeText").textContent=signingUp?"Create an account to begin your learning journey.":studentLogin?"View your grades, overall result and available certificates.":"Sign in to continue to the Computer Training Program.";
}
if($("launchLogin"))$("launchLogin").onclick=e=>{e.preventDefault();showAuthPage("login");};
if($("goReg"))$("goReg").onclick=e=>{e.preventDefault();showAuthPage("register");regMode();};
async function checkFirst(){try{isFirst=await api("firstRun");}catch(x){isFirst=false;}if(!$("regForm").classList.contains("hidden"))regMode();roleChange();}
function regMode(){
  $("rTitle").textContent="Create an account";
  $("rSub").textContent=isFirst?"No Main Admin account exists. Your account will become the Main Admin.":"Admin and Tutor registrations require approval.";
  $("rRoleBox").classList.toggle("hidden",isFirst);$("rBtn").textContent=isFirst?"Create Main Admin Account":"Register";
}
if($("registerClose"))$("registerClose").onclick=()=>view("v-login");
if($("regLogin"))$("regLogin").onclick=e=>{e.preventDefault();view("v-login");roleChange();};
$("loginForm").onsubmit=async e=>{
  e.preventDefault();$("lErr").textContent="";const role=$("lRole").value;
  await busy($("lBtn"),async()=>{try{
    if(role==="Student"){
      const id=$("sId").value.trim(),year=$("sYear").value;
      if(!id) throw new Error("Enter your Student ID.");
      if(!year) throw new Error("Please select the year.");
      const st=await api("studentResult",{id,year});showStudent(st,$("sProg").value);
    }else{
      if(!$("lUser").value.trim()||!$("lPass").value) throw new Error("Enter your username and password.");
      S=await api("login",{role,username:$("lUser").value.trim(),password:$("lPass").value});
      sessionStorage.setItem("ahs",JSON.stringify(S));$("lPass").value="";enterApp();
    }}catch(x){fail("lErr",x);}});
};
$("regForm").onsubmit=async e=>{
  e.preventDefault();$("rMsg").className="err";$("rMsg").textContent="";
  await busy($("rBtn"),async()=>{try{
    const m=await api("register",{fullName:$("rName").value,username:$("rUser").value,password:$("rPass").value,role:$("rRole").value});
    $("rMsg").className="err";$("rMsg").style.color="var(--ok)";$("rMsg").textContent=m;$("regForm").reset();dialog({type:"success",message:m});
    if(isFirst){isFirst=false;regMode();roleChange();}
  }catch(x){$("rMsg").style.color="";fail("rMsg",x);}});
};

/* ---------- student view ---------- */
function showStudent(st,prog){
  const yr=st.cert||st.yearInfo||{year:st.year},ok=!!st.cert,n=st.scores.filter(x=>x!==null).length,incomplete=isIncomplete(st);
  const icons=["🪟","📄","📊","🗄️","📽️","📰","🌐"];
  const indexes=prog==="All Programs"?P.map((_,i)=>i):[P.indexOf(prog)].filter(i=>i>=0);
  const cards=indexes.map(i=>{
    const score=st.scores[i],reference=hadReference(st,i);
    return `<article class="student-course-card${score===null?" is-pending":""}">
      <div class="student-course-heading"><span class="student-course-icon" aria-hidden="true">${icons[i]}</span><b>${esc(P[i])}</b></div>
      <div class="student-course-score${score!==null&&score<PASS_MARK?" score-fail":""}">${score===null?"—":esc(score)}</div>
      <div class="student-course-status">${score===null?`<span class="course-pending">Not graded yet</span>`:badge(interp(score))}${reference?`<small>Reference exam included</small>`:""}</div>
    </article>`;
  }).join("");
  const failed=failedPrograms(st);
  const why=failed.length?`Below the pass mark in ${esc(failed.join(", "))}. Speak to the school office about a reference exam.`:n===7?`Your final grade is below the pass mark for ${esc(st.year)}.`:`Available after all seven programs are graded.`;
  let h=`<div class="student-dashboard">
    <section class="student-profile-card">
      <div class="student-profile-picture"><img id="studentDashboardAvatar" src="${esc(st.picture||CONFIG.LOGO)}" alt="${esc(st.name)}"><label class="profile-photo-upload" for="studentProfilePic">📷 Change photo</label><input id="studentProfilePic" type="file" accept="image/*"></div>
      <div class="student-profile-copy"><span class="student-eyebrow">YOUR PROFILE</span><h1>Hi, ${esc(st.name)}</h1><p>Here are your grades, results and certificates for this academic year.</p></div>
      <div class="student-progress-card"><div><span>Programs graded</span><b>${n} / 7</b></div><div class="student-progress-track"><i style="width:${Math.round(n/7*100)}%"></i></div></div>
      <div class="student-profile-meta"><div><small>STUDENT ID</small><b>${esc(st.id)}</b></div><div><small>ACADEMIC YEAR</small><b>${esc(st.year)}</b></div><div><small>PROGRAM</small><b>Computer Training</b></div></div>
    </section>
    <div class="student-dashboard-grid">
      <div class="student-dashboard-main">
        <section class="student-dashboard-card student-assignments">
          <div class="student-section-heading"><div><span class="student-eyebrow">YOUR ASSIGNMENTS</span><h2>${prog==="All Programs"?"Program Results":esc(prog)}</h2><p>Review your recorded grades and interpretation.</p></div><span class="student-count-chip">${n} of 7 graded</span></div>
          <div class="student-course-grid">${cards||`<p class="muted">No program results are available.</p>`}</div>
        </section>
      </div>
      <aside class="student-dashboard-side">
        <section class="student-dashboard-card student-overall-card">
          <div class="student-section-heading"><div><span class="student-eyebrow">ACADEMIC SUMMARY</span><h2>Overall Result</h2></div><span class="student-summary-icon" aria-hidden="true">🎯</span></div>
          <div class="student-final-grade"><b>${esc(incomplete?"INCOMPLETE":st.final)}</b>${badge(incomplete?"Incomplete Grade":st.finalInterp)}</div>
          <p>Final grade is calculated from all seven program scores.</p>
        </section>
        <section class="student-dashboard-card student-documents">
          <div class="student-section-heading"><div><span class="student-eyebrow">YOUR DOCUMENTS</span><h2>${ok?"Certificate ready":"Certificate status"}</h2></div><span class="student-summary-icon" aria-hidden="true">${ok?"🎓":"📘"}</span></div>
          <p>${ok?`Congratulations! Your certificate for ${esc(st.year)} is ready.`:why}</p>
          <div class="student-document-actions">${ok?`<button class="btn" id="stCert"><span aria-hidden="true">🎓</span> View Certificate</button>`:""}<button class="btn ghost" id="stStmt"><span aria-hidden="true">📄</span> Statement of Result</button></div>
        </section>
        ${st.bestAward?`<section class="student-dashboard-card student-award-card"><span class="student-eyebrow">SPECIAL RECOGNITION</span><h2>🏆 Outstanding Performance</h2><p>You ranked ${esc(st.bestAward.position)} among this year's eligible students.</p><button class="btn gold" id="stBest"><span aria-hidden="true">🏆</span> View Award Certificate</button></section>`:""}
      </aside>
    </div>
  </div>`;
  $("stBody").innerHTML=h;
  if($("stCert"))$("stCert").onclick=()=>openDoc(st,yr,"cert");
  if($("stBest"))$("stBest").onclick=()=>openDoc(st,yr,"award");
  $("stStmt").onclick=()=>openDoc(st,yr,"stmt");
  if($("studentProfilePic")){
    $("studentProfilePic").onchange=async e=>{
      const file=e.target.files&&e.target.files[0];if(!file)return;
      try{
        const picture=await resizeProfileImage(file);
        const updated=await api("studentProfileUpdate",{id:st.id,year:st.year,picture});
        st.picture=updated.picture;
        $("studentDashboardAvatar").src=updated.picture||CONFIG.LOGO;
        toast("Profile picture updated.");
      }catch(x){dialog({type:"error",message:x.message});}
    };
  }
  view("v-student");
}
$("stBack").onclick=()=>{$("sId").value="";view("v-login");};


function setupPasswordToggles(root=document){
  root.querySelectorAll("[data-toggle-password]").forEach(button=>{
    button.onclick=()=>{
      const input=$(button.dataset.togglePassword);
      if(!input)return;
      input.type=input.type==="password"?"text":"password";
      button.textContent=input.type==="password"?"👁":"🙈";
      button.setAttribute("aria-label",input.type==="password"?"Show password":"Hide password");
    };
  });
}
setupPasswordToggles();

/* ---------- app shell ---------- */
function enterApp(){
  $("uName").textContent=S.name;$("uRole").textContent=S.role;
  const avatar=S.picture||"assets/images/school-logo.png";
  ["uAvatar","topAvatar","pageAvatar"].forEach(id=>{$(id).src=avatar;});
  $("topUserName").textContent=S.name;$("pageUserName").textContent=S.name;$("pageUserRole").textContent=S.role;
  $("navAdmin").classList.toggle("hidden",S.role!=="Main Admin");
  const canReports=S.role==="Main Admin";
  $("navReports").classList.toggle("hidden",!canReports);
  document.querySelectorAll("#tabbar .admin-only").forEach(b=>b.classList.toggle("hidden",!canReports));
  $("welcome").textContent=`Welcome, ${S.name}, to Adventist Health System SL!`;
  $("qaAdmin").classList.toggle("hidden",S.role!=="Main Admin");$("today").textContent=new Date().toLocaleDateString("en-GB",{weekday:"long",day:"numeric",month:"long",year:"numeric"});view("v-app");
  nav("home");
}
/* one request brings everything the app needs, so screens open instantly afterwards */
let booting=null;
function refreshAll(){
  if(booting)return booting;
  const who=S&&S.token;
  return booting=guard(()=>api("bootstrap")).then(d=>{
    if(!d||!S||S.token!==who)return;
    S={...S,...d.me};sessionStorage.setItem("ahs",JSON.stringify(S));
    gradingOpen=d.open;YR=d.years;students=d.students;studentsAt=Date.now();
    fillYearFilter();pickYear();renderPortal();showStats(d.stats);setPending(d.pending);
    if(page==="results")renderStudents();
  }).finally(()=>{booting=null;});
}
function nav(p){
  page=p;["home","results","admin","reports","profile"].forEach(x=>$("p-"+x).classList.toggle("hidden",x!==p));
  document.querySelectorAll("#sidebar nav a[data-p],#tabbar button[data-p]").forEach(a=>a.classList.toggle("active",a.dataset.p===p));
  window.scrollTo(0,0);
  closeMenu();
  if(p==="home"&&Date.now()-studentsAt>60000)refreshAll();if(p==="results")loadStudents();if(p==="admin"){loadStats();loadYears().then(()=>loadAwardManagement());loadUsers();loadGradingStatus();loadPending();}
  if(p==="reports")loadReports();
  if(p==="profile")renderProfile();
  applyPendingAppUpdate();
}
document.querySelectorAll("#sidebar nav a[data-p]").forEach(a=>a.onclick=()=>nav(a.dataset.p));
document.querySelectorAll("[data-go]").forEach(b=>b.onclick=()=>nav(b.dataset.go));
function closeMenu(){$("sidebar").classList.remove("open");$("overlay").classList.remove("show");}
$("menuBtn").onclick=()=>{$("sidebar").classList.toggle("open");$("overlay").classList.toggle("show");};
$("overlay").onclick=closeMenu;
function doLogout(){if(S&&S.token){const t=S.token;fetch(CONFIG.API_URL,{method:"POST",body:JSON.stringify({action:"logout",token:t}),keepalive:true}).catch(()=>{});}S=null;YR=[];yfInit=false;students=[];studentsAt=0;awardData=null;$("stuTbl").tBodies[0].innerHTML="";$("search").value="";sessionStorage.removeItem("ahs");$("lUser").value="";closeModal();$("certModal").classList.add("hidden");closeMenu();view("v-landing");}
$("logout").onclick=()=>ask("Are you sure you want to log out?",{title:"Log out",yes:"Log out",danger:false}).then(v=>{if(v)doLogout();});
$("profileBtn").onclick=()=>openProfile();
$("topProfileBtn").onclick=()=>openProfile();
$("pageProfileBtn").onclick=()=>openProfile();
async function openProfile(){
  nav("profile");
}
function renderProfile(){
  const initial={name:S.name||"",username:S.username||"",role:S.role||"Staff",picture:S.picture||"assets/images/school-logo.png"};
  const fallbackPicture="assets/images/school-logo.png";
  let picture=initial.picture,customPicture=picture!==fallbackPicture;
  $("p-profile").innerHTML=`<div class="profile-dashboard">
    <header class="profile-dashboard-head"><div><span class="profile-dashboard-eyebrow">ACCOUNT CENTER</span><h2>My Profile</h2><p>Manage your personal information, profile picture, and password.</p></div><button type="button" class="btn ghost" id="profileHome">← Back to dashboard</button></header>
    <div class="profile-dashboard-grid">
      <aside class="profile-dashboard-side">
        <section class="profile-dashboard-card profile-identity-card">
          <div class="profile-identity-banner"><div class="profile-dashboard-photo"><img id="profileDashboardAvatar" src="${esc(initial.picture)}" alt="${esc(initial.name)}"></div><span class="profile-role-chip">${esc(initial.role)}</span></div>
          <div class="profile-identity-copy"><h3 id="profileDashboardName">${esc(initial.name)}</h3><p>@<span id="profileDashboardUsername">${esc(initial.username)}</span></p><span class="profile-account-status"><i></i> Active account</span></div>
          <label class="profile-photo-upload" for="profilePic">📷 Change profile picture</label><input id="profilePic" type="file" accept="image/*">
        </section>
        <section class="profile-dashboard-card profile-account-card"><h3>Account overview</h3><div><small>FULL NAME</small><b id="profileOverviewName">${esc(initial.name)}</b></div><div><small>USERNAME</small><b id="profileOverviewUsername">${esc(initial.username)}</b></div><div><small>ACCOUNT ROLE</small><b>${esc(initial.role)}</b></div></section>
      </aside>
      <section class="profile-dashboard-card profile-settings-card">
        <div class="profile-settings-heading"><div><span class="profile-dashboard-eyebrow">PERSONAL SETTINGS</span><h3>Edit your profile</h3><p>Update your details or set a new password.</p></div><span class="profile-settings-icon" aria-hidden="true">⚙️</span></div>
        <div class="profile-fields-grid"><div><label for="profileName">Full name</label><input id="profileName" value="${esc(initial.name)}" autocomplete="name"></div><div><label for="profileUsername">Username</label><input id="profileUsername" value="${esc(initial.username)}" autocomplete="username"></div>
          <div class="profile-password-field"><label for="profileOldPassword">Current password</label><div class="password-field"><span class="field-icon">🔒</span><input id="profileOldPassword" type="password" autocomplete="current-password"><button type="button" class="password-toggle" data-toggle-password="profileOldPassword" aria-label="Show current password">👁</button></div><small>Required only when changing your password.</small></div>
          <div class="profile-password-field"><label for="profilePassword">New password</label><div class="password-field"><span class="field-icon">🔒</span><input id="profilePassword" type="password" minlength="6" autocomplete="new-password"><button type="button" class="password-toggle" data-toggle-password="profilePassword" aria-label="Show new password">👁</button></div><small>Use at least 6 characters.</small></div>
          <div class="profile-password-field profile-confirm-field"><label for="profilePasswordConfirm">Confirm new password</label><div class="password-field"><span class="field-icon">🔒</span><input id="profilePasswordConfirm" type="password" minlength="6" autocomplete="new-password"><button type="button" class="password-toggle" data-toggle-password="profilePasswordConfirm" aria-label="Show confirmation password">👁</button></div></div>
        </div><p id="profileErr" class="err"></p><div class="profile-settings-actions"><button type="button" class="btn ghost" id="profileCancel">Cancel</button><button type="button" class="btn" id="profileSave">Save Changes</button></div>
      </section>
    </div>
  </div>`;
  setupPasswordToggles($("p-profile"));
  $("profileHome").onclick=()=>nav("home");
  $("profileCancel").onclick=()=>nav("home");
  $("profileName").oninput=()=>{$("profileDashboardName").textContent=$("profileName").value;$("profileOverviewName").textContent=$("profileName").value;};
  $("profileUsername").oninput=()=>{$("profileDashboardUsername").textContent=$("profileUsername").value;$("profileOverviewUsername").textContent=$("profileUsername").value;};
  $("profilePic").onchange=async e=>{
    const file=e.target.files&&e.target.files[0];if(!file)return;
    try{picture=await resizeProfileImage(file);customPicture=true;$("profileDashboardAvatar").src=picture;}
    catch(x){fail("profileErr",x);}
  };
  $("profileSave").onclick=()=>busy($("profileSave"),async()=>{try{
    const password=$("profilePassword").value,confirm=$("profilePasswordConfirm").value;
    if(password&&password.length<6)throw new Error("New password must be at least 6 characters.");
    if(password&&password!==confirm)throw new Error("New password and confirmation do not match.");
    if(password&&!$("profileOldPassword").value)throw new Error("Enter your old password to change password.");
    const updated=await api("profile",{profileUpdate:true,name:$("profileName").value,username:$("profileUsername").value,oldPassword:$("profileOldPassword").value,password,confirmPassword:confirm,picture:customPicture?picture:undefined});
    S={...S,name:updated.name,username:updated.username,picture:updated.picture};sessionStorage.setItem("ahs",JSON.stringify(S));
    $("uName").textContent=updated.name;["uAvatar","topAvatar","pageAvatar"].forEach(id=>{$(id).src=updated.picture||fallbackPicture;});$("topUserName").textContent=updated.name;$("pageUserName").textContent=updated.name;$("welcome").textContent=`Welcome, ${updated.name}, to Adventist Health System SL!`;
    $("profileName").value=updated.name;$("profileUsername").value=updated.username;
    $("profileName").defaultValue=updated.name;$("profileUsername").defaultValue=updated.username;
    $("profileDashboardName").textContent=updated.name;$("profileOverviewName").textContent=updated.name;
    $("profileDashboardUsername").textContent=updated.username;$("profileOverviewUsername").textContent=updated.username;
    picture=updated.picture||fallbackPicture;customPicture=Boolean(updated.picture);$("profileDashboardAvatar").src=picture;
    $("profileOldPassword").value=$("profilePassword").value=$("profilePasswordConfirm").value="";$("profilePic").value="";
    applyPendingAppUpdate();
    toast("Profile updated.");
  }catch(x){fail("profileErr",x);}});
  guard(()=>api("profile")).then(p=>{
    if(!p||page!=="profile")return;
    if($("profileName").value===initial.name)$("profileName").value=p.name||initial.name;
    if($("profileUsername").value===initial.username)$("profileUsername").value=p.username||initial.username;
    $("profileName").defaultValue=$("profileName").value;$("profileUsername").defaultValue=$("profileUsername").value;
    if(!customPicture&&p.picture){picture=p.picture;customPicture=true;S={...S,name:p.name||S.name,username:p.username||S.username,picture:p.picture};$("profileDashboardAvatar").src=p.picture;}
    $("profileDashboardName").textContent=$("profileName").value;$("profileOverviewName").textContent=$("profileName").value;
    $("profileDashboardUsername").textContent=$("profileUsername").value;$("profileOverviewUsername").textContent=$("profileUsername").value;
    sessionStorage.setItem("ahs",JSON.stringify(S));
  });
}
function resizeProfileImage(file){
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>{
      const img=new Image();
      img.onload=()=>{
        const max=200,scale=Math.min(1,max/Math.max(img.width,img.height)),w=Math.round(img.width*scale),h=Math.round(img.height*scale);
        const canvas=document.createElement("canvas");canvas.width=w;canvas.height=h;canvas.getContext("2d").drawImage(img,0,0,w,h);
        resolve(canvas.toDataURL("image/jpeg",.7));
      };
      img.onerror=()=>reject(new Error("Could not read this image."));
      img.src=reader.result;
    };
    reader.onerror=()=>reject(new Error("Could not read this file."));
    reader.readAsDataURL(file);
  });
}
async function guard(fn){try{return await fn();}catch(x){toast(x.message,true,3500);if(/Session expired/.test(x.message))doLogout();}}

async function loadStats(){
  const s=await guard(()=>api("stats"));if(s)showStats(s);
}
function showStats(s){
  const c=[["Total Students",s.students,"🎓"],["Recorded Results",s.results,"📝"]];
  $("stats").innerHTML=c.map(x=>`<div class="stat"><i>${x[2]}</i><div><b>${x[1]}</b><span>${x[0]}</span></div></div>`).join("");
  if(S.role==="Main Admin"&&$("adminStats")){
    const ac=[["Total Students",s.students,"🎓"],["Recorded Results",s.results,"📝"],["Admin Accounts",s.admins,"🛡️"],["Tutor Accounts",s.tutors,"👩‍🏫"],["Pending Registrations",s.pending,"⏳"]];
    $("adminStats").innerHTML=ac.map(x=>`<div class="stat"><i>${x[2]}</i><div><b>${x[1]}</b><span>${x[0]}</span></div></div>`).join("");
  }
}

function renderPortal(){
  const b=$("gradingToggle");
  if(b){b.textContent=gradingOpen?"Close Grading Portal":"Open Grading Portal";b.className=gradingOpen?"btn red":"btn ok";}
  const p=$("portalStatus");
  if(p){p.textContent=gradingOpen?"● Portal is OPEN":"● Portal is CLOSED";p.className="status-pill "+(gradingOpen?"open":"closed");}
}
async function loadGradingStatus(){
  const s=await guard(()=>api("gradingStatus"));if(!s)return;gradingOpen=s.open;renderPortal();
  if(page==="results")renderStudents();
}
$("gradingToggle").onclick=async()=>{
  const closing=gradingOpen;
  const ok=await ask(closing?"Close the grading portal? Staff will not be able to add, edit or delete grades until you open it again.":"Open the grading portal? Staff with the Enter Grades responsibility will be able to add and edit grades.",{title:closing?"Close Grading Portal":"Open Grading Portal",yes:closing?"Close Portal":"Open Portal",danger:closing});
  if(!ok)return;
  const b=$("gradingToggle");b.disabled=true;b.textContent="Please wait…";
  try{await api("setGradingStatus",{open:!closing});gradingOpen=!closing;toast(closing?"Grading portal closed.":"Grading portal opened.");if(page==="results")renderStudents();}
  catch(x){dialog({type:"error",message:x.message});}
  finally{b.disabled=false;renderPortal();}
};

function printArea(html,orientation="landscape"){
  let box=$("printArea");
  if(!box){box=document.createElement("div");box.id="printArea";document.body.appendChild(box);}
  box.innerHTML=html;$("pageStyle").textContent=`@page{size:A4 ${orientation};margin:12mm}`;
  document.body.classList.add("area-printing");
  const clean=()=>{document.body.classList.remove("area-printing");removeEventListener("afterprint",clean);};
  addEventListener("afterprint",clean);
  const imgs=[...box.querySelectorAll("img")].map(i=>i.decode().catch(()=>{}));
  Promise.all(imgs).then(()=>window.print());
}
async function printProgramList(short,year){
  if(!students.length){const d=await guard(()=>api("students"));if(d)students=d;}
  const k=SH.indexOf(short),all=!year||year==="All Years";
  const list=students.filter(s=>(all||s.year===year)&&s.scores[k]!==null).sort((a,b)=>b.scores[k]-a.scores[k]||a.name.localeCompare(b.name));
  const pass=list.filter(x=>x.scores[k]>=PASS_MARK).length,pct=list.length?Math.round(pass/list.length*100):0;
  printArea(`<div class="report-head"><img src="${esc(CONFIG.LOGO)}" alt=""><div><h2>${esc(CONFIG.SCHOOL)}</h2><p>${esc(CONFIG.HOSPITAL)} · ${esc(CONFIG.PROGRAM)}</p><h3>${esc(short)} Student List — ${esc(year||"All Years")}</h3></div></div><p><b>Recorded:</b> ${list.length} · <b>Passed:</b> ${pass} · <b>Pass rate:</b> ${pct}%</p><table class="tbl"><thead><tr><th>No.</th><th>Student ID</th><th>Student Name</th><th>Score</th><th>Result</th></tr></thead><tbody>${list.map((s,i)=>`<tr><td>${i+1}</td><td>${esc(s.id)}</td><td>${esc(s.name)}</td><td class="${hadReference(s,k)?"reference-score":s.scores[k]<PASS_MARK?"score-fail":""}">${esc(s.scores[k])}</td><td>${interp(s.scores[k])}</td></tr>`).join("")}</tbody></table>`);
}

function performanceList(){
  const year=$("yearFilter").value;
  return students.filter(s=>!year||s.year===year).sort((a,b)=>Number(b.final==="Incomplete"?-1:b.final)-Number(a.final==="Incomplete"?-1:a.final)||a.name.localeCompare(b.name));
}
function buildPerformanceReport(){
  const year=$("yearFilter").value||"All Years";
  const list=performanceList();
  const completed=list.filter(s=>!isIncomplete(s)).length;
  const eligible=list.filter(s=>isEligible(s)).length;
  $("performanceReport").innerHTML=`<div class="report-head"><img src="${CONFIG.LOGO}" alt=""><div><h2>${esc(CONFIG.SCHOOL)}</h2><p>${esc(CONFIG.HOSPITAL)} · ${esc(CONFIG.PROGRAM)}</p><h3>STUDENT PERFORMANCE REPORT — ${esc(year)}</h3></div></div><div class="academic-report-rule"></div><div class="report-summary"><div><small>Students Listed</small><b>${list.length}</b></div><div><small>Completed Records</small><b>${completed}</b></div><div><small>Certificate Eligible</small><b>${eligible}</b></div><div class="accent"><small>Academic Year</small><b>${esc(year)}</b></div></div><div class="tablewrap"><table class="tbl performance-table"><thead><tr><th>No.</th><th>Student Name</th><th>Student ID</th>${SH.map(s=>`<th>${s}</th>`).join("")}<th>Average</th><th>Remark</th></tr></thead><tbody>${list.map((s,i)=>`<tr><td>${i+1}</td><td>${esc(s.name)}</td><td>${esc(s.id)}</td>${s.scores.map((v,j)=>`<td class="c ${hadReference(s,j)?"reference-score":v!==null&&v<PASS_MARK?"score-fail":""}" ${hadReference(s,j)?'title="Passed after reference exam"':""}>${v===null?"—":staffScoreCell(s,j,v)}</td>`).join("")}<td class="c"><b>${esc(isIncomplete(s)?"INCOMPLETE":s.final)}</b></td><td>${badge(isIncomplete(s)?"Incomplete Grade":s.finalInterp)}</td></tr>`).join("")||`<tr><td colspan="13" class="center muted">No student results</td></tr>`}</tbody></table></div><div class="report-description" style="margin-top:12px"><p>This performance report covers the selected academic year. Red reference fields indicate a passing final module score calculated from the original grade and the completed reference exam. ${eligible} of ${list.length} listed students are currently certificate eligible.</p></div>`;
}
async function snapshotPerformance(){
  await need("html2canvas");
  buildPerformanceReport();
  await document.fonts?.ready;
  const el=$("performanceReport"),area=el.scrollWidth*el.scrollHeight;
  return html2canvas(el,{scale:Math.min(2,Math.sqrt(12e6/area)),backgroundColor:"#ffffff",useCORS:true,width:el.scrollWidth,height:el.scrollHeight});
}
const perfName=ext=>`AHS_Performance_${$("yearFilter").value||"All_Years"}.${ext}`;
$("performanceImg").onclick=()=>busy($("performanceImg"),async()=>{try{const c=await snapshotPerformance();await saveFile(await canvasBlob(c),perfName("png"));}catch(x){toast("Could not create image: "+x.message,true);}});
$("performancePdf").onclick=()=>busy($("performancePdf"),async()=>{try{
  await need("pdf");
  const list=performanceList(),year=$("yearFilter").value||"All Years";
  const d=new jspdf.jsPDF({unit:"mm",format:"a4",orientation:"landscape"});
  d.setFontSize(15);d.setFont("helvetica","bold");d.setTextColor(11,42,91);d.text(CONFIG.SCHOOL,148.5,13,{align:"center"});
  d.setFontSize(10);d.text(`${CONFIG.HOSPITAL} · ${CONFIG.PROGRAM}`,148.5,19,{align:"center"});
  d.text(`STUDENT PERFORMANCE REPORT — ${year}   |   Students: ${list.length}   |   Certificate eligible: ${list.filter(isEligible).length}`,148.5,25,{align:"center"});
  d.autoTable({startY:30,margin:{left:8,right:8},theme:"grid",styles:{fontSize:8,cellPadding:1.8},headStyles:{fillColor:[11,42,91]},
    head:[["No.","Student Name","Student ID",...SH,"Average","Remark"]],
    body:list.map((s,i)=>[i+1,s.name,s.id,...s.scores.map(v=>v===null?"-":v),isIncomplete(s)?"INCOMPLETE":s.final,isIncomplete(s)?"Incomplete":s.finalInterp]),
    didParseCell:h=>{if(h.section!=="body"||h.column.index<3||h.column.index>9)return;const s=list[h.row.index],i=h.column.index-3;
      if(hadReference(s,i)){h.cell.styles.fillColor=[185,28,28];h.cell.styles.textColor=255;}
      else if(s.scores[i]!==null&&s.scores[i]<PASS_MARK){h.cell.styles.textColor=[185,28,28];h.cell.styles.fontStyle="bold";}},
    didDrawPage:()=>{d.setFontSize(8);d.text("Page "+d.internal.getNumberOfPages(),289,205,{align:"right"});}});
  await saveFile(d.output("blob"),perfName("pdf"));
}catch(x){toast("Could not create PDF: "+x.message,true);}});
$("exportCsv").onclick=()=>{
  const list=performanceList();
  if(!list.length)return toast("No results to export.",true);
  const cell=v=>`"${String(v??"").replace(/^[=+\-@]/,"'$&").replace(/"/g,'""')}"`;
  const rows=[["Student ID","Student Name","Year",...P,"Average","Remark"],...list.map(s=>[s.id,s.name,s.year,...s.scores,isIncomplete(s)?"INCOMPLETE":s.final,isIncomplete(s)?"Incomplete Grade":s.finalInterp])];
  saveFile(new Blob(["\ufeff"+rows.map(r=>r.map(cell).join(",")).join("\r\n")],{type:"text/csv"}),perfName("csv"));
};

/* ---------- results table ---------- */
$("stuTbl").tHead.innerHTML=`<tr><th>No.</th><th>Student ID</th><th>Name</th>${SH.map(s=>`<th class="c">${s}</th>`).join("")}<th class="c">Average</th><th>Remark</th><th>Actions</th></tr>`;
function fillYearFilter(){
  const sel=$("yearFilter"),old=sel.value;
  sel.innerHTML=`<option value="">All Years</option>`+YR.map(y=>`<option>${esc(y.year)}</option>`).join("");
  sel.value=[...sel.options].some(o=>o.value===old)?old:"";
}
function pickYear(){
  if(yfInit||!YR.length)return;
  const current=String(new Date().getFullYear());
  $("yearFilter").value=(YR.find(y=>y.year===current)||YR[0]).year;
  yfInit=true;
}
async function loadStudents(){
  if(students.length||studentsAt){pickYear();renderStudents();}
  else $("stuTbl").tBodies[0].innerHTML=`<tr><td colspan="13" class="center muted">Loading results…</td></tr>`;
  if(Date.now()-studentsAt<30000)return;
  if(booting)return booting;
  const [y,d]=await Promise.all([guard(()=>api("yearsFull")),guard(()=>api("students"))]);
  if(y){YR=y;fillYearFilter();}
  if(d){students=d;studentsAt=Date.now();pickYear();renderStudents();}
}
function renderStudents(){
  const q=$("search").value.trim().toLowerCase(),yf=$("yearFilter").value;
  const base=students.filter(s=>!yf||s.year===yf);let list=base.slice(),exact=null;
  const complete=base.filter(s=>!isIncomplete(s));
  const kpis=[
    ["Student records",base.length,"👥",""],
    ["Fully graded",complete.length,"✓","good"],
    ["Incomplete",base.length-complete.length,"…","attention"],
    ["Distinction",complete.filter(s=>s.finalInterp==="Distinction").length,"★",""],
    ["Credit",complete.filter(s=>s.finalInterp==="Credit").length,"◆",""],
    ["Pass",complete.filter(s=>s.finalInterp==="Pass").length,"✓","good"]
  ];
  $("resultsYearLabel").textContent=yf||"All years";
  $("resultsKpis").innerHTML=kpis.map(([label,value,icon,style])=>`<article class="result-kpi ${style}"><div>${label}</div><strong>${value}</strong><span>${icon}</span></article>`).join("");
  if(q){
    exact=base.find(s=>s.id.toLowerCase()===q||s.name.toLowerCase()===q)||null;
    const m=s=>s===exact||s.name.toLowerCase().includes(q)||s.id.toLowerCase().includes(q);
    list=[...list.filter(m),...list.filter(s=>!m(s))];
  }
  const can=S.role==="Main Admin"||((S.responsibilities||[]).includes("Enter Grades")&&gradingOpen);
  const canDelete=S.role==="Main Admin"||(S.role!=="Tutor"&&(S.responsibilities||[]).includes("Enter Grades")&&gradingOpen);
  $("stuTbl").tBodies[0].innerHTML=list.map((s,k)=>{
    const key=`${esc(s.id)}|${esc(s.year)}`;
    const matched=q&&(s.name.toLowerCase().includes(q)||s.id.toLowerCase().includes(q));
    const exactMatch=exact===s;
    const rowClass=exactMatch?"search-exact search-flash-green":matched?"search-match":"";
    return `<tr class="${rowClass}" ${exactMatch?'aria-label="Exact search match"':""}><td>${k+1}</td><td>${esc(s.id)}</td><td>${esc(s.name)}</td>${s.scores.map((x,i)=>`<td class="c ${hadReference(s,i)?"reference-score":x!==null&&x<PASS_MARK?"score-fail":""}" ${hadReference(s,i)?'title="Passed after reference exam"':""}>${x===null?"—":staffScoreCell(s,i,x)}</td>`).join("")}<td class="c"><b>${esc(isIncomplete(s)?"INCOMPLETE":s.final)}</b></td><td>${badge(isIncomplete(s)?"Incomplete Grade":s.finalInterp)}</td>
    <td><button class="ico" title="Statement of Result" data-a="v" data-k="${key}">👁️</button>${isEligible(s)?`<button class="ico" title="Certificate" data-a="c" data-k="${key}">🎓</button>`:""}${s.bestAward?`<button class="ico" title="${esc(s.bestAward.position)} outstanding-performance certificate" data-a="b" data-k="${key}">🏆</button>`:""}${can?`<button class="ico" title="Edit" data-a="e" data-k="${key}">✏️</button>`:""}${canDelete?`<button class="ico" title="Delete" data-a="d" data-k="${key}">🗑️</button>`:""}</td></tr>`;
  }).join("")||`<tr><td colspan="13" class="center muted" style="padding:24px">No student records found.</td></tr>`;
  if(q){
    requestAnimationFrame(()=>{
      const matchRow=$("stuTbl").tBodies[0].querySelector(".search-exact")||$("stuTbl").tBodies[0].querySelector(".search-match");
      if(matchRow)matchRow.scrollIntoView({block:"center",behavior:"smooth"});
    });
  }
}
let searchTimer;$("search").oninput=()=>{clearTimeout(searchTimer);searchTimer=setTimeout(renderStudents,180);};$("yearFilter").onchange=renderStudents;
const yrRec=y=>YR.find(o=>o.year===y)||{year:y};
$("stuTbl").onclick=e=>{const b=e.target.closest("button");if(!b)return;const k=b.dataset.k,p=k.lastIndexOf("|"),id=k.slice(0,p),year=k.slice(p+1),s=students.find(x=>x.id===id&&x.year===year);if(!s)return;
  if(b.dataset.a==="v")openDoc(s,yrRec(s.year),"stmt");
  if(b.dataset.a==="c")openDoc(s,yrRec(s.year),"cert");
  if(b.dataset.a==="b")openDoc(s,yrRec(s.year),"award");
  if(b.dataset.a==="e")gradeForm(s);
  if(b.dataset.a==="d")confirmBox(`Move all ${s.year} results for ${s.name} (${s.id}) to the recycle bin?`,()=>guard(async()=>{await api("deleteStudent",{id:s.id,year:s.year});toast("Moved to the recycle bin. The Main Admin can restore it for 30 days.");loadStudents();}));};
$("addBtn").onclick=()=>{if(S.role!=="Main Admin"&&(!gradingOpen||(S.responsibilities||[]).includes("Enter Grades")===false))return toast("Grade entry is closed or you are not assigned to enter grades.",true);gradeForm(null);};

function gradeForm(s){
  const edit=!!s;
  if(!YR.length)return toast("No academic year found. The Main Admin must add a year first.",true,4000);
  if(S.role==="Main Admin")return gradeBatchForm(s);
  const y0=edit?s.year:($("yearFilter").value||YR[0].year);
  modal(`<h3>${edit?"Edit Grade":"Add Grade"}</h3>
  <label>Year</label><select id="gYear" ${edit?"disabled":""}>${YR.map(y=>`<option ${y.year===y0?"selected":""}>${esc(y.year)}</option>`).join("")}</select>
  <label>Student ID Number</label><input id="gId" value="${edit?esc(s.id):"CS"}" ${edit?"readonly":""} inputmode="numeric" autocomplete="off">
  <label>Student Name</label><input id="gName" value="${edit?esc(s.name):""}">
  <label>Program</label><select id="gProg">${P.map(p=>`<option>${p}</option>`).join("")}</select>
  <label>Score (0 – 100)</label><input id="gScore" type="text" maxlength="3" inputmode="numeric" pattern="[0-9]{1,3}">
  <label id="gRefLabel" class="hidden">Reference Exam Score (0 – 100)</label><input id="gRef" class="hidden" type="text" maxlength="3" inputmode="numeric" pattern="[0-9]{1,3}">
  <label>Description</label><input id="gDesc" readonly value="Incomplete Grade">
  <p class="err" id="gErr"></p>
  <div class="row"><button class="btn ghost" id="gClear">Clear</button><button class="btn ghost" id="gCancel">Cancel</button><button class="btn" id="gSave">Save</button></div>`);
  const cur_=()=>students.find(x=>x.id.toLowerCase()===$("gId").value.trim().toLowerCase()&&x.year===$("gYear").value);
  const desc=()=>{const v=$("gScore").value,ref=$("gRef").value;if(v===""){$("gDesc").value="Incomplete Grade";return;}const effective=v!==""&&Number(v)<PASS_MARK&&ref!==""?Math.round((Number(v)+Number(ref))/2*100)/100:Number(v);$("gDesc").value=interp(effective)+(effective!==Number(v)&&ref!==""?" — Final score after reference":"");};
  const loadScore=()=>{const c=cur_();const i=P.indexOf($("gProg").value);const v=c?(c.originalScores?c.originalScores[i]:c.scores[i]):null;const ref=c&&c.references?c.references[i]:null;$("gScore").value=v===null||v===undefined?"":v;$("gRef").value=ref===null||ref===undefined?"":ref;const needsReference=v!==null&&v!==""&&Number(v)<PASS_MARK;$("gRef").classList.toggle("hidden",!needsReference);$("gRefLabel").classList.toggle("hidden",!needsReference);desc();};
  const loadStudent=()=>{const c=cur_();if(c)$("gName").value=c.name;loadScore();};
  if(!edit){
    $("gId").oninput=()=>{const digits=$("gId").value.replace(/^CS/i,"").replace(/\D/g,"");$("gId").value="CS"+digits;};
    $("gId").onkeydown=e=>{if($("gId").selectionStart<2&&(e.key==="Backspace"||e.key==="Delete"))e.preventDefault();};
  }
  $("gScore").onkeydown=e=>{
    if(e.ctrlKey||e.metaKey||e.altKey||["Backspace","Delete","ArrowLeft","ArrowRight","Tab","Enter"].includes(e.key))return;
    if(!/^\d$/.test(e.key))e.preventDefault();
  };
  $("gScore").oninput=()=>{$("gScore").value=$("gScore").value.replace(/\D/g,"").slice(0,3);const needs=$("gScore").value!==""&&Number($("gScore").value)<PASS_MARK;$("gRef").classList.toggle("hidden",!needs);$("gRefLabel").classList.toggle("hidden",!needs);if(!needs)$("gRef").value="";desc();};
  $("gRef").onkeydown=e=>{
    if(e.ctrlKey||e.metaKey||e.altKey||["Backspace","Delete","ArrowLeft","ArrowRight","Tab","Enter"].includes(e.key))return;
    if(!/^\d$/.test(e.key))e.preventDefault();
  };
  $("gRef").oninput=()=>{$("gRef").value=$("gRef").value.replace(/\D/g,"").slice(0,3);desc();};
  $("gProg").onchange=loadScore;$("gId").onchange=loadStudent;$("gYear").onchange=loadStudent;
  if(edit)loadStudent();
  $("gClear").onclick=()=>{if(!edit){$("gId").value="CS";$("gName").value="";}$("gScore").value="";$("gRef").value="";$("gRef").classList.add("hidden");$("gRefLabel").classList.add("hidden");desc();$("gErr").textContent="";};
  $("gCancel").onclick=closeModal;
  $("gSave").onclick=()=>busy($("gSave"),async()=>{
    const d={id:$("gId").value.trim(),name:$("gName").value.trim(),year:$("gYear").value,program:$("gProg").value,score:$("gScore").value,reference:$("gRef").value,overwrite:edit};
    try{
      if(!edit&&!/^CS\d+$/.test(d.id))throw new Error("Student ID must start with CS and contain a number, for example CS100.");
      if(d.score!==""&&(!/^\d{1,3}$/.test(d.score)||Number(d.score)<0||Number(d.score)>100))throw new Error("Score must be a whole number between 0 and 100.");
      if(d.score!==""&&Number(d.score)<PASS_MARK&&d.reference!==""&&(!/^\d{1,3}$/.test(d.reference)||Number(d.reference)<0||Number(d.reference)>100))throw new Error("Reference exam score must be a whole number between 0 and 100.");
      let r=await api("saveGrade",d);
      if(r.nameMismatch){
        const go=await ask(`${d.id} is already registered as "${r.nameMismatch}". Rename to "${d.name}"? Choose "Keep name" to add the grade under the existing name.`,{title:"Different student name",yes:"Rename",no:"Keep name",danger:false});
        if(!go){d.name=r.nameMismatch;$("gName").value=d.name;}else d.rename=true;
        r=await api("saveGrade",d);
      }
      if(r.duplicate){
        const go=await ask("A grade for "+d.program+" already exists for this student in "+d.year+". Do you want to edit the existing grade?",{title:"Grade already exists",yes:"Edit it",no:"No",danger:false});
        if(!go)return;
        r=await api("saveGrade",{...d,overwrite:true});
      }
      closeModal();toast(r.pending?"Grade sent to the Main Admin for approval.":"Student grade saved successfully!");loadStudents();
    }catch(x){const g=$("gErr");if(g)g.textContent=x.message;dialog({type:"error",message:x.message});}
  });
}

function gradeBatchForm(s){
  const edit=!!s,y0=edit?s.year:($("yearFilter").value||YR[0].year);
  modal(`<h3>${edit?"Edit Student Grades":"Add Student Grades"}</h3>
  <p class="muted">Enter scores for any or all seven programs. Scores below ${PASS_MARK} reveal the reference exam field.</p>
  <div class="grade-form-meta">
    <div><label for="gId">Student ID</label><input id="gId" value="${edit?esc(s.id):"CS"}" ${edit?"readonly":""} inputmode="numeric" autocomplete="off"></div>
    <div><label for="gName">Student name</label><input id="gName" value="${edit?esc(s.name):""}" autocomplete="name"></div>
    <div><label for="gYear">Academic year</label><select id="gYear" ${edit?"disabled":""}>${YR.map(y=>`<option value="${esc(y.year)}" ${y.year===y0?"selected":""}>${esc(y.year)}</option>`).join("")}</select></div>
  </div>
  <div class="grade-entry-list" id="gradeEntryList">
    <div class="grade-entry-header"><span>Program</span><span>Score</span><span class="grade-header-reference">Reference exam</span><span>Grade</span></div>
    ${P.map((program,i)=>`<div class="grade-entry-row" data-index="${i}">
      <b>${esc(program)}</b>
      <label class="grade-entry-score"><span>Score</span><input id="gScore${i}" type="text" maxlength="3" inputmode="numeric" pattern="[0-9]{1,3}" aria-label="${esc(program)} score" placeholder="0–100"></label>
      <div class="grade-entry-reference"><label><span>Reference exam</span><input id="gRef${i}" class="hidden" type="text" maxlength="3" inputmode="numeric" pattern="[0-9]{1,3}" aria-label="${esc(program)} reference exam score" placeholder="0–100"></label><span class="reference-placeholder">—</span></div>
      <strong id="gDesc${i}">Not entered</strong>
    </div>`).join("")}
  </div>
  <p class="err" id="gBatchErr"></p>
  <div class="row"><button class="btn ghost" id="gBatchCancel">Cancel</button><button class="btn" id="gBatchSave">＋ Save Grades</button></div>`,`grade-batch-modal`);

  const studentForForm=()=>students.find(x=>x.id.toLowerCase()===$("gId").value.trim().toLowerCase()&&x.year===$("gYear").value);
  const updateRow=i=>{
    const row=document.querySelector(`.grade-entry-row[data-index="${i}"]`),score=$("gScore"+i),reference=$("gRef"+i);
    const needs=score.value!==""&&Number(score.value)<PASS_MARK;
    row.classList.toggle("is-reference-needed",needs);
    reference.classList.toggle("hidden",!needs);
    row.querySelector(".reference-placeholder").classList.toggle("hidden",needs);
    if(!needs)reference.value="";
    if(score.value==="")$("gDesc"+i).textContent="Not entered";
    else{
      const base=Number(score.value),ref=reference.value===""?null:Number(reference.value);
      const result=ref===null?base:Math.round((base+ref)/2*100)/100;
      $("gDesc"+i).textContent=interp(result)+(ref!==null?" · after reference":"");
    }
  };
  const updateReferenceColumn=()=>{
    $("gradeEntryList").classList.toggle("has-reference",P.some((_,i)=>$("gScore"+i).value!==""&&Number($("gScore"+i).value)<PASS_MARK));
  };
  const loadStudent=()=>{
    const current=studentForForm();
    if(current&&!edit)$("gName").value=current.name;
    P.forEach((_,i)=>{
      const score=current?(current.originalScores?current.originalScores[i]:current.scores[i]):null;
      const reference=current&&current.references?current.references[i]:null;
      $("gScore"+i).value=score===null||score===undefined?"":score;
      $("gRef"+i).value=reference===null||reference===undefined?"":reference;
      updateRow(i);
    });
    updateReferenceColumn();
  };
  if(!edit){
    $("gId").oninput=()=>{const digits=$("gId").value.replace(/^CS/i,"").replace(/\D/g,"");$("gId").value="CS"+digits;};
    $("gId").onkeydown=e=>{if($("gId").selectionStart<2&&(e.key==="Backspace"||e.key==="Delete"))e.preventDefault();};
  }
  P.forEach((_,i)=>{
    const score=$("gScore"+i),reference=$("gRef"+i);
    score.oninput=()=>{score.value=score.value.replace(/\D/g,"").slice(0,3);updateRow(i);updateReferenceColumn();};
    reference.oninput=()=>{reference.value=reference.value.replace(/\D/g,"").slice(0,3);updateRow(i);};
    for(const input of [score,reference])input.onkeydown=e=>{
      if(e.ctrlKey||e.metaKey||e.altKey||["Backspace","Delete","ArrowLeft","ArrowRight","Tab","Enter"].includes(e.key))return;
      if(!/^\d$/.test(e.key))e.preventDefault();
    };
  });
  $("gId").onchange=loadStudent;$("gYear").onchange=loadStudent;
  loadStudent();
  $("gBatchCancel").onclick=closeModal;
  $("gBatchSave").onclick=()=>busy($("gBatchSave"),async()=>{
    const id=$("gId").value.trim().toUpperCase(),year=$("gYear").value;
    let name=$("gName").value.trim(),rename=false,saved=0;
    const err=$("gBatchErr");
    try{
      if(!/^CS\d+$/.test(id))throw new Error("Student ID must start with CS and contain a number, for example CS100.");
      if(!name)throw new Error("Student name is required.");
      const selected=P.map((program,i)=>({program,score:$("gScore"+i).value.trim(),reference:$("gRef"+i).value.trim()}))
        .filter(x=>edit||x.score!=="");
      if(!selected.length)throw new Error("Enter at least one program score.");
      for(const x of selected){
        if(x.score!==""&&(!/^\d{1,3}$/.test(x.score)||Number(x.score)>100))throw new Error(x.program+" score must be a whole number between 0 and 100.");
        if(x.reference!==""&&(!/^\d{1,3}$/.test(x.reference)||Number(x.reference)>100))throw new Error(x.program+" reference score must be a whole number between 0 and 100.");
      }
      const existing=students.find(x=>x.id.toLowerCase()===id.toLowerCase()&&x.year===year);
      if(existing&&existing.name.toLowerCase()!==name.toLowerCase()){
        const go=await ask(`${id} is already registered as "${existing.name}". Rename to "${name}"? Choose "Keep name" to use the registered name.`,{title:"Different student name",yes:"Rename",no:"Keep name",danger:false});
        if(go)rename=true;else{name=existing.name;$("gName").value=name;}
      }
      const currentScores=existing?(existing.originalScores||existing.scores):[];
      let overwrite=edit||!!(existing&&selected.some(x=>x.score!==""&&currentScores[P.indexOf(x.program)]!==null&&currentScores[P.indexOf(x.program)]!==undefined));
      if(overwrite&&!edit){
        const go=await ask("One or more selected programs already have scores for this student. Replace those scores?",{title:"Replace existing grades",yes:"Replace grades",no:"Cancel",danger:true});
        if(!go)return;
      }
      for(const item of selected){
        let payload={id,name,year,program:item.program,score:item.score,reference:item.reference,overwrite,rename};
        let result=await api("saveGrade",payload);
        if(result.nameMismatch){
          const go=await ask(`${id} is already registered as "${result.nameMismatch}". Rename to "${name}"? Choose "Keep name" to use the registered name.`,{title:"Different student name",yes:"Rename",no:"Keep name",danger:false});
          if(go)payload.rename=true;else{payload.name=result.nameMismatch;name=result.nameMismatch;$("gName").value=name;}
          result=await api("saveGrade",payload);
        }
        if(result.duplicate){
          const go=await ask(`${item.program} already has a score for this student. Replace it?`,{title:"Replace existing grade",yes:"Replace grade",no:"Stop",danger:true});
          if(!go)throw new Error("Saving stopped because an existing grade was not replaced.");
          overwrite=true;payload.overwrite=true;
          result=await api("saveGrade",payload);
        }
        if(!result.saved)throw new Error("The server did not confirm saving "+item.program+".");
        saved++;
      }
      closeModal();toast(edit?"Student grades updated successfully!":"Student grades saved successfully!");loadStudents();
    }catch(x){
      const message=saved?`${saved} of the selected program scores were saved before the error: ${x.message}`:x.message;
      err.textContent=message;dialog({type:"error",message});
      if(saved)loadStudents();
    }
  });
}

/* ---------- admin panel: years & signatories ---------- */
async function loadYears(){
  const y=await guard(()=>api("yearsFull"));if(!y)return;YR=y;fillYearFilter();fillTplYears();
  fillAwardYear();
  $("yearBody").innerHTML=y.map(x=>`<tr><td><b>${esc(x.year)}</b></td><td>${esc(x.period)}</td><td>${esc(fmtLong(x.issued)||"— not set —")}</td>
    <td>${esc(x.s1Name||"— not set —")}<br><small class="muted">${esc(x.s1Title)}</small></td><td>${esc(x.s2Name||"— not set —")}<br><small class="muted">${esc(x.s2Title)}</small></td><td>${esc(tplLabel(x.template))}<br><small class="muted">Award: ${esc(tplLabel(x.awardTemplate||2))}</small></td>
    <td><button class="ico" data-a="e" data-y="${esc(x.year)}" title="Edit year">✏️</button><button class="ico" data-a="d" data-y="${esc(x.year)}" title="Delete year">🗑️</button></td></tr>`).join("")||`<tr><td colspan="7" class="center muted" style="padding:22px">No years yet.</td></tr>`;
}
$("yearBody").onclick=e=>{const b=e.target.closest("button");if(!b)return;const y=YR.find(x=>x.year===b.dataset.y);if(!y)return;
  if(b.dataset.a==="e")yearForm(y);
  if(b.dataset.a==="d")confirmBox(`Delete the year ${y.year} and its certificate settings?`,()=>guard(async()=>{await api("deleteYear",{year:y.year});toast("Year deleted.");loadYears();}));};
$("addYear").onclick=()=>yearForm(null);
function yearForm(y){
  const edit=!!y,t=edit?y:{};
  const nextYear=edit?y.year:String(new Date().getFullYear());
  modal(`<h3>${edit?"Edit":"Add"} Year &amp; Certificate Settings</h3>
  <section class="form-section"><h4>Academic year</h4><div class="year-form-grid">
    <label>Year<input id="yY" value="${esc(nextYear)}" ${edit?"readonly":""} maxlength="4" inputmode="numeric" placeholder="Type year, e.g. 2027"></label>
    <label>Course period<input id="yP" value="${esc(edit?y.period:"January to December, "+nextYear)}"></label>
  </div></section>
  <section class="document-settings">
    <div class="document-settings-category">
      <div class="document-category-head"><span class="document-category-icon">🎓</span><div><h4>Completion Certificate</h4><p>3 signatories · Separate issue date</p></div></div>
      <div class="year-form-grid">
        <label class="document-date">Certificate document title<input id="yCertDocumentTitle" value="${esc(t.certDocumentTitle||"Certificate of Completion")}" maxlength="100"></label>
        <label>Signatory 1 · full name<input id="y1n" value="${esc(t.s1Name||"")}" placeholder="e.g. James Fernando MD"></label>
        <label>Signatory 1 · title<input id="y1t" value="${esc(t.s1Title||"Chief Medical Officer")}"></label>
        <label>Signatory 2 · full name<input id="y2n" value="${esc(t.s2Name||"")}" placeholder="e.g. Momoh James Koroma"></label>
        <label>Signatory 2 · title<input id="y2t" value="${esc(t.s2Title||"Program Director")}"></label>
        <label>Signatory 3 · full name<input id="y3n" value="${esc(t.s3Name||"")}" placeholder="Third signatory name"></label>
        <label>Signatory 3 · title<input id="y3t" value="${esc(t.s3Title||"")}"></label>
        <label class="document-date">Certificate issue date<input id="yCertIssueDate" type="date" value="${esc(edit?t.certIssueDate||t.issued:"")}"></label>
      </div>
    </div>
    <div class="document-settings-category">
      <div class="document-category-head"><span class="document-category-icon">📄</span><div><h4>Statement of Result</h4><p>2 signatories · Separate issue date</p></div></div>
      <div class="year-form-grid">
        <label class="document-date">Statement document title<input id="yStatementDocumentTitle" value="${esc(t.statementDocumentTitle||"Statement of Result")}" maxlength="100"></label>
        <label>Signatory 1 · full name<input id="yStatement1n" value="${esc(t.statementS1Name||t.s1Name||"")}" placeholder="Full name"></label>
        <label>Signatory 1 · title<input id="yStatement1t" value="${esc(t.statementS1Title||t.s1Title||"Chief Medical Officer")}"></label>
        <label>Signatory 2 · full name<input id="yStatement2n" value="${esc(t.statementS2Name||t.s2Name||"")}" placeholder="Full name"></label>
        <label>Signatory 2 · title<input id="yStatement2t" value="${esc(t.statementS2Title||t.s2Title||"Program Director")}"></label>
        <label class="document-date">Statement issue date<input id="yStatementIssueDate" type="date" value="${esc(edit?t.statementIssueDate||t.issued:"")}"></label>
      </div>
    </div>
    <div class="document-settings-category">
      <div class="document-category-head"><span class="document-category-icon">🏆</span><div><h4>Best Performing Student Certificate</h4><p>2 signatories · Separate issue date</p></div></div>
      <div class="year-form-grid">
        <label class="document-date">Award document title<input id="yAwardDocumentTitle" value="${esc(t.awardDocumentTitle||"Certificate of Academic Excellence")}" maxlength="100"></label>
        <label>Signatory 1 · full name<input id="yAward1n" value="${esc(t.awardS1Name||t.s1Name||"")}" placeholder="Full name"></label>
        <label>Signatory 1 · title<input id="yAward1t" value="${esc(t.awardS1Title||t.s1Title||"Chief Medical Officer")}"></label>
        <label>Signatory 2 · full name<input id="yAward2n" value="${esc(t.awardS2Name||t.s2Name||"")}" placeholder="Full name"></label>
        <label>Signatory 2 · title<input id="yAward2t" value="${esc(t.awardS2Title||t.s2Title||"Program Director")}"></label>
        <label class="document-date">Award certificate template<select id="yAwardTemplate">${[1,2,3,4,5,6,7,8,9,10].map(n=>`<option value="${n}" ${Number(t.awardTemplate||2)===n?"selected":""}>${n} — ${TPL_NAMES[n-1]}</option>`).join("")}</select></label>
        <label class="document-date">Award issue date<input id="yAwardIssueDate" type="date" value="${esc(edit?t.awardIssueDate||t.issued:"")}"></label>
      </div>
    </div>
  </section>
  <section class="form-section"><h4>Certificate design</h4>
    <label>Certificate template</label><select id="yTemplate">${[1,2,3,4,5,6,7,8,9,10].map(n=>`<option value="${n}" ${Number(t.template||1)===n?"selected":""}>${n} — ${TPL_NAMES[n-1]}</option>`).join("")}</select>
    <p class="muted">Choose who receives a best performance certificate in the Best Performance Awards tab.</p>
  </section>
  <p class="err" id="yErr"></p>
  <div class="row"><button class="btn ghost" id="yCancel">Cancel</button><button class="btn" id="ySave">Save</button></div>`,`year-settings-modal`);
  if(!edit)$("yY").oninput=()=>{const p=$("yP");if(/^January to December, \d{0,4}$/.test(p.value))p.value="January to December, "+$("yY").value;};
  $("yCancel").onclick=closeModal;
  $("ySave").onclick=()=>busy($("ySave"),async()=>{try{
    const saved=await api("saveYear",{year:$("yY").value.trim(),period:$("yP").value,issued:$("yCertIssueDate").value,
      s1Name:$("y1n").value,s1Title:$("y1t").value,s2Name:$("y2n").value,s2Title:$("y2t").value,s3Name:$("y3n").value,s3Title:$("y3t").value,
      statementS1Name:$("yStatement1n").value,statementS1Title:$("yStatement1t").value,statementS2Name:$("yStatement2n").value,statementS2Title:$("yStatement2t").value,
      awardS1Name:$("yAward1n").value,awardS1Title:$("yAward1t").value,awardS2Name:$("yAward2n").value,awardS2Title:$("yAward2t").value,
      certIssueDate:$("yCertIssueDate").value,statementIssueDate:$("yStatementIssueDate").value,awardIssueDate:$("yAwardIssueDate").value,
      template:$("yTemplate").value,awardTemplate:$("yAwardTemplate").value,
      certDocumentTitle:$("yCertDocumentTitle").value,statementDocumentTitle:$("yStatementDocumentTitle").value,awardDocumentTitle:$("yAwardDocumentTitle").value});
    if(saved&&saved.year){
      YR=YR.map(x=>x.year===saved.year?saved:x);
      if(!YR.some(x=>x.year===saved.year))YR=[...YR,saved];
      YR.sort((a,b)=>b.year.localeCompare(a.year));
    }
    closeModal();toast("Year settings saved.");loadYears();
  }catch(x){fail("yErr",x);}});
}

/* ---------- admin panel: best performance awards ---------- */
let awardData=null,awardPlaces=0,awardDirty=false;
const MEDAL=["","Gold","Silver","Bronze"];
function fillAwardYear(){
  const sel=$("awardYear");if(!sel)return;
  const old=sel.value;
  sel.innerHTML=YR.map(y=>`<option value="${esc(y.year)}">${esc(y.year)}</option>`).join("")||`<option value="">No academic year</option>`;
  sel.value=YR.some(y=>y.year===old)?old:(YR[0]?.year||"");
}
async function loadAwardManagement(){
  fillAwardYear();
  const year=$("awardYear").value;
  awardData=null;$("issueAwards").disabled=true;$("saveAwardSetup").disabled=true;
  if(!year){$("awardBody").innerHTML=`<tr><td colspan="5" class="center muted">Add an academic year first.</td></tr>`;return;}
  $("awardBody").innerHTML=`<tr><td colspan="5" class="center muted">Loading…</td></tr>`;
  const [data,log]=await Promise.all([guard(()=>api("awardSetup",{year})),guard(()=>api("activityLog"))]);
  if(year!==$("awardYear").value)return;
  if(data)showAwardData(data);
  if(log)renderAwardActivity(log);
}
function showAwardData(d){
  awardData=d;awardPlaces=d.places;awardDirty=false;
  $("awardTies").checked=d.allowTies;
  $("awardTitles").innerHTML=d.titles.map((t,i)=>`<div data-place="${i+1}"><label for="awardTitle${i+1}">${ord(i+1)} place certificate title</label><input id="awardTitle${i+1}" maxlength="120" value="${esc(t)}"></div>`).join("");
  $("saveAwardSetup").disabled=false;
  renderPlaceChoices();renderWinners();
}
function renderPlaceChoices(){
  const year=$("awardYear").value;
  const options=[[0,"No award",""],[1,"1st only","Gold seal"],[2,"1st and 2nd","Gold and silver seals"],[3,"1st, 2nd and 3rd","Gold, silver and bronze seals"]];
  $("placeChoices").innerHTML=options.map(([n,title,note])=>`<button type="button" role="radio" aria-checked="${awardPlaces===n}" class="place-choice${awardPlaces===n?" sel":""}" data-n="${n}"><span class="place-seals">${n?[1,2,3].slice(0,n).map(r=>sealSVG(year,r)).join(""):"—"}</span><b>${title}</b><small>${note||"Nobody receives one"}</small></button>`).join("");
  [...$("awardTitles").children].forEach(el=>el.classList.toggle("hidden",Number(el.dataset.place)>awardPlaces));
}
function renderWinners(){
  const d=awardData;if(!d)return;
  $("awardBody").innerHTML=d.winners.map(w=>`<tr><td><span class="medal m${w.number}">${ord(w.number)} · ${MEDAL[w.number]}</span></td><td>${esc(w.studentName)}<br><small class="muted">${esc(w.studentId)}</small></td><td><b>${esc(w.score)}</b></td><td>${w.issued?esc(w.certificateNumber):'<span class="muted">Not issued yet</span>'}</td><td>${w.issued?`<button class="ico" title="View certificate" aria-label="View certificate" data-id="${esc(w.studentId)}">🏆</button>`:"—"}</td></tr>`).join("")||`<tr><td colspan="5" class="center muted">${d.places?"No student has passed all seven programs in this year yet.":"No award is set for this year."}</td></tr>`;
  const pending=d.winners.some(w=>!w.issued),old=d.outdated.length;
  $("awardWarning").classList.toggle("hidden",!old);
  $("awardWarning").textContent=old?`Results or settings have changed. These certificates will be withdrawn when you update: ${d.outdated.map(o=>`${o.studentName} (${ord(o.number)})`).join(", ")}.`:"";
  $("issueAwards").textContent=old?"🏆 Update Certificates":"🏆 Issue Certificates";
  $("issueAwards").disabled=awardDirty||!(pending||old);
}
function awardChanged(){if(!awardData)return;awardDirty=true;$("issueAwards").disabled=true;}
$("placeChoices").onclick=e=>{const b=e.target.closest("button");if(!b||!awardData)return;awardPlaces=Number(b.dataset.n);renderPlaceChoices();awardChanged();};
$("awardTies").onchange=awardChanged;
$("awardTitles").oninput=awardChanged;
$("awardYear").onchange=loadAwardManagement;
$("saveAwardSetup").onclick=()=>busy($("saveAwardSetup"),async()=>{try{
  const d=await api("saveAwardSetup",{year:$("awardYear").value,places:awardPlaces,allowTies:$("awardTies").checked,titles:[1,2,3].map(n=>$("awardTitle"+n).value)});
  showAwardData(d);toast("Award setting saved. Check the winners below.");
  guard(()=>api("activityLog")).then(x=>{if(x)renderAwardActivity(x);});
}catch(x){dialog({type:"error",message:x.message});}});
$("issueAwards").onclick=async()=>{
  const d=awardData,year=$("awardYear").value;if(!d)return;
  const lines=d.winners.map(w=>`${ord(w.number)} (${MEDAL[w.number]}): ${w.studentName}, ${w.score}`).concat(d.outdated.map(o=>`Withdraw: ${o.studentName} (${ord(o.number)})`));
  if(!await ask(lines.join("\n"),{title:`Confirm ${year} certificates`,yes:"Confirm",danger:false}))return;
  const b=$("issueAwards");b.disabled=true;b.textContent="Please wait…";
  try{showAwardData(await api("issueAwards",{year}));toast("Award certificates are up to date.");await loadStudents();guard(()=>api("activityLog")).then(x=>{if(x)renderAwardActivity(x);});}
  catch(x){dialog({type:"error",message:x.message});renderWinners();}
};
$("awardBody").onclick=async e=>{
  const b=e.target.closest("button");if(!b)return;
  const year=$("awardYear").value,find=()=>students.find(x=>x.id===b.dataset.id&&x.year===year&&x.bestAward);
  if(!find())await loadStudents();
  const s=find();if(s)openDoc(s,yrRec(year),"award");
};
function renderAwardActivity(rows){
  $("awardActivityBody").innerHTML=rows.map(x=>`<tr><td>${esc(x.timestamp)}</td><td>${esc(x.actor)}</td><td>${esc(x.action)}</td><td>${esc(x.details)}</td></tr>`).join("")||`<tr><td colspan="4" class="center muted">No award activity recorded.</td></tr>`;
}
$("refreshAwardActivity").onclick=()=>guard(()=>api("activityLog")).then(x=>{if(x)renderAwardActivity(x);});

/* ---------- admin panel: users ---------- */
async function loadUsers(){
  const u=await guard(()=>api("users"));if(!u)return;window._u=u;
  $("userBody").innerHTML=u.map(x=>`<tr><td>${esc(x.id)}</td><td>${esc(x.name)}</td><td>${esc(x.username)}</td><td>${esc(x.role)}</td><td>${badge(x.status)}</td><td>${(x.responsibilities||[]).map(r=>`<span class="rchip">${esc(r)}</span>`).join("")||'<span class="muted">None</span>'}</td><td>${esc(x.date)}</td>
  <td><button class="ico" title="View account" aria-label="View account" data-a="v" data-i="${esc(x.id)}"><span>👁️</span><span class="action-label">View</span></button><button class="ico" title="Assign responsibilities" aria-label="Assign responsibilities" data-a="r" data-i="${esc(x.id)}"><span>🧩</span><span class="action-label">Assign</span></button><button class="ico" title="Reset password" aria-label="Reset password" data-a="p" data-i="${esc(x.id)}"><span>🔑</span><span class="action-label">Reset password</span></button>${x.status==="Pending"?`<button class="ico" title="Approve account" aria-label="Approve account" data-a="a" data-i="${esc(x.id)}"><span>✅</span><span class="action-label">Approve</span></button>`:""}<button class="ico" title="Delete account" aria-label="Delete account" data-a="d" data-i="${esc(x.id)}"><span>🗑️</span><span class="action-label">Delete</span></button></td></tr>`).join("")||`<tr><td colspan="8" class="center muted" style="padding:22px">No registered accounts yet.</td></tr>`;
}
$("userBody").onclick=e=>{const b=e.target.closest("button");if(!b)return;const u=window._u.find(x=>x.id===b.dataset.i);
  if(b.dataset.a==="v")modal(`<h3>${esc(u.name)}</h3><p>Username: <b>${esc(u.username)}</b><br>Role: ${esc(u.role)}<br>Status: ${esc(u.status)}<br>Registered: ${esc(u.date)}<br>Approved by: ${esc(u.by||"—")} ${esc(u.appr)}</p><button class="btn" onclick="closeModal()">Close</button>`);
  if(b.dataset.a==="r"){
    const selected=new Set(u.responsibilities||[]);
    const options=["Enter Grades"];
    modal(`<h3>Assign Responsibilities</h3><p class="muted">${esc(u.name)} · ${esc(u.role)}</p>${options.map(o=>`<label style="display:flex;align-items:center;gap:8px"><input type="checkbox" class="responsibility" value="${esc(o)}" ${selected.has(o)?"checked":""}> ${esc(o)}</label>`).join("")}<p class="err" id="responsibilityErr"></p><div class="row"><button class="btn ghost" id="responsibilityCancel">Cancel</button><button class="btn" id="responsibilitySave">Save Responsibilities</button></div>`);
    $("responsibilityCancel").onclick=closeModal;$("responsibilitySave").onclick=()=>busy($("responsibilitySave"),async()=>{try{const responsibilities=[...document.querySelectorAll(".responsibility:checked")].map(i=>i.value);await api("saveResponsibilities",{id:u.id,responsibilities});closeModal();toast("Responsibilities saved.");loadUsers();}catch(x){fail("responsibilityErr",x);}});
  }
  if(b.dataset.a==="p"){
    modal(`<h3>Reset Password</h3><p class="muted">${esc(u.name)} · ${esc(u.username)}</p><label>New password (min 6 characters)</label><input id="newPass" type="text" autocomplete="off"><p class="err" id="passErr"></p><div class="row"><button class="btn ghost" id="passCancel">Cancel</button><button class="btn" id="passSave">Reset Password</button></div>`);
    $("passCancel").onclick=closeModal;$("passSave").onclick=()=>busy($("passSave"),async()=>{try{await api("resetPassword",{id:u.id,password:$("newPass").value});closeModal();toast("Password reset. Give the new password to "+u.name+".");}catch(x){fail("passErr",x);}});
  }
  if(b.dataset.a==="a")guard(async()=>{await api("approve",{id:u.id});toast("Account approved.");loadUsers();});
  if(b.dataset.a==="d")confirmBox(`Delete the account of ${u.name}?`,()=>guard(async()=>{await api("deleteUser",{id:u.id});toast("Account deleted.");loadUsers();}));};

/* ---------- admin panel: tabs & certificate templates ---------- */
const tplNum=t=>{t=Number(t);return t>=1&&t<=10?t:1;};
const tplLabel=t=>`${tplNum(t)} — ${TPL_NAMES[tplNum(t)-1]}`;
let tplSel=1;
function showAdminTab(t){
  document.querySelectorAll("#adminTabs .tab").forEach(b=>{const on=b.dataset.tab===t;b.classList.toggle("active",on);b.setAttribute("aria-selected",on);});
  document.querySelectorAll("#p-admin .tabpane").forEach(p=>p.classList.toggle("hidden",p.id!=="tab-"+t));
  if(t==="awards")loadAwardManagement();if(t==="bin")loadBin();if(t==="grading")loadPending();
}
document.querySelectorAll("#adminTabs .tab").forEach(b=>b.onclick=()=>showAdminTab(b.dataset.tab));
function renderGallery(){
  $("tplGallery").innerHTML=TPL_NAMES.map((n,i)=>`<button type="button" class="tpl${tplSel===i+1?" sel":""}" data-t="${i+1}" aria-pressed="${tplSel===i+1}"><span class="tpl-thumb">${frameSVG(1122,793,i+1,"th")}<em>CERTIFICATE</em></span><b>${i+1}. ${esc(n)}</b>${tplSel===i+1?"<small>Selected</small>":""}</button>`).join("");
  $("tplGallery").querySelectorAll(".tpl").forEach(b=>b.onclick=()=>{tplSel=Number(b.dataset.t);renderGallery();});
}
function fillTplYears(){
  const sel=$("tplYear"),old=sel.value;
  sel.innerHTML=YR.map(y=>`<option>${esc(y.year)}</option>`).join("")||`<option value="">No year yet</option>`;
  sel.value=[...sel.options].some(o=>o.value===old)?old:(YR.find(y=>y.year===String(new Date().getFullYear()))?.year||YR[0]?.year||"");
  const y=YR.find(o=>o.year===sel.value);tplSel=tplNum(y&&y.template);renderGallery();
}
$("tplYear").onchange=()=>{const y=YR.find(o=>o.year===$("tplYear").value);tplSel=tplNum(y&&y.template);renderGallery();};
$("tplPreview").onclick=()=>{
  const y=YR.find(o=>o.year===$("tplYear").value)||{};
  const yr={year:y.year||"2026",period:y.period||"January to December, 2026",issued:y.issued||"2026-12-13",s1Name:y.s1Name||"Signatory One",s1Title:y.s1Title||"Chief Medical Officer",s2Name:y.s2Name||"Signatory Two",s2Title:y.s2Title||"Program Director",template:tplSel};
  const st={id:"AHS-DEMO",name:"Demo Student",year:yr.year,scores:[85,82,90,88,84,87,86],final:86,finalInterp:"Distinction"};
  openDoc(st,yr,"cert",true);
};
$("tplApply").onclick=()=>guard(async()=>{
  const y=YR.find(o=>o.year===$("tplYear").value);
  if(!y)return toast("Add an academic year first.",true);
  await api("saveYear",{year:y.year,period:y.period,issued:y.issued,s1Name:y.s1Name,s1Title:y.s1Title,s2Name:y.s2Name,s2Title:y.s2Title,s3Name:y.s3Name,s3Title:y.s3Title,template:tplSel,awardTemplate:y.awardTemplate||2,bestPositions:y.bestPositions||0,
    certDocumentTitle:y.certDocumentTitle,statementDocumentTitle:y.statementDocumentTitle,awardDocumentTitle:y.awardDocumentTitle,
    certIssueDate:y.certIssueDate,statementIssueDate:y.statementIssueDate,awardIssueDate:y.awardIssueDate,
    statementS1Name:y.statementS1Name,statementS1Title:y.statementS1Title,statementS2Name:y.statementS2Name,statementS2Title:y.statementS2Title,
    awardS1Name:y.awardS1Name,awardS1Title:y.awardS1Title,awardS2Name:y.awardS2Name,awardS2Title:y.awardS2Title});
  toast("Template "+tplSel+" ("+TPL_NAMES[tplSel-1]+") will now be used for "+y.year+" certificates.");
  await loadYears();
});

/* ---------- certificate & statement ---------- */
const LAPTOP=`<img class="pc laptop-icon" src="assets/images/computer-system.png" alt="Computer" onerror="this.style.display='none'">`;
const rankLabel=rank=>rank===1?"1st":rank===2?"2nd":rank===3?"3rd":rank+"th";
let sealCount=0;
function sealSVG(year,rank){
  const gid="sg"+(++sealCount);
  const n=28,R=54,r=47,pts=[];for(let i=0;i<n*2;i++){const a=Math.PI*i/n,d=i%2?r:R;pts.push((60+d*Math.cos(a)).toFixed(1)+","+(60+d*Math.sin(a)).toFixed(1));}
  const metals={
    1:{light:"#fff2b0",mid:"#e2a92b",dark:"#a8710f",edge:"#8a5a0a",text:"#5b3a06"},
    2:{light:"#ffffff",mid:"#cbd2dc",dark:"#778397",edge:"#5b6574",text:"#344052"},
    3:{light:"#ffe0b2",mid:"#c47a3a",dark:"#7c3f1d",edge:"#6b3518",text:"#542a13"}
  };
  const m=metals[rank]||metals[1];
  if(!rank)return `<svg viewBox="0 0 120 120" width="118" height="118"><defs><radialGradient id="${gid}" cx=".35" cy=".3" r=".9"><stop offset="0" stop-color="${m.light}"/><stop offset=".55" stop-color="${m.mid}"/><stop offset="1" stop-color="${m.dark}"/></radialGradient></defs><polygon points="${pts.join(" ")}" fill="url(#${gid})" stroke="${m.edge}" stroke-width="1"/><circle cx="60" cy="60" r="39" fill="none" stroke="${m.edge}" stroke-width="1.6"/><circle cx="60" cy="60" r="34" fill="none" stroke="#fff6cf" stroke-width="1"/><text x="60" y="58" text-anchor="middle" font-family="Georgia,serif" font-weight="bold" font-size="21" fill="${m.text}">${esc(year)}</text><text x="60" y="76" text-anchor="middle" font-family="Georgia,serif" font-weight="bold" font-size="12" letter-spacing="2" fill="${m.text}">AWARD</text></svg>`;
  return `<svg viewBox="0 0 120 120" width="118" height="118" role="img" aria-label="${esc(rankLabel(rank))} award seal"><defs><radialGradient id="${gid}" cx=".35" cy=".3" r=".9"><stop offset="0" stop-color="${m.light}"/><stop offset=".55" stop-color="${m.mid}"/><stop offset="1" stop-color="${m.dark}"/></radialGradient></defs><polygon points="${pts.join(" ")}" fill="url(#${gid})" stroke="${m.edge}" stroke-width="1"/><circle cx="60" cy="60" r="39" fill="none" stroke="${m.edge}" stroke-width="1.6"/><circle cx="60" cy="60" r="34" fill="none" stroke="#fff" stroke-opacity=".8" stroke-width="1"/><text x="60" y="48" text-anchor="middle" font-family="Georgia,serif" font-weight="bold" font-size="23" fill="${m.text}">${esc(rankLabel(rank))}</text><text x="60" y="67" text-anchor="middle" font-family="Georgia,serif" font-weight="bold" font-size="9" letter-spacing="1.4" fill="${m.text}">AWARD</text><text x="60" y="82" text-anchor="middle" font-family="Georgia,serif" font-weight="bold" font-size="9" fill="${m.text}">${esc(year)}</text></svg>`;
}
/* ---------- certificate designs: ten different white-background A4 layouts ---------- */
const TPL_NAMES=["Classic Ribbon","Navy Gold","Medical Blue","Royal Purple","Emerald","Crimson Band","Minimal White","Midnight","Heritage","Modern Gradient"];
function frameSVG(W,H,t,p){
  t=Number(t)>=1&&Number(t)<=10?Number(t):1;p=p||"c";
  const thumb=p==="th";
  const R=(x,y,w,h,a)=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" ${a}/>`;
  const bg=`<rect width="${W}" height="${H}" fill="#fff"/>`;
  const cc=(i,r)=>{const w=W-2*i,h=H-2*i;return `M${i+r} ${i}H${i+w-r}A${r} ${r} 0 0 0 ${i+w} ${i+r}V${i+h-r}A${r} ${r} 0 0 0 ${i+w-r} ${i+h}H${i+r}A${r} ${r} 0 0 0 ${i} ${i+h-r}V${i+r}A${r} ${r} 0 0 0 ${i+r} ${i}Z`;};
  const four=id=>`<use href="#${id}"/><use href="#${id}" transform="translate(${W},0) scale(-1,1)"/><use href="#${id}" transform="translate(0,${H}) scale(1,-1)"/><use href="#${id}" transform="translate(${W},${H}) scale(-1,-1)"/>`;
  let b="";
  switch(t){
  case 1:{
    const c=["#e58a1f","#f9c860","#a85510","#7a3a0c"];
    const arcs=`<path d="M52 150A98 98 0 0 1 150 52" fill="none" stroke="${c[0]}" stroke-width="7"/><path d="M52 128A76 76 0 0 1 128 52" fill="none" stroke="${c[1]}" stroke-width="3"/><path d="M52 176A124 124 0 0 1 176 52" fill="none" stroke="${c[2]}" stroke-width="2"/><circle cx="64" cy="64" r="7" fill="${c[0]}" stroke="${c[3]}" stroke-width="1.5"/>`;
    b=`<defs><pattern id="§rb" width="28" height="28" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="28" height="28" fill="${c[0]}"/><rect width="10" height="28" fill="${c[1]}"/><rect x="10" width="3" height="28" fill="${c[2]}"/><rect x="19" width="9" height="28" fill="${c[3]}" opacity=".65"/></pattern><g id="§cn">${arcs}</g></defs><rect width="${W}" height="${H}" fill="url(#§rb)"/>${R(34,34,W-68,H-68,'fill="#fff" stroke="#6b3209" stroke-width="3"')}${R(40,40,W-80,H-80,'fill="none" stroke="#f0b94a" stroke-width="2.5"')}${R(52,52,W-104,H-104,'fill="none" stroke="#1b2438" stroke-width="1.6"')}${four("§cn")}`;break;}
  case 2:
    b=`<defs><g id="§cn"><path d="M60 140V60H140" fill="none" stroke="#c9a227" stroke-width="4"/><path d="M68 120V68H120" fill="none" stroke="#0b2a5b" stroke-width="1.6"/><rect x="53" y="53" width="14" height="14" transform="rotate(45 60 60)" fill="#c9a227" stroke="#0b2a5b" stroke-width="1.5"/></g></defs>${bg}${R(22,22,W-44,H-44,'fill="none" stroke="#0b2a5b" stroke-width="9"')}${R(38,38,W-76,H-76,'fill="none" stroke="#c9a227" stroke-width="2.5"')}${R(48,48,W-96,H-96,'fill="none" stroke="#0b2a5b" stroke-width="1.2"')}${four("§cn")}`;break;
  case 3:{
    const wave=`<path d="M0 0H${W}V62C900 112 660 26 430 62S130 100 0 66Z" fill="url(#§wg)"/><path d="M0 0H${W}V36C880 80 650 8 410 38S120 74 0 44Z" fill="#005f73" opacity=".9"/>`;
    const plus=`<rect x="-14" y="-42" width="28" height="84" rx="5"/><rect x="-42" y="-14" width="84" height="28" rx="5"/>`;
    b=`<defs><linearGradient id="§wg" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#168aad"/><stop offset="1" stop-color="#70d6ff"/></linearGradient></defs>${bg}${wave}<g transform="translate(${W} ${H}) rotate(180)">${wave}</g><g fill="#168aad" opacity=".09"><g transform="translate(66 ${H/2})">${plus}</g><g transform="translate(${W-66} ${H/2})">${plus}</g></g>`;break;}
  case 4:
    b=`<defs><g id="§cn"><circle cx="64" cy="64" r="24" fill="#4c1d95"/><circle cx="64" cy="64" r="17" fill="#fff"/><circle cx="64" cy="64" r="9" fill="#c9a227"/></g></defs>${bg}${R(24,24,W-48,H-48,'rx="28" fill="none" stroke="#4c1d95" stroke-width="10"')}${R(44,44,W-88,H-88,'rx="18" fill="none" stroke="#c9a227" stroke-width="5" stroke-dasharray="1 13" stroke-linecap="round"')}${R(58,58,W-116,H-116,'rx="10" fill="none" stroke="#6d28d9" stroke-width="1.6"')}${four("§cn")}`;break;
  case 5:
    b=`${bg}<path d="${cc(22,44)}" fill="none" stroke="#15803d" stroke-width="10"/><path d="${cc(40,32)}" fill="none" stroke="#c9a227" stroke-width="2.6"/><path d="${cc(50,26)}" fill="none" stroke="#166534" stroke-width="1.3"/><g fill="#c9a227"><path d="M${W/2} 12l14 14-14 14-14-14z"/><path d="M${W/2} ${H-40}l14 14-14 14-14-14z"/></g>`;break;
  case 6:
    b=`<defs><pattern id="§dp" width="34" height="34" patternUnits="userSpaceOnUse"><path d="M17 4L30 17 17 30 4 17Z" fill="none" stroke="#fca5a5" stroke-width="1" opacity=".55"/></pattern></defs>${bg}<rect width="132" height="${H}" fill="#991b1b"/><rect width="132" height="${H}" fill="url(#§dp)"/><rect x="132" width="9" height="${H}" fill="#c9a227"/><rect x="141" width="3" height="${H}" fill="#991b1b"/><text transform="translate(80 ${H/2}) rotate(-90)" text-anchor="middle" font-family="Georgia,serif" font-weight="bold" font-size="30" letter-spacing="11" fill="#f9d57a">CERTIFICATE OF COMPLETION</text>${R(170,28,W-198,H-56,'fill="none" stroke="#991b1b" stroke-width="2.4"')}${R(178,36,W-214,H-72,'fill="none" stroke="#c9a227" stroke-width="1"')}`;break;
  case 7:
    b=`${bg}${R(30,30,W-60,H-60,'fill="none" stroke="#cbd5e1" stroke-width="1.6"')}${R(W/2-70,26,140,8,'fill="#0f172a"')}${R(W/2-70,H-34,140,8,'fill="#0f172a"')}<g fill="none" stroke="#0f172a" stroke-width="3"><path d="M30 78V30H78"/><path d="M${W-30} 78V30H${W-78}"/><path d="M30 ${H-78}V${H-30}H78"/><path d="M${W-30} ${H-78}V${H-30}H${W-78}"/></g>`;break;
  case 8:
    b=`${bg}<rect width="${W}" height="38" fill="#111827"/><rect y="38" width="${W}" height="5" fill="#60a5fa"/><polygon points="${W/2-150},0 ${W/2+150},0 ${W/2+118},38 ${W/2-118},38" fill="#1d4ed8"/><rect y="${H-38}" width="${W}" height="38" fill="#111827"/><rect y="${H-43}" width="${W}" height="5" fill="#60a5fa"/><polygon points="${W/2-150},${H} ${W/2+150},${H} ${W/2+118},${H-38} ${W/2-118},${H-38}" fill="#1d4ed8"/>${R(30,70,W-60,H-140,'fill="none" stroke="#cbd5e1" stroke-width="1.3"')}`;break;
  case 9:{
    const band=(x,y,w,h)=>`<svg x="${x}" y="${y}" width="${w}" height="${h}"><rect width="${w}" height="${h}" fill="url(#§gk)"/></svg>`;
    b=`<defs><pattern id="§gk" width="26" height="26" patternUnits="userSpaceOnUse"><path d="M2 24V2H24V18H10V10H18" fill="none" stroke="#78350f" stroke-width="2.4"/></pattern></defs>${bg}${R(22,22,W-44,H-44,'fill="none" stroke="#78350f" stroke-width="3.5"')}${R(32,32,W-64,H-64,'fill="none" stroke="#a16207" stroke-width="1.2"')}${band(40,40,W-80,26)}${band(40,H-66,W-80,26)}${band(40,66,26,H-132)}${band(W-66,66,26,H-132)}${R(76,76,W-152,H-152,'fill="none" stroke="#c9a227" stroke-width="2.2"')}${R(82,82,W-164,H-164,'fill="none" stroke="#78350f" stroke-width="1"')}`;break;}
  case 10:
    b=`<defs><linearGradient id="§mg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#2563eb"/><stop offset=".55" stop-color="#7c3aed"/><stop offset="1" stop-color="#22d3ee"/></linearGradient><clipPath id="§cp"><rect x="30" y="30" width="${W-60}" height="${H-60}" rx="24"/></clipPath></defs>${bg}<g clip-path="url(#§cp)"><circle cx="${W-110}" cy="80" r="200" fill="url(#§mg)" opacity=".12"/><circle cx="110" cy="${H-80}" r="220" fill="url(#§mg)" opacity=".12"/></g>${R(30,30,W-60,H-60,'rx="24" fill="none" stroke="url(#§mg)" stroke-width="8"')}${R(46,46,W-92,H-92,'rx="14" fill="none" stroke="#e2e8f0" stroke-width="1.5"')}<polygon points="48,48 150,48 48,150" fill="url(#§mg)"/><polygon points="${W-48},${H-48} ${W-150},${H-48} ${W-48},${H-150}" fill="url(#§mg)"/>`;break;
  }
  return `<svg class="deco" viewBox="0 0 ${W} ${H}" ${thumb?'preserveAspectRatio="xMidYMid slice"':`width="${W}" height="${H}"`} xmlns="http://www.w3.org/2000/svg">${b}</svg>`.replace(/§/g,p);
}

function sigBlock(name,title){return `<div class="sgn"><div class="sline"></div><b>${esc(name||" ")}</b><span>${esc(title||"")}</span></div>`;}
function signatureRow(yr,kind="cert"){
  const count=kind==="statement"?2:kind==="award"?2:3;
  let names;
  if(kind==="statement")names=[["statementS1Name","statementS1Title"],["statementS2Name","statementS2Title"]];
  else if(kind==="award")names=[["awardS1Name","awardS1Title"],["awardS2Name","awardS2Title"]];
  else names=[["s1Name","s1Title"],["s2Name","s2Title"],["s3Name","s3Title"]];
  return `<div class="signatory-grid signatory-grid-${count}">${names.slice(0,count).map(([name,title])=>sigBlock(yr[name],yr[title])).join("")}</div>`;
}
function certificateSignatures(yr,seal,kind="cert"){
  return `<div class="ft">${signatureRow(yr,kind)}<div class="seal">${seal}</div></div>`;
}
function certHTML(st,yr){
  const grade=String(st.finalInterp||"").toUpperCase(),issued=fmtLong(yr.certIssueDate||yr.issued)||todayLong(),period=yr.period||("January to December, "+st.year);
  return `${frameSVG(1122,793,yr.template,"c")}<img class="wm" src="${CONFIG.LOGO}" onerror="this.style.display='none'" alt="">
  <div class="in">
    <div class="hd">${LAPTOP}<div class="mid"><h1 style="color:#000">${esc(CONFIG.SCHOOL)}</h1><h3>${esc(CONFIG.HOSPITAL)}</h3><h2 style="color:#000">${esc(CONFIG.PROGRAM)}</h2></div><img class="lg" src="${CONFIG.LOGO}" onerror="this.style.visibility='hidden'" alt=""></div>
    <div class="orn"><i></i><b>✦</b><i></i></div>
    <div class="ttl">${esc(yr.certDocumentTitle||"Certificate of Completion")}</div>
    <div class="sm">is proudly awarded to</div>
    <div class="nm">${esc(st.name.toUpperCase())}</div>
    <div class="body">For having successfully completed a one (1) year (${esc(period)}) training course in</div>
    <div class="prg">MICROSOFT OFFICE PACKAGE</div>
    <div class="sm">with</div>
    <div class="gr">${esc(grade)}</div>
    <div class="dt">On this day, ${esc(issued)}</div>
    ${certificateSignatures(yr,sealSVG(st.year),"cert")}
    <div class="cno">Certificate No. <b>AHS/${esc(st.year)}/${esc(st.id)}</b> &nbsp;·&nbsp; Any alteration of this certificate renders it invalid.</div>
  </div>`;
}
function awardHTML(st,yr){
  const award=st.bestAward,issued=fmtLong(yr.awardIssueDate||award.awardedOn)||todayLong(),place=award.positionTitle||rankLabel(award.rank)+" Position";
  return `${frameSVG(1122,793,yr.awardTemplate||2,"aw")}<img class="wm" src="${CONFIG.LOGO}" onerror="this.style.display='none'" alt="">
  <div class="in">
    <div class="hd">${LAPTOP}<div class="mid"><h1 style="color:#000">${esc(CONFIG.SCHOOL)}</h1><h3>${esc(CONFIG.HOSPITAL)}</h3><h2 style="color:#000">${esc(CONFIG.PROGRAM)}</h2></div><img class="lg" src="${CONFIG.LOGO}" onerror="this.style.visibility='hidden'" alt=""></div>
    <div class="orn"><i></i><b>✦</b><i></i></div>
    <div class="ttl">${esc(yr.awardDocumentTitle||award.certificateTitle||"Certificate of Academic Excellence")}</div>
    <div class="sm">This Certificate of Excellence is proudly presented to</div>
    <div class="nm">${esc(st.name.toUpperCase())}</div>
    <div class="award-copy">
      <p>In recognition of outstanding academic achievement, exceptional dedication, commitment, and remarkable performance throughout the <b>MICROSOFT OFFICE PACKAGE</b> training programme at Adventist Health System SL, Waterloo Hospital.</p>
      <p>This award celebrates your hard work, discipline, practical skills, and demonstrated proficiency in Microsoft Office applications, as reflected in your overall academic performance.</p>
    </div>
    <div class="award-meta"><b>Programme:</b> ${esc(award.program||CONFIG.PROGRAM)} &nbsp;·&nbsp; <b>Academic session:</b> ${esc(st.year)} &nbsp;·&nbsp; <b>Final average:</b> ${esc(award.score)}%</div>
    <div class="award-honour">In recognition of this remarkable achievement, you are hereby honoured as the <b>${esc(place)}</b> in the Microsoft Office Package training programme.</div>
    <div class="dt">Awarded this day, ${esc(issued)}.</div>
    ${certificateSignatures(yr,sealSVG(st.year,award.rank),"award")}
    <div class="cno">Certificate No. <b>${esc(award.certificateNumber)}</b> &nbsp;·&nbsp; Any alteration of this certificate renders it invalid.</div>
  </div>`;
}
function stmtHTML(st,yr){
  const rows=P.map((p,i)=>st.scores[i]===null?"":`<tr><td>${p.toUpperCase()}</td><td class="c ${st.scores[i]<PASS_MARK?"score-fail":""}">${st.scores[i]}</td><td class="c">${interp(st.scores[i]).toUpperCase()}</td></tr>`).join("")||`<tr><td colspan="3" class="c">NO GRADES RECORDED YET</td></tr>`;
  const done=isDone(st),issued=fmtLong(yr.statementIssueDate||yr.issued)||todayLong(),incomplete=isIncomplete(st);
  return `<div class="frame"></div><img class="wm" src="${CONFIG.LOGO}" onerror="this.style.display='none'" alt=""><div class="in">
  <div class="hd">${LAPTOP}<div class="mid"><h1>${esc(CONFIG.SCHOOL)}</h1><h3>${esc(CONFIG.HOSPITAL)}</h3><h2>${esc(CONFIG.PROGRAM)}</h2></div><img class="lg" src="${CONFIG.LOGO}" onerror="this.style.visibility='hidden'" alt=""></div>
  <div class="rule"></div><div class="title">${esc(yr.statementDocumentTitle||"STATEMENT OF RESULT")}</div><div class="exam">CERTIFICATE IN MICROSOFT OFFICE PACKAGE</div>
  <div class="info"><div><b>STUDENT ID:</b> ${esc(st.id)}</div><div><b>STUDENT NAME:</b> ${esc(st.name.toUpperCase())}</div><div><b>ACADEMIC YEAR:</b> ${esc(st.year)}</div></div>
  <table><thead><tr><th>MODULE TITLE</th><th class="c" style="width:110px">GRADE</th><th class="c" style="width:200px">INTERPRETATION</th></tr></thead><tbody>${rows}
  <tr class="fin"><td>FINAL GRADE</td><td class="c">${incomplete?"INCOMPLETE":esc(st.final)}</td><td class="c">${incomplete?"INCOMPLETE GRADE":String(st.finalInterp).toUpperCase()}</td></tr></tbody></table>
  <div class="result">RESULT: ${incomplete?"INCOMPLETE":String(st.finalInterp).toUpperCase()}</div>
  <div class="foot"><div class="ft statement-ft">${signatureRow(yr,"statement")}<div class="dtb"><b>${esc(issued)}</b><span>DATE</span></div></div>
  <div class="notice">ANY ALTERATION OF THIS STATEMENT RENDERS IT INVALID</div></div></div>`;
}
const DIMS={cert:{w:1122,h:793,page:"landscape"},award:{w:1122,h:793,page:"landscape"},stmt:{w:793,h:1122,page:"portrait"}};
let certZ=null;   // null = fit to screen, otherwise a zoom factor
function certScaleK(){const d=DIMS[cur.kind],narrow=innerWidth<=600,fitW=(Math.min(innerWidth,d.w+34)-(narrow?16:40))/d.w,fitH=(innerHeight-(narrow?190:185))/d.h,fit=Math.min(1,fitW,narrow?fitW:fitH);return{d,fit,k:certZ==null?fit:certZ};}
function fitCert(){
  const{d,k}=certScaleK();
  document.querySelector(".certwrap").style.maxWidth=(d.w+34)+"px";
  const sz=$("certSizer");sz.style.width=Math.round(d.w*k)+"px";sz.style.height=Math.round(d.h*k)+"px";
  const sc=$("certScale");sc.style.width=d.w+"px";sc.style.height=d.h+"px";sc.style.transform=`scale(${k})`;
  const maxH=Math.max(260,innerHeight-(innerWidth<=600?190:160));
  document.querySelector(".certview").style.height=Math.min(Math.round(d.h*k)+16,maxH)+"px";
  $("cZoomVal").textContent=certZ==null?"Fit":Math.round(k*100)+"%";
}
function certZoom(f){const{k}=certScaleK();certZ=Math.min(2,Math.max(.2,+(k*f).toFixed(3)));fitCert();}
$("cZoomIn").onclick=()=>certZoom(1.25);$("cZoomOut").onclick=()=>certZoom(.8);$("cFit").onclick=()=>{certZ=null;fitCert();};
async function openDoc(st,yr,kind,preview=false,verified=false){
  yr=yr||{year:st.year};
  if(kind==="cert"&&!isEligible(st))return toast("Certificates are available only after all 7 programs are completed with a Pass or better.",true,3500);
  if(kind==="award"&&!st.bestAward)return toast("This student is not currently eligible for an outstanding-performance award.",true,3500);
  cur={st,yr,kind,preview};
  $("cert").className=kind==="stmt"?"port":kind==="award"?"land award":"land t"+tplNum(yr.template);certZ=null;
  $("cert").innerHTML=kind==="cert"?certHTML(st,yr):kind==="award"?awardHTML(st,yr):stmtHTML(st,yr);
  $("verBanner").classList.toggle("hidden",!verified);
  const staff=!!S&&["Main Admin","Admin","Tutor"].includes(S.role);
  const studentCert=kind==="cert"&&!staff&&!preview&&!verified;
  const viewOnly=preview||studentCert||verified;
  $("certModal").classList.toggle("screenshot-protected",studentCert);
  $("certModal").classList.toggle("verified-view",verified);
  $("certModal").classList.toggle("certificate-preview",preview);
  $("cImg").classList.toggle("hidden",viewOnly);
  $("cPdf").classList.toggle("hidden",viewOnly);
  $("cPrint").classList.toggle("hidden",viewOnly);
  $("pageStyle").textContent=`@page{size:A4 ${DIMS[kind].page};margin:0}`;
  const sw=$("cSwitch");sw.classList.toggle("hidden",!(kind==="award"?!!st.bestAward:isEligible(st)));sw.textContent=kind==="stmt"?"🎓 Certificate":"📋 Statement of Result";
  if(viewOnly)$("cSwitch").classList.add("hidden");
  $("certModal").classList.remove("hidden");fitCert();
  fitName();
}
/* long names shrink to stay on one line */
function fitName(){
  const n=$("cert").querySelector(".nm");if(!n)return;
  n.style.whiteSpace="nowrap";n.style.fontSize="";
  const max=n.parentElement.clientWidth*.96;
  for(let size=parseFloat(getComputedStyle(n).fontSize);n.offsetWidth>max&&size>20;)n.style.fontSize=(--size)+"px";
}
addEventListener("resize",()=>{if(!$("certModal").classList.contains("hidden"))fitCert();});
$("certModal").addEventListener("contextmenu",e=>{
  if($("certModal").classList.contains("screenshot-protected"))e.preventDefault();
});
addEventListener("keydown",e=>{
  if($("certModal").classList.contains("screenshot-protected")&&(e.key==="PrintScreen"||e.key==="Meta"||e.key==="Control"))e.preventDefault();
});
$("cSwitch").onclick=()=>openDoc(cur.st,cur.yr,cur.kind==="stmt"?"cert":"stmt");
$("cClose").onclick=()=>{
  $("certModal").classList.add("hidden");
  if($("certModal").classList.contains("verified-view"))history.replaceState(null,"",location.pathname);
};
/* Opened from a document verification link. */
async function showVerification(type,code){
  try{
    const d=await api("verify",{type,code});
    openDoc(d.student,d.year,d.type,false,true);
  }catch(x){
    await dialog({type:"error",title:"Not verified",message:x.message});
    history.replaceState(null,"",location.pathname);
  }
}
$("cPrint").onclick=()=>{document.body.classList.add("cert-printing");$("certScale").style.transform="none";document.querySelector(".certview").style.height="auto";print();setTimeout(()=>{document.body.classList.remove("cert-printing");fitCert();},300);};
async function snap(){
  await need("html2canvas");
  const el=$("cert"),w=$("certScale"),t=w.style.transform;w.style.transform="none";
  await Promise.all([...el.querySelectorAll("img")].map(i=>i.complete?1:new Promise(r=>{i.onload=i.onerror=r;})));
  try{return await html2canvas(el,{scale:/Android|iPhone|iPad|iPod/i.test(navigator.userAgent)?2:3,backgroundColor:"#ffffff",useCORS:true});}finally{w.style.transform=t;}
}
const fname=()=>(cur.kind==="cert"?"Certificate_":cur.kind==="award"?"Outstanding_Performance_":"Statement_")+String(cur.st.id).replace(/[^\w-]/g,"_")+"_"+cur.st.year;
$("cImg").onclick=()=>busy($("cImg"),async()=>{try{const c=await snap();await saveFile(await canvasBlob(c),fname()+".png");}catch(x){toast("Could not create image: "+x.message,true);}});
$("cPdf").onclick=()=>busy($("cPdf"),async()=>{try{
  await need("pdf");
  const c=await snap(),land=cur.kind!=="stmt",d=new jspdf.jsPDF({unit:"mm",format:"a4",orientation:land?"landscape":"portrait"});
  d.addImage(c.toDataURL("image/jpeg",.95),"JPEG",0,0,land?297:210,land?210:297);await saveFile(d.output("blob"),fname()+".pdf");
}catch(x){toast("Could not create PDF: "+x.message,true);}});

async function bulkDocumentPdf(kind){
  const yf=$("yearFilter").value;
  let list=students.filter(s=>!yf||s.year===yf);
  if(kind==="cert"){list=list.filter(s=>isEligible(s));if(!list.length)return toast("No eligible certificates for the selected year.",true);}
  if(!list.length)return toast("No documents for the selected year.",true);
  const land=kind==="cert";
  await need("pdf","html2canvas");
  const d=new jspdf.jsPDF({orientation:land?"landscape":"portrait",unit:"mm",format:"a4"});
  try{
    for(let i=0;i<list.length;i++){
      const s=list[i];
      await openDoc(s,yrRec(s.year),kind);
      await new Promise(r=>setTimeout(r,80));
      const c=await snap();
      if(i>0)d.addPage("a4",land?"landscape":"portrait");
      const pageW=d.internal.pageSize.getWidth(),pageH=d.internal.pageSize.getHeight();
      d.addImage(c.toDataURL("image/jpeg",.92),"JPEG",0,0,pageW,pageH);
    }
  }finally{$("certModal").classList.add("hidden");}
  await saveFile(d.output("blob"),`AHS_${kind==="cert"?"Certificates":"Statements"}_${yf||"All_Years"}.pdf`);
}
$("bulkStatements").onclick=()=>busy($("bulkStatements"),()=>bulkDocumentPdf("stmt").catch(x=>toast(x.message,true)));
$("bulkCertificates").onclick=()=>busy($("bulkCertificates"),()=>bulkDocumentPdf("cert").catch(x=>toast(x.message,true)));

/* ---------- install as app (PWA) ---------- */
let deferred=null;
const standalone=matchMedia("(display-mode: standalone)").matches||navigator.standalone;
if("serviceWorker" in navigator&&location.protocol!=="file:"){
  let registration=null,reloadingForUpdate=false,updatePending=false;
  const hasUnsavedProfile=()=>{
    if(page!=="profile")return false;
    return [...$("p-profile").querySelectorAll("input")].some(input=>input.type==="file"?input.files.length>0:input.type==="password"?!!input.value:input.value!==input.defaultValue);
  };
  applyPendingAppUpdate=()=>{
    if(!updatePending||reloadingForUpdate||document.visibilityState!=="visible")return;
    if(document.querySelector(".modal:not(.hidden)")||hasUnsavedProfile())return;
    reloadingForUpdate=true;
    location.reload();
  };
  const checkForAppUpdate=()=>{
    if(!registration||!navigator.onLine)return;
    registration.update().catch(error=>console.warn("AHS service worker update check failed.",error));
  };
  navigator.serviceWorker.addEventListener("message",event=>{
    if(!event.data||event.data.type!=="AHS_UPDATE_ACTIVATED")return;
    if(event.ports&&event.ports[0])event.ports[0].postMessage("AHS_UPDATE_HANDLED");
    updatePending=true;
    applyPendingAppUpdate();
  });
  ["modal","certModal"].forEach(id=>new MutationObserver(applyPendingAppUpdate).observe($(id),{attributes:true,attributeFilter:["class"]}));
  document.addEventListener("focusout",()=>setTimeout(applyPendingAppUpdate,0));
  addEventListener("load",()=>{
    navigator.serviceWorker.register("./sw.js",{updateViaCache:"none"}).then(reg=>{
      registration=reg;
      checkForAppUpdate();
      setInterval(()=>{if(document.visibilityState==="visible"){checkForAppUpdate();applyPendingAppUpdate();}},60000);
      document.addEventListener("visibilitychange",()=>{if(document.visibilityState==="visible"){checkForAppUpdate();applyPendingAppUpdate();}});
      addEventListener("online",checkForAppUpdate);
    }).catch(error=>console.error("AHS service worker registration failed.",error));
  });
}
addEventListener("beforeinstallprompt",e=>{e.preventDefault();deferred=e;});
addEventListener("appinstalled",()=>{deferred=null;document.querySelectorAll(".installBtn").forEach(b=>b.classList.add("hidden"));toast("AHS app installed!");});
if(!standalone)document.querySelectorAll(".installBtn").forEach(b=>{b.classList.remove("hidden");b.onclick=async e=>{
  e.preventDefault();closeMenu();
  if(!deferred)return toast("Native installation isn't available in this browser right now. Use a supported browser over HTTPS, and make sure the app isn't already installed.",true);
  const prompt=deferred;deferred=null;
  try{await prompt.prompt();await prompt.userChoice;}
  catch(error){console.error("AHS native install prompt failed.",error);toast("The browser couldn't open the native install prompt. Please try again later.",true);}
};});
