/* ---------- tutor grade approval ---------- */
function setPending(n){
  $("pendingDot").textContent=n;$("pendingDot").classList.toggle("hidden",!n);
}
function showPending(d){
  $("tutorApproval").checked=d.approval;setPending(d.list.length);
  $("pendingBar").classList.toggle("hidden",!d.list.length);
  $("pendingCount").textContent=`${d.list.length} grade(s) waiting`;
  $("pendingBody").innerHTML=d.list.map(x=>`<tr><td>${esc(x.at)}</td><td>${esc(x.by)}</td><td>${esc(x.name)}<br><small class="muted">${esc(x.studentId)}</small></td><td>${esc(x.year)}</td><td>${esc(x.program)}</td><td><b>${esc(x.score===""?"Clear":x.score)}</b>${x.reference!==""?` <small>ref ${esc(x.reference)}</small>`:""}</td><td><button class="ico" data-a="1" data-id="${esc(x.id)}">✅ Approve</button><button class="ico" data-a="0" data-id="${esc(x.id)}">✖ Reject</button></td></tr>`).join("")||`<tr><td colspan="7" class="center muted">Nothing is waiting for approval.</td></tr>`;
}
async function loadPending(){if(S.role!=="Main Admin")return;const d=await guard(()=>api("pendingGrades"));if(d)showPending(d);}
const review=(ids,approve)=>guard(async()=>{showPending(await api("reviewPending",{ids,approve}));toast(approve?"Grade approved.":"Grade rejected.");});
$("pendingBody").onclick=e=>{const b=e.target.closest("button");if(!b)return;b.disabled=true;review([b.dataset.id],b.dataset.a==="1");};
$("approveAll").onclick=()=>confirmBox("Approve all waiting grades?",()=>review([...$("pendingBody").querySelectorAll('[data-a="1"]')].map(b=>b.dataset.id),true));
$("tutorApproval").onchange=()=>guard(async()=>{try{showPending(await api("setTutorApproval",{on:$("tutorApproval").checked}));}catch(x){$("tutorApproval").checked=!$("tutorApproval").checked;throw x;}});

/* ---------- recycle bin ---------- */
function showBin(list){
  $("emptyBin").disabled=!list.length;
  $("binBody").innerHTML=list.map(x=>`<tr><td>${esc(x.name)}<br><small class="muted">${esc(x.id)}</small></td><td>${esc(x.year)}</td><td>${esc(x.at)}</td><td>${esc(x.by)}</td><td>${x.daysLeft}</td><td><button class="ico" data-a="r" data-id="${esc(x.binId)}">♻️ Restore</button><button class="ico" data-a="d" data-id="${esc(x.binId)}">🗑️ Delete forever</button></td></tr>`).join("")||`<tr><td colspan="6" class="center muted">The recycle bin is empty.</td></tr>`;
}
async function loadBin(){$("binBody").innerHTML=`<tr><td colspan="6" class="center muted">Loading…</td></tr>`;const d=await guard(()=>api("recycleBin"));if(d)showBin(d);}
$("binBody").onclick=e=>{
  const b=e.target.closest("button");if(!b)return;const binId=b.dataset.id;
  if(b.dataset.a==="r")guard(async()=>{b.disabled=true;try{showBin(await api("restoreStudent",{binId}));toast("Record restored.");}finally{b.disabled=false;}});
  else confirmBox("Delete this record for good? This cannot be undone.",()=>guard(async()=>showBin(await api("purgeBin",{binId}))));
};
$("emptyBin").onclick=()=>confirmBox("Empty the recycle bin? All records in it are deleted for good.",()=>guard(async()=>{showBin(await api("purgeBin"));toast("Recycle bin emptied.");}));

/* ---------- phone navigation ---------- */
document.querySelectorAll("#tabbar button[data-p]").forEach(b=>b.onclick=()=>nav(b.dataset.p));
$("tabMenu").onclick=()=>$("menuBtn").click();

/* the Android back button closes what is open before it leaves the app */
function goBack(){
  const open=id=>!$(id).classList.contains("hidden");
  if(open("dlg")&&dlgClose){dlgClose(false);return true;}
  if(open("certModal")){$("cClose").click();return true;}
  if(open("modal")){closeModal();return true;}
  if($("sidebar").classList.contains("open")){closeMenu();return true;}
  if(open("v-app")&&page!=="home"){nav("home");return true;}
  if(open("v-register")){view("v-login");return true;}
  if(open("v-student")){$("stBack").click();return true;}
  if(open("v-login")){view("v-landing");return true;}
  return false;
}
let guarded=false;
const arm=()=>{if(!guarded){guarded=true;history.pushState({ahs:1},"");}};
addEventListener("pointerdown",arm,{passive:true});
addEventListener("popstate",()=>{if(!guarded)return;guarded=false;if(goBack())arm();else history.back();});

/* wide tables turn into cards on phones: each cell carries its column name */
document.querySelectorAll("table.tbl").forEach(table=>{
  const body=table.tBodies[0];if(!body||!table.tHead||table.closest(".performance-report"))return;
  table.classList.add("cards");
  const label=()=>{
    const heads=[...table.tHead.rows[0].cells].map(c=>c.textContent);
    for(const row of body.rows)[...row.cells].forEach((c,i)=>{c.dataset.label=c.colSpan>1?"":heads[i]||"";});
  };
  new MutationObserver(label).observe(body,{childList:true});label();
});

/* save battery while the app is in the background */
document.addEventListener("visibilitychange",()=>{
  const shown=["v-landing","v-login","v-register","v-student","v-app"].find(id=>!$(id).classList.contains("hidden"));
  if(document.hidden){Slides.stop();["loginSlides","registerSlides","studentSlides","appSlides"].forEach(AuthSlides.stop);}
  else if(shown){
    if(shown==="v-landing")Slides.start();
    else if(shown!=="v-app"||innerWidth>900)AuthSlides.start({"v-login":"loginSlides","v-register":"registerSlides","v-student":"studentSlides","v-app":"appSlides"}[shown]);
    if(shown==="v-app"&&S&&Date.now()-studentsAt>120000)refreshAll();
  }
});
