/* ---------- yearly report and analysis (Main Admin) ---------- */
let reportData=null;
async function loadReports(){
  if(S.role!=="Main Admin")return;
  if(!YR.length){const y=await guard(()=>api("yearsFull"));if(y)YR=y;}
  const sel=$("reportYear"),old=sel.value,now=String(new Date().getFullYear());
  sel.innerHTML=YR.map(y=>`<option>${esc(y.year)}</option>`).join("")+`<option>All Years</option>`;
  sel.value=[...sel.options].some(o=>o.value===old)?old:(YR.find(y=>y.year===now)?.year||YR[0]?.year||"All Years");
  await renderReport();
}
async function renderReport(){
  const year=$("reportYear").value;
  if(!reportData||reportData.year!==year){reportData=null;$("reportBody").innerHTML=`<div class="skeleton"></div><div class="skeleton"></div><div class="skeleton"></div>`;}
  else drawReport(reportData);
  const d=await guard(()=>api("reportData",{year:year==="All Years"?"":year}));
  if(d&&year===$("reportYear").value){reportData=d;drawReport(d);}
}
/* plain-language findings worked out from the figures */
function findings(d){
  const out=[],recorded=d.programs.filter(p=>p.total);
  if(!d.totalStudents)return ["No student results have been recorded for this period yet."];
  out.push(`<b>${d.eligible} of ${d.totalStudents}</b> students (${d.overallPass}%) qualify for a certificate. The average final grade of qualifying students is <b>${d.average||"not available"}</b>.`);
  if(recorded.length){
    const by=recorded.slice().sort((a,b)=>b.average-a.average),best=by[0],worst=by[by.length-1];
    out.push(by.length>1&&best.average!==worst.average?`<b>${esc(best.short)}</b> is the strongest program (average ${best.average}); <b>${esc(worst.short)}</b> is the weakest (average ${worst.average}).`:`Programs are level, with an average of ${best.average}.`);
    const low=recorded.filter(p=>p.percentage<75);
    if(low.length)out.push(`Extra teaching is advised for <b>${low.map(p=>`${esc(p.short)} (${p.percentage}% pass)`).join(", ")}</b>.`);
  }
  if(d.withFail)out.push(`<b>${d.withFail}</b> student(s) scored below ${PASS_MARK} in at least one program and need a reference exam.`);
  const missing=d.programs.reduce((a,p)=>a+p.missing,0);
  if(missing)out.push(`<b>${missing}</b> score(s) have not been entered yet.`);
  const t=d.trend;
  if(t.length>1){
    const i=d.year==="All Years"?t.length-1:t.findIndex(x=>x.year===d.year);
    if(i>0){const diff=t[i].passRate-t[i-1].passRate;out.push(`Compared with ${t[i-1].year}, the pass rate in ${t[i].year} ${diff>0?`rose by <b>${diff} points</b>`:diff<0?`fell by <b>${-diff} points</b>`:"did not change"}.`);}
  }
  return out;
}
const rTable=(head,rows,empty)=>`<div class="academic-tablewrap"><table class="academic-table"><thead><tr>${head.map(h=>`<th>${h}</th>`).join("")}</tr></thead><tbody>${rows||`<tr><td colspan="${head.length}" class="center muted">${empty}</td></tr>`}</tbody></table></div>`;
const rSection=(title,note,body)=>`<section class="report-section"><div class="report-section-title"><h3>${title}</h3><span>${note}</span></div>${body}</section>`;
function drawReport(d){
  const g=d.grades,parts=[["Distinction",g.Distinction,"#15803d"],["Credit",g.Credit,"#1d4ed8"],["Pass",g.Pass,"#c9a227"],["Not yet qualified",d.incomplete,"#b91c1c"]];
  let at=0;
  const stops=parts.map(([,n,c])=>{const from=at;at+=d.totalStudents?n/d.totalStudents*100:0;return `${c} ${from}% ${at}%`;}).join(",");
  const attention=d.attention.slice(0,50);
  $("reportBody").innerHTML=`<article class="academic-report">
  <header class="academic-report-header"><img src="${esc(CONFIG.LOGO)}" alt=""><div><h1>${esc(CONFIG.SCHOOL)}</h1><p>${esc(CONFIG.HOSPITAL)}</p><h2>${esc(CONFIG.PROGRAM)}</h2></div><div class="report-date"><span>PERFORMANCE ANALYSIS</span><b>${esc(d.year)}</b></div></header>
  <div class="academic-report-rule"></div>
  <section class="report-summary"><div><small>Students</small><b>${d.totalStudents}</b></div><div><small>Certificate eligible</small><b>${d.eligible}</b></div><div><small>Average final grade</small><b>${d.average||"—"}</b></div><div class="accent"><small>Overall pass rate</small><b>${d.overallPass}%</b></div></section>
  ${rSection("Key findings","Worked out from recorded scores",`<ul class="findings">${findings(d).map(x=>`<li>${x}</li>`).join("")}</ul>`)}
  <div class="report-two">
  ${rSection("Grade distribution",d.totalStudents+" students",`<div class="donut-wrap"><div class="donut" style="background:conic-gradient(${d.totalStudents?stops:"#e2e8f0 0 100%"})"><span>${d.overallPass}%</span></div><ul class="legend">${parts.map(([n,v,c])=>`<li><i style="background:${c}"></i>${n}<b>${v}</b></li>`).join("")}</ul></div>`)}
  ${rSection("Average score by program","Out of 100",`<div class="hbars">${d.programs.map(p=>`<div><span>${esc(p.short)}</span><em><i style="width:${p.average}%"></i></em><b>${p.total?p.average:"—"}</b></div>`).join("")}</div>`)}
  </div>
  ${rSection("Program analysis",`Pass mark ${PASS_MARK}`,rTable(["Program","Recorded","Average","Highest","Lowest","Distinction","Credit","Pass","Fail","Missing","Pass rate"],
    d.programs.map(p=>`<tr><td><b>${esc(p.name)}</b></td><td>${p.total}</td><td>${p.total?p.average:"—"}</td><td>${p.total?p.high:"—"}</td><td>${p.total?p.low:"—"}</td><td>${p.distinction}</td><td>${p.credit}</td><td>${p.passOnly}</td><td>${p.failed}</td><td>${p.missing}</td><td><span class="pass-rate ${p.total&&p.percentage<75?"low":""}">${p.total?p.percentage+"%":"—"}</span></td></tr>`).join(""),""))}
  ${rSection("Top students","Highest final average",rTable(["Rank","Student ID","Name","Final average"],d.top.map(s=>`<tr><td><span class="rank-badge">${s.rank}</span></td><td>${esc(s.id)}</td><td><b>${esc(s.name)}</b></td><td><b>${s.average}</b></td></tr>`).join(""),"No student has qualified yet."))}
  ${rSection("Students needing attention",d.attention.length+" student(s)",rTable(["Student","Year","Below pass mark","Not yet graded"],attention.map(a=>`<tr><td><b>${esc(a.name)}</b><br><small>${esc(a.id)}</small></td><td>${esc(a.year)}</td><td class="score-fail">${esc(a.failed.join(", ")||"—")}</td><td>${esc(a.missing.join(", ")||"—")}</td></tr>`).join(""),"Every student has qualified.")+(d.attention.length>50?`<p class="muted center">Showing the first 50. Save the PDF for the full list.</p>`:""))}
  ${d.trend.length?rSection("Year by year","All recorded years",rTable(["Year","Students","Eligible","Average","Pass rate"],d.trend.map(t=>`<tr><td><b>${esc(t.year)}</b></td><td>${t.students}</td><td>${t.eligible}</td><td>${t.average||"—"}</td><td><div class="trend"><em><i style="width:${t.passRate}%"></i></em>${t.passRate}%</div></td></tr>`).join(""),"")):""}
  <section class="print-program-list"><h3>Print a program list</h3><div class="program-print-actions">${d.programs.map(p=>`<button class="btn ghost print-program" data-program="${esc(p.short)}">🖨️ ${esc(p.short)}</button>`).join("")}</div></section>
  </article>`;
  document.querySelectorAll(".print-program").forEach(b=>b.onclick=()=>printProgramList(b.dataset.program,d.year==="All Years"?"":d.year));
}
$("reportYear").onchange=renderReport;
const reportReady=()=>reportData&&reportData.year===$("reportYear").value;
$("printReport").onclick=()=>{
  if(!reportReady())return toast("Please wait for the report to finish loading.",true);
  $("pageStyle").textContent="@page{size:A4 portrait;margin:10mm}";
  document.body.classList.add("report-printing");
  const clean=()=>{document.body.classList.remove("report-printing");removeEventListener("afterprint",clean);};
  addEventListener("afterprint",clean);
  setTimeout(()=>window.print(),100);
};
$("reportPdf").onclick=()=>busy($("reportPdf"),async()=>{try{
  if(!reportReady())throw new Error("Please wait for the report to finish loading.");
  await need("pdf");
  const d=reportData,doc=new jspdf.jsPDF({unit:"mm",format:"a4"}),plain=h=>{const e=document.createElement("div");e.innerHTML=h;return e.textContent;};
  let y=15;
  const center=(t,size)=>{doc.setFont("helvetica","bold");doc.setFontSize(size);doc.setTextColor(11,42,91);doc.text(t,105,y,{align:"center"});y+=size*.5;};
  center(CONFIG.SCHOOL,15);center(`${CONFIG.HOSPITAL} · ${CONFIG.PROGRAM}`,9);center(`Performance Analysis — ${d.year}`,12);
  const table=(title,head,body)=>{
    if(y>255){doc.addPage();y=15;}
    doc.setFont("helvetica","bold");doc.setFontSize(11);doc.setTextColor(11,42,91);doc.text(title,12,y+5);
    doc.autoTable({startY:y+7,margin:{left:12,right:12},theme:"grid",styles:{fontSize:8,cellPadding:1.8},headStyles:{fillColor:[11,42,91]},head:[head],body});
    y=doc.lastAutoTable.finalY+4;
  };
  table("Summary",["Students","Eligible","Average final grade","Pass rate"],[[d.totalStudents,d.eligible,d.average||"-",d.overallPass+"%"]]);
  table("Key findings",["Finding"],findings(d).map(f=>[plain(f)]));
  table("Grade distribution",["Distinction","Credit","Pass","Not yet qualified"],[[d.grades.Distinction,d.grades.Credit,d.grades.Pass,d.incomplete]]);
  table("Program analysis",["Program","Recorded","Average","High","Low","Fail","Missing","Pass rate"],d.programs.map(p=>[p.short,p.total,p.average,p.high,p.low,p.failed,p.missing,p.percentage+"%"]));
  table("Top students",["Rank","Student ID","Name","Average"],d.top.map(s=>[s.rank,s.id,s.name,s.average]));
  table("Students needing attention",["Student ID","Name","Year","Below pass mark","Not yet graded"],d.attention.map(a=>[a.id,a.name,a.year,a.failed.join(", ")||"-",a.missing.join(", ")||"-"]));
  if(d.trend.length)table("Year by year",["Year","Students","Eligible","Average","Pass rate"],d.trend.map(t=>[t.year,t.students,t.eligible,t.average||"-",t.passRate+"%"]));
  await saveFile(doc.output("blob"),`AHS_Report_${d.year.replace(/\s/g,"_")}.pdf`);
}catch(x){toast("Could not create PDF: "+x.message,true);}});
