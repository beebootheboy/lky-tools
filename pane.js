"use strict";
const el=id=>document.getElementById(id);
const message=s=>{el("status").textContent=s;};
let generation=0;
function errorText(e) {
  return e && e.name==="Error" && !("debugInfo" in e) ? e.message : "Excel could not complete this action. Check access and try again.";
}
function zoom() {
  const v=Number((/** @type {HTMLInputElement} */(el("scale"))).value);
  el("percent").textContent=v+"%";
  const frame=el("frame"), image=el("picture");
  const pos=(frame.scrollLeft+frame.clientWidth/2)/Math.max(1,frame.scrollWidth);
  const top=(frame.scrollTop+frame.clientHeight/2)/Math.max(1,frame.scrollHeight);
  image.style.width=v+"%";
  frame.scrollLeft=pos*frame.scrollWidth-frame.clientWidth/2;
  frame.scrollTop=top*frame.scrollHeight-frame.clientHeight/2;
}
function resetZoom(){(/** @type {HTMLInputElement} */(el("scale"))).value="100";zoom();}
function clearPreview(){
  el("picture").hidden=true;el("picture").removeAttribute("src");
  el("placeholder").hidden=false;el("caption").textContent="Photo zoom";
  el("row").textContent="Select an applicant in Excel.";
}
async function refresh(){
  const token=++generation;clearPreview();message("Loading selected row…");
  try{
    const item=await LKY.photo();
    if (generation!==token) return;
    el("caption").textContent=item.name || "Applicant";
    el("row").textContent="Masterlist · Row "+item.row;
    el("picture").setAttribute("src",item.src);el("picture").hidden=false;el("placeholder").hidden=true;
    resetZoom();message("Zoom changes only your preview.");
  }catch(e){if(generation===token)message(errorText(e));}
}
function switchPane(find){
  generation++;clearPreview();message("");
  el("lookup").hidden=!find;el("portrait").hidden=find;
  el("finder").setAttribute("aria-pressed",String(find));el("viewer").setAttribute("aria-pressed",String(!find));
  if(find)el("term").focus();else {el("results").replaceChildren();(/** @type {HTMLInputElement} */(el("term"))).value="";refresh();}
}
async function search(event){
  event.preventDefault();
  const token=++generation;el("results").replaceChildren();message("Searching…");
  try{
    const hits=await LKY.find((/** @type {HTMLInputElement} */(el("term"))).value);
    if(token!==generation)return;
    message(hits.length===30?"Showing the first 30 matches.":hits.length+" matches");
    for(const hit of hits){
      const b=document.createElement("button");b.className="result";
      b.textContent=(hit.name || "Applicant")+" · Row "+hit.row;
      b.onclick=async()=>{try{await LKY.select(hit);switchPane(false);}catch(e){message(errorText(e));}};
      el("results").appendChild(b);
    }
  }catch(e){message(errorText(e));}
}
el("scale").oninput=zoom;el("reset").onclick=resetZoom;
Office.onReady(async info=>{
  if(info.host!==Office.HostType.Excel){message("Open this pane in Excel.");return;}
  el("refresh").onclick=refresh;
  el("viewer").onclick=()=>switchPane(false);
  el("finder").onclick=()=>switchPane(true);
  el("files").onclick=async()=>{try{await LKY.goFiles();}catch(e){message(errorText(e));}};
  el("query").onsubmit=search;
  switchPane(new URLSearchParams(location.search).get("view")==="find");
  try {
    await Excel.run(async ctx=>{
      ctx.workbook.onSelectionChanged.add(async()=>{if(!el("portrait").hidden)await refresh();});
      await ctx.sync();
    });
  }catch(_){/* Load selected row remains available. */}
});
