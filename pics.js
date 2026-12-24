"use strict";
async function setPics(show){
  if(Office.context.document.mode!==Office.DocumentMode.ReadWrite)throw Error("edit");
  const focus=await Excel.run(async ctx=>{
    const book=ctx.workbook,sh=book.worksheets.getActiveWorksheet();
    sh.load("name");
    const header=sh.getRange("A1:D1").load("values");
    const used=sh.getRange("B:B").getUsedRangeOrNullObject(true).load("rowIndex,rowCount");
    const active=book.getActiveCell().load("rowIndex,columnIndex");
    await ctx.sync();
    const h=header.values[0];
    const unique=/^Unique [(][0-9]+[)]$/.test(sh.name);
    const review=unique&&h[1]==="Name"&&h[2]==="Valid/Invalid/check";
    const master=(unique||sh.name==="Masterlist")&&h[1]==="Response ID"&&h[3]==="Name";
    if(used.isNullObject||h[0]!=="Photo"||!(review||master))throw Error("sheet");
    const end=used.rowIndex+used.rowCount;
    if(show||active.columnIndex===0)sh.getRange("B"+(active.rowIndex+1)).select();
    sh.getRange("A:A").columnHidden=!show;
    if(end>1)sh.getRange("A2:A"+end).format.rowHeight=show?153:24;
    await ctx.sync();
    return show?{sheet:sh.name,row:active.rowIndex+1}:null;
  });
  if(focus){
    await new Promise(resolve=>setTimeout(resolve,150));
    await Excel.run(async ctx=>{
      const sh=ctx.workbook.worksheets.getItem(focus.sheet);
      sh.getRange("A"+focus.row).select();
      await ctx.sync();
    });
  }
}
function report(state){
  return new Promise(resolve=>{
    let dialog,done=false,timer;
    function finish(){
      if(done)return;
      done=true; clearTimeout(timer);
      if(dialog)try{dialog.close();}catch(_){}
      resolve();
    }
    timer=setTimeout(finish,6000);
    Office.context.ui.displayDialogAsync(new URL("pics.html?status="+state,location.href).href,
      {height:12,width:24,displayInIframe:true},r=>{
        if(r.status!==Office.AsyncResultStatus.Succeeded)return finish();
        dialog=r.value;
        if(done){dialog.close();return;}
        dialog.addEventHandler(Office.EventType.DialogEventReceived,finish);
        dialog.addEventHandler(Office.EventType.DialogMessageReceived,finish);
      });
  });
}
async function runPics(event,show){
  try{
    let state=show?"shown":"hidden";
    try{await setPics(show);}catch(e){state=["edit","sheet"].includes(e.message)?e.message:"failed";}
    if(state!=="shown"&&state!=="hidden")await report(state);
  }finally{event.completed();}
}
function showPics(event){return runPics(event,true);}
function hidePics(event){return runPics(event,false);}
const state=new URLSearchParams(location.search).get("status");
if(state){
  const messages={requested:"Request saved. Check the sheet after Power Automate finishes.",pending:"A request is already pending. Retry in five minutes.",wrong:"Open the permanent master worksheet in Editing mode.",shown:"Pics shown",hidden:"Pics hidden",edit:"Editing access required",sheet:"Open the Unique sheet",failed:"Could not change photos. Check workbook access."};
  document.getElementById("message").textContent=messages[state]||"LKY Tools";
  Office.onReady(()=>setTimeout(()=>Office.context.ui.messageParent("close"),state==="shown"||state==="hidden"?1050:3200));
}else{
  Office.actions.associate("regenerate",event=>requestReview("regenerate",event)); Office.actions.associate("eligibility",event=>requestReview("eligibility",event)); Office.actions.associate("showPics",showPics);
  Office.actions.associate("hidePics",hidePics);
  Office.onReady(()=>{});
}


async function requestReview(action,event){
 try{
  await Excel.run(async ctx=>{
   const book=ctx.workbook;
   const sheets=book.worksheets.load('items/name');
   await ctx.sync();
   const sheet=sheets.items.find(s=>/^Unique \(\d+\)$/.test(s.name));
   if(!sheet||sheets.items.length!==2||!sheets.items.some(s=>/^Total \(\d+\)$/.test(s.name)))throw Error('layout');
   const headers=sheet.getRange('A1:N1').load('values');
   const props=book.properties.custom;
   const pending=props.getItemOrNullObject('LKYRequest').load('value');
   await ctx.sync();
   if(headers.values[0][13]!=="Response ID"||headers.values[0][2]!=="Valid/Invalid/check")throw Error("layout");if(!pending.isNullObject&&pending.value&&Date.now()-JSON.parse(pending.value).at<300000)throw Error("pending");
   props.add('LKYRequest',JSON.stringify({action,id:crypto.randomUUID(),at:Date.now()}));
   await ctx.sync();
  });
  await report('requested');
 }catch(e){await report(e.message==='pending'?'pending':'wrong');}finally{event.completed();}
}


