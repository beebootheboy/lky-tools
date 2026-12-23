"use strict";
function batches(types, files, show, start) {
  const groups = new Map();
  let first=0, previous;
  for(let i=0;i<=files.length;i++){
    const lines=i<files.length ? Math.max(...files[i].map(v=>String(v||"").split("\n").length)) : 0;
    const height=i===files.length ? -1 : Math.max(show && types[i][0]!=="Empty" ? 153 : 24,Math.min(400,18*lines+8));
    if(height!==previous){
      if(i>0){
        if(!groups.has(previous)) groups.set(previous,[]);
        const a=start+first,b=start+i-1;
        groups.get(previous).push(a===b?"A"+a:"A"+a+":A"+b);
      }
      first=i; previous=height;
    }
  }
  return groups;
}
async function setPics(show) {
  if(Office.context.document.mode!==Office.DocumentMode.ReadWrite) throw Error("edit");
  let sheetName="";const focusRow=await Excel.run(async ctx=>{
    const book=ctx.workbook, sh=book.worksheets.getActiveWorksheet();
    sh.load("name");
    const header=sh.getRange("A1:AV1").load("values");
    const active=book.getActiveCell().load("rowIndex,columnIndex");
    const col=sh.getRange("A:A").load("columnHidden");
    const layout=sh.getRange("A1").format.load("columnWidth");
    const used=sh.getRange("B:B").getUsedRangeOrNullObject(true).load("rowIndex,rowCount");
    await ctx.sync();
    sheetName=sh.name;const h=header.values[0];
    const review=/^Unique \(\d+\)$/.test(sh.name)&&h[0]==="Photo"&&h[1]==="Name"&&h[2]==="Valid/Invalid/check"&&h[13]==="Response ID"&&h[47]==="Remarks";
    if((!review&&(!(sh.name==="Masterlist"||/^Unique \(\d+\)$/.test(sh.name))||h[0]!=="Photo"||h[1]!=="Response ID"||h[3]!=="Name"||h[43]!=="RepeatApplicant"))||used.isNullObject)throw Error("sheet");
    const end=used.rowIndex+used.rowCount;
    const changing=col.columnHidden===show || (show && Math.abs(layout.columnWidth-122)>1);
    if(changing){
      if(end>1){
        const photos=sh.getRange("A2:A"+end);
        if(show)photos.load("valueTypes"); if(show&&review)sh.shapes.load("items/name");
        const files=sh.getRange((review?"K2:M":"AK2:AM")+end).load("values");
        await ctx.sync();
        const types=show?photos.valueTypes.map(x=>x.slice()):null; if(show&&review) for(const shape of sh.shapes.items){const m=/^LKY_photo_(\d+)$/.exec(shape.name);if(m&&types[+m[1]-1]) types[+m[1]-1][0]="Image";} const groups=batches(types,files.values,show,2);
        for(const [height,ranges] of groups){
          for(let i=0;i<ranges.length;i+=200){
            const part=ranges.slice(i,i+200);
            const area=part.length===1?sh.getRange(part[0]):sh.getRanges(part.join(","));
            area.format.rowHeight=height;
          }
        }
        if(show&&!review){
          const grid=sh.getRange("A2:AR"+end).format.borders;
          for(const side of ["EdgeTop","EdgeBottom","EdgeLeft","EdgeRight","InsideVertical","InsideHorizontal"]){
            if(side==="InsideHorizontal" && end===2)continue;
            const line=grid.getItem(side);
            line.style=Excel.BorderLineStyle.continuous;
            line.weight=Excel.BorderWeight.thin;
            line.color="#D0D5D9";
          }
          photos.format.horizontalAlignment=Excel.HorizontalAlignment.center;
          photos.format.verticalAlignment=Excel.VerticalAlignment.center;
        }
      }
      col.columnHidden=!show;
      if(show)col.format.columnWidth=122;
    } else if(!show) return;
    if(show){
      const row=active.rowIndex+1;
      // A horizontal scroll can leave the active cell in A off screen.
      // Commit the unhide and a distinct selection before navigating back.
      if(active.columnIndex===0 || changing){
        sh.getRange("B"+row).select();
        await ctx.sync();
        return row;
      }
      sh.getRange("A"+row).select();
    }
    await ctx.sync();
  });
  if(focusRow){
    await new Promise(resolve=>setTimeout(resolve,150));
    await Excel.run(async ctx=>{
      ctx.workbook.worksheets.getItem(sheetName).getRange('A'+focusRow).select();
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
    await report(state);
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


