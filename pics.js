"use strict";
function attachmentHeight(show,files,objects=0){
  const min=show?153:24;
  let height=Math.max(min,objects>1?8+18*Math.min(21,objects):0);
  for(const {value,width} of files){
    const names=String(value??"").split(/\r\n?|\n/).filter(v=>v.trim());
    if(!names.length)continue;
    let lines=names.length;
    if(!show&&width>0){
      lines=0;
      for(const name of names){
        const limit=Math.max(1,width-10);
        let line="";
        for(const token of name.split(/(?<=[\s_.-])/)){
          if(line&&attachmentWidth(line+token)>limit){lines++;line="";}
          if(attachmentWidth(token)>limit){
            for(const ch of token){
              if(line&&attachmentWidth(line+ch)>limit){lines++;line="";}
              line+=ch;
            }
          }else line+=token;
        }
        lines++;
      }
    }
    height=Math.max(height,lines>1?8+18*lines:24);
  }
  return Math.min(409,height);
}
function attachmentWidth(value){
  if(!attachmentWidth.ctx){
    const ctx=document.createElement("canvas").getContext("2d");
    if(!ctx)return value.length*6.5;
    ctx.font="11pt Arial";
    attachmentWidth.ctx=ctx;
  }
  return attachmentWidth.ctx.measureText(value).width*.75;
}
async function fitAttachments(ctx,sheet,end,show,headers,review){
  if(end<=1)return;
  const cols=[];
  headers.forEach((h,i)=>{
    if(!/^\[attachment\]\s*(Passport Size Photo|Personal Information Attachment|Testimonial & Other Supporting Documents)/i.test(String(h).trim()))return;
    const range=sheet.getRangeByIndexes(1,i,end-1,1);
    range.load("values");
    range.format.load("columnWidth,wrapText");
    cols.push(range);
  });
  const protection=sheet.protection.load("protected,options");
  if(review)sheet.shapes.load("items/name");
  await ctx.sync();
  const counts=new Map();
  if(review)for(const obj of sheet.shapes.items){
    const m=/^LKYdoc_A[KLM](\d+)_(\d+)$/.exec(obj.name);
    if(m)counts.set(+m[1],Math.max(counts.get(+m[1])||0,1+Number(m[2])));
  }
  const data=cols.map(r=>({values:r.values,width:r.format.columnWidth}));
  let last=0,start=2;
  const groups=new Map();
  for(let row=2;row<=end;row++){
    const height=attachmentHeight(show,data.map(d=>({value:d.values[row-2][0],width:d.width})),counts.get(row));
    if(height!==last){
      if(last)groups.get(last).push("A"+start+":A"+(row-1));
      if(!groups.has(height))groups.set(height,[]);
      start=row;last=height;
    }
  }
  groups.get(last).push("A"+start+":A"+end);
  for(const [height,addresses] of groups){
    for(let idx=0;idx<addresses.length;idx+=100){
      const part=addresses.slice(idx,idx+100);
      if(part.length===1)sheet.getRange(part[0]).format.rowHeight=height;
      else sheet.getRanges(part.join(",")).format.rowHeight=height;
    }
  }
  if(!protection.protected||protection.options?.allowFormatCells){
    for(const r of cols)if(r.format.wrapText!==!show)r.format.wrapText=!show;
  }
}

async function setPics(show){
  if(Office.context.document.mode!==Office.DocumentMode.ReadWrite)throw Error("edit");
  const focus=await Excel.run(async ctx=>{
    const book=ctx.workbook,sh=book.worksheets.getActiveWorksheet();
    sh.load("name");
    const header=sh.getRange("A1:AZ1").load("values");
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
    await fitAttachments(ctx,sh,end,show,h,review);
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


