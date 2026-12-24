// guard.mjs
var host = "https://connectiteedu.sharepoint.com";
function resolveFile(raw, name, rid) {
  if (!/^[a-f0-9]{24}$/i.test(rid) || !name || /[\\/\u0000-\u001f]/.test(name)) throw Error("Invalid document");
  const u = new URL(raw), path = decodeURIComponent(u.pathname);
  if (u.origin !== host || u.username || u.password || !path.startsWith("/teams/yh2/Shared Documents/LKY-STEP/Applications/") || /[\\\x00-\x1f]|%[0-9a-f]{2}/i.test(path) || path.split("/").some((x) => x === "." || x === "..")) throw Error("Invalid path");
  const parts = path.split("/").slice(6);
  if (!parts[0] || parts[1] !== rid || parts.length < 3 || parts.at(-1).normalize("NFC") !== name.normalize("NFC")) throw Error("Mismatch");
  const target = new URL("/teams/yh2/_api/web/GetFileByServerRelativePath(decodedurl=@p)/$value", host);
  target.searchParams.set("@p", "'" + path.replaceAll("'", "''") + "'");
  return target.href;
}
function responseId(q, n) {
  const ids = [q, n].filter(Boolean).map((x) => String(x).trim());
  if (!ids.length || new Set(ids).size !== 1 || !/^[a-f0-9]{24}$/i.test(ids[0])) throw Error("Missing or conflicting IDs");
  return ids[0];
}

// pages.js
var $ = (s) => document.querySelector(s);
var main = $("main");
var bar = $("progress");
var tell = (t) => $("footer").textContent = t;
var job;
var zoom = 100;
var auth = true;
let grip=null;
function releaseGrip(e){
  if(!grip || (e?.pointerId!=null && grip.id!==e.pointerId))return;
  const id=grip.id;
  grip=null;
  main.classList.remove('dragging');bend(0);
  if(main.hasPointerCapture(id))main.releasePointerCapture(id);
}
main.addEventListener('pointerdown', e=>{
  if(grip || !e.isPrimary || e.button!==0 || e.pointerType==='touch' || !e.target.closest('img,canvas'))return;
  main.setPointerCapture(e.pointerId);
  grip={id:e.pointerId,x:e.clientX,y:e.clientY,left:main.scrollLeft,top:main.scrollTop};
  main.classList.add('dragging');bend(1);
  e.preventDefault();
});
main.addEventListener('pointermove',e=>{
  if(!grip || grip.id!==e.pointerId)return;
  if(!(e.buttons&1)){releaseGrip(e);return}
  main.scrollLeft=grip.left+grip.x-e.clientX;
  main.scrollTop=grip.top+grip.y-e.clientY;
});
for(const ev of ['pointerup','pointercancel','lostpointercapture'])main.addEventListener(ev,releaseGrip);
main.addEventListener('dragstart',e=>{if(e.target.matches('img,canvas'))e.preventDefault()});
window.addEventListener('blur',releaseGrip);
document.addEventListener('visibilitychange',()=>{if(document.hidden)releaseGrip()});
const poses=["data:image/png;base64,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","data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAC4AAAAuCAYAAABXuSs3AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAhbSURBVGhD7djJT5vpHQfwqdpDpaq3SpXannpopV76D4yaSw/TappMJ0ommoRMnAmBYAe8YmOMA17xvu8bNotjFmNDgGCDAQOGACaYxZgtJoFJk4lGVXupqurrp7KnPfSVenOsOfCRXvk9vP5+f37ex7bsDz64cOHChQsXLly4cKHq3sVUP/7v+TO35HqhX5s+COv2toMKz4pH/tP/vfo7YFbH+u1+rzJxFNG/yQVV0YxJwDweNpM3kz7yasxFvkkEyEZAkcz2KH+X79PY80GFalbF+zU1p6bGZayfZz1dX78Zd5IXMSd5PR0kew4hOejXkOK4G6fjHhzHXdgd0JKcU0TePfWRryfcZLdX/fdFl/RDal7NpIx8w3nUQg6HLHg54cd5sh9bdlFpx9VRGbo47sLxmAs7A9rShp5FTuNOnIw6cDbmIM+80tyG69FPLl269ANq7nuX0rduHj/Wk5OoHWdTAZwnerHrl2FV2YiTqAUv4g4Ux53ID5mRUbfgZNCEYtyJwrAFax5J6blX+s1Bv6Ywr+P9kZr93iQU9MvzGvbftryS0tGwFS/H3Hg15sbhgBobRjZOhgwojlpwFrPhZNSGXFCBQkiO4ogJB8MmrPukpV2/grxL9JDtgPyfaVPbb6gdVTX36NEPM9b2cNYmIuNCGslYBdh/bMBpeQuM2vAqZserJ26cxh04izvw1bgTZ6PWyh04Kt+FERNOho3I9amw5ZGhGHPh9aiZpM2CCLWrqqY6G9rOIjqy6pCSCPMm0iYedkMqnA6Z8ZdJP94m+vAm2Y/zST/OY068mQrg9YQPxSEjinEHXo45cRq1oDBowFaPvHKHjsIakjYL34Y4t35E7auasUf3l/ZD3WTdp0GEfQfzBi5yfhmO+zU4H/Pg7UwErxNhnE2F8DLqwOtxD15PeFF8rEVx1I7TmAPFETOOhkzYGdBgJ6TAbkBKFm0iRBX0X1H7qmak414+55eRrF+HcHMdkupmrNuF2A8qUfBLcBzW48WoEycxFw4GdDjqV+Gwvxv5gBSHQ2bsD2hR6FWiENYiF1Ii16PATo+stO7uJFE56xK1r2qGRXdzz31dZN3djREODVOyRiwbOch5Jci5xdhyd2A7IMNOnwZbATk2nW3YsPOx4RIh65NixdGOrFOInF+CrF+GrKcLW76u0oarg8QljE+pfVUTabuzmAtISdbbjbH2ejyR3MdMdxMyRg7WHUKs2gRYdbThmbMdGYcQGWsrlsxcLJl5WDDzkDJykTZxkbEJsGwTImMRIGPildJaNhlob/qI2lc1fdxb8U13O9nwSDGtpGOqm46n8gakVHQs6luwoGNiXs/EgomDeTMXC2Yu5vQszOqYmDWwMWPgfHuuacaMlomUno05DYuMihv+5RPQfkntqxrHg6vaJQOLLFoFSJbLdc1IqhmYUTMwp2FgTteClJ6JGW0zZvQszJk4mNWzMKNnI6lnI6FjIqlj4Wk3o/I4rW5BUtVMgq13VqldVdVN++TDoXYaSaoYpSlFI6ZVdCS1LUioGUh0P0BK14yUoby6LKTKq27jY97aWjlPmXmYMXIwrWViuvwcPRsTSgYm5XTi5tLo1K6qszRd3xgV0ciIoA5xMQ3jkno8kdZjSnEfKX0z5sxszBlZmLdwkLa1Ys7M+fZF2AWYNXOR1LUgqWdiSv0Qsa4GEuLT/mHh3f0ZtafqdE03PvIzb5Ceh1dLYc4NjAhvI95Jw1NlA1I6BhatXKQtbCxYuEjbeFiw8pB2tGHBLsCMgYmErhnTGgaeKBoR76wnbu4XCWrHe6P58kos8PAq8TH+jDD3BqLCW5iS3sWcjoFlGw8rTgFW3O145hNj1deJjFeMtLMNsyYWkkYWJtUMjHTeKw133CNOzp339zFI1f3w5i909y7/1dl4hfgZn2CQ9xkSynqkTUys2nnIeoTY9HVgKyRHNtCFFY8IaQcfc1YuUhYupjQMxKUNxMW6lbt27dr3qfnvlYz2yR+M9ZeJ+8GfyKDgc8yoGrBkasGGk4/tgBi7vXLkepWVwdd8HVjxCLHo5GPB3lreKqVh8ZfE0lz3MTW3JuS0j1m+lmvkceuN0rSUhiUDA1kXD9s+cWmvV4HtXjmeB6XY6JFgzS/GirsNaSsH8yYW6W27s0XNqyl9/ZXFQcHnZFpRj4yVjU2vENuBTuwGpdgOSrAdkiDXK8dWsAtZnxBLdi6WrRwSFt21UrNqyvTg0/tDgptkovM25tUNWDG34LmHj91QF/b65dgfUGI/okJ+UI3dcDeyPV1YcwtJRFzfQs2qKRfj+u/HO++SlLaptO4WYKdXikJEg8MhHY6jRhxGTTiOWXAQNSEf0eJ5SIrNwCMyKmM0UbNqqo9X99m8hk4yVhZyAXFlhQ8HdTgp//KJ2XAcs1aOgxEj9h6rsdnTiaxPRKKSRh41q6b6+Lf5S4Zmsmxl4blPhL0+OQ4iGhyXBx9z4sW4C0flwaNm7Awoka0M3kGi0iYRNaumQrxbhrSWThbNTGS97ZU3Y2FQi+OYDcUJT3nw0lHMjsKICTthNdb94vJ1JK6gS6lZNRXk1XnLW2XRwsa6T1T5CMwP6nFYWXEXjkbt/xncXBl8zSfCmktIojK6lppVUyF+XaQ8ePlbc90tRC4ow15Yi8MRc6k8ePlPoaOYAwdRK3Yfa/HM24FnbmF5q7ioWTXV3/bF8pqFRdZdfLId7CKFsIqcDBvJy7idnE96yFdP/eR80kuKY3ZyOGwg270yshPsJHE5fYyaVVP9/DrvrKoxP29o2cvYW/fWveL8VkCa3+1X5/cHjfuFYXM+H9Hvb/ep8tmAZG/F1b6XsfP3YvKmbmrWd8H3/s9RFf8GY8808T9R9qIAAAAASUVORK5CYII="];
poses.forEach(src=>{const image=new Image();image.src=src});
function bend(index){main.style.setProperty('--hand','url("'+poses[index]+'") 23 23, '+(index?'grabbing':'grab'))}
bend(0);
function size(x) {
  zoom = Math.min(300, Math.max(50, x));
  main.style.setProperty("--zoom", zoom + "%");
  $("#fit").textContent = zoom + "%";
}
$("#plus").onclick = () => size(zoom + 25);
$("#minus").onclick = () => size(zoom - 25);
$("#fit").onclick = () => size(100);
function reset() { releaseGrip();
  job?.abort();
  job = new AbortController();
  main.replaceChildren();
  size(100);
  bar.hidden = true;
  bar.removeAttribute("value");
  $("small").textContent = "LKY Session Viewer";
  tell("Select an attachment cell");
  return job.signal;
}
$("#close").onclick = reset;
async function showPages(base, n, sig) {
  bar.hidden = false;
  bar.max = n;
  bar.value = 0;
  for (let i = 1; i <= n; i++) {
    sig.throwIfAborted();
    tell("Loading page " + i + " of " + n);
    const im = new Image();
    im.alt = "Page " + i;
    im.referrerPolicy = "no-referrer";
    sig.addEventListener("abort", () => im.removeAttribute("src"), { once: true });
    im.src = base + "page-" + i + ".jpg";
    await im.decode();
    sig.throwIfAborted();
    if (!im.naturalWidth) throw Error();
    im.alt += " " + im.naturalWidth + " x " + im.naturalHeight;
    im.style.width = "var(--zoom,100%)";
    main.append(im);
    bar.value = i;
  }
  tell(n + " pages loaded. Drag to pan or scroll.");
}
async function pathHash(path){  const digest = Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(path))), (x) => x.toString(16).padStart(2, "0")).join("");return digest}
let mapping="";async function matchedPages(path, sig) {
  const digest = await pathHash(path);
  const [expected, folder, count] = (mapping.split(";").find(v=>v.startsWith(digest+"."))?.match(/[a-f0-9]{64}\.LKYPreview_[a-f0-9]{8}\.\d{1,3}/)?.[0] || "").split(".");
  if (!expected || !/^LKYPreview_[a-f0-9]{8}$/.test(folder) || !/^\d{1,3}$/.test(count)) return false;

  if (expected !== digest) return false;
  sig.throwIfAborted();
  const base = new URL(host);
  base.pathname = path.slice(0, path.lastIndexOf("/") + 1) + folder + "/";
  await showPages(base.href, Number(count), sig);
  return true;
}
async function display(file, id, sig) {
  const path = new URL(resolveFile(file.url, file.name, id)).searchParams.get("@p").slice(1, -1).replaceAll("''", "'");
  sig.throwIfAborted();
  main.replaceChildren();
  $("small").textContent = file.name;
  bar.hidden = false;
  tell("Loading SharePoint preview\u2026");
  if (await matchedPages(path, sig)) return;
  sig.throwIfAborted();
  const image = /\.(png|jpe?g|gif|webp)$/i.test(file.name);
  const preview = new URL("/teams/yh2/_layouts/15/getpreview.ashx", host);
  preview.search = "?path=" + encodeURIComponent(path) + "&resolution=6";
  const src = image ? new URL(file.url).origin + new URL(file.url).pathname : preview.href;
  const im = new Image();
  im.referrerPolicy = "no-referrer";
  im.alt = "Attachment preview";
  sig.addEventListener("abort", () => im.removeAttribute("src"), { once: true });
  im.src = src;
  await im.decode();
  sig.throwIfAborted();
  main.append(im);
  bar.max = 1;
  bar.value = 1;
  tell(image ? "Original image" : "First page only");
}
function filesFor(kind, id, labels, paths, registry) {
  const files = labels.split(/\r?\n/).map((x) => x.trim()).filter(Boolean);
  const item = registry.split(";").find((x) => x.startsWith(id + ":"));
  const number = item?.split(":")[1]?.split(",").find((x) => x[0] === kind)?.slice(1);
  if (!number || !/^\d+$/.test(number)) return [];
  for (const raw of paths) {
    if (!raw) continue;
    const u = new URL(raw), marker = "/" + id + "/", i = u.pathname.indexOf(marker);
    if (i < 0) continue;
    const base = u.origin + u.pathname.slice(0, i + marker.length) + "LKYFiles_" + number + "_1.0/";
    return files.map((name) => ({ name, url: base + encodeURIComponent(name) }));
  }
  return [];
}
var types = { L: "Passport Size Photo", M: "Personal Information Attachment", O: "Testimonial & Other Supporting Documents" };
async function selected(e) {
  const sig = reset(), m = /^([LMO])([1-9]\d*)$/.exec(e.address.split("!").pop().replaceAll("$", ""));
  if (!m || m[2] === "1") return;
  const fail = (err) => {
    if (sig.aborted) return;
    main.replaceChildren();
    bar.hidden = true;
    tell(!auth ? "ITE sign-in configuration required" : err.message === "Type" ? "Unsupported format" : "Unable to verify or open this attachment");
  };
  try {
    const [, kind, row] = m;
    const { id, files } = await Excel.run(async (ctx) => {
      const w = ctx.workbook, s = w.worksheets.getItem(e.worksheetId), cols = ["L", "M", "O"], links = cols.map((k) => s.getRange(k + row).load("hyperlink"));
      const v = s.getRange("L" + row + ":Q" + row).load("values"), h = s.getRange("L1:Q1").load("values"), reg = w.names.getItemOrNullObject("LKYAttachmentFolders").load("value");
      await ctx.sync();
      const labels = v.values[0], headers = h.values[0], j = kind.charCodeAt(0) - 76;
      if (!String(headers[j]).includes(types[kind])) throw Error("Header");
      const id2 = responseId(...[5, 2].map((i) => headers[i] === "Response ID" ? labels[i] : "")), label = String(labels[j] || "").trim(), urls = links.map((x) => x.hyperlink?.address);
      let files2 = label.includes("\n") ? filesFor(kind, id2, label, urls, reg.isNullObject ? "" : String(reg.value)) : [{ name: label, url: urls[cols.indexOf(kind)] }];
      const props=w.properties.custom,key='LKYDocs_'+id2+'_'+kind;
      const count=props.getItemOrNullObject(key).load('value');await ctx.sync();
      if(!count.isNullObject&&Number(count.value)>0&&Number(count.value)<=1000){
       const chunks=Array.from({length:Number(count.value)},(_,i)=>props.getItem(key+'_'+i).load('value'));await ctx.sync();
       const urls=JSON.parse(chunks.map(c=>c.value).join(''));
       if(Array.isArray(urls)&&urls.length)files2=urls.map(url=>({url,name:decodeURIComponent(new URL(url).pathname.split('/').pop())}));
      }
      if(files2.length===1&&files2[0].url)files2[0].name=decodeURIComponent(new URL(files2[0].url).pathname.split('/').pop());
      if (!files2.length) throw Error("No files");
      files2.forEach((f) => resolveFile(f.url, f.name, id2));
      return { id: id2, files: files2 };
    });
    sig.throwIfAborted();
    if (files.length === 1) return await display(files[0], id, sig);
    tell("Choose an attachment");
    for (const f of files) {
      let b = document.createElement("button");
      b.textContent = f.name;
      b.style.display = "block";
      b.onclick = () => display(f, id, sig).catch(fail);
      main.append(b);
    }
  } catch (err) {
    fail(err);
  }
}
let activeCell=null,serial=Promise.resolve(),sheetId;
const park=async(ctx,s,obj)=>{
 const home=s.getRange("M2").load("left,top");
 if(activeCell)s.getRange(activeCell.a).format.rowHeight=activeCell.h;
 await ctx.sync();
 activeCell=null;
 Object.assign(obj,{left:home.left+1,top:home.top+1,width:158,height:20});
 await ctx.sync();
 document.body.classList.add("idle");
};
function moveTo(a){
 const sig=reset();
 main.scrollTop=0;main.scrollLeft=0;
 serial=serial.then(()=>Excel.run(async ctx=>{
  const s=ctx.workbook.worksheets.getItem(sheetId),shapes=s.shapes.load("items/name"),guard=s.getRange("S1").load("values");
  await ctx.sync();
  if(guard.values[0][0]!=="LKY_CELL_TEST_105"||shapes.items.length!==1)throw Error("guard");
  const obj=shapes.items[0];
  if(activeCell||!a)await park(ctx,s,obj);
  if(!a||sig.aborted)return;
  const row=a.slice(1),cell=s.getRange(a).load("left,top,width,height,values"),info=s.getRange("Q"+row+":T"+row).load("values"),config=s.getRange(a==="M5"?"R1":"R2").load("values");
  await ctx.sync();if(sig.aborted)return;
  const id=responseId(info.values[0][0],""),file={name:cell.values[0][0],url:info.values[0][3]};
  resolveFile(file.url,file.name,id);
  mapping=config.values[0][0];
  activeCell={a,h:cell.height===300?24:cell.height};
  cell.format.rowHeight=300;await ctx.sync();
  cell.load("left,top,width,height");await ctx.sync();
  Object.assign(obj,{left:cell.left+1,top:cell.top+1,width:cell.width-7,height:cell.height-7});
  await ctx.sync();if(sig.aborted)return;
  document.body.classList.remove("idle");
  display(file,id,sig).catch(()=>{if(!sig.aborted)tell("SharePoint page unavailable")});
 })).catch(err=>{if(!sig.aborted){document.body.classList.remove("idle");tell("Placement failed: "+(err.code||err.message).slice(0,55))}});
}
async function setupCell(ctx,s){
 sheetId=s.id;
 s.onSelectionChanged.add(e=>{
  const a=e.address.split("!").pop().replaceAll("$","");
  moveTo(a==="M5"||a==="O20"?a:null);
 });
 s.onDeactivated.add(()=>moveTo(null));
 $("#close").onclick=()=>moveTo(null);
 await ctx.sync();
}

let liveObject='',liveSheet='',liveHome='',liveActive=null,liveQueue=Promise.resolve(),revision=0;
async function initLive(ctx,s){
 const map=ctx.workbook.names.getItemOrNullObject('LKYViewerPages').load('value');
 const headers=s.getRange('L1:Q1').load('values');
 await ctx.sync();
 if(map.isNullObject||headers.values[0][5]!=='Response ID')return false;
 mapping=String(map.value);
 const shapes=s.shapes.load('items/name,items/width,items/height');
 await ctx.sync();
 const known=shapes.items.find(o=>o.name==='LKYSessionPreview');
 const matches=shapes.items.filter(o=>Math.abs(o.width-352.5)<4&&Math.abs(o.height-307.5)<4);
 if(!known&&matches.length!==1){tell('Viewer setup: '+matches.length+' matching objects');return true}
 const obj=known||matches[0];
 if(!known)obj.name='LKYSessionPreview';
 liveObject='LKYSessionPreview';liveSheet=s.id;
 liveHome='M'+(Number(s.name.match(/\d+/)[0])+3);
 document.body.classList.add('live');
 s.onSelectionChanged.add(e=>routeLive(e.address.split('!').pop().replaceAll('$','')));
 s.onDeactivated.add(()=>routeLive(''));
 $('#close').onclick=()=>routeLive('');
 await ctx.sync();routeLive('');return true;
}
function routeLive(addr){
 const ticket=++revision;
 reset();main.scrollTop=main.scrollLeft=0;
 liveQueue=liveQueue.then(async()=>{
 if(ticket!==revision)return;
 const ok=/^[LMO][1-9]\d*$/.test(addr)&&Number(addr.slice(1))>1&&Number(addr.slice(1))<Number(liveHome.slice(1))-1;
 const show=await Excel.run(async ctx=>{
 const sheet=ctx.workbook.worksheets.getItem(liveSheet),obj=sheet.shapes.getItem(liveObject);
 const home=sheet.getRange(liveHome).load('left,top');
 const cell=ok?sheet.getRange(addr).load('left,top,width,height,values'):null;
 if(liveActive){
 const prev=sheet.getRange(liveActive.addr).load('height');
 await ctx.sync();
 if(Math.abs(prev.height-300)<1)prev.format.rowHeight=liveActive.height;
 await ctx.sync();liveActive=null;
 if(cell)cell.load('left,top,width,height,values');
 }
 await ctx.sync();
 if(!cell||!cell.values[0][0]||cell.height<1||cell.width<80||ticket!==revision){
 Object.assign(obj,{width:158,height:20,left:home.left+1,top:home.top+1});
 document.body.classList.add('idle');await ctx.sync();return false;
 }
 liveActive={addr,height:cell.height};
 cell.format.rowHeight=300;await ctx.sync();
 cell.load('left,top,width,height');await ctx.sync();
 Object.assign(obj,{left:cell.left+1,top:cell.top+1,width:cell.width-6,height:cell.height-6});
 await ctx.sync();return true;
 });
 if(show&&ticket===revision){
 document.body.classList.remove('idle');tell('Loading attachment…');
 selected({worksheetId:liveSheet,address:addr});
 }
 }).catch(err=>{document.body.classList.remove('idle');tell('Viewer positioning: '+(err.code||err.message).slice(0,60))});
}

Office.onReady(async () => { tell("Connecting to workbook…");
  try {
    await Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets.load("items/name,items/id");
      await ctx.sync();
      const list = sheets.items.filter((s) => /^Unique \(\d+\)$/.test(s.name));
      if (list.length !== 1) throw Error();
      const marker=list[0].getRange("S1").load("values");await ctx.sync();
      if(marker.values[0][0]==="LKY_CELL_TEST_105"){await setupCell(ctx,list[0]);return}
      if(await initLive(ctx,list[0]))return; const cfg=list[0].getRange("R1").load("values");await ctx.sync();mapping=String(cfg.values[0][0]||"");list[0].onSelectionChanged.add(selected);
      list[0].onDeactivated.add(() => {
        reset();
      });
      await ctx.sync();
    });
    reset();
    if(sheetId)moveTo(null);
    if (!auth) tell("ITE sign-in configuration required");
  } catch {
    tell("Check Excel sign-in and the Unique worksheet");
  }
});




