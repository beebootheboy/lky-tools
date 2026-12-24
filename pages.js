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
  main.classList.remove('dragging');
  if(main.hasPointerCapture(id))main.releasePointerCapture(id);
}
main.addEventListener('pointerdown', e=>{
  if(grip || !e.isPrimary || e.button!==0 || e.pointerType==='touch' || !e.target.closest('img,canvas'))return;
  main.setPointerCapture(e.pointerId);
  grip={id:e.pointerId,x:e.clientX,y:e.clientY,left:main.scrollLeft,top:main.scrollTop};
  main.classList.add('dragging');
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
  tell(n + " pages loaded. Drag or scroll to read.");
}
let mapping="";async function matchedPages(path, sig) {
  const [expected, folder, count] = (mapping.match(/[a-f0-9]{64}\.LKYPreview_[a-f0-9]{8}\.\d{1,3}/)?.[0] || "").split(".");
  if (!expected || !/^LKYPreview_[a-f0-9]{8}$/.test(folder) || !/^\d{1,3}$/.test(count)) return false;
  const digest = Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(path))), (x) => x.toString(16).padStart(2, "0")).join("");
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
  const preview = new URL("/_layouts/15/getpreview.ashx", host);
  preview.search = "?path=" + encodeURIComponent(path) + "&resolution=4";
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
      const files2 = label.includes("\n") ? filesFor(kind, id2, label, urls, reg.isNullObject ? "" : String(reg.value)) : [{ name: label, url: urls[cols.indexOf(kind)] }];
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

Office.onReady(async () => { tell("Connecting to workbook…");
  try {
    await Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets.load("items/name,items/id");
      await ctx.sync();
      const list = sheets.items.filter((s) => /^Unique \(\d+\)$/.test(s.name));
      if (list.length !== 1) throw Error();
      const marker=list[0].getRange("S1").load("values");await ctx.sync();
      if(marker.values[0][0]==="LKY_CELL_TEST_105"){await setupCell(ctx,list[0]);return}
      const cfg=list[0].getRange("R1").load("values");await ctx.sync();mapping=String(cfg.values[0][0]||"");list[0].onSelectionChanged.add(selected);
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



