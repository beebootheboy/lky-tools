let compact=false;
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
const handButton=document.querySelector('#handMode');
let handOn=true,renderDoc=null,modeJob=null;
function syncHand(){
 const layer=main.querySelector('.handSurface');
 handButton.hidden=!renderDoc&&!layer;
 main.classList.toggle('plain',!handOn);
 handButton.textContent=handOn?'Hand on':'Hand off';
 handButton.setAttribute('aria-pressed',String(handOn));
 handButton.title=handOn?'Turn off to select text or use Microsoft controls':'Turn on the baby hand to pan the preview';
 if(layer)layer.hidden=!handOn;
}
handButton.onclick=()=>{releaseGrip();handOn=!handOn;syncHand();if(renderDoc)return renderDoc()};
new MutationObserver(syncHand).observe(main,{childList:true});
function mountFrame(frame){
 const wrap=document.createElement('div'),layer=document.createElement('div');
 wrap.className='docWrap';
 layer.className='handSurface';
 layer.setAttribute('aria-hidden','true');
 wrap.append(frame,layer);main.replaceChildren(wrap);
 syncHand();
 let timer;
 layer.addEventListener('wheel',e=>{
  if(grip||!handOn)return;
  const y=e.deltaY;
  if((y>0&&main.scrollTop+main.clientHeight<main.scrollHeight-1)||(y<0&&main.scrollTop>1))return;
  layer.style.pointerEvents='none';
  clearTimeout(timer);
  timer=setTimeout(()=>{layer.style.pointerEvents=''},1350);
 },{passive:true});
}

function releaseGrip(e){
  if(!grip || (e?.pointerId!=null && grip.id!==e.pointerId))return;
  const id=grip.id;
  grip=null;
  main.classList.remove('dragging');bend(0);
  if(main.hasPointerCapture(id))main.releasePointerCapture(id);
}
main.addEventListener('pointerdown', e=>{
  if(!handOn || grip || !e.isPrimary || e.button!==0 || e.pointerType==='touch' || !e.target.closest('img,canvas,.handSurface'))return;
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
const poses=["data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAC4AAAAuCAYAAABXuSs3AAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAwISURBVGhD7ZlpbFvXlcfVLNNBBkE7KNCZoNMP/dAP0ylaFC7QYqaABwMM0HbS2FlUO45lR5K1L5RESpS47xQpUVzFVdxJidRGSlbESJYsa7FEUtx3ilpcN7EnaYB0mS4zyeEZkDMyFH5Ka0vph/6Ai0e+/33/c3Bx373nvVdV9Rf+wmfPjojY+sBjihw6lQvr3Btfq9T/LAkym7+ZkNDwvYVp/PWiG/2DPbOVff4s2ea21+dkLAypJJDWjWBQ2Juo7POZsauk/utDr2k8reFy1pjnnzmprbHbWPf0XMyZR2BPL0C/sDt0Uvczb/xDXsWcfjhrWg8p2S+f1E6VJeLLX94eJP/mtxvL+MtZC0ZEvYST+jKtVlsw0DBnEcL+GBvXOc13TupBVov7A6cWP1xdwqCU/t8+yhsvnNRPjbepLf8c4PfhrkKC+yYVRob6tk/qPkqNKaPqwZCqFzKjJNxg1bmPtbG6l573cwkfpLQjuKtW4raAjH5+xzdOXn9qTBKvn7vL68KEio1HdhmGhoi/mu2/+KVjfYVZO33oGsacRwv359QYkJPGj7W3Bq7/S1JJwX3rSDGhZOIddsd73t665x+ZnyaSpte+skip/V1cTsKUjoERCQHv0Oq+c6zfETTfOfBqsLAyDfd9FgwqB5aOtcW+K/U5dR9mTHzIaml4i9m89cj4tKmurn56pvunqZCkA2N6KhzaeLgpaLt+rG8Mtob3ZkYxddMGBY8Gd0aId4+1O+x6/T07D8PqfoiOdODNgetDj4zPAm9/jSdj5WH+phke+MwYkBLt/y89tSFqzSYdgxifUkPWLcO7Q13RksCsqnomIO05fGfJjlmvoRjV0XCBfuPCJ51PGQ+tVhM3sjA1q4fDRSuG1JT7zKqqp5jfqPqr25zan0d0FAyq+yFpZuKmqC1ZumaRXP2DnJWPBZ+zmJ0z4ZZyAKf6rv1Tpfep4h54kxJQEDFgYEPCOVTMm1m4ybzx/VLiG4NNvwqqSLgz0gkpMwMDyt506ZotQdPwu3NqTM0aIOYYxhVR5wNd44vPnfTdpDV9+0OXrO9gyvCtk+efGI7eK5dWOfW4NdwOYU0/vDs7ghEFUcp8oeq5gLz79wkrH2MmNuSnRjCko+eGvvV3f3NX3FbIO4UYMnEhoqWgj93gO+kZ4LV9Ny+l/vaj1TlMWZS/XGit/vuT+hPBRbn+/SVOA24Nd2BYOwBHXjXGtPTMzde/9/WgtPM3+Skp5jwa2PeMYnCUunOr69ULWRMTQxpycWuoFXaH23CR/ibp2E937tyzseH+1C8mdZgwKHGLS8Ll3te//smoTwAb8erXfLzmj8IGOmZcUtifN2DCwP1oiXDxRzui5gcpMwsTNiFkXRK8K+9dXqNd1973KDFuZoNf1lUMKom4xG3+t2O/VcaNhnetArznVkFOQcFlSsM6YtXnPhn1CdDxwx9+fo5e97OYnoHpcQnkppWQH5fgW90/1a1SrzzcVfZgQEOGqJWPayJCZI3blNifVmDeq4H0uBi3ZL1/mOi59NWS1zr1za+mtIz3D8fFGJKRin5+C7oJb7xUGfOJ4eq5Mrkr7cKwngpJxyDkZ1SwzmnGNXZtcUfVDaExOkSdYlgREoqrrBuYMHMgauJAysrBZU5TuORRXVX1dFhG3vnPRRPm540QlhPR2f7aow3rVDC1vnphmVWH2ypiMTM5DAfzGsg4xMW4iQExMx3S44OQ86ggbOIVA3JiMWygwraiG0IyAi4M1PSXPAJDXZ77kxJMumQQMvNxSdj5P5rOx5zbk5OTT1eeO4m65T/+dpJ0+cNteRem7Bw49Cjg57dscLigg5xLDDmnAPY9ivL/rEsMSRsHdkZJxY2hzuJ4x6vf2eK3yR/OKjBhFcC6uA1WuY1o6b4irIzzqQkNNn4hraKbjvS8wpFRvHuo5QhXeN1fqezX2Nj47Gz/G0c7cgLGTTRIW+hwNK+Ge2/poTA9AhnTAOxPDcPRogEKcypI2RgQGqPAhoz08W1GQz6pY2J+WlUMqgfgFqserR3VB8zr5/+6Ms6nZr6vTveLGRMeWkbxUMnFX88Y8J6B935Q2PWTyr4+boM/qCBgzMyAuJ4MWQcXDufV5ZFO6oiQtTCLpd8Z9zDExsgQMdNh10CDhJZWGuliwj4IfjWleGewDS2ka1cr/f8oLO3XbHcFZLwj5sM2vxsKtmF4f1qD9wycj8OS7qbjfvKOjs/fGmw/itu4GNL1QXnU7RwozMqL+x5lMW1lQNrCgMyEGGIWFgQUHZCwcyE5MQRJGx92dQOwKWmDLXE7jvfWBKqqHnP505Ebv6BtuOyd7LiGtyjXihE1GfI2ITyYUeMH0yqMSknl5DclxPa9CREm3RLIzCggYuiHWClRlxgy7iHITQghbWNDwsaFsJEKwdFuSDj4ELPzIGKiwraqC3ycuqKz+9J/SVsu/WNlHn8qn5PV/Gh8jvQ6rrJrizEtBQ69Y/C+z4EFI7+4wWigBkYHDg48ymJ2RgHZGTlkJiUQtTAgamFB3M6DhI0DcTMN4jYuhMwsCJnoELVxwa8nw7q4AdbEjXBL2IRjPW+MVAZ/bBR1P56aJryC64OtkJmQwL0FE7w7p8e8hoYxA6v8lFPaVLLTMki5hsoJh400CBlpEDazIWrlQMzKhaCRDkETHYJjVNhUdcP6cDPcFrcUF7gNaCXX/KAy7uPDZD4lr/vx2z5qDW6OECDtEMK9OS0kjRyIGdmwN6eFnFcL2RklpCZEkHQKIGbjQcTKhYiVU048YmFD0EApJ+83UGFHNwBhKweCRgbOsBs/ENW9dDqPbszGxudUDT8JePsu421hQ3nOphwCiFv5kJmUQco9AskJMSQcgnLicacQonYeRO38/zuW5riFAWErG/xjNPCP0WFHTwW/mozT7KbVynhPFErDyy9omi4+nOp+DdeGWiFkosGukQ4hEwsiltLocsuJlm++0tx28CExLoS4U1BOPOLgw66JDn4jDfwmFmyo+2BTQcJxWj2xMtYTZ7j+5X+3EKrRS6nBVXErrEs7YEtFhIB+oDwVQkYqJOycciuNfCnxUouVkrfzwG8YgG39AGxq+2FNSUIvt+VjTe+bj7e9f1pGGi7QXb1X0N37enGBXQsromZYl3XAlrITdvV9kHTyIV1q4wJITwxCqYZJusQQLY24hQV+Ex02NX2wIe9BJ7V+pdL/VJE2vTLh6LmEdsKr4KVehWVBHazL2mF3jAIpOw8y40LIu0SQm5SU1/PkxCBEbOxHia+riMUlURvqeq5erPQ+VZhM5jPy5ldWrITX0NJ2AeZoV+G2pBX8ml6IG6mQcfBhb3IYcu6h8maUcokgaufCrokGO4YB2FL1oJtxI116zVHpfer01r30vLThwqap8xUc770My8IbsKPqgqiRAikbF7ITIsi7hyEzMQipCSEkHDyIWErLIRmCOjLO8poVlZ5nRuOLLz431Hhx2ka6jAucWtgsTRd1D0RLc93KgMw4H7KuQci4hOWWGi/dpByImhno5bcwKv3OlPPnzz+j6aze93HrcEveDlHjQLnuzrnFUJiVQcEjhz2PHPKzMshOScrLZMrJxUVJl6TS68yxk2tMW7JO3DX0l1eT3OQw7M8qyk9E+/NqKHiVUPAqIDs9Ui4J0g42vj1CmKj0OXOm6HXOwGgPBvVkiNs5kJkQwd60FPa9KjhY0MH+vAbyHgVkp0bKIx63MHBpuGut0ufMmaLXr++oejCgJ5erw9INuTcjg33vKBwu6OHIZ4TC3Gi5EIs7hBCzskqJxyt9zhwXtTa1Ie1Ev66/XFSlS2v4jAz2vKOwP6+Fg0UjFOa15bI3ZheUii58W9J90Hju3LOVXmdG6f2Km1Z3tCkjoF9LhoiJDkmHALJTUtjzqMqJF27qIe9VQ2ZKClG7AHZNTPRJut+TEq5/sdLvzBC01XzJRa/7XUBNwpiFiZmJQSzMSPFoToX3F7T4jm8M3/EZ8Wc3tXjoVWFucggTdg6uyEhoo36G3z9LozZJq926JWrJbip60kEDLR22cNMJpyiTdksy2Sl5JjutyGSmZJm4U5TZNbMz29r+7JKkK2jnNZzNR6s/geOH39LxuD02/ws6I1aMhjnrRQAAAABJRU5ErkJggg==","data:image/png;base64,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"];
poses.forEach(src=>{const image=new Image();image.src=src});
function bend(index){main.style.setProperty('--hand','url("'+poses[index]+'") 23 23, '+(index?'grabbing':'grab'))}
bend(0);
function layoutPreview(){
 const f=main.querySelector('iframe');
 const auto=zoom===100;
 main.style.setProperty('--zoom',auto?'calc(100% - 1px)':zoom+'%');
 if(f){
  const w=Math.max(1,Math.floor((main.clientWidth-1)*zoom/100));
  f.style.width=w+'px';f.parentElement.style.width=w+'px';
  f.style.height=(handOn?Math.max(main.clientHeight,Math.ceil(w*1.47)+32):Math.max(main.clientHeight,Math.ceil(main.clientHeight*zoom/100)))+'px';
 }
 if(auto)main.scrollLeft=0;
}
new ResizeObserver(layoutPreview).observe(main);
function size(x) {
  zoom = Math.min(1600, Math.max(50, x));
  layoutPreview();
  $("#fit").textContent = zoom===100?"Fit":Math.round(zoom)+"%";
}
$("#plus").onclick = () => size(zoom + 25);
$("#minus").onclick = () => size(zoom - 25);
$("#fit").onclick = () => {size(100);main.scrollTop=0};
$("#fit").title="Fit to width";
main.addEventListener("dblclick",e=>{
 if(e.target.tagName!=="IMG"||!main.clientWidth)return;
 size(zoom===100?Math.max(50,e.target.naturalWidth*100/main.clientWidth):100);
});
function reset() { modeJob?.abort();modeJob=null;renderDoc=null;handOn=true;releaseGrip();syncHand(); document.querySelector("#direct")?.remove();
  $("#source").hidden=true; $("#source").removeAttribute("href");
  main.scrollTop=0; main.scrollLeft=0;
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
async function showPages(base, n, sig, formats="") {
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
    im.src = base + "page-" + i + (formats[i-1]==="p"?".png":".jpg");
    await im.decode();
    sig.throwIfAborted();
    if (!im.naturalWidth) throw Error();
    im.alt += " " + im.naturalWidth + " x " + im.naturalHeight;
    im.style.width = "var(--zoom,100%)";
    main.append(im);
    bar.value = i;
  }
  tell(n + " pages loaded. Drag to pan. Double-click for actual pixels.");
}
async function pathHash(path){  const digest = Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(path))), (x) => x.toString(16).padStart(2, "0")).join("");return digest}
let mapping="";async function matchedPages(path, sig) {
  const digest = await pathHash(path);
  sig.throwIfAborted();
  const key=digest.slice(0,16);
  const pageTypes=mapping.split(";").find(v=>v.startsWith(key+":"))?.slice(17);
  if(pageTypes && /^[pj]{1,999}$/.test(pageTypes)){
    const folder=new URL(host);
    folder.pathname=path.slice(0,path.lastIndexOf("/")+1).split("/").map(encodeURIComponent).join("/")+"LKYPreview_"+key+"/";
    await showPages(folder.href,pageTypes.length,sig,pageTypes);
    return true;
  }
  const [expected, folder, count] = (mapping.split(";").find(v=>v.startsWith(digest+"."))?.match(/[a-f0-9]{64}\.LKYPreview_[a-f0-9]{8}\.\d{1,3}/)?.[0] || "").split(".");
  if (!expected || !/^LKYPreview_[a-f0-9]{8}$/.test(folder) || !/^\d{1,3}$/.test(count)) return false;

  if (expected !== digest) return false;
  sig.throwIfAborted();
  const base = new URL(host);
  base.pathname = path.slice(0, path.lastIndexOf("/") + 1) + folder + "/";
  await showPages(base.href, Number(count), sig);
  return true;
}

function directPreview(file,id,sig,library=false){
 sig.throwIfAborted();
 resolveFile(file.url,file.name,id);
 const path=decodeURIComponent(new URL(file.url).pathname);
 const pdf=/\.pdf$/i.test(file.name);
 const view=new URL(pdf&&!library?'/teams/yh2/_layouts/15/embed.aspx':library?'/teams/yh2/Shared Documents/Forms/AllItems.aspx':'/teams/yh2/_layouts/15/Doc.aspx',host);
 if(library){view.searchParams.set('id',path);view.searchParams.set('parent',path.slice(0,path.lastIndexOf('/')))}
 else if(pdf){view.searchParams.set('UniqueId',file.pdfId)}else{view.searchParams.set('sourcedoc',path);view.searchParams.set('action','embedview')}
 const frame=document.createElement('iframe');
 frame.referrerPolicy='no-referrer';frame.style.cssText='border:0;display:block;width:100%;height:100%';frame.dataset.kind=pdf?'pdf':'word';
 frame.title=pdf?'SharePoint PDF original':'SharePoint Word original';
 frame.src=view.href;
 bar.hidden=false;bar.removeAttribute('value');
 frame.onload=()=>{if(!sig.aborted&&frame.isConnected)bar.hidden=true};
 mountFrame(frame);size(100);tell(handOn?'Live preview • Drag to pan or turn Hand off for document controls':'Original • Use document controls or turn Hand on to drag');
}
async function display(file, id, sig) {
  const path = new URL(resolveFile(file.url, file.name, id)).searchParams.get("@p").slice(1, -1).replaceAll("''", "'");
  sig.throwIfAborted();
  main.replaceChildren();
  $("small").textContent = file.name;
  const original=new URL(file.url);
  original.hash=""; original.search="";
  const link=$("#source"); link.href=original.href; link.hidden=false;
  main.scrollTop=0;main.scrollLeft=0;
  bar.hidden=false;
  tell("Loading original…");
  const image=/[.](png|jpe?g|gif|webp|bmp|avif)$/i.test(file.name);
  try{

    if(!image && /[.](pdf|docx?)$/i.test(file.name)){
      const nativeReady=!!file.pdfId||/[.]docx?$/i.test(file.name);
      renderDoc=async()=>{
        if(sig.aborted)return;
        modeJob?.abort();
        const controller=modeJob=new AbortController(),active=controller.signal;
        releaseGrip();main.replaceChildren();main.scrollTop=main.scrollLeft=0;size(100);
        syncHand();
        if(handOn||!nativeReady){
          try{
            if(await matchedPages(path,active)){
              if(!active.aborted)tell(handOn?'Saved pages • Drag to pan • Double-click for actual pixels':'Saved pages • Scroll normally • Original opens in SharePoint');
              return;
            }
          }catch{if(active.aborted||sig.aborted)return}
        }
        if(active.aborted||sig.aborted)return;
        if(nativeReady){directPreview(file,id,active);return}
        main.replaceChildren();bar.hidden=true;
        const open=link.cloneNode(true);open.removeAttribute('id');open.textContent='Open original in SharePoint';main.append(open);
        tell('PDF reference pending • Reselect after sync');
      };
      sig.addEventListener('abort',()=>{if(modeJob)modeJob.abort()},{once:true});
      await renderDoc();return;
    }
    sig.throwIfAborted();
    if(image){
      const im=new Image();
      im.referrerPolicy="no-referrer";
      sig.addEventListener("abort",()=>im.removeAttribute("src"),{once:true});
      im.src=original.href;
      await im.decode();sig.throwIfAborted();
      im.alt="Original image "+im.naturalWidth+" x "+im.naturalHeight;
      main.append(im);bar.max=1;bar.value=1;tell(im.alt);return;
    }

  }catch(err){sig.throwIfAborted();}
  sig.throwIfAborted();
  bar.hidden=true;
  const a=link.cloneNode(true);a.removeAttribute("id");a.textContent="Open original in SharePoint";
  main.append(a);
  tell("Full page preview unavailable. Open the original file.");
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
  const sig = reset(), m = /^([LMNO])([1-9]\d*)$/.exec(e.address.split("!").pop().replaceAll("$", ""));
  if (!m || m[2] === "1") return;
  const fail = (err) => {
    if (sig.aborted) return;
    main.replaceChildren();
    bar.hidden = true;
    tell(!auth ? "ITE sign-in configuration required" : err.message === "Type" ? "Unsupported format" : "Unable to verify or open this attachment");
  };
  try {
    const [, physical, row] = m;const kind=physical==="N"?"O":physical;
    const { id, files } = await Excel.run(async (ctx) => {
      const w = ctx.workbook, s = w.worksheets.getItem(e.worksheetId), cols = ["L", "M", compact?"N":"O"], links = cols.map((k) => s.getRange(k + row).load("hyperlink"));
      const v = s.getRange("L" + row + ":Q" + row).load("values"), h = s.getRange("L1:Q1").load("values"), reg = w.names.getItemOrNullObject("LKYAttachmentFolders").load("value");
      await ctx.sync();
      const labels = v.values[0], headers = h.values[0], j = physical.charCodeAt(0) - 76;
      if (!String(headers[j]).includes(types[kind])) throw Error("Header");
      const id2 = responseId(...(compact?[4]:[5, 2]).map((i) => headers[i] === "Response ID" ? labels[i] : "")), label = String(labels[j] || "").trim(), urls = links.map((x) => x.hyperlink?.address);
      let files2;const fallback=()=>label.includes("\n") ? filesFor(kind, id2, label, urls, reg.isNullObject ? "" : String(reg.value)) : [{ name: label, url: urls[cols.indexOf(physical)] }];
      const props=w.properties.custom,key='LKYDocs_'+id2+'_'+kind;
      const count=props.getItemOrNullObject(key).load('value');await ctx.sync();
      if(!count.isNullObject&&Number(count.value)>0&&Number(count.value)<=1000){
       const chunks=Array.from({length:Number(count.value)},(_,i)=>props.getItem(key+'_'+i).load('value'));await ctx.sync();
       const urls=JSON.parse(chunks.map(c=>c.value).join(''));
       if(Array.isArray(urls)&&urls.length)files2=urls.map(url=>({url,name:decodeURIComponent(new URL(url).pathname.split('/').pop())}));
      }
      if(!files2) files2=fallback();
      if(files2.length===1&&files2[0].url)files2[0].name=decodeURIComponent(new URL(files2[0].url).pathname.split('/').pop());
      if (!files2.length) throw Error("No files");
      files2.forEach((f) => resolveFile(f.url, f.name, id2));
      if(files2.some(f=>/\.pdf$/i.test(f.name))){
        const pk='LKYPdf_'+id2.toLowerCase(),ct=props.getItemOrNullObject(pk).load('value');
        await ctx.sync();
        const n=ct.isNullObject?0:Number(ct.value);
        if(Number.isInteger(n)&&n>0&&n<=1500){
          const parts=Array.from({length:n},(_,i)=>props.getItemOrNullObject(pk+'_'+i).load('value'));
          await ctx.sync();
          try{
            const entries=JSON.parse(parts.map(p=>p.isNullObject?'':p.value).join(''));
            for(const f of files2){
              const path=decodeURIComponent(new URL(f.url).pathname);
              const matches=entries.filter(x=>x[0]===path&&/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/i.test(x[1]));
              if(matches.length===1)f.pdfId=matches[0][1];
            }
          }catch{}
        }
      }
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

function fitSize(text,width){
 if(!text)return 11;
 const lines=text.split(/\r?\n/);
 for(let size=11;size>4;size-=0.5){
  let count=0;
  for(const line of lines)count+=Math.max(1,Math.ceil(line.length*size*0.61/(width-10)));
  if(count*(size*1.28+0.7)<=149)return size;
 }
 return 4;
}
function summaryFormat(text){
 const n=text.split(/\r\n?|\n/).filter(s=>!!s.trim()).length;
 return n?'General;General;General;"\uD83D\uDCCB '+n+(n===1?' line':' lines')+' \u25BE"':"@";
}
function loadLayout(sh,end){
 const fields=sh.getRange("L2:P"+end).load("values");
 const tables=sh.getRange((compact?"AF2:AQ":"AG2:AR")+end).load("values");
 return {fields,tables};
}
function applyLayout(sh,end,show,data){
 const f=sh.getRange((compact?"B2:AX":"B2:AY")+end).format;
 f.shrinkToFit=false;f.wrapText=show;f.font.size=11;
 for(const c of ["B","K"])sh.getRange(c+"2:"+c+end).format.shrinkToFit=!show;
 sh.getRange(compact?"AF2:AQ2":"AG2:AR2").format.columnWidth=show?480:155.25;
 const summary=sh.getRange((compact?"O2:O":"P2:P")+end);
 summary.format.columnWidth=show?640:300;
 summary.format.font.underline=show?"None":"Single";
 const vals=data.fields.values.map(row=>compact?[row[0],row[1],"",row[2],row[3]]:row),tables=data.tables.values;
 summary.numberFormat=vals.map(row=>[show?"@":summaryFormat(String(row[4]||""))]);
 const groups={};
 function fit(s,col,row,width){
  if(!show||!s)return;
  const size=fitSize(String(s),width);
  if(size<11)(groups[size]??=[]).push(col+row);
 }
 for(let i=0;i<vals.length;i++){
  for(const [j,c] of [[0,"L"],[1,"M"],[3,compact?"N":"O"],[4,compact?"O":"P"]]){
   const s=String(vals[i][j]||"");
   if(j!==4&&s.includes("\n")&&!/^File unavailable/i.test(s)){
    const n=s.split(/\r?\n/).filter(x=>x.trim()).length;
    if(n>1)sh.getRange(c+(i+2)).numberFormat=[[show?"@":'General;General;General;"\uD83D\uDCCE '+n+' files \u25BE"']];
   }
   fit(s,c,i+2,j===4?640:j===3?474:180);
  }
  if(show)tables[i].forEach((s,k)=>fit(s,"A"+String.fromCharCode((compact?70:71)+k),i+2,480));
 }
 for(const [size,list] of Object.entries(groups)){
  for(let k=0;k<list.length;k+=150)sh.getRanges(list.slice(k,k+150).join(",")).format.font.size=Number(size);
 }
}

async function setPics(show){
  if(Office.context.document.mode!==Office.DocumentMode.ReadWrite)throw Error("edit");
  const focus=await Excel.run(async ctx=>{
    const book=ctx.workbook,sh=book.worksheets.getActiveWorksheet();
    sh.load("name");
    const header=sh.getRange("A1:P1").load("values");
    const used=sh.getRange("B:B").getUsedRangeOrNullObject(true).load("rowIndex,rowCount");
    const active=book.getActiveCell().load("rowIndex,columnIndex");
    await ctx.sync();
    const h=header.values[0];
    const unique=/^Unique [(][0-9]+[)]$/.test(sh.name);
    const review=unique&&h[1]==="Name"&&h[2]==="Valid/Invalid/check";
    const master=(unique||sh.name==="Masterlist")&&h[1]==="Response ID"&&h[3]==="Name";
    if(used.isNullObject||h[0]!=="Photo"||!(review||master))throw Error("sheet");
    const end=used.rowIndex+used.rowCount;
    compact=h[14]==="Document summary"&&h[15]==="Response ID";if(review&&end>1&&h[compact?14:15]==="Document summary"){const data=loadLayout(sh,end);await ctx.sync();applyLayout(sh,end,show,data);}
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
let manual=false;
async function runPics(event,show){
  manual=true;
  try{
    let state=show?"shown":"hidden";
    try{await setPics(show);await armPhotos();}catch(e){state=["edit","sheet"].includes(e.message)?e.message:"failed";}
    if(state!=="shown"&&state!=="hidden")await report(state);
  }finally{event.completed();}
}
function showPics(event){return runPics(event,true);}
function hidePics(event){return runPics(event,false);}
let tracking=null;
function reviewProgress(){
 let popup,closed=false,state={stage:1,label:'Reading workbook…'},timer;
 function send(){if(popup&&!closed)try{popup.messageChild(JSON.stringify(state),{targetOrigin:location.origin})}catch{}}
 function close(){closed=true;clearInterval(timer);try{popup?.close()}catch{}}
 try{Office.context.ui.displayDialogAsync(new URL('progress146.html?meter=4',location.href).href,{height:16,width:32,displayInIframe:true},r=>{
 if(r.status!==Office.AsyncResultStatus.Succeeded)return;
 popup=r.value;if(closed){close();return}
 popup.addEventHandler(Office.EventType.DialogEventReceived,close);
 popup.addEventHandler(Office.EventType.DialogMessageReceived,e=>{if(!e.origin||e.origin===location.origin)send()});send();timer=setInterval(send,2000);
 })}catch{}
 return {set(s){state=s;send()},close,get closed(){return closed}}
}
function meterSnapshot(rows,keys,tracked){
 const pending=[],seen=new Set();
 rows.forEach(([name,status],i)=>{
 const key=String(keys[i][0]??'').trim();
 if(!key||seen.has(key))throw Error('Response ID');
 seen.add(key);
 if(!String(status??'').trim()){
 tracked.add(key);pending.push(String(name??'').trim()||'Row '+(i+2))
 }
 });
 for(const key of tracked)if(!seen.has(key))tracked.delete(key);
 return {name:pending[0]||'',total:tracked.size,filled:tracked.size-pending.length,left:pending.length}
}
async function requestReview(action,event){
 if(tracking&&!tracking.closed){event.completed();return}
 const bar=tracking=reviewProgress(),tracked=new Set(),start=Date.now();
 let id=crypto.randomUUID(),before,base,attempt=0;
 async function read(ctx,initial){
 const book=ctx.workbook,props=book.properties.custom,tabs=book.worksheets.load('items/name');
 const refs=['LKYRequest','LKYResult','LKYCompleted'].map(k=>props.getItemOrNullObject(k).load('value'));
 await ctx.sync();
 const unique=tabs.items.find(s=>/^Unique \(\d+\)$/.test(s.name)),total=tabs.items.find(s=>/^Total \(\d+\)$/.test(s.name));
 if(!unique||!total||tabs.items.length!==2)throw Error('layout');
 const [job,result,done]=refs.map(r=>r.isNullObject?'':String(r.value||''));
 const current=job?JSON.parse(job):null;
 const autoResult=result.match(/^(auto-(\d{13})) /);
 const active=current?.id&&Date.now()-current.at<900000?current.id:
 !current&&autoResult&&Date.now()-Number(autoResult[2])<900000&&!done.startsWith(autoResult[1]+' ')?autoResult[1]:'';
 if(initial&&active.startsWith('auto-'))bar.set({stage:4,label:'Background job running'});
 else
 if(initial)bar.set({stage:2,label:'Checking blank decisions…'});
 else if(done.startsWith(id+' '))bar.set({stage:5,label:'Verifying column C…'});
 const n=Number(unique.name.match(/\d+/)[0]),header=unique.getRange('A1:Q1').load('values');
 const rows=n&&unique.getRange('B2:C'+(n+1)).load('values'),keys=n&&unique.getRange('P2:Q'+(n+1)).load('values');
 await ctx.sync();
 const col=header.values[0].slice(15).indexOf('Response ID');
 if(col<0||header.values[0][2]!=='Valid/Invalid/check')throw Error('layout');
 const snap=meterSnapshot(n?rows.values:[],n?keys.values.map(r=>[r[col]]):[],tracked);
 const count=Number(total.name.match(/\d+/)[0]);
 if(initial){
 before=count;base=snap.left;
 if(active)id=active;
 else{bar.set({...snap,stage:3,label:'Submitting request…'});props.add('LKYRequest',JSON.stringify({action,id,at:Date.now()}));await ctx.sync()}
 }else{
 if(done.startsWith(id+' ')){
 const missing=Number(done.split(' ')[1]);
 if(missing!==0||snap.left)return {...snap,stage:5,label:'Incomplete',warn:true};
 try{
 const pictures=unique.shapes.load('items/name');
 await ctx.sync();
 const pending=pictures.items.filter(shape=>/^LKY_photo_\d+$/i.test(shape.name));
 if(pending.length){
 const first='A'+(Number(pending[0].name.split('_').pop())+1);
 return {stage:5,label:'Photos pending · '+first+(pending.length>1?' +'+(pending.length-1):'')+' · Close workbook',warn:true}
 }
 }catch{return {stage:5,label:'Photo placement unconfirmed',warn:true}}
 return {stage:6,added:Math.max(0,count-before),label:count===before&&!base&&!snap.total?'Up to date':'Complete',success:true}
 }
 if(current&&current.id!==id)return {label:'Request replaced',warn:true};
 }
 const added=Math.max(0,count-before),reported=result.startsWith(id+' ');
 const state={...snap,added,stage:4};
 if(id.startsWith('auto-'))return {...state,stage:reported?5:4,label:reported?'Background job · Finalising':'Background job running'};
 if(reported)return {...state,stage:5,label:snap.left?'Checking remaining decisions':'Finalising results'};
 if(initial&&current?.id===id)return {...state,label:'Following existing run'};
 if(snap.total&&!snap.left)return {...state,stage:5,label:'Decisions filled · Awaiting confirmation'};
 if(snap.filled)return {...state,label:'Decisions partially filled'};
 if(added)return {...state,label:snap.left?'Imported · Awaiting decisions':'Import saved · Awaiting confirmation'};
 if(snap.left)return {...state,label:'Awaiting eligibility results'};
 return {...state,label:'Waiting for Power Automate'};
 }
 try{bar.set(await Excel.run(ctx=>read(ctx,true)))}catch{bar.set({label:'Could not start · Check workbook',warn:true});return}finally{event.completed()}
 while(!bar.closed){
 await new Promise(resolve=>setTimeout(resolve,attempt++<12?1800:4000));
 if(bar.closed)return;
 try{
 const state=await Excel.run(ctx=>read(ctx,false));
 bar.set(state);
 if(state.success){setTimeout(bar.close,1300);return}
 if(state.warn)return;
 }catch{bar.set({label:'Reconnecting to Excel…'})}
 if(Date.now()-start>360000){bar.set({label:'Still unconfirmed · Check Excel',warn:true});return}
 }
}
async function reviewSheet(ctx){
  const tabs=ctx.workbook.worksheets.load("items/name");
  await ctx.sync();
  const sheet=tabs.items.find(x=>/^Unique \(\d+\)$/.test(x.name));
  if(!sheet||tabs.items.length!==2||!tabs.items.some(x=>/^Total \(\d+\)$/.test(x.name)))return;
  const head=sheet.getRange("A1:Q1").load("values");
  const col=sheet.getRange("A:A").load("columnHidden");
  const used=sheet.getRange("B:B").getUsedRangeOrNullObject(true).load("rowIndex,rowCount");
  await ctx.sync();
  const h=head.values[0];
  if(used.isNullObject||h[0]!=="Photo"||h[1]!=="Name"||h[2]!=="Valid/Invalid/check"||!h.includes("Response ID"))return;
  compact=h[14]==='Document summary'&&h[15]==='Response ID';return {sheet,col,end:used.rowIndex+used.rowCount};
}
async function armPhotos(){
  try{
    if(await Office.addin.getStartupBehavior()===Office.StartupBehavior.load)return;
    if(await Excel.run(async ctx=>!!(await reviewSheet(ctx))))
      await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
  }catch(_){console.warn("Photo startup registration unavailable");}
}
async function openPhotos(){
  try{
    if(manual||Office.context.document.mode!==Office.DocumentMode.ReadWrite||
       await Office.addin.getStartupBehavior()!==Office.StartupBehavior.load)return;
    await Excel.run(async ctx=>{
      const target=await reviewSheet(ctx);
      if(!target||manual)return;
      const {sheet,col,end}=target;
      if(col.columnHidden){
        if(end>1){
          const cells=sheet.getRange("A2:A"+end);
          const data=loadLayout(sheet,end);await ctx.sync();if(manual)return;applyLayout(sheet,end,true,data);
          cells.format.rowHeight=153;
        }
        col.columnHidden=false;
        
      }
      sheet.activate();
      sheet.getRange("A2").select();
      await ctx.sync();
    });
  }catch(_){console.warn("Use Show pic on the Unique sheet");}
}


let viewerQueue=Promise.resolve(),viewerTurn=0,viewerEnabled=true;
async function positionViewer(e){
 if(!viewerEnabled)return false;
 const turn=++viewerTurn;
 const address=e.address.split('!').pop().replaceAll('$','');
 viewerQueue=viewerQueue.catch(()=>false).then(async()=>{
 if(turn!==viewerTurn)return true;
 return Excel.run(async ctx=>{
 const s=ctx.workbook.worksheets.getItem(e.worksheetId).load('name');
 const o=s.shapes.getItemOrNullObject('LKYSessionPreview').load('altTextDescription,width,height,top,left');
 await ctx.sync();if(o.isNullObject)throw Error('Viewer missing');
 const n=Number(s.name.match(/\d+/)[0]);
 const home=s.getRange('M'+(n+3)).load('left,top');
 const prev=/^LKY:([LMNO]\d+):([\d.]+)$/.exec(o.altTextDescription||'');
 const ok=(compact?/^[LMN]\d+$/:/^[LMO]\d+$/).test(address)&&+address.slice(1)>1&&+address.slice(1)<=n+1;
 const cell=ok?s.getRange(address).load('left,top,width,height,values'):null;
 const old=prev?s.getRange(prev[1]).load('height'):null;
 await ctx.sync();
 if(old&&Math.abs(old.height-300)<1&&Number(prev[2])>0&&Number(prev[2])<=409)old.format.rowHeight=Number(prev[2]);
 if(old){home.load('top');if(cell)cell.load('top,height');await ctx.sync()}
 if(!cell||cell.width<80||cell.height<1||!cell.values[0][0]){
 if(prev||o.width>170)Object.assign(o,{altTextDescription:'',left:home.left+1,top:home.top+1,width:158,height:20});
 await ctx.sync();return false
 }
 const height=cell.height; o.altTextDescription='LKY:'+address+':'+height; await ctx.sync(); try{
 cell.format.rowHeight=300;
 cell.load('left,top,width,height');await ctx.sync();
 Object.assign(o,{left:cell.left+1,top:cell.top+1,width:cell.width-6,height:cell.height-6});
 await ctx.sync();return true;}catch(err){cell.format.rowHeight=height;await ctx.sync();throw err}
 });
 });
 return viewerQueue
}

let currentSheet='',epoch=0,subscribed=false;

async function follow(e,force=false){
 const turn=++epoch;
 const address=e.address.split('!').pop().replaceAll('$','').toUpperCase();
 const valid=e.worksheetId===currentSheet&&Number(address.slice(1))>1;
 const summary=valid&&(compact?/^O[0-9]+$/:/^P[0-9]+$/).test(address);
 if(!summary)try{await Office.addin.hide()}catch{}
 if(turn!==epoch)return;
 try{
 const opened=await positionViewer({worksheetId:currentSheet,address:valid?address:''});
 if(!summary||turn!==epoch)return opened;
 }catch(err){console.warn('Worksheet preview unavailable',err.code||'position');if(force)throw err;return}
 reset();
 await Office.addin.showAsTaskpane();
 const text=await Excel.run(async c=>{const x=c.workbook.worksheets.getItem(currentSheet).getRange(address).load('values');await c.sync();return String(x.values[0][0]||'')});
 if(turn!==epoch)return;
 const list=document.createElement('ul');
 for(const line of text.split(/\r?\n/).filter(s=>s.trim())){const li=document.createElement('li');li.textContent=line.replace(/^[•▪]\s*/,'');list.append(li)}
 main.replaceChildren(list);$('small').textContent='Document summary';tell(list.children.length+' lines');

}
let connecting;
async function connect(){
 if(connecting)return connecting;
 connecting=Excel.run(async c=>{
 const t=await reviewSheet(c);if(!t)throw Error('layout');
 const s=t.sheet.load('id'),map=c.workbook.names.getItemOrNullObject('LKYViewerPages').load('value');
 await c.sync();currentSheet=s.id;mapping=map.isNullObject?'':String(map.value);
 if(!subscribed){
 s.onSelectionChanged.add(e=>follow(e));
 s.onDeactivated.add(()=>follow({address:'',worksheetId:''}));
 await c.sync();subscribed=true;
 }
 }).finally(()=>{connecting=null});
 return connecting
}
async function viewer(event){
 try{
 await connect();
 const e=await Excel.run(async c=>{const s=c.workbook.worksheets.getActiveWorksheet().load('id'),r=c.workbook.getSelectedRange().load('address');await c.sync();return {worksheetId:s.id,address:r.address}});
 await follow(e,true);await armPhotos();
 }catch{await report('failed')}finally{event.completed()}
}
$('#close').onclick=async()=>{epoch++;reset();await Office.addin.hide()};
Office.actions.associate('viewer',viewer);
Office.actions.associate('regenerate',e=>requestReview('regenerate',e));
Office.actions.associate('showPics',showPics);
Office.actions.associate('hidePics',hidePics);
Office.onReady(async()=>{reset();try{await Office.addin.hide();await connect();await openPhotos();await armPhotos()}catch{tell('Open Viewer in the permanent workbook.')}});
