"use strict";
Office.onReady(() => {});
for (const command of ["togglePhotos","freezeHeader","clearFilters","goFiles"]) {
  Office.actions.associate(command, async event => {
    try { await LKY[command](); }
    catch(e) {
      try {
        const url = new URL("notice.html",location.href);
        url.searchParams.set("action", command);
        await new Promise(resolve => {
          const timeout=setTimeout(()=>resolve(null),4500);
          Office.context.ui.displayDialogAsync(url.href,{height:32,width:32,displayInIframe:true},()=>{clearTimeout(timeout);resolve(null);});
        });
      } catch (_) { console.warn("The command could not run."); }
    } finally { event.completed(); }
  });
}
