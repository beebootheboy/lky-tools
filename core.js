"use strict";
const LKY = (() => {
  function checkHeaders(h) {
    if (!h || h[0] !== "Photo" || h[1] !== "Response ID" || h[3] !== "Name" ||
        h[43] !== "RepeatApplicant") throw Error("Open the LKY Masterlist sheet with its original headers.");
  }
  function rowHeight(show, hasPicture, files) {
    const lines = Math.max(1, ...files.map(v => String(v || "").split("\n").length));
    return Math.max(show && hasPicture ? 305.4 : 24, Math.min(400, 18 * lines + 8));
  }
  function matchRows(rows, term) {
    const key = term.trim().toLowerCase();
    if (!key) return [];
    return rows.map((v,i) => ({row:i+2, id:String(v[0]), name:String(v[2])}))
      .filter(x => x.id && (x.id.toLowerCase().includes(key) || x.name.toLowerCase().includes(key))).slice(0,30);
  }
  async function withSheet(work) {
    return Excel.run(async ctx => {
      const book = ctx.workbook, sh = book.worksheets.getActiveWorksheet();
      sh.load("name");
      const head = sh.getRange("A1:AR1").load("values");
      const last = sh.getRange("B:B").getUsedRangeOrNullObject(true).load("rowIndex,rowCount");
      const active = book.getActiveCell().load("rowIndex");
      await ctx.sync();
      if (sh.name !== "Masterlist" || last.isNullObject) throw Error("Select the Masterlist sheet first.");
      checkHeaders(head.values[0]);
      return work(ctx, sh, last.rowIndex + last.rowCount, active.rowIndex + 1);
    });
  }
  function requireEditor() {
    if (Office.context.document.mode !== Office.DocumentMode.ReadWrite)
      throw Error("Editing access is required to change the shared sheet.");
  }
  function applicant(row, end) {
    if (row < 2 || row > end) throw Error("Select a cell in an applicant row.");
  }
  async function togglePhotos() {
    requireEditor();
    return withSheet(async (ctx,sh,end) => {
      const col = sh.getRange("A:A").load("columnHidden");
      if (end < 2) throw Error("No applicant rows found.");
      const photos = sh.getRange("A2:A"+end).load("valueTypes");
      const files = sh.getRange("AK2:AM"+end).load("values");
      await ctx.sync();
      const show = col.columnHidden;
      col.columnHidden = !show;
      if (show) {
        col.format.columnWidth = 243;
        photos.format.horizontalAlignment = Excel.HorizontalAlignment.center;
        photos.format.verticalAlignment = Excel.VerticalAlignment.center;
      }
      for (let i=0; i<end-1; i++) {
        const height = rowHeight(show, photos.valueTypes[i][0] !== Excel.RangeValueType.empty, files.values[i]);
        photos.getCell(i,0).format.rowHeight = height;
        if ((i+1)%300 === 0) await ctx.sync();
      }
      if (show) sh.getRange("A1").select();
      await ctx.sync();
    });
  }
  async function freezeHeader() {
    requireEditor();
    return withSheet(async (ctx,sh) => {
      sh.freezePanes.unfreeze();
      sh.freezePanes.freezeRows(1);
      await ctx.sync();
    });
  }
  async function clearFilters() {
    requireEditor();
    return withSheet(async (ctx,sh) => {
      const f=sh.autoFilter.load("enabled");
      await ctx.sync();
      if (f.enabled) { f.clearCriteria(); await ctx.sync(); }
    });
  }
  async function goFiles() {
    return withSheet(async (ctx,sh,end,row) => {
      applicant(row,end);
      sh.getRange("AK"+row+":AM"+row).select();
      await ctx.sync();
    });
  }
  async function photo() {
    return withSheet(async (ctx,sh,end,row) => {
      applicant(row,end);
      const c=sh.getRange("A"+row).load("columnHidden,valueTypes,rowHidden");
      const name=sh.getRange("D"+row).load("text");
      await ctx.sync();
      if (c.columnHidden || c.rowHidden) throw Error("Show the photo column and row before previewing.");
      if (c.valueTypes[0][0] === Excel.RangeValueType.empty) throw Error("No photo in this row.");
      const img=c.getImage();
      await ctx.sync();
      if (!img.value) throw Error("Excel could not render this photo.");
      return {row, name:name.text[0][0], src:"data:image/png;base64,"+img.value};
    });
  }
  async function find(term) {
    return withSheet(async (ctx,sh,end) => {
      if (end<2) return [];
      const cells=sh.getRange("B2:D"+end).load("text");
      await ctx.sync();
      return matchRows(cells.text,term);
    });
  }
  async function select(hit) {
    return withSheet(async (ctx,sh,end) => {
      applicant(hit.row,end);
      const c=sh.getRange("B"+hit.row).load("text,rowHidden");
      await ctx.sync();
      if(c.text[0][0] !== hit.id) throw Error("The row changed. Search again.");
      if(c.rowHidden) throw Error("The result is hidden. Check the sheet filters.");
      sh.getRange("D"+hit.row).select();
      await ctx.sync();
    });
  }
  return {photo,find,select,goFiles,clearFilters,freezeHeader,togglePhotos,checkHeaders,rowHeight,matchRows};
})();
