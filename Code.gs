// ============================================================
// PRODUCTION SCHEDULING TOOL — Google Apps Script
// Paste this into: Extensions → Apps Script → Code.gs
// Then click Save, then run setupSpreadsheet() FIRST
// ============================================================

// ── STEP 1: Run this ONCE to build all sheets & data ────────
function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Remove default sheet if it exists
  const sheets = ss.getSheets();
  
  buildPartsDB(ss);
  buildDataInput(ss);
  buildWeeklyPlan(ss);
  buildDailyPlan(ss);

  // Remove any blank default "Sheet1"
  sheets.forEach(s => {
    if (s.getName() === "Sheet1") ss.deleteSheet(s);
  });

  // Reorder sheets
  const order = ["PartsDB", "DataInput", "WeeklyPlan", "Daily Plan"];
  order.forEach((name, i) => {
    const sh = ss.getSheetByName(name);
    if (sh) ss.setActiveSheet(sh), ss.moveActiveSheet(i + 1);
  });

  ss.getSheetByName("DataInput").activate();
  SpreadsheetApp.getUi().alert("✅ Setup complete!\n\nNow go to the DataInput sheet and click the 'SCHEDULE WEEKLY' button.");
}


// ── STEP 2: This is triggered by the button ─────────────────
function scheduleWeekly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const wsInput = ss.getSheetByName("DataInput");
  const wsWeek  = ss.getSheetByName("WeeklyPlan");
  const wsParts = ss.getSheetByName("PartsDB");

  if (!wsInput || !wsWeek || !wsParts) {
    SpreadsheetApp.getUi().alert("Error: Missing sheets. Please run setupSpreadsheet() first.");
    return;
  }

  // ── Read weekly capacity from DataInput col G rows 3-8 ──
  let weekCap = 0;
  for (let r = 3; r <= 8; r++) {
    const v = wsInput.getRange(r, 7).getValue();
    if (typeof v === "number" && v > 0) weekCap += v;
  }
  if (weekCap <= 0) {
    SpreadsheetApp.getUi().alert("Weekly Capacity is 0!\nCheck Daily Capacity column G in DataInput.");
    return;
  }
  let remCap = weekCap;

  // ── Build cycle time lookup from PartsDB ──
  const pLastRow = wsParts.getLastRow();
  const ctMap = {};
  if (pLastRow >= 3) {
    const pData = wsParts.getRange(3, 1, pLastRow - 2, 3).getValues();
    pData.forEach(row => {
      if (row[0]) ctMap[row[0].toString().trim()] = parseFloat(row[2]) || 5.0;
    });
  }

  // ── Clear WeeklyPlan ──
  wsWeek.clearContents();
  wsWeek.clearFormats();

  // ── Title row ──
  const now = new Date();
  const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "MM/dd/yyyy hh:mm a");
  wsWeek.getRange("A1:L1").merge()
    .setValue(`WEEKLY PRODUCTION PLAN  —  Generated: ${dateStr}`)
    .setBackground("#002F5F").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(12)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  wsWeek.setRowHeight(1, 28);

  // ── Headers ──
  const headers = ["ISO Week","Week Start","Week End","Part Number","Description",
                   "Adj. Qty","Sched Qty","Sched Time (min)","Sched Time (hrs)",
                   "Rem Cap (min)","Rem Cap (hrs)","Leftover Qty"];
  wsWeek.getRange(2, 1, 1, 12).setValues([headers])
    .setBackground("#1F5C99").setFontColor("#FFFFFF")
    .setFontWeight("bold").setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  wsWeek.setRowHeight(2, 20);

  // ── Calculate ISO week & dates ──
  const targetDate = new Date();
  targetDate.setDate(targetDate.getDate() + 7);
  const isoWeek = getISOWeek(targetDate);
  const wkStart = getMondayOfWeek(targetDate);
  const wkEnd   = new Date(wkStart); wkEnd.setDate(wkEnd.getDate() + 6);

  // ── Group header ──
  const wkStartStr = Utilities.formatDate(wkStart, Session.getScriptTimeZone(), "MMM dd");
  const wkEndStr   = Utilities.formatDate(wkEnd,   Session.getScriptTimeZone(), "MMM dd, yyyy");
  wsWeek.getRange("A3:L3").merge()
    .setValue(`  ISO WEEK ${isoWeek}   ${wkStartStr} – ${wkEndStr}`)
    .setBackground("#D9E8F5").setFontColor("#002F5F")
    .setFontWeight("bold").setHorizontalAlignment("left");
  wsWeek.setRowHeight(3, 18);

  // ── Parts loop ──
  const lastRow = wsInput.getLastRow();
  let weekRow = 4;

  for (let r = 3; r <= lastRow; r++) {
    const rowData = wsInput.getRange(r, 1, 1, 3).getValues()[0];
    const partNum = rowData[0] ? rowData[0].toString().trim() : "";
    const desc    = rowData[1] ? rowData[1].toString().trim() : "";
    const qty     = parseFloat(rowData[2]) || 0;
    if (!partNum || qty <= 0) continue;

    const cycleTime = ctMap[partNum] || 5.0;
    let schedQty, leftover;

    if (qty * cycleTime <= remCap) {
      schedQty = qty; leftover = 0;
    } else if (remCap > 0) {
      schedQty = Math.floor(remCap / cycleTime);
      leftover = qty - schedQty;
    } else {
      schedQty = 0; leftover = qty;
    }

    const schedTime = schedQty * cycleTime;
    remCap -= schedTime;

    const rowBg = weekRow % 2 === 0 ? "#D9E8F5" : "#FFFFFF";
    const rowValues = [[isoWeek, wkStart, wkEnd, partNum, desc,
                        qty, schedQty, round2(schedTime), round2(schedTime/60),
                        round2(remCap), round2(remCap/60), leftover]];

    const range = wsWeek.getRange(weekRow, 1, 1, 12);
    range.setValues(rowValues).setBackground(rowBg)
      .setFontSize(10).setVerticalAlignment("middle");
    wsWeek.setRowHeight(weekRow, 16);

    // Date formats
    wsWeek.getRange(weekRow, 2).setNumberFormat("MM/DD/YYYY");
    wsWeek.getRange(weekRow, 3).setNumberFormat("MM/DD/YYYY");
    wsWeek.getRange(weekRow, 8, 1, 4).setNumberFormat("#,##0.00");

    // Align
    wsWeek.getRange(weekRow, 1, 1, 4).setHorizontalAlignment("center");
    wsWeek.getRange(weekRow, 5).setHorizontalAlignment("left");
    wsWeek.getRange(weekRow, 6, 1, 7).setHorizontalAlignment("center");

    // Borders
    range.setBorder(true,true,true,true,false,false,"#BFBFBF", SpreadsheetApp.BorderStyle.SOLID);

    // Leftover highlight
    if (leftover > 0) {
      wsWeek.getRange(weekRow, 12)
        .setBackground("#FCE4D6").setFontColor("#C00000").setFontWeight("bold");
    }
    weekRow++;
  }

  // ── Totals row ──
  const used = weekCap - remCap;
  const totalsRange = wsWeek.getRange(weekRow, 1, 1, 12);
  totalsRange.setBackground("#FFF2CC");
  wsWeek.getRange(weekRow, 5).setValue("WEEK TOTALS").setFontWeight("bold").setHorizontalAlignment("center");
  wsWeek.getRange(weekRow, 8).setValue(round2(used)).setFontWeight("bold").setHorizontalAlignment("center");
  wsWeek.getRange(weekRow, 9).setValue(round2(used/60)).setFontWeight("bold").setHorizontalAlignment("center");
  wsWeek.getRange(weekRow, 10).setValue(round2(remCap)).setFontWeight("bold").setHorizontalAlignment("center");
  wsWeek.getRange(weekRow, 11).setValue(round2(remCap/60)).setFontWeight("bold").setHorizontalAlignment("center");
  totalsRange.setBorder(true,true,true,true,false,false,"#BFBFBF", SpreadsheetApp.BorderStyle.SOLID);
  wsWeek.setRowHeight(weekRow, 18);
  weekRow += 2;

  // ── Capacity summary block ──
  const util = (used / weekCap * 100).toFixed(1);
  const summaryData = [
    ["CAPACITY SUMMARY", ""],
    ["Weekly Capacity (min):", weekCap.toLocaleString()],
    ["Weekly Capacity (hrs):", (weekCap/60).toFixed(1)],
    ["Used (min):", used.toFixed(1)],
    ["Used (hrs):", (used/60).toFixed(1)],
    ["Remaining (min):", remCap.toFixed(1)],
    ["Remaining (hrs):", (remCap/60).toFixed(1)],
    [`Utilization:`, `${util}%`],
  ];
  summaryData.forEach((row, i) => {
    const lr = wsWeek.getRange(weekRow + i, 9);
    const vr = wsWeek.getRange(weekRow + i, 11);
    lr.setValue(row[0]); vr.setValue(row[1]);
    lr.setBorder(true,true,true,true,false,false,"#BFBFBF",SpreadsheetApp.BorderStyle.SOLID);
    vr.setBorder(true,true,true,true,false,false,"#BFBFBF",SpreadsheetApp.BorderStyle.SOLID);
    vr.setHorizontalAlignment("center");
    if (i === 0) {
      wsWeek.getRange(weekRow, 9, 1, 3).merge()
        .setBackground("#1F5C99").setFontColor("#FFFFFF")
        .setFontWeight("bold").setHorizontalAlignment("center");
    } else if (i % 2 === 0) {
      lr.setBackground("#D9E8F5"); vr.setBackground("#D9E8F5");
    }
    if (i === 7) {
      lr.setBackground("#E2EFDA").setFontColor("#375623").setFontWeight("bold");
      vr.setBackground("#E2EFDA").setFontColor("#375623").setFontWeight("bold");
    }
    wsWeek.setRowHeight(weekRow + i, 17);
  });

  // ── Auto-resize columns ──
  wsWeek.autoResizeColumns(1, 12);
  wsWeek.setFrozenRows(2);

  // ── Switch to WeeklyPlan ──
  wsWeek.activate();

  SpreadsheetApp.getUi().alert(
    `✅ Weekly Plan Generated!\n\n` +
    `Capacity:   ${weekCap.toLocaleString()} min (${(weekCap/60).toFixed(1)} hrs)\n` +
    `Used:       ${used.toFixed(1)} min (${(used/60).toFixed(1)} hrs)\n` +
    `Remaining:  ${remCap.toFixed(1)} min (${(remCap/60).toFixed(1)} hrs)\n` +
    `Utilization: ${util}%`
  );
}


// ── SHEET BUILDERS ───────────────────────────────────────────

function buildPartsDB(ss) {
  let ws = ss.getSheetByName("PartsDB") || ss.insertSheet("PartsDB");
  ws.clearContents(); ws.clearFormats();

  ws.getRange("A1:C1").merge()
    .setValue("⚙  PARTS DATABASE")
    .setBackground("#002F5F").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(13).setHorizontalAlignment("center");
  ws.setRowHeight(1, 28);

  ws.getRange("A2:C2").setValues([["Part Number","Description","Cycle Time (min/unit)"]])
    .setBackground("#1F5C99").setFontColor("#FFFFFF")
    .setFontWeight("bold").setHorizontalAlignment("center");

  const parts = [
    ["0014121-SP","STUB SHAFT,HEX - FS 7000",5.003],
    ["0015336-SP","ICE CHUTE; LOWER",5.001],
    ["0015337-SP","ICE CHUTE; UPPER",5.001],
    ["0020687","KIT,SOFT ICE (FS7100)",5.001],
    ["01-0423/01-SP5","ELBOW,SS,1/4 BARB X 1/4 BARB,5PK",5.005],
    ["0016897-SP","SHROUD,ICE WHEEL - FS7X00",5.001],
    ["82-2779","KIT,INSTALL,BIB-3/8,10 & 12 VL",0.075],
    ["01-0012-SP125","ADAPTOR,1/4 BARB X DOLE,125PK",5.002],
    ["01-0212/01-SP5","CAP,SS,3/8 FLARE,5PK",5.017],
    ["01-0334/01-SP5","ADAPTOR,SS,3/8 MFLR X 3/8 NPT,5PK",5.001],
    ["82-7717","ICE CHUTE ASSEMBLY,SENSATION",6.683],
    ["82-3987","ICE CHUTE ASSY,MERCURY",6.683],
    ["82-3987-SP","ICE CHUTE ASSY,MERCURY",13.353],
    ["82-5262/01","KIT,BLUE,FRT SODA/WATER PUSH BUTTON,VLV",5.003],
    ["85-3161-21-21222","TOWER,UNICORN,T/C,PC,GB,LFCV",35.000],
    ["82-6578","FRONT ASSY,UNICORN,RECIRC,T/C,PC,CC,LFVC",32.500],
    ["82-4402","BOX ASSY,FUNCTION,UNCRN,4P,LFCV",10.000],
    ["85-0408-020505","1522 ICE WELL 8C CIR. 316L SS",15.000],
    ["51-6596","ICE MAKER ADAPTER ASSY,30 INCH,ACIB",10.041],
    ["82-7414","KIT,LEV ID PANEL,PC,CAPACITIVE TOUCH",5.100],
  ];
  ws.getRange(3, 1, parts.length, 3).setValues(parts);
  parts.forEach((_, i) => {
    const bg = i % 2 === 0 ? "#D9E8F5" : "#FFFFFF";
    ws.getRange(i + 3, 1, 1, 3).setBackground(bg).setFontSize(10);
    ws.setRowHeight(i + 3, 16);
  });
  ws.setColumnWidth(1, 180); ws.setColumnWidth(2, 380); ws.setColumnWidth(3, 180);
}

function buildDataInput(ss) {
  let ws = ss.getSheetByName("DataInput") || ss.insertSheet("DataInput");
  ws.clearContents(); ws.clearFormats();

  // Title
  ws.getRange("A1:C1").merge()
    .setValue("📋  DATA INPUT — Production Requirements")
    .setBackground("#002F5F").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(13).setHorizontalAlignment("center");
  ws.setRowHeight(1, 28);

  // Parts headers
  ws.getRange("A2:C2").setValues([["Part Number","Description","Quantity"]])
    .setBackground("#1F5C99").setFontColor("#FFFFFF")
    .setFontWeight("bold").setHorizontalAlignment("center");

  const parts = [
    ["0014121-SP","STUB SHAFT,HEX - FS 7000",1000],
    ["0015336-SP","ICE CHUTE; LOWER",1000],
    ["0015337-SP","ICE CHUTE; UPPER",500],
    ["0020687","KIT,SOFT ICE (FS7100)",1500],
    ["01-0423/01-SP5","ELBOW,SS,1/4 BARB X 1/4 BARB,5PK",300],
    ["0016897-SP","SHROUD,ICE WHEEL - FS7X00",300],
    ["82-2779","KIT,INSTALL,BIB-3/8,10 & 12 VL",200],
    ["01-0012-SP125","ADAPTOR,1/4 BARB X DOLE,125PK",300],
    ["01-0212/01-SP5","CAP,SS,3/8 FLARE,5PK",300],
    ["01-0334/01-SP5","ADAPTOR,SS,3/8 MFLR X 3/8 NPT,5PK",300],
    ["82-7717","ICE CHUTE ASSEMBLY,SENSATION",300],
    ["82-3987","ICE CHUTE ASSY,MERCURY",300],
    ["82-3987-SP","ICE CHUTE ASSY,MERCURY",150],
    ["82-5262/01","KIT,BLUE,FRT SODA/WATER PUSH BUTTON,VLV",400],
    ["85-3161-21-21222","TOWER,UNICORN,T/C,PC,GB,LFCV",4],
    ["82-6578","FRONT ASSY,UNICORN,RECIRC,T/C,PC,CC,LFVC",4],
    ["82-4402","BOX ASSY,FUNCTION,UNCRN,4P,LFCV",2],
    ["85-0408-020505","1522 ICE WELL 8C CIR. 316L SS",10],
    ["51-6596","ICE MAKER ADAPTER ASSY,30 INCH,ACIB",0],
    ["82-7414","KIT,LEV ID PANEL,PC,CAPACITIVE TOUCH",0],
  ];
  ws.getRange(3, 1, parts.length, 3).setValues(parts);
  parts.forEach((_, i) => {
    const bg = i % 2 === 0 ? "#D9E8F5" : "#FFFFFF";
    ws.getRange(i+3, 1, 1, 3).setBackground(bg).setFontSize(10);
    ws.setRowHeight(i + 3, 16);
  });

  // Capacity section title
  ws.getRange("E1:H1").merge()
    .setValue("🏭  CAPACITY SETTINGS")
    .setBackground("#002F5F").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(12).setHorizontalAlignment("center");

  ws.getRange("E2:H2").setValues([["Days","Daily Workers","Daily Capacity (min)","Weekly Total (min)"]])
    .setBackground("#1F5C99").setFontColor("#FFFFFF")
    .setFontWeight("bold").setHorizontalAlignment("center");

  const caps = [
    ["Monday",15,6450],["Tuesday",18,7740],["Wednesday",19,8170],
    ["Thursday",13,5590],["Friday",15,6450],["Saturday",0,0]
  ];
  caps.forEach((row, i) => {
    const r = i + 3;
    const bg = i % 2 === 0 ? "#D9E8F5" : "#FFFFFF";
    ws.getRange(r, 5, 1, 3).setValues([row]).setBackground(bg)
      .setHorizontalAlignment("center").setFontSize(10);
    ws.setRowHeight(r, 16);
  });

  // Weekly total formula
  ws.getRange("H3:H8").merge()
    .setFormula("=SUM(G3:G8)")
    .setBackground("#4472C4").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(14)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");

  // Column widths
  ws.setColumnWidth(1, 180); ws.setColumnWidth(2, 340); ws.setColumnWidth(3, 100);
  ws.setColumnWidth(4, 20);
  ws.setColumnWidth(5, 110); ws.setColumnWidth(6, 120); ws.setColumnWidth(7, 160); ws.setColumnWidth(8, 160);

  // Add the schedule button via drawing
  addScheduleButton(ss, ws);
}

function addScheduleButton(ss, ws) {
  // Insert a drawing-based button in row 10 cols E-H area
  // We style a cell as a button and add a named range trigger
  ws.getRange("E10:H11").merge()
    .setValue("▶  CLICK HERE → SCHEDULE WEEKLY")
    .setBackground("#217346").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(12)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  ws.setRowHeight(10, 26); ws.setRowHeight(11, 26);

  ws.getRange("E13").setValue("⬆  Assign this cell to run: scheduleWeekly")
    .setFontColor("#595959").setFontStyle("italic").setFontSize(9);
}

function buildWeeklyPlan(ss) {
  let ws = ss.getSheetByName("WeeklyPlan") || ss.insertSheet("WeeklyPlan");
  ws.clearContents(); ws.clearFormats();
  ws.getRange("A1:L1").merge()
    .setValue("📅  WEEKLY PRODUCTION PLAN  —  Click 'Schedule Weekly' to populate")
    .setBackground("#002F5F").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(12).setHorizontalAlignment("center");
  ws.setRowHeight(1, 28);

  const headers = ["ISO Week","Week Start","Week End","Part Number","Description",
                   "Adj. Qty","Sched Qty","Sched Time (min)","Sched Time (hrs)",
                   "Rem Cap (min)","Rem Cap (hrs)","Leftover Qty"];
  ws.getRange(2, 1, 1, 12).setValues([headers])
    .setBackground("#1F5C99").setFontColor("#FFFFFF")
    .setFontWeight("bold").setHorizontalAlignment("center");
  ws.setRowHeight(2, 20);
  ws.setFrozenRows(2);

  const widths = [80,110,110,160,340,90,90,130,130,120,120,110];
  widths.forEach((w, i) => ws.setColumnWidth(i+1, w));
}

function buildDailyPlan(ss) {
  let ws = ss.getSheetByName("Daily Plan") || ss.insertSheet("Daily Plan");
  ws.clearContents(); ws.clearFormats();
  ws.getRange("A1:F1").merge()
    .setValue("📆  DAILY PRODUCTION PLAN")
    .setBackground("#002F5F").setFontColor("#FFFFFF")
    .setFontWeight("bold").setFontSize(13).setHorizontalAlignment("center");
  ws.setRowHeight(1, 28);
  ws.getRange("A2:F2").setValues([["Day","Part Number","Description","Daily Qty","Time (min)","Notes"]])
    .setBackground("#1F5C99").setFontColor("#FFFFFF")
    .setFontWeight("bold").setHorizontalAlignment("center");
  ws.getRange("A4:F4").merge()
    .setValue("  ⚡ Run Schedule Weekly macro to populate this sheet")
    .setBackground("#F2F2F2").setFontColor("#595959").setFontStyle("italic");
}


// ── UTILITIES ────────────────────────────────────────────────

function getISOWeek(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
}

function getMondayOfWeek(date) {
  const d = new Date(date);
  const day = d.getDay();
  const diff = d.getDate() - day + (day === 0 ? -6 : 1);
  return new Date(d.setDate(diff));
}

function round2(n) { return Math.round(n * 100) / 100; }


// ── MENU ─────────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🏭 Production Scheduler")
    .addItem("▶ Schedule Weekly", "scheduleWeekly")
    .addSeparator()
    .addItem("🔧 Setup / Reset All Sheets", "setupSpreadsheet")
    .toUi();
}
