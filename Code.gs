// ============================================================
// EDM Pallet Tracker — Google Apps Script Backend
// Paste this entire file into your Apps Script editor
// Replace SPREADSHEET_ID below with your actual Sheet ID
// ============================================================

var SPREADSHEET_ID = "PASTE_YOUR_SPREADSHEET_ID_HERE";
var SHEET_NAME     = "Pallet Log";
var CONFIG_SHEET   = "Config";

// ---- CORS helper ----
function corsResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---- GET handler ----
function doGet(e) {
  var action = e.parameter.action || "";
  try {
    if (action === "read")       return corsResponse(readLog());
    if (action === "config")     return corsResponse(readConfig());
    if (action === "nextseq")    return corsResponse(getNextSeq());
    return corsResponse({ ok: false, error: "Unknown action" });
  } catch(err) {
    return corsResponse({ ok: false, error: err.message });
  }
}

// ---- POST handler ----
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var action = data.action || "";
    if (action === "append")   return corsResponse(appendEntry(data));
    if (action === "update")   return corsResponse(updateEntry(data));
    if (action === "delete")   return corsResponse(deleteEntry(data));
    if (action === "config")   return corsResponse(saveConfig(data));
    return corsResponse({ ok: false, error: "Unknown action" });
  } catch(err) {
    return corsResponse({ ok: false, error: err.message });
  }
}

// ---- Read all rows ----
function readLog() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var ws = ss.getSheetByName(SHEET_NAME);
  if (!ws) return { ok: false, error: "Sheet not found" };
  var data = ws.getDataRange().getValues();
  if (data.length <= 1) return { ok: true, rows: [] };
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (!r[0]) continue;
    rows.push({
      seq:              r[0]  || "",
      date:             r[1]  || "",
      time:             r[2]  || "",
      shift:            r[3]  || "",
      type:             r[4]  || "",
      status:           r[5]  || "",
      dispatch_status:  r[6]  || "In Storage",
      customer:         r[7]  || "",
      dispatch_date:    r[8]  || "",
      notes:            r[9]  || "",
      ts:               r[10] || ""
    });
  }
  return { ok: true, rows: rows };
}

// ---- Get next sequence number ----
function getNextSeq() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var ws = ss.getSheetByName(SHEET_NAME);
  if (!ws) return { ok: true, next: 1 };
  var data = ws.getDataRange().getValues();
  var max = 0;
  for (var i = 1; i < data.length; i++) {
    var val = String(data[i][0]).replace("PAL-", "");
    var num = parseInt(val);
    if (!isNaN(num) && num > max) max = num;
  }
  return { ok: true, next: max + 1 };
}

// ---- Append a new entry ----
function appendEntry(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var ws = ss.getSheetByName(SHEET_NAME);
  if (!ws) {
    ws = ss.insertSheet(SHEET_NAME);
    ws.appendRow(["Sequence No.","Date","Time","Shift","Pallet Type","Prod. Status",
                  "Dispatch Status","Customer","Dispatch Date","Notes","Logged At"]);
  }
  var nextSeq = getNextSeq().next;
  var seqStr  = "PAL-" + String(nextSeq).padStart(5, "0");
  var now     = new Date();
  var date    = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd");
  var time    = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm");
  var ts      = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  ws.appendRow([
    seqStr,
    date,
    time,
    "Shift " + data.shift,
    data.type,
    data.status,
    "In Storage",
    "",
    "",
    data.notes || "",
    ts
  ]);
  return { ok: true, seq: seqStr };
}

// ---- Update a field on an existing entry ----
function updateEntry(data) {
  var ss  = SpreadsheetApp.openById(SPREADSHEET_ID);
  var ws  = ss.getSheetByName(SHEET_NAME);
  var all = ws.getDataRange().getValues();
  var fieldMap = {
    "status":           6,
    "dispatch_status":  7,
    "customer":         8,
    "dispatch_date":    9,
    "notes":            10,
    "shift":            4,
    "type":             5
  };
  var col = fieldMap[data.field];
  if (!col) return { ok: false, error: "Unknown field" };
  for (var i = 1; i < all.length; i++) {
    if (all[i][0] === data.seq) {
      ws.getRange(i + 1, col).setValue(data.value);
      return { ok: true };
    }
  }
  return { ok: false, error: "Pallet not found" };
}

// ---- Delete an entry ----
function deleteEntry(data) {
  var ss  = SpreadsheetApp.openById(SPREADSHEET_ID);
  var ws  = ss.getSheetByName(SHEET_NAME);
  var all = ws.getDataRange().getValues();
  for (var i = 1; i < all.length; i++) {
    if (all[i][0] === data.seq) {
      ws.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: "Not found" };
}

// ---- Read config (pallet types, shifts) ----
function readConfig() {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var ws = ss.getSheetByName(CONFIG_SHEET);
  if (!ws) return defaultConfig();
  var data = ws.getDataRange().getValues();
  var types  = [];
  var shifts = [];
  var section = "";
  for (var i = 0; i < data.length; i++) {
    var val = String(data[i][0]).trim();
    if (val === "PALLET_TYPES") { section = "types"; continue; }
    if (val === "SHIFTS")       { section = "shifts"; continue; }
    if (!val) continue;
    if (section === "types")  types.push(val);
    if (section === "shifts") shifts.push(val);
  }
  if (!types.length || !shifts.length) return defaultConfig();
  return { ok: true, pallet_types: types, shifts: shifts };
}

// ---- Save config ----
function saveConfig(data) {
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var ws = ss.getSheetByName(CONFIG_SHEET);
  if (!ws) ws = ss.insertSheet(CONFIG_SHEET);
  ws.clearContents();
  ws.appendRow(["PALLET_TYPES"]);
  (data.pallet_types || []).forEach(function(t) { ws.appendRow([t]); });
  ws.appendRow([""]);
  ws.appendRow(["SHIFTS"]);
  (data.shifts || []).forEach(function(s) { ws.appendRow([s]); });
  return { ok: true };
}

function defaultConfig() {
  return {
    ok: true,
    pallet_types: ["Banana pallet", "Citrus pallet", "Cement pallet", "Food grade pallet"],
    shifts: ["A", "B"]
  };
}
