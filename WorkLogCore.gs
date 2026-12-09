// ============================================
// WORKLOG TRACKER + STOCK TRACKER - v3 (optimized)
// Changes from v2:
//  - LockService wraps all multi-write ops (no race conditions)
//  - getNextSerial uses PropertiesService (O(1), atomic)
//  - Migration check runs once, cached in ScriptProperties
//  - getWorkLogs accepts ?since=ISO&limit=N for incremental sync
//  - All GET responses include serverTime for cache validation
//  - getWorkLogs strips full photoTimeline (use ?mode=timeline&id=X)
//  - ?mode=photo&id=X&stage=N endpoint for on-demand photo fetch
//  - Removed dead code: doDelete, addStockForMachine
//  - Input validation on all POST handlers
// ============================================
// SETUP:
// 1. Google Sheet -> Extensions -> Apps Script
// 2. Paste ALL this code (REPLACE existing)
// 3. Run `setup()` once manually (Run > setup > Run)
// 4. Deploy -> Manage Deployments -> Edit -> New Version -> Deploy
// 5. Execute as: "Me" | Access: "Anyone"
// ============================================

const LOG_SHEET = "WorkLogs";
const STOCK_SHEET = "Stock";
const SERIAL_START = 1001;
const SCHEMA_VERSION = "3";

// Sheet columns (1-indexed):
// 1=ID, 2=Date, 3=Machine, 4=Work Type, 5=Quantity, 6=Status,
// 7=Notes, 8=Photo Timeline (JSON), 9=Completed Qty, 10=Parent ID, 11=Created At

// ============ ONE-TIME SETUP ============

function setup() {
  initLogSheet();
  initStockSheet();
  ensureStockMachines();
  const props = PropertiesService.getScriptProperties();
  const existingSerial = props.getProperty('nextSerial');
  if (!existingSerial) {
    const sheet = initLogSheet();
    const data = sheet.getDataRange().getValues();
    let maxSerial = SERIAL_START - 1;
    for (let i = 1; i < data.length; i++) {
      const val = Number(data[i][0]);
      if (val > maxSerial) maxSerial = val;
    }
    props.setProperty('nextSerial', String(maxSerial + 1));
  }
  props.setProperty('schemaVersion', SCHEMA_VERSION);
  const stockSheet = initStockSheet();
  const stockData = stockSheet.getDataRange().getValues();
  Logger.log('Setup complete. Serial starts at: ' + props.getProperty('nextSerial'));
  Logger.log('WorkLogs rows: ' + (initLogSheet().getLastRow() - 1));
  Logger.log('Stock rows: ' + (stockData.length - 1));
}

// ============ INIT SHEETS ============

function initSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
    for (let i = 1; i <= headers.length; i++) {
      if (i !== 8) sheet.autoResizeColumn(i);
    }
  }
  return sheet;
}

function initLogSheet() {
  const sheet = initSheet(LOG_SHEET, [
    "ID", "Date", "Machine", "Work Type",
    "Quantity", "Status", "Notes", "Photo Timeline",
    "Completed Qty", "Parent ID", "Created At"
  ]);
  const props = PropertiesService.getScriptProperties();
  const currentVersion = props.getProperty('schemaVersion');
  if (currentVersion !== SCHEMA_VERSION) {
    migrateLogSheet(sheet);
    props.setProperty('schemaVersion', SCHEMA_VERSION);
  }
  return sheet;
}

function migrateLogSheet(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 11) {
    const allHeaders = ["ID", "Date", "Machine", "Work Type",
      "Quantity", "Status", "Notes", "Photo Timeline",
      "Completed Qty", "Parent ID", "Created At"];
    for (let i = lastCol; i < 11; i++) {
      sheet.getRange(1, i + 1).setValue(allHeaders[i]);
      sheet.getRange(1, i + 1).setFontWeight("bold");
    }
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const status = String(data[i][5] || "");
      const qty = Number(data[i][4]) || 1;
      if (status === "Completed") {
        sheet.getRange(i + 1, 9).setValue(qty);
      } else {
        sheet.getRange(i + 1, 9).setValue(0);
      }
      sheet.getRange(i + 1, 10).setValue("");
      const oldPhoto = String(data[i][7] || "");
      if (oldPhoto && !oldPhoto.startsWith("[")) {
        const timeline = [{ date: String(data[i][1] || ""), stage: "started", note: "", photo: oldPhoto }];
        sheet.getRange(i + 1, 8).setValue(JSON.stringify(timeline));
      }
    }
  }
}

function initStockSheet() {
  return initSheet(STOCK_SHEET, [
    "Machine", "Current Stock", "Sold Today", "Sold Total", "Last Updated"
  ]);
}

function ensureStockMachines() {
  const sheet = initStockSheet();
  const machines = ["Flour Filter Machine", "Parota Cutter Machine"];
  const data = sheet.getDataRange().getValues();
  const existing = {};
  for (let i = 1; i < data.length; i++) {
    existing[data[i][0]] = i + 1;
  }
  for (const machine of machines) {
    if (!existing[machine]) {
      sheet.appendRow([machine, 0, 0, 0, new Date().toLocaleString()]);
    }
  }
}

// ============ PHOTO TIMELINE HELPERS ============

function normalizePhotoTimeline(raw) {
  if (!raw) return [];
  const s = String(raw).trim();
  if (!s) return [];
  if (s.startsWith("[")) {
    try {
      const parsed = JSON.parse(s);
      if (Array.isArray(parsed)) return parsed;
    } catch (e) {
      Logger.log('Bad timeline JSON: ' + e.message);
      return [];
    }
  }
  if (s.startsWith("data:image") || s.length > 100) {
    return [{ date: "", stage: "started", note: "", photo: s }];
  }
  return [];
}

function appendToTimeline(existingRaw, newEntry) {
  const timeline = normalizePhotoTimeline(existingRaw);
  timeline.push(newEntry);
  return JSON.stringify(timeline);
}

// ============ POST ============

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    return jsonOut({ success: false, message: 'Server busy, please try again' });
  }
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    if (action === "saveLog") return saveWorkLog(data);
    else if (action === "updateJob") return updateJob(data);
    else if (action === "completeJob") return completeJob(data);
    else if (action === "addStock") return updateStock(data, "add");
    else if (action === "sellStock") return updateStock(data, "sell");
    else if (action === "adjustStock") return updateStock(data, "adjust");
    else if (action === "resetDailySales") return resetDailySales(data);
    else if (action === "deleteEntry") return deleteWorkLog(data.id);
    else return jsonOut({ success: false, message: "Unknown action: " + action });
  } catch (error) {
    return jsonOut({ success: false, message: error.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function getNextSerial() {
  const props = PropertiesService.getScriptProperties();
  const current = parseInt(props.getProperty('nextSerial') || String(SERIAL_START), 10);
  props.setProperty('nextSerial', String(current + 1));
  return current;
}

function getTodayStr() {
  const d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}

// ============ INPUT VALIDATION ============

function validateString(v, maxLen) {
  if (v === undefined || v === null) return '';
  return String(v).substring(0, maxLen || 500);
}

function validateNumber(v, defaultVal, minVal, maxVal) {
  const n = Number(v);
  if (isNaN(n)) return defaultVal;
  if (minVal !== undefined && n < minVal) return defaultVal;
  if (maxVal !== undefined && n > maxVal) return defaultVal;
  return n;
}

function validatePhoto(photo) {
  if (!photo) return '';
  const s = String(photo);
  if (s.length > 5000000) {
    throw new Error('Photo too large (' + Math.round(s.length / 1024) + 'KB). Please use a smaller image.');
  }
  return s;
}

// ============ SAVE NEW WORK LOG ============

function saveWorkLog(data) {
  const sheet = initLogSheet();
  const id = String(getNextSerial());
  const machine = validateString(data.machine, 100);
  if (!machine) return jsonOut({ success: false, message: 'Machine name required' });
  const workType = validateString(data.workType, 50);
  const date = validateString(data.date, 20) || getTodayStr();
  const status = ['Completed', 'In Progress', 'On Hold'].indexOf(data.status) >= 0 ? data.status : 'Completed';
  const qty = validateNumber(data.quantity, 1, 1, 9999);
  const notes = validateString(data.notes, 2000);
  const image = validatePhoto(data.image);
  let photoTimeline = [];
  if (image) {
    photoTimeline = [{ date: date, stage: "started", note: notes, photo: image }];
  }
  const completedQty = status === "Completed" ? qty : 0;
  sheet.appendRow([id, date, machine, workType, qty, status, notes, JSON.stringify(photoTimeline), completedQty, "", new Date().toISOString()]);
  return jsonOut({ success: true, message: "Work log saved!", id: id, serverTime: new Date().toISOString(), addToStockPrompt: status === "Completed" && workType === "Packing" });
}

// ============ UPDATE ACTIVE JOB ============

function updateJob(data) {
  const sheet = initLogSheet();
  const jobData = sheet.getDataRange().getValues();
  const jobId = String(data.id);
  if (!jobId || jobId === 'undefined') return jsonOut({ success: false, message: 'Job ID required' });
  const notes = validateString(data.notes, 2000);
  const image = validatePhoto(data.image);
  for (let i = 1; i < jobData.length; i++) {
    if (String(jobData[i][0]) === jobId) {
      const existingTimeline = normalizePhotoTimeline(jobData[i][7]);
      const newEntry = { date: getTodayStr(), stage: "update", note: notes };
      if (image) newEntry.photo = image;
      existingTimeline.push(newEntry);
      sheet.getRange(i + 1, 8).setValue(JSON.stringify(existingTimeline));
      if (notes) {
        const todayLabel = new Date().toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
        const oldNotes = String(jobData[i][6] || "");
        const newNotes = oldNotes ? oldNotes + "\n" + todayLabel + ": " + notes : todayLabel + ": " + notes;
        sheet.getRange(i + 1, 7).setValue(newNotes);
      }
      const newId = String(getNextSerial());
      const machine = jobData[i][2];
      const workType = jobData[i][3];
      sheet.appendRow([newId, getTodayStr(), machine, workType + " (Update)", 0, "In Progress", notes || "Daily update logged", JSON.stringify([newEntry]), 0, jobId, new Date().toISOString()]);
      return jsonOut({ success: true, message: "Job updated!", newId: newId, serverTime: new Date().toISOString() });
    }
  }
  return jsonOut({ success: false, message: "Job not found: " + jobId });
}

// ============ COMPLETE JOB ============

function completeJob(data) {
  const sheet = initLogSheet();
  const jobData = sheet.getDataRange().getValues();
  const jobId = String(data.id);
  if (!jobId || jobId === 'undefined') return jsonOut({ success: false, message: 'Job ID required' });
  const completeQty = validateNumber(data.quantity, 0, 1, 9999);
  if (completeQty <= 0) return jsonOut({ success: false, message: "Invalid quantity: " + completeQty });
  const image = validatePhoto(data.image);
  for (let i = 1; i < jobData.length; i++) {
    if (String(jobData[i][0]) === jobId) {
      const totalQty = Number(jobData[i][4]) || 1;
      const oldCompleted = Number(jobData[i][8]) || 0;
      const remaining = totalQty - oldCompleted;
      if (completeQty > remaining) return jsonOut({ success: false, message: "Cannot complete " + completeQty + " - only " + remaining + " remaining" });
      const newCompleted = oldCompleted + completeQty;
      const isFullyComplete = (newCompleted >= totalQty);
      sheet.getRange(i + 1, 9).setValue(newCompleted);
      if (isFullyComplete) sheet.getRange(i + 1, 6).setValue("Completed");
      const existingTimeline = normalizePhotoTimeline(jobData[i][7]);
      const newEntry = { date: getTodayStr(), stage: "completed", note: "Completed " + completeQty + " units" };
      if (image) newEntry.photo = image;
      existingTimeline.push(newEntry);
      sheet.getRange(i + 1, 8).setValue(JSON.stringify(existingTimeline));
      const newId = String(getNextSerial());
      const machine = jobData[i][2];
      const workType = jobData[i][3];
      sheet.appendRow([newId, getTodayStr(), machine, workType, completeQty, "Completed", "Completed " + completeQty + " of " + totalQty + " (Job #" + jobId + ")", JSON.stringify([newEntry]), completeQty, jobId, new Date().toISOString()]);
      return jsonOut({ success: true, message: "Completed " + completeQty + " units!", completedQty: newCompleted, remaining: totalQty - newCompleted, fullyComplete: isFullyComplete, newId: newId, serverTime: new Date().toISOString() });
    }
  }
  return jsonOut({ success: false, message: "Job not found: " + jobId });
}

// ============ STOCK UPDATES ============

function updateStock(data, mode) {
  const sheet = initStockSheet();
  ensureStockMachines();
  const stockData = sheet.getDataRange().getValues();
  const machine = validateString(data.machine, 100);
  if (!machine) return jsonOut({ success: false, message: 'Machine required' });
  for (let i = 1; i < stockData.length; i++) {
    if (stockData[i][0] === machine) {
      let currentStock = Number(stockData[i][1]);
      let soldToday = Number(stockData[i][2]);
      let soldTotal = Number(stockData[i][3]);
      if (mode === "add") currentStock += validateNumber(data.quantity, 1, 1, 9999);
      else if (mode === "sell") {
        const sellQty = validateNumber(data.quantity, 1, 1, 9999);
        currentStock -= sellQty; soldToday += sellQty; soldTotal += sellQty;
      } else if (mode === "adjust") currentStock = validateNumber(data.newStock, 0, 0, 999999);
      sheet.getRange(i + 1, 2).setValue(currentStock);
      sheet.getRange(i + 1, 3).setValue(soldToday);
      sheet.getRange(i + 1, 4).setValue(soldTotal);
      sheet.getRange(i + 1, 5).setValue(new Date().toLocaleString());
      return jsonOut({ success: true, message: "Stock updated!", currentStock: currentStock, soldToday: soldToday, soldTotal: soldTotal, serverTime: new Date().toISOString() });
    }
  }
  if (mode === "add" || mode === "adjust") {
    const currentStock = mode === "add" ? validateNumber(data.quantity, 1, 1, 9999) : validateNumber(data.newStock, 0, 0, 999999);
    sheet.appendRow([machine, currentStock, 0, 0, new Date().toLocaleString()]);
    return jsonOut({ success: true, message: "Machine added to stock!", currentStock: currentStock, soldToday: 0, soldTotal: 0, serverTime: new Date().toISOString() });
  }
  return jsonOut({ success: false, message: "Machine not found in stock" });
}

function resetDailySales(data) {
  const sheet = initStockSheet();
  const stockData = sheet.getDataRange().getValues();
  for (let i = 1; i < stockData.length; i++) sheet.getRange(i + 1, 3).setValue(0);
  return jsonOut({ success: true, message: "Daily sales reset", serverTime: new Date().toISOString() });
}

// ============ GET ============

function doGet(e) {
  try {
    const mode = e.parameter.mode;
    const since = e.parameter.since;
    const limit = e.parameter.limit ? parseInt(e.parameter.limit, 10) : 0;
    const offset = e.parameter.offset ? parseInt(e.parameter.offset, 10) : 0;
    if (mode === "stock") return getStockData();
    else if (mode === "activeJobs") return getActiveJobs();
    else if (mode === "photo") return getSinglePhoto(e.parameter.id, e.parameter.stage);
    else if (mode === "timeline") return getTimeline(e.parameter.id);
    else return getWorkLogs(since, limit, offset, e.parameter.nophoto);
  } catch (error) {
    return jsonOut({ entries: [], error: error.toString(), serverTime: new Date().toISOString() });
  }
}

function getSinglePhoto(id, stageStr) {
  if (!id) return jsonOut({ success: false, message: 'ID required' });
  const sheet = initLogSheet();
  const data = sheet.getDataRange().getValues();
  const stageIdx = stageStr ? parseInt(stageStr, 10) : -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      const timeline = normalizePhotoTimeline(data[i][7]);
      if (stageIdx >= 0 && stageIdx < timeline.length) {
        const photo = timeline[stageIdx].photo || '';
        return jsonOut({ photo: photo, hasPhoto: !!photo });
      }
      const latestPhoto = timeline.length > 0 ? (timeline[timeline.length - 1].photo || '') : '';
      return jsonOut({ photo: latestPhoto, hasPhoto: !!latestPhoto });
    }
  }
  return jsonOut({ success: false, message: 'Entry not found: ' + id });
}

function getTimeline(id) {
  if (!id) return jsonOut({ success: false, message: 'ID required' });
  const sheet = initLogSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      const timeline = normalizePhotoTimeline(data[i][7]);
      return jsonOut({ success: true, id: id, machine: data[i][2], timeline: timeline, serverTime: new Date().toISOString() });
    }
  }
  return jsonOut({ success: false, message: 'Entry not found: ' + id });
}

function getWorkLogs(since, limit, offset, nophoto) {
  const sheet = initLogSheet();
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return jsonOut({ entries: [], serverTime: new Date().toISOString() });
  const entries = [];
  const sinceMs = since ? new Date(since).getTime() : 0;
  let skipped = 0;
  let included = 0;
  for (let i = data.length - 1; i >= 1; i--) {
    const row = data[i];
    const createdAtStr = String(row[10] || '');
    const createdAtMs = createdAtStr ? new Date(createdAtStr).getTime() : 0;
    if (sinceMs && createdAtMs && createdAtMs <= sinceMs) continue;
    if (skipped < (offset || 0)) { skipped++; continue; }
    let timeline = null, photoCount = 0, hasPhoto = false;
    const rawTl = String(row[7] || '');
    if (nophoto) {
      // Fast path: no JSON parsing of multi-MB photo strings
      photoCount = rawTl.startsWith('[') ? (rawTl.match(/"stage"/g) || []).length : (rawTl ? 1 : 0);
      hasPhoto = rawTl.indexOf('"photo"') >= 0 || rawTl.indexOf('data:image') >= 0;
    } else {
      timeline = normalizePhotoTimeline(rawTl);
      photoCount = timeline.length;
      hasPhoto = photoCount > 0 && !!timeline[timeline.length - 1].photo;
    }
    entries.push({
      id: row[0], date: row[1], machine: row[2], workType: row[3], quantity: row[4],
      status: row[5], notes: row[6], hasPhoto: hasPhoto, photoCount: photoCount,
      photoBase64: (nophoto || !timeline) ? '' : (hasPhoto ? timeline[timeline.length - 1].photo : ''),
      completedQty: Number(row[8]) || 0, parentId: row[9] || "", createdAt: createdAtStr
    });
    included++;
    if (limit && included >= limit) break;
  }
  return jsonOut({ entries: entries, serverTime: new Date().toISOString(), count: entries.length, hasMore: limit ? entries.length >= limit : false });
}

function getActiveJobs() {
  const sheet = initLogSheet();
  const data = sheet.getDataRange().getValues();
  const activeJobs = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = String(row[5] || "");
    const parentId = String(row[9] || "");
    if (status === "In Progress" && parentId === "") {
      const timeline = normalizePhotoTimeline(row[7]);
      const latestPhoto = timeline.length > 0 ? (timeline[timeline.length - 1].photo || "") : "";
      activeJobs.push({
        id: row[0], date: row[1], machine: row[2], workType: row[3],
        quantity: Number(row[4]) || 1, status: status, notes: row[6],
        photoCount: timeline.length, photoTimeline: timeline, latestPhoto: latestPhoto,
        completedQty: Number(row[8]) || 0, createdAt: row[10]
      });
    }
  }
  return jsonOut({ activeJobs: activeJobs, serverTime: new Date().toISOString() });
}

function getStockData() {
  const sheet = initStockSheet();
  ensureStockMachines();
  const data = sheet.getDataRange().getValues();
  const stock = {};
  for (let i = 1; i < data.length; i++) {
    stock[data[i][0]] = { machine: data[i][0], currentStock: Number(data[i][1]), soldToday: Number(data[i][2]), soldTotal: Number(data[i][3]), lastUpdated: data[i][4] };
  }
  return jsonOut({ stock: stock, serverTime: new Date().toISOString() });
}

// ============ DELETE ============

function deleteWorkLog(deleteId) {
  const sheet = initLogSheet();
  const data = sheet.getDataRange().getValues();
  const idStr = String(deleteId);
  if (!idStr || idStr === 'undefined') return jsonOut({ success: false, message: 'ID required' });
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === idStr) {
      sheet.deleteRow(i + 1);
      return jsonOut({ success: true, message: "Deleted", serverTime: new Date().toISOString() });
    }
  }
  return jsonOut({ success: false, message: "Entry not found with ID: " + idStr });
}

// ============ JSON OUTPUT HELPER ============

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
