/**
 * คลองอุดม PR Studio — Google Apps Script (Web App) for multi-event Google Sheets sync
 *
 * Sheets used in the spreadsheet:
 *   "ทะเบียนผู้ร่วมทำบุญ"  A:K  one row per donor (K = รหัสงาน links to the event)
 *   "รายการงาน"           A:H  one row per event; I:J are ARRAYFORMULA columns (count / total)
 *   "สรุปยอดรวม"          dashboard built from formulas (not touched by this script)
 *
 * Deploy: Deploy > Manage deployments > (edit the existing Web App) > Version: New version > Deploy
 *         Execute as: Me • Who has access: Anyone   (keeps the same /exec URL)
 */

const SPREADSHEET_ID = '1w4LL6a_vTYeREd6XSnQeJ-S7rUGh1iXLBWyTMbUNzAM';
const DONOR_SHEET = 'ทะเบียนผู้ร่วมทำบุญ';
const EVENT_SHEET = 'รายการงาน';

const DONOR_HEADERS = ['รหัสอ้างอิง', 'เวลาที่บันทึก', 'งาน', 'รูปแบบ', 'คำขึ้นต้น', 'ชื่อผู้ร่วมบุญ/บริษัท',
  'จำนวนเงิน (บาท)', 'รายการสิ่งของ/โรงทาน', 'รายละเอียด/จำนวน', 'หมายเหตุ', 'รหัสงาน'];
const DONOR_COLS = DONOR_HEADERS.length; // 11 (A:K)

const EVENT_HEADERS = ['รหัสงาน', 'ชื่องาน', 'แม่แบบ (รหัส)', 'วันที่ / สถานที่', 'วัตถุประสงค์',
  'เป้าหมาย (บาท)', 'สถานะ', 'สร้างเมื่อ'];
const EVENT_COLS = EVENT_HEADERS.length; // 8 (A:H)

const MODE_TO_TH = { money: 'สมทบทุน', gift: 'มอบสิ่งของ', rongthan: 'โรงทาน' };
const TH_TO_MODE = { 'สมทบทุน': 'money', 'มอบสิ่งของ': 'gift', 'โรงทาน': 'rongthan' };

// ---------------------------------------------------------------- entry points
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'list';
    if (action === 'list') return json({ ok: true, donors: readDonors(), events: readEvents() });
    return json({ ok: false, error: 'unknown action: ' + action });
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const result = handle(body);
    SpreadsheetApp.flush();
    return json(Object.assign({ ok: true }, result || {}));
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function handle(body) {
  switch (body.action) {
    case 'add':
      if (body.event) upsertEvent(body.event);
      appendDonors([body.donor]);
      return {};
    case 'batchAdd':
      if (body.event) upsertEvent(body.event);
      appendDonors(body.donors || []);
      return {};
    case 'delete':
      deleteDonorRows((d) => String(d.id) === String(body.id));
      return {};
    case 'clearEvent':
      deleteDonorRows((d) => d.eventId === String(body.eventId));
      return {};
    case 'clear': // legacy: wipe every donor row
      clearBody(donorSheet(), DONOR_COLS);
      return {};
    case 'replaceAll':
      replaceAll(body.donors || [], body.events);
      return {};
    case 'saveEvent':
      upsertEvent(body.event);
      return {};
    case 'deleteEvent':
      deleteDonorRows((d) => d.eventId === String(body.eventId));
      deleteEventRow(String(body.eventId));
      return {};
    default:
      throw new Error('unknown action: ' + body.action);
  }
}

// ---------------------------------------------------------------- sheets
function ss() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function donorSheet() {
  let sh = ss().getSheetByName(DONOR_SHEET);
  if (!sh) sh = ss().insertSheet(DONOR_SHEET);
  ensureHeaders(sh, DONOR_HEADERS);
  return sh;
}

function eventSheet() {
  let sh = ss().getSheetByName(EVENT_SHEET);
  if (!sh) {
    sh = ss().insertSheet(EVENT_SHEET);
    sh.getRange('I1').setFormula(`={"จำนวนราย";ARRAYFORMULA(IF(A2:A="",,COUNTIF('${DONOR_SHEET}'!K:K,A2:A)))}`);
    sh.getRange('J1').setFormula(`={"ยอดเงินรวม (บาท)";ARRAYFORMULA(IF(A2:A="",,SUMIF('${DONOR_SHEET}'!K:K,A2:A,'${DONOR_SHEET}'!G:G)))}`);
    sh.setFrozenRows(1);
  }
  ensureHeaders(sh, EVENT_HEADERS);
  return sh;
}

function ensureHeaders(sh, headers) {
  const range = sh.getRange(1, 1, 1, headers.length);
  const current = range.getDisplayValues()[0];
  if (headers.some((h, i) => current[i] !== h)) range.setValues([headers]).setFontWeight('bold');
}

function lastDataRow(sh) {
  // last row that has something in column A (ignores formatting-only rows)
  const n = sh.getLastRow();
  if (n < 2) return 1;
  const colA = sh.getRange(2, 1, n - 1, 1).getDisplayValues();
  for (let i = colA.length - 1; i >= 0; i--) if (String(colA[i][0]).trim() !== '') return i + 2;
  return 1;
}

function clearBody(sh, cols) {
  const last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, cols).clearContent();
}

// ---------------------------------------------------------------- donors
function donorToRow(d) {
  const mode = d.mode || 'money';
  const isMoney = mode === 'money';
  return [
    String(d.id || Date.now()),
    String(d.createdAt || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'HH:mm')),
    String(d.eventLabel || ''),
    MODE_TO_TH[mode] || 'สมทบทุน',
    String(d.status || ''),
    String(d.name || ''),
    isMoney ? (Number(d.amount) || 0) : '',
    mode === 'gift' ? String(d.giftItem || '') : (mode === 'rongthan' ? String(d.foodItem || '') : ''),
    mode === 'gift' ? String(d.giftQty || '') : (mode === 'rongthan' ? String(d.foodQty || '') : ''),
    String(d.note || ''),
    String(d.eventId || '')
  ];
}

function rowToDonor(r) {
  const mode = TH_TO_MODE[String(r[3]).trim()] || 'money';
  return {
    id: String(r[0]),
    createdAt: String(r[1]),
    eventLabel: String(r[2]),
    mode: mode,
    status: String(r[4]),
    name: String(r[5]),
    amount: Number(String(r[6]).replace(/[^0-9.\-]/g, '')) || 0,
    giftItem: mode === 'gift' ? String(r[7]) : '',
    giftQty: mode === 'gift' ? String(r[8]) : '',
    foodItem: mode === 'rongthan' ? String(r[7]) : '',
    foodQty: mode === 'rongthan' ? String(r[8]) : '',
    note: String(r[9]),
    eventId: String(r[10] || '')
  };
}

function readDonors() {
  const sh = donorSheet();
  const last = lastDataRow(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, DONOR_COLS).getDisplayValues()
    .filter((r) => String(r[0]).trim() !== '' && String(r[5]).trim() !== '')
    .map(rowToDonor)
    .reverse(); // newest first, like the web app list
}

function appendDonors(donors) {
  const rows = (donors || []).filter(Boolean).slice().reverse().map(donorToRow); // oldest first
  if (!rows.length) return;
  const sh = donorSheet();
  const existing = new Set(readDonors().map((d) => d.id));
  const fresh = rows.filter((r) => !existing.has(r[0]));
  if (!fresh.length) return;
  const start = lastDataRow(sh) + 1;
  sh.getRange(start, 1, fresh.length, 1).setNumberFormat('@');
  sh.getRange(start, 11, fresh.length, 1).setNumberFormat('@');
  sh.getRange(start, 1, fresh.length, DONOR_COLS).setValues(fresh);
  sh.getRange(start, 7, fresh.length, 1).setNumberFormat('#,##0.00');
}

function deleteDonorRows(predicate) {
  const sh = donorSheet();
  const last = lastDataRow(sh);
  if (last < 2) return;
  const values = sh.getRange(2, 1, last - 1, DONOR_COLS).getDisplayValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (predicate(rowToDonor(values[i]))) sh.deleteRow(i + 2);
  }
}

// ---------------------------------------------------------------- events
function eventToRow(ev) {
  return [
    String(ev.id),
    String(ev.title || ''),
    String(ev.type || 'general-thanks'),
    String(ev.date || ''),
    String(ev.objective || ''),
    Number(ev.goal) || 0,
    ev.status === 'closed' ? 'ปิดแล้ว' : 'เปิดรับ',
    String(ev.createdAt || new Date().toISOString())
  ];
}

function rowToEvent(r) {
  return {
    id: String(r[0]),
    title: String(r[1]),
    type: String(r[2]) || 'general-thanks',
    date: String(r[3]),
    objective: String(r[4]),
    goal: Number(String(r[5]).replace(/[^0-9.]/g, '')) || 0,
    status: String(r[6]).trim() === 'ปิดแล้ว' ? 'closed' : 'open',
    createdAt: String(r[7])
  };
}

function readEvents() {
  const sh = eventSheet();
  const last = lastDataRow(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, EVENT_COLS).getDisplayValues()
    .filter((r) => String(r[0]).trim() !== '')
    .map(rowToEvent);
}

function upsertEvent(ev) {
  if (!ev || !ev.id) return;
  const sh = eventSheet();
  const last = lastDataRow(sh);
  const ids = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues().map((r) => String(r[0])) : [];
  const idx = ids.indexOf(String(ev.id));
  const row = idx >= 0 ? idx + 2 : last + 1;
  sh.getRange(row, 1).setNumberFormat('@');
  sh.getRange(row, 1, 1, EVENT_COLS).setValues([eventToRow(ev)]);
  sh.getRange(row, 6).setNumberFormat('#,##0');
  // keep the "งาน" label of this event's donor rows in step with a renamed event
  relabelDonors(String(ev.id), String(ev.title || ''));
}

function relabelDonors(eventId, title) {
  const sh = donorSheet();
  const last = lastDataRow(sh);
  if (last < 2 || !title) return;
  const range = sh.getRange(2, 3, last - 1, 9); // C:K
  const values = range.getDisplayValues();
  let changed = false;
  const labels = values.map((r) => {
    if (r[8] === eventId && r[0] !== title) { changed = true; return [title]; }
    return [r[0]];
  });
  if (changed) sh.getRange(2, 3, last - 1, 1).setValues(labels);
}

function deleteEventRow(eventId) {
  const sh = eventSheet();
  const last = lastDataRow(sh);
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === eventId) sh.deleteRow(i + 2);
}

// ---------------------------------------------------------------- replace everything
function replaceAll(donors, events) {
  const dSh = donorSheet();
  clearBody(dSh, DONOR_COLS);
  const rows = (donors || []).slice().reverse().map(donorToRow);
  if (rows.length) {
    dSh.getRange(2, 1, rows.length, 1).setNumberFormat('@');
    dSh.getRange(2, 11, rows.length, 1).setNumberFormat('@');
    dSh.getRange(2, 1, rows.length, DONOR_COLS).setValues(rows);
    dSh.getRange(2, 7, rows.length, 1).setNumberFormat('#,##0.00');
  }
  if (Array.isArray(events)) {
    const eSh = eventSheet();
    clearBody(eSh, EVENT_COLS); // only A:H — I:J are ARRAYFORMULA columns
    const eRows = events.map(eventToRow);
    if (eRows.length) {
      eSh.getRange(2, 1, eRows.length, 1).setNumberFormat('@');
      eSh.getRange(2, 1, eRows.length, EVENT_COLS).setValues(eRows);
      eSh.getRange(2, 6, eRows.length, 1).setNumberFormat('#,##0');
    }
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor (▶ Run > testList) to authorize and check the connection. */
function testList() {
  Logger.log(JSON.stringify({ donors: readDonors().length, events: readEvents() }, null, 2));
}
