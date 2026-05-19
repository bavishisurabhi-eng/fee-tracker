// ============================================================
//  FEE TRACKER — Google Apps Script Backend
//  Paste this entire file into your Apps Script editor.
//  Then: Deploy → New Deployment → Web App
//        Execute as: Me | Who has access: Anyone
//  Copy the Web App URL into the app Settings screen.
// ============================================================

const SH_BATCHES  = 'Batches';
const SH_STUDENTS = 'Students';
const SH_PAYMENTS = 'Payments';

// ── Router ────────────────────────────────────────────────
function doGet(e) {
  try {
    const action = e.parameter.action;
    let result;
    switch (action) {
      case 'getBatches':   result = getBatches();                       break;
      case 'getStudents':  result = getStudents();                      break;
      case 'getPayments':  result = getPayments(e.parameter.month);     break;
      case 'ping':         result = { ok: true };                       break;
      default:             result = { error: 'Unknown action: '+action };
    }
    return json(result);
  } catch (err) {
    return json({ error: err.toString() });
  }
}

function doPost(e) {
  try {
    const data   = JSON.parse(e.postData.contents);
    let result;
    switch (data.action) {
      case 'savePayment': result = savePayment(data); break;
      case 'addStudent':  result = addStudent(data);  break;
      case 'addBatch':    result = addBatch(data);    break;
      case 'delStudent':  result = delStudent(data);  break;
      default:            result = { error: 'Unknown action' };
    }
    return json(result);
  } catch (err) {
    return json({ error: err.toString() });
  }
}

function json(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

// ── Ensure sheets exist with correct headers ──────────────
function ensureSheet(name, headers) {
  let sh = ss().getSheetByName(name);
  if (!sh) {
    sh = ss().insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  }
  return sh;
}

// ── BATCHES ───────────────────────────────────────────────
function getBatches() {
  const sh   = ensureSheet(SH_BATCHES,
    ['ID','Name','Subject','Days','Fee','Teacher','Notes']);
  const rows = sh.getDataRange().getValues();
  return rows.slice(1).filter(r => r[0]).map(r => ({
    id: r[0], name: r[1], subject: r[2],
    days: r[3], fee: Number(r[4]) || 0,
    teacher: r[5], notes: r[6]
  }));
}

function addBatch(data) {
  const sh  = ensureSheet(SH_BATCHES,
    ['ID','Name','Subject','Days','Fee','Teacher','Notes']);
  const pfx = { 'English & Math': 'EM', 'Art & Craft': 'ART', 'Spanish': 'SPA' };
  const id  = (pfx[data.subject] || 'BT') + '-' + Date.now().toString().slice(-4);
  sh.appendRow([id, data.name, data.subject, data.days,
                Number(data.fee) || 0, data.teacher || '', data.notes || '']);
  return { success: true, id };
}

// ── STUDENTS ──────────────────────────────────────────────
function getStudents() {
  const sh = ensureSheet(SH_STUDENTS,
    ['Name','Parent','WhatsApp','EngMath Batch','Art Batch','Spanish Batch']);
  const batches  = getBatches();
  const feeMap   = {};
  batches.forEach(b => { feeMap[b.name] = b.fee; });

  const rows = sh.getDataRange().getValues();
  return rows.slice(1).filter(r => r[0]).map(r => {
    const em  = r[3] || '', art = r[4] || '', spa = r[5] || '';
    const fee = (feeMap[em] || 0) + (feeMap[art] || 0) + (feeMap[spa] || 0);
    const enrolled = [em, art, spa].filter(Boolean);
    return {
      name: r[0], parent: r[1], whatsapp: String(r[2]),
      emBatch: em, artBatch: art, spaBatch: spa,
      totalFee: fee,
      batchSummary: enrolled.join(' | ')
    };
  });
}

function addStudent(data) {
  const sh = ensureSheet(SH_STUDENTS,
    ['Name','Parent','WhatsApp','EngMath Batch','Art Batch','Spanish Batch']);
  // Check duplicate
  const rows = sh.getDataRange().getValues();
  const dup  = rows.slice(1).find(r => r[0].toLowerCase() === data.name.toLowerCase());
  if (dup) return { error: 'Student already exists: ' + data.name };
  sh.appendRow([data.name, data.parent, data.whatsapp,
                data.emBatch || '', data.artBatch || '', data.spaBatch || '']);
  return { success: true };
}

function delStudent(data) {
  const sh   = ensureSheet(SH_STUDENTS,
    ['Name','Parent','WhatsApp','EngMath Batch','Art Batch','Spanish Batch']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.name) {
      sh.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { error: 'Student not found' };
}

// ── PAYMENTS ──────────────────────────────────────────────
// One row per student per month. Upsert on save.
function getPayments(month) {
  const sh = ensureSheet(SH_PAYMENTS,
    ['Month','Student','Amount Paid','Mode','Date Paid']);
  if (!month) return [];
  const rows = sh.getDataRange().getValues();
  return rows.slice(1)
    .filter(r => r[0] === month && r[1])
    .map(r => ({
      month:      r[0],
      student:    r[1],
      amountPaid: Number(r[2]) || 0,
      mode:       r[3] || '',
      datePaid:   r[4] ? Utilities.formatDate(
                    new Date(r[4]), Session.getScriptTimeZone(), 'dd-MMM-yyyy') : ''
    }));
}

function savePayment(data) {
  const sh   = ensureSheet(SH_PAYMENTS,
    ['Month','Student','Amount Paid','Mode','Date Paid']);
  const rows = sh.getDataRange().getValues();
  let   idx  = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.month && rows[i][1] === data.student) {
      idx = i + 1; break;
    }
  }
  const row = [data.month, data.student,
               Number(data.amountPaid) || 0,
               data.mode || '', data.datePaid || ''];
  if (idx > 0) sh.getRange(idx, 1, 1, 5).setValues([row]);
  else         sh.appendRow(row);
  return { success: true };
}
