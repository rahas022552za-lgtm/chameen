const SPREADSHEET_ID = '1rxtNnizr-IOAjoUrT7_o9dQfsaupJxM-mhGry6NUJAU';
const SHEET_NAME = 'tasks';
const HEADERS = ['id', 'subject', 'title', 'details', 'priority', 'deadline', 'completed', 'created_at'];

function getSheet_() {
  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatDeadline_(value, tz) {
  if (!value) return '';
  if (value instanceof Date) {
    return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  }
  return String(value).trim();
}

function formatTimestamp_(value) {
  if (!value) return '';
  if (value instanceof Date) {
    return value.toISOString();
  }
  return String(value).trim();
}

function toBoolean_(value) {
  if (typeof value === 'boolean') return value;
  const normalized = String(value).trim().toLowerCase();
  return normalized === 'true' || normalized === '1' || normalized === 'yes';
}

function readAllTasks_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const tz = sheet.getParent().getSpreadsheetTimeZone() || 'Asia/Bangkok';
  const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const tasks = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const id = String(row[0] || '').trim();
    const title = String(row[2] || '').trim();
    if (!id && !title) continue;
    tasks.push({
      __backendId: id || ('row_' + (i + 2)),
      subject: String(row[1] || '').trim(),
      title: title,
      details: String(row[3] || ''),
      priority: String(row[4] || 'medium').trim() || 'medium',
      deadline: formatDeadline_(row[5], tz),
      completed: toBoolean_(row[6]),
      created_at: formatTimestamp_(row[7])
    });
  }
  return tasks;
}

function findRowIndexById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1 || !id) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === id) {
      return i + 2;
    }
  }
  return -1;
}

function writeRow_(sheet, rowIndex, task) {
  const textRange = sheet.getRange(rowIndex, 1, 1, 6);
  textRange.setNumberFormat('@');
  sheet.getRange(rowIndex, 8, 1, 1).setNumberFormat('@');
  sheet.getRange(rowIndex, 1, 1, HEADERS.length).setValues([[
    String(task.__backendId || ''),
    String(task.subject || ''),
    String(task.title || ''),
    String(task.details || ''),
    String(task.priority || 'medium'),
    String(task.deadline || ''),
    Boolean(task.completed),
    String(task.created_at || '')
  ]]);
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const sheet = getSheet_();
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'list';
    if (action === 'ping') {
      return jsonResponse_({ ok: true, sheet: SHEET_NAME });
    }
    return jsonResponse_({ ok: true, tasks: readAllTasks_(sheet) });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = e && e.postData && e.postData.contents
      ? JSON.parse(e.postData.contents)
      : {};
    const action = body.action || 'list';
    const sheet = getSheet_();

    if (action === 'list') {
      return jsonResponse_({ ok: true, tasks: readAllTasks_(sheet) });
    }

    if (action === 'create') {
      const input = body.task || {};
      const task = {
        __backendId: String(input.__backendId || Utilities.getUuid()),
        subject: String(input.subject || ''),
        title: String(input.title || '').trim(),
        details: String(input.details || ''),
        priority: String(input.priority || 'medium'),
        deadline: String(input.deadline || ''),
        completed: Boolean(input.completed),
        created_at: String(input.created_at || new Date().toISOString())
      };
      if (!task.title) {
        return jsonResponse_({ ok: false, error: 'กรุณาระบุชื่องาน' });
      }
      const nextRow = sheet.getLastRow() + 1;
      writeRow_(sheet, nextRow, task);
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, task: task, tasks: readAllTasks_(sheet) });
    }

    if (action === 'update') {
      const input = body.task || {};
      const id = String(input.__backendId || body.id || '').trim();
      const rowIndex = findRowIndexById_(sheet, id);
      if (rowIndex === -1) {
        return jsonResponse_({ ok: false, error: 'ไม่พบงานที่ต้องการแก้ไขใน Google Sheet' });
      }
      const task = {
        __backendId: id,
        subject: String(input.subject || ''),
        title: String(input.title || '').trim(),
        details: String(input.details || ''),
        priority: String(input.priority || 'medium'),
        deadline: String(input.deadline || ''),
        completed: Boolean(input.completed),
        created_at: String(input.created_at || '')
      };
      writeRow_(sheet, rowIndex, task);
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, task: task, tasks: readAllTasks_(sheet) });
    }

    if (action === 'delete') {
      const input = body.task || {};
      const id = String(input.__backendId || body.id || '').trim();
      const rowIndex = findRowIndexById_(sheet, id);
      if (rowIndex === -1) {
        return jsonResponse_({ ok: false, error: 'ไม่พบงานที่ต้องการลบใน Google Sheet' });
      }
      sheet.deleteRow(rowIndex);
      SpreadsheetApp.flush();
      return jsonResponse_({ ok: true, tasks: readAllTasks_(sheet) });
    }

    return jsonResponse_({ ok: false, error: 'ไม่รองรับคำสั่ง: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
