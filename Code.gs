// 工程檢修派工 — Google Apps Script 後端（綁定在試算表上）
var RECORD_SHEET = '派工紀錄';
var CONFIG_SHEET = '設定';
var RECORD_HEAD = ['編號', '建立時間', '部門', '派工人員', '任務簡述', '發起日', '派發對象', '完工日', '承辦人員'];
var CONFIG_HEAD = ['部門', '工務人員'];
var DEPARTMENTS = [
  '平織課', '針織課', '染整課', '整理一課', '整理二課',
  '倉管課', '品研部', '廠務部', '其他部門'
];

// 部署前先手動執行一次：建立兩個分頁並完成授權。重複執行不會動到已有資料。
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  recordSheet(ss);
  configSheet(ss);
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var res;
  try {
    res = handle(p.action, p.data ? JSON.parse(p.data) : {});
  } catch (err) {
    res = { success: false, error: err.message };
  }
  var json = JSON.stringify(res);
  if (/^\w+$/.test(p.callback || '')) {
    return ContentService.createTextOutput(p.callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function handle(action, data) {
  if (['list', 'create', 'finish'].indexOf(action) < 0) throw new Error('unknown_action');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000); // 多人同時送出時排隊，避免互相覆蓋
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = recordSheet(ss);
    if (action === 'create') createCase(ss, sheet, data);
    if (action === 'finish') finishCase(ss, sheet, data);
    SpreadsheetApp.flush();
    return { success: true, config: readConfig(ss), cases: readCases(ss, sheet) };
  } finally {
    lock.releaseLock();
  }
}

function createCase(ss, sheet, d) {
  var id = required(d.id, 40);
  var row = [
    text(id), new Date(), text(required(d.department, 100)), text(required(d.dispatcher, 50)),
    text(required(d.task, 300)), validDate(d.startDate), text(required(d.target, 50)), '', ''
  ];
  // 斷線重送的同一張單不重複寫入
  if (readCases(ss, sheet).some(function (c) { return c.id === id; })) return;
  sheet.appendRow(row);
}

function finishCase(ss, sheet, d) {
  var c = readCases(ss, sheet).filter(function (x) { return x.id === d.id; })[0];
  if (!c) throw new Error('not_found');
  var done = validDate(d.doneDate);
  if (done < c.startDate) throw new Error('bad_date');
  if (!Array.isArray(d.assignees) || !d.assignees.length) throw new Error('missing_field');
  var names = d.assignees.map(function (n) { return required(n, 200); }).join('、');
  if (c.doneDate) {
    if (c.doneDate === done && c.assignees.join('、') === names) return; // 斷線重送
    throw new Error('already_done');
  }
  sheet.getRange(c.row, 8, 1, 2).setValues([[done, text(names)]]);
}

// 新的在前
function readCases(ss, sheet) {
  var tz = ss.getSpreadsheetTimeZone();
  var cases = [];
  sheet.getDataRange().getValues().forEach(function (r, i) {
    if (i === 0 || !String(r[4]).trim()) return;
    var id = String(r[0]).trim();
    if (!id) { // 直接在試算表手動加的案件，自動補編號
      id = 'm' + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
      sheet.getRange(i + 1, 1).setValue(text(id));
    }
    cases.push({
      row: i + 1, id: id, department: String(r[2]), dispatcher: String(r[3]), task: String(r[4]),
      startDate: readDate(r[5], tz), target: String(r[6]), doneDate: readDate(r[7], tz),
      assignees: String(r[8]).split(/[,，、;；\n]/).map(function (s) { return s.trim(); }).filter(Boolean)
    });
  });
  return cases.reverse();
}

function readConfig(ss) {
  var rows = configSheet(ss).getDataRange().getValues().slice(1);
  function column(i) {
    return rows.map(function (r) { return String(r[i] === undefined ? '' : r[i]).trim(); }).filter(Boolean);
  }
  return { departments: column(0), staff: column(1) };
}

function recordSheet(ss) {
  var sheet = ss.getSheetByName(RECORD_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(RECORD_SHEET);
    sheet.appendRow(RECORD_HEAD);
    sheet.setFrozenRows(1);
    sheet.getRange('B2:B').setNumberFormat('yyyy/mm/dd hh:mm');
    sheet.getRange('F2:F').setNumberFormat('yyyy/mm/dd');
    sheet.getRange('H2:H').setNumberFormat('yyyy/mm/dd');
    sheet.getRange('A1:G1').setBackground('#fff2cc').setFontWeight('bold');
    sheet.getRange('H1:I1').setBackground('#cfe2f3').setFontWeight('bold');
  }
  return sheet;
}

function configSheet(ss) {
  var sheet = ss.getSheetByName(CONFIG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_SHEET);
    sheet.appendRow(CONFIG_HEAD);
    DEPARTMENTS.forEach(function (d) { sheet.appendRow([d, '']); });
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function required(v, max) {
  v = String(v == null ? '' : v).trim();
  if (!v) throw new Error('missing_field');
  if (v.length > max) throw new Error('too_long');
  return v;
}
function validDate(v) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v || '') || isNaN(Date.parse(v))) throw new Error('bad_date');
  return v;
}
// 前置單引號：讓試算表當純文字存，不會把「=…」變公式、「5-1」變日期
function text(v) { return "'" + v; }
function readDate(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var m = String(v).trim().match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
