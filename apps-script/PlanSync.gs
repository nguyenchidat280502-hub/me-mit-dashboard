/**
 * ĐỒNG BỘ KẾ HOẠCH THÁNG 12/2026 TRỞ ĐI → SHEET CẦU NỐI (bản thêm 16/12/2026)
 * - Tự tìm tab "MEDIA PLAN THÁNG X" trong file kế hoạch gốc (từ tháng 12/2026 tới tháng sau),
 *   chuẩn hoá về đúng mẫu cột của tab tháng 11 trong Sheet cầu nối để Muse, nút Gửi link
 *   và nút Nhắc đọc được.
 * - Không đụng tab tháng 10, 11 (bộ đồng bộ cũ vẫn lo).
 * - Giữ lại Brief / Link Design / Link Air / Caption mà nhân viên đã nộp qua dashboard
 *   nếu file gốc còn để trống.
 * - Chạy: syncPlanTabsNew() (tay) hoặc setupPlanSync() để tự chạy mỗi 30 phút.
 */
var PSYNC = {
  SRC_ID: '1W-lTZPks7_hPAXvk72R93htVOyd_GiEO',
  FIRST: [2026, 12],
  HEAD: ['Thứ', 'Ngày đăng', 'Giờ', 'Hình thức', 'Nền tảng', 'Nền tảng 2', 'Topic', 'Nội dung bài viết',
         'PIC Content', 'Caption', 'PIC Design', 'Brief', 'Link Design', 'Link Air', 'Check', 'Series']
};

function psCsv_(tab) {
  var url = 'https://docs.google.com/spreadsheets/d/' + PSYNC.SRC_ID + '/gviz/tq?tqx=out:csv&headers=0&sheet=' + encodeURIComponent(tab);
  var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return null;
  return Utilities.parseCsv(res.getContentText());
}
function psNorm_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }

/** Đọc 1 tab plan gốc, trả về các dòng đã chuẩn hoá theo PSYNC.HEAD */
function psReadMonth_(y, m) {
  var names = ['MEDIA PLAN THÁNG ' + m, 'Media Plan THÁNG ' + m, 'MEDIA PLAN THÁNG ' + (m < 10 ? '0' + m : m)];
  var rows = null;
  for (var n = 0; n < names.length && !rows; n++) {
    var r = psCsv_(names[n]);
    // gviz trả tab đầu tiên khi không có tab đúng tên → phải thấy chữ TOPIC trong 3 dòng đầu
    if (r && r.slice(0, 3).some(function (row) { return row.some(function (c) { return /topic/i.test(c); }); })) rows = r;
  }
  if (!rows) return null;
  var head = rows.slice(0, 3);
  var width = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  var lab = [];
  for (var c = 0; c < width; c++) lab.push(head.map(function (r) { return psNorm_(r[c]); }).join(' | '));
  function find(re, after) { for (var c = (after || 0); c < width; c++) if (re.test(lab[c])) return c; return -1; }
  var col = {};
  col.topic = find(/topic/);
  col.form = find(/hình thức/);
  col.p1 = find(/nền t/);
  col.p2 = col.p1 >= 0 ? find(/nền t/, col.p1 + 1) : -1;
  col.series = find(/series/);
  col.content = find(/nội dung/);
  col.picC = find(/p\.?i\.?c\.? content|pic content/);
  if (col.picC < 0) col.picC = find(/người phụ trách/);
  col.caption = col.picC >= 0 && /link|caption/.test(lab[col.picC + 1] || '') ? col.picC + 1 : find(/caption/);
  col.picD = find(/p\.?i\.?c\.? design|pic design/);
  col.brief = find(/brief/);
  col.linkD = col.brief >= 0 && /link/.test(lab[col.brief + 1] || '') ? col.brief + 1 : find(/link design/);
  col.air = find(/link air/);
  col.check = find(/link check|^check/);
  col.time = find(/giờ/);
  // cột ngày: cột đầu tiên có dạng d/m ở phần dữ liệu
  col.date = -1;
  for (var c2 = 0; c2 < Math.min(width, 4) && col.date < 0; c2++) {
    for (var r2 = 1; r2 < Math.min(rows.length, 15); r2++) if (/^\d{1,2}\/\d{1,2}/.test(String(rows[r2][c2]).trim())) { col.date = c2; break; }
  }
  if (col.topic < 0 || col.date < 0) return null;
  function v(r, c) { return c >= 0 ? String(r[c] || '').trim() : ''; }
  var out = [];
  rows.forEach(function (r) {
    var ds = v(r, col.date), topic = v(r, col.topic);
    var mm = ds.match(/^(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?/);
    if (!mm || !topic) return;
    var d = +mm[1], mo = +mm[2], yy = mm[3] ? +mm[3] : (mo > m + 6 ? y - 1 : (mo < m - 6 ? y + 1 : y));
    if (yy < 100) yy += 2000;
    out.push([v(r, 0), new Date(yy, mo - 1, d, 12) /* 12h trưa: tránh lệch ngày do múi giờ */, v(r, col.time), v(r, col.form), v(r, col.p1), v(r, col.p2), topic,
      v(r, col.content), v(r, col.picC), v(r, col.caption), v(r, col.picD), v(r, col.brief), v(r, col.linkD),
      v(r, col.air), v(r, col.check), v(r, col.series)]);
  });
  return out;
}

function syncPlanTabsNew() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var now = new Date();
  var end = new Date(now.getFullYear(), now.getMonth() + 1, 1);
  var log = [];
  for (var d = new Date(PSYNC.FIRST[0], PSYNC.FIRST[1] - 1, 1); d <= end; d = new Date(d.getFullYear(), d.getMonth() + 1, 1)) {
    var y = d.getFullYear(), m = d.getMonth() + 1;
    var rows = psReadMonth_(y, m);
    if (!rows) { log.push('T' + m + ': chưa có tab trong file gốc'); continue; }
    var name = 'MEDIA PLAN THÁNG ' + m;
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    // giữ lại link nhân viên đã nộp nếu file gốc còn trống
    var keep = {};
    if (sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, PSYNC.HEAD.length).getValues().forEach(function (r) {
        var dt = r[1] instanceof Date ? Utilities.formatDate(r[1], ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[1]).split('/').reverse().join('-');
        keep[dt + '|' + String(r[6]).trim()] = r;
      });
    }
    rows.forEach(function (r) {
      var k = Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd') + '|' + r[6];
      var old = keep[k];
      if (!old) return;
      [9, 11, 12, 13].forEach(function (c) { if (!r[c] && old[c]) r[c] = old[c]; });
    });
    sh.clearContents();
    sh.getRange(1, 1, 1, PSYNC.HEAD.length).setValues([PSYNC.HEAD]).setFontWeight('bold');
    if (rows.length) {
      sh.getRange(2, 1, rows.length, PSYNC.HEAD.length).setValues(rows);
      sh.getRange(2, 2, rows.length, 1).setNumberFormat('dd/MM/yyyy');
    }
    log.push('T' + m + ': ' + rows.length + ' dòng');
  }
  var info = ss.getSheetByName('Sync Info');
  if (info) {
    var stamp = ['Đồng bộ plan T12+', Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss'), log.join(' · ')];
    var lab = info.getRange(1, 1, Math.max(info.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
    var at = lab.indexOf(stamp[0]);
    if (at >= 0) info.getRange(at + 1, 1, 1, 3).setValues([stamp]); else info.appendRow(stamp);
  }
  Logger.log(log.join('\n'));
  return log;
}

function setupPlanSync() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncPlanTabsNew') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncPlanTabsNew').timeBased().everyMinutes(30).create();
  return syncPlanTabsNew();
}
