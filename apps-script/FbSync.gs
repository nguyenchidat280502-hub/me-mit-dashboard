/**
 * MẸ MÍT – ĐỒNG BỘ DỮ LIỆU FACEBOOK → SHEET (bản viết lại 12/2026)
 * - Đọc Page ID ở Config!B4, token Page ở Config!B5 (không ghi token trong code).
 * - Ghi vào 3 tab: 📉 Page Insights, 📝 Posts, 🎬 Video Insights (giữ đúng cột cũ).
 * - Posts: chỉ cập nhật cột A–O, KHÔNG đụng cột Đánh giá (N) cho bài cũ và
 *   các cột gắn nhãn tay P–R (Xuất hiện, Topic, Cờ đối chiếu).
 * - Menu "Me Mit" đã có sẵn gọi các hàm: updateAllData, fetchPosts,
 *   fetchPageInsights, fetchDemographics, enableAutoUpdate, disableAutoUpdate.
 */
var MMFB = {
  API: 'https://graph.facebook.com/v21.0/',
  TZ: 'Asia/Ho_Chi_Minh',
  TAB_INS: 'Page Insights',
  TAB_POSTS: 'Posts',
  TAB_VID: 'Video Insights',
  TAB_CFG: 'Config',
  TAB_LOG: 'Log',
  POST_DAYS: 75,      // quét lại bài trong 75 ngày gần nhất để cập nhật số
  INS_BACKFILL: 90    // nếu sheet trống, lấy tối đa 90 ngày
};

/* ---------- tiện ích ---------- */
function mmSheet_(key) {
  var ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById('1WLHVRtp6k_x-46-c9Zrp8MWt9U8OvKAhLSqqArSiPeM');
  var all = ss.getSheets();
  for (var i = 0; i < all.length; i++) if (all[i].getName().indexOf(key) !== -1) return all[i];
  throw new Error('Không tìm thấy tab có tên chứa "' + key + '"');
}
function mmCfg_() {
  var c = mmSheet_(MMFB.TAB_CFG);
  var pageId = String(c.getRange('B4').getValue()).trim();
  var token = String(c.getRange('B5').getValue()).trim();
  if (!pageId) throw new Error('Thiếu Page ID ở Config!B4');
  if (!token) throw new Error('Thiếu token ở Config!B5');
  return { pageId: pageId, token: token };
}
function mmGet_(path, params, token) {
  var q = [];
  params = params || {};
  params.access_token = token;
  for (var k in params) q.push(encodeURIComponent(k) + '=' + encodeURIComponent(params[k]));
  var url = path.indexOf('http') === 0 ? path : MMFB.API + path + '?' + q.join('&');
  for (var attempt = 0; attempt < 3; attempt++) {
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    var body = JSON.parse(res.getContentText() || '{}');
    if (!body.error) return body;
    var code = body.error.code;
    if (code === 190) throw new Error('Token hết hạn hoặc sai (lỗi 190). Lấy token Page mới và dán vào Config!B5.');
    if (code === 4 || code === 17 || code === 32 || code === 613) { Utilities.sleep(5000 * (attempt + 1)); continue; }
    throw new Error('Facebook API: ' + body.error.message);
  }
  throw new Error('Facebook API bị giới hạn tần suất, thử lại sau.');
}
function mmAll_(path, params, token, maxPages) {
  var out = [], body = mmGet_(path, params, token), n = 0;
  while (body) {
    out = out.concat(body.data || []);
    n++;
    if (!body.paging || !body.paging.next || n >= (maxPages || 20)) break;
    body = mmGet_(body.paging.next, null, token);
  }
  return out;
}
function mmDay_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function mmKey_(d) { return Utilities.formatDate(d, MMFB.TZ, 'yyyy-MM-dd'); }
function mmLog_(msg) {
  try { mmSheet_(MMFB.TAB_LOG).appendRow([new Date(), 'FB Sync', msg]); } catch (e) {}
  Logger.log(msg);
}

/* ---------- 1. Page Insights theo ngày ---------- */
function fetchPageInsights() {
  var cfg = mmCfg_();
  var sh = mmSheet_(MMFB.TAB_INS);
  var last = sh.getLastRow();
  var data = last > 1 ? sh.getRange(2, 1, last - 1, 16).getValues() : [];
  var rowOf = {}, lastDate = null;
  data.forEach(function (r, i) {
    if (r[0] instanceof Date) { var k = mmKey_(r[0]); rowOf[k] = i + 2; if (!lastDate || r[0] > lastDate) lastDate = r[0]; }
  });
  var today = mmDay_(new Date());
  var since = lastDate ? new Date(lastDate.getTime() - 3 * 864e5) : new Date(today.getTime() - MMFB.INS_BACKFILL * 864e5);
  var metrics = ['page_total_media_view_unique', 'page_media_view', 'page_daily_follows_unique',
                 'page_daily_unfollows_unique', 'page_views_total', 'page_post_engagements'];
  var byDay = {};
  // API cho tối đa ~90 ngày mỗi lần gọi
  // until tính tới NGÀY MAI: FB trả mốc end_time <= until, nên until = hôm nay chỉ ra tới ngày kia (trễ 2 ngày)
  var tmr = new Date(today.getTime() + 864e5);
  for (var s = new Date(since); s < tmr; s = new Date(s.getTime() + 89 * 864e5)) {
    var u = new Date(Math.min(s.getTime() + 89 * 864e5, tmr.getTime()));
    var res = mmGet_(cfg.pageId + '/insights', {
      metric: metrics.join(','), period: 'day',
      since: Utilities.formatDate(s, 'UTC', 'yyyy-MM-dd'),
      until: Utilities.formatDate(u, 'UTC', 'yyyy-MM-dd')
    }, cfg.token);
    (res.data || []).forEach(function (m) {
      (m.values || []).forEach(function (v) {
        // end_time là cuối ngày → số liệu thuộc về ngày trước đó
        var end = new Date(v.end_time);
        var d = new Date(end.getTime() - 864e5);
        var k = Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
        (byDay[k] = byDay[k] || {})[m.name] = Number(v.value) || 0;
      });
    });
  }
  var keys = Object.keys(byDay).sort();
  if (!keys.length) { mmLog_('Page Insights: không có ngày mới'); return 0; }
  // Tổng follow hiện tại → suy ngược tổng follow từng ngày
  var page = mmGet_(cfg.pageId, { fields: 'followers_count,fan_count' }, cfg.token);
  var fans = Number(page.followers_count || page.fan_count) || '';
  var fansOf = {};
  if (fans !== '') {
    var run = fans;
    for (var i = keys.length - 1; i >= 0; i--) {
      fansOf[keys[i]] = run;
      var x = byDay[keys[i]];
      run -= ((x.page_daily_follows_unique || 0) - (x.page_daily_unfollows_unique || 0));
    }
  }
  var appended = 0, updated = 0;
  keys.forEach(function (k) {
    var x = byDay[k], p = k.split('-');
    var row = [new Date(+p[0], +p[1] - 1, +p[2]),
      x.page_total_media_view_unique || 0, x.page_media_view || 0, '', '',
      fansOf[k] !== undefined ? fansOf[k] : '',
      x.page_daily_follows_unique || 0, x.page_daily_unfollows_unique || 0,
      x.page_views_total || 0, x.page_post_engagements || 0];
    if (rowOf[k]) { sh.getRange(rowOf[k], 1, 1, row.length).setValues([row]); updated++; }
    else { sh.appendRow(row); rowOf[k] = sh.getLastRow(); appended++; }
  });
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).setNumberFormat('dd/MM/yyyy');
  mmLog_('Page Insights: thêm ' + appended + ', cập nhật ' + updated + ' ngày');
  return appended + updated;
}

/* ---------- 2. Bài đăng ---------- */
function mmType_(p) {
  var a = p.attachments && p.attachments.data && p.attachments.data[0];
  var mt = a ? String(a.media_type || '') : '';
  var st = String(p.status_type || '');
  if (mt === 'video' || st === 'added_video' || /reel/.test(p.permalink_url || '')) return 'Video';
  if (mt === 'photo' || mt === 'album' || st === 'added_photos') return 'Ảnh';
  if (mt === 'link' || st === 'shared_story') return 'Link';
  return 'Khác';
}
function mmIns_(p, name) {
  var arr = (p.insights && p.insights.data) || [];
  for (var i = 0; i < arr.length; i++) if (arr[i].name === name) return Number(arr[i].values[0].value) || 0;
  return '';
}
function mmFetchPosts_(cfg) {
  var since = new Date(Date.now() - MMFB.POST_DAYS * 864e5);
  return mmAll_(cfg.pageId + '/published_posts', {
    fields: 'id,created_time,message,permalink_url,status_type,attachments{media_type,target{id}},' +
            'reactions.summary(true).limit(0),comments.summary(true).limit(0),shares,' +
            'insights.metric(post_media_view,post_total_media_view_unique,post_clicks)',
    since: Math.floor(since.getTime() / 1000), limit: 50
  }, cfg.token, 10);
}
function fetchPosts(posts) {
  var cfg = mmCfg_();
  posts = posts || mmFetchPosts_(cfg);
  var sh = mmSheet_(MMFB.TAB_POSTS);
  var last = sh.getLastRow();
  var ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  var rowOf = {};
  ids.forEach(function (id, i) { if (id) rowOf[id] = i + 2; });
  var appended = 0, updated = 0;
  posts.forEach(function (p) {
    var d = new Date(p.created_time);
    var re = (p.reactions && p.reactions.summary && p.reactions.summary.total_count) || 0;
    var co = (p.comments && p.comments.summary && p.comments.summary.total_count) || 0;
    var shs = (p.shares && p.shares.count) || 0;
    var views = mmIns_(p, 'post_media_view');
    var er = views ? Math.round((re + co + shs) / views * 10000) / 100 : '';
    var link = p.permalink_url || ('https://www.facebook.com/' + p.id);
    var head = [p.id, d, mmType_(p), p.message || '', link, link, re, co, shs,
      mmIns_(p, 'post_clicks'), mmIns_(p, 'post_total_media_view_unique'), views, er];
    if (rowOf[p.id]) {
      sh.getRange(rowOf[p.id], 1, 1, 13).setValues([head]);      // A–M
      sh.getRange(rowOf[p.id], 15).setValue(d);                     // O (ISO) – bỏ qua N Đánh giá
      updated++;
    } else {
      sh.appendRow(head.concat(['', d, 'Chưa gắn nhãn', '', '']));
      rowOf[p.id] = sh.getLastRow();
      appended++;
    }
  });
  var n = Math.max(sh.getLastRow() - 1, 1);
  sh.getRange(2, 2, n, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  sh.getRange(2, 15, n, 1).setNumberFormat('yyyy-MM-dd HH:mm');
  mmLog_('Posts: thêm ' + appended + ', cập nhật ' + updated + ' bài');
  return posts;
}

/* ---------- 3. Video / Reels: view, thời gian xem, retention ---------- */
function fetchVideos(posts) {
  var cfg = mmCfg_();
  posts = posts || mmFetchPosts_(cfg);
  var sh = mmSheet_(MMFB.TAB_VID);
  var last = sh.getLastRow();
  var ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  var rowOf = {};
  ids.forEach(function (id, i) { if (id) rowOf[id] = i + 2; });
  var done = 0;
  posts.forEach(function (p) {
    if (mmType_(p) !== 'Video') return;
    var a = p.attachments && p.attachments.data && p.attachments.data[0];
    var vid = a && a.target && a.target.id;
    if (!vid) return;
    var res;
    try { res = mmGet_(vid + '/video_insights', {}, cfg.token); } catch (e) { mmLog_('Video ' + vid + ': ' + e.message); return; }
    var m = {};
    (res.data || []).forEach(function (x) { m[x.name] = x.values && x.values[0] ? x.values[0].value : null; });
    var views = Number(m.fb_reels_total_plays || m.total_video_views || mmIns_(p, 'post_media_view') || 0);
    var viewMs = Number(m.post_video_view_time || m.total_video_view_total_time || 0);
    var avgMs = Number(m.post_video_avg_time_watched || m.total_video_avg_time_watched || 0);
    var ret = m.post_video_retention_graph || m.total_video_retention_graph || null;
    var title = String(p.message || '').split('\n')[0].slice(0, 200);
    var len = '';
    try { len = Number(mmGet_(vid, { fields: 'length' }, cfg.token).length || 0) || ''; } catch (e) {}
    var row = [p.id, mmDay_(new Date(p.created_time)), title, views,
      Math.round(viewMs / 60000), Math.round(avgMs / 100) / 10, ret ? JSON.stringify(ret) : '', new Date(),
      len ? Math.round(len * 10) / 10 : ''].concat(mmVidExtra_(m));
    if (rowOf[p.id]) sh.getRange(rowOf[p.id], 1, 1, 12).setValues([row]);
    else { sh.appendRow(row); rowOf[p.id] = sh.getLastRow(); }
    done++;
  });
  var n = Math.max(sh.getLastRow() - 1, 1);
  mmVidHead_(sh);
  sh.getRange(2, 2, n, 1).setNumberFormat('dd/MM/yyyy');
  sh.getRange(2, 8, n, 1).setNumberFormat('d/M/yyyy HH:mm');
  mmLog_('Video Insights: cập nhật ' + done + ' video');
  return done;
}

/** Cột J–L của Video Insights: Follow từ video, Lượt phát, Lượt xem lại */
function mmVidExtra_(m) {
  var n = function (v) { return v == null || v === '' ? '' : Number(v) || 0; };
  return [n(m.post_video_followers), n(m.fb_reels_total_plays), n(m.fb_reels_replay_count)];
}
function mmVidHead_(sh) {
  var h = ['Độ dài (giây)', 'Follow từ video', 'Lượt phát', 'Lượt xem lại'];
  if (sh.getRange(1, 9, 1, 4).getValues()[0].join('') !== h.join('')) sh.getRange(1, 9, 1, 4).setValues([h]);
}
/** Chạy 1 lần: cập nhật lại toàn bộ video cũ (độ dài + Follow từ video + lượt phát + xem lại) */
function backfillVideoAll() {
  var cfg = mmCfg_();
  var sh = mmSheet_(MMFB.TAB_VID);
  var last = sh.getLastRow();
  if (last < 2) return 0;
  mmVidHead_(sh);
  var vals = sh.getRange(2, 1, last - 1, 12).getValues();
  var done = 0, t0 = Date.now();
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (!r[0] || (r[8] !== '' && r[10] !== '')) continue;
    if (Date.now() - t0 > 5 * 60 * 1000) { mmLog_('backfillVideoAll: dừng do quá 5 phút, chạy lại để làm tiếp'); break; }
    try {
      var a = mmGet_(String(r[0]), { fields: 'attachments{target{id}}' }, cfg.token);
      var vid = a.attachments && a.attachments.data && a.attachments.data[0] && a.attachments.data[0].target && a.attachments.data[0].target.id;
      if (!vid) continue;
      var res = mmGet_(vid + '/video_insights', {}, cfg.token), m = {};
      (res.data || []).forEach(function (x) { m[x.name] = x.values && x.values[0] ? x.values[0].value : null; });
      var len = r[8] || Number(mmGet_(vid, { fields: 'length' }, cfg.token).length || 0) || '';
      sh.getRange(i + 2, 9, 1, 4).setValues([[len ? Math.round(len * 10) / 10 : ''].concat(mmVidExtra_(m))]);
      done++;
    } catch (e) { mmLog_('Video ' + r[0] + ': ' + e.message); }
  }
  mmLog_('backfillVideoAll: ' + done + ' video');
  try { SpreadsheetApp.getActiveSpreadsheet().toast('Đã cập nhật ' + done + ' video', 'Mẹ Mít', 5); } catch (e) {}
  return done;
}

/** Chạy 1 lần: điền Độ dài (giây) cho các video cũ còn trống cột I (cần để tính giữ chân 3 giây đúng) */
function backfillVideoLength() {
  var cfg = mmCfg_();
  var sh = mmSheet_(MMFB.TAB_VID);
  var last = sh.getLastRow();
  if (last < 2) return 0;
  if (!sh.getRange(1, 9).getValue()) sh.getRange(1, 9).setValue('Độ dài (giây)');
  var vals = sh.getRange(2, 1, last - 1, 9).getValues();
  var done = 0;
  vals.forEach(function (r, i) {
    if (!r[0] || r[8]) return;
    try {
      var a = mmGet_(String(r[0]), { fields: 'attachments{target{id}}' }, cfg.token);
      var vid = a.attachments && a.attachments.data && a.attachments.data[0] && a.attachments.data[0].target && a.attachments.data[0].target.id;
      if (!vid) return;
      var len = Number(mmGet_(vid, { fields: 'length' }, cfg.token).length || 0);
      if (len) { sh.getRange(i + 2, 9).setValue(Math.round(len * 10) / 10); done++; }
    } catch (e) { mmLog_('Độ dài video ' + r[0] + ': ' + e.message); }
  });
  mmLog_('Điền độ dài video: ' + done + ' video');
  try { SpreadsheetApp.getActiveSpreadsheet().toast('Đã điền độ dài cho ' + done + ' video', 'Mẹ Mít', 5); } catch (e) {}
  return done;
}

/* ---------- Menu & lịch tự chạy ---------- */
function updateAllData() {
  var ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}
  try {
    var cfg = mmCfg_();
    var nIns = fetchPageInsights();
    var posts = mmFetchPosts_(cfg);
    fetchPosts(posts);
    var nVid = fetchVideos(posts);
    var msg = 'Đã cập nhật: ' + nIns + ' ngày Page Insights, ' + posts.length + ' bài, ' + nVid + ' video.';
    mmLog_(msg);
    if (ui) SpreadsheetApp.getActiveSpreadsheet().toast(msg, 'Me Mit', 8);
  } catch (e) {
    mmLog_('LỖI: ' + e.message);
    if (ui) ui.alert('Lỗi đồng bộ Facebook', e.message, ui.ButtonSet.OK);
    else throw e;
  }
}
function fetchDemographics() {
  SpreadsheetApp.getActiveSpreadsheet().toast('Facebook đã ngừng cung cấp số liệu nhân khẩu học của Page qua API, mục này tạm tắt.', 'Me Mit', 8);
}
function enableAutoUpdate() {
  disableAutoUpdate();
  ScriptApp.newTrigger('updateAllData').timeBased().everyHours(2).create();
  SpreadsheetApp.getActiveSpreadsheet().toast('Đã bật tự động cập nhật mỗi 2 tiếng.', 'Me Mit', 6);
}
function disableAutoUpdate() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'updateAllData') ScriptApp.deleteTrigger(t);
  });
}
