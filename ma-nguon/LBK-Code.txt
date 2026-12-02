/**
 * ============================================================================
 *  LA BÀN KÊNH (LBK) – MÃ NGUỒN MỘT FILE cho Google Apps Script · bản 2026-12-02-0757
 *  Ứng dụng: https://lbk.gieomamsuckhoe.com · Dự án RIÊNG, không dùng chung với MYT/QSK.
 * ============================================================================
 *  1. Tài khoản Google sở hữu các kênh › Google Sheet mới "LBK · La Bàn Kênh – Dữ liệu"
 *     › Tiện ích mở rộng › Apps Script › xoá Code.gs, dán toàn bộ file này, Lưu.
 *  2. ⚙ Project Settings › Script Properties › Add: YT_API_KEY = API key YouTube Data API v3.
 *     API key AI (Claude/Gemini) KHÔNG nhập ở đây – nhập trong ứng dụng: Kết nối › Cài đặt AI (đổi key bất cứ lúc nào).
 *  3. Chọn hàm thietLap › Run › cấp quyền (nạp 4 kênh, trụ cột, chủ đề mẫu; lịch lấy số 4 giờ/lần).
 *  4. Deploy › New deployment › Web app: Execute as "Me", Who has access "Anyone" › Deploy; mở Web app URL 1 lần.
 *  5. Chọn hàm layLienKetUngDung › Run › mở liên kết in trong Execution log. Không gửi liên kết cho ai.
 *  Sửa mã: Deploy › Manage deployments › ✏ › New version. Lộ mã: chạy doiMaTruyCap.
 *  Bản có Sổ ý tưởng cần thêm quyền Google Drive (lưu ảnh): sau khi dán mã mới, chạy hàm capQuyenSoYTuong một lần › Cho phép.
 *  Phân tích (YouTube Analytics): Dịch vụ (Services) › + › YouTube Analytics API › Thêm; chạy batPhanTich một lần › Cho phép.
 */

/**
 * LA BÀN KÊNH (LBK) – phần 1: cấu trúc Sheet + thu thập số liệu kênh & video của chủ kênh.
 * Dự án Apps Script RIÊNG (không dùng chung với MYT/QSK), đặt trong tài khoản Google sở hữu các kênh.
 * Key: Script Properties › YT_API_KEY (YouTube Data API v3). Không ghi key vào mã.
 */
const LBK_TABS = {
  channels: ['key', 'handle', 'channel_id', 'name', 'role', 'website', 'goal_long', 'goal_shorts', 'color', 'mode', 'note', 'status', 'voice'],
  snapshots: ['timestamp', 'key', 'views', 'subs', 'videos'],
  videos: ['key', 'video_id', 'published', 'title', 'duration_s', 'views', 'likes', 'comments', 'pillar_id', 'topic_id', 'web_url', 'updated'],
  pillars: ['key', 'pillar_id', 'name', 'desc', 'target_pct', 'color'],
  topics: ['id', 'key', 'pillar_id', 'title', 'format', 'status', 'planned', 'web_url', 'video_id', 'notes', 'updated'],
  video_daily: ['timestamp', 'video_id', 'key', 'age_h', 'views', 'likes', 'comments'], // giai đoạn B: video < 7 ngày tuổi
  refs: ['key', 'handle', 'channel_id', 'name', 'note'], // giai đoạn B: kênh đối chiếu (tùy chọn)
  ideas: ['id', 'created', 'text', 'links', 'images', 'key', 'pillar_id', 'format', 'kind', 'title', 'outline', 'reason', 'confidence', 'by', 'status', 'topic_id', 'updated', 'goal', 'draft', 'voice', 'web_url', 'web_at'] // sổ ý tưởng (cột mới thêm ở cuối)
};
const LBK_SHORTS_MAX_S = 180;

function P_() { return PropertiesService.getScriptProperties(); }
function ss_() { return SpreadsheetApp.getActive(); }
function sh_(name) { return ss_().getSheetByName(name); }

function key_() {
  const k = P_().getProperty('YT_API_KEY');
  if (!k) throw new Error('Chưa có YT_API_KEY trong Script Properties (⚙ Project Settings › Script Properties).');
  return k;
}

function yt_(path, params) {
  const q = Object.keys(params).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  const r = UrlFetchApp.fetch('https://www.googleapis.com/youtube/v3/' + path + '?' + q + '&key=' + key_(), { muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '{}');
  if (j.error) throw new Error('YouTube API: ' + (j.error.message || r.getResponseCode()));
  return j;
}

// Đọc một tab thành mảng đối tượng {cột: giá trị}
function rows_(name) {
  const s = sh_(name); if (!s || s.getLastRow() < 2) return [];
  const v = s.getRange(1, 1, s.getLastRow(), s.getLastColumn()).getValues();
  const h = v[0];
  return v.slice(1).filter(r => r.some(x => x !== '')).map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i]); return o; });
}

// Ghi đè toàn bộ dữ liệu một tab (giữ dòng tiêu đề), xoá dòng thừa để không phình Sheet
function writeAll_(name, objs) {
  const s = sh_(name), h = LBK_TABS[name];
  if (s.getLastColumn() < h.length) s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold'); // cột mới (luôn thêm ở CUỐI)
  const data = objs.map(o => h.map(k => o[k] === undefined || o[k] === null ? '' : o[k]));
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, h.length).clearContent();
  if (data.length) s.getRange(2, 1, data.length, h.length).setValues(data);
  const keep = data.length + 51, max = s.getMaxRows();
  if (max - keep > 200) s.deleteRows(keep + 1, max - keep);
}

function append_(name, objs) {
  if (!objs.length) return;
  const s = sh_(name), h = LBK_TABS[name];
  s.getRange(s.getLastRow() + 1, 1, objs.length, h.length).setValues(objs.map(o => h.map(k => o[k] === undefined ? '' : o[k])));
}

function iso8601s_(d) {
  const m = String(d || '').match(/P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?/);
  if (!m) return 0;
  return (+m[1] || 0) * 86400 + (+m[2] || 0) * 3600 + (+m[3] || 0) * 60 + (+m[4] || 0);
}

// Tạo các tab còn thiếu, đặt tiêu đề, cố định dòng 1
function ensureTabs_() {
  Object.keys(LBK_TABS).forEach(name => {
    let s = sh_(name);
    if (!s) s = ss_().insertSheet(name);
    const h = LBK_TABS[name];
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    s.setFrozenRows(1);
  });
  const def = sh_('Sheet1') || sh_('Trang tính1');
  if (def && def.getLastRow() === 0 && ss_().getSheets().length > 1) ss_().deleteSheet(def);
  sh_('snapshots').getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
  sh_('video_daily').getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
}

// @handle -> ID kênh cho dòng chưa có ID (một lần; đổi handle sau này không ảnh hưởng vì dùng ID)
function resolveChannels_() {
  const list = rows_('channels'); let changed = false;
  list.forEach(c => {
    if (c.channel_id || !c.handle) return;
    let h = String(c.handle).trim(); if (h[0] !== '@') h = '@' + h;
    const it = (yt_('channels', { part: 'snippet', forHandle: h }).items || [])[0];
    if (it) { c.channel_id = it.id; c.status = 'OK'; } else c.status = 'Không tìm thấy handle';
    changed = true;
  });
  if (changed) writeAll_('channels', list);
  return list;
}

// Chụp số liệu kênh + toàn bộ video (giữ nguyên cột chủ kênh tự gắn: pillar_id, topic_id, web_url)
function collectAll() {
  const chans = resolveChannels_().filter(c => c.channel_id);
  if (!chans.length) return 'Chưa có kênh nào có ID.';
  const now = new Date();
  const st = yt_('channels', { part: 'statistics,snippet', id: chans.map(c => c.channel_id).join(','), maxResults: 50 });
  const byId = {}; (st.items || []).forEach(it => byId[it.id] = it);
  const snaps = [];
  chans.forEach(c => {
    const it = byId[c.channel_id]; if (!it) return;
    const s = it.statistics;
    snaps.push({ timestamp: now, key: c.key, views: +s.viewCount || 0, subs: s.hiddenSubscriberCount ? '' : (+s.subscriberCount || 0), videos: +s.videoCount || 0 });
  });
  append_('snapshots', snaps);

  // Cập nhật tên kênh theo YouTube (khi anh đổi tên kênh, Sheet tự theo)
  const allCh = rows_('channels'); let chg = false;
  allCh.forEach(c => { const it = byId[c.channel_id]; if (it && it.snippet.title && it.snippet.title !== c.name) { c.name = it.snippet.title; chg = true; } });
  if (chg) writeAll_('channels', allCh);

  const old = {}; rows_('videos').forEach(v => old[v.video_id] = v);
  const out = [], daily = [];
  chans.forEach(c => {
    const ids = [];
    let token = '';
    for (let page = 0; page < 40; page++) {
      let j;
      try { j = yt_('playlistItems', { part: 'contentDetails', playlistId: 'UU' + String(c.channel_id).slice(2), maxResults: 50, pageToken: token }); }
      catch (e) { break; } // kênh chưa có video: playlist uploads chưa tồn tại
      (j.items || []).forEach(it => ids.push(it.contentDetails.videoId));
      token = j.nextPageToken; if (!token) break;
    }
    for (let i = 0; i < ids.length; i += 50) {
      const j = yt_('videos', { part: 'snippet,statistics,contentDetails', id: ids.slice(i, i + 50).join(','), maxResults: 50 });
      (j.items || []).forEach(it => {
        const o = old[it.id] || {};
        const v = {
          key: c.key, video_id: it.id, published: it.snippet.publishedAt, title: it.snippet.title,
          duration_s: iso8601s_(it.contentDetails.duration), views: +it.statistics.viewCount || 0,
          likes: +it.statistics.likeCount || 0, comments: +it.statistics.commentCount || 0,
          pillar_id: o.pillar_id || '', topic_id: o.topic_id || '', web_url: o.web_url || '', updated: now
        };
        out.push(v); delete old[it.id];
        const ageH = (now - new Date(v.published)) / 36e5;
        if (ageH <= 7 * 24) daily.push({ timestamp: now, video_id: v.video_id, key: c.key, age_h: Math.round(ageH * 10) / 10, views: v.views, likes: v.likes, comments: v.comments });
      });
    }
  });
  // Video không còn công khai (ẩn/xoá) nhưng đã được gắn trụ cột → giữ lại, đánh dấu
  Object.keys(old).forEach(id => { const o = old[id]; if (o.pillar_id || o.topic_id || o.web_url) { o.title = String(o.title).indexOf('[không công khai] ') === 0 ? o.title : '[không công khai] ' + o.title; out.push(o); } });
  out.sort((a, b) => String(b.published).localeCompare(String(a.published)));
  writeAll_('videos', out);
  append_('video_daily', daily);
  autoLinkTopics_(out);
  P_().setProperty('LAST_COLLECT', String(now.getTime()));
  return 'Đã lấy ' + snaps.length + ' kênh, ' + out.length + ' video.';
}

// Chủ đề có video_id → đánh dấu "Đã đăng"; video đã gắn topic_id → điền ngược video_id cho chủ đề
function autoLinkTopics_(videos) {
  const topics = rows_('topics'); if (!topics.length) return;
  const vById = {}; videos.forEach(v => vById[v.video_id] = v);
  let chg = false;
  videos.forEach(v => { if (!v.topic_id) return; const t = topics.find(x => x.id === v.topic_id); if (t && !t.video_id) { t.video_id = v.video_id; chg = true; } });
  topics.forEach(t => { if (t.video_id && vById[t.video_id] && t.status !== 'da-dang' && t.status !== 'luu-tru') { t.status = 'da-dang'; t.updated = new Date(); chg = true; } });
  if (chg) writeAll_('topics', topics);
}

function lbkTheoChuKy() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return;
  try { collectAll(); } finally { lock.releaseLock(); }
}

function caiDatLich_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'lbkTheoChuKy').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('lbkTheoChuKy').timeBased().everyHours(4).create();
}


/**
 * LA BÀN KÊNH (LBK) – phần 2: thiết lập, kho chủ đề / trụ cột, máy chủ dữ liệu (Web App) cho ứng dụng.
 * Mọi yêu cầu phải kèm MÃ TRUY CẬP (Script Properties: APP_TOKEN). Web App để "Anyone" nhưng không có mã thì không đọc được gì.
 */
const LBK_APP_URL = 'https://lbk.gieomamsuckhoe.com/';

// ================= THIẾT LẬP (chạy 1 lần) =================
function thietLap() {
  ensureTabs_();
  if (!rows_('channels').length && typeof LBK_SEED !== 'undefined') {
    writeAll_('channels', LBK_SEED.channels.map(c => Object.assign({ channel_id: '', status: '' }, c)));
    writeAll_('pillars', LBK_SEED.pillars);
    writeAll_('topics', LBK_SEED.topics.map(t => Object.assign({ updated: new Date() }, t)));
  }
  token_();
  caiDatLich_();
  let msg = 'Đã tạo tab, nạp kênh/trụ cột/chủ đề mẫu, đặt lịch 4 giờ/lần.';
  try { msg += ' ' + collectAll(); } catch (e) { msg += ' Chưa lấy được số liệu: ' + e.message; }
  Logger.log(msg);
  Logger.log('Bước tiếp: Deploy › New deployment › Web app (Execute as: Me, Who has access: Anyone), rồi chạy layLienKetUngDung.');
  return msg;
}

function token_() {
  let t = P_().getProperty('APP_TOKEN');
  if (!t) { t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8); P_().setProperty('APP_TOKEN', t); }
  return t;
}

function rememberUrl_() {
  try { const u = ScriptApp.getService().getUrl(); if (u && /\/exec$/.test(u)) P_().setProperty('EXEC_URL', u); } catch (e) { }
}

// In liên kết kết nối ứng dụng (chứa mã truy cập – KHÔNG gửi cho ai)
function layLienKetUngDung() {
  const url = P_().getProperty('EXEC_URL');
  if (!url) {
    Logger.log('Chưa biết địa chỉ /exec. Mở Deploy › Manage deployments, sao chép "Web app URL" (đuôi /exec), mở nó một lần trên trình duyệt rồi chạy lại hàm này. Hoặc chạy datDiaChiWebApp("<URL>").');
    return;
  }
  const link = LBK_APP_URL + '#ket-noi=' + Utilities.base64EncodeWebSafe(JSON.stringify({ u: url, t: token_() }), Utilities.Charset.UTF_8);
  Logger.log('Mở liên kết này trên máy tính/điện thoại của anh (không gửi cho người khác):\n' + link);
  return link;
}
function datDiaChiWebApp(u) { if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/.test(u)) throw new Error('URL phải dạng https://script.google.com/macros/s/…/exec'); P_().setProperty('EXEC_URL', u); return layLienKetUngDung(); }
function doiMaTruyCap() { P_().deleteProperty('APP_TOKEN'); token_(); Logger.log('Đã đổi mã. Mọi thiết bị cũ phải kết nối lại.'); return layLienKetUngDung(); }

// ================= WEB APP =================
function doGet() {
  rememberUrl_();
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'La Bàn Kênh', msg: 'Máy chủ dữ liệu đang chạy. Mở ' + LBK_APP_URL })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  rememberUrl_();
  let b = {}; try { b = JSON.parse(e.postData.contents); } catch (x) { }
  let out;
  try {
    const real = P_().getProperty('APP_TOKEN');
    if (!real || !b.t || b.t !== real) throw new Error('Mã truy cập không đúng hoặc đã đổi. Hãy kết nối lại bằng liên kết mới (chạy layLienKetUngDung).');
    const ACTIONS = { getAll, saveTopic, saveTopics, saveChannel, savePillars, tagVideo, tagVideos, collectNow, getIdeas, addIdea, updateIdea, reclassifyIdea, draftIdea,
      getAiSettings, setAiSettings, testAi, aiReview, getAnalytics, collectAnalyticsNow,
      saveIdeaDraft, reviseDraft, getWebSettings, setWebSettings, testWeb, webPreview, webPublish };
    const f = ACTIONS[b.a]; if (!f) throw new Error('Thao tác không hợp lệ: ' + b.a);
    out = { ok: true, result: f.apply(null, Array.isArray(b.args) ? b.args : []) };
  } catch (err) { out = { ok: false, error: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(25000)) throw new Error('Sheet đang bận (đang lấy số liệu). Thử lại sau ít giây.');
  try { return fn(); } finally { lock.releaseLock(); }
}

function d_(x) { return x instanceof Date ? x.toISOString() : x; }
function clean_(o) { const r = {}; Object.keys(o).forEach(k => r[k] = d_(o[k])); return r; }

// Toàn bộ dữ liệu cho ứng dụng. Video gửi dạng mảng gọn.
function getAll() {
  const since = Date.now() - 120 * 864e5;
  const snaps = rows_('snapshots').filter(s => new Date(s.timestamp).getTime() >= since)
    .map(s => [d_(s.timestamp), s.key, s.views, s.subs, s.videos]);
  const vids = rows_('videos').map(v => [v.key, v.video_id, d_(v.published), v.title, v.duration_s, v.views, v.likes, v.comments, v.pillar_id, v.topic_id, v.web_url]);
  const dsince = Date.now() - 14 * 864e5;
  const daily = rows_('video_daily').filter(s => new Date(s.timestamp).getTime() >= dsince).map(s => [d_(s.timestamp), s.video_id, s.age_h, s.views]);
  return {
    channels: rows_('channels').map(c => { const o = clean_(c); if (!o.voice) o.voice = JSON.stringify(voiceOf_(c)); return o; }), pillars: rows_('pillars').map(clean_), topics: rows_('topics').map(clean_),
    snapshots: snaps, videos: vids, video_daily: daily,
    meta: { last_collect: +P_().getProperty('LAST_COLLECT') || 0, sheet_url: ss_().getUrl(), shorts_max_s: LBK_SHORTS_MAX_S, ai: { provider: aiProvider_(), hasKey: hasAi_() }, web: { hasToken: !!ghTok_(), sites: Object.keys(WEB_SITES) }, ya_last: +P_().getProperty('YA_LAST') || 0 }
  };
}

const TOPIC_FIELDS = ['key', 'pillar_id', 'title', 'format', 'status', 'planned', 'web_url', 'video_id', 'notes'];
function upsertTopic_(list, t) {
  if (!t || !t.title || !t.key) throw new Error('Chủ đề cần có kênh và tiêu đề.');
  let cur = t.id ? list.find(x => x.id === t.id) : null;
  if (!cur) {
    const n = list.filter(x => x.key === t.key).reduce((m, x) => Math.max(m, +String(x.id).split('-').pop() || 0), 0) + 1;
    cur = { id: t.key + '-' + ('00' + n).slice(-3) }; list.push(cur);
  }
  TOPIC_FIELDS.forEach(k => { if (t[k] !== undefined) cur[k] = String(t[k]).slice(0, 500); });
  cur.updated = new Date();
  return cur;
}
function saveTopic(t) { return withLock_(() => { const list = rows_('topics'); const r = upsertTopic_(list, t); writeAll_('topics', list); if (t.idea_id) markIdeaTopic_(t.idea_id, r.id); return clean_(r); }); }
function saveTopics(arr) { return withLock_(() => { const list = rows_('topics'); (arr || []).slice(0, 1000).forEach(t => upsertTopic_(list, t)); writeAll_('topics', list); return list.length; }); }

function saveChannel(key, f) {
  return withLock_(() => {
    const list = rows_('channels'); let c = list.find(x => x.key === key), isNew = false;
    if (!c) {
      if (!/^[a-z0-9]{2,12}$/.test(String(key || ''))) throw new Error('Mã kênh chỉ gồm 2–12 chữ thường không dấu hoặc số.');
      if (!f || !f.handle) throw new Error('Kênh mới cần @handle.');
      const h = '@' + String(f.handle).trim().replace(/^@/, '');
      if (list.some(x => String(x.handle).toLowerCase() === h.toLowerCase())) throw new Error('Kênh ' + h + ' đã có trong La Bàn Kênh.');
      f.handle = h; c = { key: key, channel_id: '', name: String(f.name || h).slice(0, 80), status: '' }; list.push(c); isNew = true;
    }
    ['handle', 'role', 'website', 'goal_long', 'goal_shorts', 'color', 'mode', 'note', 'voice'].forEach(k => { if (f && f[k] !== undefined) c[k] = typeof f[k] === 'string' ? f[k].slice(0, 1000) : f[k]; });
    if (f && f.handle && f.reset_id) c.channel_id = '';
    if (isNew || !c.channel_id) { // tìm ID kênh ngay để biết handle đúng chưa (lỗi API không chặn việc lưu)
      try {
        const it = (yt_('channels', { part: 'snippet', forHandle: c.handle }).items || [])[0];
        if (it) { c.channel_id = it.id; c.status = 'OK'; if (isNew && !f.name) c.name = it.snippet.title; } else c.status = 'Không tìm thấy handle';
      } catch (e) { c.status = 'Chưa kiểm tra: ' + String(e.message).slice(0, 80); }
    }
    writeAll_('channels', list); return clean_(c);
  });
}

function savePillars(key, arr) {
  return withLock_(() => {
    const keep = rows_('pillars').filter(p => p.key !== key);
    (arr || []).forEach(p => { if (p.pillar_id && p.name) keep.push({ key: key, pillar_id: p.pillar_id, name: p.name, desc: p.desc || '', target_pct: +p.target_pct || 0, color: p.color || '' }); });
    writeAll_('pillars', keep); return keep.filter(p => p.key === key).length;
  });
}

function tagVideo(videoId, f) {
  return withLock_(() => {
    const list = rows_('videos'); const v = list.find(x => x.video_id === videoId);
    if (!v) throw new Error('Không thấy video ' + videoId);
    ['pillar_id', 'topic_id', 'web_url'].forEach(k => { if (f && f[k] !== undefined) v[k] = f[k]; });
    writeAll_('videos', list); autoLinkTopics_(list); return true;
  });
}

// Gắn hàng loạt (một lần ghi Sheet): arr = [{video_id, pillar_id?, topic_id?, web_url?}]
function tagVideos(arr) {
  return withLock_(() => {
    const list = rows_('videos'), by = {}; list.forEach(v => by[v.video_id] = v); let n = 0;
    (arr || []).slice(0, 2000).forEach(a => { const v = a && by[a.video_id]; if (!v) return; ['pillar_id', 'topic_id', 'web_url'].forEach(k => { if (a[k] !== undefined) v[k] = String(a[k]).slice(0, 300); }); n++; });
    writeAll_('videos', list); autoLinkTopics_(list); return n;
  });
}

function collectNow() { const msg = withLock_(() => collectAll()); return { msg: msg, data: getAll() }; }


/**
 * LA BÀN KÊNH (LBK) – phần 3: SỔ Ý TƯỞNG.
 * Ghi nhanh ý tưởng (chữ, ảnh, đường dẫn) → tự đề xuất kênh / trụ cột / dạng / tiêu đề → chuyển thành chủ đề.
 * - Phân loại theo luật chạy ngay trên ứng dụng (không cần key).
 * - Nếu đã nhập API key AI trong ứng dụng (Claude mặc định, hoặc Gemini – xem lbk-ai.gs): máy chủ nhờ AI đọc chữ,
 *   tiêu đề đường dẫn và ảnh để đề xuất chính xác hơn + dàn ý; "Soạn nháp" viết kịch bản/bài đăng/đặc tả theo loại việc.
 * - Ảnh lưu vào thư mục Drive riêng "LBK – Ảnh sổ ý tưởng" (không chia sẻ), Sheet chỉ giữ ảnh nhỏ để xem nhanh.
 * Không xoá ý tưởng: "Bỏ" chỉ đổi trạng thái.
 */
// Chạy tay 1 lần sau khi dán mã mới: tạo tab ideas + thư mục ảnh, đồng thời bật hộp cấp quyền Drive.
function capQuyenSoYTuong() { ideaSheet_(); const f = ideaFolder_(); Logger.log('Sổ ý tưởng sẵn sàng. Ảnh lưu ở: ' + f.getUrl() + (hasAi_() ? ' · Đã có API key AI (' + aiProvider_() + '): AI phân loại bật.' : ' · Chưa có API key AI: phân loại theo luật.')); return 'OK'; }

const IDEA_STATUS = ['moi', 'da-chuyen', 'bo'];
const IDEA_KINDS = ['video', 'bai-web', 'ca-hai'];

function ideaSheet_() {
  let s = sh_('ideas');
  if (!s) { s = ss_().insertSheet('ideas'); s.setFrozenRows(1); }
  if (s.getLastColumn() < LBK_TABS.ideas.length) s.getRange(1, 1, 1, LBK_TABS.ideas.length).setValues([LBK_TABS.ideas]).setFontWeight('bold'); // cột mới luôn thêm ở CUỐI
  return s;
}

function ideaOut_(r) {
  const o = clean_(r);
  ['links', 'images', 'outline'].forEach(k => { try { o[k] = o[k] ? JSON.parse(o[k]) : []; } catch (e) { o[k] = []; } });
  o.confidence = +o.confidence || 0;
  return o;
}

// Danh sách ý tưởng (mới nhất trước). Mặc định bỏ qua "bo"; tối đa 80 để nhẹ mạng.
function getIdeas(all) {
  ideaSheet_();
  return rows_('ideas').filter(r => all || r.status !== 'bo').reverse().slice(0, 80).map(ideaOut_);
}

function ideaFolder_() {
  const id = P_().getProperty('IDEA_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  const f = DriveApp.createFolder('LBK – Ảnh sổ ý tưởng');
  P_().setProperty('IDEA_FOLDER', f.getId());
  return f;
}

// Lấy tiêu đề/mô tả của các đường dẫn (YouTube qua oEmbed, trang khác đọc thẻ og:/title). Lỗi thì bỏ qua.
function linkMeta_(links) {
  links = (links || []).filter(u => /^https?:\/\//i.test(u)).slice(0, 5);
  if (!links.length) return [];
  const reqs = links.map(u => /(?:youtube\.com|youtu\.be)\//i.test(u)
    ? { url: 'https://www.youtube.com/oembed?format=json&url=' + encodeURIComponent(u), muteHttpExceptions: true }
    : { url: u, muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (LBK)', 'Accept-Language': 'vi,en' } });
  let res = [];
  try { res = UrlFetchApp.fetchAll(reqs); } catch (e) { return links.map(u => ({ url: u, title: '', desc: '' })); }
  return links.map((u, i) => {
    const m = { url: u, title: '', desc: '' };
    try {
      const r = res[i]; if (r.getResponseCode() >= 400) return m;
      const t = r.getContentText().slice(0, 300000);
      if (/oembed/.test(reqs[i].url)) { const j = JSON.parse(t); m.title = j.title || ''; m.desc = j.author_name ? 'YouTube · ' + j.author_name : 'YouTube'; return m; }
      const meta = p => { const x = t.match(new RegExp('<meta[^>]+(?:property|name)=["\']' + p + '["\'][^>]*content=["\']([^"\']*)', 'i')) || t.match(new RegExp('<meta[^>]+content=["\']([^"\']*)["\'][^>]*(?:property|name)=["\']' + p + '["\']', 'i')); return x ? x[1] : ''; };
      const ttl = t.match(/<title[^>]*>([^<]*)/i);
      m.title = unent_(meta('og:title') || (ttl ? ttl[1] : '')).trim().slice(0, 200);
      m.desc = unent_(meta('og:description') || meta('description')).trim().slice(0, 300);
    } catch (e) { }
    return m;
  });
}
function unent_(s) { return String(s || '').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#0?39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (x, n) => String.fromCharCode(+n)); }

const IDEA_GOALS = { 'video-dai': 'Kịch bản YouTube (video dài)', 'shorts': 'Kịch bản Shorts', 'bai-web': 'Bài web / blog', 'bai-dang': 'Bài đăng mạng xã hội',
  'ung-dung': 'Tạo ứng dụng / công cụ', 'bai-hat': 'Sáng tác bài hát', 'khoa-hoc': 'Bài giảng / đào tạo', 'ghi-chu': 'Ghi chú / tư liệu' };

// Nhờ AI phân loại (nếu đã nhập key). goal: loại anh chọn ('' = tự xác định). Trả null nếu chưa có key.
function aiClassify_(text, meta, imagesB64, goal, fb) {
  if (!hasAi_()) return null;
  const chans = rows_('channels'), pils = rows_('pillars'), tops = rows_('topics');
  const ctx = chans.map(c => {
    const P = pils.filter(p => p.key === c.key).map(p => '    - ' + p.pillar_id + ': ' + p.name + ' – ' + p.desc).join('\n');
    const T = tops.filter(t => t.key === c.key && t.status !== 'luu-tru').slice(-20).map(t => '    · ' + t.id + ' ' + t.title).join('\n');
    return '* Kênh ' + c.key + ' "' + c.name + '" (' + (c.mode === 'tu-do' ? 'tự do' : 'có định hướng') + (c.website ? ', có trang web ' + c.website : ', không có trang web') + '). Định hướng: ' + c.note +
      '\n  Trụ cột:\n' + (P || '    (chưa có)') + '\n  Chủ đề đã có:\n' + (T || '    (chưa có)');
  }).join('\n');
  const goals = Object.keys(IDEA_GOALS).map(g => g + ' = ' + IDEA_GOALS[g]).join('; ');
  const prompt = 'Bạn là biên tập viên giúp chủ kênh YouTube người Việt xếp ý tưởng mới vào đúng kênh và đúng loại việc.\n' +
    'CÁC KÊNH:\n' + ctx + '\n\nÝ TƯỞNG MỚI (chữ chủ kênh dán vào):\n"""' + String(text || '').slice(0, 4000) + '"""\n' +
    (meta.length ? 'ĐƯỜNG DẪN KÈM THEO:\n' + meta.map(m => '- ' + m.url + ' | ' + m.title + ' | ' + m.desc).join('\n') + '\n' : '') +
    (imagesB64.length ? 'Có ' + imagesB64.length + ' ảnh đính kèm (xem ảnh).\n' : '') +
    '\nLOẠI VIỆC (goal): ' + goals + '.\n' + (goal && IDEA_GOALS[goal] ? 'Chủ kênh ĐÃ CHỌN loại: ' + goal + ' – giữ nguyên.\n' : 'Hãy tự xác định goal hợp nhất.\n') +
    'YÊU CẦU: chọn MỘT kênh và MỘT trụ cột hợp nhất. "key" BẮT BUỘC là đúng một mã kênh trong danh sách: ' + chans.map(c => c.key).join(', ') + ' (mã ngắn, không phải tiêu đề); nếu ý tưởng không hợp kênh có định hướng nào thì chọn kênh tự do' + (chans.filter(c => c.mode === 'tu-do').map(c => ' (' + c.key + ')').join('') || '') + '. pillar_id phải thuộc kênh đó. Tôn trọng định hướng kênh (kênh sức khoẻ cần bằng chứng, không cho liều thuốc/vi chất). ' +
    'format "dai" hoặc "shorts"; kind "ca-hai" nếu nên làm cả bài web lẫn video (chỉ khi kênh có trang web), "video" hoặc "bai-web". ' +
    'Tiêu đề tiếng Việt tự nhiên, rõ lợi ích, ≤ 90 ký tự, không giật tít. Dàn ý 3–6 ý ngắn. Nếu gần trùng chủ đề đã có thì ghi mã vào duplicate_of. Lý do ≤ 2 câu. confidence 0–1.\n' +
    'Mẫu JSON: {"goal":"video-dai","key":"","pillar_id":"","format":"dai","kind":"ca-hai","title":"","outline":[""],"reason":"","confidence":0.8,"duplicate_of":""}';
  const a = aiJson_(prompt, imagesB64, 1200);
  let bad = '';
  if (!chans.some(c => c.key === a.key)) { bad = ' (AI ghi mã kênh không hợp lệ "' + String(a.key).slice(0, 30) + '" – giữ kênh theo luật.)'; a.key = (fb && fb.key) || (chans.find(c => c.mode === 'tu-do') || chans[0]).key; a.pillar_id = (fb && fb.key === a.key) ? fb.pillar_id : a.pillar_id; }
  const ch = chans.find(c => c.key === a.key);
  const P = pils.filter(p => p.key === a.key);
  return {
    goal: goal && IDEA_GOALS[goal] ? goal : (IDEA_GOALS[a.goal] ? a.goal : 'video-dai'),
    key: a.key, pillar_id: P.some(p => p.pillar_id === a.pillar_id) ? a.pillar_id : ((P[0] || {}).pillar_id || ''),
    format: a.format === 'shorts' ? 'shorts' : 'dai',
    kind: IDEA_KINDS.indexOf(a.kind) >= 0 ? (a.kind !== 'video' && !ch.website ? 'video' : a.kind) : (ch.website ? 'ca-hai' : 'video'),
    title: String(a.title || '').slice(0, 120), outline: (a.outline || []).slice(0, 8).map(x => String(x).slice(0, 200)),
    reason: String(a.reason || '').slice(0, 400) + (a.duplicate_of ? ' ⚠ Gần trùng ' + a.duplicate_of + '.' : '') + bad,
    confidence: Math.max(0, Math.min(1, +a.confidence || 0.6)), by: 'ai'
  };
}

// Soạn bản nháp theo loại việc (kịch bản, bài đăng, đặc tả ứng dụng…) bằng AI, lưu vào cột draft.
function draftIdea(id, voiceId) {
  const r0 = rows_('ideas').find(x => x.id === id); if (!r0) throw new Error('Không thấy ý tưởng ' + id);
  const ch = rows_('channels').find(c => c.key === r0.key) || {}, pil = rows_('pillars').find(p => p.key === r0.key && p.pillar_id === r0.pillar_id) || {};
  let outline = [], meta = []; try { outline = JSON.parse(r0.outline || '[]'); meta = JSON.parse(r0.links || '[]'); } catch (e) { }
  const g = IDEA_GOALS[r0.goal] ? r0.goal : 'video-dai';
  const how = {
    'video-dai': 'KỊCH BẢN VIDEO YOUTUBE 5–8 phút: tiêu đề + 3 phương án tiêu đề khác, ý tưởng ảnh bìa, mở đầu 15 giây (móc câu), các đoạn có lời thoại + gợi ý hình minh hoạ, kết + lời kêu gọi, mô tả video có chỗ chèn link bài web, 8 thẻ tag.',
    'shorts': 'KỊCH BẢN SHORTS ≤ 60 giây: câu móc 3 giây đầu, 4–6 câu thoại ngắn kèm hình, câu kết; tiêu đề ≤ 60 ký tự; 3 hashtag.',
    'bai-web': 'BÀI WEB/BLOG 800–1200 chữ: tiêu đề SEO, mô tả 155 ký tự, mục lục, các phần có tiêu đề phụ, kết luận, phần "Nguồn tham khảo" (ghi rõ cần kiểm chứng).',
    'bai-dang': 'BÀI ĐĂNG MẠNG XÃ HỘI (Facebook/Zalo): 2 phiên bản – ngắn (≤ 80 chữ) và vừa (≤ 200 chữ), câu mở gây chú ý, 3–5 hashtag, gợi ý ảnh kèm.',
    'ung-dung': 'ĐẶC TẢ ỨNG DỤNG/CÔNG CỤ để đưa cho Claude xây: mục tiêu, người dùng, các màn hình, tính năng bắt buộc/sau này, dữ liệu cần lưu, cách chạy (trang web 1 tệp/PWA), tiêu chí hoàn thành; cuối cùng là một ĐOẠN YÊU CẦU sẵn để dán vào Claude.',
    'bai-hat': 'BÀI HÁT: tên bài, thể loại + nhịp gợi ý, lời gồm 2 đoạn + điệp khúc + cầu nối, gợi ý giai điệu/hợp âm cơ bản, mô tả video YouTube ngắn.',
    'khoa-hoc': 'BÀI GIẢNG: mục tiêu học, 5–8 phần nội dung, ví dụ thực tế, 5 câu hỏi kiểm tra có đáp án, gợi ý slide.',
    'ghi-chu': 'GHI CHÚ TƯ LIỆU: tóm tắt 5 ý, điều cần kiểm chứng, có thể dùng cho kênh/chủ đề nào.'
  }[g];
  const vid = voiceId !== undefined && voiceId !== null ? String(voiceId) : String(r0.voice || '');
  const prompt = 'Bạn viết cho kênh "' + (ch.name || '') + '". Định hướng kênh: ' + (ch.note || '') + '\n' + voiceInstr_(ch, vid) + (pil.name ? '\nTrụ cột: ' + pil.name + ' – ' + pil.desc : '') +
    '\nÝ tưởng: ' + r0.title + '\nNội dung gốc: """' + String(r0.text || '').slice(0, 3000) + '"""' + (outline.length ? '\nDàn ý: ' + outline.join(' / ') : '') +
    (meta.length ? '\nNguồn kèm: ' + meta.map(m => m.title + ' ' + m.url).join(' ; ') : '') +
    '\n\nHãy soạn ' + how + '\nViết tiếng Việt tự nhiên, đúng giọng kênh, không bịa số liệu/nghiên cứu; chỗ cần số liệu thì ghi [cần nguồn]. Trình bày bằng tiêu đề và gạch đầu dòng, không dùng bảng.';
  let draft = aiCall_(prompt, [], { max_tokens: 8000, cont: 2 });
  if (AI_TRUNC_) draft += '\n\n[… bản nháp dài quá giới hạn nên bị cắt ở đây – bấm "Soạn lại" hoặc chọn model khác]';
  draft = draft.slice(0, 45000);
  return withLock_(() => {
    const list = rows_('ideas'), r = list.find(x => x.id === id);
    r.draft = draft; r.voice = vid; r.updated = new Date(); writeAll_('ideas', list); return ideaOut_(r);
  });
}

// Thêm ý tưởng. o = {text, links:[url], images:[{name, b64, thumb}], sug:{key,pillar_id,format,kind,title,reason,confidence}}
function addIdea(o) {
  o = o || {};
  const text = String(o.text || '').slice(0, 8000), imgs = (o.images || []).slice(0, 4);
  if (!text.trim() && !imgs.length && !(o.links || []).length) throw new Error('Ý tưởng đang trống.');
  // 1) ảnh vào Drive (ngoài khoá để không giữ Sheet lâu)
  const saved = [];
  if (imgs.length) {
    const folder = ideaFolder_(), stamp = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd-HHmmss');
    imgs.forEach((im, i) => {
      const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(im.b64), 'image/jpeg', stamp + '-' + (i + 1) + '.jpg'));
      saved.push({ id: f.getId(), url: f.getUrl(), thumb: String(im.thumb || '').length <= 10000 ? String(im.thumb || '') : '' });
    });
  }
  // 2) tiêu đề đường dẫn
  const meta = linkMeta_(o.links);
  // 3) phân loại: AI nếu có key, không thì giữ đề xuất theo luật từ ứng dụng
  let s = Object.assign({ goal: 'video-dai', key: '', pillar_id: '', format: 'dai', kind: 'video', title: '', reason: '', confidence: 0, outline: [] }, o.sug || {}, { by: 'luat' });
  if (o.goal && IDEA_GOALS[o.goal]) s.goal = o.goal;
  try { const a = aiClassify_(text, meta, imgs.map(x => x.b64), o.goal, o.sug); if (a) s = a; } catch (e) { s.reason = (s.reason ? s.reason + ' ' : '') + '(AI chưa chạy được: ' + String(e.message).slice(0, 120) + ')'; }
  if (!s.title) s.title = ((meta[0] || {}).title || text.split('\n')[0] || 'Ý tưởng có ảnh').slice(0, 90);
  return withLock_(() => {
    ideaSheet_();
    const list = rows_('ideas');
    const n = list.reduce((m, x) => Math.max(m, +String(x.id).replace(/\D/g, '') || 0), 0) + 1;
    const row = {
      id: 'yt-' + ('000' + n).slice(-4), created: new Date(), text: text, links: JSON.stringify(meta), images: JSON.stringify(saved),
      key: s.key, pillar_id: s.pillar_id, format: s.format, kind: s.kind, title: s.title, outline: JSON.stringify(s.outline || []),
      reason: s.reason, confidence: s.confidence, by: s.by, status: 'moi', topic_id: '', updated: new Date(), goal: IDEA_GOALS[s.goal] ? s.goal : 'video-dai', draft: ''
    };
    append_('ideas', [row]);
    return ideaOut_(row);
  });
}

function updateIdea(id, f) {
  return withLock_(() => {
    const list = rows_('ideas'), r = list.find(x => x.id === id); if (!r) throw new Error('Không thấy ý tưởng ' + id);
    ['key', 'pillar_id', 'format', 'kind', 'title', 'status', 'topic_id', 'text', 'goal', 'voice'].forEach(k => { if (f && f[k] !== undefined) r[k] = String(f[k]).slice(0, 8000); });
    if (IDEA_STATUS.indexOf(r.status) < 0) r.status = 'moi';
    r.updated = new Date(); writeAll_('ideas', list); return ideaOut_(r);
  });
}

// Nhờ AI xem lại một ý tưởng đã lưu (dùng lại ảnh trong Drive)
function reclassifyIdea(id) {
  const r0 = rows_('ideas').find(x => x.id === id); if (!r0) throw new Error('Không thấy ý tưởng ' + id);
  if (!hasAi_()) throw new Error('Chưa nhập API key AI (Kết nối › Cài đặt AI).');
  let imgs = []; try { imgs = JSON.parse(r0.images || '[]'); } catch (e) { }
  const b64 = imgs.slice(0, 3).map(im => { try { return Utilities.base64Encode(DriveApp.getFileById(im.id).getBlob().getBytes()); } catch (e) { return null; } }).filter(Boolean);
  let meta = []; try { meta = JSON.parse(r0.links || '[]'); } catch (e) { }
  const a = aiClassify_(r0.text, meta, b64, r0.goal, { key: r0.key, pillar_id: r0.pillar_id });
  return withLock_(() => {
    const list = rows_('ideas'), r = list.find(x => x.id === id);
    Object.assign(r, { goal: a.goal, key: a.key, pillar_id: a.pillar_id, format: a.format, kind: a.kind, title: a.title, outline: JSON.stringify(a.outline), reason: a.reason, confidence: a.confidence, by: 'ai', updated: new Date() });
    writeAll_('ideas', list); return ideaOut_(r);
  });
}

// Gọi từ saveTopic khi chủ đề được tạo từ một ý tưởng (đã ở trong khoá)
function markIdeaTopic_(ideaId, topicId) {
  if (!sh_('ideas')) return;
  const list = rows_('ideas'), r = list.find(x => x.id === ideaId); if (!r) return;
  r.status = 'da-chuyen'; r.topic_id = topicId; r.updated = new Date(); writeAll_('ideas', list);
}


/**
 * LA BÀN KÊNH (LBK) – phần 4: TRÍ TUỆ NHÂN TẠO (API do anh nhập trong ứng dụng › Kết nối › Cài đặt AI).
 * - Nhà cung cấp mặc định: Claude (key tạo ở platform.claude.com › API keys, dạng sk-ant-…; tính tiền theo tín dụng
 *   trả trước của Claude Console, KHÔNG nằm trong gói Claude Pro/Max). Dự phòng: Gemini (aistudio.google.com).
 * - Key lưu trong Script Properties (CLAUDE_API_KEY / GEMINI_API_KEY), không bao giờ trả nguyên key về ứng dụng.
 * - Đổi key bất cứ lúc nào: nhập key mới › Lưu (ghi đè); Xoá key: nút "Xoá key".
 */
const AI_DEFAULT_MODEL = { claude: 'claude-haiku-5-5', gemini: 'gemini-flash-latest' };
const AI_KEY_PROP = { claude: 'CLAUDE_API_KEY', gemini: 'GEMINI_API_KEY' };

function aiProvider_() {
  const p = P_().getProperty('AI_PROVIDER');
  if (p && AI_KEY_PROP[p]) return p;
  return P_().getProperty('CLAUDE_API_KEY') ? 'claude' : P_().getProperty('GEMINI_API_KEY') ? 'gemini' : 'claude';
}
function aiModel_() { return P_().getProperty('AI_MODEL_' + aiProvider_()) || AI_DEFAULT_MODEL[aiProvider_()]; }
function hasAi_() { return !!P_().getProperty(AI_KEY_PROP[aiProvider_()]); }

// Trạng thái cho ứng dụng (không lộ key)
function getAiSettings() {
  const p = aiProvider_(), k = P_().getProperty(AI_KEY_PROP[p]) || '';
  let last = {}; try { last = JSON.parse(P_().getProperty('AI_LAST_TEST') || '{}'); } catch (e) { }
  return {
    provider: p, model: aiModel_(), hasKey: !!k, keyTail: k ? '…' + k.slice(-4) : '',
    others: Object.keys(AI_KEY_PROP).filter(x => x !== p && P_().getProperty(AI_KEY_PROP[x])), lastTest: last
  };
}

// o = {provider, key?, model?, clear?}
function setAiSettings(o) {
  o = o || {};
  const p = AI_KEY_PROP[o.provider] ? o.provider : aiProvider_();
  P_().setProperty('AI_PROVIDER', p);
  if (o.clear) P_().deleteProperty(AI_KEY_PROP[p]);
  const key = String(o.key || '').trim();
  if (key) {
    if (p === 'claude' && !/^sk-ant-[\w-]{20,}$/.test(key)) throw new Error('Key Claude phải bắt đầu bằng "sk-ant-" (sao chép đủ cả chuỗi).');
    if (p === 'gemini' && key.length < 20) throw new Error('Key Gemini có vẻ chưa đủ.');
    P_().setProperty(AI_KEY_PROP[p], key);
    P_().deleteProperty('AI_LAST_TEST');
  }
  if (o.model !== undefined) { const m = String(o.model).trim(); if (m) P_().setProperty('AI_MODEL_' + p, m); else P_().deleteProperty('AI_MODEL_' + p); }
  return getAiSettings();
}

function testAi() {
  const t0 = Date.now();
  let r;
  try { r = { ok: true, reply: aiCall_('Trả lời đúng một từ: OK', [], { max_tokens: 10 }).trim().slice(0, 40) }; }
  catch (e) { r = { ok: false, error: e.message }; }
  r.ms = Date.now() - t0; r.model = aiModel_(); r.provider = aiProvider_(); r.at = new Date().toISOString();
  P_().setProperty('AI_LAST_TEST', JSON.stringify(r));
  return r;
}

// Gọi AI, trả về chữ. imagesB64: [base64 jpeg]. opts: {max_tokens, json}
function aiCall_(prompt, imagesB64, opts) {
  opts = opts || {}; imagesB64 = (imagesB64 || []).slice(0, 3);
  const p = aiProvider_(), key = P_().getProperty(AI_KEY_PROP[p]), model = aiModel_();
  if (!key) throw new Error('Chưa nhập API key ' + (p === 'claude' ? 'Claude' : 'Gemini') + ' (Kết nối › Cài đặt AI).');
  let r, j;
  if (p === 'claude') {
    const content = imagesB64.map(b => ({ type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: b } })).concat([{ type: 'text', text: prompt }]);
    let out = '', left = opts.cont || 0; AI_TRUNC_ = false;
    while (true) { // bản dài: nếu AI dừng vì hết độ dài thì nhờ viết tiếp (tối đa opts.cont lần)
      const msgs = [{ role: 'user', content: content }];
      if (out) msgs.push({ role: 'assistant', content: out.replace(/\s+$/, '') }, { role: 'user', content: 'Viết tiếp đúng từ chỗ vừa dừng, không lặp lại phần đã viết, không mở đầu lại.' });
      r = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
        payload: JSON.stringify({ model: model, max_tokens: opts.max_tokens || 1500, messages: msgs })
      });
      j = JSON.parse(r.getContentText() || '{}');
      if (j.error || r.getResponseCode() >= 400) { if (out) { AI_TRUNC_ = true; return out; } throw new Error(aiErr_(r.getResponseCode(), (j.error && j.error.message) || '')); }
      out = (out ? out.replace(/\s+$/, '') + '\n' : '') + (j.content || []).filter(c => c.type === 'text').map(c => c.text).join('');
      if (j.stop_reason !== 'max_tokens') return out;
      if (left-- <= 0) { AI_TRUNC_ = true; return out; }
    }
  }
  const parts = [{ text: prompt }].concat(imagesB64.map(b => ({ inline_data: { mime_type: 'image/jpeg', data: b } })));
  const gc = { temperature: 0.3, maxOutputTokens: opts.max_tokens || 1500 }; if (opts.json) gc.responseMimeType = 'application/json';
  AI_TRUNC_ = false;
  r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: gc })
  });
  j = JSON.parse(r.getContentText() || '{}');
  if (j.error) throw new Error(aiErr_(r.getResponseCode(), j.error.message || ''));
  const cand = (j.candidates || [])[0] || {}; AI_TRUNC_ = cand.finishReason === 'MAX_TOKENS';
  return (cand.content || { parts: [] }).parts.map(x => x.text || '').join('');
}
var AI_TRUNC_ = false; // true nếu lần gọi AI gần nhất bị cắt vì giới hạn độ dài

function aiErr_(code, msg) {
  const m = String(msg || '');
  if (code === 401 || /invalid x-api-key|API key not valid|authentication/i.test(m)) return 'API key sai, hết hạn hoặc đã bị thu hồi – vào Kết nối › Cài đặt AI để thay key mới.';
  if (/credit balance|billing|quota|insufficient/i.test(m) || code === 402) return 'Tài khoản API hết tín dụng/hạn mức – nạp thêm ở Claude Console (Billing) hoặc đổi key khác.';
  if (code === 404 || /model/i.test(m) && /not.?found|does not exist/i.test(m)) return 'Không có model "' + aiModel_() + '" – để trống ô Model để dùng mặc định.';
  if (code === 429) return 'AI đang quá tải hoặc vượt giới hạn – thử lại sau ít phút.';
  return 'AI lỗi (' + code + '): ' + m.slice(0, 160);
}

// Gọi AI và đọc JSON trong câu trả lời
function aiJson_(prompt, imagesB64, maxTokens) {
  const t = aiCall_(prompt + '\nChỉ trả về JSON hợp lệ, không thêm lời nào khác.', imagesB64, { json: true, max_tokens: maxTokens || 1200 });
  const s = t.indexOf('{'), e = t.lastIndexOf('}');
  if (s < 0 || e < s) throw new Error('AI không trả JSON.');
  return JSON.parse(t.slice(s, e + 1));
}

// Nhận xét số liệu kênh: summary là đoạn chữ ứng dụng tóm tắt (số đã tính sẵn). Trả về chữ (gạch đầu dòng).
function aiReview(summary) {
  const prompt = 'Bạn là chuyên gia phát triển kênh YouTube tiếng Việt, nói thẳng, cụ thể, dựa trên số. Dưới đây là số liệu kênh của chủ kênh:\n' +
    String(summary || '').slice(0, 12000) +
    '\n\nViết bằng tiếng Việt, gọn: (1) 3 nhận xét quan trọng nhất (có số), (2) 3 việc nên làm ngay tuần này (cụ thể: tiêu đề, ảnh bìa, độ dài, chủ đề, lịch đăng), ' +
    '(3) 2 chủ đề nên làm tiếp vì số liệu ủng hộ. Không bịa số không có trong dữ liệu; chỗ nào thiếu dữ liệu thì nói cần thêm gì. Dùng gạch đầu dòng, không quá 250 chữ.';
  return aiCall_(prompt, [], { max_tokens: 1200 });
}


/**
 * LA BÀN KÊNH (LBK) – phần 5: YOUTUBE ANALYTICS (365 ngày theo ngày, từng video, nguồn xem, theo loại nội dung) (số liệu nội bộ của kênh: thời gian xem, % xem, sub tăng/giảm, nguồn lưu lượng).
 * Cần bật 1 lần trong trình soạn Apps Script: Dịch vụ (Services) › + › "YouTube Analytics API" › Thêm,
 * rồi chạy hàm batPhanTich › Cho phép. Sau đó tự lấy mỗi ngày lúc ~6 giờ sáng, hoặc bấm "Lấy số" trong ứng dụng.
 * Lưu ý: tài khoản chạy Apps Script phải là CHỦ/quản lý kênh. Kênh thương hiệu (Brand Account) có thể báo
 * "Forbidden" – ứng dụng ghi rõ lỗi theo từng kênh (Script Property YA_STATUS).
 */
const YA_TABS = {
  ya_daily: ['date', 'key', 'views', 'minutes', 'avg_dur', 'avg_pct', 'subs_gained', 'subs_lost', 'likes', 'comments', 'shares'],
  ya_videos: ['key', 'video_id', 'views', 'minutes', 'avg_dur', 'avg_pct', 'likes', 'comments', 'shares', 'subs_gained', 'updated'],
  ya_traffic: ['key', 'source', 'views', 'minutes', 'updated'],
  ya_type: ['key', 'period', 'type', 'views', 'minutes', 'updated'] // theo loại nội dung (video dài / Shorts / trực tiếp) – kiểm tra điều kiện kiếm tiền
};

function yaSheet_(name) {
  let s = sh_(name);
  if (!s) { s = ss_().insertSheet(name); s.setFrozenRows(1); }
  s.getRange(1, 1, 1, YA_TABS[name].length).setValues([YA_TABS[name]]).setFontWeight('bold');
  if (name === 'ya_daily') s.getRange('A:A').setNumberFormat('@'); // giữ ngày dạng chữ, tránh lệch múi giờ
  return s;
}
function yaWrite_(name, key, rows) { // thay toàn bộ dòng của một kênh
  const s = yaSheet_(name), h = YA_TABS[name];
  const keep = rows_(name).filter(r => r.key !== key);
  const all = keep.concat(rows), data = all.map(o => h.map(k => o[k] === undefined || o[k] === null ? '' : o[k]));
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, h.length).clearContent();
  if (data.length) s.getRange(2, 1, data.length, h.length).setValues(data);
}
function ymd_(d) { return Utilities.formatDate(d, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd'); }
function yaQuery_(ids, q) {
  const r = YouTubeAnalytics.Reports.query(Object.assign({ ids: ids }, q));
  const cols = (r.columnHeaders || []).map(c => c.name);
  return (r.rows || []).map(row => { const o = {}; cols.forEach((c, i) => o[c] = row[i]); return o; });
}

// Chạy tay 1 lần sau khi bật dịch vụ YouTube Analytics API: cấp quyền + lấy số lần đầu + đặt lịch hằng ngày.
function batPhanTich() {
  if (typeof YouTubeAnalytics === 'undefined') throw new Error('Chưa bật dịch vụ: Apps Script › Dịch vụ (Services) › + › YouTube Analytics API › Thêm.');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'collectAnalytics').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('collectAnalytics').timeBased().everyDays(1).atHour(6).create();
  const msg = collectAnalytics(); Logger.log(msg); return msg;
}

function collectAnalytics() {
  if (typeof YouTubeAnalytics === 'undefined') throw new Error('Chưa bật dịch vụ YouTube Analytics API trong Apps Script (Dịch vụ › + › YouTube Analytics API), rồi chạy batPhanTich.');
  const end = new Date(Date.now() - 864e5), start90 = new Date(Date.now() - 90 * 864e5), start365 = new Date(Date.now() - 365 * 864e5), now = new Date();
  const status = {}, out = [];
  rows_('channels').filter(c => c.channel_id).forEach(c => {
    const ids = 'channel==' + c.channel_id;
    try {
      const daily = yaQuery_(ids, { startDate: ymd_(start365), endDate: ymd_(end), dimensions: 'day', sort: 'day',
        metrics: 'views,estimatedMinutesWatched,averageViewDuration,averageViewPercentage,subscribersGained,subscribersLost,likes,comments,shares' })
        .map(o => ({ date: o.day, key: c.key, views: o.views, minutes: o.estimatedMinutesWatched, avg_dur: o.averageViewDuration, avg_pct: o.averageViewPercentage,
          subs_gained: o.subscribersGained, subs_lost: o.subscribersLost, likes: o.likes, comments: o.comments, shares: o.shares }));
      const vids = yaQuery_(ids, { startDate: '2008-01-01', endDate: ymd_(end), dimensions: 'video', sort: '-views', maxResults: 200,
        metrics: 'views,estimatedMinutesWatched,averageViewDuration,averageViewPercentage,likes,comments,shares,subscribersGained' })
        .map(o => ({ key: c.key, video_id: o.video, views: o.views, minutes: o.estimatedMinutesWatched, avg_dur: o.averageViewDuration, avg_pct: o.averageViewPercentage,
          likes: o.likes, comments: o.comments, shares: o.shares, subs_gained: o.subscribersGained, updated: now }));
      const traffic = yaQuery_(ids, { startDate: ymd_(start90), endDate: ymd_(end), dimensions: 'insightTrafficSourceType', sort: '-views', metrics: 'views,estimatedMinutesWatched' })
        .map(o => ({ key: c.key, source: o.insightTrafficSourceType, views: o.views, minutes: o.estimatedMinutesWatched, updated: now }));
      let types = []; // dimension creatorContentType: VIDEO_ON_DEMAND, SHORTS, LIVE_STREAM… (lỗi thì bỏ qua)
      [['365', start365], ['90', start90]].forEach(([per, st]) => { try {
        types = types.concat(yaQuery_(ids, { startDate: ymd_(st), endDate: ymd_(end), dimensions: 'creatorContentType', metrics: 'views,estimatedMinutesWatched' })
          .map(o => ({ key: c.key, period: per, type: o.creatorContentType, views: o.views, minutes: o.estimatedMinutesWatched, updated: now })));
      } catch (e) { } });
      yaWrite_('ya_daily', c.key, daily); yaWrite_('ya_videos', c.key, vids); yaWrite_('ya_traffic', c.key, traffic); yaWrite_('ya_type', c.key, types);
      status[c.key] = { ok: true, msg: daily.length + ' ngày · ' + vids.length + ' video', at: now.toISOString() };
    } catch (e) {
      const m = String(e.message || e);
      status[c.key] = { ok: false, at: now.toISOString(), msg: /forbidden|permission|403/i.test(m)
        ? 'Không có quyền đọc Analytics kênh này (thường do kênh thương hiệu/tài khoản khác sở hữu). Chi tiết: ' + m.slice(0, 120) : m.slice(0, 200) };
    }
    out.push(c.key + ': ' + status[c.key].msg);
  });
  P_().setProperty('YA_STATUS', JSON.stringify(status)); P_().setProperty('YA_LAST', String(Date.now()));
  return 'Analytics – ' + out.join(' | ');
}

// Dữ liệu cho tab "Phân tích" (tải riêng, không nằm trong getAll)
function getAnalytics() {
  let st = {}; try { st = JSON.parse(P_().getProperty('YA_STATUS') || '{}'); } catch (e) { }
  const g = n => sh_(n) ? rows_(n) : [];
  return {
    enabled: typeof YouTubeAnalytics !== 'undefined', last: +P_().getProperty('YA_LAST') || 0, status: st,
    daily: g('ya_daily').map(r => [r.date instanceof Date ? ymd_(r.date) : String(r.date).slice(0, 10), r.key, +r.views || 0, +r.minutes || 0, +r.avg_dur || 0, +r.avg_pct || 0, +r.subs_gained || 0, +r.subs_lost || 0, +r.likes || 0, +r.comments || 0, +r.shares || 0]),
    videos: g('ya_videos').map(r => [r.key, r.video_id, +r.views || 0, +r.minutes || 0, +r.avg_dur || 0, +r.avg_pct || 0, +r.likes || 0, +r.comments || 0, +r.shares || 0, +r.subs_gained || 0]),
    traffic: g('ya_traffic').map(r => [r.key, r.source, +r.views || 0, +r.minutes || 0]),
    types: g('ya_type').map(r => [r.key, String(r.period), r.type, +r.views || 0, +r.minutes || 0])
  };
}
function collectAnalyticsNow() { const msg = withLock_(() => collectAnalytics()); return { msg: msg, data: getAnalytics() }; }


/**
 * LA BÀN KÊNH (LBK) – phần 6: ĐỊNH HƯỚNG & GIỌNG VĂN từng kênh.
 * Cột channels.voice (JSON): {speaker, self, aud:[{id,label,when,kw}], tone, avoid} – phần tử aud đầu tiên là mặc định.
 * Trống → dùng mặc định trong LBK_SEED (nguồn: tools/lbk_src/make_seed.py). AI dùng khi soạn nháp / soạn lại.
 */
function voiceOf_(ch) {
  let v = null; try { v = ch && ch.voice ? JSON.parse(ch.voice) : null; } catch (e) { }
  if (!v && typeof LBK_SEED !== 'undefined') { const s = LBK_SEED.channels.find(c => c.key === (ch || {}).key); try { v = s && s.voice ? JSON.parse(s.voice) : null; } catch (e) { } }
  return v || { speaker: 'Chủ kênh', self: 'mình', aud: [{ id: 'cac-ban', label: 'các bạn', when: 'mặc định', kw: [] }], tone: 'Tự nhiên, gần gũi.', avoid: 'Không bịa trải nghiệm, số liệu.' };
}
// Lời dặn giọng văn cho AI. audId: id cách gọi đã chọn ('' = để AI tự chọn trong danh sách)
function voiceInstr_(ch, audId) {
  const v = voiceOf_(ch), a = (v.aud || []).find(x => x.id === audId);
  return 'GIỌNG VĂN KÊNH (bắt buộc):\n- Người nói: ' + v.speaker + '\n- Xưng "' + v.self + '".' +
    (a ? ' Gọi người xem là "' + a.label + '" xuyên suốt bài (vì: ' + a.when + ').'
       : ' Gọi người xem theo chủ đề, chọn MỘT trong: ' + (v.aud || []).map(x => '"' + x.label + '" (' + x.when + ')').join('; ') + '. Không rõ thì dùng "' + ((v.aud || [])[0] || {}).label + '".') +
    '\n- Giọng: ' + v.tone + '\n- Tránh: ' + v.avoid;
}
// Chạy tay 1 lần (tuỳ chọn): ghi giọng văn mặc định vào cột voice của các kênh còn trống + cập nhật ghi chú/trụ cột Bếp Cô Kỹ theo định hướng mới.
function apDungGiongMoi() {
  const list = rows_('channels'); let n = 0;
  list.forEach(c => {
    const s = (typeof LBK_SEED !== 'undefined' ? LBK_SEED.channels : []).find(x => x.key === c.key);
    if (!s) return;
    if (!c.voice && s.voice) { c.voice = s.voice; n++; }
    if (c.key === 'bep' && /Hải Phòng|giọng Cô Kỹ/.test(String(c.note))) c.note = s.note;
  });
  writeAll_('channels', list);
  const pl = rows_('pillars'); pl.forEach(p => { if (p.key === 'bep' && p.pillar_id === 'nau-lanh' && /Hải Phòng/.test(String(p.desc))) { const s = LBK_SEED.pillars.find(x => x.key === 'bep' && x.pillar_id === 'nau-lanh'); if (s) p.desc = s.desc; } });
  writeAll_('pillars', pl);
  Logger.log('Đã ghi giọng văn cho ' + n + ' kênh.'); return n;
}


/**
 * LA BÀN KÊNH (LBK) – phần 7: SỬA BÀI + ĐĂNG BÀI WEB (GitHub) – giai đoạn A của "làm từ điện thoại" (lần 24).
 * - Sửa bản nháp ngay trong ứng dụng (saveIdeaDraft), nhờ AI sửa theo lời dặn (reviseDraft – trả chữ, không tự ghi).
 * - Đăng bài lên trang web của kênh: dựng trang HTML đúng khuôn từng trang → MỘT commit vào kho GitHub
 *   (bài + sitemap + mục lục) bằng GitHub token của anh (Script Properties: GITHUB_TOKEN, nhập trong ứng dụng › Kết nối).
 * - Không bao giờ ghi đè bài làm tay: chỉ ghi đè bài do chính LBK đăng (có trong lbk-bai.json / dòng "lbk:" của Bếp).
 * - Còn "[cần nguồn]" trong bài thì không cho đăng.
 */
const WEB_SITES = {
  gm: {
    repo: 'nguyenducdungvn/gieomamsuckhoe-web', branch: 'main', base: 'https://gieomamsuckhoe.com/', kind: 'nha', dir: 'bai-viet',
    name: 'Gieo Mầm Sức Khỏe', color: '#0F8A5F', logo: 'img/logo.svg', og: '', site: 'gieomam', home: '← Về trang chủ Gieo Mầm Sức Khỏe',
    mienTru: 'Gieo Mầm Sức Khỏe là trang cá nhân của Nguyễn Đức Dũng, không phải trang của BS. Trần Văn Phúc và không do bác sĩ duyệt. Các đoạn dẫn lời bác sĩ chỉ là chỉ mục kèm liên kết tới video gốc. Nội dung để tham khảo, không thay thế khám, chẩn đoán và điều trị; không tự dùng thuốc hay vi chất theo trang – hãy hỏi bác sĩ, dược sĩ.',
    mienTruBai: 'Bài viết mang tính giới thiệu, để tham khảo; không thay thế khám, chẩn đoán và điều trị. Gieo Mầm Sức Khỏe là trang cá nhân của Nguyễn Đức Dũng.',
    analytics: '<!-- CLOUDFLARE WEB ANALYTICS: dán mã beacon của gieomamsuckhoe.com -->'
  },
  hlv: {
    repo: 'nguyenducdungvn/hlvsuckhoe-web', branch: 'main', base: 'https://hlvsuckhoe.com/', kind: 'nha', dir: 'bai-viet',
    name: 'HLV · Hiểu Luật, Vào Sân', short: 'HLV', color: '#1D4E9E', logo: 'img/logo-hlv.svg', og: 'img/og/home.jpg', site: 'home', home: '← Về tổ hợp HLV',
    mienTru: 'HLV là trang cá nhân của Nguyễn Đức Dũng. Nội dung thể thao, tập luyện và chỉ số đồng hồ chỉ để tham khảo, không thay thế huấn luyện viên hay lời khuyên y tế; luật tóm tắt có thể thay đổi theo mùa giải – xem nguồn chính thức của liên đoàn. Trang không liên quan cá cược. Trò chơi chỉ để giải trí, giáo dục, không phải hướng dẫn thực hành.',
    mienTruBai: 'Nội dung mang tính giáo dục, không thay thế huấn luyện viên hay lời khuyên y tế. HLV là trang cá nhân độc lập của Nguyễn Đức Dũng.',
    analytics: '<!-- Cloudflare Web Analytics (thống kê lượt xem, không cookie, không lưu IP) --><script type=\'module\' src=\'https://static.cloudflareinsights.com/beacon.min.js\' data-cf-beacon=\'{"token": "1dd877b5432a4181b42a4b65990cb60c"}\'></script><!-- End Cloudflare Web Analytics -->'
  },
  bep: {
    repo: 'bepcoky/bepcoky.github.io', branch: 'main', base: 'https://bepcoky.com/', kind: 'bep', dir: 'kien-thuc', name: 'Bếp Cô Kỹ',
    // giữ khớp MUC trong _cong-cu/dung_kien_thuc.py của kho bepcoky
    muc: [['dung-cu', 'Dụng cụ bếp', '🔪', 'Dao, chảo, nồi, tạp dề… dùng đúng thì bền, mua đúng thì đỡ tiền.'],
      ['an-toan', 'An toàn thực phẩm', '🛡️', 'Những điều nhà mình nên biết để ăn ngon mà vẫn yên tâm.'],
      ['nguyen-lieu', 'Nguyên liệu & món', '🥬', 'Vì sao các cụ nấu thế – nhìn bằng con mắt bếp nhà.'],
      ['ruou-bia', 'Rượu – bia', '🍶', 'Em không thích rượu bia, nhưng tìm hiểu để biết mà giới thiệu cho các bác. Uống để thưởng thức chứ đừng để say, đã uống rượu bia thì không lái xe. Tìm hiểu sâu hơn ở ứng dụng Thưởng thức rượu bia (đang phát triển, sắp mở tại ruoubia.bepcoky.com).'],
      ['nuoc-mam', 'Nước mắm', '🐟', 'Sắp có: độ đạm, mắm truyền thống – mắm công nghiệp, cách chọn.'],
      ['gia-vi', 'Gia vị', '🌶️', 'Sắp có: tiêu, hồi, quế, thảo quả… mua ở đâu, cất thế nào.']]
  }
};
const WEB_GOALS = ['bai-web', 'bai-dang', 'ghi-chu', 'khoa-hoc'];

// ---------- cài đặt token ----------
function ghTok_() { return P_().getProperty('GITHUB_TOKEN') || ''; }
function webSiteInfo_() {
  return Object.keys(WEB_SITES).map(k => { const s = WEB_SITES[k]; return { key: k, repo: s.repo, base: s.base, kind: s.kind, dir: s.dir, muc: s.muc ? s.muc.map(m => [m[0], m[1]]) : null }; });
}
function getWebSettings() {
  const t = ghTok_(); let last = {}; try { last = JSON.parse(P_().getProperty('WEB_LAST_TEST') || '{}'); } catch (e) { }
  return { hasToken: !!t, tokenTail: t ? '…' + t.slice(-4) : '', sites: webSiteInfo_(), lastTest: last };
}
function setWebSettings(o) {
  o = o || {};
  if (o.clear) { P_().deleteProperty('GITHUB_TOKEN'); P_().deleteProperty('WEB_LAST_TEST'); }
  const t = String(o.token || '').trim();
  if (t) {
    if (!/^(ghp_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{40,})$/.test(t)) throw new Error('Token GitHub phải bắt đầu bằng "ghp_" hoặc "github_pat_" (sao chép đủ cả chuỗi).');
    P_().setProperty('GITHUB_TOKEN', t); P_().deleteProperty('WEB_LAST_TEST');
  }
  return getWebSettings();
}
// Thử token: đúng người dùng, quyền ghi từng kho
function testWeb() {
  const r = { at: new Date().toISOString(), repos: [] };
  try {
    const u = gh_('get', '/user'); r.login = u.login;
    Object.keys(WEB_SITES).forEach(k => {
      const s = WEB_SITES[k];
      try { const j = gh_('get', '/repos/' + s.repo); r.repos.push({ key: k, repo: s.repo, push: !!(j.permissions && j.permissions.push) }); }
      catch (e) { r.repos.push({ key: k, repo: s.repo, push: false, error: String(e.message).slice(0, 120) }); }
    });
    r.ok = r.repos.every(x => x.push);
  } catch (e) { r.ok = false; r.error = e.message; }
  P_().setProperty('WEB_LAST_TEST', JSON.stringify(r));
  return r;
}

// ---------- GitHub ----------
function gh_(method, path, body) {
  const t = ghTok_(); if (!t) throw new Error('Chưa nhập GitHub token (Kết nối › Đăng bài web).');
  const o = { method: method, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + t, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' } };
  if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
  const r = UrlFetchApp.fetch('https://api.github.com' + path, o), c = r.getResponseCode();
  let j = {}; try { j = JSON.parse(r.getContentText() || '{}'); } catch (e) { }
  if (c === 401) throw new Error('GitHub từ chối token (sai hoặc hết hạn) – tạo token mới và dán lại.');
  if (c === 403 || (c === 404 && method !== 'get')) throw new Error('Token không có quyền ghi kho này (' + (j.message || c) + ').');
  if (c >= 400) { const e = new Error('GitHub ' + c + ': ' + (j.message || '')); e.code = c; throw e; }
  return j;
}
// Đọc tệp trong kho (có token: API; chưa có: raw công khai). Không có tệp → null.
function ghRead_(repo, branch, path) {
  if (ghTok_()) {
    try { const j = gh_('get', '/repos/' + repo + '/contents/' + encodeURI(path) + '?ref=' + branch); return Utilities.newBlob(Utilities.base64Decode(String(j.content || '').replace(/\s/g, ''))).getDataAsString('UTF-8'); }
    catch (e) { if (e.code === 404) return null; throw e; }
  }
  const r = UrlFetchApp.fetch('https://raw.githubusercontent.com/' + repo + '/' + branch + '/' + encodeURI(path), { muteHttpExceptions: true });
  if (r.getResponseCode() === 404) return null;
  if (r.getResponseCode() >= 400) throw new Error('Không đọc được ' + path + ' (' + r.getResponseCode() + ')');
  return r.getContentText('UTF-8');
}
// Một commit nhiều tệp (Git Data API). files = {đường dẫn: nội dung chữ}
function ghCommit_(repo, branch, files, msg) {
  const ref = gh_('get', '/repos/' + repo + '/git/ref/heads/' + branch), head = ref.object.sha;
  const base = gh_('get', '/repos/' + repo + '/git/commits/' + head).tree.sha;
  const tree = gh_('post', '/repos/' + repo + '/git/trees', { base_tree: base, tree: Object.keys(files).map(p => ({ path: p, mode: '100644', type: 'blob', content: files[p] })) });
  const c = gh_('post', '/repos/' + repo + '/git/commits', { message: msg, tree: tree.sha, parents: [head] });
  gh_('patch', '/repos/' + repo + '/git/refs/heads/' + branch, { sha: c.sha });
  return c.sha;
}

// ---------- sửa bài ----------
function saveIdeaDraft(id, f) {
  f = f || {};
  return withLock_(() => {
    const list = rows_('ideas'), r = list.find(x => x.id === id); if (!r) throw new Error('Không thấy ý tưởng ' + id);
    if (f.draft !== undefined) r.draft = String(f.draft).slice(0, 45000);
    if (f.title !== undefined && String(f.title).trim()) r.title = String(f.title).trim().slice(0, 200);
    r.updated = new Date(); writeAll_('ideas', list); return ideaOut_(r);
  });
}
// AI sửa bản đang soạn theo lời dặn. Trả về chữ (ứng dụng đặt vào ô sửa, anh xem rồi mới Lưu).
function reviseDraft(id, draft, instr) {
  if (!hasAi_()) throw new Error('Chưa nhập API key AI (Kết nối › Cài đặt AI).');
  const r0 = rows_('ideas').find(x => x.id === id) || {};
  const ch = rows_('channels').find(c => c.key === r0.key) || {};
  const text = String(draft || r0.draft || ''); if (!text.trim()) throw new Error('Bản nháp đang trống.');
  instr = String(instr || '').trim().slice(0, 1000); if (!instr) throw new Error('Hãy ghi lời dặn (vd. rút gọn, thêm ví dụ, đổi mở đầu…).');
  const prompt = 'Bạn là biên tập viên của kênh "' + (ch.name || '') + '". Định hướng kênh: ' + (ch.note || '') + '\n' + voiceInstr_(ch, String(r0.voice || '')) +
    '\n\nBẢN ĐANG SOẠN (markdown):\n"""' + text.slice(0, 30000) + '"""\n\nLỜI DẶN CỦA CHỦ KÊNH: ' + instr +
    '\n\nHãy trả về TOÀN BỘ bản đã sửa theo lời dặn (giữ markdown: # tiêu đề, - gạch đầu dòng, **đậm**), giữ nguyên phần không được dặn sửa, không bịa số liệu/nghiên cứu (chỗ cần số liệu ghi [cần nguồn]). Chỉ trả bản sửa, không giải thích.';
  let out = aiCall_(prompt, [], { max_tokens: 8000, cont: 2 });
  if (AI_TRUNC_) out += '\n\n[… bản sửa dài quá giới hạn nên bị cắt ở đây]';
  return out.replace(/^```(?:markdown|md)?\s*\n([\s\S]*?)\n```\s*$/, '$1').slice(0, 45000);
}

// ---------- markdown → HTML (đủ cho bài viết) ----------
function escH_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function mdInline_(s) {
  const links = [];
  s = String(s).replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+|[\w./#-]+)\)/g, (m, t, u) => { links.push([t, u]); return '\u0000' + (links.length - 1) + '\u0000'; });
  s = escH_(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/(^|[^*])\*([^*\n]+)\*/g, '$1<i>$2</i>').replace(/`([^`]+)`/g, '<code>$1</code>');
  return s.replace(/\u0000(\d+)\u0000/g, (m, k) => { const l = links[+k], ext = /^https?:/.test(l[1]); return '<a href="' + escH_(l[1]) + '"' + (ext ? ' target="_blank" rel="noopener"' : '') + '>' + escH_(l[0]).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>') + '</a>'; });
}
function md2html_(md) {
  let h = '', list = '', para = [];
  const flush = () => { if (para.length) { h += '<p>' + para.map(mdInline_).join('<br>') + '</p>\n'; para = []; } };
  const close = () => { flush(); if (list) { h += '</' + list + '>\n'; list = ''; } };
  String(md || '').replace(/\r/g, '').split('\n').forEach(l => {
    let m;
    if ((m = l.match(/^\s*(#{1,6})\s+(.*?)\s*#*\s*$/))) { close(); const n = Math.min(4, Math.max(2, m[1].length)); h += '<h' + n + '>' + mdInline_(m[2]) + '</h' + n + '>\n'; }
    else if (/^\s*(-{3,}|\*{3,}|_{3,})\s*$/.test(l)) { close(); h += '<hr>\n'; }
    else if ((m = l.match(/^\s*>\s?(.*)/))) { close(); h += '<blockquote><p>' + mdInline_(m[1]) + '</p></blockquote>\n'; }
    else if ((m = l.match(/^\s*[-*•]\s+(.*)/))) { flush(); if (list !== 'ul') { close(); h += '<ul>\n'; list = 'ul'; } h += '<li>' + mdInline_(m[1]) + '</li>\n'; }
    else if ((m = l.match(/^\s*\d+[.)]\s+(.*)/))) { flush(); if (list !== 'ol') { close(); h += '<ol>\n'; list = 'ol'; } h += '<li>' + mdInline_(m[1]) + '</li>\n'; }
    else if (!l.trim()) close();
    else { if (list) close(); para.push(l.trim()); }
  });
  close(); return h;
}

// Tách bản nháp AI: bỏ các dòng "Tiêu đề SEO:", "Mô tả:", "Từ khoá:", khối "Mục lục", H1 đầu bài → {title, desc, body}
function splitDraft_(md) {
  const out = { title: '', desc: '', body: '' }, keep = []; let skip = false;
  String(md || '').replace(/\r/g, '').split('\n').forEach(l => {
    const plain = l.replace(/[*_#>]/g, '').trim(); let m;
    if (skip) { if (/^\s*#{1,6}\s/.test(l) || /^\s*(-{3,})\s*$/.test(l)) skip = false; else return; }
    if ((m = plain.match(/^(?:tiêu đề(?: seo)?|title)\s*[:：]\s*(.+)$/i))) { if (!out.title) out.title = m[1].replace(/^["“]|["”]$/g, '').trim(); return; }
    if ((m = plain.match(/^(?:mô tả(?: ngắn| seo| meta)?(?: \(\d+ ký tự\))?|meta description|sapo)\s*[:：]\s*(.+)$/i))) { if (!out.desc) out.desc = m[1].replace(/^["“]|["”]$/g, '').trim(); return; }
    if (/^(?:từ khoá|từ khóa|keywords?|slug|đường dẫn)\s*[:：]/i.test(plain)) return;
    if (/^mục lục\s*[:：]?$/i.test(plain)) { skip = true; return; }
    if ((m = l.match(/^\s*#\s+(.+)/)) && !out.title && !keep.some(x => x.trim())) { out.title = m[1].replace(/[*_]/g, '').trim(); return; }
    keep.push(l);
  });
  out.body = keep.join('\n').replace(/^\s+|\s+$/g, '');
  if (!out.desc) { const p = out.body.split('\n').find(x => x.trim() && !/^\s*([#>\-*•]|\d+[.)])/.test(x)); out.desc = String(p || '').replace(/[*_`]/g, '').trim(); }
  if (out.desc.length > 160) out.desc = out.desc.slice(0, 157).replace(/\s+\S*$/, '') + '…';
  return out;
}
function webSlug_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[đĐ]/g, 'd').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 70).replace(/-+$/, '') || 'bai-moi'; }
function ngayVN_(d) { const p = String(d).split('-'); return (+p[2]) + '/' + (+p[1]) + '/' + p[0]; }

// ---------- chuẩn bị một bài ----------
// o = {slug, title, desc, kicker, muc, date (yyyy-mm-dd), refs, overwrite}
function webPrepare_(id, o) {
  o = o || {};
  const r = rows_('ideas').find(x => x.id === id); if (!r) throw new Error('Không thấy ý tưởng ' + id);
  const S = WEB_SITES[r.key]; if (!S) throw new Error('Kênh "' + r.key + '" chưa có trang web để đăng.');
  const sp = splitDraft_(r.draft || ''); if (!sp.body) throw new Error('Ý tưởng chưa có bản nháp – soạn hoặc sửa bài trước.');
  const title = String(o.title || sp.title || r.title || '').trim().slice(0, 160); if (!title) throw new Error('Bài cần tiêu đề.');
  const desc = String(o.desc || sp.desc || '').trim().slice(0, 300);
  const oldSlug = r.web_url ? String(r.web_url).replace(/^.*\/([^/]+)\.html$/, '$1') : '', slug = webSlug_(o.slug || oldSlug || title), date = /^\d{4}-\d{2}-\d{2}$/.test(o.date || '') ? o.date : Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  const pil = rows_('pillars').find(p => p.key === r.key && p.pillar_id === r.pillar_id) || {};
  const warn = [];
  const need = (sp.body.match(/\[cần nguồn[^\]]*\]/gi) || []).length; if (need) warn.push('Còn ' + need + ' chỗ [cần nguồn] – sửa bài trước khi đăng.');
  if (desc.length < 50) warn.push('Mô tả ngắn quá (nên 120–160 ký tự).');
  if (/\[…|bị cắt ở đây/.test(sp.body)) warn.push('Bản nháp có đoạn bị cắt – sửa lại trước khi đăng.');
  const words = sp.body.split(/\s+/).length, mins = Math.max(2, Math.round(words / 220));
  const P = { r: r, S: S, slug: slug, title: title, desc: desc, date: date, body: sp.body, html: md2html_(sp.body), mins: mins, words: words, warn: warn,
    kicker: String(o.kicker || pil.name || '').slice(0, 80), muc: o.muc || '', refs: String(o.refs || '').trim().slice(0, 3000), overwrite: !!o.overwrite };
  P.path = S.dir + '/' + slug + '.html'; P.url = S.base + P.path;
  return P;
}

function webFilesNha_(P) {
  const S = P.S, man0 = ghRead_(S.repo, S.branch, S.dir + '/lbk-bai.json');
  let man = []; try { man = man0 ? JSON.parse(man0) : []; } catch (e) { man = []; }
  const mine = man.find(x => x.slug === P.slug), exists = mine ? true : ghRead_(S.repo, S.branch, P.path) !== null;
  if (exists && !mine) throw new Error('Trang ' + P.path + ' đã có (bài làm tay) – đổi đường dẫn (slug) khác.');
  if (mine && mine.idea !== P.r.id && !P.overwrite) throw new Error('Đường dẫn ' + P.slug + ' đang là bài của ý tưởng ' + mine.idea + ' – đổi slug khác.');
  const page = webPageNha_(P);
  man = man.filter(x => x.slug !== P.slug); man.unshift({ slug: P.slug, title: P.title, desc: P.desc, date: P.date, kicker: P.kicker, idea: P.r.id });
  man.sort((a, b) => (b.date + b.slug) < (a.date + a.slug) ? -1 : 1);
  const files = {}; files[P.path] = page; files[S.dir + '/lbk-bai.json'] = JSON.stringify(man, null, 1) + '\n'; files[S.dir + '/moi.html'] = webListNha_(S, man);
  const sm = ghRead_(S.repo, S.branch, 'sitemap.xml'); if (sm) files['sitemap.xml'] = sitemapPut_(sitemapPut_(sm, S.base + P.path, P.date), S.base + S.dir + '/moi.html', P.date);
  return { files: files, page: page, update: !!mine };
}
function nhaHead_(S, t, desc, url, pre) {
  const og = S.og ? S.base + S.og : '';
  return '<!DOCTYPE html>\n<html lang="vi">\n<head>\n' + (pre || '') + '<meta charset="utf-8">\n<meta name="viewport" content="width=device-width,initial-scale=1">\n' +
    '<title>' + escH_(t) + ' | ' + escH_(S.name) + '</title>\n<meta name="description" content="' + escH_(desc) + '">\n<meta name="theme-color" content="' + S.color + '">\n' +
    '<meta property="og:type" content="article">\n<meta property="og:title" content="' + escH_(t) + '">\n<meta property="og:description" content="' + escH_(desc) + '">\n<meta property="og:url" content="' + url + '">\n' +
    (og ? '<meta property="og:image" content="' + og + '">\n' : '') + '<meta property="og:site_name" content="' + escH_(S.name) + '">\n<meta property="og:locale" content="vi_VN">\n<meta name="twitter:card" content="' + (og ? 'summary_large_image' : 'summary') + '">\n' +
    '<link rel="canonical" href="' + url + '">\n<link rel="icon" href="../' + S.logo + '" type="image/svg+xml">\n<link rel="preconnect" href="https://fonts.googleapis.com">\n<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>\n' +
    '<link href="https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700&family=Literata:ital,opsz,wght@0,7..72,500;0,7..72,700;1,7..72,500&display=swap" rel="stylesheet">\n' +
    '<link rel="stylesheet" href="../css/bai-viet.css">\n<link rel="stylesheet" href="../nha-chung/nha-chung.css">\n<style>:root{--nha-nhan:' + S.color + '}.chuoi-bai{padding:8px 0}article blockquote{border-left:3px solid var(--nha-nhan);margin:1.2em 0;padding:.2em 0 .2em 1em;color:var(--muted)}.ds-bai{list-style:none;padding:0;max-width:700px;margin:0 auto 40px}.ds-bai li{padding:14px 0;border-bottom:1px solid var(--line)}.ds-bai a{font-weight:700;font-size:1.1rem}.ds-bai p{margin:.3em 0 0;color:var(--muted);font-size:.93rem}</style>\n' +
    '<script>window.NHA_CONFIG={site:"' + S.site + '",mienTru:' + JSON.stringify(S.mienTru) + ',counterUrl:"https://hlv-dem.nddzungx.workers.dev"};</script>\n<script src="../nha-chung/nha-chung.js" defer></script>\n</head>\n<body>\n' +
    '<div class="progress" id="progress" aria-hidden="true"></div>\n<header class="top">\n  <div class="wrap nav">\n    <a class="brand" href="../"><img src="../' + S.logo + '" alt="">' + escH_(S.short || S.name) + '</a>\n    <a class="back" href="moi.html">← Bài mới</a>\n  </div>\n</header>\n' +
    '<div class="wrap chuoi-bai"><nav data-nha="chuoi"></nav><p data-nha="mien-tru"></p></div>\n';
}
function nhaFoot_(S, post) {
  return '<footer>\n  <div class="wrap"><a href="../">' + escH_(S.home) + '</a> · <a href="moi.html">Bài mới</a> · <a href="mailto:lienhe@hlvsuckhoe.com">lienhe@hlvsuckhoe.com</a></div>\n</footer>\n' +
    '<script>\n(function(){var bar=document.getElementById(\'progress\');function upd(){var h=document.documentElement;var max=h.scrollHeight-h.clientHeight;bar.style.width=(max>0?(h.scrollTop/max*100):0)+\'%\';}window.addEventListener(\'scroll\',upd,{passive:true});upd();})();\n</script>\n' +
    (post ? '<script src="../js/config.js"></script>\n<script src="../js/post-actions.js" defer></script>\n' : '') + S.analytics + '\n</body>\n</html>\n';
}
function webPageNha_(P) {
  const S = P.S;
  return nhaHead_(S, P.title, P.desc, P.url, '<!-- ' + S.name + ' – bài đăng từ La Bàn Kênh (' + P.date + ', ý tưởng ' + P.r.id + '). Sửa bài trong LBK rồi đăng lại, đừng sửa tay. -->\n') +
    '\n<main class="wrap">\n  <div class="hero">\n' + (P.kicker ? '    <span class="kicker">' + escH_(P.kicker) + '</span>\n' : '') + '    <h1>' + escH_(P.title) + '</h1>\n' +
    (P.desc ? '    <p class="dek">' + escH_(P.desc) + '</p>\n' : '') + '    <div class="meta"><span>Nguyễn Đức Dũng</span><span>' + ngayVN_(P.date) + '</span><span>Đọc khoảng ' + P.mins + ' phút</span></div>\n' +
    '    <div class="post-actions" data-slug="' + P.slug + '"></div>\n  </div>\n\n  <article>\n' + P.html +
    '    <p class="ask">Bài viết có ích? Bấm <b>Thích</b> và <b>Chia sẻ</b> cho người bạn cùng quan tâm.</p>\n    <div class="post-actions" data-slug="' + P.slug + '"></div>\n' +
    '    <div class="src">\n' + (P.refs ? '      <p>Nguồn: ' + mdInline_(P.refs) + '</p>\n' : '') + '      <p>' + escH_(S.mienTruBai) + '</p>\n    </div>\n  </article>\n</main>\n\n' + nhaFoot_(S, true);
}
function webListNha_(S, man) {
  return nhaHead_(S, 'Bài mới', 'Các bài mới của ' + S.name + '.', S.base + S.dir + '/moi.html', '<!-- Danh sách tự sinh bởi La Bàn Kênh từ lbk-bai.json – đừng sửa tay. -->\n') +
    '\n<main class="wrap">\n  <div class="hero"><h1>Bài mới</h1><p class="dek">Bài viết mới nhất của ' + escH_(S.name) + ', mỗi bài đi kèm một video trên kênh YouTube.</p></div>\n  <ul class="ds-bai">\n' +
    man.map(x => '    <li><a href="' + x.slug + '.html">' + escH_(x.title) + '</a><p>' + (x.kicker ? escH_(x.kicker) + ' · ' : '') + ngayVN_(x.date) + (x.desc ? ' – ' + escH_(x.desc) : '') + '</p></li>\n').join('') +
    '  </ul>\n</main>\n\n' + nhaFoot_(S, false);
}
function sitemapPut_(sm, loc, date) {
  const line = '  <url><loc>' + loc + '</loc><lastmod>' + date + '</lastmod></url>';
  const re = new RegExp('[ \\t]*<url><loc>' + loc.replace(/[.*+?^${}()|[\]\\\/]/g, '\\$&') + '</loc>.*?</url>');
  return re.test(sm) ? sm.replace(re, line) : sm.replace('</urlset>', line + '\n</urlset>');
}

// ---------- Bếp Cô Kỹ: theo khuôn _cong-cu/dung_kien_thuc.py ----------
function bepData_(S) {
  const js = ghRead_(S.repo, S.branch, 'kien-thuc.js') || '';
  const m = js.match(/window\.KIEN_THUC\s*=\s*(\[[\s\S]*\]);/); let a = []; try { a = m ? JSON.parse(m[1]) : []; } catch (e) { throw new Error('Không đọc được kien-thuc.js của bepcoky – cần kiểm tra kho.'); }
  return a;
}
function bepKhung_(S, css, t, desc, url, ogImg, than, ve) {
  ve = ve || '../';
  return '<!DOCTYPE html>\n<html lang="vi">\n<head>\n<meta charset="utf-8">\n<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>' + escH_(t) + ' – Bếp Cô Kỹ</title>\n<meta name="description" content="' + escH_(desc) + '">\n' +
    '<link rel="canonical" href="https://bepcoky.com/' + url + '">\n<meta name="theme-color" content="#A8231A">\n<link rel="icon" href="' + ve + 'favicon.ico?v=3" sizes="48x48">\n<link rel="icon" href="' + ve + 'favicon.svg?v=3" type="image/svg+xml">\n<link rel="apple-touch-icon" href="' + ve + 'img/apple-touch-icon.png?v=3">\n' +
    '<meta property="og:type" content="article">\n<meta property="og:site_name" content="Bếp Cô Kỹ">\n<meta property="og:locale" content="vi_VN">\n<meta property="og:url" content="https://bepcoky.com/' + url + '">\n<meta property="og:title" content="' + escH_(t) + '">\n<meta property="og:description" content="' + escH_(desc) + '">\n<meta property="og:image" content="https://bepcoky.com/' + ogImg + '">\n<meta name="twitter:card" content="summary_large_image">\n' +
    '<link rel="preconnect" href="https://fonts.googleapis.com">\n<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>\n<link href="https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;700&family=Oswald:wght@500;700&display=swap" rel="stylesheet">\n<style>' + css + '</style>\n</head>\n<body>\n' +
    '<header><div class="nav"><a class="logo" href="' + ve + '">Bếp Cô Kỹ<small>Ăn với cơm thôi cũng phải đẹp</small></a><a class="back" href="' + ve + 'kien-thuc/">Kiến thức bếp</a></div></header>\n<main class="wrap">\n' + than + '\n</main>\n' +
    '<footer><div class="wrap"><small>© 2026 Trần Thị Kỹ · bepcoky.com · <a href="' + ve + '#mien-tru">Miễn trừ trách nhiệm</a> · Zalo <a href="https://zalo.me/0342668311" target="_blank" rel="noopener">0342.668.311</a> · <a href="https://www.facebook.com/tran.ky.794" target="_blank" rel="noopener">Facebook Trần Thị Kỹ</a></small></div></footer>\n<script src="' + ve + 'lien-ket.js"></script>\n<script src="' + ve + 'giao-dien.js"></script>\n</body>\n</html>\n';
}
function webFilesBep_(P) {
  const S = P.S, MUC = S.muc, TEN = {}; MUC.forEach(m => TEN[m[0]] = m[1]);
  if (!TEN[P.muc]) throw new Error('Chọn chuyên mục Kiến thức bếp cho bài.');
  const src0 = ghRead_(S.repo, S.branch, S.dir + '/_nguon/' + P.slug + '.md');
  const mine = src0 && new RegExp('^lbk:\\s*' + P.r.id + '\\s*$', 'm').test(src0);
  if (src0 && !mine) {
    if (/^lbk:/m.test(src0) && P.overwrite) { } else throw new Error('Bài ' + P.slug + ' đã có trong Kiến thức bếp' + (/^lbk:/m.test(src0) ? ' (của ý tưởng khác)' : ' (bài làm tay)') + ' – đổi đường dẫn (slug) khác.');
  }
  if (!src0 && ghRead_(S.repo, S.branch, P.path) !== null) throw new Error('Trang ' + P.path + ' đã có – đổi slug khác.');
  const css = ghRead_(S.repo, S.branch, '_cong-cu/kien-thuc.css') || '';
  let all = bepData_(S).filter(b => b.slug !== P.slug);
  const me = { slug: P.slug, tieu_de: P.title, muc: P.muc, anh: '', tom_tat: P.desc, ngay: P.date };
  all.push(me); all.sort((a, b) => (b.ngay + b.slug) < (a.ngay + a.slug) ? -1 : (b.ngay + b.slug) > (a.ngay + a.slug) ? 1 : 0);
  const md = '---\nslug: ' + P.slug + '\ntieu_de: ' + P.title.replace(/\n/g, ' ') + '\nmuc: ' + P.muc + '\nanh: \nchu_thich_anh: \ntom_tat: ' + P.desc.replace(/\n/g, ' ') + '\nngay: ' + P.date + '\nlink: \ntham_khao: ' + P.refs.replace(/\n/g, ' ') + '\nlbk: ' + P.r.id + '\n---\n' + P.body + '\n';
  const cung = all.filter(x => x.muc === P.muc && x.slug !== P.slug).slice(0, 4).map(x => '<li><a href="' + x.slug + '.html">' + escH_(x.tieu_de) + '</a></li>').join('');
  const noi = '<p class="crumb"><a href="../">Trang chủ</a> › <a href="./">Kiến thức bếp</a> › <a href="./#' + P.muc + '">' + escH_(TEN[P.muc]) + '</a></p>\n<article>\n<p class="tag">' + escH_(TEN[P.muc]) + '</p>\n<h1>' + escH_(P.title) + '</h1>\n<p class="meta">Trần Thị Kỹ · ' + ngayVN_(P.date) + '</p>\n\n' + P.html + '\n' +
    '<div class="note">' + (P.refs ? '<p><b>Mình tham khảo:</b> ' + escH_(P.refs) + '</p>' : '') + '<p>Kinh nghiệm và kiến thức bếp nhà, mình viết lại theo cách hiểu của mình – không thay lời khuyên của bác sĩ, chuyên gia dinh dưỡng. Thấy chỗ nào chưa đúng, các chị em nhắn mình sửa nhé.</p></div>\n' +
    (cung ? '<div class="more"><h2>Cùng chuyên mục</h2><ul>' + cung + '</ul></div>\n' : '') + '<div class="cta"><a class="btn" href="./">Xem mọi bài kiến thức</a><a class="btn ghost" href="../#dat-hang">Đặt món Cô Kỹ làm</a></div>\n</article>';
  const page = bepKhung_(S, css, P.title, P.desc, 'kien-thuc/' + P.slug + '.html', 'img/og/bepcoky.jpg', noi);
  // trang danh sách + kien-thuc.js (giống dung_kien_thuc.py)
  const the = MUC.map(m => { const ds = all.filter(x => x.muc === m[0]);
    return '<section id="' + m[0] + '"><h2>' + m[2] + ' ' + escH_(m[1]) + '</h2><p class="lead2">' + escH_(m[3]) + '</p>' + (ds.length ? '<div class="cards">' + ds.map(x => '<a class="card" href="' + x.slug + '.html">' + (x.anh ? '<img src="../img/kien-thuc/' + escH_(x.anh) + '" alt="" loading="lazy">' : '') + '<b>' + escH_(x.tieu_de) + '</b><span>' + escH_(x.tom_tat) + '</span></a>').join('') + '</div>' : '<p class="soon">Em đang tìm hiểu, sắp có bài các bác nhé.</p>') + '</section>'; }).join('');
  const chips = MUC.map(m => '<a href="#' + m[0] + '">' + m[2] + ' ' + escH_(m[1]) + '</a>').join('');
  const idx = bepKhung_(S, css, 'Kiến thức bếp', 'Kiến thức bếp nhà kể theo giọng Cô Kỹ: dụng cụ, an toàn thực phẩm, nguyên liệu, rượu bia, nước mắm, gia vị.', 'kien-thuc/', 'img/og/bepcoky.jpg',
    '<p class="crumb"><a href="../">Trang chủ</a> › Kiến thức bếp</p>\n<h1>Kiến thức bếp của Cô Kỹ</h1>\n<p class="lead2">Những điều em đọc, em hỏi, em thử rồi kể lại bằng giọng bếp nhà: dụng cụ, an toàn thực phẩm, nguyên liệu – và sắp tới là rượu, bia, nước mắm, gia vị.</p>\n<nav class="chips" aria-label="Chuyên mục">' + chips + '</nav>\n' + the);
  const pj = o => '{\n' + ['slug', 'tieu_de', 'muc', 'anh', 'tom_tat', 'ngay'].map(k => JSON.stringify(k) + ': ' + JSON.stringify(o[k] || '')).join(',\n') + '\n}';
  const kt = '/* Tự sinh bởi _cong-cu/dung_kien_thuc.py – đừng sửa tay, sửa bài trong kien-thuc/_nguon/ rồi chạy lại. */\nwindow.KIEN_THUC_MUC = ' +
    JSON.stringify(MUC.map(m => ({ k: m[0], t: m[1], ic: m[2] }))).replace(/","/g, '", "').replace(/":"/g, '": "').replace(/},\{/g, '}, {') + ';\nwindow.KIEN_THUC = [\n' + all.map(pj).join(',\n') + '\n];\n';
  const files = {}; files[S.dir + '/_nguon/' + P.slug + '.md'] = md; files[P.path] = page; files[S.dir + '/index.html'] = idx; files['kien-thuc.js'] = kt;
  const sm = ghRead_(S.repo, S.branch, 'sitemap.xml'); if (sm) files['sitemap.xml'] = sitemapPut_(sitemapPut_(sm, S.base + P.path, P.date), S.base + S.dir + '/', all[0].ngay > P.date ? all[0].ngay : P.date);
  return { files: files, page: page, update: !!mine };
}

// ---------- API cho ứng dụng ----------
// Xem trước: trả trang HTML của bài + danh sách tệp sẽ ghi + cảnh báo (không ghi gì)
function webPreview(id, o) {
  const P = webPrepare_(id, o), F = P.S.kind === 'bep' ? webFilesBep_(P) : webFilesNha_(P);
  return { html: F.page, url: P.url, path: P.path, slug: P.slug, title: P.title, desc: P.desc, files: Object.keys(F.files), warn: P.warn, update: F.update, words: P.words, repo: P.S.repo };
}
function webPublish(id, o) {
  const P = webPrepare_(id, o);
  if (P.warn.some(w => /cần nguồn|bị cắt/.test(w))) throw new Error(P.warn.filter(w => /cần nguồn|bị cắt/.test(w)).join(' '));
  if (!ghTok_()) throw new Error('Chưa nhập GitHub token (Kết nối › Đăng bài web).');
  const F = P.S.kind === 'bep' ? webFilesBep_(P) : webFilesNha_(P);
  const sha = ghCommit_(P.S.repo, P.S.branch, F.files, (F.update ? 'Sửa bài' : 'Bài mới') + ': ' + P.title + ' (La Bàn Kênh, ' + P.r.id + ')');
  const idea = withLock_(() => {
    const list = rows_('ideas'), r = list.find(x => x.id === id);
    r.web_url = P.url; r.web_at = new Date(); r.updated = new Date(); writeAll_('ideas', list);
    if (r.topic_id) { const ts = rows_('topics'), t = ts.find(x => x.id === r.topic_id); if (t) { t.web_url = P.url; t.updated = new Date(); writeAll_('topics', ts); } }
    return ideaOut_(r);
  });
  return { url: P.url, commit: sha, repo: P.S.repo, files: Object.keys(F.files), update: F.update, idea: idea };
}


// Dữ liệu khởi đầu (chỉ nạp khi tab channels còn trống)
const LBK_SEED = {
"channels": [
{
"key": "gm",
"handle": "@gieomamsuckhoe",
"name": "Gieo Mầm Sức Khỏe",
"role": "Kênh chính",
"website": "https://gieomamsuckhoe.com/",
"goal_long": 2,
"goal_shorts": 2,
"color": "#0F8A5F",
"mode": "dinh-huong",
"note": "Thân khoẻ – Tâm an – Trí sáng. Giọng Dũng. Ghi nguồn + mức bằng chứng; không ghi liều vi chất.",
"voice": "{\"speaker\": \"Dũng – \\\"người gieo hạt\\\": chia sẻ điều đã tìm hiểu, kiểm chứng; không phải nhân viên y tế, không nhận là chuyên gia.\", \"tone\": \"Khoa học dễ hiểu, bình tĩnh, có mức bằng chứng và nguồn; nói chung dùng \\\"ta\\\"; kết bằng một việc nhỏ làm được ngay.\", \"avoid\": \"Không cho liều thuốc/vi chất, không chẩn đoán, không hứa chữa khỏi, không giật tít sợ hãi.\", \"self\": \"mình\", \"aud\": [{\"id\": \"ban\", \"label\": \"bạn\", \"when\": \"mặc định – nói với một người xem\", \"kw\": []}, {\"id\": \"cac-ban\", \"label\": \"các bạn\", \"when\": \"mở đầu/kết, nói với nhiều người, người trẻ\", \"kw\": [\"cac ban\", \"nguoi tre\", \"sinh vien\"]}, {\"id\": \"ca-nha\", \"label\": \"cả nhà mình\", \"when\": \"chủ đề gia đình nhiều thế hệ, chăm sóc nhau trong nhà\", \"kw\": [\"ca nha\", \"gia dinh\", \"bo me\", \"vo chong\", \"nguoi nha\"]}, {\"id\": \"cac-bac\", \"label\": \"các bác, ông bà mình\", \"when\": \"chủ đề người cao tuổi\", \"kw\": [\"nguoi cao tuoi\", \"nguoi gia\", \"ong ba\", \"cac bac\", \"tuoi gia\", \"huu tri\"]}, {\"id\": \"cac-em\", \"label\": \"các em\", \"when\": \"chủ đề học sinh, thanh thiếu niên\", \"kw\": [\"hoc sinh\", \"tuoi teen\", \"thanh thieu nien\", \"cac em\", \"thi cu\", \"tuoi day thi\"]}]}"
},
{
"key": "bep",
"handle": "@bepcoky",
"name": "Bếp Cô Kỹ",
"role": "Kênh phụ",
"website": "https://bepcoky.com/",
"goal_long": 1,
"goal_shorts": 1,
"color": "#B5462E",
"mode": "dinh-huong",
"note": "Bếp của một người phụ nữ lo nội trợ và sức khỏe cả nhà. Cô Kỹ xưng \"mình\", trò chuyện – tâm sự với chị em nội trợ (gọi anh em / các cháu / các bạn tùy chủ đề). Món nhà + hiểu bếp, thử thật – nấu thật – chia sẻ thật.",
"voice": "{\"speaker\": \"Cô Kỹ – người phụ nữ của gia đình, lo nội trợ và chăm sức khỏe cho cả nhà; trò chuyện, tâm sự với những người nội trợ khác như người hàng xóm thân tình. \\\"Bếp Cô Kỹ\\\" là cách gọi căn bếp của chị, không phải quan hệ cô – cháu.\", \"self\": \"mình\", \"aud\": [{\"id\": \"chi-em\", \"label\": \"các chị em\", \"when\": \"mặc định – bếp núc, nội trợ, chăm nhà, sức khỏe gia đình\", \"kw\": []}, {\"id\": \"anh-em\", \"label\": \"các anh em\", \"when\": \"chủ đề cho đàn ông: rượu, bia, đồ nhắm, đồ nghề, phụ vợ vào bếp\", \"kw\": [\"anh em\", \"dan ong\", \"whisky\", \"ruou\", \"bia\", \"do nhau\", \"ruou bia\", \"do nham\", \"phu vo\", \"ong chong\", \"cac ong\", \"nuong than\"]}, {\"id\": \"cac-chau\", \"label\": \"các cháu\", \"when\": \"món cho trẻ, dạy trẻ vào bếp, ăn vặt tuổi học trò\", \"kw\": [\"cac chau\", \"tre em\", \"tre con\", \"cho be\", \"be an\", \"an dam\", \"hoc sinh\", \"tuoi hoc tro\", \"an vat\", \"day con\", \"cho con\"]}, {\"id\": \"cac-ban\", \"label\": \"các bạn\", \"when\": \"chung chung, người trẻ, người mới vào bếp, ở trọ, mới lập gia đình\", \"kw\": [\"cac ban\", \"nguoi moi\", \"moi vao bep\", \"sinh vien\", \"o tro\", \"moi cuoi\", \"nguoi tre\"]}], \"tone\": \"Ấm áp, thật, câu ngắn, như đang đứng bếp nói chuyện; chia sẻ điều mình đã làm, đã thử; nhận cái sai thẳng thắn; hỏi lại người xem (\\\"nhà các chị em làm thế nào?\\\"). Gọi đúng \\\"Cô Kỹ\\\" (dấu ngã) khi nhắc tên bếp.\", \"avoid\": \"Không xưng \\\"em\\\", không gọi \\\"các bác\\\", \\\"các mom\\\"; không dùng \\\"ông chủ\\\", \\\"con sen\\\", \\\"thợ làm\\\"; không kể chi tiết đời tư (quê quán, tuổi, chồng con cụ thể); không giọng dạy dỗ, không \\\"cô – cháu\\\" khi không phải chủ đề cho trẻ; không bịa trải nghiệm, số liệu.\"}"
},
{
"key": "hlv",
"handle": "@hlvthethao",
"name": "HLV Thể Thao",
"role": "Kênh phụ",
"website": "https://hlvsuckhoe.com/",
"goal_long": 1,
"goal_shorts": 1,
"color": "#1D4E9E",
"mode": "dinh-huong",
"note": "Hiểu Luật · Vào Sân · Tập an toàn. Đổi từ \"Pretty Tiny Melodies and Stories\" ngày 01/12/2026 (ID UCpIpKVMnunYRsrBDY4lpZhg); 27 bài hát cũ chờ chuyển về kênh cá nhân. Không cá cược, luật có ngày + nguồn liên đoàn, hình tự vẽ.",
"voice": "{\"speaker\": \"Dũng – người cùng tập, mê thể thao; không phải huấn luyện viên chuyên nghiệp.\", \"tone\": \"Rõ ràng, khích lệ, an toàn trước; luật ghi bản luật + ngày + nguồn liên đoàn; hình tự vẽ.\", \"avoid\": \"Không cá cược, không bài tập rủi ro cao không cảnh báo, không nhận là HLV/bác sĩ.\", \"self\": \"mình\", \"aud\": [{\"id\": \"ban\", \"label\": \"bạn\", \"when\": \"mặc định – nói với một người xem\", \"kw\": []}, {\"id\": \"cac-ban\", \"label\": \"các bạn\", \"when\": \"mở đầu/kết, nói với nhiều người, người trẻ\", \"kw\": [\"cac ban\", \"nguoi tre\", \"sinh vien\"]}, {\"id\": \"ca-nha\", \"label\": \"cả nhà mình\", \"when\": \"chủ đề gia đình nhiều thế hệ, chăm sóc nhau trong nhà\", \"kw\": [\"ca nha\", \"gia dinh\", \"bo me\", \"vo chong\", \"nguoi nha\"]}, {\"id\": \"cac-bac\", \"label\": \"các bác, ông bà mình\", \"when\": \"chủ đề người cao tuổi\", \"kw\": [\"nguoi cao tuoi\", \"nguoi gia\", \"ong ba\", \"cac bac\", \"tuoi gia\", \"huu tri\"]}, {\"id\": \"cac-em\", \"label\": \"các em\", \"when\": \"chủ đề học sinh, thanh thiếu niên\", \"kw\": [\"hoc sinh\", \"tuoi teen\", \"thanh thieu nien\", \"cac em\", \"thi cu\", \"tuoi day thi\"]}]}"
},
{
"key": "cn",
"handle": "@nguyenducdung1977",
"name": "Nguyễn Đức Dũng (cá nhân)",
"role": "Kênh cá nhân",
"website": "",
"goal_long": 0,
"goal_shorts": 0,
"color": "#6B4FA0",
"mode": "tu-do",
"note": "Sở thích, không định hướng chung: bài hát tự sáng tác (nghe khi lái xe), hướng dẫn sửa chữa. Không cảnh báo lệch hướng.",
"voice": "{\"speaker\": \"Dũng – kênh cá nhân, sở thích (bài hát tự sáng tác, sửa chữa, chuyến đi).\", \"self\": \"mình\", \"aud\": [{\"id\": \"cac-ban\", \"label\": \"các bạn\", \"when\": \"mặc định\", \"kw\": []}, {\"id\": \"ca-nha\", \"label\": \"cả nhà\", \"when\": \"bài hát/chuyện gia đình\", \"kw\": [\"gia dinh\", \"vo chong\", \"ca nha\"]}], \"tone\": \"Tự nhiên, vui, gần gũi.\", \"avoid\": \"Không bịa trải nghiệm.\"}"
}
],
"pillars": [
{
"key": "gm",
"pillar_id": "than",
"name": "Thân",
"desc": "Thân khỏe: giấc ngủ, vận động, sơ cứu – cơ thể vận hành, có bằng chứng",
"target_pct": 40,
"color": "#0F8A5F"
},
{
"key": "gm",
"pillar_id": "tam",
"name": "Tâm",
"desc": "Tâm an: thở, thiền, cảm xúc, căng thẳng",
"target_pct": 30,
"color": "#1F7280"
},
{
"key": "gm",
"pillar_id": "tri",
"name": "Trí",
"desc": "Trí sáng: hiểu khoa học, con số, kỹ năng an toàn trong nhà",
"target_pct": 30,
"color": "#F2A93B"
},
{
"key": "bep",
"pillar_id": "nau-lanh",
"name": "Nấu lành",
"desc": "Món nhà nấu đúng cách, giữ chất: hành phi, pate, món quen mâm cơm miền Bắc",
"target_pct": 30,
"color": "#C8352A"
},
{
"key": "bep",
"pillar_id": "chon-dung",
"name": "Chọn đúng",
"desc": "Hiểu bếp: dụng cụ, nguyên liệu, an toàn thực phẩm",
"target_pct": 30,
"color": "#B5501A"
},
{
"key": "bep",
"pillar_id": "mam-com",
"name": "Mâm cơm cả nhà",
"desc": "Mâm cơm gia đình, món theo mùa, lễ Tết, giỗ chạp",
"target_pct": 25,
"color": "#0F8A5F"
},
{
"key": "bep",
"pillar_id": "bi-mat",
"name": "Bí mật của…",
"desc": "Chuỗi \"Bí mật của…\" – chuyện đằng sau một món/một thứ trong bếp",
"target_pct": 15,
"color": "#2A1A14"
},
{
"key": "hlv",
"pillar_id": "tap-dung",
"name": "Tập đúng, an toàn",
"desc": "Khởi động, giãn cơ, sức mạnh, phòng chấn thương",
"target_pct": 30,
"color": "#1D4E9E"
},
{
"key": "hlv",
"pillar_id": "nhap-mon",
"name": "Vào sân cho người mới",
"desc": "Bơi, cầu lông, pickleball, golf, chạy – bắt đầu từ đâu",
"target_pct": 25,
"color": "#C8502A"
},
{
"key": "hlv",
"pillar_id": "hieu-luat",
"name": "Hiểu luật",
"desc": "Luật từng môn, ghi bản luật + ngày + nguồn liên đoàn",
"target_pct": 25,
"color": "#2E8B57"
},
{
"key": "hlv",
"pillar_id": "du-lieu",
"name": "Chạy bộ & số liệu tập",
"desc": "Nhịp tim, vùng tim, đồng hồ thể thao, kế hoạch tập",
"target_pct": 20,
"color": "#7A5AC8"
},
{
"key": "cn",
"pillar_id": "bai-hat",
"name": "Bài hát của Dũng",
"desc": "Bài tự sáng tác, nghe khi lái xe",
"target_pct": 0,
"color": "#6B4FA0"
},
{
"key": "cn",
"pillar_id": "sua-chua",
"name": "Hướng dẫn sửa chữa",
"desc": "Mẹo sửa đồ trong nhà – loại video nhiều xem nhất kênh",
"target_pct": 0,
"color": "#5A6475"
},
{
"key": "cn",
"pillar_id": "doi-song",
"name": "Sở thích & nhật ký",
"desc": "Chuyến đi, ghi chép, thử nghiệm",
"target_pct": 0,
"color": "#A8743F"
}
],
"topics": [
{
"id": "gm-001",
"key": "gm",
"pillar_id": "tri",
"title": "Gieo Mầm Sức Khỏe là gì? Người gieo \"viên thuốc\" hiểu biết",
"format": "dai",
"status": "giong",
"planned": "2026-12-08",
"web_url": "bai-viet/nguoi-gieo-vien-thuoc-hieu-biet.html",
"video_id": "",
"notes": "Video giới thiệu kênh – trailer đã có giọng Dũng mẫu A"
},
{
"id": "gm-002",
"key": "gm",
"pillar_id": "tam",
"title": "Một vòng thở 4–7–8 cùng tôi (60 giây)",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-07",
"web_url": "bai-viet/tho-4-7-8-truoc-khi-ngu.html",
"video_id": "",
"notes": "Chuỗi \"Căn phòng giấc ngủ\""
},
{
"id": "gm-003",
"key": "gm",
"pillar_id": "tam",
"title": "Thở 4–7–8 trước khi ngủ: làm đúng trong 2 phút",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-11",
"web_url": "bai-viet/tho-4-7-8-truoc-khi-ngu.html",
"video_id": "",
"notes": "Chuỗi \"Căn phòng giấc ngủ\""
},
{
"id": "gm-004",
"key": "gm",
"pillar_id": "than",
"title": "Cà phê sau 2 giờ chiều có làm mất ngủ?",
"format": "shorts",
"status": "y-tuong",
"planned": "2026-12-10",
"web_url": "",
"video_id": "",
"notes": "Chuỗi \"Căn phòng giấc ngủ\" – cần nguồn về thời gian bán thải caffeine"
},
{
"id": "gm-005",
"key": "gm",
"pillar_id": "than",
"title": "Vì sao hay tỉnh giấc lúc 2–3 giờ sáng?",
"format": "dai",
"status": "y-tuong",
"planned": "2026-12-15",
"web_url": "",
"video_id": "",
"notes": "Chuỗi \"Căn phòng giấc ngủ\" – viết bài web cùng lúc"
},
{
"id": "gm-006",
"key": "gm",
"pillar_id": "than",
"title": "Sơ cứu bỏng đúng cách: 20 phút nước mát",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-18",
"web_url": "bai-viet/so-cuu-bong-dung-cach.html",
"video_id": "",
"notes": ""
},
{
"id": "gm-007",
"key": "gm",
"pillar_id": "than",
"title": "3 điều KHÔNG làm khi bị bỏng",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-14",
"web_url": "bai-viet/so-cuu-bong-dung-cach.html",
"video_id": "",
"notes": "Cắt từ video dài sơ cứu bỏng"
},
{
"id": "gm-008",
"key": "gm",
"pillar_id": "than",
"title": "Ánh sáng buổi sáng và đồng hồ sinh học",
"format": "dai",
"status": "y-tuong",
"planned": "2026-12-22",
"web_url": "",
"video_id": "",
"notes": "Chuỗi \"Căn phòng giấc ngủ\""
},
{
"id": "gm-009",
"key": "gm",
"pillar_id": "tri",
"title": "Thoát nạn khi cháy chung cư: 5 quyết định trong 60 giây",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-25",
"web_url": "bai-viet/thoat-nan-chay-chung-cu.html",
"video_id": "",
"notes": ""
},
{
"id": "gm-010",
"key": "gm",
"pillar_id": "tri",
"title": "Bình chữa cháy: Kéo chốt – Hướng vòi – Bóp cò – Quét",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-17",
"web_url": "bai-viet/binh-chua-chay-trong-nha.html",
"video_id": "",
"notes": ""
},
{
"id": "gm-011",
"key": "gm",
"pillar_id": "tri",
"title": "Vòng xoắn Ulam: số nguyên tố có quy luật không?",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-29",
"web_url": "bai-viet/vong-xoan-ulam-so-nguyen-to.html",
"video_id": "",
"notes": ""
},
{
"id": "gm-012",
"key": "gm",
"pillar_id": "than",
"title": "Ngủ trưa bao lâu là vừa?",
"format": "shorts",
"status": "y-tuong",
"planned": "2026-12-21",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "gm-013",
"key": "gm",
"pillar_id": "tri",
"title": "Nổ khí gas hay nổ bình gas? Ngửi thấy mùi gas phải làm gì",
"format": "dai",
"status": "kich-ban",
"planned": "2027-01-01",
"web_url": "bai-viet/no-khi-gas-va-no-binh-gas.html",
"video_id": "",
"notes": ""
},
{
"id": "gm-014",
"key": "gm",
"pillar_id": "tam",
"title": "Căng thẳng có lúc giúp ta – khi nào thì hại?",
"format": "shorts",
"status": "y-tuong",
"planned": "2026-12-24",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "gm-015",
"key": "gm",
"pillar_id": "tri",
"title": "Một tế bào sống một ngày như thế nào?",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-05",
"web_url": "",
"video_id": "",
"notes": "Có thể dựng 3D"
},
{
"id": "gm-016",
"key": "gm",
"pillar_id": "tam",
"title": "Căng thẳng: hiểu để chung sống",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-08",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "bep-017",
"key": "bep",
"pillar_id": "chon-dung",
"title": "Rãnh trên lưỡi dao để làm gì?",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-09",
"web_url": "kien-thuc/ranh-tren-luoi-dao.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-018",
"key": "bep",
"pillar_id": "chon-dung",
"title": "Vo gạo: vo mấy lần là vừa?",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-12",
"web_url": "kien-thuc/vo-gao.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-019",
"key": "bep",
"pillar_id": "nau-lanh",
"title": "Hành phi giòn lâu: dầu nóng bao nhiêu thì thả?",
"format": "shorts",
"status": "y-tuong",
"planned": "2026-12-16",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "bep-020",
"key": "bep",
"pillar_id": "mam-com",
"title": "Kim chi nhà làm cho mùa đông",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-19",
"web_url": "kien-thuc/kim-chi-nha-lam.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-021",
"key": "bep",
"pillar_id": "chon-dung",
"title": "Miếng rửa chén: bao lâu thì nên thay?",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-23",
"web_url": "kien-thuc/mieng-rua-chen.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-022",
"key": "bep",
"pillar_id": "mam-com",
"title": "Thịt chưng mắm tép kiểu Hải Phòng",
"format": "dai",
"status": "nghien-cuu",
"planned": "2026-12-26",
"web_url": "",
"video_id": "",
"notes": "Món ruột – quay bếp thật, giọng Cô Kỹ"
},
{
"id": "bep-023",
"key": "bep",
"pillar_id": "chon-dung",
"title": "Chảo lồi giữa: vì sao và chữa thế nào",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-30",
"web_url": "kien-thuc/chao-loi-giua.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-024",
"key": "bep",
"pillar_id": "mam-com",
"title": "Ốc bươu nhồi thịt",
"format": "dai",
"status": "kich-ban",
"planned": "2027-01-02",
"web_url": "kien-thuc/oc-buou-nhoi.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-025",
"key": "bep",
"pillar_id": "bi-mat",
"title": "Bí mật của nhãn chai whisky (30 giây)",
"format": "shorts",
"status": "kich-ban",
"planned": "2027-01-06",
"web_url": "kien-thuc/doc-nhan-chai-whisky.html",
"video_id": "",
"notes": "Giới hạn độ tuổi nếu YouTube yêu cầu"
},
{
"id": "bep-026",
"key": "bep",
"pillar_id": "nau-lanh",
"title": "Hành phi giòn lâu, không đắng",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-09",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "bep-027",
"key": "bep",
"pillar_id": "chon-dung",
"title": "Gỏi cá: hiểu để tránh sán lá gan",
"format": "shorts",
"status": "kich-ban",
"planned": "2027-01-13",
"web_url": "kien-thuc/goi-ca-san-la-gan.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-028",
"key": "bep",
"pillar_id": "mam-com",
"title": "Chuẩn bị Tết từ tháng Chạp: lịch 4 tuần của Cô Kỹ",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-16",
"web_url": "",
"video_id": "",
"notes": "Tết Đinh Mùi 06/02/2027 – đăng trước giữa tháng 1"
},
{
"id": "bep-029",
"key": "bep",
"pillar_id": "bi-mat",
"title": "Bí mật của whisky: nhập môn 5 phút",
"format": "dai",
"status": "kich-ban",
"planned": "2027-01-23",
"web_url": "kien-thuc/whisky-la-gi.html",
"video_id": "",
"notes": ""
},
{
"id": "bep-030",
"key": "bep",
"pillar_id": "nau-lanh",
"title": "Pate gan nhà làm",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-30",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "hlv-031",
"key": "hlv",
"pillar_id": "tap-dung",
"title": "Khởi động & giãn cơ đúng cách: 8 phút trước khi vào sân",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-13",
"web_url": "bai-viet/khoi-dong-va-gian-co-dung-cach.html",
"video_id": "",
"notes": "Video mở màn kênh mới"
},
{
"id": "hlv-032",
"key": "hlv",
"pillar_id": "tap-dung",
"title": "Giãn tĩnh hay giãn động trước khi chạy?",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-10",
"web_url": "bai-viet/khoi-dong-va-gian-co-dung-cach.html",
"video_id": "",
"notes": ""
},
{
"id": "hlv-033",
"key": "hlv",
"pillar_id": "nhap-mon",
"title": "Bơi cho người mới: thở thế nào để không sặc",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-20",
"web_url": "bai-viet/boi-loi-cho-nguoi-moi.html",
"video_id": "",
"notes": ""
},
{
"id": "hlv-034",
"key": "hlv",
"pillar_id": "hieu-luat",
"title": "Việt vị: một hình là hiểu",
"format": "shorts",
"status": "kich-ban",
"planned": "2026-12-17",
"web_url": "bai-viet/bong-da-cho-nguoi-moi.html",
"video_id": "",
"notes": "Hình tự vẽ"
},
{
"id": "hlv-035",
"key": "hlv",
"pillar_id": "hieu-luat",
"title": "Luật bóng đá cho người mới: 7 điều xem là hiểu",
"format": "dai",
"status": "kich-ban",
"planned": "2026-12-27",
"web_url": "bai-viet/bong-da-cho-nguoi-moi.html",
"video_id": "",
"notes": "Ghi bản Luật IFAB đang áp dụng + ngày"
},
{
"id": "hlv-036",
"key": "hlv",
"pillar_id": "du-lieu",
"title": "Nhịp tim tối đa: công thức nào đáng tin?",
"format": "shorts",
"status": "y-tuong",
"planned": "2026-12-24",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "hlv-037",
"key": "hlv",
"pillar_id": "nhap-mon",
"title": "Pickleball là gì? Luật \"vùng bếp\" cho người mới",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-03",
"web_url": "",
"video_id": "",
"notes": "Nhà thi đấu chưa có bài – viết bài web cùng lúc"
},
{
"id": "hlv-038",
"key": "hlv",
"pillar_id": "tap-dung",
"title": "Chuột rút khi bơi: xử lý ngay thế nào",
"format": "shorts",
"status": "y-tuong",
"planned": "2026-12-31",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "hlv-039",
"key": "hlv",
"pillar_id": "du-lieu",
"title": "Chạy vùng tim 2: chậm mà tiến",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-10",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "hlv-040",
"key": "hlv",
"pillar_id": "hieu-luat",
"title": "Giao cầu lông thế nào là đúng luật?",
"format": "shorts",
"status": "y-tuong",
"planned": "2027-01-07",
"web_url": "",
"video_id": "",
"notes": "Luật BWF hiện hành, ghi ngày"
},
{
"id": "hlv-041",
"key": "hlv",
"pillar_id": "nhap-mon",
"title": "Golf cho người mới: bắt đầu từ đâu, tốn bao nhiêu",
"format": "dai",
"status": "kich-ban",
"planned": "2027-01-17",
"web_url": "bai-viet/golf-cho-nguoi-moi.html",
"video_id": "",
"notes": ""
},
{
"id": "hlv-042",
"key": "hlv",
"pillar_id": "tap-dung",
"title": "5 bài sức mạnh tại nhà cho người chạy bộ",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-24",
"web_url": "",
"video_id": "",
"notes": ""
},
{
"id": "hlv-043",
"key": "hlv",
"pillar_id": "du-lieu",
"title": "Đọc số liệu đồng hồ sau buổi chạy",
"format": "dai",
"status": "y-tuong",
"planned": "2027-01-31",
"web_url": "",
"video_id": "",
"notes": "Không quảng cáo thương hiệu"
},
{
"id": "cn-044",
"key": "cn",
"pillar_id": "bai-hat",
"title": "Chuyển 27 bài hát từ kênh \"Pretty Tiny Melodies and Stories\" về kênh này",
"format": "dai",
"status": "y-tuong",
"planned": "",
"web_url": "",
"video_id": "",
"notes": "Tải bản gốc → tải lên → danh sách phát \"Bài hát của Dũng\"; video cũ để Riêng tư"
},
{
"id": "cn-045",
"key": "cn",
"pillar_id": "bai-hat",
"title": "Danh sách phát \"Nghe khi lái xe\"",
"format": "dai",
"status": "y-tuong",
"planned": "",
"web_url": "",
"video_id": "",
"notes": "Gom bài tự sáng tác, xếp theo nhịp"
},
{
"id": "cn-046",
"key": "cn",
"pillar_id": "bai-hat",
"title": "Sáng tác bài hát cho người mới – cách tôi viết một bài",
"format": "dai",
"status": "y-tuong",
"planned": "",
"web_url": "https://hlvsuckhoe.com/bai-viet/sang-tac-bai-hat-cho-nguoi-moi.html",
"video_id": "",
"notes": ""
},
{
"id": "cn-047",
"key": "cn",
"pillar_id": "sua-chua",
"title": "Hướng dẫn sửa chữa tiếp theo (theo mạch video nhiều xem nhất)",
"format": "dai",
"status": "y-tuong",
"planned": "",
"web_url": "",
"video_id": "",
"notes": ""
}
]
};
