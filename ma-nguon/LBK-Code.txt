/**
 * ============================================================================
 *  LA BÀN KÊNH (LBK) – MÃ NGUỒN MỘT FILE cho Google Apps Script · bản 2026-12-01
 *  Ứng dụng: https://lbk.gieomamsuckhoe.com · Dự án RIÊNG, không dùng chung với MYT/QSK.
 * ============================================================================
 *  1. Tài khoản Google sở hữu các kênh › Google Sheet mới "LBK · La Bàn Kênh – Dữ liệu"
 *     › Tiện ích mở rộng › Apps Script › xoá Code.gs, dán toàn bộ file này, Lưu.
 *  2. ⚙ Project Settings › Script Properties › Add: YT_API_KEY = API key YouTube Data API v3.
 *     (Tuỳ chọn) GEMINI_API_KEY = key Gemini (aistudio.google.com) để Sổ ý tưởng nhờ AI đọc chữ + ảnh + đường dẫn.
 *  3. Chọn hàm thietLap › Run › cấp quyền (nạp 4 kênh, trụ cột, chủ đề mẫu; lịch lấy số 4 giờ/lần).
 *  4. Deploy › New deployment › Web app: Execute as "Me", Who has access "Anyone" › Deploy; mở Web app URL 1 lần.
 *  5. Chọn hàm layLienKetUngDung › Run › mở liên kết in trong Execution log. Không gửi liên kết cho ai.
 *  Sửa mã: Deploy › Manage deployments › ✏ › New version. Lộ mã: chạy doiMaTruyCap.
 *  Bản có Sổ ý tưởng cần thêm quyền Google Drive (lưu ảnh): sau khi dán mã mới, chạy hàm capQuyenSoYTuong một lần › Cho phép.
 */

/**
 * LA BÀN KÊNH (LBK) – phần 1: cấu trúc Sheet + thu thập số liệu kênh & video của chủ kênh.
 * Dự án Apps Script RIÊNG (không dùng chung với MYT/QSK), đặt trong tài khoản Google sở hữu các kênh.
 * Key: Script Properties › YT_API_KEY (YouTube Data API v3). Không ghi key vào mã.
 */
const LBK_TABS = {
  channels: ['key', 'handle', 'channel_id', 'name', 'role', 'website', 'goal_long', 'goal_shorts', 'color', 'mode', 'note', 'status'],
  snapshots: ['timestamp', 'key', 'views', 'subs', 'videos'],
  videos: ['key', 'video_id', 'published', 'title', 'duration_s', 'views', 'likes', 'comments', 'pillar_id', 'topic_id', 'web_url', 'updated'],
  pillars: ['key', 'pillar_id', 'name', 'desc', 'target_pct', 'color'],
  topics: ['id', 'key', 'pillar_id', 'title', 'format', 'status', 'planned', 'web_url', 'video_id', 'notes', 'updated'],
  video_daily: ['timestamp', 'video_id', 'key', 'age_h', 'views', 'likes', 'comments'], // giai đoạn B: video < 7 ngày tuổi
  refs: ['key', 'handle', 'channel_id', 'name', 'note'], // giai đoạn B: kênh đối chiếu (tùy chọn)
  ideas: ['id', 'created', 'text', 'links', 'images', 'key', 'pillar_id', 'format', 'kind', 'title', 'outline', 'reason', 'confidence', 'by', 'status', 'topic_id', 'updated'] // sổ ý tưởng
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
    const ACTIONS = { getAll, saveTopic, saveTopics, saveChannel, savePillars, tagVideo, collectNow, getIdeas, addIdea, updateIdea, reclassifyIdea };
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
    channels: rows_('channels').map(clean_), pillars: rows_('pillars').map(clean_), topics: rows_('topics').map(clean_),
    snapshots: snaps, videos: vids, video_daily: daily,
    meta: { last_collect: +P_().getProperty('LAST_COLLECT') || 0, sheet_url: ss_().getUrl(), shorts_max_s: LBK_SHORTS_MAX_S }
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
    ['handle', 'role', 'website', 'goal_long', 'goal_shorts', 'color', 'mode', 'note'].forEach(k => { if (f && f[k] !== undefined) c[k] = typeof f[k] === 'string' ? f[k].slice(0, 1000) : f[k]; });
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

function collectNow() { const msg = withLock_(() => collectAll()); return { msg: msg, data: getAll() }; }


/**
 * LA BÀN KÊNH (LBK) – phần 3: SỔ Ý TƯỞNG.
 * Ghi nhanh ý tưởng (chữ, ảnh, đường dẫn) → tự đề xuất kênh / trụ cột / dạng / tiêu đề → chuyển thành chủ đề.
 * - Phân loại theo luật chạy ngay trên ứng dụng (không cần key).
 * - Nếu có Script Property GEMINI_API_KEY (tuỳ chọn, tạo miễn phí ở aistudio.google.com): máy chủ nhờ Gemini
 *   đọc cả chữ, tiêu đề đường dẫn và ảnh để đề xuất chính xác hơn + dàn ý. GEMINI_MODEL mặc định gemini-flash-latest.
 * - Ảnh lưu vào thư mục Drive riêng "LBK – Ảnh sổ ý tưởng" (không chia sẻ), Sheet chỉ giữ ảnh nhỏ để xem nhanh.
 * Không xoá ý tưởng: "Bỏ" chỉ đổi trạng thái.
 */
// Chạy tay 1 lần sau khi dán mã mới: tạo tab ideas + thư mục ảnh, đồng thời bật hộp cấp quyền Drive.
function capQuyenSoYTuong() { ideaSheet_(); const f = ideaFolder_(); Logger.log('Sổ ý tưởng sẵn sàng. Ảnh lưu ở: ' + f.getUrl() + (P_().getProperty('GEMINI_API_KEY') ? ' · Có GEMINI_API_KEY: AI phân loại bật.' : ' · Chưa có GEMINI_API_KEY: phân loại theo luật.')); return 'OK'; }

const IDEA_STATUS = ['moi', 'da-chuyen', 'bo'];
const IDEA_KINDS = ['video', 'bai-web', 'ca-hai'];

function ideaSheet_() {
  let s = sh_('ideas');
  if (!s) {
    s = ss_().insertSheet('ideas');
    s.getRange(1, 1, 1, LBK_TABS.ideas.length).setValues([LBK_TABS.ideas]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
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

// Nhờ Gemini phân loại (nếu có key). imagesB64: [chuỗi base64 jpeg]. Trả null nếu không có key.
function aiClassify_(text, meta, imagesB64) {
  const key = P_().getProperty('GEMINI_API_KEY'); if (!key) return null;
  const model = P_().getProperty('GEMINI_MODEL') || 'gemini-flash-latest';
  const chans = rows_('channels'), pils = rows_('pillars'), tops = rows_('topics');
  const ctx = chans.map(c => {
    const P = pils.filter(p => p.key === c.key).map(p => '    - ' + p.pillar_id + ': ' + p.name + ' – ' + p.desc).join('\n');
    const T = tops.filter(t => t.key === c.key && t.status !== 'luu-tru').slice(-20).map(t => '    · ' + t.id + ' ' + t.title).join('\n');
    return '* Kênh ' + c.key + ' "' + c.name + '" (' + (c.mode === 'tu-do' ? 'tự do' : 'có định hướng') + (c.website ? ', có trang web ' + c.website : ', không có trang web') + '). Định hướng: ' + c.note +
      '\n  Trụ cột:\n' + (P || '    (chưa có)') + '\n  Chủ đề đã có:\n' + (T || '    (chưa có)');
  }).join('\n');
  const prompt = 'Bạn là biên tập viên giúp chủ kênh YouTube người Việt xếp ý tưởng mới vào đúng kênh.\n' +
    'CÁC KÊNH:\n' + ctx + '\n\nÝ TƯỞNG MỚI (chữ chủ kênh dán vào):\n"""' + String(text || '').slice(0, 4000) + '"""\n' +
    (meta.length ? 'ĐƯỜNG DẪN KÈM THEO:\n' + meta.map(m => '- ' + m.url + ' | ' + m.title + ' | ' + m.desc).join('\n') + '\n' : '') +
    (imagesB64.length ? 'Có ' + imagesB64.length + ' ảnh đính kèm (xem ảnh).\n' : '') +
    '\nYÊU CẦU: chọn MỘT kênh và MỘT trụ cột hợp nhất (pillar_id phải thuộc kênh đó). Tôn trọng định hướng kênh (kênh sức khoẻ cần bằng chứng, không cho liều thuốc/vi chất). ' +
    'Đề xuất dạng "dai" (video dài) hoặc "shorts"; kind "ca-hai" nếu nên làm cả bài web lẫn video (chỉ khi kênh có trang web), "video" hoặc "bai-web". ' +
    'Đặt tiêu đề tiếng Việt tự nhiên, rõ lợi ích, ≤ 90 ký tự, không giật tít. Viết dàn ý 3–6 ý ngắn để làm kịch bản/bài viết. ' +
    'Nếu gần trùng một chủ đề đã có thì ghi mã vào duplicate_of. Lý do ≤ 2 câu. confidence 0–1.\n' +
    'Trả JSON đúng mẫu: {"key":"","pillar_id":"","format":"dai","kind":"ca-hai","title":"","outline":[""],"reason":"","confidence":0.8,"duplicate_of":""}';
  const parts = [{ text: prompt }].concat(imagesB64.slice(0, 3).map(b => ({ inline_data: { mime_type: 'image/jpeg', data: b } })));
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: { responseMimeType: 'application/json', temperature: 0.2 } })
  });
  const j = JSON.parse(r.getContentText() || '{}');
  if (j.error) throw new Error('Gemini: ' + (j.error.message || r.getResponseCode()));
  const txt = (((j.candidates || [])[0] || {}).content || { parts: [] }).parts.map(p => p.text || '').join('');
  const a = JSON.parse(txt.replace(/^```(?:json)?|```$/g, '').trim());
  const ch = chans.find(c => c.key === a.key); if (!ch) throw new Error('Gemini trả kênh không có: ' + a.key);
  const P = pils.filter(p => p.key === a.key);
  return {
    key: a.key, pillar_id: P.some(p => p.pillar_id === a.pillar_id) ? a.pillar_id : ((P[0] || {}).pillar_id || ''),
    format: a.format === 'shorts' ? 'shorts' : 'dai',
    kind: IDEA_KINDS.indexOf(a.kind) >= 0 ? (a.kind !== 'video' && !ch.website ? 'video' : a.kind) : (ch.website ? 'ca-hai' : 'video'),
    title: String(a.title || '').slice(0, 120), outline: (a.outline || []).slice(0, 8).map(x => String(x).slice(0, 200)),
    reason: String(a.reason || '').slice(0, 400) + (a.duplicate_of ? ' ⚠ Gần trùng ' + a.duplicate_of + '.' : ''),
    confidence: Math.max(0, Math.min(1, +a.confidence || 0.6)), by: 'ai'
  };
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
  let s = Object.assign({ key: '', pillar_id: '', format: 'dai', kind: 'video', title: '', reason: '', confidence: 0, outline: [] }, o.sug || {}, { by: 'luat' });
  try { const a = aiClassify_(text, meta, imgs.map(x => x.b64)); if (a) s = a; } catch (e) { s.reason = (s.reason ? s.reason + ' ' : '') + '(AI chưa chạy được: ' + String(e.message).slice(0, 120) + ')'; }
  if (!s.title) s.title = ((meta[0] || {}).title || text.split('\n')[0] || 'Ý tưởng có ảnh').slice(0, 90);
  return withLock_(() => {
    ideaSheet_();
    const list = rows_('ideas');
    const n = list.reduce((m, x) => Math.max(m, +String(x.id).replace(/\D/g, '') || 0), 0) + 1;
    const row = {
      id: 'yt-' + ('000' + n).slice(-4), created: new Date(), text: text, links: JSON.stringify(meta), images: JSON.stringify(saved),
      key: s.key, pillar_id: s.pillar_id, format: s.format, kind: s.kind, title: s.title, outline: JSON.stringify(s.outline || []),
      reason: s.reason, confidence: s.confidence, by: s.by, status: 'moi', topic_id: '', updated: new Date()
    };
    append_('ideas', [row]);
    return ideaOut_(row);
  });
}

function updateIdea(id, f) {
  return withLock_(() => {
    const list = rows_('ideas'), r = list.find(x => x.id === id); if (!r) throw new Error('Không thấy ý tưởng ' + id);
    ['key', 'pillar_id', 'format', 'kind', 'title', 'status', 'topic_id', 'text'].forEach(k => { if (f && f[k] !== undefined) r[k] = String(f[k]).slice(0, 8000); });
    if (IDEA_STATUS.indexOf(r.status) < 0) r.status = 'moi';
    r.updated = new Date(); writeAll_('ideas', list); return ideaOut_(r);
  });
}

// Nhờ AI xem lại một ý tưởng đã lưu (dùng lại ảnh trong Drive)
function reclassifyIdea(id) {
  const r0 = rows_('ideas').find(x => x.id === id); if (!r0) throw new Error('Không thấy ý tưởng ' + id);
  if (!P_().getProperty('GEMINI_API_KEY')) throw new Error('Chưa có GEMINI_API_KEY trong Script Properties.');
  let imgs = []; try { imgs = JSON.parse(r0.images || '[]'); } catch (e) { }
  const b64 = imgs.slice(0, 3).map(im => { try { return Utilities.base64Encode(DriveApp.getFileById(im.id).getBlob().getBytes()); } catch (e) { return null; } }).filter(Boolean);
  let meta = []; try { meta = JSON.parse(r0.links || '[]'); } catch (e) { }
  const a = aiClassify_(r0.text, meta, b64);
  return withLock_(() => {
    const list = rows_('ideas'), r = list.find(x => x.id === id);
    Object.assign(r, { key: a.key, pillar_id: a.pillar_id, format: a.format, kind: a.kind, title: a.title, outline: JSON.stringify(a.outline), reason: a.reason, confidence: a.confidence, by: 'ai', updated: new Date() });
    writeAll_('ideas', list); return ideaOut_(r);
  });
}

// Gọi từ saveTopic khi chủ đề được tạo từ một ý tưởng (đã ở trong khoá)
function markIdeaTopic_(ideaId, topicId) {
  if (!sh_('ideas')) return;
  const list = rows_('ideas'), r = list.find(x => x.id === ideaId); if (!r) return;
  r.status = 'da-chuyen'; r.topic_id = topicId; r.updated = new Date(); writeAll_('ideas', list);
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
"note": "Thân khoẻ – Tâm an – Trí sáng. Giọng Dũng. Ghi nguồn + mức bằng chứng; không ghi liều vi chất."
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
"note": "Căn bếp nhỏ ở Hải Phòng, giọng Cô Kỹ. Món nhà + hiểu bếp."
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
"note": "Hiểu Luật · Vào Sân · Tập an toàn. Đổi từ \"Pretty Tiny Melodies and Stories\" ngày 01/12/2026 (ID UCpIpKVMnunYRsrBDY4lpZhg); 27 bài hát cũ chờ chuyển về kênh cá nhân. Không cá cược, luật có ngày + nguồn liên đoàn, hình tự vẽ."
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
"note": "Sở thích, không định hướng chung: bài hát tự sáng tác (nghe khi lái xe), hướng dẫn sửa chữa. Không cảnh báo lệch hướng."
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
"desc": "Món nhà Cô Kỹ nấu đúng cách: hành phi, pate, món ruột Hải Phòng",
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
