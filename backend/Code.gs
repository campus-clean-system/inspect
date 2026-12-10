/**
 * 校園環境整潔登記系統 — Google 試算表後端（Google Apps Script）
 * ------------------------------------------------------------------
 * 安裝步驟請看「部署說明」。簡單說：
 *   1. 在雲端硬碟建一個資料夾，放入網頁檔「校園環境整潔登記.html」，並在同一個資料夾建立 Google 試算表
 *   2. 試算表 → 擴充功能 → Apps Script → 把這個檔案整份貼到 Code.gs
 *   3. 執行一次 setup → 部署 → 新增部署作業 → 網頁應用程式
 * 以後更新功能：把新的「校園環境整潔登記.html」上傳到同一個資料夾即可（系統會用最新的那個），不用重新部署。
 *
 * 試算表會有這些工作表：
 *   登記紀錄   每次登記一列（系統自動寫入，可以直接在這裡查、篩選、做樞紐分析）
 *   勸導單紀錄 每開立一張勸導單一列
 *   掃區對照表 每學期更新：部別、班級、掃區名稱…（可直接在這裡修改，網頁按「重新讀取」就會套用）
 *   設定       目前的學期名稱、扣分規則
 *   扣分總表_學期  自動產生：所有班級 × 每個有扣分的日期，最右邊是每班合計、最下面是每天合計（每學期一張）
 *   扣分明細_學期  自動產生：每一筆扣分一列（日期、班級、項目、內容、扣分）
 *   （這兩張由系統依「設定」裡的扣分規則自動計算，請不要手動修改；直接改了「登記紀錄」的話，
 *     用選單「環境巡檢 → 重新計算扣分總表」更新）
 */


var SHEET_REC = '登記紀錄';
var SHEET_ZONE = '掃區對照表';
var SHEET_SET = '設定';
var SHEET_NOTICE = '勸導單紀錄';
var SHEET_SCORE = '扣分總表';
var SHEET_DETAIL = '扣分明細';
var NOTICE_HEAD = ['編號', '開單日期', '學期', '部別', '班級', '掃區', '問題', '問題代碼', '發生日期', '觸發紀錄', '觸發日期', '檢查人', '開立時間', '勸導單內容'];
var DETAIL_HEAD = ['日期', '時段', '部別', '班級', '項目', '內容', '扣分'];
var REC_HEAD = ['編號', '日期', '學期', '部別', '班級', '掃區', '廣播簡稱', '位置', '問題類型', '垃圾種類', '自訂常用語', '其他說明', '廣播文字', '檢查人', '登記時間', '時段'];
var ZONE_HEAD = ['部別', '班級', '掃區名稱', '廣播簡稱', '類型', '說明', '自訂位置'];
var ISSUE = { trash: '人為垃圾', leaf: '落葉累積過多', bin: '垃圾桶已滿', dust: '邊角積灰', food: '食物殘渣', other: '其他' };
var TYPE = { toilet: '廁所', stair: '樓梯', yard: '庭院', hall: '走廊', office: '處室', sink: '洗手台', pantry: '茶水間', elevator: '電梯前', gym: '行健館', other: '其他' };

/* ---------------- 網頁 ---------------- */
function doGet() {
  return HtmlService.createHtmlOutput(appHtml_())
    .setTitle(CONFIG.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    // 加入主畫面時以獨立 App 開啟（不與 Safari 共用登入狀態，避免多個 Google 帳號造成的 /u/1 轉址）
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes');
}

/* ---------------- 更新試算表程式（不需檔案包） ----------------
 * 從 GitHub Pages 下載最新的通用程式（不含學校資料），驗證檢查碼後存進這份程式自己的儲存區（Script Properties），
 * 之後每次執行都先載入儲存區裡較新的版本（見檔案最後的「載入雲端更新的版本」）。
 * 不改寫 Apps Script 專案、不需要 Apps Script API，所以不受「試算表內建的 Google Cloud 專案沒有啟用 Apps Script API」限制。
 * 學校設定（School 檔）、網頁檔、資料都不動；網址不變。部署工具裝上更新的程式時，儲存區裡較舊的版本自動失效。 */
var UPDATE_BASE = 'https://campus-clean-system.github.io/inspect/backend/';
// 標記字串拆開寫，免得通用程式本身也含有標記（下載後的檢查靠這個判斷有沒有夾帶學校設定）
var SCHOOL_START_ = '/* ===== 學校' + '設定開始', SCHOOL_END_ = '/* ===== 學校' + '設定結束 ===== */';
var OV_CHUNK_ = 2500;   // 每段字數：Script Properties 每個值上限 9KB，中文一字最多 3 位元組
function menuUpdateProgram() {
  var ui = SpreadsheetApp.getUi();
  var m = latestProgram_();
  if (m.error) { ui.alert('無法取得最新版本資訊', m.error, ui.ButtonSet.OK); return; }
  if (String(m.build) <= String(CODE_BUILD)) { ui.alert('已是最新版本', '試算表程式目前是 ' + CODE_BUILD + '，不需要更新。', ui.ButtonSet.OK); return; }
  var ok = ui.alert('更新試算表程式', '目前版本：' + CODE_BUILD + '\n最新版本：' + m.build + '\n\n只會更換程式，登記資料、網址、存取密碼與學校設定都不變。要更新嗎？', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  var r = updateProgram_(m);
  if (r.error) ui.alert('更新失敗', r.error, ui.ButtonSet.OK);
  else { autoLog_('手動更新：' + CODE_BUILD + ' → ' + m.build); ui.alert('更新完成', '試算表程式已更新為 ' + m.build + '。使用者重新開啟網頁即可。', ui.ButtonSet.OK); }
}
function latestProgram_() {
  try {
    var res = UrlFetchApp.fetch(UPDATE_BASE + 'manifest.json?t=' + Date.now(), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return { error: '連不上更新網站（' + res.getResponseCode() + '），請稍後再試。' };
    var m = JSON.parse(res.getContentText());
    if (!m || !m.build || !m.code || !m.sha256) return { error: '更新資訊格式不正確。' };
    return m;
  } catch (e) { return { error: '連不上更新網站：' + e.message }; }
}
function hex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
/** 儲存區的狀態：cur／prev 是 'a'、'b' 或 ''（'' 表示用部署時裝的版本） */
function ovState_(p) {
  var meta = function (slot) { try { return slot ? JSON.parse(p['ov_' + slot] || 'null') : null; } catch (e) { return null; } };
  return { cur: p.ovCur || '', prev: p.ovPrev || '', meta: meta };
}
function updateProgram_(m) {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return { error: '系統忙碌中，請稍後再試。' };
  try {
    var store = PropertiesService.getScriptProperties(), p = store.getProperties(), done = null;
    try { done = JSON.parse(p.lastUpdate || 'null'); } catch (x) {}
    // 好幾支手機同時觸發自動更新：排在後面的不必再換一次
    if (done && done.build === String(m.build) && Date.now() - done.at < 15 * 60000) return { ok: true, already: true };
    var res = UrlFetchApp.fetch(UPDATE_BASE + m.code + '?t=' + Date.now(), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return { error: '下載新版程式失敗（' + res.getResponseCode() + '）。' };
    var code = res.getContentText();
    var digest = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, code, Utilities.Charset.UTF_8));
    if (digest !== String(m.sha256).toLowerCase()) return { error: '下載的程式不完整（檢查碼不符），請稍後再試。' };
    if (code.indexOf('function doPost') < 0 || code.indexOf(SCHOOL_START_) >= 0 || /var CONFIG = \{/.test(code)) return { error: '下載的程式內容不正確，已停止更新。' };
    if (code.indexOf('var CODE_BUILD' + " = '" + m.build + "'") < 0) return { error: '下載的程式版本和更新資訊不一致，已停止更新。' };   // 字串拆開寫，免得被當成版本號那一行
    try { new Function(code); } catch (x) { return { error: '下載的程式無法執行（' + x.message + '），已停止更新。' }; }   // 只檢查語法，不執行
    var st = ovState_(p), slot = st.cur === 'a' ? 'b' : 'a', n = Math.ceil(code.length / OV_CHUNK_), w = {};
    for (var i = 0; i < n; i++) w['ov_' + slot + '_' + i] = code.slice(i * OV_CHUNK_, (i + 1) * OV_CHUNK_);
    w['ov_' + slot] = JSON.stringify({ build: String(m.build), n: n, len: code.length, sha256: digest, at: Date.now() });
    store.setProperties(w);
    Object.keys(p).forEach(function (k) {   // 清掉這個位置上一版多出來的段落
      var mm = k.match(/^ov_([ab])_(\d+)$/); if (mm && mm[1] === slot && Number(mm[2]) >= n) store.deleteProperty(k);
    });
    store.setProperties({ ovCur: slot, ovPrev: st.cur, lastUpdate: JSON.stringify({ build: String(m.build), at: Date.now() }),
      rollback: JSON.stringify({ fromBuild: String(m.build), toBuild: String(CODE_BUILD) }) });
    store.deleteProperty('skipBuild'); store.deleteProperty('ovError');
    return { ok: true, slot: slot };
  } catch (e) {
    return { error: e.message };
  } finally { lock.releaseLock(); }
}

/* ---------------- 手機開啟網址與 QR 碼 ----------------
 * 系統代碼（部署 ID）由外部網址版網頁（apiGetSchool）或部署工具的自我檢查（apiSelfCheck）告訴我們，存在 Script Properties；
 * 選單顯示 GitHub 網址，並可在新分頁開啟可列印的 QR 碼（網頁網址加上 #qr）。網址不含存取密碼。 */
var WEB_BASE_ = 'https://campus-clean-system.github.io/inspect/';
function rememberWebId_(id) {
  id = String(id || '');
  if (!/^[A-Za-z0-9_-]{20,}$/.test(id)) return;
  try { var st = PropertiesService.getScriptProperties(); if (st.getProperty('webId') !== id) st.setProperty('webId', id); } catch (e) {}
}
function webLink_() {
  var id = '';
  try { id = PropertiesService.getScriptProperties().getProperty('webId') || ''; } catch (e) {}
  if (!id) { try { var m = String(ScriptApp.getService().getUrl() || '').match(/\/s\/([A-Za-z0-9_-]{20,})\/exec/); if (m) id = m[1]; } catch (e) {} }
  return id ? WEB_BASE_ + '?s=' + id : '';
}
function menuShowQr() {
  var ui = SpreadsheetApp.getUi(), link = webLink_();
  if (!link) { ui.alert('還不知道手機開啟網址', '請用部署工具執行一次「部署或更新」，或請任一支已連線的手機打開系統網頁一次，之後這裡就會顯示。', ui.ButtonSet.OK); return; }
  var esc = function (x) { return String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;'); };
  var html = '<div style="font-family:sans-serif;font-size:14px;line-height:1.6;color:#222">'
    + '<p style="margin:0 0 6px">手機開啟網址（不含存取密碼，密碼請另外告知）：</p>'
    + '<input value="' + esc(link) + '" readonly onclick="this.select()" style="width:100%;box-sizing:border-box;font-size:13px;padding:6px">'
    + '<p style="margin:14px 0 6px"><a href="' + esc(link + '#qr') + '" target="_blank" rel="noopener" style="display:inline-block;background:#1f5f4a;color:#fff;padding:9px 16px;border-radius:8px;text-decoration:none">顯示 QR 碼（可列印）</a></p>'
    + '<p style="margin:0;color:#666">QR 碼會在新分頁開啟，可以直接給手機掃描或列印張貼；也可以把上面的網址傳給檢查人。</p></div>';
  ui.showModalDialog(HtmlService.createHtmlOutput(html).setWidth(480).setHeight(250), '手機開啟網址與 QR 碼');
}

/** 還原成上一次「更新試算表程式」（手動或自動）之前的版本；還原掉的版本之後不會再自動裝回 */
function rollbackProgram_() {
  var lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return { error: '系統忙碌中，請稍後再試。' };
  try {
    var store = PropertiesService.getScriptProperties(), p = store.getProperties(), rb = null;
    try { rb = JSON.parse(p.rollback || 'null'); } catch (x) {}
    if (!rb || !p.ovCur) return { error: '沒有可以還原的紀錄。' };
    var st = ovState_(p), cm = st.meta(st.cur);
    if (!cm || cm.build !== rb.fromBuild) return { error: '更新之後系統又有其他變動，無法在這裡還原；請改用部署工具執行「部署或更新」。' };
    if (String(CODE_BUILD) !== cm.build) return { error: '目前執行的是部署工具裝上的版本（' + CODE_BUILD + '），沒有可以還原的雲端更新。' };
    store.setProperties({ ovCur: st.prev, ovPrev: '', skipBuild: rb.fromBuild });
    store.deleteProperty('rollback'); store.deleteProperty('lastUpdate');
    return { ok: true, build: rb.toBuild, skipped: rb.fromBuild };
  } catch (e) {
    return { error: e.message };
  } finally { lock.releaseLock(); }
}
function menuRollbackProgram() {
  var ui = SpreadsheetApp.getUi(), rb = null, p = PropertiesService.getScriptProperties().getProperties();
  try { rb = JSON.parse(p.rollback || 'null'); } catch (e) {}
  if (!rb || !p.ovCur) { ui.alert('沒有可以還原的版本', '「還原上一版」只能退回由「更新試算表程式」或自動更新換上的版本，目前沒有這樣的紀錄。', ui.ButtonSet.OK); return; }
  var ok = ui.alert('還原上一版', '目前版本：' + rb.fromBuild + '\n還原為：' + rb.toBuild + '\n\n只會更換程式，登記資料、網址、存取密碼與學校設定都不變。還原後，自動更新會略過 ' + rb.fromBuild + '，等有更新的版本才會再自動更新。要還原嗎？', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  var r = rollbackProgram_();
  if (r.error) { ui.alert('還原失敗', r.error, ui.ButtonSet.OK); return; }
  autoLog_('已還原為 ' + r.build + '（自動更新會略過 ' + r.skipped + '）');
  ui.alert('還原完成', '試算表程式已還原為 ' + r.build + '。使用者重新開啟網頁即可。', ui.ButtonSet.OK);
}

/* ---------------- 自動更新 ----------------
 * 外部網址版的網頁發現 GitHub 上有較新的試算表程式時，會在背景呼叫 apiAutoUpdate，由試算表程式以擁有者的權限自行更新。
 * 防護：「設定」工作表的「自動更新」改成「關閉」即停用；版本資訊的 manualSince（大改版）以前的系統仍需手動；10 分鐘內只試一次；
 * 結果寫在「設定」工作表的「程式更新紀錄」；選單「還原上一版」可退回，退回的版本不會再自動裝回。 */
var AUTO_KEY_ = '自動更新', AUTO_LOG_ = '程式更新紀錄';
function autoUpdateOn_() {
  var sh = setSheet_(), v = sh.getDataRange().getDisplayValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === AUTO_KEY_) return !/關|停|否|off|no/i.test(String(v[i][1] || ''));
  var r = sh.getLastRow() + 1;   // 還沒有這一列：補上（預設開啟），讓管理者看得到、改得到
  sh.getRange(r, 1, 1, 2).setValues([[AUTO_KEY_, '開啟']]);
  try { sh.getRange(r, 2).setNote('改成「關閉」即停止自動更新；仍可從選單「環境巡檢 → 更新試算表程式」手動更新。'); } catch (e) {}
  return true;
}
function autoLog_(text) {
  try { setSetting_(AUTO_LOG_, Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy/MM/dd HH:mm') + ' ' + text); } catch (e) {}
}
function apiAutoUpdate(pin) {
  var e = check_(pin); if (e) return e;
  if (!autoUpdateOn_()) return { skipped: 'off' };
  var cache = CacheService.getScriptCache();
  if (cache.get('autoUpdateTry')) return { skipped: 'recent' };
  cache.put('autoUpdateTry', '1', 600);
  var m = latestProgram_();
  if (m.error) return { error: m.error };
  if (String(m.build) <= String(CODE_BUILD)) return { upToDate: true, build: String(CODE_BUILD) };
  if (m.manualSince && String(CODE_BUILD) < String(m.manualSince)) return { skipped: 'manual', build: m.build };   // 大改版：要在選單手動更新一次
  var skip = PropertiesService.getScriptProperties().getProperty('skipBuild');
  if (skip && String(m.build) <= skip) return { skipped: 'rolledBack', build: m.build };
  var r = updateProgram_(m);
  if (r.error) { autoLog_('自動更新到 ' + m.build + ' 失敗：' + r.error); return r; }
  if (!r.already) autoLog_('自動更新：' + CODE_BUILD + ' → ' + m.build);
  return { ok: true, build: m.build, already: !!r.already };
}

var SELF_SCOPES_ = ['spreadsheets', 'drive', 'script.container.ui', 'script.external_request'].map(function (x) { return 'https://www.googleapis.com/auth/' + x; });
/** 部署工具完成前的自我檢查：試算表、程式儲存區（自動更新用）、連到 GitHub 更新網站，三項都要通過 */
function apiSelfCheck(pin, webId) {
  var e = check_(pin); if (e) return e;
  rememberWebId_(webId);
  var r = { ok: false, build: String(CODE_BUILD), sheet: false, store: false, fetch: false };
  try { setSheet_(); autoUpdateOn_(); r.sheet = true; } catch (x) { r.sheetMsg = String(x && x.message || x); }
  try {
    var st = PropertiesService.getScriptProperties(), k = 'selfCheck', v = String(Date.now());
    st.setProperty(k, v); r.store = st.getProperty(k) === v; st.deleteProperty(k);
  } catch (x) { r.storeMsg = String(x && x.message || x); }
  try {   // 列出沒授權到的權限（Google 授權畫面可以只勾部分）
    var info = ScriptApp.getAuthorizationInfo(ScriptApp.AuthMode.FULL), got = info.getAuthorizedScopes ? info.getAuthorizedScopes() : null;
    if (got) r.missing = SELF_SCOPES_.filter(function (x) { return got.indexOf(x) < 0; });
  } catch (x) {}
  var m = latestProgram_(); r.fetch = !m.error; if (m.error) r.fetchMsg = m.error;
  var G = typeof globalThis !== 'undefined' ? globalThis : Function('return this')();
  if (G.__campusOverlayError) r.overlayError = G.__campusOverlayError;
  r.ok = r.sheet && r.store && r.fetch;
  return r;
}

/* ---------------- 網頁（放在 Google 以外的網址）呼叫試算表程式的介面 ----------------
 * 網頁以 POST 送來 JSON：{fn: 函式名稱, args: [存取密碼, ...]}，回傳 JSON：{result: …} 或 {__error: 訊息}。
 * 這條路不經過 Google 登入，手機登入哪個（或幾個）Google 帳號都不影響。只開放下列函式；存取密碼照樣由各函式檢查。 */
var API_VERSION = 1;
var API_FNS_ = {
  apiHello: apiHello, apiInfo: apiInfo, apiGetSchool: apiGetSchool,
  apiGetZones: apiGetZones, apiSeedZones: apiSeedZones, apiSaveZones: apiSaveZones,
  apiList: apiList, apiAdd: apiAdd, apiDelete: apiDelete,
  apiListNotices: apiListNotices, apiAddNotice: apiAddNotice, apiDeleteNotice: apiDeleteNotice,
  apiGetRules: apiGetRules, apiSaveRules: apiSaveRules, apiGetSettings: apiGetSettings, apiSaveSettings: apiSaveSettings,
  apiRefreshScores: apiRefreshScores, apiWriteLedger: apiWriteLedger, apiAutoUpdate: apiAutoUpdate, apiSelfCheck: apiSelfCheck
};
function doPost(e) {
  var out;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = API_FNS_.hasOwnProperty(body.fn) ? API_FNS_[body.fn] : null;
    if (!fn) throw new Error('不支援的操作：' + body.fn);
    var r = fn.apply(null, Array.isArray(body.args) ? body.args : []);
    out = { result: r === undefined ? null : r };
  } catch (err) {
    out = { __error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
/** 不需密碼：網頁第一次連線時確認連得上、要不要密碼，並顯示校名 */
function apiHello() {
  return { ok: true, api: API_VERSION, build: CODE_BUILD, title: CONFIG.TITLE, needPin: !!CONFIG.PIN };
}
/** 學校資料（平面圖等）：從專案裡的網頁檔取出，讓放在外部的網頁不必內含任何學校資料 */
function apiGetSchool(pin, webId) {
  var e = check_(pin); if (e) return e;
  rememberWebId_(webId);   // 網頁告訴我們它用的系統代碼：試算表選單「手機開啟網址與 QR 碼」要用
  var map = null, m = appHtml_().match(/window\.MAP_DEFAULT = ([\s\S]*?);<\/script>/);
  if (m) { try { map = JSON.parse(m[1]); } catch (x) {} }
  return { title: CONFIG.TITLE, build: CODE_BUILD, map: map };
}

/** 網頁內容：優先用資料夾裡最新的網頁檔；沒有的話用專案裡的 Index.html；都沒有就顯示說明 */
function appHtml_() {
  var f = CONFIG.APP_SOURCE === 'project' ? null : appFile_();   // 部署工具部署的系統：網頁就在專案裡，不讀雲端硬碟
  if (f) return f.getBlob().getDataAsString('UTF-8');
  try { return HtmlService.createHtmlOutputFromFile('Index').getContent(); } catch (e) {}
  return '<!DOCTYPE html><html><body style="font-family:sans-serif;padding:24px;line-height:1.7">' +
    '<h2>找不到網頁檔</h2><p>請把「' + CONFIG.APP_FILE + '」上傳到和試算表「' + ss_().getName() + '」同一個雲端硬碟資料夾，再重新整理這個頁面。</p></body></html>';
}

var APP_FILE_ERR = null;   // 讀雲端硬碟失敗的原因（通常是授權時沒有勾選雲端硬碟權限）
function appFile_() {
  var best = null;
  APP_FILE_ERR = null;
  try {
    var parents = DriveApp.getFileById(ss_().getId()).getParents();
    while (parents.hasNext()) {
      var it = parents.next().getFilesByName(CONFIG.APP_FILE);
      while (it.hasNext()) {
        var f = it.next();
        if (!f.isTrashed() && (!best || f.getLastUpdated() > best.getLastUpdated())) best = f;
      }
    }
  } catch (e) { APP_FILE_ERR = e; }
  return best;
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('環境巡檢')
    .addItem('手機開啟網址與 QR 碼', 'menuShowQr')
    .addSeparator()
    .addItem('建立／檢查工作表', 'setup')
    .addItem('重新計算扣分總表', 'menuRefreshScores')
    .addSeparator()
    .addItem('更新試算表程式', 'menuUpdateProgram')
    .addItem('還原上一版', 'menuRollbackProgram')
    .addToUi();
  try { autoUpdateOn_(); } catch (e) {}   // 「設定」工作表補上「自動更新」這一列
  // 有新的登記還沒算進扣分總表時，打開試算表就順便更新
  try {
    var lock = LockService.getScriptLock();
    if (lock.tryLock(5000)) { try { refreshScores_(false); } finally { lock.releaseLock(); } }
  } catch (e) {}
}

function menuRefreshScores() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { refreshScores_(true); } finally { lock.releaseLock(); }
  try { SpreadsheetApp.getActiveSpreadsheet().toast('扣分總表、扣分明細已更新'); } catch (e) {}
}

/** 第一次使用時執行一次（之後重複執行也沒關係）。執行紀錄會顯示有沒有找到網頁檔 */
function setup() {
  var PERM = '授權時請把權限全部勾選（勾最上面的「全選」），再重新執行 setup。';
  // Google 的授權畫面可以只勾部分權限，之後執行也不會再主動詢問：缺任何一項就停下來、重新顯示權限清單
  if (typeof ScriptApp !== 'undefined' && ScriptApp.requireAllScopes && ScriptApp.AuthMode) ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  try {
    recSheet_();
    noticeSheet_();
    zoneSheet_();
    setSheet_();
    autoUpdateOn_();
  } catch (err) {
    throw new Error('沒有試算表的權限：' + PERM + '（' + err.message + '）');
  }
  try { ensureZones_(); } catch (err) { Logger.log('「掃區對照表」暫時無法補上：' + err); }
  // 新試算表內建的空白「工作表1」用不到，刪掉免得混淆
  ['工作表1', 'Sheet1', '工作表 1'].forEach(function (n) {
    var sh = ss_().getSheetByName(n);
    if (sh && sh.getLastRow() === 0 && ss_().getSheets().length > 1) ss_().deleteSheet(sh);
  });
  // 掃區表已在上面補齊；學期確定後就建立扣分總表
  if (currentTerm_()) { try { refreshScores_(true); } catch (err) { Logger.log('扣分總表暫時無法建立：' + err); } }
  else markScores_('');
  if (CONFIG.APP_SOURCE === 'project') { Logger.log('完成。權限都已授權，網頁使用專案內的 Index.html。'); return '完成'; }
  var f = appFile_();
  var msg = f ? '完成。找到網頁檔「' + f.getName() + '」（更新時間：' + Utilities.formatDate(f.getLastUpdated(), CONFIG.TIMEZONE, 'yyyy/MM/dd HH:mm') + '）'
          : APP_FILE_ERR ? '還差一步：讀不到雲端硬碟（' + APP_FILE_ERR.message + '）。可能是授權時沒有勾選雲端硬碟的權限，' + PERM
          : '完成，但還沒找到網頁檔：請把「' + CONFIG.APP_FILE + '」上傳到和這份試算表同一個資料夾。';
  Logger.log(msg);
  return msg;
}

/* ---------------- 網頁呼叫的 API（第一個參數都是存取密碼） ---------------- */
function apiInfo(pin) {
  var e = check_(pin); if (e) return e;
  var ss = ss_(), f = CONFIG.APP_SOURCE === 'project' ? null : appFile_();
  return { url: ss.getUrl(), name: ss.getName(), build: CODE_BUILD,
           appUpdated: f ? Utilities.formatDate(f.getLastUpdated(), CONFIG.TIMEZONE, 'yyyy/MM/dd HH:mm') : '' };
}

function apiGetZones(pin) {
  var e = check_(pin); if (e) return e;
  var seeded = false;
  try { seeded = ensureZones_(); } catch (err) {}
  return { term: getSetting_('學期'), rows: zoneRows_(), seeded: seeded };
}

/** 「掃區對照表」沒有可用的班級資料時，用內建的分配表補上，回傳是否有補。
 *  扣分總表靠這張表列出全部班級，所以不再依賴網頁幫忙填入。
 *  表裡有內容但讀不出班級（例如標題列被改掉），會先另存一份「掃區表備份_無法辨識_時間」再補上。 */
function ensureZones_() {
  if (!ZONES_DEFAULT_ || !ZONES_DEFAULT_.rows || !ZONES_DEFAULT_.rows.length) return false;
  var sh = zoneSheet_();
  var rows = zoneRows_(sh);
  if (rows.some(function (r) { return r.cls && r.name; })) return false;
  // 呼叫端（例如重算扣分表）可能已經拿著同一把鎖：那就不再取得、也不在這裡放掉
  var lock = null, locked = false;
  try { lock = LockService.getScriptLock(); if (!(lock.hasLock && lock.hasLock())) locked = lock.tryLock(10000); } catch (x) {}
  try {
    rows = zoneRows_(sh);   // 等鎖的期間可能已經有人補好
    if (rows.some(function (r) { return r.cls && r.name; })) return false;
    if (rows.length) {
      var name = '掃區表備份_無法辨識_' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMdd-HHmm');
      sh.copyTo(ss_()).setName(name.slice(0, 90));
    }
    // 「設定」已經填了學期就保留；空白時才用內建表的學期
    writeZones_(sh, { term: getSetting_('學期') ? '' : ZONES_DEFAULT_.term, rows: ZONES_DEFAULT_.rows });
    markScores_('');
    Logger.log('「掃區對照表」沒有班級資料，已用內建的分配表補上 ' + ZONES_DEFAULT_.rows.length + ' 筆');
    return true;
  } finally { if (locked) lock.releaseLock(); }
}

function zoneRows_(sheet) {
  var sh = sheet || zoneSheet_();
  var v = sh.getDataRange().getDisplayValues();
  if (v.length < 2) return [];
  var col = headIndex_(v[0], { '部別': 'dept', '班級': 'cls', '掃區名稱': 'name', '掃區': 'name', '廣播簡稱': 'short', '類型': 'type', '說明': 'desc', '自訂位置': 'locs' });
  var rows = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i].join('').trim()) continue;
    var o = {};
    for (var k in col) o[k] = String(v[i][col[k]] || '').trim();
    rows.push(o);
  }
  return rows;
}

/** 試算表還沒有掃區資料時，用網頁內建的分配表填入 */
function apiSeedZones(pin, data) {
  var e = check_(pin); if (e) return e;
  var sh = zoneSheet_();
  if (zoneRows_(sh).some(function (r) { return r.cls && r.name; })) return { ok: true, skipped: true };
  if (ensureZones_()) return { ok: true };
  if (!data || !data.rows || !data.rows.length) return { error: '沒有可填入的掃區資料' };
  writeZones_(sh, data);
  markScores_('');
  return { ok: true };
}

/** 網頁「匯入新的表」：先把舊的表另存一份備份，再寫入新的 */
function apiSaveZones(pin, data) {
  var e = check_(pin); if (e) return e;
  if (!data || !data.rows || !data.rows.length) return { error: '新的掃區表是空的' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = zoneSheet_();
    if (sh.getLastRow() > 1) {
      var name = '掃區表備份_' + (getSetting_('學期') || '') + '_' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMdd-HHmm');
      sh.copyTo(ss_()).setName(name.slice(0, 90));
    }
    writeZones_(sh, data);
    markScores_('');
  } finally { lock.releaseLock(); }
  return { ok: true };
}

function apiList(pin, from, to) {
  var e = check_(pin); if (e) return e;
  return listRecs_(from, to);
}

function listRecs_(from, to) {
  var sh = recSheet_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var v = sh.getRange(2, 1, n, REC_HEAD.length).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    var r = v[i];
    if (!r[0]) continue;
    var date = dateText_(r[1]);
    if (date < from || date > to) continue;
    out.push({
      id: String(r[0]), date: date, term: String(r[2] || ''), dept: String(r[3]), cls: String(r[4]),
      zone: String(r[5]), short: String(r[6]), loc: String(r[7] || ''),
      issues: labelsToKeys_(r[8], r[11]), trash: split_(r[9]), custom: split_(r[10]), note: String(r[11] || ''),
      phrase: String(r[12] || ''), inspector: String(r[13] || ''), ts: r[14] instanceof Date ? r[14].getTime() : (Number(r[14]) || 0),
      slot: String(r[15] || '') === '上午' ? 'am' : String(r[15] || '') === '下午' ? 'pm' : ''
    });
  }
  return out;
}

function apiAdd(pin, rec) {
  var e = check_(pin); if (e) return e;
  if (!rec || !rec.id || !rec.date || !rec.cls) return { error: '資料不完整' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = recSheet_();
    if (findRow_(sh, rec.id) > 0) return { ok: true, duplicate: true };   // 網路重送時不會重複
    var issues = (rec.issues || []).map(function (k) { return ISSUE[k] || k; });
    var row = [String(rec.id), String(rec.date), rec.term || '', rec.dept, rec.cls, rec.zone, rec.short, rec.loc || '',
      issues.join('、'), (rec.trash || []).join('、'), (rec.custom || []).join('、'), rec.note || '',
      rec.text || rec.phrase || '', rec.inspector || '', new Date(Number(rec.ts) || Date.now()),
      rec.slot === 'am' ? '上午' : rec.slot === 'pm' ? '下午' : ''];
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    markScores_(rec.term);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

function apiDelete(pin, id) {
  var e = check_(pin); if (e) return e;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = recSheet_();
    var r = findRow_(sh, id);
    if (r > 0) { markScores_(String(sh.getRange(r, 3).getValue() || '')); sh.deleteRow(r); }
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ---------------- 勸導單 ---------------- */
function apiListNotices(pin) {
  var e = check_(pin); if (e) return e;
  return listNotices_();
}

function listNotices_() {
  var sh = noticeSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var v = sh.getRange(2, 1, n, NOTICE_HEAD.length).getValues(), out = [];
  for (var i = 0; i < v.length; i++) {
    var r = v[i];
    if (!r[0]) continue;
    out.push({ id: String(r[0]), date: dateText_(r[1]), term: String(r[2] || ''), dept: String(r[3]), cls: String(r[4]), zone: String(r[5]),
      label: String(r[6]), key: String(r[7] || ''), dates: split_(r[8]).map(dateText_), recordId: String(r[9] || ''), recordDate: dateText_(r[10]),
      inspector: String(r[11] || ''), ts: r[12] instanceof Date ? r[12].getTime() : (Number(r[12]) || 0), text: String(r[13] || '') });
  }
  return out;
}

function apiAddNotice(pin, n) {
  var e = check_(pin); if (e) return e;
  if (!n || !n.id || !n.cls) return { error: '資料不完整' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = noticeSheet_();
    if (findRow_(sh, n.id) > 0) return { ok: true, duplicate: true };
    var row = [String(n.id), String(n.date), n.term || '', n.dept, n.cls, n.zone, n.label, n.key || '', (n.dates || []).join('、'),
      n.recordId || '', n.recordDate || '', n.inspector || '', new Date(Number(n.ts) || Date.now()), n.text || ''];
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    markScores_(n.term);
  } finally { lock.releaseLock(); }
  return { ok: true };
}

function apiDeleteNotice(pin, id) {
  var e = check_(pin); if (e) return e;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = noticeSheet_(), r = findRow_(sh, id);
    if (r > 0) { markScores_(String(sh.getRange(r, 3).getValue() || '')); sh.deleteRow(r); }
  } finally { lock.releaseLock(); }
  return { ok: true };
}

/* ---------------- 扣分規則（存在「設定」工作表，所有人共用） ---------------- */
function apiGetRules(pin) {
  var e = check_(pin); if (e) return e;
  return rules_();
}

function rules_() {
  var per = getSetting_('缺失扣分'), notice = getSetting_('勸導單扣分');
  if (per === '' && notice === '') return null;
  return { per: Number(per === '' ? 1 : per), notice: Number(notice === '' ? 3 : notice),
           unit: getSetting_('缺失計算方式') === '每個問題各扣' ? 'issue' : 'record',
           mode: getSetting_('勸導單計分方式') === '另外加扣' ? 'add' : 'replace' };
}

function apiSaveRules(pin, r) {
  var e = check_(pin); if (e) return e;
  setSetting_('缺失扣分', String(r.per));
  setSetting_('缺失計算方式', r.unit === 'issue' ? '每個問題各扣' : '整筆扣一次');
  setSetting_('勸導單扣分', String(r.notice));
  setSetting_('勸導單計分方式', r.mode === 'add' ? '另外加扣' : '取代那一次的分數');
  markScores_('*');   // 規則改了，每個學期都要重算
  return { ok: true };
}

/* ---------------- 全體共用的網頁設定 ----------------
 * 廣播標題、勸導單文字、重複提醒天數、自訂常用語與垃圾種類，存在「設定」工作表：每支手機一致，
 * iPhone 重新整理或清除網頁資料後也能讀回（網頁位於跨網域框架，iPhone 不一定保存其資料）。
 * 檢查人與存取密碼屬於個人，仍存在各自的手機。 */
var SHARED_SET_ = [
  ['header', '廣播標題'], ['empty', '廣播：當天沒有登記時的訊息'], ['repeatDays', '重複提醒天數'],
  ['noticeTitle', '勸導單標題'], ['noticeEnd', '勸導單結尾文字'],
  ['phrases', '自訂常用語（一行一句）'], ['trash', '自訂垃圾種類（一行一種）']
];
var SHARED_LISTS_ = { phrases: 1, trash: 1 };
function apiGetSettings(pin) {
  var e = check_(pin); if (e) return e;
  var v = setSheet_().getDataRange().getDisplayValues(), map = {}, out = {};
  for (var i = 1; i < v.length; i++) if (v[i][0]) map[v[i][0]] = String(v[i][1] == null ? '' : v[i][1]);
  SHARED_SET_.forEach(function (k) {
    if (!(k[1] in map)) return;   // 列不存在＝從沒設定過；列存在但空白＝刻意清空（例如刪光自訂常用語）
    var val = map[k[1]];
    if (SHARED_LISTS_[k[0]]) out[k[0]] = val.split('\n').map(function (x) { return x.trim(); }).filter(String);
    else if (k[0] === 'repeatDays') { var n = Number(val); if (n >= 1 && n <= 366) out[k[0]] = Math.round(n); }
    else out[k[0]] = val.trim();
  });
  return out;
}
function apiSaveSettings(pin, s) {
  var e = check_(pin); if (e) return e;
  if (!s || typeof s !== 'object') return { error: '沒有設定資料' };
  SHARED_SET_.forEach(function (k) {
    if (!(k[0] in s)) return;
    var val = s[k[0]];
    if (SHARED_LISTS_[k[0]]) val = (Array.isArray(val) ? val : []).map(function (x) { return String(x).replace(/\s*\n\s*/g, ' ').trim(); }).filter(String).slice(0, 80).join('\n');
    val = String(val == null ? '' : val).slice(0, 3000);
    if (/^[=+\-@]/.test(val)) val = "'" + val;   // 以 = + - @ 開頭的文字，避免被試算表當成公式
    setSetting_(k[1], val);
  });
  return { ok: true };
}

/* ---------------- 扣分總表、扣分明細（自動計算） ----------------
 * 登記、刪除、開／取消勸導單、改扣分規則時，先記下「哪個學期要重算」（很快，不會拖慢手機登記）；
 * 網頁在操作告一段落後會請後端重算一次，打開試算表時也會補算。計算方式和網頁「紀錄統計」完全相同（共用同一段程式）。 */
function apiRefreshScores(pin, force) {
  var e = check_(pin); if (e) return e;
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { return refreshScores_(!!force); } finally { lock.releaseLock(); }
}
function apiWriteLedger(pin) { return apiRefreshScores(pin, true); }   // 舊版網頁的按鈕

function markScores_(term) {
  try {
    var p = PropertiesService.getScriptProperties(), d = {};
    try { d = JSON.parse(p.getProperty('scoreDirty') || '{}'); } catch (x) {}
    d[term === '*' ? '*' : (term || getSetting_('學期') || '')] = 1;
    p.setProperty('scoreDirty', JSON.stringify(d));
  } catch (err) {}
}

/** 重算扣分總表與扣分明細。force = true 時每個學期都重算 */
var CODE_BUILD = '2026-12-10 18:04';   // 建置時填入版本；部署新版後第一次開啟網頁，會依新版的計算方式重算所有扣分表

function refreshScores_(force) {
  if (ensureZones_()) force = true;   // 掃區表是空的：先補上，全部班級才會出現在扣分總表
  var props = PropertiesService.getScriptProperties(), dirty = {};
  try { dirty = JSON.parse(props.getProperty('scoreDirty') || '{}'); } catch (x) {}
  var cur = currentTerm_();
  if (props.getProperty('scoreBuild') !== CODE_BUILD) { force = true; props.setProperty('scoreBuild', CODE_BUILD); }
  if (!force && !Object.keys(dirty).length) {
    // 這學期的扣分總表還沒建立（例如從舊版更新上來）就建立；已經有了就不用重算
    if (!cur || ss_().getSheetByName(SHEET_SCORE + '_' + cur)) return { ok: true, terms: [] };
    dirty[cur] = 1;
  }
  props.deleteProperty('scoreDirty');
  var zones = zoneRows_(), rules = normRules(rules_()), byTerm = {};
  function bucket(t) { t = t || cur; return (byTerm[t] = byTerm[t] || { recs: [], notices: [] }); }
  bucket(cur);
  listRecs_('0000-00-00', '9999-99-99').forEach(function (r) { bucket(r.term).recs.push(r); });
  listNotices_().forEach(function (n) { bucket(n.term).notices.push(n); });
  var terms = Object.keys(byTerm).filter(function (t) { return force || dirty['*'] || dirty[t] || (t === cur && dirty['']); });
  terms.forEach(function (t) {
    var z = t === cur ? zones : oldZones_(t);   // 以前的學期：用換表時自動備份的那份掃區表列出班級
    setClassOrder(z.length ? z : zones);
    writeScores_(t, byTerm[t].recs, byTerm[t].notices, rules, z);
  });
  // 學期設定補上之後，沒有學期名稱的空白「扣分總表」「扣分明細」就用不到了
  if (cur && !byTerm['']) [SHEET_SCORE, SHEET_DETAIL].forEach(function (n) { var sh = ss_().getSheetByName(n); if (sh) ss_().deleteSheet(sh); });
  if (terms.length) {   // 「設定」工作表記下目前的程式版本與扣分表更新時間（確認是否已更新到新版）
    setSetting_('程式版本', CODE_BUILD);
    setSetting_('扣分表更新時間', Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm'));
  }
  return { ok: true, terms: terms };
}

/** 目前的學期：「設定」裡的學期；空白時（例如舊版建立的試算表）用登記紀錄裡最新的學期補上 */
function currentTerm_() {
  var t = getSetting_('學期') || '';
  if (t) return t;
  var latest = null;
  listRecs_('0000-00-00', '9999-99-99').forEach(function (r) { if (r.term && (!latest || r.date > latest.date)) latest = r; });
  if (latest) { t = latest.term; setSetting_('學期', t); }
  return t;
}

/* 網頁上的 recordText 會依最新的寫法重組句子；後端直接用登記時存下的「廣播文字」 */
function recordText(r) {
  var pre = (needsPrefix(r.short, r.loc) ? r.short : '') + (r.loc || ''), t = r.phrase || '';
  return t.indexOf(pre) === 0 ? t : pre + t;   // 網頁存的是完整句子（已含掃區、位置），不要再加一次
}

function writeScores_(term, recs, notices, rules, zones) {
  var L = ledgerOf(recs, notices, rules, '0000-00-00', '9999-99-99');
  var T = matrixTable(scoreMatrix(L, zones), true);
  var nr = T.length, nc = T[0].length;
  var sh = scoreSheet_(SHEET_SCORE, term);
  sh.getRange(1, 1, 1, nc).setNumberFormat('@');            // 「11/26」保持文字，不要變成日期
  sh.getRange(1, 1, nr, nc).setValues(T);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  sh.getRange(1, 1, 1, nc).setFontWeight('bold');
  sh.getRange(1, nc, nr, 1).setFontWeight('bold');
  sh.getRange(nr, 1, 1, nc).setFontWeight('bold').setBackground('#eeeeee');
  try {   // 左上角的註解：方便確認試算表用的是哪一版程式、何時算的
    sh.getRange(1, 1).setNote('自動產生，請勿手動修改。\n最後更新：' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm') + '\n程式版本：' + CODE_BUILD);
  } catch (x) {}

  var rows = L.slice().reverse().map(function (x) {
    return [x.date, x.slot === 'am' ? '上午' : x.slot === 'pm' ? '下午' : '', x.dept, /^\d+$/.test(x.cls) ? x.cls + '班' : x.cls, x.kind === 'notice' ? '勸導單' : '缺失', x.text, -x.pts];
  });
  var dh = scoreSheet_(SHEET_DETAIL, term);
  dh.getRange(1, 1, 1, DETAIL_HEAD.length).setValues([DETAIL_HEAD]);
  if (rows.length) {
    dh.getRange(2, 1, rows.length, 1).setNumberFormat('@');
    dh.getRange(2, 1, rows.length, DETAIL_HEAD.length).setValues(rows);
  }
  dh.setFrozenRows(1);
  dh.getRange(1, 1, 1, DETAIL_HEAD.length).setFontWeight('bold');
}

function oldZones_(term) {
  if (!term) return [];
  var prefix = '掃區表備份_' + term + '_', best = null;
  ss_().getSheets().forEach(function (sh) { var n = sh.getName(); if (n.indexOf(prefix) === 0 && (!best || n > best.getName())) best = sh; });
  // 沒有備份，表示換學期時沒有換過掃區表 → 目前的表就是那學期的表
  return best ? zoneRows_(best) : zoneRows_();
}

function scoreSheet_(base, term) {
  var name = term ? base + '_' + term : base, ss = ss_();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  return sh;
}

/* ---------------- 內部工具 ---------------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function check_(pin) {
  if (CONFIG.PIN && String(pin || '') !== String(CONFIG.PIN)) return { error: '存取密碼錯誤，請到「設定」輸入正確的存取密碼' };
  return null;
}

function sheet_(name, head) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0 && head) {
    sh.getRange(1, 1, 1, head.length).setValues([head]);
    sh.setFrozenRows(1);
  } else if (head && sh.getLastColumn() < head.length) {
    sh.getRange(1, 1, 1, head.length).setValues([head]);   // 舊版的表少了新欄位（例如「時段」）：補上標題
  }
  return sh;
}

function recSheet_() {
  var sh = sheet_(SHEET_REC, REC_HEAD);
  sh.getRange(1, 1, sh.getMaxRows(), 3).setNumberFormat('@');   // 編號、日期、學期保持文字，避免被自動轉成日期
  return sh;
}
function zoneSheet_() { return sheet_(SHEET_ZONE, ZONE_HEAD); }
function noticeSheet_() {
  var sh = sheet_(SHEET_NOTICE, NOTICE_HEAD);
  sh.getRange(1, 1, sh.getMaxRows(), 12).setNumberFormat('@');   // 開立時間以外都保持文字
  return sh;
}
function setSheet_() {
  var sh = sheet_(SHEET_SET, ['項目', '值']);
  if (sh.getLastRow() < 2) sh.getRange(2, 1, 1, 2).setValues([['學期', '']]);
  sh.getRange(1, 2, sh.getMaxRows(), 1).setNumberFormat('@');
  return sh;
}

function getSetting_(key) {
  var v = setSheet_().getDataRange().getDisplayValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === key) return String(v[i][1] || '').trim();
  return '';
}
function setSetting_(key, val) {
  var sh = setSheet_();
  var v = sh.getDataRange().getDisplayValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === key) { sh.getRange(i + 1, 2).setValue(val); return; }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setValues([[key, val]]);
}

function writeZones_(sh, data) {
  var rows = (data.rows || []).map(function (z) {
    return [z.dept || '', z.cls || '', z.name || '', z.short || '', TYPE[z.type] || z.type || '', z.desc || '', z.locs || ''];
  });
  sh.clearContents();
  sh.getRange(1, 1, 1, ZONE_HEAD.length).setValues([ZONE_HEAD]);
  if (rows.length) {
    sh.getRange(2, 1, rows.length, ZONE_HEAD.length).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, ZONE_HEAD.length).setValues(rows);
  }
  sh.setFrozenRows(1);
  if (data.term) setSetting_('學期', String(data.term));
}

function headIndex_(head, map) {
  var col = {};
  head.forEach(function (h, i) { var k = map[String(h).trim()]; if (k && !(k in col)) col[k] = i; });
  return col;
}

function findRow_(sh, id) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function dateText_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  var s = String(v || '').trim().replace(/\//g, '-');
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : s;
}

function split_(v) { return String(v || '').split('、').map(function (s) { return s.trim(); }).filter(String); }

function labelsToKeys_(labels, note) {
  var rev = {}; for (var k in ISSUE) rev[ISSUE[k]] = k;
  var keys = split_(labels).map(function (l) { return rev[l] || l; }).filter(function (k) { return k !== 'other'; });
  if (String(note || '').trim()) keys.push('other');
  return keys;
}

/* ===== 扣分與班級排序（網頁與 Google 試算表後端共用同一份程式；build.py 會把這段放進兩邊） ===== */
var HS_ORDER = '忠孝仁愛信義和平真善律美體';
var GRADE_NO = {'一':1,'二':2,'三':3};
function md(s){var p=String(s).split('-');return (+p[1])+'/'+(+p[2])}
var ORDER = {}, DEPT_LIST = [], SUFFIX = [];
/* 排序：數字班照數字；「一和」這類照年級，再照班名在表上第一次出現的順序；其他照表格順序 */
function clsKey(dept,c){
  if(/^\d+$/.test(c))return +c;
  if(GRADE_NO[c[0]]&&c.length>1){var s=c.slice(1),i=SUFFIX.indexOf(s);if(i<0){i=HS_ORDER.indexOf(s);i=i<0?999:500+i}return 100000+GRADE_NO[c[0]]*1000+i}
  var k=dept+'|'+c;return 1000000+(k in ORDER?ORDER[k]:99999);
}
function deptKey(d){var i=DEPT_LIST.indexOf(d);return i<0?99:i}
/* 依掃區對照表的順序建立班級排序（表上的每一列要有 dept、cls） */
function setClassOrder(zones){
  ORDER={};DEPT_LIST=[];SUFFIX=[];
  (zones||[]).forEach(function(z,i){
    var k=z.dept+'|'+z.cls;if(!(k in ORDER))ORDER[k]=i;
    if(DEPT_LIST.indexOf(z.dept)<0)DEPT_LIST.push(z.dept);
    if(GRADE_NO[z.cls[0]]&&z.cls.length>1&&SUFFIX.indexOf(z.cls.slice(1))<0)SUFFIX.push(z.cls.slice(1));
  });
}
function issueKeys(r){
  var ks=(r.issues||[]).filter(function(k){return k!=='other'});
  (r.custom||[]).forEach(function(t){if(ks.indexOf('c:'+t)<0)ks.push('c:'+t)});
  if(r.note&&ks.indexOf('c:'+r.note)<0)ks.push('c:'+r.note);
  return ks;
}
var RULE_DEFAULTS={per:1,unit:'record',notice:3,mode:'replace'};
function normRules(r){r=Object.assign({},RULE_DEFAULTS,r||{});
  r.per=Math.max(0,Math.min(20,Math.round(+r.per)));if(isNaN(r.per))r.per=RULE_DEFAULTS.per;
  r.notice=Math.max(0,Math.min(50,Math.round(+r.notice)));if(isNaN(r.notice))r.notice=RULE_DEFAULTS.notice;
  if(r.unit!=='issue')r.unit='record';if(r.mode!=='add')r.mode='replace';return r}
function recPoints(r,R){return R.unit==='issue'?Math.max(1,issueKeys(r).length)*R.per:R.per}
function needsPrefix(short,loc){
  if(!loc) return true;
  if(loc.indexOf(short)>=0) return false;   /* 位置已經包含簡稱（例如「前半部分看台區」），不用再加 */
  if(short.indexOf('廁所')===0 && /廁/.test(loc)) return false;
  return true;
}
/* 扣分明細：每筆缺失一列；開勸導單的那一次改扣（或另外加扣）勸導單的分數 */
function ledgerOf(recs,notices,R,from,to){
  var byRec={},ids={},out=[];recs.forEach(function(r){ids[r.id]=1});
  (notices||[]).forEach(function(n){if(n.recordId)(byRec[n.recordId]=byRec[n.recordId]||[]).push(n)});
  recs.forEach(function(r,ix){
    var ns=byRec[r.id]||[],base={date:r.date,slot:r.slot||'',dept:r.dept,cls:r.cls,term:r.term||'',ts:r.ts||0,ix:ix};
    if(ns.length&&R.mode==='replace')out.push(Object.assign({},base,{kind:'notice',text:recordText(r)+'（開勸導單：'+ns.map(function(n){return n.label}).join('、')+'）',pts:R.notice*ns.length,notices:ns.length}));
    else out.push(Object.assign({},base,{kind:'rec',text:recordText(r),pts:recPoints(r,R),notices:0}));
  });
  (notices||[]).forEach(function(n){
    var d=R.mode==='add'?n.date:(n.recordDate||n.date);
    if(d<from||d>to)return;
    if(R.mode==='replace'&&n.recordId&&ids[n.recordId])return;   /* 已經併在那一筆缺失裡 */
    out.push({date:d,dept:n.dept,cls:n.cls,term:n.term||'',ts:n.ts||0,ix:1e9,kind:'notice',text:'勸導單：'+n.zone+' '+n.label+'（'+(n.dates||[]).length+' 次）',pts:R.notice,notices:1,extra:true});
  });
  return out.sort(function(a,b){return a.date<b.date?1:a.date>b.date?-1:((b.ts||0)-(a.ts||0))||(b.ix-a.ix)});
}
/* 扣分總表：所有班級 × 有扣分的日期（recordText 由網頁／後端各自提供） */
function scoreMatrix(ledger,zones){
  var m={},days={},list=[];
  function row(dept,cls){var k=dept+'|'+cls;if(!m[k]){m[k]={dept:dept,cls:cls,cells:{},total:0,recs:0,notices:0};list.push(m[k])}return m[k]}
  (zones||[]).forEach(function(z){if(z.dept&&z.cls)row(z.dept,z.cls)});
  (ledger||[]).forEach(function(e){var x=row(e.dept,e.cls);x.cells[e.date]=(x.cells[e.date]||0)+e.pts;x.total+=e.pts;
    x.notices+=e.notices||0;if(!e.extra)x.recs++;days[e.date]=(days[e.date]||0)+e.pts});
  var dates=Object.keys(days).sort();
  list.sort(function(a,b){return deptKey(a.dept)-deptKey(b.dept)||clsKey(a.dept,a.cls)-clsKey(b.dept,b.cls)||(a.dept+a.cls<b.dept+b.cls?-1:1)});
  return {dates:dates,rows:list,dayTotals:dates.map(function(d){return days[d]}),total:list.reduce(function(s,x){return s+x.total},0)};
}
function colName(n){var s='';while(n>0){var r=(n-1)%26;s=String.fromCharCode(65+r)+s;n=Math.floor((n-1)/26)}return s}
/* 轉成表格：第一列標題，每班一列，最後一列合計。扣分以負數表示（−1、−3），沒有扣分的格子留白。
   formulas=true 時合計欄、合計列改用 SUM 公式（試算表裡手動改數字也會跟著加總） */
function matrixTable(M,formulas){
  var nd=M.dates.length,last=colName(2+nd),n=M.rows.length;
  var head=['部別','班級'].concat(M.dates.map(md)).concat(['合計']);
  var body=M.rows.map(function(x,i){
    var r=i+2,cells=M.dates.map(function(d){return d in x.cells?-x.cells[d]:''});
    var tot=formulas?(nd?'=SUM(C'+r+':'+colName(2+nd)+r+')':0):-x.total;
    return [x.dept,/^\d+$/.test(x.cls)?x.cls+'班':x.cls].concat(cells).concat([tot]);
  });
  var foot=['合計',''].concat(M.dates.map(function(d,j){var c=colName(3+j);return formulas?(n?'=SUM('+c+'2:'+c+(n+1)+')':0):-M.dayTotals[j]}))
    .concat([formulas?(n?'=SUM('+colName(3+nd)+'2:'+colName(3+nd)+(n+1)+')':0):-M.total]);
  return [head].concat(body).concat([foot]);
}
/* ===== 共用段落結束 ===== */

/* ---------------- 載入雲端更新的版本（必須放在檔案最後） ----------------
 * 「更新試算表程式」（手動或自動）把新版通用程式存在 Script Properties；每次執行時在這裡載入，覆蓋上面的函式。
 * 只有比部署時裝的版本新才載入；載入失敗就停用它、繼續用部署時的版本，並把原因記下來（自我檢查會回報）。
 * 載入的新版本身也含有這一段，用 globalThis 上的旗標避免重複載入。 */
(function () {
  var G = typeof globalThis !== 'undefined' ? globalThis : Function('return this')();
  if (G.__campusOverlayDone) return;
  G.__campusOverlayDone = true;
  var store, p, slot, meta;
  try {
    store = PropertiesService.getScriptProperties(); p = store.getProperties(); slot = p.ovCur;
    if (!slot) return;
    meta = JSON.parse(p['ov_' + slot] || 'null');
    if (!meta || !(String(meta.build) > String(CODE_BUILD))) return;   // 部署時裝的版本比較新（或一樣）：不用儲存區的
    var parts = [];
    for (var i = 0; i < meta.n; i++) parts.push(p['ov_' + slot + '_' + i] || '');
    var src = parts.join('');
    if (src.length !== meta.len) throw new Error('儲存的程式不完整');
    (0, eval)(src);
    G.__campusOverlayBuild = meta.build;
  } catch (e) {
    G.__campusOverlayError = (meta && meta.build || '') + ' ' + String(e && e.message || e);
    try { if (store && slot) store.setProperties({ ovCur: '', ovError: G.__campusOverlayError }); } catch (x) {}
  }
})();
