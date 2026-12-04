/**
 * 公告及工作清單 API（announce-api-v1，2026-10-01 經營者「20261001 待處理事項」#1）
 * 用途：取代 NUEIP（nuHRM）的「公告管理」「工作清單」——公告與工作清單存在 Google 雲端硬碟資料夾「自己做 公告及工作清單」
 *       （1MnFAKso03ERa8zSj9z0_ytDUVoF66JYg）裡的一份試算表（資料庫）＋附檔子資料夾；儀表板 dashboard-announce.html 發佈、查詢、查閱。
 * 資料：試算表「公告及工作清單_資料庫」（setup 建立，ID 存指令碼屬性 DB_ID；只有擁有者能開，不開連結分享）
 *   fact_announce（一則公告一列；內文 HTML 切 content_html_1～4，每格 ≤45,000 字；content_text＝純文字給全文搜尋）
 *   fact_announce_att（附檔索引：Drive 檔案 ID）、fact_work（工作清單）、fact_work_discuss（討論）、dim_option（分類選單）、log、meta_import
 * 權限（2026-10-06 起，見 v3）：公告免密碼；工作清單要「看公告」密碼（dim_auth：announce）；發佈／修改／刪除／上傳／匯入要「發佈者」密碼（dim_auth：announce_pub）。
 *       密碼由「儀表板權限中心」集中管理（UrlFetch verify），驗過結果快取（只存雜湊）。
 *   doGet（JSONP，公開）回 ping、stat（數字）、active（有效期內公告）。
 * 安全：寫入包 LockService；刪除＝標記刪除＋附檔搬到「_已刪除」，不永久刪；所有 Drive 動作只限根資料夾底下（防 drive 範圍誤動其他檔）。
 * 部署：網頁應用程式／執行身分＝我／存取＝所有人。第一次：編輯器選 setup → 執行 → 授權（建資料庫試算表與子資料夾）。
 *       之後更新一律「管理部署作業 → 編輯 → 新版本」（網址不變）。
 * v2（2026-10-04 效能第 2 批，只動讀取側）：①POST ping（不用密碼，前端密碼框一出現就預熱）②bundle＝驗密碼＋一次回 list／workList／options
 *       ③密碼驗證結果快取 10 分鐘 → 2 小時（key 含密碼雜湊；改密碼或停用後最多 2 小時才對本頁生效）④公告清單快取 5 分鐘（任何寫入後失效）
 *       ⑤單則 get 只讀那一列的內文，不再整張（含全部內文）讀。回傳 JSON 欄位不變。
 * v3（2026-10-06 經營者裁定「看公告不需要密碼」，各儀表板調整 1006）：公告的讀取 list／get／options／active 免密碼；
 *       工作清單 workList 仍要「看公告」密碼（announce）；發佈／修改／刪除／上傳／匯入仍要管理者密碼（announce_pub）。
 *       bundle 沒帶密碼＝只回公告與選單（work:null、workLocked:true）；帶對的看公告密碼＝跟原本一樣三份都回。
 *       新增 active＝今天在有效期內的公告（含純文字內文與附檔清單；給決策中心店長頁）；GET（JSONP）也可讀 active。
 * v4（2026-10-06 晚，經營者「工作清單也不需要密碼就可以看」）：workList 免密碼；bundle 不帶密碼也回公告＋工作清單＋選單（work 不再 null）。
 *       寫入（發佈／修改／刪除／上傳／匯入／工作新增修改）照舊要管理者密碼（announce_pub）。「看公告」密碼（dim_auth：announce）從此沒有地方用到。
 * v5（2026-10-07，經營者：工作清單搬進 104 指定員工公告，參與人員點公告裡的連結回到本系統留言、可上傳檔案）：
 *       新增 discussAdd（工作留言，免密碼、要填名字；每則 ≤5 個檔、每個 ≤10MB、合計 ≤20MB、限常見格式；防灌：同件工作每分鐘 10 則、全站每分鐘 30 則、每天 500 則）
 *       與 discussDel（刪留言＝標記刪除＋附檔搬「_已刪除」，要管理者密碼）。fact_work_discuss 表頭在原 4 欄後面補 6 欄
 *       （disc_id／role／att（附檔 JSON）／src／deleted／deleted_at）；升級要在編輯器執行一次 setupV5_20261007（先備份分頁、再補表頭與舊討論的留言編號）。
 *       留言附檔存「工作討論附檔/<工作編號>/」。workList 的 discuss 多回 disc_id／role／att／src，依時間舊到新排、不含已刪除。
 * v5.1（2026-10-07 午，經營者「改成管理者也不能刪留言」）：拿掉 discussDel（API 不再提供刪留言，管理者密碼也刪不了；discussDel_ 與一次性
 *       selfTestV5_20261007 一併移除）。deleted／deleted_at 欄保留（v5 自我測試留下 1 列已標記刪除的測試留言，discBy_ 照樣濾掉）。
 * v5.2（2026-10-07 傍晚，經營者「從 104 點連結開留言區太久」）：workList 結果放 CacheService 5 分鐘（鍵帶 ann:ver，任何寫入含留言做完就換版本＝失效），
 *       bundle 也吃同一份。直接改試算表（不經本 API）→ 工作清單最多 5 分鐘後才看到。回傳欄位不變。
 */
var VERSION = 'announce-api-v19.3';   // 2026-12-04 v19.3：htmlView 也收 .doc——內容是網頁（食譜後台「匯出」的 .doc，圖片只是網址，Google 文件開會破圖）就回 html＋doc:true；真的 Word 檔回 notHtml＋雲端硬碟網址。v19.2：到期推播改成期限前 3 天起每天推、過期後照推，直到本人回覆／簽核或工作標已完成／暫停（推播內容寫已過期幾件、3 天內到期幾件；只有 1 件時點開直接到那件）；Email 不變。新編輯器試算 pushDueDryRun。2026-12-03 v19.1：工作過期（期限已過、未完成／暫停）→ 每天 09:30 通知發的人（推播每天、Email 每件每期限一次），列出誰還沒回、都回了請按標成已完成；新試算動作 appOverdueDry。2026-12-01 v19：交辦對象新增「指定人員（依簽核順序）」——targets.seq 依序簽核；輪到的人才看得到、收到通知；按「✓ 簽核」才輪下一位；可退回給發的人（要寫原因），發的人修改後重新送出從第 1 位重簽；簽核狀態存 fact_work 第 24 欄 flow。v18.8（2026-12-03）：新 GET 動作 htmlView&id=（經營者：「回覆的 HTML 檔打開是程式碼，應該是網頁」）——只讀根資料夾「工作附檔／工作討論附檔／附檔」底下的 .html／.htm（≤5MB），回 {name, html}，給前端 html-view.html 用 iframe 顯示成網頁；其他檔一律拒絕。v18.7：有人回覆（不是發工作的人、不是系統紀錄）→ 進度「未開始」自動改「進行中」；已完成／暫停不動。v18.6：管理者登入只限 APP_ADMINS 三人（林定嘉、張奕暘、許琇婷），其他名字用管理者密碼也進不去。v18.5：App ⚙︎ 名單維護（群組、體驗中心／出貨中心人員）只有管理者能改（經營者：「將這個名單維護放到只有管理者可以使用」）。v18.4：登入頁名單加速——appPinNames 帶 all:1 一次回全部單位的名字，結果暫存 10 分鐘（設定／重設密碼、新增單位時清掉）；前端存在手機，切換單位不用等。v18.3：體驗中心、出貨中心的 App 首次登入也用首次登入密碼（app_first）；用首次登入密碼時名字必須在該單位名單上（門市＝104 班表、體驗中心／出貨中心＝App 名單），防止拿共用密碼選別的單位。v18.2：門市在 App 第一次登入改用「首次登入密碼」（dim_auth app_first，12 店共用；前端帶 first:1 才驗這組，只驗一組、不兩組都試，免得權限中心錯誤次數鎖住）；沒帶 first 照舊驗店密碼（舊 App 相容）。v18.1：設好個人密碼後，登入只要「選單位→點名字→個人密碼」，不用單位密碼（登入憑證 tk 綁單位，所有動作可用 tk 代替單位密碼；第一次設定、名單沒有我、忘記密碼仍走單位密碼＋Email 驗證碼；只能用驗證過單位密碼的單位登入；連錯 10 次要用 Email 重設）。v18：App 個人密碼（選名字後要輸入自己的 4～6 位數字密碼；第一次與忘記時寄驗證碼到本人 Email；登入後發 90 天登入憑證 tk，所有用名字的動作改驗 tk；管理者可重設）。v17.2：Email 改一人一封、收件人直接寫本人（原本收件人寫 mydiybc、本人放密件副本，經營者信箱每封都收到一份）；到期提醒分「已過期還沒回覆」與「今天／明天到期」兩段，標題照實寫。2026-11-30 v17.1：到期提醒 Email 每件工作每人只寄一次（經營者：節省 Google 寄信用量；推播照舊每天）。v17（含 v16.1：附件與留言可上傳 html／htm，@32 已上線）：發工作加速（不整張讀、新增一次寫整列、推播與寄信改由 App 另外呼叫 appWorkPush；附件／刪除只找那一列）。 v18.7：有人回覆（不是發工作的人、不是系統紀錄）→ 進度「未開始」自動改「進行中」；已完成／暫停不動。v18.6：管理者登入只限 APP_ADMINS 三人（林定嘉、張奕暘、許琇婷），其他名字用管理者密碼也進不去。v18.5：App ⚙︎ 名單維護（群組、體驗中心／出貨中心人員）只有管理者能改（經營者：「將這個名單維護放到只有管理者可以使用」）。v18.4：登入頁名單加速——appPinNames 帶 all:1 一次回全部單位的名字，結果暫存 10 分鐘（設定／重設密碼、新增單位時清掉）；前端存在手機，切換單位不用等。v18.3：體驗中心、出貨中心的 App 首次登入也用首次登入密碼（app_first）；用首次登入密碼時名字必須在該單位名單上（門市＝104 班表、體驗中心／出貨中心＝App 名單），防止拿共用密碼選別的單位。v18.2：門市在 App 第一次登入改用「首次登入密碼」（dim_auth app_first，12 店共用；前端帶 first:1 才驗這組，只驗一組、不兩組都試，免得權限中心錯誤次數鎖住）；沒帶 first 照舊驗店密碼（舊 App 相容）。v18.1：設好個人密碼後，登入只要「選單位→點名字→個人密碼」，不用單位密碼（登入憑證 tk 綁單位，所有動作可用 tk 代替單位密碼；第一次設定、名單沒有我、忘記密碼仍走單位密碼＋Email 驗證碼；只能用驗證過單位密碼的單位登入；連錯 10 次要用 Email 重設）。v18：App 個人密碼（選名字後要輸入自己的 4～6 位數字密碼；第一次與忘記時寄驗證碼到本人 Email；登入後發 90 天登入憑證 tk，所有用名字的動作改驗 tk；管理者可重設）。v17.2：Email 改一人一封、收件人直接寫本人（原本收件人寫 mydiybc、本人放密件副本，經營者信箱每封都收到一份）；到期提醒分「已過期還沒回覆」與「今天／明天到期」兩段，標題照實寫。2026-11-30 v17.1：到期提醒 Email 每件工作每人只寄一次（經營者：節省 Google 寄信用量；推播照舊每天）。v17（含 v16.1：附件與留言可上傳 html／htm，@32 已上線）：發工作加速（不整張讀、新增一次寫整列、推播與寄信改由 App 另外呼叫 appWorkPush；附件／刪除只找那一列）。   // 2026-11-30 v16：只有發出者本人能改／刪工作；留言寫入加速（只寫一列、推播改由 App 另外呼叫 discussPush）。v15：電腦版工作清單也鎖：bundle／workList 只有管理者密碼回全部、決策中心店身分回該店相關，其他不回工作。
// v14：   // 2026-11-30 v14：App 只看自己相關的工作；「👑 管理者」登入（dim_auth work_admin）才看全部。
// v13：   // 2026-11-30 v13：Email 通知（新工作／轉交寄給交辦對象；每天 09:30 到期提醒信）。
// v12.1：   // 2026-11-26 晚 v12：手機推播（新工作、轉交、留言、每天 09:30 到期提醒；送件交給 diybc-training /api/push/send）
// v11.2：   // 2026-11-26 晚 v11：交辦對象（全體店長／店／群組／人）、工作附件、人員名單（104 班表）、群組與人員維護、轉交紀錄、出貨中心登入
// v10 說明：   // 2026-11-26 v10：手機版工作清單 App（appAuth／appWork／appWorkSave／appWorkDel；店長與體驗中心都能發工作；fact_work 第 21 欄 creator_store）
// 以下為 v9 說明：
var VERSION_V9_NOTE = 'announce-api-v9';   // 2026-11-04 v9：活動與優惠辦法（promoList／promoSave／promoDel／promoUpload／promoAttDel，分頁 fact_promo）；2026-10-30 v8：門市雜記（noteList／noteAdd／noteDel，店密碼；可附圖片）；2026-10-22 v7.1：加一次性 closeWorkDue20261015（期限 10/15 以前的工作改已完成），API 動作未改；2026-10-17 v7：三頁合併成「自己做決策中心」——總部密碼（task_hq）可看任何一店、交辦全部、發佈公告／工作；店密碼（store_N）可交辦自己店；v6.1 2026-10-13：團體名單改讀近期訂位（打開就更新）；v6   // 2026-10-13 v6：門市今日（交辦事項＋團體聯絡資料，各店密碼）；
// 舊註解：v5.2   // 2026-10-07 v5.2：工作清單暫存 5 分鐘（加快 104 連過來）；v5.1：留言誰都不能刪（拿掉 discussDel）；v5：工作清單留言 discussAdd（免密碼、可附檔）；v4：工作清單 workList 也免密碼、bundle 不帶密碼回三份；v3：公告免密碼（list／get／options／active），工作清單仍要密碼；v2＝2026-10-04 併入 v1.1 修正（setSharing 被拒略過＋fixAttIndex20261004）
var AUTH_SEC = 7200, LIST_TTL = 300;
var TZ = 'Asia/Taipei';
var ROOT_FOLDER_ID = '1MnFAKso03ERa8zSj9z0_ytDUVoF66JYg';
var AUTH_API = 'https://script.google.com/macros/s/AKfycbyQ9LWY74Ix8VBe1gDoMdSF5eH74ratL7_f0EUUHi37IH3bXhkIJMx4WB2I-c-MLsWtLQ/exec';
var DASH_VIEW = 'announce', DASH_PUB = 'announce_pub', DASH_HQ = 'task_hq';   /* v7：DASH_HQ＝決策中心「總部」密碼 */
var SEG_MAX = 45000, SEG_N = 4, LOG_KEEP = 5000, MAX_FILE = 10 * 1024 * 1024, MAX_ATT = 10;
/* v5 工作留言：上限與可收的副檔名（前端 dashboard-announce.html 的 DISC_* 要跟這裡一致） */
var DISC_TEXT_MAX = 3000, DISC_MAX_FILES = 5, DISC_MAX_FILE = 10 * 1024 * 1024, DISC_MAX_TOTAL = 20 * 1024 * 1024;
var DISC_EXT = ['jpg', 'jpeg', 'png', 'gif', 'webp', 'heic', 'pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'txt', 'csv', 'html', 'htm', 'mp4', 'mov', 'm4a', 'mp3'];
var TABS = {
  fact_announce: ['ann_id', 'src', 'nueip_id', 'category', 'type', 'title', 'start_date', 'end_date', 'pinned', 'audience', 'creator',
    'created_at', 'updated_at', 'updated_by', 'content_text', 'content_html_1', 'content_html_2', 'content_html_3', 'content_html_4', 'att_count', 'deleted', 'deleted_at'],
  fact_announce_att: ['att_id', 'ann_id', 'file_name', 'mime', 'size', 'drive_file_id', 'url', 'src_url', 'uploaded_at', 'deleted'],
  fact_work: ['work_id', 'src', 'nueip_id', 'item', 'owner', 'creator', 'date', 'due_date', 'done_date', 'progress', 'importance', 'origin',
    'content_text', 'content_html_1', 'content_html_2', 'created_at', 'updated_at', 'updated_by', 'deleted', 'deleted_at'],
  fact_work_discuss: ['work_id', 'author', 'ts', 'text', 'disc_id', 'role', 'att', 'src', 'deleted', 'deleted_at'],   /* v5：後 6 欄是 2026-10-07 補的（setupV5_20261007） */
  dim_option: ['kind', 'value', 'sort'],
  log: ['ts', 'who', 'action', 'id', 'ok', 'msg'],
  meta_import: ['ts', 'batch', 'kind', 'count', 'note']
};
var NUM_COLS = { att_count: 1, size: 1, sort: 1, count: 1 };
var SEG_COLS = { fact_announce: ['content_html_1', 'content_html_2', 'content_html_3', 'content_html_4'], fact_work: ['content_html_1', 'content_html_2'] };

/* ================= 第一次設定（在編輯器執行；會跳 Google 授權） ================= */
function setup() {
  var P = PropertiesService.getScriptProperties(), id = P.getProperty('DB_ID'), ss;
  var root = DriveApp.getFolderById(ROOT_FOLDER_ID);
  if (id) ss = SpreadsheetApp.openById(id);
  else {
    ss = SpreadsheetApp.create('公告及工作清單_資料庫');
    var f = DriveApp.getFileById(ss.getId()); root.addFile(f); DriveApp.getRootFolder().removeFile(f);
    P.setProperty('DB_ID', ss.getId());
  }
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(TABS).forEach(function (n) { ensureTab_(ss, n); });
  ss.getSheets().forEach(function (sh) { if (!TABS[sh.getName()] && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh); });
  ['附檔', '內文圖片', '_匯入原檔', '_已刪除'].forEach(function (n) { sub_(n); });
  var o = load_('dim_option');
  if (!o.rows.length) {
    [['category', '公告', 1], ['category', '一般通知', 2], ['type', '一般公告', 1], ['type', '活動訊息', 2],
     ['progress', '未開始', 1], ['progress', '進行中', 2], ['progress', '已完成', 3], ['progress', '暫停', 4],
     ['importance', '★', 1], ['importance', '★★', 2], ['importance', '★★★', 3]].forEach(function (r) { put_(o, nextRow_(o), { kind: r[0], value: r[1], sort: r[2] }); });
  }
  var msg = '資料庫 ' + ss.getUrl() + '（在資料夾「' + root.getName() + '」）';
  Logger.log(msg); return msg;
}
function ensureTab_(ss, name) {
  var H = TABS[name], sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#FFF3E0'); sh.setFrozenRows(1); }
  var cur = sh.getRange(1, 1, 1, H.length).getValues()[0].map(function (x) { return String(x).trim(); });
  for (var i = 0; i < H.length; i++) if (cur[i] !== H[i]) throw new Error(name + ' 表頭第 ' + (i + 1) + ' 欄是「' + cur[i] + '」，應為「' + H[i] + '」');
  var n = sh.getMaxRows() - 1;
  if (n > 0) H.forEach(function (h, j) { if (!NUM_COLS[h]) sh.getRange(2, j + 1, n, 1).setNumberFormat('@'); });
  return sh;
}
function sub_(name) {
  var root = DriveApp.getFolderById(ROOT_FOLDER_ID), it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}
function subOf_(parent, name) { var it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
/* 防呆：檔案必須在根資料夾底下（drive 權限很大，只准碰這個資料夾） */
function inRoot_(file) {
  var seen = {}, q = [];
  var ps = file.getParents(); while (ps.hasNext()) q.push(ps.next());
  while (q.length) { var f = q.shift(), id = f.getId(); if (id === ROOT_FOLDER_ID) return true; if (seen[id]) continue; seen[id] = 1; var pp = f.getParents(); while (pp.hasNext()) q.push(pp.next()); }
  return false;
}

/* ================= 入口 ================= */
function doGet(e) {
  var p = (e && e.parameter) || {}, a = String(p.action || 'ping'), res;
  try {
    if (a === 'ping') res = { ok: true, data: pingData_() };
    else if (a === 'stat') res = { ok: true, data: stat_() };
    else if (a === 'active') res = { ok: true, data: active_({}, '訪客').data };
    else if (a === 'htmlView') res = { ok: true, data: htmlView_(p.id) };   /* v18.8 */
    else res = { ok: false, msg: '讀公告內容請用 POST' };
  } catch (err) { res = { ok: false, msg: errMsg_(err) }; }
  res.act = a;
  return out_(res, p.callback);
}
/* v18.8（2026-12-03）：HTML 附件用網頁顯示。Drive 預覽只會把 .html 當純文字，前端 html-view.html 呼叫這裡拿原始內容，放進 sandbox iframe 顯示。
   安全：只給 .html／.htm，且檔案一定要在 根資料夾/{工作附檔|工作討論附檔|附檔}/<編號>/ 底下（防拿任意檔案 ID 讀雲端硬碟其他檔）。 */
var HTML_VIEW_DIRS = { '工作附檔': 1, '工作討論附檔': 1, '附檔': 1 };
function htmlView_(id) {
  id = String(id || '').trim();
  if (!/^[\w-]{20,}$/.test(id)) throw fail_('檔案編號不對', 'invalid');
  var f; try { f = DriveApp.getFileById(id); } catch (e) { throw fail_('找不到這個檔案', 'invalid'); }
  var name = f.getName();
  var isDoc = /\.doc$/i.test(name);   /* v19.3：食譜後台「匯出」的 .doc 其實是網頁、圖片只是網址，雲端硬碟／Google 文件顯示破圖 → 也用網頁方式開 */
  if (!isDoc && !/\.html?$/i.test(name)) throw fail_('只能用網頁方式開 .html 檔', 'invalid');
  if (f.getSize() > 5 * 1024 * 1024) { if (isDoc) return { name: name, notHtml: true, url: 'https://drive.google.com/file/d/' + id + '/view' }; throw fail_('檔案超過 5MB，請下載後開啟', 'invalid'); }
  var ok = false, ps = f.getParents();
  while (!ok && ps.hasNext()) {
    var d = ps.next(), gs = d.getParents();
    while (!ok && gs.hasNext()) {
      var g = gs.next();
      if (HTML_VIEW_DIRS[g.getName()]) { var rs = g.getParents(); while (rs.hasNext()) if (rs.next().getId() === ROOT_FOLDER_ID) { ok = true; break; } }
    }
  }
  if (!ok) throw fail_('這個檔案不是工作清單的附件', 'invalid');
  var blob = f.getBlob();
  if (isDoc) {   /* 真的 Word 檔（二進位）→ 叫前端改開雲端硬碟 */
    var head = blob.getBytes().slice(0, 2048).map(function (b) { return String.fromCharCode(b & 255); }).join('');
    if (!/<html[\s>]/i.test(head)) return { name: name, notHtml: true, url: 'https://drive.google.com/file/d/' + id + '/view' };
  }
  return { name: name, html: blob.getDataAsString('UTF-8'), doc: isDoc };
}
function pingData_() { return { version: VERSION, now: now_(), ready: !!PropertiesService.getScriptProperties().getProperty('DB_ID') }; }
var ACTIONS = { whoami: whoami_, list: list_, get: get_, save: save_, del: del_, upload: upload_, uploadImg: uploadImg_, attDel: attDel_,
  workList: function (p, who) { var acc = workAccess_(p); if (!acc) throw fail_('工作清單要輸入管理者密碼（一般同仁請用「自己做」App）', 'locked'); return { data: workListFor_(p, who, acc) }; }, workSave: workSave_, workDel: workDel_, options: options_, optSave: optSave_, importBatch: importBatch_, bundle: bundle_, active: active_,
  discussAdd: discussAdd_ };   /* v5.1：沒有刪留言的動作（經營者：管理者也不能刪） */
var OPEN = { list: 1, get: 1, options: 1, active: 1, workList: 1, discussAdd: 1, bundle: 1 };   /* v15：bundle／workList 自己驗管理者或店身分 */   /* v5：工作留言免密碼（要填名字）；v4（2026-10-06 晚）：工作清單也免密碼；v3：公告免密碼。其他寫入照舊要管理者密碼 */
var WRITES = { save: 1, del: 1, upload: 1, uploadImg: 1, attDel: 1, workSave: 1, workDel: 1, optSave: 1, importBatch: 1, discussAdd: 1 };
var PUB_ONLY = { save: 1, del: 1, upload: 1, uploadImg: 1, attDel: 1, workSave: 1, workDel: 1, optSave: 1, importBatch: 1 };   /* v5 起與 WRITES 分開：discussAdd 是寫入（要鎖、要記 log）但免密碼 */
var RQ_SEC = 21600;
function doPost(e) {
  var p;
  try { p = JSON.parse((e && e.postData && e.postData.contents) || '{}') || {}; } catch (err) { return out_({ ok: false, msg: '送來的資料不是 JSON' }); }
  var act = String(p.action || ''), fn = ACTIONS[act], res;
  if (act === 'ping') { res = { ok: true, data: pingData_() }; res.act = 'ping'; return out_(res); }   /* v2：預熱用（不用密碼、不碰試算表），回法同 GET ping */
  if (!fn) return out_({ ok: false, act: act, msg: '不支援的動作：' + act });
  var who;
  if (OPEN[act] || (act === 'bundle' && !String(p.password || '').trim())) who = '訪客';   /* v3：公告免密碼；bundle 沒帶密碼只回公告＋選單 */
  else {
    var needPub = PUB_ONLY[act] || (act === 'whoami' && p.role === 'pub');
    /* v7：決策中心用「總部」身分登入時帶 asHq，發佈／修改／刪除改驗總部密碼（task_hq）；沒帶照舊驗 announce_pub */
    try { if (needPub && p.asHq) { auth_(p.password, DASH_HQ); who = '發佈者（體驗中心）'; } else who = auth_(p.password, needPub ? DASH_PUB : DASH_VIEW); }
    catch (err) { Utilities.sleep(800); res = { ok: false, act: act, code: 'auth', msg: errMsg_(err) }; log_('', act, '', false, res.msg); return out_(res); }
  }
  var lock = LockService.getScriptLock();
  if (WRITES[act] && !lock.tryLock(15000)) return out_({ ok: false, act: act, code: 'busy', msg: '系統忙碌中，請稍後再按一次' });
  var rqKey = (WRITES[act] && p.rq) ? 'rq:' + Utilities.base64EncodeWebSafe(Utilities.newBlob(act + '|' + String(p.rq).slice(0, 120)).getBytes()) : '';
  try {
    var cached = rqKey ? CacheService.getScriptCache().get(rqKey) : null;
    if (cached) res = JSON.parse(cached);
    else {
      var r = fn(p, who) || {};
      res = { ok: true, act: act, data: r.data };
      if (rqKey) { try { CacheService.getScriptCache().put(rqKey, JSON.stringify(res), RQ_SEC); } catch (ce) { } }
      if (WRITES[act]) log_(who, act, r.id || '', true, r.msg || '');
    }
  } catch (err) {
    res = { ok: false, act: act, msg: errMsg_(err) }; if (err && err.code) res.code = err.code;
    log_(who, act, '', false, res.msg);
  } finally { if (WRITES[act]) { lock.releaseLock(); listCacheClear_(); } }   /* v2：任何寫入做完（成功或失敗）公告清單暫存就失效 */
  return out_(res);
}
function out_(res, cb) {
  var s = JSON.stringify(res);
  if (cb && /^[A-Za-z_$][0-9A-Za-z_$]{0,63}$/.test(String(cb))) return ContentService.createTextOutput(cb + '(' + s + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}
/* 密碼：問「儀表板權限中心」verify（dim_auth 的 announce／announce_pub）；成功結果快取 AUTH_SEC（v2：2 小時；key＝雜湊，不存明文）。
   代價：在權限中心改密碼或 enabled=N 後，拿舊密碼的人最多再用 2 小時（只影響本頁；其他儀表板不經本 API） */
function auth_(pw, dash) {
  pw = String(pw || '').trim();
  if (!pw) throw fail_('請輸入密碼', 'auth');
  var cache = CacheService.getScriptCache(), key = 'au:' + dash + ':' + hash_(dash + '|' + pw);
  if (cache.get(key)) return dash === DASH_PUB ? '發佈者' : '讀者';
  var url = AUTH_API + '?action=verify&dashboard=' + encodeURIComponent(dash) + '&pwd=' + encodeURIComponent(pw) + '&callback=cb';
  var t = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true }).getContentText();
  var m = t.match(/^\s*[A-Za-z_$][\w$]*\(([\s\S]*)\);?\s*$/), j = {};
  try { j = JSON.parse(m ? m[1] : t); } catch (e) { throw fail_('權限中心回應看不懂，請稍後再試', 'auth'); }
  if (!j || !j.ok) throw fail_(dash === DASH_PUB ? '發佈者密碼不對（' + (j && j.error || '') + '）' : '密碼不對（' + (j && j.error || '') + '）', 'auth');
  cache.put(key, '1', AUTH_SEC);
  return dash === DASH_PUB ? '發佈者' : '讀者';
}
function whoami_(p, who) { return { data: { who: who } }; }
/* v2：開頁一次拿齊（驗密碼＋公告清單＋工作清單＋選單），三份各自的欄位與原本 list／workList／options 相同 */
function bundle_(p, who) {
  /* v4（2026-10-06 晚）：不帶密碼也回三份（工作清單免密碼）；v3 時沒帶密碼只回公告與選單 */
  var acc = workAccess_(p);   /* v15：工作清單依身分；沒身分不回 */
  return { data: { list: list_(p, who).data, work: acc ? workListFor_(p, who, acc) : null, workAll: !!(acc && acc.all), options: options_(p, who).data } };
}
/* v3（2026-10-06）：今天在有效期內的公告（免密碼；決策中心店長頁用）。置頂優先，再依開始日新到舊；附檔清單一起回（只讀有附檔時才讀附檔表） */
function active_(p, who) {
  var t = today_(), rows = listRows_().rows.filter(function (r) { return (!r.start_date || r.start_date <= t) && (!r.end_date || r.end_date >= t); });
  rows.sort(function (a, b) { return (b.pinned ? 1 : 0) - (a.pinned ? 1 : 0) || String(b.start_date || '').localeCompare(String(a.start_date || '')) || String(b.created_at || '').localeCompare(String(a.created_at || '')); });
  var att = {};
  rows.forEach(function (r) { att[r.ann_id] = []; });
  if (rows.some(function (r) { return r.att_count > 0; })) {
    load_('fact_announce_att').rows.forEach(function (x) { if (att[x.ann_id] && x.deleted !== 'Y') att[x.ann_id].push({ name: x.file_name, url: x.url }); });
  }
  return { data: { today: t, at: now_(), rows: rows.map(function (r) {
    return { ann_id: r.ann_id, title: r.title, category: r.category, type: r.type, start_date: r.start_date, end_date: r.end_date, pinned: r.pinned, att_count: r.att_count, text: r.text, att: att[r.ann_id] || [] };
  }) } };
}

/* ================= 公告 ================= */
function stat_() {
  var P = PropertiesService.getScriptProperties(); if (!P.getProperty('DB_ID')) return { ready: false };
  var c = CacheService.getScriptCache(), hit = c.get('stat'); if (hit) return JSON.parse(hit);
  var t = today_(), a = load_('fact_announce', true).rows.filter(function (r) { return r.deleted !== 'Y'; });
  var act = a.filter(function (r) { return (!r.start_date || r.start_date <= t) && (!r.end_date || r.end_date >= t); }).length;
  var w = load_('fact_work', true).rows.filter(function (r) { return r.deleted !== 'Y' && r.progress !== '已完成'; }).length;
  var res = { ready: true, active: act, total: a.length, workOpen: w };
  c.put('stat', JSON.stringify(res), 300); return res;
}
function annView_(r, withHtml) {
  var o = { ann_id: r.ann_id, src: r.src, nueip_id: r.nueip_id, category: r.category, type: r.type, title: r.title, start_date: r.start_date, end_date: r.end_date,
    pinned: r.pinned === 'Y', audience: r.audience, creator: r.creator, created_at: r.created_at, updated_at: r.updated_at, att_count: Number(r.att_count) || 0,
    text: String(r.content_text || '').slice(0, withHtml ? 100000 : 20000) };
  if (withHtml) o.html = [r.content_html_1, r.content_html_2, r.content_html_3, r.content_html_4].map(str_).join('');
  return o;
}
/* v2 公告清單暫存：清單（不含內文）＋「ann_id → 列號」放 CacheService 5 分鐘，鍵尾帶版本號 ann:ver；任何寫入做完就換版本號＝舊暫存失效
   （比直接刪鍵保險：讀的人剛好拿到舊表、寫的人同時寫完清掉、讀的人再放回去——放回去的是舊鍵，沒人會再讀到）。
   有人直接改試算表（不經本 API）→ 清單最多 5 分鐘後才看到；get 用列號讀回要是同一個 ann_id 才算，不然掃一次最新清單 */
function listRows_() {
  var cache = CacheService.getScriptCache(), key = 'ann:list:' + (cache.get('ann:ver') || '0');
  var hit = cacheGetBig_(cache, key);
  if (hit) { try { return JSON.parse(hit); } catch (e) { /* 壞掉就重讀 */ } }
  var t = load_('fact_announce', true), rows = [], idx = {};
  t.rows.forEach(function (r) { if (r.deleted !== 'Y' && r.ann_id) { rows.push(annView_(r, false)); idx[r.ann_id] = r._row; } });
  var v = { rows: rows, idx: idx };
  try { cachePutBig_(cache, key, JSON.stringify(v), LIST_TTL); } catch (e) { /* 放不進去就每次讀 */ }
  return v;
}
function listCacheClear_() {
  try { var c = CacheService.getScriptCache(); c.put('ann:ver', String((parseInt(c.get('ann:ver') || '0', 10) || 0) + 1), 21600); } catch (e) { /* 清不掉就等 5 分鐘自然過期 */ }
}
function list_(p, who) {
  return { data: { rows: listRows_().rows, today: today_(), who: who } };
}
/* 讀一列成物件（同 load_ 的欄位規則） */
function rowObj_(sh, H, rn) {
  var v = sh.getRange(rn, 1, 1, H.length).getValues()[0], o = { _row: rn };
  H.forEach(function (h, j) { o[h] = NUM_COLS[h] ? v[j] : str_(v[j]); });
  return o;
}
/* v2：找一則公告（含內文）。先用清單暫存的列號直接讀那一列（讀回 ann_id 要相同）；對不上→掃一次清單（不含內文）定位，再只讀那一列的 content_html_1～4 */
function annRow_(id) {
  if (!id) return null;
  var sh = ss_().getSheetByName('fact_announce'); if (!sh) throw fail_('找不到分頁 fact_announce', 'setup');
  var H = TABS.fact_announce, rn = 0;
  try { rn = listRows_().idx[id] || 0; } catch (e) { rn = 0; }
  if (rn >= 2 && rn <= sh.getLastRow()) { var r = rowObj_(sh, H, rn); if (r.ann_id === id) return r.deleted === 'Y' ? null : r; }
  var t = load_('fact_announce', true), hit = t.rows.filter(function (x) { return x.ann_id === id && x.deleted !== 'Y'; })[0];
  if (!hit) return null;
  var segs = SEG_COLS.fact_announce, v = sh.getRange(hit._row, H.indexOf(segs[0]) + 1, 1, segs.length).getValues()[0];
  segs.forEach(function (h, j) { hit[h] = str_(v[j]); });
  return hit;
}
function get_(p, who) {
  var id = str_(p.ann_id), r = annRow_(id);
  if (!r) throw fail_('找不到公告 ' + id, 'notfound');
  var att = load_('fact_announce_att').rows.filter(function (a) { return a.ann_id === id && a.deleted !== 'Y'; })
    .map(function (a) { return { att_id: a.att_id, name: a.file_name, mime: a.mime, size: Number(a.size) || 0, url: a.url }; });
  var o = annView_(r, true); o.att = att;
  return { data: o };
}
function cleanTxt_(s, max) { return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').slice(0, max || 500); }
function save_(p, who) {
  var a = p.ann || {}, t = load_('fact_announce'), id = str_(a.ann_id), row = null;
  var title = cleanTxt_(a.title, 200).trim(); if (!title) throw fail_('標題必填', 'invalid');
  var sd = normDate_(a.start_date), ed = normDate_(a.end_date);
  if (sd && !/^\d{4}-\d{2}-\d{2}$/.test(sd)) throw fail_('公告開始日格式要 YYYY-MM-DD', 'invalid');
  if (ed && !/^\d{4}-\d{2}-\d{2}$/.test(ed)) throw fail_('公告結束日格式要 YYYY-MM-DD', 'invalid');
  if (sd && ed && sd > ed) throw fail_('開始日不能晚於結束日', 'invalid');
  var html = String(a.html || ''), text = cleanTxt_(a.text || htmlText_(html), 45000);
  var segs = split_(html, SEG_N);
  if (id) { row = t.rows.filter(function (x) { return x.ann_id === id; })[0]; if (!row) throw fail_('找不到公告 ' + id, 'notfound');
    if (a.base_updated && str_(row.updated_at) !== str_(a.base_updated)) throw fail_('這則公告剛被別人改過，請重新讀取再改', 'conflict'); }
  else id = 'A' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
  var o = { ann_id: id, src: row ? row.src : (a.src || 'dash'), nueip_id: row ? row.nueip_id : str_(a.nueip_id), category: cleanTxt_(a.category, 50), type: cleanTxt_(a.type, 20) || '一般公告',
    title: title, start_date: sd, end_date: ed, pinned: a.pinned ? 'Y' : '', audience: cleanTxt_(a.audience, 300), creator: row ? row.creator : (cleanTxt_(a.creator, 50) || who),
    created_at: row ? row.created_at : ((a.src === 'nueip' && a.created_at) ? cleanTxt_(a.created_at, 30) : now_()), updated_at: now_(), updated_by: who, content_text: text,
    content_html_1: segs[0] || '', content_html_2: segs[1] || '', content_html_3: segs[2] || '', content_html_4: segs[3] || '',
    att_count: row ? row.att_count : 0, deleted: '', deleted_at: '' };
  put_(t, row ? row._row : nextRow_(t), o);
  CacheService.getScriptCache().remove('stat');
  return { id: id, data: { ann_id: id, updated_at: o.updated_at }, msg: (row ? '更新' : '新增') + '公告：' + title };
}
function del_(p, who) {
  var id = str_(p.ann_id), t = load_('fact_announce'), row = t.rows.filter(function (x) { return x.ann_id === id; })[0];
  if (!row) throw fail_('找不到公告 ' + id, 'notfound');
  putCols_(t, row._row, { deleted: 'Y', deleted_at: now_(), updated_by: who }, function (h) { return h === 'deleted' || h === 'deleted_at' || h === 'updated_by'; });
  var at = load_('fact_announce_att'), trash = sub_('_已刪除');
  at.rows.filter(function (a) { return a.ann_id === id && a.deleted !== 'Y'; }).forEach(function (a) {
    try { var f = DriveApp.getFileById(a.drive_file_id); if (inRoot_(f)) f.moveTo(trash); } catch (e) { }
    putCols_(at, a._row, { deleted: 'Y' }, function (h) { return h === 'deleted'; });
  });
  CacheService.getScriptCache().remove('stat');
  return { id: id, data: { ann_id: id }, msg: '刪除（標記）公告 ' + row.title };
}
function upload_(p, who) {
  var id = str_(p.ann_id), t = load_('fact_announce'), row = t.rows.filter(function (x) { return x.ann_id === id && x.deleted !== 'Y'; })[0];
  if (!row) throw fail_('找不到公告 ' + id + '（請先存公告再上傳附檔）', 'notfound');
  var at = load_('fact_announce_att'), have = at.rows.filter(function (a) { return a.ann_id === id && a.deleted !== 'Y'; });
  if (have.length >= MAX_ATT) throw fail_('每則公告最多 ' + MAX_ATT + ' 個附檔', 'invalid');
  var name = cleanTxt_(p.name, 150).replace(/[\\\/:*?"<>|]/g, '_') || 'file', mime = cleanTxt_(p.mime, 100) || 'application/octet-stream';
  var bytes = Utilities.base64Decode(String(p.b64 || ''));
  if (!bytes.length) throw fail_('檔案是空的', 'invalid');
  if (bytes.length > MAX_FILE) throw fail_('檔案超過 10MB', 'invalid');
  var folder = subOf_(sub_('附檔'), id), f = folder.createFile(Utilities.newBlob(bytes, mime, name));
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (se) { }   /* 單檔「知道連結可檢視」；v1.1：資料夾本身已是「知道連結」時 Drive 不准單檔設得更窄（存取遭拒），略過即可，檔案照樣能經資料夾權限開啟 */
  var aid = 'F' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100);
  put_(at, nextRow_(at), { att_id: aid, ann_id: id, file_name: name, mime: mime, size: bytes.length, drive_file_id: f.getId(), url: f.getUrl(), src_url: cleanTxt_(p.src_url, 500), uploaded_at: now_(), deleted: '' });
  putCols_(t, row._row, { att_count: have.length + 1 }, function (h) { return h === 'att_count'; });
  return { id: id, data: { att_id: aid, url: f.getUrl(), name: name }, msg: '上傳附檔 ' + name };
}
/* 內文圖片：貼進內文的圖片（data:）存成 Drive 檔，內文改用縮圖網址；不算附檔、不進 fact_announce_att */
function uploadImg_(p, who) {
  var id = str_(p.ann_id), t = load_('fact_announce', true);
  if (!t.rows.some(function (x) { return x.ann_id === id && x.deleted !== 'Y'; })) throw fail_('找不到公告 ' + id, 'notfound');
  var mime = cleanTxt_(p.mime, 50); if (!/^image\/(png|jpe?g|gif|webp)$/.test(mime)) throw fail_('只接受 png／jpg／gif／webp 圖片', 'invalid');
  var bytes = Utilities.base64Decode(String(p.b64 || ''));
  if (!bytes.length || bytes.length > MAX_FILE) throw fail_('圖片是空的或超過 10MB', 'invalid');
  var name = 'img-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100) + '.' + mime.split('/')[1].replace('jpeg', 'jpg');
  var f = subOf_(sub_('內文圖片'), id).createFile(Utilities.newBlob(bytes, mime, name));
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (se) { }   /* 同 upload_：被拒就略過 */
  return { id: id, data: { file_id: f.getId(), src: 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w1600' }, msg: '內文圖片 ' + name };
}
function attDel_(p, who) {
  var aid = str_(p.att_id), at = load_('fact_announce_att'), a = at.rows.filter(function (x) { return x.att_id === aid && x.deleted !== 'Y'; })[0];
  if (!a) throw fail_('找不到附檔', 'notfound');
  try { var f = DriveApp.getFileById(a.drive_file_id); if (inRoot_(f)) f.moveTo(sub_('_已刪除')); } catch (e) { }
  putCols_(at, a._row, { deleted: 'Y' }, function (h) { return h === 'deleted'; });
  var t = load_('fact_announce'), row = t.rows.filter(function (x) { return x.ann_id === a.ann_id; })[0];
  if (row) putCols_(t, row._row, { att_count: Math.max(0, (Number(row.att_count) || 1) - 1) }, function (h) { return h === 'att_count'; });
  return { id: a.ann_id, data: { att_id: aid }, msg: '刪除附檔 ' + a.file_name };
}

/* ================= 工作清單 ================= */
/* 一次性（2026-10-04）：NUEIP 匯入時 v1 的 setSharing 被拒，139 個附檔已存進「附檔/<公告ID>/」但沒登記。
   本函式只補寫 fact_announce_att 與 att_count，不搬、不刪任何檔案；可重跑（已登記的 Drive 檔會略過）。在編輯器執行。 */
function fixAttIndex20261004() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var t = load_('fact_announce', true), at = load_('fact_announce_att');
    var byId = {}; t.rows.forEach(function (r) { if (r.deleted !== 'Y') byId[r.ann_id] = r; });
    var have = {}; at.rows.forEach(function (a) { if (a.drive_file_id) have[a.drive_file_id] = 1; });
    var before = at.rows.length, add = [], skipped = 0, orphan = [], folders = 0;
    var it = sub_('附檔').getFolders();
    while (it.hasNext()) {
      var fd = it.next(), id = fd.getName(), row = byId[id], fs = fd.getFiles(); folders++;
      while (fs.hasNext()) {
        var f = fs.next();
        if (!row) { orphan.push(id + '/' + f.getName()); continue; }
        if (have[f.getId()]) { skipped++; continue; }
        var made = f.getDateCreated();
        add.push({ att_id: 'F' + Utilities.formatDate(made, TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100), ann_id: id, file_name: f.getName(),
          mime: f.getMimeType(), size: f.getSize(), drive_file_id: f.getId(), url: f.getUrl(), src_url: row.nueip_id ? 'nueip:' + row.nueip_id : '',
          uploaded_at: Utilities.formatDate(made, TZ, 'yyyy-MM-dd HH:mm:ss'), deleted: '' });
        have[f.getId()] = 1;
      }
    }
    if (add.length) {
      var r0 = nextRow_(at), H = at.H;
      if (r0 + add.length - 1 > at.sh.getMaxRows()) at.sh.insertRowsAfter(at.sh.getMaxRows(), add.length + 50);
      var rg = at.sh.getRange(r0, 1, add.length, H.length);
      rg.setNumberFormats(add.map(function () { return H.map(function (h) { return NUM_COLS[h] ? '0' : '@'; }); }));
      rg.setValues(add.map(function (o) { return H.map(function (h) { return cell_(h, o[h]); }); }));
    }
    var cnt = {}; load_('fact_announce_att').rows.forEach(function (a) { if (a.deleted !== 'Y') cnt[a.ann_id] = (cnt[a.ann_id] || 0) + 1; });
    var fixed = 0;
    t.rows.forEach(function (r) {
      var n = cnt[r.ann_id] || 0;
      if ((Number(r.att_count) || 0) !== n) { putCols_(t, r._row, { att_count: n }, function (h) { return h === 'att_count'; }); fixed++; }
    });
    var msg = '附檔資料夾 ' + folders + ' 個；補登 ' + add.length + ' 個（已登記略過 ' + skipped + '）；附檔清單 ' + before + ' → ' + (before + add.length) + ' 列；更新附檔數 ' + fixed + ' 則；找不到公告的檔案 ' + orphan.length;
    log_('補登程式', 'fixAttIndex', '', true, msg);
    Logger.log(msg + (orphan.length ? '\n' + orphan.join('\n') : ''));
    return msg;
  } finally { lock.releaseLock(); }
}

function workView_(r) {
  return { work_id: r.work_id, src: r.src, nueip_id: r.nueip_id, item: r.item, owner: r.owner, creator: r.creator, date: r.date, due_date: r.due_date, done_date: r.done_date,
    progress: r.progress, importance: r.importance, origin: r.origin, text: r.content_text, html: str_(r.content_html_1) + str_(r.content_html_2), updated_at: r.updated_at,
    created_at: r.created_at, creator_store: r.creator_store || '',
    targets: (function () { try { return r.targets ? JSON.parse(r.targets) : null; } catch (e) { return null; } })(),
    flow: (function () { try { return r.flow ? JSON.parse(r.flow) : null; } catch (e) { return null; } })(),   /* v19 */
    att: (function () { try { var a = r.att ? JSON.parse(r.att) : null; if (a && a.files) a.files = a.files.map(function (f) { return { aid: f.aid, name: f.name, size: f.size, mime: f.mime, url: f.url }; }); return a; } catch (e) { return null; } })() };   /* v11：交辦對象、附件 */   /* v10：加 created_at、creator_store（手機 App 判斷「我發的」與能不能改） */
}
function workList_(p, who) {
  /* v5.2：結果暫存 5 分鐘（同公告清單的 ann:ver 版本號；寫入後 listCacheClear_ 換號＝失效）；放不進去就照常每次讀 */
  var cache = CacheService.getScriptCache(), key = 'work:list:' + (cache.get('ann:ver') || '0'), hit = null;
  try { hit = cacheGetBig_(cache, key); } catch (e) { hit = null; }
  if (hit) { try { return { data: JSON.parse(hit) }; } catch (e) { /* 壞掉就重讀 */ } }
  var t = load_('fact_work'), d = load_('fact_work_discuss'), by = discBy_(d.rows);
  var data = { rows: t.rows.filter(function (r) { return r.deleted !== 'Y' && r.work_id; }).map(function (r) { var o = workView_(r); o.discuss = by[r.work_id] || []; return o; }) };
  try { cachePutBig_(cache, key, JSON.stringify(data), LIST_TTL); } catch (e) { }
  return { data: data };
}
/* v5：留言 → 給前端的樣子（附檔 JSON 解開；不回 Drive 檔案 ID 以外的內部欄位） */
function parseAtt_(s) { try { var a = JSON.parse(String(s || '[]')); return Array.isArray(a) ? a : []; } catch (e) { return []; } }
function discView_(x) {
  return { disc_id: x.disc_id || '', author: x.author, role: x.role || '', ts: x.ts, text: x.text, src: x.src || '',
    att: parseAtt_(x.att).map(function (a) { return { name: a.name, size: Number(a.size) || 0, mime: a.mime || '', url: a.url }; }) };
}
/* 依工作編號分組、不含已刪除、時間舊到新（NUEIP 舊討論的時間只有到分或到日，字串比照樣正確） */
function discBy_(rows) {
  var by = {};
  rows.forEach(function (x) { if (x.deleted === 'Y' || !x.work_id) return; (by[x.work_id] = by[x.work_id] || []).push(x); });
  Object.keys(by).forEach(function (k) {
    by[k] = by[k].map(function (x, i) { return { x: x, i: i }; })
      .sort(function (a, b) { return String(a.x.ts).localeCompare(String(b.x.ts)) || a.i - b.i; })
      .map(function (o) { return discView_(o.x); });
  });
  return by;
}
/* v5 防灌：CacheService 計數（呼叫端已拿到腳本鎖，不會互搶）；超過就擋 */
function rate_(key, max, sec, msg) {
  var c = CacheService.getScriptCache(), n = parseInt(c.get(key) || '0', 10) || 0;
  if (n >= max) throw fail_(msg, 'rate');
  c.put(key, String(n + 1), sec);
}
/* v5（2026-10-07）：工作留言（免密碼；104 指定員工公告裡的「點這裡留言」連過來）。要填名字；身分（店別／職稱）可空白。
   附檔：每則 ≤ DISC_MAX_FILES 個、每個 ≤10MB、合計 ≤20MB、副檔名要在 DISC_EXT；存「工作討論附檔/<工作編號>/」（只在根資料夾底下建）。
   先全部檢查完才建檔，避免檢查到一半失敗留下孤兒檔。 */
function discussAdd_(p, who) {
  var id = str_(p.work_id), row = id ? workRowLite_(id) : null;   /* v16：只找這一列，不整張讀 */
  if (!id || !row) throw fail_('找不到這件工作（可能已刪除）', 'notfound');
  var author = cleanTxt_(p.author, 30).replace(/\s+/g, ' ').trim();
  if (!author) throw fail_('請填寫你的名字', 'invalid');
  var role = cleanTxt_(p.role, 30).replace(/\s+/g, ' ').trim();
  var text = cleanTxt_(p.text, DISC_TEXT_MAX + 50).replace(/\r\n?/g, '\n').trim();
  if (text.length > DISC_TEXT_MAX) throw fail_('留言最多 ' + DISC_TEXT_MAX + ' 字', 'invalid');
  var files = Array.isArray(p.files) ? p.files : [];
  if (!text && !files.length) throw fail_('請輸入留言內容或附上檔案', 'invalid');
  if (files.length > DISC_MAX_FILES) throw fail_('每則留言最多 ' + DISC_MAX_FILES + ' 個檔案', 'invalid');
  var blobs = [], total = 0;
  files.forEach(function (f) {
    var name = cleanTxt_(f && f.name, 150).replace(/[\\\/:*?"<>|]/g, '_').trim() || 'file', m = name.match(/\.([A-Za-z0-9]{1,5})$/), ext = m ? m[1].toLowerCase() : '';
    if (DISC_EXT.indexOf(ext) < 0) throw fail_('「' + name + '」的檔案類型不收（可上傳：' + DISC_EXT.join('、') + '）', 'invalid');
    var bytes = Utilities.base64Decode(String((f && f.b64) || ''));
    if (!bytes.length) throw fail_('「' + name + '」是空的', 'invalid');
    if (bytes.length > DISC_MAX_FILE) throw fail_('「' + name + '」超過 10MB', 'invalid');
    total += bytes.length;
    if (total > DISC_MAX_TOTAL) throw fail_('這次附的檔案合計超過 20MB，請分成幾則留言', 'invalid');
    blobs.push({ blob: Utilities.newBlob(bytes, cleanTxt_(f.mime, 100) || 'application/octet-stream', name), size: bytes.length });
  });
  rate_('disc:w:' + id, 10, 60, '這件工作 1 分鐘內留言太多次，請稍後再送');
  rate_('disc:all', 30, 60, '全站 1 分鐘內留言太多，請稍後再送');
  rate_('disc:day:' + today_(), 500, 86400, '今天的留言量已達上限（500 則），請聯絡管理者');
  var att = [];
  if (blobs.length) {
    var folder = subOf_(sub_('工作討論附檔'), id);
    blobs.forEach(function (b) {
      var f = folder.createFile(b.blob);
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (se) { }   /* 同 upload_：資料夾已是「知道連結」時會被拒，略過 */
      att.push({ name: b.blob.getName(), size: b.size, mime: b.blob.getContentType(), id: f.getId(), url: f.getUrl() });
    });
  }
  var d = sheetTail_('fact_work_discuss');   /* v16：不再整張讀（4,000 多列），只抓表頭、最後列號 */
  var o = { work_id: id, author: author, ts: now_(), text: text, disc_id: 'D' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100),
    role: role, att: att.length ? JSON.stringify(att) : '', src: 'web', deleted: '', deleted_at: '' };
  putRow_(d, nextRow_(d), o);   /* v16：一次寫整列（原本一格一格寫，約 20 次試算表呼叫） */
  /* v18.7（2026-12-01 經營者：「已經有人開始回覆，為什麼還標示未開始」）：別人回覆 → 未開始自動改進行中（只改這一格，updated_at 不動，免得發的人正在改時被擋） */
  var autoProg = false, cName = String(row.creator || '').replace(/（.*$/, '').trim();
  if ((row.progress || '未開始') === '未開始' && !/系統紀錄/.test(role) && !(cName && appNameMatch_(author, cName))) {
    ss_().getSheetByName('fact_work').getRange(row._row, TABS.fact_work.indexOf('progress') + 1).setNumberFormat('@').setValue('進行中');
    autoProg = true;
  }
  /* v16：App 帶 pushLater＝先回應、推播由 App 另外呼叫 discussPush（回覆不用等推播）；電腦版沒帶照舊當場推 */
  if (!p.pushLater) pushReply_(id, author, role);
  else { try { CacheService.getScriptCache().put('dpush:' + o.disc_id, JSON.stringify({ id: id, author: author, role: role }), 21600); } catch (ce) { } }
  var mine = discOf_(id);
  return { id: id, data: { disc_id: o.disc_id, discuss: mine, progress: autoProg ? '進行中' : undefined },
    msg: '留言 ' + o.disc_id + '：' + author + (role ? '（' + role + '）' : '') + '｜' + row.item + (att.length ? '｜附檔 ' + att.length + ' 個' : '') + (autoProg ? '｜進度自動改進行中' : '') };
}
/* v5 一次性升級（2026-10-07，在編輯器執行；可重跑）：
   ①先把 fact_work_discuss 整張複製成「backup_fact_work_discuss_20261007」（已存在就不再複製）
   ②表頭第 5～10 欄補 disc_id／role／att／src／deleted／deleted_at（原 4 欄不動；已有字且不同就停）
   ③舊討論補留言編號 N＋列號、來源 nueip（只填空白格，已有的不改）④建「工作討論附檔」資料夾 */
function setupV5_20261007() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = ss_(), name = 'fact_work_discuss', sh = ss.getSheetByName(name), H = TABS[name];
    if (!sh) throw new Error('找不到分頁 ' + name);
    var bk = 'backup_' + name + '_20261007', before = Math.max(0, sh.getLastRow() - 1);
    if (!ss.getSheetByName(bk)) sh.copyTo(ss).setName(bk);
    var cur = sh.getRange(1, 1, 1, H.length).getValues()[0].map(function (x) { return String(x).trim(); });
    for (var i = 0; i < H.length; i++) {
      if (!cur[i]) sh.getRange(1, i + 1).setValue(H[i]).setFontWeight('bold').setBackground('#FFF3E0');
      else if (cur[i] !== H[i]) throw new Error(name + ' 表頭第 ' + (i + 1) + ' 欄是「' + cur[i] + '」，應為「' + H[i] + '」，停止升級');
    }
    ensureTab_(ss, name);
    var n = 0, last = sh.getLastRow();
    if (last > 1) {
      var ci = H.indexOf('disc_id') + 1, cs = H.indexOf('src') + 1;
      var ids = sh.getRange(2, ci, last - 1, 1).getValues(), src = sh.getRange(2, cs, last - 1, 1).getValues(), wid = sh.getRange(2, 1, last - 1, 1).getValues();
      for (var r = 0; r < ids.length; r++) {
        if (!String(wid[r][0]).trim()) continue;
        if (!String(ids[r][0]).trim()) { ids[r][0] = 'N' + ('00000' + (r + 2)).slice(-6); n++; }
        if (!String(src[r][0]).trim()) src[r][0] = 'nueip';
      }
      sh.getRange(2, ci, last - 1, 1).setNumberFormat('@').setValues(ids);
      sh.getRange(2, cs, last - 1, 1).setNumberFormat('@').setValues(src);
    }
    sub_('工作討論附檔');
    var after = Math.max(0, sh.getLastRow() - 1);
    try { CacheService.getScriptCache().remove('stat'); } catch (ce) { }
    var msg = name + ' 升級完成：表頭 ' + H.length + ' 欄；舊討論補留言編號 ' + n + ' 列；資料列 ' + before + ' → ' + after + '（應相同）；備份分頁 ' + bk;
    log_('升級程式', 'setupV5', '', true, msg); Logger.log(msg); return msg;
  } finally { lock.releaseLock(); }
}
function workSave_(p, who) {
  var w = p.work || {}, t = load_('fact_work'), id = str_(w.work_id), row = null;
  var item = cleanTxt_(w.item, 200).trim(); if (!item) throw fail_('工作項目必填', 'invalid');
  if (id) { row = t.rows.filter(function (x) { return x.work_id === id; })[0]; if (!row) throw fail_('找不到工作 ' + id, 'notfound'); }
  else id = 'W' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
  var html = String(w.html || ''), segs = split_(html, 2);
  var o = { work_id: id, src: row ? row.src : (w.src || 'dash'), nueip_id: row ? row.nueip_id : str_(w.nueip_id), item: item, owner: cleanTxt_(w.owner, 100), creator: row ? row.creator : (cleanTxt_(w.creator, 50) || who),
    date: normDate_(w.date), due_date: normDate_(w.due_date), done_date: normDate_(w.done_date), progress: cleanTxt_(w.progress, 20), importance: cleanTxt_(w.importance, 10), origin: cleanTxt_(w.origin, 20),
    content_text: cleanTxt_(w.text || htmlText_(html), 45000), content_html_1: segs[0] || '', content_html_2: segs[1] || '',
    created_at: row ? row.created_at : ((w.src === 'nueip' && w.created_at) ? cleanTxt_(w.created_at, 30) : now_()), updated_at: now_(), updated_by: who, deleted: '', deleted_at: '' };
  put_(t, row ? row._row : nextRow_(t), o);
  CacheService.getScriptCache().remove('stat');
  return { id: id, data: { work_id: id }, msg: (row ? '更新' : '新增') + '工作：' + item };
}
function workDel_(p, who) {
  var id = str_(p.work_id), t = load_('fact_work'), row = t.rows.filter(function (x) { return x.work_id === id; })[0];
  if (!row) throw fail_('找不到工作 ' + id, 'notfound');
  putCols_(t, row._row, { deleted: 'Y', deleted_at: now_(), updated_by: who }, function (h) { return h === 'deleted' || h === 'deleted_at' || h === 'updated_by'; });
  CacheService.getScriptCache().remove('stat');
  return { id: id, data: { work_id: id }, msg: '刪除（標記）工作 ' + row.item };
}
function options_(p, who) {
  var o = {}; load_('dim_option').rows.sort(function (a, b) { return (Number(a.sort) || 0) - (Number(b.sort) || 0); }).forEach(function (r) { (o[r.kind] = o[r.kind] || []).push(r.value); });
  return { data: o };
}
function optSave_(p, who) {
  var kind = str_(p.kind), value = cleanTxt_(p.value, 50).trim();
  if (['category', 'type', 'progress', 'importance'].indexOf(kind) < 0 || !value) throw fail_('選單種類或值不對', 'invalid');
  var t = load_('dim_option'); if (t.rows.some(function (r) { return r.kind === kind && r.value === value; })) return { data: { dup: true } };
  put_(t, nextRow_(t), { kind: kind, value: value, sort: t.rows.length + 1 });
  return { id: value, data: { kind: kind, value: value }, msg: '新增選單 ' + kind + '：' + value };
}
/* 一次性匯入（NUEIP 匯出檔，儀表板「匯入」分頁上傳）：以 nueip_id 判斷是否已匯入（重匯同一批不會重複） */
function importBatch_(p, who) {
  var kind = str_(p.kind), items = p.items || [], batch = str_(p.batch) || stamp_(), n = 0, skip = 0, ids = {};
  if (!Array.isArray(items) || items.length > 60) throw fail_('每批最多 60 筆', 'invalid');
  if (kind === 'announce') {
    var t = load_('fact_announce'), have = {}; t.rows.forEach(function (r) { if (r.nueip_id) have[r.nueip_id] = 1; });
    t.rows.forEach(function (r) { if (r.nueip_id) ids[r.nueip_id] = r.ann_id; });
    items.forEach(function (a) { a.nueip_id = str_(a.nueip_id); if (!a.nueip_id || have[a.nueip_id]) { skip++; return; } a.src = 'nueip'; delete a.ann_id; var r = save_({ ann: a }, who); ids[a.nueip_id] = r.id; have[a.nueip_id] = 1; n++; });
  } else if (kind === 'work') {
    var w = load_('fact_work'), hw = {}; w.rows.forEach(function (r) { if (r.nueip_id) hw[r.nueip_id] = 1; });
    var dt = load_('fact_work_discuss');
    w.rows.forEach(function (r) { if (r.nueip_id) ids[r.nueip_id] = r.work_id; });
    items.forEach(function (x) { x.nueip_id = str_(x.nueip_id); if (!x.nueip_id || hw[x.nueip_id]) { skip++; return; } x.src = 'nueip'; delete x.work_id; var r = workSave_({ work: x }, who); ids[x.nueip_id] = r.id; hw[x.nueip_id] = 1; n++;
      (x.discuss || []).forEach(function (d) { put_(dt, nextRow_(dt), { work_id: r.id, author: cleanTxt_(d.author, 50), ts: cleanTxt_(d.ts, 30), text: cleanTxt_(d.text, 5000) }); }); });
  } else throw fail_('kind 要是 announce 或 work', 'invalid');
  var m = load_('meta_import'); put_(m, nextRow_(m), { ts: now_(), batch: batch, kind: kind, count: n, note: '略過已匯入 ' + skip });
  return { id: batch, data: { imported: n, skipped: skip, ids: ids }, msg: '匯入 ' + kind + ' ' + n + ' 筆（略過 ' + skip + '）' };
}

/* ================= 試算表工具 ================= */
var _ss = null;
function ss_() {
  if (_ss) return _ss;
  var id = PropertiesService.getScriptProperties().getProperty('DB_ID');
  if (!id) throw fail_('資料庫還沒建立（請在編輯器執行 setup）', 'setup');
  _ss = SpreadsheetApp.openById(id); return _ss;
}
function load_(name, skipSeg) {
  var sh = ss_().getSheetByName(name); if (!sh) throw fail_('找不到分頁 ' + name, 'setup');
  var H = TABS[name], last = sh.getLastRow(), rows = [];
  if (last > 1) {
    var skip = skipSeg ? (SEG_COLS[name] || []) : [];
    var v = sh.getRange(2, 1, last - 1, H.length).getValues();
    v.forEach(function (r, i) { var o = { _row: i + 2 }; H.forEach(function (h, j) { if (skip.indexOf(h) < 0) o[h] = NUM_COLS[h] ? r[j] : str_(r[j]); }); rows.push(o); });
  }
  return { sh: sh, H: H, rows: rows };
}
function nextRow_(t) { var r = t.sh.getLastRow() + 1; if (r > t.sh.getMaxRows()) t.sh.insertRowsAfter(t.sh.getMaxRows(), 200); return r; }
function put_(t, rowNo, obj) { putCols_(t, rowNo, obj, function () { return true; }); }
function putCols_(t, rowNo, obj, pred) {
  var H = t.H;
  H.forEach(function (h, j) {
    if (!pred(h) || obj[h] === undefined) return;
    var rg = t.sh.getRange(rowNo, j + 1);
    if (!NUM_COLS[h]) rg.setNumberFormat('@');
    rg.setValue(cell_(h, obj[h]));
  });
}
/* v16：用 work_id 找 fact_work 的一列（TextFinder），只回 item／deleted 等文字欄；找不到或已刪回 null */
function workRowLite_(id) {
  var sh = ss_().getSheetByName('fact_work'), H = TABS.fact_work, ci = H.indexOf('work_id') + 1;
  var hits = sh.getRange(1, ci, sh.getLastRow(), 1).createTextFinder(id).matchEntireCell(true).findAll();
  for (var i = 0; i < hits.length; i++) {
    var r = hits[i].getRow(); if (r < 2) continue;
    var v = sh.getRange(r, 1, 1, H.length).getValues()[0], o = { _row: r };
    H.forEach(function (h, j) { if ((SEG_COLS.fact_work || []).indexOf(h) < 0) o[h] = NUM_COLS[h] ? v[j] : str_(v[j]); });
    if (o.work_id === id && o.deleted !== 'Y') return o;
  }
  return null;
}
/* v16：只拿表頭＋列數（不讀資料），給「只要新增一列」的寫入用 */
function sheetTail_(name) { var sh = ss_().getSheetByName(name); if (!sh) throw fail_('找不到分頁 ' + name, 'setup'); return { sh: sh, H: TABS[name], rows: [] }; }
/* v16：一次寫整列；文字欄先設純文字格式（跟 putCols_ 一樣），沒給的欄位留空 */
function putRow_(t, rowNo, obj) {
  var H = t.H, rg = t.sh.getRange(rowNo, 1, 1, H.length);
  rg.setNumberFormats([H.map(function (h) { return NUM_COLS[h] ? 'General' : '@'; })]);
  rg.setValues([H.map(function (h) { return obj[h] === undefined ? '' : cell_(h, obj[h]); })]);
}
/* v16：只讀某件工作的留言（用 TextFinder 找列號，不整張讀） */
function discOf_(id) {
  var t = sheetTail_('fact_work_discuss'), H = t.H, out = [];
  var hits = t.sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findAll();
  hits.forEach(function (c) {
    var r = c.getRow(); if (r < 2) return;
    var v = t.sh.getRange(r, 1, 1, H.length).getValues()[0], o = { _row: r };
    H.forEach(function (h, j) { o[h] = NUM_COLS[h] ? v[j] : str_(v[j]); });
    out.push(o);
  });
  return discBy_(out)[id] || [];
}
function cell_(h, v) { if (v === null || v === undefined) return ''; if (NUM_COLS[h]) { if (v === '') return ''; var n = Number(v); return isFinite(n) ? n : 0; } return safe_(str_(v)); }
function safe_(s) { return /^[=+'@-]/.test(s) ? "'" + s : s; }
function split_(s, n) {
  var out = [], i = 0;
  while (i < s.length) { var end = Math.min(i + SEG_MAX, s.length); if (end < s.length) { var hi = s.charCodeAt(end - 1); if (hi >= 0xD800 && hi <= 0xDBFF) end--; } out.push(s.slice(i, end)); i = end; }
  if (out.length > n) throw fail_('內容太長（' + s.length + ' 字，上限 ' + (SEG_MAX * n) + ' 字），請把圖片改用附檔、或精簡內容', 'toobig');
  return out;
}
function htmlText_(h) { return String(h || '').replace(/<style[\s\S]*?<\/style>/gi, '').replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|tr|li|h\d)>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/\n{3,}/g, '\n\n').trim(); }
function log_(who, act, id, ok, msg) {
  try {
    var sh = ss_().getSheetByName('log'); var r = sh.getLastRow() + 1; if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
    sh.getRange(r, 1, 1, 6).setNumberFormat('@').setValues([[now_(), safe_(String(who || '')), safe_(String(act || '')), safe_(String(id || '')), ok ? 'Y' : 'N', safe_(String(msg || '').slice(0, 500))]]);
    if (r > LOG_KEEP + 500) sh.deleteRows(2, r - 1 - LOG_KEEP);
  } catch (e) { }
}
function hash_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)).slice(0, 32); }
/* CacheService 一個鍵最多 100KB：超過就切塊（每塊 ≤30,000 個字＝UTF-8 最多 90KB；不切在 emoji 代理對中間），主鍵只放「#塊數」；太大（>40 塊）就不暫存 */
var CACHE_CHUNK = 30000, CACHE_MAX_CHUNKS = 40;
function cachePutBig_(cache, key, s, ttl) {
  s = String(s);
  if (s.length <= CACHE_CHUNK) { cache.put(key, s, ttl); return; }
  var parts = {}, n = 0, i = 0;
  while (i < s.length) {
    var end = Math.min(i + CACHE_CHUNK, s.length), hi = s.charCodeAt(end - 1);
    if (end < s.length && hi >= 0xD800 && hi <= 0xDBFF) end--;
    parts[key + ':' + n] = s.slice(i, end); n++; i = end;
    if (n > CACHE_MAX_CHUNKS) return;
  }
  cache.putAll(parts, ttl);
  cache.put(key, '#' + n, ttl);
}
function cacheGetBig_(cache, key) {
  var head = cache.get(key);
  if (head === null || head === undefined) return null;
  if (head.charAt(0) !== '#') return head;
  var n = parseInt(head.slice(1), 10), keys = [];
  for (var i = 0; i < n; i++) keys.push(key + ':' + i);
  var all = cache.getAll(keys), s = '';
  for (i = 0; i < n; i++) { var c = all[key + ':' + i]; if (c === null || c === undefined) return null; s += c; }
  return s;
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function stamp_() { return Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmm'); }
function str_(v) { if (v === null || v === undefined) return ''; if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss'); return String(v); }
function normDate_(v) { if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd'); var s = str_(v).trim(); if (!s) return ''; var m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/); return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : s; }
function fail_(msg, code) { var e = new Error(msg); if (code) e.code = code; return e; }
function errMsg_(err) { return String((err && err.message) || err || '未知錯誤'); }

/* =====================================================================
 * v6（2026-10-13，經營者「門市今日」：每店開店第一眼看的頁面 static/store-today.html）
 *   ① 交辦事項：店長／區主管／總部都能交辦；週期＝指定日期／每天／每週／每月／每季／每半年；夥伴打勾＋寫名字＋處理狀況。
 *   ② 團體訂位聯絡資料（姓名、電話、人數…）：只在「店密碼」驗過後才回（讀「DIYBC 團體訂位」gb_bookings）。
 *   密碼都在「儀表板權限中心」dim_auth：
 *     store_1～store_12＝各店夥伴密碼（看頁面、打勾）；task_store_1～12＝店長交辦密碼（只管自己的店）；
 *     task_zone_n1／n2／n3／cs＝區主管（北一／北二／北三／中南）；task_hq＝總部（全部 12 店）。
 *   storeAuthSetup：只補「還沒有的列」（密碼空白＝還不能用，經營者在權限管理後台設好密碼才生效）；第一次會先備份 dim_auth 分頁。
 * ===================================================================== */
var GB_SS_ID = '1NrMGw6BOvMJigKfdAFNM1Np6KCa5cd6SEIBqzrmFLAQ', GB_TAB = 'gb_bookings';
var AUTHC_SS_ID = '1_aXfjX-JKo8rr9EJRjiRxhSR0zdMSJfL3I4f0FjIxj4', AUTHC_TAB = 'dim_auth';
/* 店號｜標準店名｜短名｜區代號｜團體訂位表的店名（與決策中心 dim_store_map「訂位」欄一致） */
var STORE_DEF = [
  [1, '台中精明店', '精明', 'cs', '台中精明店'], [2, '台中草悟道店', '草悟道', 'cs', '台中草悟道店'],
  [3, '台北南京店', '南京', 'n1', '台北南京店'], [4, '台北士林店', '士林', 'n1', '台北士林店'],
  [5, '台南Focus店', 'Focus', 'cs', '台南Focus店'], [6, '新竹文化店', '新竹', 'cs', '新竹文化店'],
  [7, '新北板橋店', '板橋', 'n2', '新北板橋店'], [8, '新北新店店', '新店', 'n1', '新北新店店'],
  [9, '桃園中壢店', '中壢', 'n3', '桃園中壢店'], [10, '桃園藝文店', '藝文', 'n3', '桃園藝文店'],
  [11, '台北遠百信義A13店', 'A13', 'n2', '台北遠百信義A13店'], [12, '高雄SKM Park店', 'SKM', 'cs', '高雄SKM Park店']
];
var ZONE_DEF = { n1: '北一區', n2: '北二區', n3: '北三區', cs: '中南區' };
var TASK_FREQ = { once: '指定日期', daily: '每天', weekly: '每週', monthly: '每月', quarterly: '每季', halfyear: '每半年' };
var DONE_TAIL = 30000;   /* 打勾紀錄只讀最後 3 萬列（約 4～6 個月；週期最長半年，超過的早就換下一次了） */
var TASK_TITLE_MAX = 40, TASK_NOTE_MAX = 300, DONE_NOTE_MAX = 200, WHO_MAX = 20, GROUP_DAYS = 14;
TABS.dim_task = ['task_id', 'stores', 'title', 'note', 'freq', 'rule', 'start_date', 'end_date', 'creator_role', 'creator_name',
  'created_at', 'updated_at', 'updated_by', 'deleted', 'deleted_at'];
TABS.fact_task_done = ['task_id', 'store', 'occ', 'who', 'note', 'ts', 'deleted', 'deleted_at', 'deleted_by'];
ACTIONS.storeDay = storeDay_; ACTIONS.taskDone = taskDone_; ACTIONS.taskUndo = taskUndo_;
ACTIONS.taskAuth = taskAuth_; ACTIONS.taskList = taskList_; ACTIONS.taskSave = taskSave_; ACTIONS.taskDel = taskDel_;
ACTIONS.storeAuthSetup = storeAuthSetup_;
['storeDay', 'taskDone', 'taskUndo', 'taskAuth', 'taskList', 'taskSave', 'taskDel', 'storeAuthSetup'].forEach(function (a) { OPEN[a] = 1; });   /* 這些動作自己驗密碼（各店／各角色不同密碼），不走 announce 的密碼 */
['taskDone', 'taskUndo', 'taskSave', 'taskDel', 'storeAuthSetup'].forEach(function (a) { WRITES[a] = 1; });

function storeOf_(sid) { sid = Number(sid); for (var i = 0; i < STORE_DEF.length; i++) if (STORE_DEF[i][0] === sid) return { id: sid, name: STORE_DEF[i][1], short: STORE_DEF[i][2], zone: STORE_DEF[i][3], gb: STORE_DEF[i][4] }; throw fail_('店號不對', 'bad'); }
function zoneStores_(z) { return STORE_DEF.filter(function (s) { return s[3] === z; }).map(function (s) { return s[0]; }); }
/* v7：帶 hpw＝總部密碼（task_hq），可看任何一家店；沒帶照舊驗這家店的店密碼 */
function storeAuth_(p) {
  var st = storeOf_(p.store);
  if (String(p.hpw || '').trim()) {
    try { auth_(p.hpw, DASH_HQ); } catch (e) { Utilities.sleep(600); throw fail_(errMsg_(e).replace(/^密碼不對/, '體驗中心密碼不對').replace('請輸入密碼', '請輸入體驗中心密碼'), 'auth'); }
    return st;
  }
  try { auth_(p.spw, 'store_' + st.id); } catch (e) { Utilities.sleep(600); throw fail_(errMsg_(e).replace(/^密碼不對/, '店密碼不對').replace('請輸入密碼', '請輸入店密碼'), 'auth'); }
  return st;
}
/* 交辦身分：role＝store（店長，只管這家店）｜zone（區主管，管這家店所在的區）｜hq（總部，全部）。只驗選的那一種，避免猜錯把別的密碼鎖住 */
function mgrAuth_(p) {
  var st = storeOf_(p.store), role = String(p.role || ''), dash, scope, label;
  if (role === 'store') { dash = 'store_' + st.id; scope = [st.id]; label = st.short + '店'; }   /* v7：一店一組密碼（原 task_store_N 店長交辦密碼不再使用） */
  else if (role === 'zone') { dash = 'task_zone_' + st.zone; scope = zoneStores_(st.zone); label = ZONE_DEF[st.zone] + '區主管'; }
  else if (role === 'hq') { dash = 'task_hq'; scope = STORE_DEF.map(function (s) { return s[0]; }); label = '體驗中心'; }
  else throw fail_('請選身分', 'bad');
  try { auth_(p.mpw, dash); } catch (e) { Utilities.sleep(600); throw fail_(errMsg_(e).replace(/^密碼不對/, '交辦密碼不對').replace('請輸入密碼', '請輸入交辦密碼'), 'auth'); }
  return { role: role, scope: scope, label: label, store: st };
}
function loadTail_(name, n) {
  var sh = ss_().getSheetByName(name), H = TABS[name], last = sh.getLastRow(), rows = [];
  if (last > 1) {
    var from = Math.max(2, last - n + 1), v = sh.getRange(from, 1, last - from + 1, H.length).getValues();
    v.forEach(function (r, i) { var o = { _row: from + i }; H.forEach(function (h, j) { o[h] = str_(r[j]); }); rows.push(o); });
  }
  return { sh: sh, H: H, rows: rows };
}
function ensureStoreTabs_() {
  var ss = ss_();
  ['dim_task', 'fact_task_done'].forEach(function (n) { if (!ss.getSheetByName(n)) ensureTab_(ss, n); });
}

/* ---------- 週期：算「最近一次該做的日子」（≤ 今天） ---------- */
function ymd_(y, m, d) { var dt = new Date(y, m - 1, d); return Utilities.formatDate(dt, TZ, 'yyyy-MM-dd'); }
function dim_(y, m) { return new Date(y, m, 0).getDate(); }
function dayIn_(y, m, d) { return d === 'L' ? dim_(y, m) : Math.min(Number(d), dim_(y, m)); }
function addMonths_(y, m, k) { var t = (y * 12 + (m - 1)) + k; return [Math.floor(t / 12), (t % 12) + 1]; }
function latestOcc_(t, today) {
  var y = Number(today.slice(0, 4)), m = Number(today.slice(5, 7)), rule = String(t.rule || ''), occ = '';
  if (t.freq === 'daily') occ = today;
  else if (t.freq === 'once') occ = (rule && rule <= today) ? rule : '';
  else if (t.freq === 'weekly') {
    var days = rule.split(',').map(Number).filter(function (x) { return x >= 1 && x <= 7; });
    var base = new Date(Number(today.slice(0, 4)), m - 1, Number(today.slice(8, 10)));
    for (var k = 0; k < 7 && !occ; k++) {
      var dt = new Date(base.getTime() - k * 86400000), wd = dt.getDay() || 7;
      if (days.indexOf(wd) >= 0) occ = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd');
    }
  } else if (t.freq === 'monthly') {
    var d0 = rule === 'L' ? 'L' : Number(rule) || 1, c = ymd_(y, m, dayIn_(y, m, d0));
    if (c <= today) occ = c; else { var pm = addMonths_(y, m, -1); occ = ymd_(pm[0], pm[1], dayIn_(pm[0], pm[1], d0)); }
  } else if (t.freq === 'quarterly' || t.freq === 'halfyear') {
    var len = t.freq === 'quarterly' ? 3 : 6, parts = rule.split('-'), mi = Math.min(Math.max(Number(parts[0]) || 1, 1), len), dd = parts[1] === 'L' ? 'L' : (Number(parts[1]) || 1);
    var ps = Math.floor((m - 1) / len) * len + 1;
    for (var back = 0; back < 3 && !occ; back++) {
      var st = addMonths_(y, ps, -len * back), tm = addMonths_(st[0], st[1], mi - 1), cand = ymd_(tm[0], tm[1], dayIn_(tm[0], tm[1], dd));
      if (cand <= today) occ = cand;
    }
  }
  if (occ && t.start_date && occ < t.start_date) occ = '';
  if (occ && t.end_date && occ > t.end_date) occ = '';
  return occ;
}
var WD_TXT = ['', '一', '二', '三', '四', '五', '六', '日'];
function taskWhen_(t) {
  var r = String(t.rule || ''), mi, dd;
  if (t.freq === 'daily') return '每天';
  if (t.freq === 'once') return r.slice(5).replace('-', '/');
  if (t.freq === 'weekly') return '每週' + r.split(',').map(function (x) { return WD_TXT[Number(x)] || ''; }).join('、');
  if (t.freq === 'monthly') return '每月' + (r === 'L' ? '月底' : r + '號');
  var parts = r.split('-'); mi = parts[0]; dd = parts[1] === 'L' ? '月底' : parts[1] + '號';
  if (t.freq === 'quarterly') return '每季第' + mi + '個月' + dd;
  return '每半年第' + mi + '個月' + dd;
}
/* 下一次要做的日子（≥ 今天；最多往後找 400 天）：給交辦清單顯示「下次：MM/DD」，新增在週期中間的交辦從下一次才開始 */
function nextOcc_(t, today) {
  var base = new Date(Number(today.slice(0, 4)), Number(today.slice(5, 7)) - 1, Number(today.slice(8, 10)));
  for (var k = 0; k < 400; k++) { var d = Utilities.formatDate(new Date(base.getTime() + k * 86400000), TZ, 'yyyy-MM-dd'); if (latestOcc_(t, d) === d) return d; }
  return '';
}
function tasksFor_(sid) {
  return load_('dim_task').rows.filter(function (t) {
    return t.deleted !== 'Y' && String(t.stores || '').split(',').map(Number).indexOf(Number(sid)) >= 0;
  });
}

/* ---------- 夥伴：今天這家店的全部資料 ---------- */
function storeDay_(p) {
  var st = storeAuth_(p); ensureStoreTabs_();
  var today = today_(), done = {};
  loadTail_('fact_task_done', DONE_TAIL).rows.forEach(function (d) { if (d.deleted !== 'Y' && Number(d.store) === st.id) done[d.task_id + '|' + d.occ] = d; });
  var tasks = [];
  tasksFor_(st.id).forEach(function (t) {
    var occ = latestOcc_(t, today); if (!occ) return;
    var d = done[t.task_id + '|' + occ];
    if (d && String(d.ts).slice(0, 10) !== today) return;   /* 之前就做完的不再顯示，只留今天打勾的讓大家看到 */
    tasks.push({ id: t.task_id, title: t.title, note: t.note, freq: t.freq, when: taskWhen_(t), occ: occ,
      st: d ? 'done' : (occ < today ? 'late' : 'today'), who: d ? d.who : '', doneNote: d ? d.note : '', doneAt: d ? String(d.ts).slice(11, 16) : '',
      by: t.creator_role === 'hq' ? '體驗中心' : (t.creator_role === 'zone' ? '區主管' : '店長') });
  });
  var ord = { late: 0, today: 1, done: 2 };
  tasks.sort(function (a, b) { return ord[a.st] - ord[b.st] || String(a.occ).localeCompare(String(b.occ)) || String(a.title).localeCompare(String(b.title)); });
  return { data: { store: { id: st.id, name: st.name, short: st.short }, today: today, at: now_(), tasks: tasks, groups: groupsFor_(st, today) } };
}
/* 團體訂位（今天起 GROUP_DAYS 天、已取消不列）：姓名、電話、人數、訂金狀態、甜點。只回這家店。
   2026-10-13 (2)：名單改讀「DIYBC 訂位資料」近期訂位 fact_reservations_future（門市今日打開時每 10 分鐘可重抓近 7 天，比團體表一天 2 輪新），
   再從團體表 gb_bookings 補「應付訂金、備註、目的」（res_id＝團體表 id），甜點從 fact_future_menu（同一次重抓寫的）補；
   近期訂位讀不到才退回只用團體表。團體＝類別含大組／包館／包場、或 8 人以上（與團體 GAS 同規則）；
   會員是「客服訂位」且備註有「卡位」＝門市／客服卡位，不是真客人，不列。 */
var RSV_SS_ID = '13NI3vGV4MSsngeO_DecVYKrOzky-fXCsN9ActscJorQ', RSV_FUT_TAB = 'fact_reservations_future', RSV_MENU_TAB = 'fact_future_menu';
var GROUP_CAT_RE = /大組|包館|包場/, GROUP_MIN_SIZE = 8;
function hhmm_(v) { if (v instanceof Date) return Utilities.formatDate(v, TZ, 'HH:mm'); var m = String(v || '').match(/(\d{1,2}):(\d{2})/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : String(v || ''); }
/* 讀一張表。fixedHead＝寫入程式用的欄位順序（訂位管線照「位置」寫入，第一列標題不一定跟著改），有給就照位置對欄名，不看標題文字 */
var RSV_FUT_HEAD = ['res_id', 'date', 'store', 'slot', 'member_name', 'phone', 'line_uid', 'email', 'category', 'party_size', 'recipes', 'companions',
  'order_total', 'paid', 'status', 'attended', 'purpose', 'member_level', 'note', 'group_id', 'fetched_at'];   /* ＝訂位管線 CFG.HEADERS（改那邊要同步改這裡） */
var RSV_MENU_HEAD = ['date', 'store', 'slot', 'category', 'party_size', 'status', 'menu', 'fetched_at'];   /* ＝訂位管線 FM_HEAD */
function tabRows_(ssId, tab, fixedHead) {
  var sh = SpreadsheetApp.openById(ssId).getSheetByName(tab); if (!sh || sh.getLastRow() < 2) return { ix: {}, rows: [] };
  var v = sh.getDataRange().getValues(), ix = {};
  (fixedHead || v[0]).forEach(function (h, i) { ix[String(h).trim()] = i; });
  return { ix: ix, rows: v.slice(1) };
}
function menuList_(raw) {
  var a = raw; if (typeof a === 'string') { try { a = JSON.parse(a); } catch (e) { a = null; } }
  if (!Array.isArray(a)) return [];
  return a.map(function (x) { var n = Array.isArray(x) ? x[0] : (x && x.n), q = Array.isArray(x) ? x[1] : (x && x.q); n = String(n || '').replace(/^.*｜/, '').replace(/\s*\((葷|可做全素|全素|信義、高雄無法製作)\)/g, '').trim(); return n ? { n: n, q: Number(q) || 1 } : null; }).filter(Boolean);
}
function gbMenu_(s) { return menuList_(String(s || '').split(';').map(function (x) { var a = x.split('|'); return [a[0], a[1]]; })); }
function groupsFor_(st, today) {
  var endD = Utilities.formatDate(new Date(Date.now() + GROUP_DAYS * 86400000), TZ, 'yyyy-MM-dd');
  var gb = {}, gbList = [], gbAt = '';
  try {
    var G = tabRows_(GB_SS_ID, GB_TAB), gi = G.ix;
    G.rows.forEach(function (r) {
      if (String(r[gi.store]).trim() !== st.gb) return;
      var d = normDate_(r[gi.date]); if (!d || d < today || d > endD) return;
      var o = { id: String(r[gi.id] || ''), d: d, t: hhmm_(r[gi.slot]), name: String(r[gi.member] || ''), phone: String(r[gi.phone] || ''), size: Number(r[gi.size]) || 0,
        cat: String(r[gi.category] || ''), stTxt: String(r[gi.status_text] || ''), status: String(r[gi.status] || ''), purpose: String(r[gi.purpose] || ''), memo: String(r[gi.memo] || ''),
        menu: gbMenu_(r[gi.menu]), paid: Number(r[gi.paid]) || 0, deposit: gi.deposit === undefined ? 0 : (Number(r[gi.deposit]) || 0) };
      if (o.id) gb[o.id] = o;
      gbList.push(o);
      if (gi.scanned_at !== undefined && str_(r[gi.scanned_at]) > gbAt) gbAt = str_(r[gi.scanned_at]);
    });
  } catch (e) { }
  var rows = [], src = 'future', futAt = '';
  try {
    var F = tabRows_(RSV_SS_ID, RSV_FUT_TAB, RSV_FUT_HEAD), fi = F.ix, menus = {};
    if (fi.res_id === undefined || fi.member_name === undefined) throw new Error('近期訂位欄位不對');
    try {
      var M = tabRows_(RSV_SS_ID, RSV_MENU_TAB, RSV_MENU_HEAD), mi = M.ix;
      M.rows.forEach(function (r) { if (String(r[mi.store]).trim() === st.gb) menus[normDate_(r[mi.date]) + '|' + hhmm_(r[mi.slot]) + '|' + (Number(r[mi.party_size]) || 0)] = menuList_(r[mi.menu]); });
    } catch (eM) { }
    F.rows.forEach(function (r) {
      if (String(r[fi.store]).trim() !== st.gb) return;
      var at = str_(r[fi.fetched_at]); if (at > futAt) futAt = at;
      var d = normDate_(r[fi.date]); if (!d || d < today || d > endD) return;
      var status = String(r[fi.status] || ''); if (status === '已取消') return;
      var cat = String(r[fi.category] || ''), size = Number(r[fi.party_size]) || 0, name = String(r[fi.member_name] || ''), note = String(r[fi.note] || '');
      if (!(GROUP_CAT_RE.test(cat) || size >= GROUP_MIN_SIZE)) return;
      if (name.indexOf('客服訂位') >= 0 && /卡位/.test(note)) return;   // 客服／門市卡位
      var t = hhmm_(r[fi.slot]), g = gb[String(r[fi.res_id] || '')] || null, mk = d + '|' + t + '|' + size;
      rows.push({ d: d, t: t, name: name, phone: String(r[fi.phone] || ''), size: size, cat: cat, stTxt: status,
        purpose: String(r[fi.purpose] || '') || (g ? g.purpose : ''), memo: g ? g.memo : '', menu: menus[mk] || (g ? g.menu : []),
        paid: Number(r[fi.paid]) || 0, deposit: g ? g.deposit : 0 });
    });
  } catch (eF) {
    src = 'gb';   // 近期訂位讀不到 → 只用團體表（一天 2 輪）
    rows = gbList.filter(function (o) { return o.status !== 'canceled'; }).map(function (o) { return { d: o.d, t: o.t, name: o.name, phone: o.phone, size: o.size, cat: o.cat, stTxt: o.stTxt, purpose: o.purpose, memo: o.memo, menu: o.menu, paid: o.paid, deposit: o.deposit }; });
  }
  rows.sort(function (a, b) { return (a.d + a.t).localeCompare(b.d + b.t); });
  return { ok: true, rows: rows, src: src, at: src === 'future' ? futAt : gbAt };
}
function cleanWho_(s) { var w = cleanTxt_(s, WHO_MAX).trim(); if (!w) throw fail_('請寫名字', 'bad'); return w; }
function taskDone_(p) {
  var st = storeAuth_(p); ensureStoreTabs_();
  var who = cleanWho_(p.who), note = cleanTxt_(p.note, DONE_NOTE_MAX).trim(), today = today_();
  rate_('td:' + st.id, 40, 60, '按太快了，請等一下再按');
  var t = tasksFor_(st.id).filter(function (x) { return x.task_id === String(p.task_id); })[0];
  if (!t) throw fail_('這件交辦已經刪除了，請重新整理', 'gone');
  var occ = latestOcc_(t, today); if (!occ) throw fail_('這件今天不用做', 'bad');
  var tb = loadTail_('fact_task_done', DONE_TAIL);
  var dup = tb.rows.filter(function (d) { return d.deleted !== 'Y' && d.task_id === t.task_id && Number(d.store) === st.id && d.occ === occ; })[0];
  if (dup) return { id: t.task_id, msg: st.short + ' 已有人打勾（' + dup.who + '）', data: { already: true, who: dup.who } };
  put_(tb, nextRow_(tb), { task_id: t.task_id, store: String(st.id), occ: occ, who: who, note: note, ts: now_(), deleted: '' });
  return { id: t.task_id, msg: st.short + '｜' + who + '｜' + t.title, data: { ok: true } };
}
function taskUndo_(p) {
  var st = storeAuth_(p); ensureStoreTabs_();
  var who = cleanWho_(p.who), tb = loadTail_('fact_task_done', DONE_TAIL), today = today_(), hit = null;
  tb.rows.forEach(function (d) { if (d.deleted !== 'Y' && d.task_id === String(p.task_id) && Number(d.store) === st.id && d.occ === String(p.occ) && String(d.ts).slice(0, 10) === today) hit = d; });
  if (!hit) throw fail_('只能取消今天打的勾', 'bad');
  putCols_(tb, hit._row, { deleted: 'Y', deleted_at: now_(), deleted_by: who }, function (h) { return h === 'deleted' || h === 'deleted_at' || h === 'deleted_by'; });
  return { id: hit.task_id, msg: st.short + '｜取消打勾｜' + who, data: { ok: true } };
}

/* ---------- 交辦管理（店長／區主管／總部） ---------- */
function taskAuth_(p) { var a = mgrAuth_(p); return { data: { role: a.role, label: a.label, scope: a.scope, stores: STORE_DEF.filter(function (s) { return a.scope.indexOf(s[0]) >= 0; }).map(function (s) { return { id: s[0], short: s[2] }; }) } }; }
function taskView_(t) {
  return { id: t.task_id, stores: String(t.stores || '').split(',').map(Number).filter(Boolean), title: t.title, note: t.note, freq: t.freq, rule: t.rule,
    when: taskWhen_(t), next: nextOcc_(t, today_()), start: t.start_date, end: t.end_date, role: t.creator_role, by: t.creator_name, at: String(t.updated_at || t.created_at || '').slice(0, 16) };
}
function canEdit_(a, t) { return String(t.stores || '').split(',').map(Number).every(function (s) { return a.scope.indexOf(s) >= 0; }); }
function taskList_(p) {
  var a = mgrAuth_(p); ensureStoreTabs_();
  var rows = load_('dim_task').rows.filter(function (t) {
    return t.deleted !== 'Y' && String(t.stores || '').split(',').map(Number).some(function (s) { return a.scope.indexOf(s) >= 0; });
  }).map(function (t) { var v = taskView_(t); v.canEdit = canEdit_(a, t); return v; });
  rows.sort(function (x, y) { return String(y.at).localeCompare(String(x.at)); });
  return { data: { rows: rows } };
}
function checkRule_(freq, rule) {
  rule = String(rule || '').trim();
  if (!TASK_FREQ[freq]) throw fail_('請選多久做一次', 'bad');
  if (freq === 'daily') return '';
  if (freq === 'once') { if (!/^\d{4}-\d{2}-\d{2}$/.test(rule)) throw fail_('請選日期', 'bad'); return rule; }
  if (freq === 'weekly') { var w = rule.split(',').map(Number).filter(function (x) { return x >= 1 && x <= 7; }); if (!w.length) throw fail_('請選星期幾', 'bad'); return w.sort().join(','); }
  if (freq === 'monthly') { if (rule === 'L') return 'L'; var d = Number(rule); if (!(d >= 1 && d <= 31)) throw fail_('請選幾號', 'bad'); return String(d); }
  var parts = rule.split('-'), len = freq === 'quarterly' ? 3 : 6, mi = Number(parts[0]), dd = parts[1];
  if (!(mi >= 1 && mi <= len)) throw fail_('請選第幾個月', 'bad');
  if (dd !== 'L') { dd = Number(dd); if (!(dd >= 1 && dd <= 31)) throw fail_('請選幾號', 'bad'); }
  return mi + '-' + dd;
}
function taskSave_(p) {
  var a = mgrAuth_(p); ensureStoreTabs_();
  var who = cleanWho_(p.who), title = cleanTxt_(p.title, TASK_TITLE_MAX).trim(), note = cleanTxt_(p.note, TASK_NOTE_MAX).trim();
  if (!title) throw fail_('請寫要做什麼', 'bad');
  var freq = String(p.freq || ''), rule = checkRule_(freq, p.rule);
  var stores = (Array.isArray(p.stores) ? p.stores : String(p.stores || '').split(',')).map(Number).filter(function (s) { return a.scope.indexOf(s) >= 0; });
  stores = stores.filter(function (s, i) { return stores.indexOf(s) === i; }).sort(function (x, y) { return x - y; });
  if (!stores.length) throw fail_('請選要交辦給哪幾家店', 'bad');
  var start = /^\d{4}-\d{2}-\d{2}$/.test(String(p.start || '')) ? String(p.start) : today_();
  if (freq === 'once') start = rule;   /* 指定日期：開始日就是那天（不會因為今天才建而被擋掉） */
  var end = /^\d{4}-\d{2}-\d{2}$/.test(String(p.end || '')) ? String(p.end) : '';
  if (end && end < start) throw fail_('結束日不能早於開始日', 'bad');
  var tb = load_('dim_task'), id = String(p.id || '');
  if (id) {
    var t = tb.rows.filter(function (x) { return x.task_id === id && x.deleted !== 'Y'; })[0];
    if (!t) throw fail_('這件交辦已經刪除了', 'gone');
    if (!canEdit_(a, t)) throw fail_('這件是更上層交辦的，你不能改', 'deny');
    if (p.base && String(p.base) !== String(t.updated_at)) throw fail_('別人剛改過這件，請重新整理再改', 'conflict');
    putCols_(tb, t._row, { stores: stores.join(','), title: title, note: note, freq: freq, rule: rule, start_date: start, end_date: end, updated_at: now_(), updated_by: a.label + ' ' + who },
      function (h) { return ['stores', 'title', 'note', 'freq', 'rule', 'start_date', 'end_date', 'updated_at', 'updated_by'].indexOf(h) >= 0; });
    return { id: id, msg: a.label + '｜' + who + '｜修改｜' + title, data: { id: id } };
  }
  rate_('ts:' + a.role + ':' + a.store.id, 30, 600, '新增太多了，請 10 分鐘後再試');
  id = 'T' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
  put_(tb, nextRow_(tb), { task_id: id, stores: stores.join(','), title: title, note: note, freq: freq, rule: rule, start_date: start, end_date: end,
    creator_role: a.role, creator_name: a.label + ' ' + who, created_at: now_(), updated_at: now_(), updated_by: a.label + ' ' + who, deleted: '' });
  return { id: id, msg: a.label + '｜' + who + '｜新增｜' + title + '｜' + stores.join(','), data: { id: id } };
}
function taskDel_(p) {
  var a = mgrAuth_(p); ensureStoreTabs_();
  var who = cleanWho_(p.who), tb = load_('dim_task'), t = tb.rows.filter(function (x) { return x.task_id === String(p.id) && x.deleted !== 'Y'; })[0];
  if (!t) throw fail_('這件交辦已經刪除了', 'gone');
  if (!canEdit_(a, t)) throw fail_('這件是更上層交辦的，你不能刪', 'deny');
  putCols_(tb, t._row, { deleted: 'Y', deleted_at: now_(), updated_by: a.label + ' ' + who }, function (h) { return h === 'deleted' || h === 'deleted_at' || h === 'updated_by'; });
  return { id: t.task_id, msg: a.label + '｜' + who + '｜刪除｜' + t.title, data: { ok: true } };
}

/* ---------- 一次性設定：權限中心 dim_auth 補列（只補沒有的；密碼空白，經營者在權限管理後台設定） ---------- */
function storeAuthSetup_() {
  var ss = SpreadsheetApp.openById(AUTHC_SS_ID), sh = ss.getSheetByName(AUTHC_TAB);
  if (!sh) throw fail_('找不到權限中心 dim_auth', 'setup');
  var want = [];
  STORE_DEF.forEach(function (s) { want.push(['store_' + s[0], '門市今日｜' + s[2] + '（夥伴）', 720, '門市今日頁：看頁面、打勾']); });
  STORE_DEF.forEach(function (s) { want.push(['task_store_' + s[0], '門市今日｜' + s[2] + '店長交辦', 12, '只能交辦給自己的店']); });
  Object.keys(ZONE_DEF).forEach(function (z) { want.push(['task_zone_' + z, '門市今日｜' + ZONE_DEF[z] + '區主管交辦', 12, '交辦給 ' + zoneStores_(z).join('、') + ' 號店']); });
  want.push(['task_hq', '門市今日｜總部交辦', 12, '交辦給全部 12 店']);
  var last = sh.getLastRow(), have = {};
  if (last > 1) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = 1; });
  var add = want.filter(function (w) { return !have[w[0]]; });
  if (!add.length) return { msg: '不用補', data: { added: 0 } };
  var bk = 'dim_auth_備份_' + stamp_();
  if (!ss.getSheetByName(bk)) sh.copyTo(ss).setName(bk);
  var rows = add.map(function (w) { return [w[0], w[1], '', w[2], 'Y', new Date(), w[3] + '（2026-10-13 補；密碼空白＝還不能用，請在權限管理後台設定）']; });
  sh.getRange(last + 1, 1, rows.length, 1).setNumberFormat('@');
  sh.getRange(last + 1, 3, rows.length, 1).setNumberFormat('@');
  sh.getRange(last + 1, 1, rows.length, 7).setValues(rows);
  return { msg: '補 ' + rows.length + ' 列；備份 ' + bk, data: { added: rows.length, backup: bk, before: last - 1 } };
}
/* v7.1 一次性（2026-10-22，經營者「期限在 2026/10/15 以前的工作清單都調整為已完成」；在編輯器執行，可重跑）：
   ①先把 fact_work 整張複製成「backup_fact_work_20261022」（已存在就不再複製）
   ②沒刪除、期限有填且 ≤ 2026-10-15、還沒完成（進度不是已完成且完成日空白）的工作 → 進度「已完成」、完成日 2026-10-22（批次調整日）
   ③只改 progress／done_date／updated_at／updated_by 四欄；資料列數前後要相同 ④清工作清單暫存（不然最多 5 分鐘後才看到） */
function closeWorkDue20261015() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var ss = ss_(), name = 'fact_work', sh = ss.getSheetByName(name);
    if (!sh) throw new Error('找不到分頁 ' + name);
    var bk = 'backup_' + name + '_20261022', before = Math.max(0, sh.getLastRow() - 1);
    if (!ss.getSheetByName(bk)) sh.copyTo(ss).setName(bk);
    var t = load_(name, true), CUT = '2026-10-15', DONE = '2026-10-22', who = '批次調整（經營者 10/22 交辦）', ids = [];
    var isOpen = function (w) { return w.deleted !== 'Y' && w.progress !== '已完成' && !w.done_date; };
    var openBefore = t.rows.filter(isOpen).length;
    t.rows.forEach(function (w) {
      if (!isOpen(w) || !w.due_date || w.due_date > CUT) return;
      putCols_(t, w._row, { progress: '已完成', done_date: DONE, updated_at: now_(), updated_by: who }, function (h) { return h === 'progress' || h === 'done_date' || h === 'updated_at' || h === 'updated_by'; });
      ids.push(w.work_id);
    });
    var after = Math.max(0, sh.getLastRow() - 1), openAfter = load_(name, true).rows.filter(isOpen).length;
    listCacheClear_(); try { CacheService.getScriptCache().remove('stat'); } catch (ce) { }
    var msg = name + ' 批次改已完成 ' + ids.length + ' 件（期限 ≤ ' + CUT + '）；未完成 ' + openBefore + ' → ' + openAfter + '；資料列 ' + before + ' → ' + after + '（應相同）；備份分頁 ' + bk;
    log_('批次程式', 'closeWorkDue20261015', ids.join(',').slice(0, 300), true, msg); Logger.log(msg); Logger.log(ids.join('\n')); return msg;
  } finally { lock.releaseLock(); }
}


/* ================= v8（2026-10-30）門市雜記 =================
   決策中心「📝 門市雜記」分頁：夥伴自由記事＋上傳圖片。全部用店密碼（store_N）或總部密碼（hpw）驗，只看得到、寫得到自己那家店。
   - 分頁 fact_store_note（第一次用到時自動建）：只新增；刪除＝標記 deleted（列不真刪、圖片不刪，留在「門市雜記/<店號>/」）。
   - 圖片：每則 ≤ NOTE_MAX_FILES 張、每張 ≤10MB、合計 ≤20MB，只收圖片副檔名；檔案設「知道連結可檢視」，畫面用 Drive 縮圖網址顯示。
   - noteList 回最近 NOTE_LIST_MAX 則（讀最後 NOTE_TAIL 列）。 */
TABS.fact_store_note = ['note_id', 'store', 'author', 'text', 'att', 'ts', 'deleted', 'deleted_at', 'deleted_by'];
var NOTE_TEXT_MAX = 2000, NOTE_MAX_FILES = 6, NOTE_TAIL = 20000, NOTE_LIST_MAX = 300;
var NOTE_EXT = ['jpg', 'jpeg', 'png', 'gif', 'webp', 'heic', 'heif'];
ACTIONS.noteList = noteList_; ACTIONS.noteAdd = noteAdd_; ACTIONS.noteDel = noteDel_;
['noteList', 'noteAdd', 'noteDel'].forEach(function (a) { OPEN[a] = 1; });   /* 自己驗店密碼 */
['noteAdd', 'noteDel'].forEach(function (a) { WRITES[a] = 1; });
function noteTab_() { var ss = ss_(); if (!ss.getSheetByName('fact_store_note')) ensureTab_(ss, 'fact_store_note'); }
function noteOut_(n) { var att = []; try { att = n.att ? JSON.parse(n.att) : []; } catch (e) { att = []; } return { id: n.note_id, author: n.author, text: n.text, ts: n.ts, att: att }; }
function noteList_(p) {
  var st = storeAuth_(p); noteTab_();
  var rows = loadTail_('fact_store_note', NOTE_TAIL).rows.filter(function (n) { return Number(n.store) === st.id && n.deleted !== 'Y'; });
  rows.sort(function (a, b) { return a.ts < b.ts ? 1 : (a.ts > b.ts ? -1 : 0); });
  return { data: { store: { id: st.id, short: st.short }, at: now_(), total: rows.length, notes: rows.slice(0, NOTE_LIST_MAX).map(noteOut_) } };
}
function noteAdd_(p) {
  var st = storeAuth_(p); noteTab_();
  var author = cleanTxt_(p.author, 30).replace(/\s+/g, ' ').trim();
  if (!author) throw fail_('請填寫你的名字', 'invalid');
  var text = cleanTxt_(p.text, NOTE_TEXT_MAX + 50).replace(/\r\n?/g, '\n').trim();
  if (text.length > NOTE_TEXT_MAX) throw fail_('每則最多 ' + NOTE_TEXT_MAX + ' 字', 'invalid');
  var files = Array.isArray(p.files) ? p.files : [];
  if (!text && !files.length) throw fail_('請寫一點內容或附上圖片', 'invalid');
  if (files.length > NOTE_MAX_FILES) throw fail_('每則最多 ' + NOTE_MAX_FILES + ' 張圖片', 'invalid');
  var blobs = [], total = 0;
  files.forEach(function (f, i) {
    var name = cleanTxt_(f && f.name, 150).replace(/[\\\/:*?"<>|]/g, '_').trim() || ('photo' + (i + 1) + '.jpg'), m = name.match(/\.([A-Za-z0-9]{1,5})$/), ext = m ? m[1].toLowerCase() : '';
    if (NOTE_EXT.indexOf(ext) < 0) throw fail_('「' + name + '」不是圖片（可上傳：' + NOTE_EXT.join('、') + '）', 'invalid');
    var bytes = Utilities.base64Decode(String((f && f.b64) || ''));
    if (!bytes.length) throw fail_('「' + name + '」是空的', 'invalid');
    if (bytes.length > DISC_MAX_FILE) throw fail_('「' + name + '」超過 10MB', 'invalid');
    total += bytes.length;
    if (total > DISC_MAX_TOTAL) throw fail_('這次的圖片合計超過 20MB，請分成幾則', 'invalid');
    blobs.push({ blob: Utilities.newBlob(bytes, cleanTxt_(f.mime, 100) || 'image/jpeg', name), size: bytes.length });
  });
  rate_('note:s:' + st.id, 20, 60, '這家店 1 分鐘內記太多則，請稍後再送');
  rate_('note:all', 60, 60, '全部門市 1 分鐘內記太多則，請稍後再送');
  rate_('note:day:' + today_(), 1000, 86400, '今天的門市雜記已達上限（1000 則），請聯絡管理者');
  var att = [];
  if (blobs.length) {
    var folder = subOf_(sub_('門市雜記'), String(st.id));
    blobs.forEach(function (b) {
      var f = folder.createFile(b.blob);
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (se) { }
      att.push({ name: b.blob.getName(), size: b.size, mime: b.blob.getContentType(), id: f.getId(), url: f.getUrl() });
    });
  }
  var t = loadTail_('fact_store_note', 1);
  var o = { note_id: 'N' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100), store: String(st.id), author: author, text: text,
    att: att.length ? JSON.stringify(att) : '', ts: now_(), deleted: '', deleted_at: '', deleted_by: '' };
  put_(t, nextRow_(t), o);
  return { id: o.note_id, data: { note: noteOut_(o) }, msg: '門市雜記 ' + o.note_id + '：' + st.short + '｜' + author + (att.length ? '｜圖片 ' + att.length + ' 張' : '') };
}
function noteDel_(p) {
  var st = storeAuth_(p); noteTab_();
  var who = cleanTxt_(p.who, 30).replace(/\s+/g, ' ').trim(); if (!who) throw fail_('請填寫你的名字', 'invalid');
  var id = String(p.id || ''), t = loadTail_('fact_store_note', NOTE_TAIL), n = t.rows.filter(function (x) { return x.note_id === id && Number(x.store) === st.id; })[0];
  if (!id || !n) throw fail_('找不到這則（可能已刪除）', 'notfound');
  if (n.deleted === 'Y') return { id: id, data: { id: id }, msg: '已刪除過' };
  putCols_(t, n._row, { deleted: 'Y', deleted_at: now_(), deleted_by: who }, function (h) { return h === 'deleted' || h === 'deleted_at' || h === 'deleted_by'; });
  return { id: id, data: { id: id }, msg: '刪除門市雜記 ' + id + '：' + st.short + '｜' + who };
}

/* =====================================================================
 * v9（2026-11-04，經營者：「各店面對體驗中心提出的各種活動和優惠辦法，常常搞不清楚，要在決策中心加入活動與優惠辦法的頁面，讓他們可以隨時查詢」）
 *   頁面 static/promo.html（決策中心 #promo）。一個活動一列 fact_promo；欄位固定：名稱、分類、對象、適用店、期間、優惠內容、使用條件、
 *   不可併用、POS 要按的折扣鍵、結帳怎麼做、常見問答、附件（圖片／PDF）。
 *   狀態：draft＝草稿（只有體驗中心看得到）｜live＝已確認（各店看得到）。進行中／即將開始／已結束由期間在前端算。
 *   讀：promoList 免密碼（只回 live、不含 hq_note）；帶發佈者密碼或體驗中心密碼（asHq）＝連草稿與內部備註一起回。
 *   寫：promoSave／promoDel／promoUpload／promoAttDel＝發佈者密碼（announce_pub）或體驗中心密碼（asHq＋task_hq），同公告。
 *   刪除＝標記刪除；附件存「活動優惠/<活動編號>/」（知道連結可檢視），刪附件＝搬到「_已刪除」。
 * ===================================================================== */
TABS.fact_promo = ['promo_id', 'status', 'title', 'kind', 'audience', 'stores', 'start_date', 'end_date', 'benefit', 'conditions', 'no_combine',
  'pos_keys', 'checkout', 'faq', 'hq_note', 'att', 'sort', 'src', 'created_at', 'updated_at', 'updated_by', 'confirmed_at', 'confirmed_by', 'deleted', 'deleted_at'];
NUM_COLS.sort = 1;
var PROMO_KINDS = ['自己人會員', '生日壽星', '優惠券・兌換券', '加購', '團體・企業', '合作・異業', '員工', '其他'];
var PROMO_TXT_MAX = 3000, PROMO_MAX_ATT = 6, PROMO_EXT = ['jpg', 'jpeg', 'png', 'gif', 'webp', 'pdf'];
ACTIONS.promoList = promoList_; ACTIONS.promoSave = promoSave_; ACTIONS.promoDel = promoDel_; ACTIONS.promoUpload = promoUpload_; ACTIONS.promoAttDel = promoAttDel_;
OPEN.promoList = 1;   /* 自己判斷有沒有帶管理密碼 */
['promoSave', 'promoDel', 'promoUpload', 'promoAttDel'].forEach(function (a) { WRITES[a] = 1; PUB_ONLY[a] = 1; });

function promoTab_() { var ss = ss_(); if (!ss.getSheetByName('fact_promo')) ensureTab_(ss, 'fact_promo'); return load_('fact_promo'); }
function promoAtt_(r) { try { return r.att ? JSON.parse(r.att) : []; } catch (e) { return []; } }
function promoOut_(r, hq) {
  var o = { promo_id: r.promo_id, status: r.status, title: r.title, kind: r.kind, audience: r.audience, stores: r.stores, start_date: r.start_date, end_date: r.end_date,
    benefit: r.benefit, conditions: r.conditions, no_combine: r.no_combine, pos_keys: r.pos_keys, checkout: r.checkout, faq: r.faq, att: promoAtt_(r),
    sort: Number(r.sort) || 0, updated_at: r.updated_at, confirmed_at: r.confirmed_at };
  if (hq) { o.hq_note = r.hq_note; o.src = r.src; o.updated_by = r.updated_by; o.confirmed_by = r.confirmed_by; o.created_at = r.created_at; }
  return o;
}
function promoList_(p) {
  var hq = false, pw = String(p.password || '').trim();
  if (pw) { auth_(pw, p.asHq ? DASH_HQ : DASH_PUB); hq = true; }   /* 密碼不對會丟錯（code auth） */
  var cache = CacheService.getScriptCache(), key = 'promo:' + (hq ? 'hq' : 'pub') + ':' + (cache.get('ann:ver') || '0'), hit = cacheGetBig_(cache, key);
  if (hit) { try { return { data: JSON.parse(hit) }; } catch (e) { } }
  var rows = ss_().getSheetByName('fact_promo') ? load_('fact_promo').rows : [];
  rows = rows.filter(function (r) { return r.promo_id && r.deleted !== 'Y' && (hq || r.status === 'live'); });
  var d = { today: today_(), at: now_(), hq: hq, kinds: PROMO_KINDS, rows: rows.map(function (r) { return promoOut_(r, hq); }) };
  try { cachePutBig_(cache, key, JSON.stringify(d), LIST_TTL); } catch (e) { }
  return { data: d };
}
function promoStores_(v) {
  var a = String(v || '').split(/[,，、\s]+/).map(Number).filter(function (n) { return n >= 1 && n <= 12; });
  a = a.filter(function (n, i) { return a.indexOf(n) === i; }).sort(function (x, y) { return x - y; });
  return a.length >= 12 ? '' : a.join(',');   /* 空白＝12 店全部 */
}
function promoSave_(p, who) {
  var a = p.promo || {}, t = promoTab_(), id = str_(a.promo_id), row = null;
  var title = cleanTxt_(a.title, 80).trim(); if (!title) throw fail_('活動名稱必填', 'invalid');
  var sd = normDate_(a.start_date), ed = normDate_(a.end_date);
  if (sd && !/^\d{4}-\d{2}-\d{2}$/.test(sd)) throw fail_('開始日格式要 YYYY-MM-DD', 'invalid');
  if (ed && !/^\d{4}-\d{2}-\d{2}$/.test(ed)) throw fail_('結束日格式要 YYYY-MM-DD', 'invalid');
  if (sd && ed && sd > ed) throw fail_('開始日不能晚於結束日', 'invalid');
  var status = a.status === 'live' ? 'live' : 'draft';
  if (id) {
    row = t.rows.filter(function (x) { return x.promo_id === id && x.deleted !== 'Y'; })[0]; if (!row) throw fail_('找不到活動 ' + id + '（可能已刪除）', 'notfound');
    if (a.base_updated && str_(row.updated_at) !== str_(a.base_updated)) throw fail_('這個活動剛被別人改過，請重新整理再改', 'conflict');
  } else id = 'P' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
  var tx = function (k, n) { return cleanTxt_(a[k], n || PROMO_TXT_MAX).replace(/\r\n?/g, '\n').trim(); };
  var kind = PROMO_KINDS.indexOf(a.kind) >= 0 ? a.kind : '其他';
  var becameLive = status === 'live' && (!row || row.status !== 'live');
  var o = { promo_id: id, status: status, title: title, kind: kind, audience: tx('audience', 200), stores: promoStores_(a.stores), start_date: sd, end_date: ed,
    benefit: tx('benefit'), conditions: tx('conditions'), no_combine: tx('no_combine'), pos_keys: tx('pos_keys', 500), checkout: tx('checkout'), faq: tx('faq'),
    hq_note: tx('hq_note'), att: row ? row.att : '', sort: Number(a.sort) || 0, src: row ? row.src : (cleanTxt_(a.src, 50) || 'dash'),
    created_at: row ? row.created_at : now_(), updated_at: now_(), updated_by: who,
    confirmed_at: becameLive ? now_() : (status === 'live' && row ? row.confirmed_at : ''), confirmed_by: becameLive ? who : (status === 'live' && row ? row.confirmed_by : ''),
    deleted: '', deleted_at: '' };
  put_(t, row ? row._row : nextRow_(t), o);
  return { id: id, data: { promo_id: id, updated_at: o.updated_at }, msg: (row ? '更新' : '新增') + '活動：' + title + '（' + (status === 'live' ? '已確認' : '草稿') + '）' };
}
function promoDel_(p, who) {
  var id = str_(p.promo_id), t = promoTab_(), row = t.rows.filter(function (x) { return x.promo_id === id && x.deleted !== 'Y'; })[0];
  if (!row) throw fail_('找不到活動 ' + id, 'notfound');
  putCols_(t, row._row, { deleted: 'Y', deleted_at: now_(), updated_by: who }, function (h) { return h === 'deleted' || h === 'deleted_at' || h === 'updated_by'; });
  return { id: id, data: { promo_id: id }, msg: '刪除（標記）活動 ' + row.title };
}
function promoUpload_(p, who) {
  var id = str_(p.promo_id), t = promoTab_(), row = t.rows.filter(function (x) { return x.promo_id === id && x.deleted !== 'Y'; })[0];
  if (!row) throw fail_('找不到活動 ' + id + '（請先存活動再上傳附件）', 'notfound');
  var att = promoAtt_(row); if (att.length >= PROMO_MAX_ATT) throw fail_('每個活動最多 ' + PROMO_MAX_ATT + ' 個附件', 'invalid');
  var name = cleanTxt_(p.name, 150).replace(/[\\\/:*?"<>|]/g, '_').trim() || 'file', m = name.match(/\.([A-Za-z0-9]{1,5})$/), ext = m ? m[1].toLowerCase() : '';
  if (PROMO_EXT.indexOf(ext) < 0) throw fail_('附件只收圖片或 PDF（' + PROMO_EXT.join('、') + '）', 'invalid');
  var bytes = Utilities.base64Decode(String(p.b64 || ''));
  if (!bytes.length) throw fail_('檔案是空的', 'invalid');
  if (bytes.length > MAX_FILE) throw fail_('檔案超過 10MB', 'invalid');
  var f = subOf_(sub_('活動優惠'), id).createFile(Utilities.newBlob(bytes, cleanTxt_(p.mime, 100) || 'application/octet-stream', name));
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (se) { }
  var x = { aid: 'F' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100), name: name, size: bytes.length, mime: f.getMimeType(), id: f.getId(), url: f.getUrl() };
  att.push(x);
  putCols_(t, row._row, { att: JSON.stringify(att), updated_at: now_(), updated_by: who }, function (h) { return h === 'att' || h === 'updated_at' || h === 'updated_by'; });
  return { id: id, data: { att: x }, msg: '活動附件 ' + name };
}
function promoAttDel_(p, who) {
  var id = str_(p.promo_id), aid = str_(p.aid), t = promoTab_(), row = t.rows.filter(function (x) { return x.promo_id === id && x.deleted !== 'Y'; })[0];
  if (!row) throw fail_('找不到活動 ' + id, 'notfound');
  var att = promoAtt_(row), x = att.filter(function (a) { return a.aid === aid; })[0];
  if (!x) throw fail_('找不到附件', 'notfound');
  try { var f = DriveApp.getFileById(x.id); if (inRoot_(f)) f.moveTo(sub_('_已刪除')); } catch (e) { }
  att = att.filter(function (a) { return a.aid !== aid; });
  putCols_(t, row._row, { att: att.length ? JSON.stringify(att) : '', updated_at: now_(), updated_by: who }, function (h) { return h === 'att' || h === 'updated_at' || h === 'updated_by'; });
  return { id: id, data: { aid: aid }, msg: '刪除活動附件 ' + x.name };
}

/* =====================================================================
 * v10（2026-11-26，經營者：「104 的工作清單限制太多，改用工作清單儀表板，做成店長能裝在手機上的 App」；「店長和體驗中心的人員都可以發送工作清單」）
 *   前端：static/work-app.html（可加到手機主畫面）。登入沿用決策中心：
 *     店長＝幾號店＋店密碼（dim_auth store_N）；體驗中心＝總部密碼（task_hq）。名字由使用者自己填（留言、發工作都記名字＋身分）。
 *   appAuth     驗密碼，回身分（不寫入）。
 *   appWork     工作清單精簡版：未完成＋近 APP_DAYS 天內完成／有留言的，含留言（免密碼，同 workList；用同一份 5 分鐘暫存）。
 *   appWorkSave 新增／修改工作。店長只能改「自己店發的」；體驗中心全部可改。新工作記 creator_store（1～12 或 hq）、src＝app。
 *               沒帶 text 就不動內容（電腦版用富文字寫的工作，在手機改進度不會把格式洗掉）。
 *   appWorkDel  標記刪除，權限同上。
 *   fact_work 第 21 欄 creator_store：第一次 appWorkSave／appWorkDel 時自動補表頭；補之前先把 fact_work 整張複製成 backup_fact_work_20261126（已有就不再複製）。
 *   舊的 workSave（電腦版管理者）不寫這欄（put_ 遇到沒給的欄位會跳過），不受影響。
 * ===================================================================== */
/* ---------------------------------------------------------------------
 * v11（2026-11-26 晚，經營者：「參考 104 的工作清單欄位讓我填寫」「我需要有上傳附件的功能」「人員異動後，如何發送工作清單給新人」→ 名單選「從 104 班表自動帶」）
 *   交辦對象（fact_work 第 22 欄 targets，JSON）：{ all:1（全體店長）, stores:[店號], groups:['甜點試做'], people:['姓名'] }。
 *     「交辦給誰」只記位置／群組，打開時才對名單 → 換店長、群組加新人，不用重發。owner 欄照舊寫成一句話給電腦版看。
 *   附件（第 23 欄 att，JSON）：{ note:'附件說明', files:[{aid,name,size,mime,id,url}] }；appWorkUpload 一次傳一個（≤10MB、每件最多 10 個），appWorkAttDel 搬到 _已刪除。
 *   人員名單 appMeta：門市＝排班資料倉 fact_schedule 這個月＋下個月（104 每天同步），每人歸到排班天數最多的那家店；
 *     體驗中心／出貨中心＝dim_app_staff（App 裡體驗中心維護）；群組＝dim_app_group（App 裡體驗中心維護）。名單暫存 6 小時。
 *   轉交：修改交辦對象時，自動在留言留一則「系統紀錄」（加了誰、拿掉誰）。
 *   出貨中心可登入（as＝'dc'，dim_auth purchase_dc）。
 * --------------------------------------------------------------------- */
TABS.fact_work.push('creator_store', 'targets', 'att', 'flow');   /* v19：flow＝依序簽核狀態 JSON {at, done:[{n,ts}], back:{n,ts,why}|null, round} */
TABS.dim_app_group = ['group', 'name', 'sort', 'updated_at', 'updated_by'];
TABS.dim_app_staff = ['unit', 'name', 'role', 'active', 'updated_at', 'updated_by'];
ACTIONS.appAuth = appAuth_; ACTIONS.appWork = appWorkMine_; ACTIONS.appWorkSave = appWorkSave_; ACTIONS.appWorkDel = appWorkDel_;
ACTIONS.appMeta = appMeta_; ACTIONS.appGroupSave = appGroupSave_; ACTIONS.appStaffSave = appStaffSave_;
ACTIONS.appWorkUpload = appWorkUpload_; ACTIONS.appWorkAttDel = appWorkAttDel_;
['appAuth', 'appWork', 'appWorkSave', 'appWorkDel', 'appMeta', 'appGroupSave', 'appStaffSave', 'appWorkUpload', 'appWorkAttDel'].forEach(function (a) { OPEN[a] = 1; });   /* 自己驗密碼（店密碼／體驗中心／出貨中心），不走 announce 密碼 */
['appWorkSave', 'appWorkDel', 'appGroupSave', 'appStaffSave', 'appWorkUpload', 'appWorkAttDel'].forEach(function (a) { WRITES[a] = 1; });
var APP_DAYS = 30, APP_NAME_MAX = 20, APP_OWNER_MAX = 300, APP_TEXT_MAX = 5000, APP_IMP = ['', '★', '★★', '★★★'];
var APP_ATT_MAX = 10, APP_ATT_NOTE_MAX = 500, APP_ROSTER_TTL = 21600;
var SCHED_SS_ID = '19X3cqX70aWNTc6KFTP5jushG5S06xNicYV1ulDXl-hM';   /* 排班分析資料倉（fact_schedule：104 班表每天同步進來） */

/* 身分：p.as＝'hq'｜'dc'｜店號 1～12；p.pw＝密碼。只驗選的那一種 */
function appWho_(p) {
  var as = String(p.as == null ? '' : p.as).trim();
  if (as !== 'admin' && !String(p.pw || '').trim() && String(p.tk || '')) {   /* v18.1：沒帶單位密碼 → 用登入憑證（綁單位）代替 */
    var T = pinTkParse_(p), k = pinUnitKey_(as);
    if (!T.as || T.as !== k) throw fail_('請重新登入', 'auth');
    return pinUnitWho_(k);
  }
  function chk(dash, label) { try { auth_(p.pw, dash); } catch (e) { Utilities.sleep(600); throw fail_(errMsg_(e).replace(/^密碼不對/, label + '密碼不對').replace('請輸入密碼', '請輸入' + label + '密碼'), 'auth'); } }
  if (as === 'admin') { chk(DASH_WADMIN, '管理者'); return { key: 'admin', label: '管理者', hq: true, admin: true }; }   /* v14 */
  if (p.first && (as === 'hq' || as === 'dc')) { chk(DASH_APPFIRST, '首次登入'); return as === 'hq' ? { key: 'hq', label: '體驗中心', hq: true, first: true } : { key: 'dc', label: '出貨中心', hq: false, first: true }; }   /* v18.3 */
  if (as === 'hq') { chk(DASH_HQ, '體驗中心'); return { key: 'hq', label: '體驗中心', hq: true }; }
  if (as === 'dc') { chk('purchase_dc', '出貨中心'); return { key: 'dc', label: '出貨中心', hq: false }; }
  var st = storeOf_(as);
  if (p.first) { chk(DASH_APPFIRST, '首次登入'); return { key: String(st.id), label: st.id + '號店', short: st.short, hq: false, first: true }; }   /* v18.2 */
  chk('store_' + st.id, '店');
  return { key: String(st.id), label: st.id + '號店', short: st.short, hq: false };
}
function appName_(p) {
  if (String(p.as || '').trim() !== 'admin') return pinTkName_(p);   /* v18：一般登入的名字只認個人密碼換來的登入憑證，不認前端自己帶的 name */
  var n = cleanTxt_(p.name, APP_NAME_MAX + 10).replace(/\s+/g, ' ').trim();
  if (!n) throw fail_('請填你的名字', 'invalid');
  n = n.slice(0, APP_NAME_MAX);
  if (APP_ADMINS.indexOf(n) < 0) throw fail_('「' + n + '」不在管理者名單，請用自己的單位登入', 'auth');   /* v18.6 */
  return n;
}
function appAuth_(p) {
  var w = appWho_(p);
  return { data: { as: w.key, label: w.label, hq: w.hq, admin: !!w.admin, stores: STORE_DEF.map(function (s) { return { id: s[0], short: s[2] }; }), meta: appMetaData_() } };
}
/* v14（2026-11-30，經營者：「一般員工只能看到自己發出去的工作清單和自己收到的工作清單」「另外給我一組管理者帳號，直接看到全部」）
 *   App 讀清單一律先驗身分，再依身分篩：管理者（as＝admin，dim_auth work_admin）＝全部；
 *   門市＝這家店發的（creator_store）＋交辦給這家店／全體店長＋交辦給我（名字、群組）；
 *   體驗中心／出貨中心＝我自己發的（creator_store 同單位且交辦人是我）＋交辦給我（名字、群組）。
 *   推播、寄信等系統內部計算照舊用 appWork_（不篩）。 */
var DASH_WADMIN = 'work_admin', DASH_APPFIRST = 'app_first';
var APP_ADMINS = ['林定嘉', '張奕暘', '許琇婷'];   /* v18.6（2026-12-01 經營者指定）：管理者登入只限這三人；要增減改這裡 */   /* v18.2：12 店 App 首次登入共用密碼 */
function appWorkMine_(p) {
  var w = appWho_(p), name = appName_(p), res = appWork_(p, '系統');
  res.data.admin = !!w.admin;
  if (w.admin) return res;
  res.data.rows = appFilterRows_(res.data.rows, w, name);
  return res;
}
function appFilterRows_(rows, w, name) {
  var G = appGroups_(), st = Number(w.key) || 0, who = { as: st ? w.key : '', name: name || '' };
  return rows.filter(function (r) {
    var cs = String(r.creator_store || ''), cName = String(r.creator || '').replace(/（.*$/, '').trim();
    if (cs === w.key && (st || (name && appNameMatch_(cName, name)))) return true;   /* 我（們店）發的 */
    return appHit_(appTgOf_(r, G), G, who);                                            /* 交辦給我（們店） */
  });
}
/* v15（2026-11-30，經營者：電腦版也「要，一起鎖」）電腦版 dashboard-announce 讀工作清單：
 *   password＝管理者密碼（dim_auth work_admin）→ 全部；帶錯 → 回 auth 錯（前端清掉重讀）。
 *   wAs＋wPw＝決策中心「店」身分（store_N 密碼）→ 這家店發的＋交辦給這家店／全體店長的。
 *   都沒有 → 不回工作（work:null），公告照常。不拿其他密碼去試 work_admin（避免錯誤次數把管理者鎖住）。 */
function workAccess_(p) {
  var pw = String(p.password || '').trim();
  if (pw) { auth_(pw, DASH_WADMIN); return { all: true }; }
  var as = String(p.wAs || '').trim();
  if (as && /^\d{1,2}$/.test(as) && p.wPw) { try { return { w: appWho_({ as: as, pw: p.wPw }) }; } catch (e) { return null; } }   /* 店密碼失效：公告照回，工作不回 */
  return null;
}
function workListFor_(p, who, acc) {
  var d = workList_(p, who).data;
  if (acc.all) return d;
  return { rows: appFilterRows_(d.rows, acc.w, '') };
}
function appWork_(p, who) {
  var all = workList_(p, who).data.rows, d = new Date(); d.setDate(d.getDate() - APP_DAYS);
  var cut = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
  var rows = all.filter(function (r) {
    if (r.progress !== '已完成') return true;
    var last = (r.discuss && r.discuss.length) ? String(r.discuss[r.discuss.length - 1].ts || '') : '';
    return String(r.done_date || '') >= cut || last >= cut;   /* 不看 updated_at：11/02 NUEIP 補搬的 728 件 updated_at 都是當天 */
  });
  return { data: { rows: rows, today: today_(), days: APP_DAYS, total: all.length } };
}

/* ===== 名單：門市（104 班表）＋體驗中心／出貨中心（手動）＋群組 ===== */
function appSheet_(name) { var ss = ss_(); if (!ss.getSheetByName(name)) ensureTab_(ss, name); return load_(name); }
function appRoster_() {
  var c = CacheService.getScriptCache(), hit = c.get('app:roster');
  if (hit) { try { return JSON.parse(hit); } catch (e) { } }
  var now = new Date(), y = now.getFullYear(), m = now.getMonth();
  function ym(yy, mm) { var d = new Date(yy, mm, 1); return Utilities.formatDate(d, TZ, 'yyyy-MM'); }
  var cur = ym(y, m), next = ym(y, m + 1), prev = ym(y, m - 1);
  var sh = SpreadsheetApp.openById(SCHED_SS_ID).getSheetByName('fact_schedule'), last = sh.getLastRow(), rows = last > 1 ? sh.getRange(2, 1, last - 1, 6).getValues() : [];
  var H = sh.getRange(1, 1, 1, 6).getValues()[0].map(function (x) { return String(x).trim(); });
  var iD = H.indexOf('date'), iS = H.indexOf('store_id'), iI = H.indexOf('employee_id'), iN = H.indexOf('employee_name'), iR = H.indexOf('role');
  if ([iD, iS, iN].some(function (i) { return i < 0; })) throw fail_('排班資料倉 fact_schedule 表頭對不上', 'setup');
  var have = {};   /* 每家店有哪些月份的班表 */
  var cnt = {};    /* key（員工ID或姓名）→ {name, role, ym:{cur/next/prev:{store:days}}} */
  rows.forEach(function (r) {
    var d = r[iD] instanceof Date ? Utilities.formatDate(r[iD], TZ, 'yyyy-MM-dd') : String(r[iD]).slice(0, 10), mon = d.slice(0, 7);
    if (mon !== cur && mon !== next && mon !== prev) return;
    var s = Number(r[iS]), n = String(r[iN] || '').trim(); if (!s || !n) return;
    (have[s] = have[s] || {})[mon] = 1;
    var k = String(r[iI] || '').trim() || n, o = cnt[k] = cnt[k] || { name: n, role: '', id: String(r[iI] || '').trim(), m: {} };
    if (iR >= 0 && String(r[iR]).trim()) o.role = String(r[iR]).trim();
    var mm = o.m[mon] = o.m[mon] || {}; mm[s] = (mm[s] || 0) + 1;
  });
  var stores = {};
  STORE_DEF.forEach(function (sd) { stores[sd[0]] = []; });
  Object.keys(cnt).forEach(function (k) {
    var o = cnt[k];
    /* 這個月或下個月有排班才算在職；歸到這兩個月排班天數最多的店（只有上個月有班＝離職或調走，不列） */
    var tot = {}; [cur, next].forEach(function (mon) { var mm = o.m[mon] || {}; Object.keys(mm).forEach(function (s) { tot[s] = (tot[s] || 0) + mm[s]; }); });
    var best = Object.keys(tot).sort(function (a, b) { return tot[b] - tot[a]; })[0];
    if (!best) return;
    if (stores[best]) stores[best].push({ name: o.name, role: o.role, days: tot[best] });
  });
  Object.keys(stores).forEach(function (s) {
    stores[s].sort(function (a, b) { return (/資深|店長|魔導/.test(b.role) ? 1 : 0) - (/資深|店長|魔導/.test(a.role) ? 1 : 0) || b.days - a.days; });
  });
  /* 有在營業（這個月或下個月有班表）的店：全體店長＝這些店 */
  var open = STORE_DEF.filter(function (sd) { var h = have[sd[0]] || {}; return h[cur] || h[next]; }).map(function (sd) { return sd[0]; });
  var res = { stores: stores, open: open.length ? open : STORE_DEF.map(function (sd) { return sd[0]; }), months: [cur, next], at: now_() };
  try { c.put('app:roster', JSON.stringify(res), APP_ROSTER_TTL); } catch (e) { }
  return res;
}
function appMetaData_() {
  var r = appRoster_(), g = {}, staff = { hq: [], dc: [] };
  appSheet_('dim_app_group').rows.sort(function (a, b) { return (Number(a.sort) || 0) - (Number(b.sort) || 0); }).forEach(function (x) { if (x.group && x.name) (g[x.group] = g[x.group] || []).push(x.name); });
  appSheet_('dim_app_staff').rows.forEach(function (x) { if (x.name && x.active !== 'N' && staff[x.unit]) staff[x.unit].push({ name: x.name, role: x.role || '' }); });
  return { stores: r.stores, open: r.open, months: r.months, rosterAt: r.at, groups: g, staff: staff, admins: APP_ADMINS,
    storeNames: STORE_DEF.map(function (s) { return { id: s[0], short: s[2], name: s[1] }; }) };
}
function appMeta_(p) { appWho_(p); return { data: appMetaData_() }; }
/* 群組名單（只有體驗中心可改）：整組換掉。members＝姓名陣列；空陣列＝刪除這個群組 */
function appGroupSave_(p) {
  var w = appWho_(p), name = appName_(p); if (!w.admin) throw fail_('只有管理者可以改群組', 'deny');   /* v18.5 */
  var grp = cleanTxt_(p.group, 20).replace(/\s+/g, '').trim(); if (!grp) throw fail_('請填群組名稱', 'invalid');
  if (['全體店長', '專案編組'].indexOf(grp) >= 0) throw fail_('「' + grp + '」是保留名稱', 'invalid');
  var mem = (Array.isArray(p.members) ? p.members : []).map(function (x) { return cleanTxt_(x, APP_NAME_MAX).replace(/\s+/g, ' ').trim(); }).filter(Boolean);
  mem = mem.filter(function (x, i) { return mem.indexOf(x) === i; }).slice(0, 60);
  var t = appSheet_('dim_app_group'), old = t.rows.filter(function (x) { return x.group === grp; });
  var keep = t.rows.filter(function (x) { return x.group !== grp && x.group; }), base = keep.length ? Math.max.apply(null, keep.map(function (x) { return Number(x.sort) || 0; })) : 0;
  var out = keep.map(function (x) { return [x.group, x.name, x.sort, x.updated_at, x.updated_by]; });
  mem.forEach(function (n, i) { out.push([grp, n, base + i + 1, now_(), name + '（管理者）']); });
  var sh = t.sh, H = t.H;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, H.length).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, H.length).setNumberFormat('@').setValues(out.map(function (r) { return r.map(function (v) { return safe_(str_(v)); }); }));
  return { id: grp, data: { meta: appMetaData_() }, msg: '群組「' + grp + '」' + old.length + ' 人 → ' + mem.length + ' 人：' + mem.join('、') };
}
/* 體驗中心／出貨中心人員（門市不用，門市從 104 班表帶）：unit＝hq｜dc，整單位換掉 */
function appStaffSave_(p) {
  var w = appWho_(p), name = appName_(p); if (!w.admin) throw fail_('只有管理者可以改人員名單', 'deny');   /* v18.5 */
  var unit = String(p.unit || ''); if (['hq', 'dc'].indexOf(unit) < 0) throw fail_('單位要是體驗中心或出貨中心', 'invalid');
  /* v11.2：members 可以是姓名字串，或 {name, role}（role＝104 部門，例：體驗設計部）；沒給 role 就沿用原本的 */
  var oldRole = {}; appSheet_('dim_app_staff').rows.forEach(function (x) { if (x.unit === unit) oldRole[x.name] = x.role || ''; });
  var mem = (Array.isArray(p.members) ? p.members : []).map(function (x) {
    var n = cleanTxt_(typeof x === 'object' && x ? x.name : x, APP_NAME_MAX).replace(/\s+/g, ' ').trim();
    var r = (typeof x === 'object' && x && x.role !== undefined) ? cleanTxt_(x.role, 30).trim() : (oldRole[n] || '');
    return { name: n, role: r };
  }).filter(function (x) { return x.name; });
  mem = mem.filter(function (x, i) { return mem.map(function (y) { return y.name; }).indexOf(x.name) === i; }).slice(0, 80);
  var t = appSheet_('dim_app_staff'), keep = t.rows.filter(function (x) { return x.unit !== unit && x.unit; });
  var out = keep.map(function (x) { return [x.unit, x.name, x.role, x.active, x.updated_at, x.updated_by]; });
  mem.forEach(function (m) { out.push([unit, m.name, m.role, 'Y', now_(), name + '（管理者）']); });
  var sh = t.sh, H = t.H;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, H.length).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, H.length).setNumberFormat('@').setValues(out.map(function (r) { return r.map(function (v) { return safe_(str_(v)); }); }));
  return { id: unit, data: { meta: appMetaData_() }, msg: (unit === 'hq' ? '體驗中心' : '出貨中心') + '人員 ' + mem.length + ' 人：' + mem.map(function (m) { return m.name; }).join('、') };
}

/* ===== 工作 ===== */
/* fact_work 補第 21～23 欄表頭（先備份）。呼叫端已拿到腳本鎖 */
function appWorkCols_() {
  var cc = CacheService.getScriptCache(); if (cc.get('appcols:ok2')) return;   /* v19：加 flow 欄，換暫存鍵 */   /* v17：表頭檢查過就 6 小時不再讀 */
  var ss = ss_(), sh = ss.getSheetByName('fact_work'), H = TABS.fact_work, need = [];
  var cur = sh.getRange(1, 1, 1, Math.min(sh.getMaxColumns(), H.length)).getValues()[0].map(function (x) { return String(x).trim(); });
  for (var i = 20; i < H.length; i++) { if (cur[i] === H[i]) continue; if (cur[i]) throw fail_('fact_work 第 ' + (i + 1) + ' 欄表頭是「' + cur[i] + '」，應為「' + H[i] + '」，停止寫入', 'setup'); need.push(i); }
  if (!need.length) { try { cc.put('appcols:ok2', '1', 21600); } catch (ce) { } return; }
  var bk = 'backup_fact_work_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd') + '_v11';
  if (!ss.getSheetByName(bk)) sh.copyTo(ss).setName(bk);
  if (sh.getMaxColumns() < H.length) sh.insertColumnsAfter(sh.getMaxColumns(), H.length - sh.getMaxColumns());
  need.forEach(function (i) { sh.getRange(1, i + 1).setValue(H[i]).setFontWeight('bold').setBackground('#FFF3E0'); });
  log_('升級程式', 'appWorkCols', '', true, 'fact_work 補表頭 ' + need.map(function (i) { return H[i]; }).join('、') + '；備份 ' + bk + '；資料列 ' + Math.max(0, sh.getLastRow() - 1));
}
/* v16（2026-11-30 經營者：「只有發出者能改，進來回答的人只能回覆」；管理者也不例外）：同一個單位＋同一個名字才算發出者 */
function appCreatorName_(row) { return String(row.creator || '').replace(/（.*$/, '').trim(); }
function appCanEdit_(w, row, name) { var c = appCreatorName_(row); return !!c && String(row.creator_store || '') === w.key && c === String(name || '').trim(); }
function appText2Html_(t) {
  return String(t || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/\n/g, '<br>');
}
function appParseJson_(s, def) { try { var v = JSON.parse(String(s || '')); return v && typeof v === 'object' ? v : def; } catch (e) { return def; } }
/* 交辦對象整理＋轉成一句話（owner 欄，給電腦版與舊畫面看） */
function appTargets_(x) {
  x = x || {};
  var names = function (a, max) { a = (Array.isArray(a) ? a : []).map(function (v) { return cleanTxt_(v, APP_NAME_MAX).replace(/\s+/g, ' ').trim(); }).filter(Boolean); return a.filter(function (v, i) { return a.indexOf(v) === i; }).slice(0, max); };
  var t = { all: x.all ? 1 : 0, stores: (Array.isArray(x.stores) ? x.stores : []).map(Number).filter(function (n) { return STORE_DEF.some(function (s) { return s[0] === n; }); }),
    groups: names(x.groups, 10), people: names(x.people, 60), seq: names(x.seq, 20) };   /* v19：seq＝依簽核順序 */
  t.stores = t.stores.filter(function (n, i) { return t.stores.indexOf(n) === i; }).sort(function (a, b) { return a - b; });
  if (t.all) t.stores = [];
  return t;
}
function appTargetsText_(t) {
  var a = []; if (t.all) a.push('全體店長');
  t.stores.forEach(function (n) { a.push(n + '號店'); });
  t.groups.forEach(function (g) { a.push(g); });
  t.people.forEach(function (n) { a.push(n); });
  if (t.seq && t.seq.length) a.push('依序簽核：' + t.seq.join('→'));   /* v19 */
  return a.join('、');
}
function appTargetsDiff_(o, n) {
  var tx = function (t) { var a = []; if (t.all) a.push('全體店長'); t.stores.forEach(function (s) { a.push(s + '號店'); }); t.groups.forEach(function (g) { a.push('群組' + g); }); t.people.forEach(function (p) { a.push(p); }); if (t.seq && t.seq.length) a.push('依序簽核 ' + t.seq.join('→')); return a; };
  var A = tx(o), B = tx(n), add = B.filter(function (x) { return A.indexOf(x) < 0; }), del = A.filter(function (x) { return B.indexOf(x) < 0; });
  return { add: add, del: del };
}
function appWorkSave_(p) {
  var w = appWho_(p), name = appName_(p), by = name + '（' + w.label + '）';
  rate_('appw:' + w.key, 20, 60, '1 分鐘內存檔太多次，請稍後再按');
  appWorkCols_();
  var x = p.work || {}, t = sheetTail_('fact_work'), id = str_(x.work_id), row = null;   /* v17：不整張讀（760 件），新增只拿列數、修改用 TextFinder 找那一列 */
  if (id) {
    row = workRowLite_(id);
    if (!row) throw fail_('找不到這件工作（可能已刪除）', 'notfound');
    if (!appCanEdit_(w, row, name)) throw fail_('只有發這件工作的人（' + appCreatorName_(row) + '）能修改，其他人只能留言回覆', 'deny');
    if (x.base_updated && String(x.base_updated) !== String(row.updated_at)) throw fail_('這件工作剛被別人改過，請重新整理再改', 'conflict');
  }
  var item = cleanTxt_(x.item, 200).replace(/\s+/g, ' ').trim(); if (!item) throw fail_('工作項目必填', 'invalid');
  var due = normDate_(x.due_date); if (!row && !due) throw fail_('完成期限必填', 'invalid');
  var imp = cleanTxt_(x.importance, 10).trim(); if (APP_IMP.indexOf(imp) < 0) imp = row ? row.importance : '';
  var prog = cleanTxt_(x.progress, 20).trim() || (row ? row.progress : '未開始');
  var progOk = load_('dim_option').rows.some(function (o) { return o.kind === 'progress' && o.value === prog; });
  if (!progOk) throw fail_('進度「' + prog + '」不在選單裡', 'invalid');
  var o = { item: item, due_date: due, importance: imp, progress: prog,
    done_date: prog === '已完成' ? ((row && row.done_date) || today_()) : '', updated_at: now_(), updated_by: by };
  var tg = null, diff = null;
  if (x.targets) {
    tg = appTargets_(x.targets);
    if (!tg.all && !tg.stores.length && !tg.groups.length && !tg.people.length && !tg.seq.length) throw fail_('請選交辦對象', 'invalid');
    o.targets = JSON.stringify(tg); o.owner = appTargetsText_(tg).slice(0, APP_OWNER_MAX);
    if (row) { var old = appTargets_(appParseJson_(row.targets, null) || { people: owners_(row.owner) }); diff = appTargetsDiff_(old, tg); if (!diff.add.length && !diff.del.length) diff = null; }
  } else if (x.owner !== undefined) {
    o.owner = cleanTxt_(x.owner, APP_OWNER_MAX).replace(/\s+/g, ' ').trim();
  }
  /* v19：依序簽核——新工作從第 1 位開始；修改時簽核名單變了、或被退回後再存＝重新送出（從第 1 位重簽） */
  var flowRestart = false;
  if (tg) {
    var oldFlow = row ? appParseJson_(row.flow, null) : null, oldSeq = row ? (appTargets_(appParseJson_(row.targets, null) || {}).seq || []) : [];
    if (!tg.seq.length) o.flow = '';
    else if (!row || !oldFlow || oldFlow.back || JSON.stringify(oldSeq) !== JSON.stringify(tg.seq)) {
      o.flow = JSON.stringify({ at: 0, done: [], back: null, round: ((oldFlow && oldFlow.round) || 0) + 1 }); flowRestart = true;
    }
  }
  if (x.text !== undefined && x.text !== null) {
    var text = cleanTxt_(x.text, APP_TEXT_MAX + 50).replace(/\r\n?/g, '\n').trim();
    if (text.length > APP_TEXT_MAX) throw fail_('工作內容最多 ' + APP_TEXT_MAX + ' 字', 'invalid');
    o.content_text = text; o.content_html_1 = appText2Html_(text); o.content_html_2 = '';
  }
  if (x.att_note !== undefined) {
    var att = row ? appParseJson_(row.att, { files: [] }) : { files: [] };
    att.note = cleanTxt_(x.att_note, APP_ATT_NOTE_MAX).trim(); att.files = att.files || [];
    o.att = JSON.stringify(att);
  }
  if (!row) {
    id = 'W' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
    o.work_id = id; o.src = 'app'; o.nueip_id = ''; o.creator = by; o.creator_store = w.key; o.date = today_(); o.origin = '';
    o.created_at = o.updated_at; o.deleted = ''; o.deleted_at = '';
    if (o.content_text === undefined) { o.content_text = ''; o.content_html_1 = ''; o.content_html_2 = ''; }
    if (o.owner === undefined) o.owner = '';
    putRow_(t, nextRow_(t), o);   /* v17：一次寫整列（原本一格一格寫） */
  } else {
    putCols_(t, row._row, o, function (h) { return o[h] !== undefined; });
    if (diff) {   /* 轉交／加人：留一則系統紀錄 */
      var d = sheetTail_('fact_work_discuss');   /* v17：不整張讀（4,000 多列） */
      putRow_(d, nextRow_(d), { work_id: id, author: name, ts: now_(), role: w.label + '・系統紀錄',
        text: '交辦對象變更' + (diff.add.length ? '｜加入：' + diff.add.join('、') : '') + (diff.del.length ? '｜移除：' + diff.del.join('、') : ''),
        disc_id: 'S' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100), att: '', src: 'app', deleted: '', deleted_at: '' });
    }
  }
  try { CacheService.getScriptCache().remove('stat'); } catch (ce) { }
  /* v12 推播＋v13 Email：新工作送全部交辦對象；轉交／加人只送新加的。
     v17：App 帶 pushLater＝先回應，推播與寄信由 App 另外呼叫 appWorkPush（發工作不用等通知送完）；沒帶照舊當場送 */
  var job = null;
  var seqFirst = (tg && flowRestart && tg.seq.length) ? [tg.seq[0]] : [];   /* v19：依序簽核只通知輪到的第 1 位 */
  if (tg && !row) job = { id: id, item: item, tg: { all: tg.all, stores: tg.stores, groups: tg.groups, people: tg.people.concat(seqFirst.filter(function (n) { return tg.people.indexOf(n) < 0; })) }, by: by, as: w.key, name: name, due: due, imp: imp, text: o.content_text, tr: false };
  else if (tg && diff) {
    var oldTg = appTargets_(appParseJson_(row.targets, null) || { people: owners_(row.owner) }),
      addTg = { all: tg.all && !oldTg.all ? 1 : 0, stores: tg.stores.filter(function (s) { return oldTg.stores.indexOf(s) < 0; }), groups: tg.groups.filter(function (s) { return oldTg.groups.indexOf(s) < 0; }), people: tg.people.filter(function (s) { return oldTg.people.indexOf(s) < 0; }) };
    seqFirst.forEach(function (n) { if (addTg.people.indexOf(n) < 0) addTg.people.push(n); });
    if (addTg.all || addTg.stores.length || addTg.groups.length || addTg.people.length)
      job = { id: id, item: item, tg: addTg, by: by, as: w.key, name: name, due: due || row.due_date, imp: imp || row.importance, text: row.content_text, tr: true };
  } else if (tg && row && seqFirst.length) {   /* v19：退回後重新送出（交辦對象沒變）→ 通知第 1 位 */
    job = { id: id, item: item, tg: { all: 0, stores: [], groups: [], people: seqFirst }, by: by, as: w.key, name: name, due: due || row.due_date, imp: imp || row.importance, text: row.content_text, tr: true };
  }
  var pushKey = '';
  if (job && p.pushLater) {
    pushKey = 'wpush:' + id + ':' + Math.floor(Math.random() * 1e9).toString(36);
    try { CacheService.getScriptCache().put(pushKey, JSON.stringify(job), 21600); } catch (ce) { pushKey = ''; }
  }
  if (job && !pushKey) appWorkNotify_(job);
  var view = null;
  if (!row) { view = workView_(o); view.discuss = []; }
  return { id: id, data: { work_id: id, updated_at: o.updated_at, push: pushKey, work: view }, msg: (row ? '手機改工作：' : '手機發工作：') + item + '｜' + by + (flowRestart ? '｜依序簽核第 ' + (o.flow ? JSON.parse(o.flow).round : 1) + ' 輪開始' : '') + (diff ? '｜交辦對象 +' + diff.add.join('、') + ' -' + diff.del.join('、') : '') };
}
/* v17：送新工作／轉交的推播與 Email（appWorkSave 當場送，或 App 存好後另外呼叫 appWorkPush） */
function appWorkNotify_(j) {
  pushNewWork_(j.id, j.item, j.tg, j.by, j.as, j.name, j.due, j.tr);
  mailNewWork_(j.id, j.item, j.tg, j.by, j.name, j.due, j.imp, j.text, j.tr);
}
ACTIONS.appWorkPush = function (p) {   /* 同一個 key 只送一次；key 只有存檔的那支手機拿得到 */
  var k = str_(p.key), c = CacheService.getScriptCache(), j = /^wpush:/.test(k) ? c.get(k) : null;
  if (!j) return { id: '', data: { sent: 0 } };
  c.remove(k); var o = JSON.parse(j);
  appWorkNotify_(o);
  return { id: o.id, data: { sent: 1 } };
};
OPEN.appWorkPush = 1;
function owners_(s) { return String(s || '').split(/[、,，;；\/\s]+/).map(function (x) { return x.trim(); }).filter(Boolean); }
function appWorkDel_(p) {
  var w = appWho_(p), name = appName_(p), by = name + '（' + w.label + '）';
  appWorkCols_();
  var id = str_(p.work_id), t = sheetTail_('fact_work'), row = workRowLite_(id);   /* v17：只找這一列 */
  if (!row) throw fail_('找不到這件工作（可能已刪除）', 'notfound');
  if (!appCanEdit_(w, row, name)) throw fail_('只有發這件工作的人（' + appCreatorName_(row) + '）能刪除', 'deny');
  putCols_(t, row._row, { deleted: 'Y', deleted_at: now_(), updated_by: by }, function (h) { return h === 'deleted' || h === 'deleted_at' || h === 'updated_by'; });
  try { CacheService.getScriptCache().remove('stat'); } catch (ce) { }
  return { id: id, data: { work_id: id }, msg: '手機刪工作（標記）：' + row.item + '｜' + by };
}
/* 附件：一次一個（手機網路慢，一次一個比較穩、失敗只重傳那一個）。p.name＝上傳者名字、p.fname＝檔名（不可混用） */
function appWorkUpload_(p) {
  var w = appWho_(p), name = appName_(p), by = name + '（' + w.label + '）';
  appWorkCols_();
  var id = str_(p.work_id), t = sheetTail_('fact_work'), row = workRowLite_(id);   /* v17：只找這一列 */
  if (!row) throw fail_('找不到這件工作（可能已刪除）', 'notfound');
  if (!appCanEdit_(w, row, name)) throw fail_('只有發這件工作的人能加附件，請用留言附檔案', 'deny');
  var att = appParseJson_(row.att, { files: [] }); att.files = att.files || [];
  if (att.files.length >= APP_ATT_MAX) throw fail_('每件工作最多 ' + APP_ATT_MAX + ' 個附件', 'invalid');
  var fname = cleanTxt_(p.fname, 150).replace(/[\\\/:*?"<>|]/g, '_').trim() || 'file', m = fname.match(/\.([A-Za-z0-9]{1,5})$/), ext = m ? m[1].toLowerCase() : '';
  if (DISC_EXT.indexOf(ext) < 0) throw fail_('「' + fname + '」的檔案類型不收（可上傳：' + DISC_EXT.join('、') + '）', 'invalid');
  var bytes = Utilities.base64Decode(String(p.b64 || ''));
  if (!bytes.length) throw fail_('「' + fname + '」是空的', 'invalid');
  if (bytes.length > DISC_MAX_FILE) throw fail_('「' + fname + '」超過 10MB', 'invalid');
  rate_('appup:' + w.key, 40, 60, '1 分鐘內上傳太多，請稍後再傳');
  var f = subOf_(sub_('工作附檔'), id).createFile(Utilities.newBlob(bytes, cleanTxt_(p.mime, 100) || 'application/octet-stream', fname));
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (se) { }
  var it = { aid: 'A' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100), name: fname, size: bytes.length, mime: f.getMimeType(), id: f.getId(), url: f.getUrl() };
  att.files.push(it);
  var ua = now_();
  putCols_(t, row._row, { att: JSON.stringify(att), updated_at: ua, updated_by: by }, function (h) { return h === 'att' || h === 'updated_at' || h === 'updated_by'; });
  return { id: id, data: { file: { aid: it.aid, name: it.name, size: it.size, mime: it.mime, url: it.url }, updated_at: ua },   /* v17：回 updated_at（App 背景傳附件後不用重讀就能再修改） */ msg: '工作附件 ' + fname + '｜' + by };
}
function appWorkAttDel_(p) {
  var w = appWho_(p), name = appName_(p), by = name + '（' + w.label + '）';
  appWorkCols_();
  var id = str_(p.work_id), aid = str_(p.aid), t = sheetTail_('fact_work'), row = workRowLite_(id);   /* v17：只找這一列 */
  if (!row) throw fail_('找不到這件工作（可能已刪除）', 'notfound');
  if (!appCanEdit_(w, row, name)) throw fail_('只有發這件工作的人能刪附件', 'deny');
  var att = appParseJson_(row.att, { files: [] }), x = (att.files || []).filter(function (a) { return a.aid === aid; })[0];
  if (!x) throw fail_('找不到附件', 'notfound');
  try { var f = DriveApp.getFileById(x.id); if (inRoot_(f)) f.moveTo(sub_('_已刪除')); } catch (e) { }
  att.files = att.files.filter(function (a) { return a.aid !== aid; });
  var ua = now_();
  putCols_(t, row._row, { att: JSON.stringify(att), updated_at: ua, updated_by: by }, function (h) { return h === 'att' || h === 'updated_at' || h === 'updated_by'; });
  return { id: id, data: { aid: aid, updated_at: ua }, msg: '刪除工作附件 ' + x.name + '｜' + by };
}

/* ---------------------------------------------------------------------
 * v12（2026-11-26 晚，經營者：「好，做推播」）手機推播：誰該收到在這裡算，真正送到手機交給 diybc-training /api/push/send（GAS 做不了 Web Push 簽章加密）。
 *   訂閱：dim_app_push（一支手機／瀏覽器一列，endpoint 為鍵）；appPushSub 登入身分驗過才記；appPushUnsub 取消；appPushTest 送一則測試。
 *   何時送：①新工作→交辦對象（不含發的人）②轉交／加人→只送新加的③留言→交辦對象回覆就送發工作的人；發工作的人回覆就送交辦對象
 *          ④每天 09:30（diybc-training 背景執行緒呼叫 appPushDue → pushDueDaily）→ 期限 3 天內或已過期、還沒回覆的人（v19.2 起每天推到回覆為止）。
 *   每則推播帶「這個人的待處理件數」n，手機桌面圖示跟著變。送出失敗不影響存檔（只記 log）。
 *   通行碼：Script Properties PUSH_TOKEN（appPushSetup：體驗中心密碼驗過，向 diybc-training 換通行碼並存起來）。每日觸發在編輯器手動建。
 * --------------------------------------------------------------------- */
TABS.dim_app_push = ['endpoint', 'p256dh', 'auth', 'as', 'name', 'ua', 'created_at', 'updated_at', 'last_ok', 'fails'];
var PUSH_BASE = 'https://diybc-training.onrender.com/api/push/', APP_URL = 'https://diybc-dash.onrender.com/static/work-app.html';
ACTIONS.appPushSub = appPushSub_; ACTIONS.appPushUnsub = appPushUnsub_; ACTIONS.appPushTest = appPushTest_; ACTIONS.appPushSetup = appPushSetup_; ACTIONS.appPushDue = appPushDue_;
['appPushSub', 'appPushUnsub', 'appPushTest', 'appPushSetup', 'appPushDue'].forEach(function (a) { OPEN[a] = 1; WRITES[a] = 1; });
/* 每天 09:30 由 diybc-training push_service 背景執行緒呼叫（帶推播通行碼）；GAS 時間觸發要在編輯器手動建，改放伺服器 */
function appPushDue_(p) {
  var tk = PropertiesService.getScriptProperties().getProperty('PUSH_TOKEN');
  if (!tk || String(p.token || '') !== tk) { Utilities.sleep(600); throw fail_('通行碼不對', 'auth'); }
  var n = pushDueDaily(), m = mailDueDaily_(), od = overdueNotify_();
  return { id: 'due', data: { sent: n, mailed: m, overdue: od }, msg: '到期提醒送 ' + n + ' 則、信 ' + m + ' 封｜過期通知發的人 推播 ' + od.push + '、信 ' + od.mail };
}

function appPushSub_(p) {
  var w = appWho_(p), name = appName_(p), sub = p.sub || {}, keys = sub.keys || {};
  var ep = String(sub.endpoint || '');
  if (!/^https:\/\//.test(ep) || ep.length > 1000 || !keys.p256dh || !keys.auth) throw fail_('通知訂閱資料不完整', 'invalid');
  rate_('push:sub:' + w.key, 30, 60, '太頻繁，請稍後再試');
  var t = appSheet_('dim_app_push'), row = t.rows.filter(function (r) { return r.endpoint === ep; })[0];
  var o = { endpoint: ep, p256dh: cleanTxt_(keys.p256dh, 200), auth: cleanTxt_(keys.auth, 100), as: w.key, name: name, ua: cleanTxt_(p.ua, 120), updated_at: now_(), fails: '0' };
  if (row) putCols_(t, row._row, o, function (h) { return o[h] !== undefined; });
  else { o.created_at = now_(); o.last_ok = ''; put_(t, nextRow_(t), o); }
  return { id: w.key, data: { ok: true }, msg: '通知訂閱：' + name + '（' + w.label + '）' };
}
function appPushUnsub_(p) {
  var ep = String(p.endpoint || ''), t = appSheet_('dim_app_push'), row = t.rows.filter(function (r) { return r.endpoint === ep; })[0];
  if (row) t.sh.deleteRow(row._row);
  return { id: '', data: { removed: !!row }, msg: '取消通知訂閱' };
}
function appPushSetup_(p) {
  var w = appWho_(p); if (!w.hq) throw fail_('只有體驗中心可以設定推播', 'deny');
  var r = UrlFetchApp.fetch(PUSH_BASE + 'setup', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ hq_pw: p.pw }), muteHttpExceptions: true });
  var j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) { }
  if (!j.ok || !j.token) throw fail_('推播伺服器設定失敗（' + r.getResponseCode() + ' ' + (j.msg || '') + '）', 'setup');
  PropertiesService.getScriptProperties().setProperty('PUSH_TOKEN', j.token);
  /* 每天 09:30 到期提醒的時間觸發（pushDueDaily）在 Apps Script 編輯器「觸發條件」手動建（程式建要多一個 script.scriptapp 授權） */
  return { id: 'push', data: { key: j.key }, msg: '推播通行碼已設定' };
}

/* ===== 誰算交辦對象、誰還沒回（跟 App 畫面同一套規則） ===== */
function appNameMatch_(a, b) { a = String(a || '').trim(); b = String(b || '').trim(); if (!a || !b) return false; if (a === b) return true; return (a.length >= 2 && b.indexOf(a) >= 0) || (b.length >= 2 && a.indexOf(b) >= 0); }
function appStoreOfRole_(r) { var m = String(r || '').match(/^(\d{1,2})號店/); return m ? Number(m[1]) : 0; }
/* v19：依序簽核——看得到的人＝已簽的＋輪到的（退回時停在退回的人）；全部簽完＝全部看得到 */
function appFlowOf_(w) { var f = w.flow; if (typeof f === 'string') f = appParseJson_(f, null); return f && typeof f === 'object' ? f : null; }
function appSeqVis_(seq, f) { if (!seq || !seq.length) return []; var at = f ? Math.max(0, Number(f.at) || 0) : 0; return seq.slice(0, Math.min(at + 1, seq.length)); }
function appFlowCur_(w) {   /* 現在輪到誰簽（退回中／簽完／沒有依序簽核＝''） */
  var seq = (w.targets && typeof w.targets === 'object' && w.targets.seq) || [], f = appFlowOf_(w);
  if (!seq.length || !f || f.back) return ''; var at = Number(f.at) || 0; return at < seq.length ? seq[at] : '';
}
function appTgOf_(w, G) {
  if (w.targets && typeof w.targets === 'object') return { all: !!w.targets.all, stores: w.targets.stores || [], groups: w.targets.groups || [], people: w.targets.people || [], seqVis: appSeqVis_(w.targets.seq || [], appFlowOf_(w)) };
  var t = { all: false, stores: [], groups: [], people: [] };
  owners_(w.owner).forEach(function (o) { var m = o.match(/^(\d{1,2})(號店|店)$/); if (o === '全體店長') t.all = true; else if (m) t.stores.push(Number(m[1])); else if (G[o]) t.groups.push(o); else t.people.push(o); });
  return t;
}
function appHit_(tg, G, who) {   /* who＝{as, name} */
  var st = Number(who.as) || 0;
  if (st && (tg.all || tg.stores.indexOf(st) >= 0)) return true;
  if (tg.people.some(function (n) { return appNameMatch_(n, who.name); })) return true;
  if ((tg.seqVis || []).some(function (n) { return appNameMatch_(n, who.name); })) return true;   /* v19 */
  return tg.groups.some(function (g) { return (G[g] || []).some(function (n) { return appNameMatch_(n, who.name); }); });
}
function appRepliedBy_(w, who) {
  var st = Number(who.as) || 0, after = String(w.created_at || '').slice(0, 10);
  return (w.discuss || []).some(function (d) {
    if (/系統紀錄/.test(d.role || '')) return false;
    if (after && String(d.ts || '').slice(0, 10) < after) return false;
    return (st && appStoreOfRole_(d.role) === st) || appNameMatch_(d.author, who.name);
  });
}
function appPendingFor_(rows, G, who) {
  return rows.filter(function (w) {
    if (w.progress === '已完成' || w.progress === '暫停') return false;
    var cur = appFlowCur_(w); if (cur && appNameMatch_(cur, who.name)) return true;   /* v19：輪到我簽＝待處理（不看有沒有留言） */
    var tg = appTgOf_(w, G); tg.seqVis = [];   /* 依序簽核的人不用「回覆」，簽了就好 */
    return appHit_(tg, G, who) && !appRepliedBy_(w, who);
  });
}
function appGroups_() { var g = {}; appSheet_('dim_app_group').rows.forEach(function (x) { if (x.group && x.name) (g[x.group] = g[x.group] || []).push(x.name); }); return g; }

/* 送推播：pick(sub)→true 的訂閱都送；每則帶這個人的待處理件數。失敗只記 log，不丟錯 */
function pushTo_(pick, title, body, wid, tag) {
  var lw = typeof wid === 'function' ? '' : (wid || '');   /* v19.2：wid 是函式時 log 不寫程式碼 */
  try {
    var token = PropertiesService.getScriptProperties().getProperty('PUSH_TOKEN'); if (!token) return 0;
    var t = appSheet_('dim_app_push'); if (!t.rows.length) return 0;
    listCacheClear_();   /* 這次寫入的工作要算進件數（寫入鎖還沒放、暫存還是舊的） */
    var rows = appWork_({}, '系統').data.rows, G = appGroups_();
    var items = [], subs = [];
    t.rows.forEach(function (s) {
      if (!s.endpoint || !pick(s, rows, G)) return;
      var n = appPendingFor_(rows, G, { as: s.as, name: s.name }).length;
      var bd = typeof body === 'function' ? body(s) : body, wd = typeof wid === 'function' ? wid(s) : wid;   /* v19.1：body／wid 可依訂閱的人不同 */
      items.push({ sub: { endpoint: s.endpoint, keys: { p256dh: s.p256dh, auth: s.auth } }, payload: { title: title, body: String(bd || '').slice(0, 300), url: APP_URL + (wd ? '#w=' + encodeURIComponent(wd) : ''), n: n, tag: tag || wd || 'ziji' } });
      subs.push(s);
    });
    if (!items.length) return 0;
    var r = UrlFetchApp.fetch(PUSH_BASE + 'send', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ token: token, items: items }), muteHttpExceptions: true });
    var j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) { }
    if (!j.ok) { log_('推播', 'push', lw, false, '送出失敗 ' + r.getResponseCode() + ' ' + (j.msg || '')); return 0; }
    var gone = j.gone || [];
    if (gone.length) {   /* 手機已取消訂閱 → 刪列（由下往上刪，列號才不會跑掉） */
      t.rows.filter(function (s) { return gone.indexOf(s.endpoint) >= 0; }).map(function (s) { return s._row; }).sort(function (a, b) { return b - a; }).forEach(function (rn) { t.sh.deleteRow(rn); });
    }
    log_('推播', 'push', lw, true, title + '｜送 ' + j.sent + '／' + items.length + (gone.length ? '｜失效 ' + gone.length : '') + ((j.errors || []).length ? '｜錯 ' + j.errors.length : ''));
    return j.sent || 0;
  } catch (e) { log_('推播', 'push', lw, false, errMsg_(e)); return 0; }
}
function appSameWho_(s, as, name) { return String(s.as) === String(as) && appNameMatch_(s.name, name); }
/* ① 新工作／② 轉交加人 */
function pushNewWork_(wid, item, tgAdd, by, byAs, byName, due, isTransfer) {
  var G = appGroups_();
  return pushTo_(function (s) { return !appSameWho_(s, byAs, byName) && appHit_(tgAdd, G, { as: s.as, name: s.name }); },
    (isTransfer ? '📋 工作轉給你：' : '📋 新工作：') + item, '交辦人：' + by + (due ? '｜期限 ' + due : '') + '｜點開回覆', wid, 'w' + wid);
}
/* ③ 留言 */
function pushReply_(wid, author, role) {
  try {
    var w = load_('fact_work', true).rows.filter(function (x) { return x.work_id === wid && x.deleted !== 'Y'; })[0]; if (!w || /系統紀錄/.test(role || '')) return 0;
    var G = appGroups_(), tg = appTgOf_({ targets: appParseJson_(w.targets, null), owner: w.owner, flow: w.flow }, G);
    var cName = String(w.creator || '').replace(/（.*$/, '').trim(), cAs = String(w.creator_store || '');
    var byCreator = appNameMatch_(author, cName) && (!cAs || appStoreOfRole_(role) === Number(cAs) || /體驗中心|出貨中心|管理者/.test(role || '') || cAs === 'hq' || cAs === 'dc' || cAs === 'admin');
    var rAs = appStoreOfRole_(role) || (/體驗中心/.test(role || '') ? 'hq' : (/出貨中心/.test(role || '') ? 'dc' : (/管理者/.test(role || '') ? 'admin' : '')));
    var title = '💬 ' + author + '：' + w.item;
    if (byCreator) return pushTo_(function (s) { return !appNameMatch_(s.name, author) && appHit_(tg, G, { as: s.as, name: s.name }); }, title, '交辦人留言了，點開看', wid, 'r' + wid);
    return pushTo_(function (s) { return appNameMatch_(s.name, cName) && (!cAs || String(s.as) === cAs) && !(String(s.as) === String(rAs) && appNameMatch_(s.name, author)); }, title, (role ? role + ' ' : '') + '回覆了你交辦的工作', wid, 'r' + wid);
  } catch (e) { log_('推播', 'pushReply', wid, false, errMsg_(e)); return 0; }
}
/* ④ 每天 09:30：v19.2（2026-12-04 經營者：「到期日前 3 天開始，每天都要用 APP 訊息通知他要回覆，直到他回覆為止；到期後還不回復也繼續通知，不要停」）
 *   期限在 3 天內（含今天）或已過期、這個人還沒回覆（或輪到他簽）→ 每天推一則；回覆／簽核、工作標已完成或暫停才停。Email 照舊每件只寄一次。 */
var DUE_PUSH_DAYS = 3;
function dueSplit_(rows, G, who, tdy, lim) {
  var soon = [], over = [];
  appPendingFor_(rows, G, who).forEach(function (w) { var d = String(w.due_date || ''); if (!d || d > lim) return; (d < tdy ? over : soon).push(w); });
  return { soon: soon, over: over };
}
function dueLim_() { var d = new Date(); d.setDate(d.getDate() + DUE_PUSH_DAYS); return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function dueBody_(x) {
  var a = [];
  if (x.over.length) a.push('已過期 ' + x.over.length + ' 件');
  if (x.soon.length) a.push(DUE_PUSH_DAYS + ' 天內到期 ' + x.soon.length + ' 件');
  var one = x.over.concat(x.soon);
  return a.join('、') + '，你還沒回覆' + (one.length === 1 ? '：「' + one[0].item + '」' : '') + '。請點開回覆，回覆後就不再提醒。';
}
function pushDueDaily() {
  var tdy = today_(), lim = dueLim_(), due = {};
  return pushTo_(function (s, rows, G) {
    var x = dueSplit_(rows, G, { as: s.as, name: s.name }, tdy, lim);
    due[s.endpoint] = x; return x.over.length + x.soon.length > 0;
  }, '⏰ 有工作等你回覆', function (s) { return dueBody_(due[s.endpoint]); },
    function (s) { var x = due[s.endpoint], L = x.over.concat(x.soon); return L.length === 1 ? L[0].work_id : ''; }, 'due-' + tdy);
}
/* 試算（不送）：在 Apps Script 編輯器執行，看今天 09:30 會推給誰、哪幾件 */
function pushDueDryRun() {
  listCacheClear_();
  var rows = appWork_({}, '系統').data.rows, G = appGroups_(), tdy = today_(), lim = dueLim_(), out = [];
  appSheet_('dim_app_push').rows.forEach(function (s) {
    if (!s.endpoint) return; var x = dueSplit_(rows, G, { as: s.as, name: s.name }, tdy, lim);
    if (x.over.length + x.soon.length) out.push(s.name + '（' + s.as + '）｜' + dueBody_(x) + '｜' + x.over.concat(x.soon).map(function (w) { return w.work_id + ' ' + w.item + ' ' + w.due_date; }).join('；'));
  });
  Logger.log('期限上限 ' + lim + '｜會推 ' + out.length + ' 支手機\n' + out.join('\n'));
  return out;
}
/* 同上，給網址呼叫（體驗中心密碼；只算不送） */
ACTIONS.appDueDry = function (p) { var w = appWho_(p); if (!w.hq) throw fail_('只有體驗中心可以試算', 'deny'); var o = pushDueDryRun(); return { id: 'due', data: { lim: dueLim_(), list: o }, msg: '到期推播試算 ' + o.length + ' 支' }; };
OPEN.appDueDry = 1;
function appPushTest_(p) {
  var w = appWho_(p), name = appName_(p), ep = String(p.endpoint || '');
  var n = pushTo_(function (s) { return s.endpoint === ep; }, '🔔 通知已開啟', name + '（' + w.label + '），之後有交辦給你的工作，這支手機會收到通知', '', 'test');
  if (!n) throw fail_('測試通知沒送出（這支手機的訂閱可能還沒存好，請再按一次）', 'push');
  return { id: '', data: { sent: n }, msg: '測試推播：' + name };
}

/* ---------------------------------------------------------------------
 * v13（2026-11-30，經營者：「在這一個 APP 中，也可以用 email 通知他們嗎？」→「要，照建議做」）Email 通知：
 *   何時寄：①新工作→交辦對象（不含發的人）②轉交／加人→只寄新加的 ③每天 09:30（跟到期推播同一次呼叫 appPushDue）→ 今天／明天到期、還沒回覆的人，一人一封整理信。
 *   留言不寄信（只推播），免得信箱被灌爆。
 *   收件人：dim_app_email（name 姓名、email、emp_no 104 員工編號、unit、active N＝不寄）。名字要一字不差才寄。
 *     全體店長／指定門市＝該店班表職稱含「店長／資深」的人，沒有就該店魔導師，再沒有就該區主管（MAIL_STORE_FALLBACK）；群組＝成員；人員＝本人。
 *   寄件：MailApp，用部署者帳號（mydiybc@gmail.com），寄件人名稱「自己做 工作清單」；v17.2 起一人一封、收件人直接寫本人（不再寄副本給 mydiybc，信只留在寄件備份）。Gmail 一天約 100 位收件人上限（一人一封算法相同）。
 *   寄信失敗不影響存檔（只記 log）；對不到 Email 的人記在 log（「Email 沒有：…」）。
 * --------------------------------------------------------------------- */
TABS.dim_app_email = ['name', 'email', 'emp_no', 'unit', 'active', 'updated_at', 'updated_by'];
var MAIL_FROM_NAME = '自己做 工作清單';
/* 門市的「店長」＝班表職稱含「店長／資深」（資深體驗管理師）；沒有就找該店的魔導師；再沒有就寄給該區主管（照 104「全體店長」群組 2026-11-04：8 簡萱綺、9／10 鄭至媛、12 張于歡） */
var MAIL_STORE_FALLBACK = { 8: '簡萱綺', 9: '鄭至媛', 10: '鄭至媛', 12: '張于歡' };
/* v16：App 回覆送出成功後另外呼叫（不卡住回覆）；同一則只推一次 */
ACTIONS.discussPush = function (p) {
  var k = 'dpush:' + str_(p.disc_id), c = CacheService.getScriptCache(), j = c.get(k);
  if (!j) return { id: '', data: { sent: 0 } };
  c.remove(k); var o = JSON.parse(j);
  return { id: o.id, data: { sent: pushReply_(o.id, o.author, o.role) } };
};
OPEN.discussPush = 1;
ACTIONS.appMailTest = appMailTest_; OPEN.appMailTest = 1; WRITES.appMailTest = 1;

/* 寄件帳號自己的信箱（v17.2 起寄信不再用到，只剩 mailAuthOnce 授權檢查用）。用 Drive 擁有者取得、存指令碼屬性，不用多要 userinfo.email 權限 */
function mailSelf_() {
  var pr = PropertiesService.getScriptProperties(), m = pr.getProperty('MAIL_SELF');
  if (!m) { m = DriveApp.getFolderById(ROOT_FOLDER_ID).getOwner().getEmail(); pr.setProperty('MAIL_SELF', m); }
  return m;
}
function mailEsc_(t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function mailBook_() {
  var m = {};
  appSheet_('dim_app_email').rows.forEach(function (x) {
    var n = String(x.name || '').trim(), e = String(x.email || '').trim();
    if (n && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e) && x.active !== 'N') m[n] = e;
  });
  return m;
}
/* 交辦對象 → 收件人名單 [{name, as}]（as＝店號或 ''，算待處理用） */
function mailPeopleOf_(tg, G) {
  var out = [], seen = {}, R = appRoster_();
  function add(n, as) { n = String(n || '').trim(); if (!n || seen[n]) return; seen[n] = 1; out.push({ name: n, as: as || '' }); }
  var st = tg.all ? (R.open || []) : (tg.stores || []);
  st.forEach(function (s) {
    var L = R.stores[s] || [], m = L.filter(function (x) { return /店長|資深/.test(x.role || ''); });
    if (!m.length) m = L.filter(function (x) { return /魔導/.test(x.role || ''); });
    if (!m.length && MAIL_STORE_FALLBACK[s]) m = [{ name: MAIL_STORE_FALLBACK[s] }];
    m.forEach(function (x) { add(x.name, s); });
  });
  (tg.groups || []).forEach(function (g) { (G[g] || []).forEach(function (n) { add(n, ''); }); });
  (tg.people || []).forEach(function (n) { add(n, ''); });
  return out;
}
/* v17.2：一人一封、收件人＝本人（2026-12-01 經營者：信要寄給這個人，不是統一寄到 mydiybc）；回傳寄成功幾位 */
function mailSend_(to, subject, html, wid) {
  try {
    if (!to.length) return 0;
    if (MailApp.getRemainingDailyQuota() < to.length) { log_('Email', 'mail', wid || '', false, '今天寄信額度不夠（剩 ' + MailApp.getRemainingDailyQuota() + '，要 ' + to.length + '）'); return 0; }
    var n = 0, bad = [];
    to.forEach(function (em) {
      try { MailApp.sendEmail({ to: em, subject: subject, htmlBody: html, name: MAIL_FROM_NAME }); n++; }
      catch (e) { bad.push(em + '：' + errMsg_(e)); }
    });
    if (bad.length) log_('Email', 'mail', wid || '', false, '寄失敗 ' + bad.length + ' 位：' + bad.join('；'));
    return n;
  } catch (e) { log_('Email', 'mail', wid || '', false, errMsg_(e)); return 0; }
}
function mailWrap_(title, inner, link, btn) {
  return '<div style="font-family:-apple-system,\'PingFang TC\',\'Microsoft JhengHei\',sans-serif;max-width:560px;margin:0 auto;color:#222;font-size:15px;line-height:1.6">' +
    '<div style="background:#1f8a8a;color:#fff;padding:14px 18px;border-radius:10px 10px 0 0;font-size:17px;font-weight:bold">' + mailEsc_(title) + '</div>' +
    '<div style="border:1px solid #ddd;border-top:0;padding:16px 18px;border-radius:0 0 10px 10px">' + inner +
    '<p style="text-align:center;margin:22px 0 8px"><a href="' + mailEsc_(link) + '" style="background:#1f8a8a;color:#fff;text-decoration:none;padding:12px 26px;border-radius:8px;font-weight:bold;display:inline-block">' + mailEsc_(btn) + '</a></p>' +
    '<p style="color:#888;font-size:12px;margin:14px 0 0">這封信由「自己做」工作清單 App 自動寄出，請不要直接回信；回覆請點上面的按鈕，在 App 裡留言。</p></div></div>';
}
/* ① 新工作／② 轉交加人 */
function mailNewWork_(wid, item, tgAdd, by, byName, due, imp, text, isTransfer) {
  try {
    var G = appGroups_(), book = mailBook_(), miss = [], to = [];
    mailPeopleOf_(tgAdd, G).forEach(function (x) {
      if (appNameMatch_(x.name, byName) && x.name === String(byName || '').trim()) return;   /* 發的人自己不寄 */
      if (book[x.name]) { if (to.indexOf(book[x.name]) < 0) to.push(book[x.name]); } else miss.push(x.name);
    });
    var link = APP_URL + '#w=' + encodeURIComponent(wid), body = String(text || '').trim();
    if (body.length > 600) body = body.slice(0, 600) + '…';
    var row = function (k, v) { return v ? '<tr><td style="color:#666;padding:4px 12px 4px 0;white-space:nowrap;vertical-align:top">' + k + '</td><td style="padding:4px 0">' + mailEsc_(v) + '</td></tr>' : ''; };
    var inner = '<p style="margin:0 0 10px">' + (isTransfer ? '有一件工作轉給你處理：' : '你有一件新的交辦工作：') + '</p>' +
      '<table style="border-collapse:collapse;font-size:15px">' + row('工作項目', item) + row('完成期限', due) + row('重要性', imp) + row('交辦人', by) + '</table>' +
      (body ? '<div style="background:#f6f6f6;border-radius:8px;padding:10px 12px;margin-top:12px;white-space:pre-wrap">' + mailEsc_(body) + '</div>' : '');
    var n = mailSend_(to, (isTransfer ? '【工作轉交】' : '【新工作】') + item + (due ? '（期限 ' + due + '）' : ''), mailWrap_((isTransfer ? '📋 工作轉給你：' : '📋 新工作：') + item, inner, link, '打開工作、回覆'), wid);
    log_('Email', 'mail', wid, true, (isTransfer ? '轉交' : '新工作') + '｜寄 ' + n + ' 位' + (miss.length ? '｜Email 沒有：' + miss.join('、') : ''));
    return n;
  } catch (e) { log_('Email', 'mailNewWork', wid, false, errMsg_(e)); return 0; }
}
/* ③ 每天 09:30：今天／明天到期、還沒回覆 → 一人一封（同一天只寄一次）
   v17.1（2026-11-30 經營者：「到期未回覆只要發 1 次就好，後續就不要再發，節省 google mail 用量」）：
   每件工作（含期限）對每個人只提醒一次，記在指令碼屬性 MD|工作|期限|名字；改期限＝新的一次；工作完成／刪除／回覆後自動清掉紀錄。推播 pushDueDaily 不受影響。 */
function mailDueDaily_() {
  try {
    var pr = PropertiesService.getScriptProperties(), tdy = today_();
    if (pr.getProperty('MAIL_DUE_DAY') === tdy) return 0;
    var d = new Date(); d.setDate(d.getDate() + 1); var tmr = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    listCacheClear_();
    var rows = appWork_({}, '系統').data.rows, G = appGroups_(), book = mailBook_(), R = appRoster_();
    /* 可能的收件人：所有交辦對象展開後的人（店長帶店號，回覆以店算） */
    var cand = {}, sent = 0, n = 0, skip = 0, all = pr.getProperties(), done = {}, live = {};
    Object.keys(all).forEach(function (k) { if (k.indexOf('MD|') === 0) done[k] = 1; });
    rows.forEach(function (w) {
      if (!w.due_date || w.due_date > tmr || w.progress === '已完成' || w.progress === '暫停') return;
      mailPeopleOf_(appTgOf_(w, G), G).forEach(function (x) { if (!cand[x.name] || x.as) cand[x.name] = x; });
      var fc = appFlowCur_(w); if (fc && !cand[fc]) cand[fc] = { name: fc, as: '' };   /* v19：輪到簽核的人也要提醒 */
    });
    Object.keys(cand).forEach(function (nm) {
      var who = cand[nm], em = book[nm]; if (!em) return;
      var list = appPendingFor_(rows, G, { as: who.as, name: nm }).filter(function (w) { return w.due_date && w.due_date <= tmr; });
      list.forEach(function (w) { live[mdKey_(w, nm)] = 1; });
      var all0 = list.length; list = list.filter(function (w) { return !done[mdKey_(w, nm)]; }); skip += all0 - list.length;   /* v17.1：提醒過的不再寄 */
      if (!list.length) return;
      list.sort(function (a, b) { return a.due_date < b.due_date ? -1 : 1; });
      /* v17.2：分「已過期還沒回覆」與「今天／明天到期」兩段，標題照實寫 */
      var li = function (arr) { return arr.map(function (w) { return '<li style="margin:6px 0"><a href="' + mailEsc_(APP_URL + '#w=' + encodeURIComponent(w.work_id)) + '" style="color:#1f8a8a;font-weight:bold">' + mailEsc_(w.item) + '</a><br><span style="color:#666;font-size:13px">期限 ' + mailEsc_(w.due_date) + (w.due_date < tdy ? '（已過期）' : (w.due_date === tdy ? '（今天）' : '（明天）')) + (w.importance ? '｜' + mailEsc_(w.importance) : '') + '</span></li>'; }).join(''); };
      var od = list.filter(function (w) { return w.due_date < tdy; }), soon = list.filter(function (w) { return w.due_date >= tdy; });
      var ul = function (arr) { return '<ul style="padding-left:20px;margin:0 0 12px">' + li(arr) + '</ul>'; };
      var inner = '<p style="margin:0 0 6px">' + mailEsc_(nm) + ' 你好，下面的工作你還沒回覆：</p>' +
        (soon.length ? '<p style="margin:10px 0 4px;font-weight:bold">⏰ 今天或明天到期（' + soon.length + ' 件）</p>' + ul(soon) : '') +
        (od.length ? '<p style="margin:10px 0 4px;font-weight:bold;color:#c0392b">⚠️ 已經過期（' + od.length + ' 件）</p>' + ul(od) : '');
      var subj = '【到期提醒】' + [soon.length ? soon.length + ' 件今天或明天到期' : '', od.length ? od.length + ' 件已過期' : ''].filter(String).join('、');
      var ttl = soon.length ? '⏰ 有工作快到期' : '⚠️ 有工作已過期';
      n++;
      var ok = mailSend_([em], subj, mailWrap_(ttl, inner, APP_URL, '打開工作清單'), 'due');
      sent += ok;
      if (ok) { var mk = {}; list.forEach(function (w) { mk[mdKey_(w, nm)] = tdy; }); pr.setProperties(mk); }   /* 寄成功才記，寄失敗（額度不夠）明天再試 */
    });
    /* 清掉已不需要提醒的紀錄（完成、刪除、已回覆、改期限） */
    var gone = Object.keys(done).filter(function (k) { return !live[k]; });
    gone.forEach(function (k) { pr.deleteProperty(k); });
    pr.setProperty('MAIL_DUE_DAY', tdy);
    log_('Email', 'mailDue', 'due', true, '到期提醒寄 ' + sent + '／' + n + ' 位' + (skip ? '｜提醒過不再寄 ' + skip + ' 件次' : '') + (gone.length ? '｜清紀錄 ' + gone.length : ''));
    return sent;
  } catch (e) { log_('Email', 'mailDue', 'due', false, errMsg_(e)); return 0; }
}
function mdKey_(w, nm) { return 'MD|' + w.work_id + '|' + w.due_date + '|' + nm; }

/* ---------------------------------------------------------------------
 * v19.1（2026-12-03 經營者：「任何工作清單，如果已經超過完成時間，請通知發佈人，要去檢視是否有人沒有回覆，如果已經回覆要點擊完成」）
 *   每天 09:30（跟 appPushDue 同一次）：期限已過、還沒標已完成／暫停的 App 工作 → 通知發的人，列出誰還沒回、都回了就請按「✓ 標成已完成」。
 *   推播：每天一則（直到標完成、暫停或延後期限）；Email：每件工作每個期限只寄一次（指令碼屬性 OD|工作|期限；省 Gmail 額度，同 v17.1）。
 *   只管 App 發的工作（有 creator_store）；NUEIP 舊工作不通知。
 * --------------------------------------------------------------------- */
function overdueList_(rows, G) {
  var tdy = today_(), out = [];
  rows.forEach(function (w) {
    if (!w.creator_store || !w.due_date || w.due_date >= tdy || w.progress === '已完成' || w.progress === '暫停') return;
    var cName = String(w.creator || '').replace(/（.*$/, '').trim(); if (!cName) return;
    var no = [], yes = [];
    mailPeopleOf_(appTgOf_(w, G), G).forEach(function (x) {
      if (x.name === cName) return;   /* 發的人自己不算 */
      (appRepliedBy_(w, x) ? yes : no).push(x.as ? x.as + '號店 ' + x.name : x.name);
    });
    out.push({ w: w, cName: cName, cAs: String(w.creator_store), no: no, yes: yes, cur: appFlowCur_(w) });
  });
  return out;
}
function odWhoKey_(o) { return o.cAs + '|' + o.cName; }
function odSubMatch_(s, o) { return appNameMatch_(s.name, o.cName) && (!/^\d+$/.test(o.cAs) || String(s.as) === o.cAs); }   /* 門市發的要同一家店 */
function odLine_(o) { return o.no.length ? '還有 ' + o.no.length + ' 人沒回：' + o.no.join('、') : (o.cur ? '輪到 ' + o.cur + ' 簽核' : '大家都回了，請按「✓ 標成已完成」'); }
function overdueNotify_() {
  var res = { push: 0, mail: 0, works: 0 };
  try {
    listCacheClear_();
    var rows = appWork_({}, '系統').data.rows, G = appGroups_(), L = overdueList_(rows, G), tdy = today_();
    res.works = L.length;
    var by = {}; L.forEach(function (o) { (by[odWhoKey_(o)] = by[odWhoKey_(o)] || []).push(o); });
    /* 推播（每天） */
    if (L.length) {
      var mine = function (s) { return L.filter(function (o) { return odSubMatch_(s, o); }); };
      res.push = pushTo_(function (s) { return mine(s).length > 0; }, '⚠️ 你交辦的工作已過期',
        function (s) { var a = mine(s); if (a.length === 1) return '「' + a[0].w.item + '」' + odLine_(a[0]); var ok = a.filter(function (o) { return !o.no.length && !o.cur; }).length; return a.length + ' 件已過期' + (ok ? '，其中 ' + ok + ' 件大家都回了、請按「✓ 標成已完成」' : '') + '；點開看誰還沒回'; },
        function (s) { var a = mine(s); return a.length === 1 ? a[0].w.work_id : ''; }, 'od-' + tdy);
    }
    /* Email（每件每個期限一次；同一天只跑一次） */
    var pr = PropertiesService.getScriptProperties();
    if (pr.getProperty('MAIL_OD_DAY') !== tdy) {
      var book = mailBook_(), done = {}, live = {}, n = 0, miss = [];
      Object.keys(pr.getProperties()).forEach(function (k) { if (k.indexOf('OD|') === 0) done[k] = 1; });
      L.forEach(function (o) { live[odKey_(o)] = 1; });
      Object.keys(by).forEach(function (k) {
        var arr = by[k].filter(function (o) { return !done[odKey_(o)]; }), nm = by[k][0].cName, em = book[nm];
        if (!arr.length) return; if (!em) { miss.push(nm); return; }
        arr.sort(function (a, b) { return a.w.due_date < b.w.due_date ? -1 : 1; });
        var li = arr.map(function (o) {
          var st = o.no.length ? '<span style="color:#c0392b">還有 ' + o.no.length + ' 人沒回：' + mailEsc_(o.no.join('、')) + '</span>' : (o.cur ? '<span style="color:#c0392b">輪到 ' + mailEsc_(o.cur) + ' 簽核</span>' : '<span style="color:#1e8449;font-weight:bold">✅ 大家都回了 → 請打開按「✓ 標成已完成」</span>');
          return '<li style="margin:8px 0"><a href="' + mailEsc_(APP_URL + '#w=' + encodeURIComponent(o.w.work_id)) + '" style="color:#1f8a8a;font-weight:bold">' + mailEsc_(o.w.item) + '</a><br><span style="color:#666;font-size:13px">期限 ' + mailEsc_(o.w.due_date) + '（已過期）' + (o.yes.length ? '｜已回 ' + o.yes.length + ' 人' : '') + '</span><br>' + st + '</li>';
        }).join('');
        var inner = '<p style="margin:0 0 6px">' + mailEsc_(nm) + ' 你好，你交辦的下面這些工作已經超過完成期限，請檢查：</p>' +
          '<p style="margin:0 0 6px">① 還有人沒回覆 → 提醒他們（或修改期限）<br>② 大家都回了 → 打開工作按「✓ 標成已完成」</p>' +
          '<ul style="padding-left:20px;margin:0 0 12px">' + li + '</ul>';
        var ok = mailSend_([em], '【工作已過期】你交辦的 ' + arr.length + ' 件工作請檢查回覆、完成的請按完成', mailWrap_('⚠️ 你交辦的工作已過期', inner, APP_URL, '打開工作清單'), 'od');
        res.mail += ok;
        if (ok) { var mk = {}; arr.forEach(function (o) { mk[odKey_(o)] = tdy; }); pr.setProperties(mk); n++; }
      });
      var gone = Object.keys(done).filter(function (k) { return !live[k]; }); gone.forEach(function (k) { pr.deleteProperty(k); });
      pr.setProperty('MAIL_OD_DAY', tdy);
      log_('Email', 'mailOverdue', 'od', true, '過期通知發的人：' + L.length + ' 件｜寄 ' + res.mail + ' 位' + (miss.length ? '｜Email 沒有：' + miss.join('、') : '') + (gone.length ? '｜清紀錄 ' + gone.length : ''));
    }
  } catch (e) { log_('Email', 'overdueNotify', 'od', false, errMsg_(e)); }
  return res;
}
function odKey_(o) { return 'OD|' + o.w.work_id + '|' + o.w.due_date; }
/* 試算（不送不寄）：體驗中心密碼；回過期工作、發的人、誰沒回 */
ACTIONS.appOverdueDry = function (p) {
  var w = appWho_(p); if (!w.hq) throw fail_('只有體驗中心可以試算', 'deny');
  listCacheClear_();
  var L = overdueList_(appWork_({}, '系統').data.rows, appGroups_());
  return { id: 'od', data: { list: L.map(function (o) { return { work_id: o.w.work_id, item: o.w.item, due: o.w.due_date, creator: o.cName, as: o.cAs, no: o.no, yes: o.yes.length, cur: o.cur }; }) }, msg: '過期試算 ' + L.length + ' 件' };
};
OPEN.appOverdueDry = 1;
/* 測試：體驗中心登入後，寄一封測試信給自己（名字要在 dim_app_email）或帶 to_name 指定人；dry＝只算收件人、不寄 */
function appMailTest_(p) {
  var w = appWho_(p); if (!w.hq) throw fail_('只有體驗中心可以測試寄信', 'deny');
  var book = mailBook_();
  if (p.dry) {
    var G = appGroups_(), tg = appTargets_(p.targets || { all: 1 }), ppl = mailPeopleOf_(tg, G);
    return { id: 'mail', data: { people: ppl.map(function (x) { return { name: x.name, as: x.as, email: book[x.name] ? 'Y' : '' }; }), quota: MailApp.getRemainingDailyQuota() }, msg: '寄信試算' };
  }
  var nm = String(p.to_name || appName_(p)).trim(), em = book[nm];
  if (!em) throw fail_('「' + nm + '」沒有 Email（dim_app_email）', 'invalid');
  var n = mailSend_([em], '【測試】自己做 工作清單 Email 通知', mailWrap_('🔔 Email 通知測試', '<p>' + mailEsc_(nm) + ' 你好，之後有交辦給你的工作，會寄到這個信箱。</p>', APP_URL, '打開工作清單'), 'test');
  if (!n) throw fail_('測試信沒寄出（看 log）', 'mail');
  return { id: 'mail', data: { sent: n }, msg: '測試寄信：' + nm };
}
/* 編輯器手動執行一次：觸發 Google「允許寄信」授權（v13 新增寄信權限） */
function mailAuthOnce() { return MailApp.getRemainingDailyQuota() + '｜' + mailSelf_(); }

/* ---------------------------------------------------------------------
 * v18（2026-12-01，經營者：「每個人進來後，在選擇單位和填入姓名後，應該要有自己的密碼…選擇其他人登入，就可以看到別人的工作清單」→「照 A 做」）個人密碼
 *   登入：選單位＋單位密碼（照舊）→ 選名字 → 輸入個人密碼（4～6 位數字）→ 拿到登入憑證 tk（90 天，存在這支手機）。
 *   第一次（或忘記）：寄 6 位數驗證碼到本人 Email（dim_app_email），輸入驗證碼＋設新密碼。驗證碼 10 分鐘有效、錯 5 次作廢、
 *     同一人 60 秒內不重寄、一天最多 5 封。名字要在 dim_app_email（有 Email）才能設密碼。
 *   密碼只存雜湊（加鹽、重複 300 次 SHA-256）；連錯 5 次鎖 15 分鐘。
 *   tk＝名字＋版本＋到期日，用指令碼屬性 PIN_SECRET 簽章；改密碼／重設 → 版本 +1，舊手機的 tk 全部失效。
 *   appName_ 對一般登入只認 tk 裡的名字；管理者登入（as＝admin，管理者密碼）照舊。
 *   管理者可重設某人的密碼（appPinReset）→ 那人下次要重新收驗證碼設密碼。
 * --------------------------------------------------------------------- */
TABS.dim_app_pin = ['name', 'hash', 'salt', 'ver', 'updated_at', 'updated_by', 'units'];   /* units＝驗過單位密碼的單位（逗號分開），這些單位之後只要個人密碼就能登入 */
var PIN_HARD_MAX = 10, PIN_TK_DAYS = 90, PIN_FAIL_MAX = 5, PIN_LOCK_SEC = 900, PIN_CODE_SEC = 600, PIN_CODE_GAP = 60, PIN_CODE_DAY = 5, PIN_HASH_N = 300;
ACTIONS.appPinState = appPinState_; ACTIONS.appPinCode = appPinCode_; ACTIONS.appPinSet = appPinSet_; ACTIONS.appPinLogin = appPinLogin_; ACTIONS.appPinReset = appPinReset_; ACTIONS.appPinNames = appPinNames_;
['appPinState', 'appPinCode', 'appPinSet', 'appPinLogin', 'appPinReset', 'appPinNames'].forEach(function (a) { OPEN[a] = 1; });   /* 自己驗單位密碼 */
['appPinCode', 'appPinSet', 'appPinReset'].forEach(function (a) { WRITES[a] = 1; });

function pinSecret_() {
  var pr = PropertiesService.getScriptProperties(), s = pr.getProperty('PIN_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('PIN_SECRET', s); }
  return s;
}
function pinHex_(b) { return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }
function pinHash_(pin, salt) {
  var h = salt + '|' + pin;
  for (var i = 0; i < PIN_HASH_N; i++) h = pinHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + salt, Utilities.Charset.UTF_8));
  return h;
}
function pinEq_(a, b) { a = String(a); b = String(b); if (a.length !== b.length) return false; var d = 0; for (var i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; }
function pinKey_(name) { return Utilities.base64EncodeWebSafe(Utilities.newBlob(name).getBytes()); }
function pinRow_(name) { var t = appSheet_('dim_app_pin'); return { t: t, row: t.rows.filter(function (x) { return x.name === name; })[0] || null }; }
/* 名字 → 目前版本（有設密碼才有）；暫存 10 分鐘，改密碼時清掉 */
function pinVers_() {
  var c = CacheService.getScriptCache(), hit = c.get('pin:vers');
  if (hit) { try { return JSON.parse(hit); } catch (e) { } }
  var m = {}; appSheet_('dim_app_pin').rows.forEach(function (x) { if (x.name && x.hash) m[x.name] = String(x.ver || '1'); });
  try { c.put('pin:vers', JSON.stringify(m), 600); } catch (e) { }
  return m;
}
function pinTk_(name, ver, as) {
  var exp = Date.now() + PIN_TK_DAYS * 86400000, body = Utilities.base64EncodeWebSafe(Utilities.newBlob(JSON.stringify([name, String(ver), exp, String(as || '')])).getBytes());
  return body + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, pinSecret_())).replace(/=+$/, '');
}
function pinTkName_(p) { return pinTkParse_(p).name; }
/* v18.1：驗 tk → { name, as }（as＝簽發時驗過的單位；v18 舊憑證沒有 as） */
function pinTkParse_(p) {
  var tk = String(p.tk || ''), i = tk.indexOf('.');
  function bad(m) { return fail_(m || '請重新登入（要輸入你的個人密碼）', 'auth'); }
  if (i < 1) throw bad();
  var body = tk.slice(0, i), sig = tk.slice(i + 1);
  if (!pinEq_(sig, Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, pinSecret_())).replace(/=+$/, ''))) throw bad();
  var a; try { a = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString()); } catch (e) { throw bad(); }
  if (!a || !a[0] || Number(a[2]) < Date.now()) throw bad('登入已過期，請重新登入');
  if (pinVers_()[a[0]] !== String(a[1])) throw bad('個人密碼已更改或被重設，請重新登入');
  return { name: String(a[0]), as: String(a[3] || '') };
}
/* v18.3：名字在不在這個單位的名單（用首次登入共用密碼時才檢查） */
function pinInUnit_(name, key) {
  var m = appMetaData_(), L = (key === 'hq' || key === 'dc') ? (m.staff[key] || []) : ((m.stores || {})[key] || []);
  return L.some(function (x) { return String(x.name || '').trim() === name; });
}
/* v18.1：單位代號（hq／dc／店號字串），跟 appWho_ 的 key 一樣 */
function pinUnitKey_(as) {
  as = String(as == null ? '' : as).trim();
  if (as === 'hq' || as === 'dc') return as;
  if (as === 'admin') throw fail_('管理者要用管理者密碼登入', 'invalid');
  return String(storeOf_(as).id);
}
function pinUnitWho_(k) {
  if (k === 'hq') return { key: 'hq', label: '體驗中心', hq: true };
  if (k === 'dc') return { key: 'dc', label: '出貨中心', hq: false };
  var st = storeOf_(k); return { key: String(st.id), label: st.id + '號店', short: st.short, hq: false };
}
function pinUnits_(r) { return String((r && r.units) || '').split(',').filter(String); }
/* dim_app_pin 第 7 欄 units（v18.1 加）：舊分頁沒有表頭就補上 */
function pinUnitsCol_(t) { var c = t.sh.getRange(1, 7); if (String(c.getValue()).trim() !== 'units') { if (String(c.getValue()).trim()) throw fail_('dim_app_pin 第 7 欄表頭不是 units，停止寫入', 'setup'); c.setValue('units').setFontWeight('bold').setBackground('#FFF3E0'); } }
function pinMask_(em) { var m = String(em).match(/^(.)(.*)(@.*)$/); return m ? m[1] + (m[2].length > 2 ? m[2].slice(0, 1) + '***' : '***') + m[3] : '***'; }
/* 驗單位密碼＋名字要在 Email 名單（管理者登入不用個人密碼） */
function pinWho_(p) {
  var w = appWho_(p); if (w.admin) throw fail_('管理者登入不用個人密碼', 'invalid');
  var name = cleanTxt_(p.name, APP_NAME_MAX + 10).replace(/\s+/g, ' ').trim().slice(0, APP_NAME_MAX);
  if (!name) throw fail_('請點你的名字', 'invalid');
  if (w.first && !pinInUnit_(name, w.key)) throw fail_('「' + name + '」不在' + w.label + '的名單上（門市名單來自 104 班表；體驗中心／出貨中心名單由管理者在 App ⚙︎ 維護）。請選你自己的單位，或請管理者把你加進名單', 'notinunit');   /* v18.3 */
  var em = mailBook_()[name];
  if (!em) throw fail_('「' + name + '」不在員工 Email 名單（或名字不一致），沒辦法設個人密碼。請找管理者在員工 Email 名單加上你的名字和 Email', 'noemail');
  return { w: w, name: name, em: em };
}
function pinOkFormat_(pin) {
  pin = String(pin || '');
  if (!/^\d{4,6}$/.test(pin)) throw fail_('個人密碼要 4～6 位數字', 'invalid');
  if (/^(\d)\1+$/.test(pin) || '0123456789'.indexOf(pin) >= 0 || '9876543210'.indexOf(pin) >= 0) throw fail_('密碼太好猜（同一個數字或連號），請換一組', 'invalid');
  return pin;
}
function appPinState_(p) {
  var x = pinWho_(p), r = pinRow_(x.name).row;
  return { data: { name: x.name, has: !!(r && r.hash), email: pinMask_(x.em) } };
}
function appPinCode_(p) {
  var x = pinWho_(p), c = CacheService.getScriptCache(), k = pinKey_(x.name), day = 'pc:d:' + today_() + ':' + k;
  if (c.get('pc:g:' + k)) throw fail_('驗證碼剛寄出，請等 1 分鐘再按（也看一下垃圾郵件）', 'wait');
  var nDay = Number(c.get(day) || 0); if (nDay >= PIN_CODE_DAY) throw fail_('今天寄太多次驗證碼了，請明天再試，或請管理者協助', 'wait');
  var code = ('00000' + Math.floor(Math.random() * 1000000)).slice(-6);
  var inner = '<p style="margin:0 0 10px">' + mailEsc_(x.name) + ' 你好，你的「自己做」App 驗證碼是：</p>' +
    '<p style="font-size:30px;font-weight:bold;letter-spacing:6px;text-align:center;margin:8px 0 14px">' + code + '</p>' +
    '<p style="margin:0;color:#666;font-size:13px">10 分鐘內有效。輸入驗證碼後設定你自己的密碼。不是你本人要求的話，不用理這封信。</p>';
  var n = mailSend_([x.em], '【自己做】驗證碼 ' + code, mailWrap_('🔑 設定個人密碼', inner, APP_URL, '打開自己做 App'), 'pin');
  if (!n) throw fail_('驗證碼沒寄出（今天寄信額度可能用完），請稍後再試', 'mail');
  c.put('pc:' + k, JSON.stringify({ c: code, n: 0 }), PIN_CODE_SEC); c.put('pc:g:' + k, '1', PIN_CODE_GAP); c.put(day, String(nDay + 1), 21600);
  return { id: x.name, data: { email: pinMask_(x.em) }, msg: '寄個人密碼驗證碼：' + x.name };
}
function appPinSet_(p) {
  var x = pinWho_(p), pin = pinOkFormat_(p.pin), c = CacheService.getScriptCache(), k = pinKey_(x.name), j = c.get('pc:' + k), o;
  try { o = j ? JSON.parse(j) : null; } catch (e) { o = null; }
  if (!o) throw fail_('驗證碼已過期，請按「重寄驗證碼」', 'code');
  if (!pinEq_(String(p.code || '').replace(/\D/g, ''), o.c)) {
    o.n++; if (o.n >= PIN_FAIL_MAX) { c.remove('pc:' + k); throw fail_('驗證碼錯太多次，請重寄驗證碼', 'code'); }
    c.put('pc:' + k, JSON.stringify(o), PIN_CODE_SEC); Utilities.sleep(600);
    throw fail_('驗證碼不對（還可以試 ' + (PIN_FAIL_MAX - o.n) + ' 次）', 'code');
  }
  c.remove('pc:' + k);
  var R = pinRow_(x.name), t = R.t, salt = Utilities.getUuid(), ver = String((Number(R.row && R.row.ver) || 0) + 1);
  pinUnitsCol_(t);
  var U = pinUnits_(R.row); if (U.indexOf(x.w.key) < 0) U.push(x.w.key);
  var obj = { name: x.name, hash: pinHash_(pin, salt), salt: salt, ver: ver, updated_at: now_(), updated_by: x.name + '（' + x.w.label + '，Email 驗證）', units: U.join(',') };
  put_(t, R.row ? R.row._row : nextRow_(t), obj);
  c.remove('pin:vers'); c.remove('pin:names'); c.remove('pf:' + k); c.remove('pl:' + k); PropertiesService.getScriptProperties().deleteProperty('PFT|' + k);
  return { id: x.name, data: { name: x.name, tk: pinTk_(x.name, ver, x.w.key), as: x.w.key, label: x.w.label, hq: !!x.w.hq }, msg: '設定個人密碼：' + x.name + '（第 ' + ver + ' 版）' };
}
/* v18.1：有帶單位密碼（第一次在這個單位用）→ 驗單位密碼並把單位記進 units；沒帶 → 只能登入 units 裡的單位 */
function appPinLogin_(p) {
  var withPw = !!String(p.pw || '').trim(), x;
  if (withPw) x = pinWho_(p);
  else {
    var k0 = pinUnitKey_(p.as), nm = cleanTxt_(p.name, APP_NAME_MAX + 10).replace(/\s+/g, ' ').trim().slice(0, APP_NAME_MAX);
    if (!nm) throw fail_('請點你的名字', 'invalid');
    x = { w: pinUnitWho_(k0), name: nm };
  }
  var c = CacheService.getScriptCache(), k = pinKey_(x.name), pr = PropertiesService.getScriptProperties();
  if (Number(pr.getProperty('PFT|' + k) || 0) >= PIN_HARD_MAX) throw fail_('密碼錯太多次，已停用；請按「第一次登入／忘記密碼」用 Email 驗證碼重設', 'pinlock');
  if (c.get('pl:' + k)) throw fail_('密碼錯太多次，已鎖 15 分鐘；忘記密碼請按「忘記密碼」', 'pinlock');
  var R = pinRow_(x.name), r = R.row;
  if (!r || !r.hash) throw fail_('你還沒設定個人密碼', 'nopin');
  if (!withPw && pinUnits_(r).indexOf(x.w.key) < 0) throw fail_('你在「' + x.w.label + '」還沒用單位密碼登入過，請按「第一次登入」', 'nounit');
  if (!pinEq_(pinHash_(String(p.pin || ''), r.salt), r.hash)) {
    var n = Number(c.get('pf:' + k) || 0) + 1, tot = Number(pr.getProperty('PFT|' + k) || 0) + 1; Utilities.sleep(800);
    pr.setProperty('PFT|' + k, String(tot));
    if (tot >= PIN_HARD_MAX) { log_('訪客', 'appPinLogin', x.name, false, '個人密碼累計連錯 ' + PIN_HARD_MAX + ' 次，停用到 Email 重設'); throw fail_('密碼錯太多次，已停用；請按「第一次登入／忘記密碼」用 Email 驗證碼重設', 'pinlock'); }
    if (n >= PIN_FAIL_MAX) { c.remove('pf:' + k); c.put('pl:' + k, '1', PIN_LOCK_SEC); log_('訪客', 'appPinLogin', x.name, false, '個人密碼連錯 ' + PIN_FAIL_MAX + ' 次，鎖 15 分鐘'); throw fail_('密碼錯太多次，已鎖 15 分鐘；忘記密碼請按「忘記密碼」', 'pinlock'); }
    c.put('pf:' + k, String(n), PIN_LOCK_SEC);
    throw fail_('個人密碼不對（還可以試 ' + (PIN_FAIL_MAX - n) + ' 次）', 'pin');
  }
  c.remove('pf:' + k); pr.deleteProperty('PFT|' + k);
  if (withPw && pinUnits_(r).indexOf(x.w.key) < 0) {   /* 第一次在這個單位用 → 記下來（要鎖） */
    var lk = LockService.getScriptLock(); lk.waitLock(15000);
    try { var R2 = pinRow_(x.name); pinUnitsCol_(R2.t); var U = pinUnits_(R2.row); U.push(x.w.key); put_(R2.t, R2.row._row, { units: U.join(',') }); pinNamesClear_(); } finally { lk.releaseLock(); }
  }
  return { data: { name: x.name, tk: pinTk_(x.name, String(r.ver || '1'), x.w.key), as: x.w.key, label: x.w.label, hq: !!x.w.hq } };
}
/* v18.1：登入頁「你是誰」：這個單位設好個人密碼的人（只回名字，不用密碼） */
function appPinNames_(p) {
  var all = pinNamesAll_();
  if (p.all) return { data: { all: all } };   /* v18.4：一次回全部單位 */
  var k = pinUnitKey_(p.as);
  return { data: { as: k, label: pinUnitWho_(k).label, names: all[k] || [] } };
}
/* v18.4：單位 → 設好個人密碼的名字；暫存 10 分鐘，pinNamesClear_ 清 */
function pinNamesAll_() {
  var c = CacheService.getScriptCache(), hit = c.get('pin:names');
  if (hit) { try { return JSON.parse(hit); } catch (e) { } }
  var m = {};
  appSheet_('dim_app_pin').rows.forEach(function (r) { if (!r.name || !r.hash) return; pinUnits_(r).forEach(function (k) { (m[k] = m[k] || []).push(r.name); }); });
  try { c.put('pin:names', JSON.stringify(m), 600); } catch (e) { }
  return m;
}
function pinNamesClear_() { CacheService.getScriptCache().remove('pin:names'); }
/* 管理者重設某人的個人密碼（清掉雜湊、版本 +1 → 那人所有手機登出，下次要收驗證碼重設） */
function appPinReset_(p) {
  var w = appWho_(p); if (!w.admin) throw fail_('只有管理者可以重設個人密碼', 'deny');
  var who = cleanTxt_(p.name, APP_NAME_MAX + 10).replace(/\s+/g, ' ').trim(), target = cleanTxt_(p.target, APP_NAME_MAX + 10).replace(/\s+/g, ' ').trim();
  if (!target) throw fail_('請填要重設的名字', 'invalid');
  var R = pinRow_(target);
  if (!R.row || !R.row.hash) throw fail_('「' + target + '」還沒設定個人密碼，不用重設', 'invalid');
  put_(R.t, R.row._row, { hash: '', salt: '', ver: String((Number(R.row.ver) || 0) + 1), updated_at: now_(), updated_by: (who || '管理者') + '（管理者重設）' });
  CacheService.getScriptCache().remove('pin:vers'); pinNamesClear_();
  return { id: target, data: { name: target }, msg: '重設個人密碼：' + target + '｜' + (who || '管理者') };
}

/* ---------------------------------------------------------------------
 * v19（2026-12-01，經營者：「指定人員依簽核順序：讓第 1 個人簽完，纔可以讓第 2 個人籤…」→ 按「✓ 簽核」才算、輪到才看得到、可退回給發的人）
 *   appWorkSign {work_id, ok:1} ＝輪到的人簽核 → 下一位收到推播＋Email；全部簽完通知發的人。
 *   appWorkSign {work_id, ok:0, why} ＝退回（原因必填）→ 流程停住、通知發的人；發的人按「重新送出簽核」或修改存檔 → 從第 1 位重簽（round+1）。
 *   每次簽核／退回都留一則留言（role＝單位・簽核），所以留言區看得到誰什麼時候簽、退回原因。
 * --------------------------------------------------------------------- */
ACTIONS.appWorkSign = appWorkSign_; OPEN.appWorkSign = 1; WRITES.appWorkSign = 1;
ACTIONS.appWorkResend = appWorkResend_; OPEN.appWorkResend = 1; WRITES.appWorkResend = 1;
function appWorkSign_(p) {
  var w = appWho_(p), name = appName_(p), by = name + '（' + w.label + '）';
  appWorkCols_();
  var id = str_(p.work_id), row = id ? workRowLite_(id) : null;
  if (!row) throw fail_('找不到這件工作（可能已刪除）', 'notfound');
  var tg = appTargets_(appParseJson_(row.targets, null) || {}), seq = tg.seq || [], f = appParseJson_(row.flow, null);
  if (!seq.length || !f) throw fail_('這件工作沒有依序簽核', 'invalid');
  if (row.progress === '已完成' || row.progress === '暫停') throw fail_('這件工作已' + row.progress + '，不能簽核', 'invalid');
  var at = Number(f.at) || 0, cur = at < seq.length ? seq[at] : '';
  if (f.back) throw fail_('這件工作已被退回，等發的人重新送出', 'invalid');
  if (!cur) throw fail_('這件工作已經全部簽完', 'invalid');
  if (!appNameMatch_(cur, name)) throw fail_('現在輪到「' + cur + '」簽核，不是你', 'deny');
  var ok = !!Number(p.ok), why = cleanTxt_(p.why, 500).replace(/\r\n?/g, '\n').trim();
  if (!ok && !why) throw fail_('退回要寫原因', 'invalid');
  var ts = now_(), N = seq.length;
  if (ok) { f.done = (f.done || []).concat([{ n: name, ts: ts }]); f.at = at + 1; }
  else f.back = { n: name, ts: ts, why: why };
  var t = sheetTail_('fact_work'), upd = { flow: JSON.stringify(f), updated_at: ts, updated_by: by };
  if ((row.progress || '未開始') === '未開始') upd.progress = '進行中';
  putCols_(t, row._row, upd, function (h) { return upd[h] !== undefined; });
  var d = sheetTail_('fact_work_discuss');
  putRow_(d, nextRow_(d), { work_id: id, author: name, ts: ts, role: w.label + '・簽核',
    text: ok ? ('✓ 簽核（第 ' + (at + 1) + '／' + N + ' 位）' + (why ? '\n' + why : '')) : ('✗ 退回給發的人\n原因：' + why),
    disc_id: 'G' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100), att: '', src: 'app', deleted: '', deleted_at: '' });
  try { CacheService.getScriptCache().remove('stat'); } catch (ce) { }
  var cName = appCreatorName_(row), cAs = String(row.creator_store || ''), next = ok && f.at < N ? seq[f.at] : '';
  try {
    if (next) appSignNotify_(next, '', '✍️ 輪到你簽核：' + row.item, '第 ' + (f.at + 1) + '／' + N + ' 位｜' + name + ' 已簽｜交辦人：' + (row.creator || ''), id, row);
    else appSignNotify_(cName, cAs, ok ? '✅ 簽核完成：' + row.item : '↩️ 被退回：' + row.item,
      ok ? N + ' 位都簽完了（最後：' + name + '）' : name + ' 退回：' + why, id, row);
  } catch (e) { log_('推播', 'appWorkSign', id, false, errMsg_(e)); }
  var view = workView_(Object.assign({}, row, upd)); view.discuss = discOf_(id);
  return { id: id, data: { work: view }, msg: (ok ? '簽核 ' + (at + 1) + '/' + N : '退回') + '：' + row.item + '｜' + by + (why && !ok ? '｜' + why : '') };
}
/* 發的人：退回後重新送出（不用改內容）→ 從第 1 位重簽 */
function appWorkResend_(p) {
  var w = appWho_(p), name = appName_(p), by = name + '（' + w.label + '）';
  var id = str_(p.work_id), row = id ? workRowLite_(id) : null;
  if (!row) throw fail_('找不到這件工作（可能已刪除）', 'notfound');
  if (!appCanEdit_(w, row, name)) throw fail_('只有發這件工作的人能重新送出', 'deny');
  var tg = appTargets_(appParseJson_(row.targets, null) || {}), f = appParseJson_(row.flow, null);
  if (!tg.seq.length || !f || !f.back) throw fail_('這件工作沒有被退回', 'invalid');
  var nf = { at: 0, done: [], back: null, round: (Number(f.round) || 1) + 1 }, ts = now_();
  var t = sheetTail_('fact_work'), upd = { flow: JSON.stringify(nf), updated_at: ts, updated_by: by };
  putCols_(t, row._row, upd, function (h) { return upd[h] !== undefined; });
  var d = sheetTail_('fact_work_discuss');
  putRow_(d, nextRow_(d), { work_id: id, author: name, ts: ts, role: w.label + '・系統紀錄', text: '重新送出簽核（第 ' + nf.round + ' 輪，從 ' + tg.seq[0] + ' 開始）',
    disc_id: 'S' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100), att: '', src: 'app', deleted: '', deleted_at: '' });
  try { appSignNotify_(tg.seq[0], '', '✍️ 輪到你簽核：' + row.item, '重新送出（第 ' + nf.round + ' 輪）｜交辦人：' + (row.creator || ''), id, row); } catch (e) { log_('推播', 'appWorkResend', id, false, errMsg_(e)); }
  var view = workView_(Object.assign({}, row, upd)); view.discuss = discOf_(id);
  return { id: id, data: { work: view }, msg: '重新送出簽核：' + row.item + '｜' + by };
}
/* 通知一個人（推播＋Email）；as 有給就只推那個單位登入的手機 */
function appSignNotify_(nm, as, title, body, wid, row) {
  pushTo_(function (s) { return appNameMatch_(s.name, nm) && (!as || String(s.as) === String(as)); }, title, body, wid, 'g' + wid);
  var em = mailBook_()[nm]; if (!em) { log_('Email', 'mail', wid, false, '簽核通知｜Email 沒有：' + nm); return; }
  var inner = '<p style="margin:0 0 10px">' + mailEsc_(nm) + ' 你好，</p><p style="margin:0 0 8px;font-weight:bold">' + mailEsc_(title) + '</p><p style="margin:0;color:#444">' + mailEsc_(body) + '</p>' +
    (row && row.due_date ? '<p style="margin:8px 0 0;color:#666;font-size:13px">期限 ' + mailEsc_(row.due_date) + '</p>' : '');
  var n = mailSend_([em], title, mailWrap_(title, inner, APP_URL + '#w=' + encodeURIComponent(wid), '打開工作'), wid);
  log_('Email', 'mail', wid, true, '簽核通知｜寄 ' + n + ' 位：' + nm);
}

