/**
 * 門市 LINE 群組監看：客人問題 10 分鐘沒人回 → LINE 私訊經營者
 * v1.0（2026-11-30）
 *
 * 運作方式
 *  1. 一個 LINE 官方帳號（監看機器人）被拉進客人群組，只看、不在群組說話。
 *  2. 群組裡出現「問句」＝客人提問，開始計時（經營者裁定：只有客人會問問題、店員不會問）。
 *  3. 之後「別人」在群組發任何「不是問句」的訊息（文字、貼圖、圖片都算）＝已回覆，停止計時。
 *     提問的客人自己追問不算回覆；另一位客人也來問，各自計時。
 *  4. 每分鐘檢查：超過 10 分鐘沒人回 → 私訊綁定的通知對象（同一分鐘的多則合併成一則），24 小時都提醒。
 *
 * 指令碼屬性（專案設定 → 指令碼屬性）
 *  LINE_TOKEN   LINE 官方帳號的 Channel access token（由經營者自己貼，程式不顯示）
 *  SHEET_ID     資料試算表（setup() 自動建立）
 *  WEBHOOK_KEY  網址暗號（setup() 自動產生；LINE 送來的網址要帶 ?k=暗號 才收）
 *  BIND_CODE    綁定碼（setup() 自動產生；私訊機器人「綁定 碼」就會收到提醒）
 */

const CFG = {
  WAIT_MIN: 10,                 // 幾分鐘沒人回就提醒
  KEEP_DAYS: 90,                // 紀錄保留天數
  NOTIFY_ANSWERED: false,       // 已提醒的問題後來有人回了，要不要再私訊一則「已回覆」（會多花額度，預設關）
  FAIL_BACKOFF_MIN: 10,         // 私訊失敗後隔幾分鐘再試
  TZ: 'Asia/Taipei',
  API: 'https://api.line.me/v2/bot'
};

// 問句判斷：符合任一就算問題
const Q_RE = /[?？]|嗎|請問|想問|問一下|問問|怎麼|怎樣|如何|多少|幾點|幾位|幾個|幾人|幾號|幾天|幾月|幾歲|哪裡|哪邊|哪個|哪天|哪一|哪家|什麼|甚麼|為什麼|為何|何時|能不能|可不可以|可否|有沒有|是不是|是否|要不要|會不會|好不好|行不行|對不對|還有位|還有空/;
const Q_END_RE = /(呢|勒|咧)[\s。.!！~～]*$/;

const SH = {
  PEND: { name: '待回問題', head: ['群組ID', '群組名稱', '提問者ID', '提問者', '提問時間', '問題內容', '狀態', '提醒時間', '回覆時間', '回覆者'] },
  GROUP: { name: '群組', head: ['群組ID', '群組名稱', '店別／備註', '監控(Y/N)', '加入時間', '狀態'] },
  NOTIFY: { name: '通知對象', head: ['userId', '名稱', '綁定時間'] },
  LOG: { name: '紀錄', head: ['時間', '群組ID', 'userId', '訊息類型', '內容（前100字）', '判定'] }
};
// 待回問題欄位（0 起算）
const C = { GID: 0, GNAME: 1, UID: 2, UNAME: 3, AT: 4, TEXT: 5, ST: 6, ALERT: 7, ANS: 8, ANSBY: 9 };
const ST = { OPEN: '待回', ALERTED: '已提醒', DONE: '已回覆' };

/* ───────── 純邏輯（可離線測試） ───────── */

function isQuestion_(text) {
  if (!text) return false;
  const t = String(text).trim();
  if (!t) return false;
  return Q_RE.test(t) || Q_END_RE.test(t);
}

/**
 * 一則群組訊息進來時要做什麼。
 * open：這個群組還沒回覆的問題 [{row, uid}]
 * 回傳 { answerRows:[要標已回覆的列], appendRow:列或null, create:true/false }
 */
function decide_(open, uid, isQ) {
  const mine = open.filter(o => o.uid === uid);
  const others = open.filter(o => o.uid !== uid);
  const res = { answerRows: [], appendRow: null, create: false };
  if (isQ) {
    if (mine.length) res.appendRow = mine[0].row;   // 同一位客人追問：併進原問題，不重新計時
    else res.create = true;                          // 新的客人問題
  } else {
    res.answerRows = others.map(o => o.row);         // 別人發非問句 → 其他人的問題都算已回
  }
  return res;
}

/** 從待回問題的列，挑出該提醒的（超過 waitMin 分鐘、狀態待回） */
function dueRows_(rows, nowMs, waitMin) {
  const out = [];
  rows.forEach((r, i) => {
    if (r[C.ST] !== ST.OPEN) return;
    const at = r[C.AT] instanceof Date ? r[C.AT].getTime() : new Date(r[C.AT]).getTime();
    if (!isNaN(at) && nowMs - at >= waitMin * 60000) out.push(i);
  });
  return out;
}

function fmtTime_(d) {
  return Utilities.formatDate(d instanceof Date ? d : new Date(d), CFG.TZ, 'MM/dd HH:mm');
}

function buildAlert_(items, nowMs) {
  const lines = ['⏰ 客人問題 ' + CFG.WAIT_MIN + ' 分鐘沒人回（' + items.length + ' 則）'];
  items.forEach(r => {
    const at = r[C.AT] instanceof Date ? r[C.AT] : new Date(r[C.AT]);
    const waited = Math.floor((nowMs - at.getTime()) / 60000);
    lines.push('');
    lines.push('【' + (r[C.GNAME] || '未命名群組') + '】');
    lines.push('客人：' + (r[C.UNAME] || '（未知）'));
    lines.push(fmtTime_(at) + ' 問：' + String(r[C.TEXT]).slice(0, 200));
    lines.push('已等 ' + waited + ' 分鐘');
  });
  let s = lines.join('\n');
  if (s.length > 4900) s = s.slice(0, 4890) + '\n…（太長已截斷）';
  return s;
}

/* ───────── 試算表 ───────── */

function P_() { return PropertiesService.getScriptProperties(); }

function ss_() {
  const id = P_().getProperty('SHEET_ID');
  if (!id) throw new Error('還沒執行 setup()');
  return SpreadsheetApp.openById(id);
}

function sheet_(def) {
  const ss = ss_();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, sh.getLastColumn()).getValues();
}

function log_(gid, uid, type, text, verdict) {
  try {
    sheet_(SH.LOG).appendRow([new Date(), gid || '', uid || '', type || '', String(text || '').slice(0, 100), verdict || '']);
  } catch (e) { console.error('log 失敗', e); }
}

/* ───────── LINE API ───────── */

function token_() {
  const t = P_().getProperty('LINE_TOKEN');
  if (!t) throw new Error('指令碼屬性還沒放 LINE_TOKEN');
  return t;
}

function lineGet_(path) {
  const res = UrlFetchApp.fetch(CFG.API + path, {
    headers: { Authorization: 'Bearer ' + token_() }, muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) return null;
  return JSON.parse(res.getContentText());
}

function linePost_(path, body) {
  const res = UrlFetchApp.fetch(CFG.API + path, {
    method: 'post', contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token_() },
    payload: JSON.stringify(body), muteHttpExceptions: true
  });
  return { code: res.getResponseCode(), body: res.getContentText() };
}

function reply_(replyToken, text) {
  if (!replyToken) return;
  linePost_('/message/reply', { replyToken: replyToken, messages: [{ type: 'text', text: text }] });
}

function groupName_(src) {
  const gid = src.groupId || src.roomId;
  const cache = CacheService.getScriptCache();
  const k = 'g:' + gid;
  const hit = cache.get(k);
  if (hit) return hit;
  let name = '';
  if (src.groupId) {
    const j = lineGet_('/group/' + src.groupId + '/summary');
    name = (j && j.groupName) || '';
  }
  if (!name) name = '多人聊天室 ' + gid.slice(-6);
  cache.put(k, name, 21600);
  return name;
}

function memberName_(src, uid) {
  if (!uid) return '（未知）';
  const cache = CacheService.getScriptCache();
  const k = 'u:' + uid;
  const hit = cache.get(k);
  if (hit) return hit;
  const path = src.groupId ? '/group/' + src.groupId + '/member/' + uid : '/room/' + src.roomId + '/member/' + uid;
  const j = lineGet_(path);
  const name = (j && j.displayName) || '（未知）';
  cache.put(k, name, 21600);
  return name;
}

/* ───────── 收訊息（LINE Webhook） ───────── */

function doGet() {
  return ContentService.createTextOutput('ok');
}

function doPost(e) {
  const out = ContentService.createTextOutput('ok');
  try {
    const key = P_().getProperty('WEBHOOK_KEY');
    if (!key || !e || !e.parameter || e.parameter.k !== key) return out;   // 暗號不對：不處理
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const events = body.events || [];
    if (!events.length) return out;                                          // LINE「驗證」按鈕送的空事件
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      events.forEach(ev => {
        try { handleEvent_(ev); } catch (err) { log_('', '', 'error', String(err), '處理失敗'); }
      });
    } finally { lock.releaseLock(); }
  } catch (err) {
    console.error(err);
  }
  return out;
}

function handleEvent_(ev) {
  const src = ev.source || {};
  if (src.type === 'user') return handleDirect_(ev);
  if (src.type !== 'group' && src.type !== 'room') return;
  const gid = src.groupId || src.roomId;

  if (ev.type === 'join') { upsertGroup_(src, '監控中'); log_(gid, '', 'join', '', '機器人加入群組'); return; }
  if (ev.type === 'leave') { upsertGroup_(src, '已離開'); log_(gid, '', 'leave', '', '機器人離開群組'); return; }
  if (ev.type !== 'message') return;

  const g = upsertGroup_(src, null);
  if (g.watch === 'N') return;

  const msg = ev.message || {};
  const uid = src.userId || '';
  const text = msg.type === 'text' ? msg.text : '';
  const isQ = msg.type === 'text' && isQuestion_(text);
  const ts = new Date(ev.timestamp || Date.now());

  const sh = sheet_(SH.PEND);
  const all = rows_(sh);
  const open = [];
  all.forEach((r, i) => {
    if (r[C.GID] === gid && (r[C.ST] === ST.OPEN || r[C.ST] === ST.ALERTED)) open.push({ row: i + 2, uid: r[C.UID], st: r[C.ST], r: r });
  });

  const d = decide_(open, uid, isQ);
  const verdict = [];

  if (d.answerRows.length) {
    const who = memberName_(src, uid);
    const alertedDone = [];
    d.answerRows.forEach(row => {
      const o = open.find(x => x.row === row);
      sh.getRange(row, C.ST + 1).setValue(ST.DONE);
      sh.getRange(row, C.ANS + 1, 1, 2).setValues([[ts, who]]);
      if (o && o.st === ST.ALERTED) alertedDone.push(o.r);
    });
    verdict.push('回覆 ' + d.answerRows.length + ' 則');
    if (CFG.NOTIFY_ANSWERED && alertedDone.length) {
      pushAll_('✅ 【' + g.name + '】剛剛的客人問題已有人回覆（' + who + '）');
    }
  }
  if (d.appendRow) {
    const cell = sh.getRange(d.appendRow, C.TEXT + 1);
    cell.setValue(String(cell.getValue()) + '\n' + text);
    verdict.push('客人追問（併入）');
  }
  if (d.create) {
    sh.appendRow([gid, g.name, uid, memberName_(src, uid), ts, text, ST.OPEN, '', '', '']);
    verdict.push('新問題，開始計時');
  }
  log_(gid, uid, msg.type, text, verdict.join('；') || (isQ ? '問句' : '一般訊息'));
}

/** 私訊機器人：綁定／解除綁定 */
function handleDirect_(ev) {
  if (ev.type !== 'message' || !ev.message || ev.message.type !== 'text') return;
  const uid = ev.source.userId;
  const text = ev.message.text.trim();
  const code = P_().getProperty('BIND_CODE');
  const sh = sheet_(SH.NOTIFY);
  const all = rows_(sh);
  const idx = all.findIndex(r => r[0] === uid);

  if (code && text.replace(/\s+/g, '') === '綁定' + code) {
    if (idx < 0) {
      let name = '';
      const j = lineGet_('/profile/' + uid);
      if (j && j.displayName) name = j.displayName;
      sh.appendRow([uid, name, new Date()]);
    }
    reply_(ev.replyToken, '✅ 綁定完成。客人在群組問問題 ' + CFG.WAIT_MIN + ' 分鐘沒人回，會私訊通知你。');
    log_('', uid, 'bind', '', '綁定通知對象');
    return;
  }
  if (text === '解除綁定' && idx >= 0) {
    sh.deleteRow(idx + 2);
    reply_(ev.replyToken, '已解除綁定，不會再收到提醒。');
    log_('', uid, 'unbind', '', '解除綁定');
    return;
  }
  if (text === '狀態' && idx >= 0) {
    const pend = rows_(sheet_(SH.PEND)).filter(r => r[C.ST] === ST.OPEN || r[C.ST] === ST.ALERTED);
    const groups = rows_(sheet_(SH.GROUP)).filter(r => r[5] === '監控中' && r[3] !== 'N');
    reply_(ev.replyToken, '監控中群組：' + groups.length + ' 個\n目前沒人回的客人問題：' + pend.length + ' 則');
  }
}

/** 記錄群組（第一次看到就加進「群組」分頁）；status 給值就更新狀態 */
function upsertGroup_(src, status) {
  const gid = src.groupId || src.roomId;
  const sh = sheet_(SH.GROUP);
  const all = rows_(sh);
  const idx = all.findIndex(r => r[0] === gid);
  if (idx < 0) {
    const name = groupName_(src);
    sh.appendRow([gid, name, '', 'Y', new Date(), status || '監控中']);
    return { name: name, watch: 'Y' };
  }
  if (status) sh.getRange(idx + 2, 6).setValue(status);
  return { name: all[idx][1] || groupName_(src), watch: String(all[idx][3] || 'Y').trim().toUpperCase() };
}

/* ───────── 每分鐘檢查（時間觸發） ───────── */

function checkPending() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const props = P_();
    const lastFail = Number(props.getProperty('LAST_FAIL') || 0);
    if (lastFail && Date.now() - lastFail < CFG.FAIL_BACKOFF_MIN * 60000) return;

    const sh = sheet_(SH.PEND);
    const all = rows_(sh);
    const nowMs = Date.now();
    const due = dueRows_(all, nowMs, CFG.WAIT_MIN);
    if (!due.length) return;

    const items = due.map(i => all[i]);
    const r = pushAll_(buildAlert_(items, nowMs));
    if (!r.ok) {
      props.setProperty('LAST_FAIL', String(Date.now()));
      log_('', '', 'push', r.msg, '提醒失敗，' + CFG.FAIL_BACKOFF_MIN + ' 分鐘後再試');
      return;
    }
    props.deleteProperty('LAST_FAIL');
    const now = new Date();
    due.forEach(i => sh.getRange(i + 2, C.ST + 1, 1, 2).setValues([[ST.ALERTED, now]]));
    log_('', '', 'push', '', '已提醒 ' + due.length + ' 則');
  } finally { lock.releaseLock(); }
}

/** 私訊所有通知對象（一次送出、算一則／人） */
function pushAll_(text) {
  const ids = rows_(sheet_(SH.NOTIFY)).map(r => r[0]).filter(Boolean);
  if (!ids.length) return { ok: false, msg: '還沒有人綁定通知對象' };
  const msg = [{ type: 'text', text: text }];
  const res = ids.length === 1
    ? linePost_('/message/push', { to: ids[0], messages: msg })
    : linePost_('/message/multicast', { to: ids, messages: msg });
  return res.code === 200 ? { ok: true } : { ok: false, msg: res.code + ' ' + res.body.slice(0, 80) };
}

/* ───────── 每天清理（時間觸發，凌晨 4 點） ───────── */

function dailyCleanup() {
  const cutoff = Date.now() - CFG.KEEP_DAYS * 86400000;
  [SH.LOG, SH.PEND].forEach(def => {
    const sh = sheet_(def);
    const all = rows_(sh);
    const tcol = def === SH.LOG ? 0 : C.AT;
    // 資料是照時間往下加的：從最上面開始數，連續「超過保留天數且已結案」的列一次刪掉
    let n = 0;
    while (n < all.length) {
      const t = all[n][tcol] instanceof Date ? all[n][tcol].getTime() : 0;
      const closed = def === SH.LOG || all[n][C.ST] === ST.DONE || all[n][C.ST] === ST.ALERTED;
      if (!(t && t < cutoff && closed)) break;
      n++;
    }
    if (n) sh.deleteRows(2, n);
  });
}

/* ───────── 安裝與檢查（在編輯器手動執行） ───────── */

function setup() {
  const props = P_();
  if (!props.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create('門市LINE群組監看_資料');
    ss.setSpreadsheetTimeZone(CFG.TZ);
    props.setProperty('SHEET_ID', ss.getId());
    [SH.PEND, SH.GROUP, SH.NOTIFY, SH.LOG].forEach(sheet_);
    const first = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
    if (first && ss.getSheets().length > 1) ss.deleteSheet(first);
  }
  if (!props.getProperty('WEBHOOK_KEY')) props.setProperty('WEBHOOK_KEY', Utilities.getUuid().replace(/-/g, ''));
  if (!props.getProperty('BIND_CODE')) props.setProperty('BIND_CODE', String(Math.floor(100000 + Math.random() * 900000)));

  ScriptApp.getProjectTriggers().forEach(t => {
    if (['checkPending', 'dailyCleanup'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkPending').timeBased().everyMinutes(1).create();
  ScriptApp.newTrigger('dailyCleanup').timeBased().atHour(4).everyDays(1).inTimezone(CFG.TZ).create();
  showSetupInfo();
}

/** 顯示安裝資訊（不顯示 LINE_TOKEN） */
function showSetupInfo() {
  const p = P_();
  const url = ScriptApp.getService().getUrl();
  console.log('資料試算表：https://docs.google.com/spreadsheets/d/' + p.getProperty('SHEET_ID'));
  console.log('Webhook 網址：' + (url ? url + '?k=' + p.getProperty('WEBHOOK_KEY') : '（還沒部署成網頁應用程式）'));
  console.log('綁定碼：' + p.getProperty('BIND_CODE') + '（私訊機器人「綁定 ' + p.getProperty('BIND_CODE') + '」）');
  console.log('LINE_TOKEN：' + (p.getProperty('LINE_TOKEN') ? '已設定' : '❌ 還沒設定'));
  console.log('排程：' + ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction()).join('、'));
}

/** 測試私訊：送一則測試訊息給所有通知對象 */
function testPush() {
  console.log(JSON.stringify(pushAll_('🔔 測試：門市群組監看機器人可以正常私訊你。')));
}
