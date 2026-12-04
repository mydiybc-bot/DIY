/* 2026-12-04 一次性（已執行完）：2027草莓季已核准申請單補「第一單處理」（經營者指示，不必請主廚回申請表補選）
   補了：草莓季 7 張單、16 列（草莓、草莓果漿、藍莓、紅醋栗、平齒花嘴；皆為既有品項、提供方式有填、第一單處理原本空白）→ 一律「店內自行下單」
   依據：同檔期已選過的草莓、藍莓、草莓醬（店內自購）都選店內自行下單；花嘴、壓模等器模具（出貨中心出貨）也都選店內自行下單。
   寫入 2026-12-04 15:09:47～48（updated_by＝Claude…），清單：資料交換/輸出/備份/採購檔期第一單處理_20261204/草莓季補第一單處理_16列.csv
   寫入時備份分頁 bk_first_20261204 沒寫成功（空分頁）；改前這 16 列的「第一單處理」都是空白，所以還原＝把它們清回空白：
   在編輯器執行 zzFirstFillRestore20261204（只清這 16 列裡值仍是「店內自行下單」的）。觸發用的臨時 API 動作已在 @160 拿掉。 */
var FF_REQS = ['R-20261117-1306', 'R-20261117-1334', 'R-20261117-1401', 'R-20261117-1428', 'R-20261117-1545', 'R-20261117-1707', 'R-20261118-1000'];
var FF_PAIRS = { 'R-20261117-1306': ['草莓果漿', '草莓', '平齒花嘴', '紅醋栗'], 'R-20261117-1334': ['藍莓', '草莓'], 'R-20261117-1401': ['草莓'],
  'R-20261117-1428': ['平齒花嘴', '藍莓', '草莓'], 'R-20261117-1545': ['草莓', '草莓果漿'], 'R-20261117-1707': ['草莓果漿', '草莓'], 'R-20261118-1000': ['草莓果漿', '草莓'] };
function zzFirstFillRestore20261204() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var t = load_('fact_recipe_req', true), n = 0;
    FF_REQS.forEach(function (rid) {
      var row = reqRow_(t, rid); if (!row) return;
      var j = JSON.parse(readPayload_(t, row._row) || '{}'), k = 0, want = FF_PAIRS[rid];
      [j.lines || [], j.semi_items_new || []].forEach(function (L) { L.forEach(function (l) {
        if (want.indexOf(str_(l.name).trim()) >= 0 && str_(l.first).trim() === '店內自行下單') { l.first = ''; k++; } }); });
      if (k) { optWritePayload_(t, row, j, 'Claude 還原 2026-12-04 第一單補選'); n += k; }
    });
    CacheService.getScriptCache().removeAll(['pub:newitems:v9']);
    Logger.log('已清回空白 ' + n + ' 列');
  } finally { lock.releaseLock(); }
}
