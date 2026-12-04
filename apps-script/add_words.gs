/**
 * Lexicon API：讓公開網站（READ_TOKEN）也能「只新增英文單字」到 單字詞庫。
 * 安裝方式：在「Lexicon API」專案的 doPost 裡，`if (isReader) {` 的第一行加上：
 *
 *     if (req.action === 'add_words') return out(addWords(req.words));
 *
 * ADMIN_TOKEN 若也要用，在 switch 裡加：case 'add_words': return out(addWords(req.words));
 * 然後把本檔的 addWords 函式貼到同一個專案，儲存後「部署 → 管理部署作業 → 編輯 → 新版本」（網址不變）。
 *
 * 限制：一次最多 15 個；只接受英文單字或片語；已存在的字略過；
 * 只寫 A（單字）、K（學習中）、L（0）、M（日期），其餘由「權威辭典補齊引擎」補上。
 * 不能修改或刪除任何既有資料。
 */
function addWords(words) {
  const ok = /^[A-Za-z][A-Za-z\s'\-.]{0,59}$/;
  const list = [];
  const seen = {};
  (Array.isArray(words) ? words : []).slice(0, 15).forEach(function (w) {
    w = String(w || '').trim().replace(/\s+/g, ' ');
    const key = w.toLowerCase();
    if (ok.test(w) && !seen[key]) { seen[key] = 1; list.push(w); }
  });
  if (!list.length) return { ok: false, code: 'bad_input', message: '沒有有效的英文單字' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('單字詞庫');
    const last = sh.getLastRow();
    const existing = {};
    if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) {
      existing[String(r[0]).trim().toLowerCase()] = 1;
    });
    const added = [], skipped = [];
    list.forEach(function (w) { (existing[w.toLowerCase()] ? skipped : added).push(w); });
    if (!added.length) return { ok: true, payload: { added: [], skipped: skipped } };

    const today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
    const rows = added.map(function (w) {
      const r = new Array(28).fill('');
      r[0] = w; r[10] = '學習中'; r[11] = 0; r[12] = today;
      return r;
    });
    const start = last + 1;
    sh.getRange(start, 1, rows.length, 28).setValues(rows);
    return { ok: true, payload: { added: added, skipped: skipped, startRow: start } };
  } finally {
    lock.releaseLock();
  }
}
