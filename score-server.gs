// 化學式練習場：成績伺服器（貼到 Google 試算表的 Apps Script）
const SHEET = '成績';

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['時間', '排行榜', '暱稱', '答對', '題數', '毫秒']);
  }
  return sh;
}

function reply(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// 收成績
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const name = String(d.name || '').trim().slice(0, 12);
  const board = String(d.board || '').slice(0, 30);
  const ok = name && board &&
    Number.isInteger(d.score) && Number.isInteger(d.total) && Number.isInteger(d.ms) &&
    d.score >= 0 && d.total > 0 && d.total <= 200 && d.score <= d.total && d.ms > 0;
  if (!ok) return reply({ ok: false });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    // 前面加 ' 讓暱稱一律當文字，不會被當成公式
    getSheet().appendRow([new Date(), board, "'" + name, d.score, d.total, d.ms]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return reply({ ok: true });
}

// 讀排行榜：每個暱稱取最佳成績，回傳前 10 名
function doGet(e) {
  const board = e.parameter.board;
  const best = new Map();
  getSheet().getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[1] !== board) return;
    const me = { name: String(r[2]), score: r[3], total: r[4], ms: r[5] };
    const old = best.get(me.name);
    if (!old || me.score > old.score || (me.score === old.score && me.ms < old.ms)) best.set(me.name, me);
  });
  const list = Array.from(best.values())
    .sort(function (a, b) { return b.score - a.score || a.ms - b.ms; })
    .slice(0, 10);
  return reply({ ok: true, list: list });
}
