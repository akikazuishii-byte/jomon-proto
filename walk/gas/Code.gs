// 縄文の海を歩く：「あなたはどう思う？」のみんなの答えを集める
// スプレッドシートの「拡張機能 > Apps Script」に貼りつけて、ウェブアプリとして公開する
const SHEET = '答え';

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(['日時', '問い', '答え', '端末']); }
  return s;
}

function counts_(s, q) {
  const v = s.getDataRange().getValues(), c = {};
  for (let i = 1; i < v.length; i++) if (v[i][1] === q) c[v[i][2]] = (c[v[i][2]] || 0) + 1;
  return c;
}

function doGet(e) {
  const p = e.parameter || {}, q = String(p.q || '').slice(0, 60), s = sheet_();
  if (p.a === 'vote') {
    const c = Number(p.c), u = String(p.u || '').slice(0, 40);
    if (q && u && c >= 0 && c < 10) {
      const lock = LockService.getScriptLock();
      lock.waitLock(5000);
      try {
        const v = s.getDataRange().getValues();
        let row = -1;
        for (let i = 1; i < v.length; i++) if (v[i][1] === q && v[i][3] === u) { row = i + 1; break; }
        // 同じ端末が答えを変えたときは、前の答えを上書きする（1台1票）
        if (row > 0) s.getRange(row, 1, 1, 3).setValues([[new Date(), q, c]]);
        else s.appendRow([new Date(), q, c, u]);
      } finally { lock.releaseLock(); }
    }
  }
  return ContentService.createTextOutput(JSON.stringify({ok: true, counts: counts_(s, q)}))
    .setMimeType(ContentService.MimeType.JSON);
}
