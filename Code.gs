/** 熊本福岡行程網頁的資料存取。只會動到這一份試算表。
 * @OnlyCurrentDoc
 */
const TABS = { votes: '選擇', notes: '留言', tasks: '待辦' };

function doGet() {
  try {
    const data = {};
    Object.keys(TABS).forEach(function (c) {
      data[c] = {};
      rows_(c).forEach(function (r) {
        if (!r[0]) return;
        try { data[c][String(r[0])] = JSON.parse(r[5]); } catch (e) {}
      });
    });
    return out_({ ok: true, data: data });
  } catch (e) {
    return out_({ ok: false, error: String(e) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const q = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(TABS, q.c)) throw new Error('分頁不對');
    if (!/^[\w-]{1,60}$/.test(q.id)) throw new Error('編號不對');
    const sheet = sheet_(q.c), list = rows_(q.c);
    const at = list.findIndex(function (r) { return String(r[0]) === q.id; });
    if (q.v === null) {
      if (at >= 0) sheet.deleteRow(at + 2);
    } else {
      const json = JSON.stringify(q.v);
      if (typeof q.v !== 'object' || json.length > 3000) throw new Error('內容不對');
      if (at < 0 && list.length >= 900) throw new Error('資料太多');
      const l = q.label || {};
      const time = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm');
      // 前面加 ' 讓試算表當成文字，不會變成公式或日期
      const row = [q.id, l.title, l.name, l.text, time, json].map(function (x) {
        return "'" + String(x == null ? '' : x).slice(0, 3000);
      });
      sheet.getRange(at < 0 ? list.length + 2 : at + 2, 1, 1, 6).setValues([row]);
    }
    SpreadsheetApp.flush();
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function sheet_(c) {
  const s = SpreadsheetApp.getActive().getSheetByName(TABS[c]);
  if (!s) throw new Error('找不到分頁：' + TABS[c]);
  return s;
}
function rows_(c) {
  const s = sheet_(c), n = s.getLastRow() - 1;
  return n > 0 ? s.getRange(2, 1, n, 6).getValues() : [];
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
