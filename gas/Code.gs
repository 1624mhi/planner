// みおの時間割：保存とカレンダー読み込みの受け口。
// 「data」シートに1行1件で保存する: 種類 | id | 更新時刻(ms) | 中身の要約 | 中身(JSON)
// 合言葉は「プロジェクトの設定 → スクリプト プロパティ」に KEY という名前で入れる。

const SHEET = 'data';
const KINDS = ['settings', 'tasks', 'routines', 'checks'];

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || req.key !== key) throw new Error('合言葉が違います');
    const fn = { sync, events }[req.fn];
    if (!fn) throw new Error('知らない操作です: ' + req.fn);
    if (fn === sync) {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { out = { ok: true, result: fn.apply(null, req.args || []) }; } finally { lock.releaseLock(); }
    } else {
      out = { ok: true, result: fn.apply(null, req.args || []) };
    }
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 最初の1回、エディタでこれを実行すると、カレンダーとシートの許可画面が出る
function setup() {
  sheet_();
  CalendarApp.getAllCalendars();
}

// ---- 保存 ----
function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, 5).setValues([['kind', 'id', 'u', 'summary', 'json']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function read_() {
  const sh = sheet_();
  const doc = {}; KINDS.forEach(k => doc[k] = {});
  const n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, 5).getValues().forEach(([kind, id, u, , json]) => {
    if (doc[kind] && id !== '') { try { doc[kind][String(id)] = JSON.parse(json); } catch (e) {} }
  });
  return doc;
}
function summary_(kind, v) {
  if (v.deleted) return '（削除）';
  if (kind === 'tasks') return (v.done ? '✓ ' : '') + (v.title || '') + (v.date ? '（' + v.date + '）' : '');
  if (kind === 'routines') return (v.title || '') + '・' + (v.minutes || '') + '分';
  if (kind === 'checks') return v.done ? '✓' : '';
  return '';
}
function write_(doc) {
  const sh = sheet_();
  const rows = [];
  KINDS.forEach(kind => Object.keys(doc[kind]).sort().forEach(id => {
    const v = doc[kind][id];
    rows.push([kind, id, v.u || 0, summary_(kind, v), JSON.stringify(v)]);
  }));
  const n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, 5).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, 5).setNumberFormat('@').setValues(rows);
}
// 同じものは更新時刻(u)が新しいほうを残す
function merge_(into, from) {
  KINDS.forEach(kind => {
    const src = (from && from[kind]) || {};
    Object.keys(src).forEach(id => {
      const a = into[kind][id], b = src[id];
      if (!a || (b.u || 0) > (a.u || 0)) into[kind][id] = b;
    });
  });
  return into;
}

// ---- 操作 ----
// アプリ: 手元の中身を送って、まざったものを受けとる
function sync(doc) {
  const merged = merge_(read_(), doc);
  write_(merged);
  return merged;
}

// アプリ: その日の予定（表示しているカレンダー全部）
function events(startMs, endMs) {
  const s = new Date(startMs), e = new Date(endMs);
  const out = [];
  CalendarApp.getAllCalendars().forEach(cal => {
    if (cal.isHidden()) return;
    cal.getEvents(s, e).forEach(ev => {
      out.push({
        title: ev.getTitle(),
        allDay: ev.isAllDayEvent(),
        start: ev.getStartTime().getTime(),
        end: ev.getEndTime().getTime(),
        cal: cal.getName()
      });
    });
  });
  out.sort((a, b) => a.start - b.start);
  return out;
}
