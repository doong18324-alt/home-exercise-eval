// 방문맞춤운동 평가 웹앱 → 구글 시트 저장용 Apps Script
// 식별정보를 다른 스프레드시트에 따로 두려면 아래에 그 스프레드시트 ID를 넣으세요. 비워 두면 같은 파일의 「식별정보」 탭에 저장됩니다.
const ID_SPREADSHEET_ID = '';

const TABS = { pre: '사전평가', ses: '회기기록', post: '사후평가' };

function doGet() {
  return out_({ ok: true, msg: '연결됨' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const tab = TABS[d.mode];
    if (!tab) throw new Error('알 수 없는 구분: ' + d.mode);
    if (!d.id) throw new Error('등록번호 없음');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const saved = [];

    const row = Object.assign({ '저장시각': d.ts, '등록번호': d.id }, d.stage ? { '생활공간 단계': d.stage } : {}, d.row, { '화면별 소요시간(초)': d.times });
    append_(ss, tab, row); saved.push(tab);

    if (d.ident) {
      const idss = ID_SPREADSHEET_ID ? SpreadsheetApp.openById(ID_SPREADSHEET_ID) : ss;
      upsert_(idss, '식별정보', '등록번호', Object.assign({ '저장시각': d.ts }, d.ident));
      saved.push('식별정보');
    }
    if (d.result) {
      append_(ss, '결과', Object.assign({ '저장시각': d.ts }, d.result));
      saved.push('결과');
    }
    return out_({ ok: true, saved: saved });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function sheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function headers_(sh, keys) {
  let h = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  const add = keys.filter(k => h.indexOf(k) < 0);
  if (add.length) {
    sh.getRange(1, h.length + 1, 1, add.length).setValues([add]);
    sh.setFrozenRows(1);
    h = h.concat(add);
  }
  return h;
}

function append_(ss, name, obj) {
  const sh = sheet_(ss, name);
  const h = headers_(sh, Object.keys(obj));
  sh.appendRow(h.map(k => (k in obj && obj[k] !== undefined && obj[k] !== null) ? obj[k] : ''));
}

function upsert_(ss, name, keyCol, obj) {
  const sh = sheet_(ss, name);
  const h = headers_(sh, Object.keys(obj));
  const vals = h.map(k => (k in obj && obj[k] !== undefined && obj[k] !== null) ? obj[k] : '');
  const c = h.indexOf(keyCol) + 1;
  const n = sh.getLastRow();
  if (n > 1) {
    const ids = sh.getRange(2, c, n - 1, 1).getValues().map(r => String(r[0]));
    const r = ids.indexOf(String(obj[keyCol]));
    if (r >= 0) { sh.getRange(r + 2, 1, 1, vals.length).setValues([vals]); return; }
  }
  sh.appendRow(vals);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
