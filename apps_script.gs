// 방문맞춤운동 평가 웹앱 → 구글 시트 저장 + 관리 화면 로그인용 Apps Script
// 식별정보를 다른 스프레드시트에 따로 두려면 아래에 그 스프레드시트 ID를 넣으세요. 비워 두면 같은 파일의 「식별정보」 탭에 저장됩니다.
const ID_SPREADSHEET_ID = '';

const TABS = { pre: '사전평가', ses: '회기기록', post: '사후평가' };
const LOGIN_ROLES = ['총괄관리자', '발주기관', '연구원', '기관관리자'];
const EVAL_ROLES = ['총괄관리자', '기관관리자', '제공인력'];
const ACC_HEAD = ['아이디', '이름', '역할', '소속', '초기비밀번호', '비밀번호해시', '솔트', '상태', '최근로그인'];
const SESSION_SEC = 6 * 60 * 60;

// 처음 한 번 편집기에서 실행: 「계정」 탭을 만들고 계정 5개를 비밀번호 1234로 만듭니다.
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = sheet_(ss, '계정');
  sh.clear();
  sh.getRange(1, 1, 1, ACC_HEAD.length).setValues([ACC_HEAD]);
  sh.setFrozenRows(1);
  const rows = [
    ['admin', '김현중', '총괄관리자', '연구책임'],
    ['gsso', '사회서비스원 담당', '발주기관', '광주사회서비스원'],
    ['res', '연구원 1', '연구원', 'NMS Lab'],
    ['gs01', 'A복지관 팀장', '기관관리자', 'GS01'],
    ['bk01', 'B센터 팀장', '기관관리자', 'BK01']
  ].map(r => { const salt = 's-' + r[0]; return r.concat(['', hash_(salt, '1234'), salt, '사용', '']); });
  sh.getRange(2, 1, rows.length, ACC_HEAD.length).setValues(rows);
  Logger.log('계정 ' + rows.length + '개를 만들었습니다. 비밀번호는 모두 1234입니다.');
}

// 선택: 평가를 직접 하는 제공인력 계정을 추가합니다(비밀번호 1234). 이미 있는 아이디는 건드리지 않습니다.
function addStaff() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('계정');
  [['gs01a', 'A복지관 제공인력', '제공인력', 'GS01'], ['bk01a', 'B센터 제공인력', '제공인력', 'BK01']].forEach(r => {
    if (findAcc_(r[0])) return;
    const salt = 's-' + r[0];
    sh.appendRow(r.concat(['', hash_(salt, '1234'), salt, '사용', '']));
  });
}

function doGet() {
  return out_({ ok: true, msg: '연결됨', ver: 2 });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: '잘못된 요청' }); }
  try {
    if (d.action === 'login') return out_(login_(d));
    if (d.action === 'whoami') { const s = session_(d.token); return out_(s ? Object.assign({ ok: true }, s) : { ok: false, error: '로그인이 만료되었습니다.' }); }
    if (d.action === 'logout') { if (d.token) CacheService.getScriptCache().remove('s_' + d.token); return out_({ ok: true }); }
    if (d.action === 'changepw') return out_(changePw_(d));
    if (d.action === 'people') return out_(people_(d));
    if (d.action === 'pre') return out_(pre_(d));
    return out_(save_(d));
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

/* ---------- 평가 앱: 로그인한 기관의 대상자만 ---------- */
function evalUser_(d) {
  const s = session_(d.token);
  if (!s) return { err: { ok: false, code: 'login', error: '로그인이 필요합니다.' } };
  if (EVAL_ROLES.indexOf(s.role) < 0) return { err: { ok: false, error: '평가 기록을 다룰 권한이 없는 계정입니다.' } };
  return { s: s };
}

function inOrg_(s, id) {
  return s.role === '총괄관리자' || String(id).indexOf(s.org + '-') === 0;
}

function rows_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues(), h = v[0];
  return v.slice(1).map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i]); return o; });
}

function idBook_() {
  return ID_SPREADSHEET_ID ? SpreadsheetApp.openById(ID_SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function ymd_(v) {
  return v instanceof Date ? Utilities.formatDate(v, idBook_().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(v || '');
}

function people_(d) {
  const u = evalUser_(d);
  if (u.err) return u.err;
  const ss = SpreadsheetApp.getActiveSpreadsheet(), m = {}, n = {}, post = {}, idn = {};
  rows_(ss, TABS.ses).forEach(r => { const k = String(r['등록번호']); n[k] = Math.max(n[k] || 0, +r['sn'] || 0); });
  rows_(ss, TABS.post).forEach(r => post[String(r['등록번호'])] = 1);
  rows_(idBook_(), '식별정보').forEach(r => idn[String(r['등록번호'])] = r);
  rows_(ss, TABS.pre).forEach(r => {
    const k = String(r['등록번호']);
    if (!k || !inOrg_(u.s, k)) return;
    const p = idn[k] || {};
    m[k] = { id: k, nm: String(p['이름'] || '이름 없음'), birth: ymd_(p['생년월일']), sex: String(r['reg.sex'] || ''), stage: r['생활공간 단계'] || '', ses: n[k] || 0, post: post[k] || 0, ready: r['원자료'] ? 1 : 0 };
  });
  log_(u.s.id, '대상자 목록 조회');
  return { ok: true, people: Object.keys(m).map(k => m[k]).reverse() };
}

function pre_(d) {
  const u = evalUser_(d);
  if (u.err) return u.err;
  const id = String(d.id || '');
  if (!inOrg_(u.s, id)) return { ok: false, error: '담당 기관의 대상자가 아닙니다.' };
  const r = rows_(SpreadsheetApp.getActiveSpreadsheet(), TABS.pre).filter(x => String(x['등록번호']) === id).pop();
  if (!r) return { ok: false, error: '사전평가 기록이 없습니다.' };
  if (!r['원자료']) return { ok: false, error: '예전 방식으로 저장된 기록이라 불러올 수 없습니다.' };
  const p = rows_(idBook_(), '식별정보').filter(x => String(x['등록번호']) === id).pop() || {};
  const pre = JSON.parse(r['원자료']);
  pre.reg = Object.assign({}, pre.reg, { id: id, nm: String(p['이름'] || ''), birth: ymd_(p['생년월일']) });
  log_(u.s.id, '사전평가 조회 ' + id);
  return { ok: true, pre: pre };
}

/* ---------- 평가 기록 저장 ---------- */
function save_(d) {
  const u = evalUser_(d);
  if (u.err) return u.err;
  if (d.id && !inOrg_(u.s, d.id)) return { ok: false, error: '담당 기관의 대상자가 아닙니다.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const tab = TABS[d.mode];
    if (!tab) throw new Error('알 수 없는 구분: ' + d.mode);
    if (!d.id) throw new Error('등록번호 없음');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (d.mode !== 'pre' && !rows_(ss, TABS.pre).some(r => String(r['등록번호']) === String(d.id))) throw new Error('사전평가 기록이 없는 대상자입니다.');
    const saved = [];
    const row = Object.assign({ '저장시각': d.ts, '등록번호': d.id }, { '평가자': u.s.id }, d.stage ? { '생활공간 단계': d.stage } : {}, d.row, { '화면별 소요시간(초)': d.times });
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
    return { ok: true, saved: saved };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 로그인 ---------- */
function login_(d) {
  const id = String(d.id || '').trim(), pw = String(d.pw || '');
  const cache = CacheService.getScriptCache();
  const fk = 'f_' + id;
  const fails = +(cache.get(fk) || 0);
  if (fails >= 5) { log_(id, '로그인 차단(5회 실패)'); return { ok: false, error: '비밀번호를 5회 틀려 10분간 로그인할 수 없습니다.' }; }
  const acc = findAcc_(id);
  const bad = () => { cache.put(fk, String(fails + 1), 600); log_(id, '로그인 실패'); return { ok: false, error: '아이디 또는 비밀번호가 맞지 않습니다.' }; };
  if (!acc || acc.v['상태'] !== '사용' || (d.app === 'eval' ? EVAL_ROLES : LOGIN_ROLES).indexOf(acc.v['역할']) < 0) return bad();
  let mustChange = false;
  if (acc.v['초기비밀번호']) {
    if (pw !== String(acc.v['초기비밀번호'])) return bad();
    mustChange = true;
  } else {
    if (!acc.v['비밀번호해시'] || hash_(acc.v['솔트'], pw) !== acc.v['비밀번호해시']) return bad();
  }
  cache.remove(fk);
  setAcc_(acc, { '최근로그인': new Date() });
  const s = { id: id, nm: acc.v['이름'], role: acc.v['역할'], org: acc.v['소속'], mustChange: mustChange };
  const token = Utilities.getUuid();
  cache.put('s_' + token, JSON.stringify(s), SESSION_SEC);
  log_(id, '로그인');
  return Object.assign({ ok: true, token: token }, s);
}

function changePw_(d) {
  const s = session_(d.token);
  if (!s) return { ok: false, error: '로그인이 만료되었습니다.' };
  const pw = String(d.pw || '');
  if (pw.length < 4) return { ok: false, error: '비밀번호는 4자 이상으로 정하세요.' };
  const acc = findAcc_(s.id);
  const salt = Utilities.getUuid();
  setAcc_(acc, { '초기비밀번호': '', '솔트': salt, '비밀번호해시': hash_(salt, pw) });
  s.mustChange = false;
  CacheService.getScriptCache().put('s_' + d.token, JSON.stringify(s), SESSION_SEC);
  log_(s.id, '비밀번호 변경');
  return Object.assign({ ok: true }, s);
}

function session_(token) {
  if (!token) return null;
  const v = CacheService.getScriptCache().get('s_' + token);
  return v ? JSON.parse(v) : null;
}

function findAcc_(id) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('계정');
  if (!sh || sh.getLastRow() < 2) return null;
  const vals = sh.getDataRange().getValues();
  const h = vals[0];
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][h.indexOf('아이디')]) === id) {
      const v = {}; h.forEach((k, i) => v[k] = vals[r][i]);
      return { sh: sh, row: r + 1, h: h, v: v };
    }
  }
  return null;
}

function setAcc_(acc, obj) {
  Object.keys(obj).forEach(k => {
    const c = acc.h.indexOf(k) + 1;
    if (c > 0) acc.sh.getRange(acc.row, c).setValue(obj[k]);
  });
}

function hash_(salt, pw) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}

function tempPw_() {
  const c = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 10; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}

function log_(id, what) {
  append_(SpreadsheetApp.getActiveSpreadsheet(), '접근기록', { '시각': new Date(), '아이디': id, '내용': what });
}

/* ---------- 시트 공통 ---------- */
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

// 입력값이 수식으로 실행되지 않게 막습니다.
function cell_(v) {
  if (v === undefined || v === null) return '';
  return typeof v === 'string' && /^[=+@]/.test(v) ? "'" + v : v;
}

function append_(ss, name, obj) {
  const sh = sheet_(ss, name);
  const h = headers_(sh, Object.keys(obj));
  sh.appendRow(h.map(k => cell_(obj[k])));
}

function upsert_(ss, name, keyCol, obj) {
  const sh = sheet_(ss, name);
  const h = headers_(sh, Object.keys(obj));
  const vals = h.map(k => cell_(obj[k]));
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
