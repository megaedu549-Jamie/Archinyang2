/**
 * 건축사 3교시 스터디 체크리스트 — 서버 (Google Apps Script)
 *
 * 처음 한 번:
 *   1) 아래 MEMBERS 의 아이디를 원하는 대로 고칩니다 (선택).
 *   2) 위쪽 함수 선택에서 setup 을 고르고 [실행] → 권한 허용.
 *   3) 시트에 생긴 [초기비밀번호] 탭의 비밀번호를 각자에게 알려 준 뒤, 그 탭은 지웁니다.
 *   4) [배포] → [새 배포] → 유형: 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → 나온 URL 을 index.html 의 API_URL 에 넣습니다.
 *
 * 코드를 고친 뒤에는 [배포] → [배포 관리] → 연필 → 버전: 새 버전 → 배포 를 해야 반영됩니다.
 */

const EXAM_DATE = '2027-03-05';
const TOKEN_DAYS = 60;            // 로그인 유지 기간(일)

// setup() 때 한 번만 사용됩니다. 이후 사람 추가/수정은 [users] 시트에서 해도 됩니다.
const MEMBERS = [
  { id: 'seojeong', name: '윤서정', role: 'member' },
  { id: 'jaeseong', name: '유재성', role: 'member' },
  { id: 'jin',      name: '김진',   role: 'member' },
  { id: 'seoyoung', name: '이서영', role: 'member' },
  { id: 'sanghyeok', name: '상혁',   role: 'member' },
  { id: 'admin',    name: '관리자', role: 'admin'  },
];

// [날짜, 회차, 단계(1=1회독, 2=2회독, 3=마무리), 메모]
const SCHEDULE = [
  ['2026-11-17', '26년 2회', 1], ['2026-11-20', '26년 1회', 1], ['2026-11-24', '25년 2회', 1], ['2026-11-27', '25년 1회', 1],
  ['2026-12-01', '24년 2회', 1], ['2026-12-04', '24년 1회', 1], ['2026-12-08', '23년 2회', 1], ['2026-12-11', '23년 1회', 1],
  ['2026-12-15', '22년 2회', 1], ['2026-12-18', '22년 1회', 1], ['2026-12-22', '21년 2회', 1], ['2026-12-25', '21년 1회', 1],
  ['2026-12-29', '20년 2회', 1], ['2027-01-01', '20년 1회', 1], ['2027-01-05', '19년', 1],
  ['2027-01-08', '22년 1회', 2], ['2027-01-12', '22년 2회', 2], ['2027-01-15', '23년 1회', 2], ['2027-01-19', '23년 2회', 2],
  ['2027-01-22', '24년 1회', 2], ['2027-01-26', '24년 2회', 2], ['2027-01-29', '25년 1회', 2], ['2027-02-02', '25년 2회', 2],
  ['2027-02-05', '26년 1회', 2], ['2027-02-09', '26년 2회', 2],
  ['2027-02-12', '24년 1회', 3], ['2027-02-16', '24년 2회', 3], ['2027-02-19', '25년 1회', 3], ['2027-02-23', '25년 2회', 3],
  ['2027-02-26', '26년 1회', 3], ['2027-03-02', '26년 2회', 3],
];

const S_USERS = 'users', S_SCHEDULE = 'schedule', S_PROGRESS = 'progress', S_INIT = '초기비밀번호';

/* ------------------------------------------------------------------ 최초 설정 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('구글 시트의 [확장 프로그램 → Apps Script]에서 만든 스크립트에서 실행해 주세요.');
  const props = PropertiesService.getScriptProperties();
  const existing = ss.getSheetByName(S_USERS);
  if (existing && existing.getLastRow() > 1) {
    throw new Error('이미 설정되어 있어요. 처음부터 다시 하려면 users / schedule / progress 시트를 지운 뒤 실행하세요.');
  }
  props.setProperty('SHEET_ID', ss.getId());
  props.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  props.setProperty('EXAM', EXAM_DATE);

  const users = existing || ss.insertSheet(S_USERS);
  users.clear();
  users.getRange('A:E').setNumberFormat('@');
  users.appendRow(['id', 'name', 'role', 'salt', 'hash']);
  const init = ss.getSheetByName(S_INIT) || ss.insertSheet(S_INIT);
  init.clear();
  init.getRange('A:C').setNumberFormat('@');
  init.appendRow(['이름', '아이디', '초기 비밀번호 (전달 후 이 탭은 삭제하세요)']);
  MEMBERS.forEach(m => {
    const pw = randomPw_();
    const salt = Utilities.getUuid();
    users.appendRow([m.id, m.name, m.role, salt, hashPw_(pw, salt)]);
    init.appendRow([m.name, m.id, pw]);
  });

  const sch = ss.getSheetByName(S_SCHEDULE) || ss.insertSheet(S_SCHEDULE);
  sch.clear();
  sch.getRange('A:E').setNumberFormat('@');
  sch.appendRow(['id', 'date', 'title', 'phase(1=1회독,2=2회독,3=마무리)', 'note']);
  SCHEDULE.forEach((s, i) => sch.appendRow(['q' + String(i + 1).padStart(2, '0'), s[0], s[1], String(s[2]), s[3] || '']));

  const pr = ss.getSheetByName(S_PROGRESS) || ss.insertSheet(S_PROGRESS);
  pr.clear();
  pr.getRange('A:E').setNumberFormat('@');
  pr.appendRow(['user', 'item', 'doneDate', 'updatedAt', 'by']);

  const blank = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  Logger.log('설정 완료! [초기비밀번호] 탭에서 비밀번호를 확인하세요.');
}

/* ------------------------------------------------------------------ 웹 요청 */
function doGet() {
  return out_({ ok: true, message: '건축사 스터디 체크 서버가 동작 중입니다.' });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return out_({ ok: false, error: '잘못된 요청입니다.' });
  }
  const h = HANDLERS[req.action];
  if (!h) return out_({ ok: false, error: '알 수 없는 요청입니다.' });
  try {
    return out_(h(req));
  } catch (err) {
    return out_({ ok: false, error: err.message || String(err), code: err.code || '' });
  }
}

const HANDLERS = {
  login(req) {
    const raw = String(req.id || '').trim();
    const key = 'fail_' + raw.toLowerCase();
    const cache = CacheService.getScriptCache();
    const fails = Number(cache.get(key) || 0);
    if (fails >= 5) fail_('비밀번호를 여러 번 틀렸어요. 10분 뒤에 다시 시도해 주세요.');
    const u = users_().find(x => x.id.toLowerCase() === raw.toLowerCase() || x.name === raw);
    if (!u || hashPw_(String(req.pw || ''), u.salt) !== u.hash) {
      cache.put(key, String(fails + 1), 600);
      fail_('아이디 또는 비밀번호가 맞지 않아요.');
    }
    cache.remove(key);
    return { ok: true, token: makeToken_(u), me: pub_(u) };
  },

  data(req) {
    return payload_(auth_(req));
  },

  toggle(req) {
    const me = auth_(req);
    const target = String(req.user || '');
    if (me.role !== 'admin' && me.id !== target) fail_('본인 체크리스트만 수정할 수 있어요.');
    if (!users_().some(x => x.id === target && x.role !== 'admin')) fail_('없는 사용자입니다.');
    const item = String(req.item || '');
    if (!schedule_().some(s => s.id === item)) fail_('없는 일정입니다. 새로고침해 주세요.');
    const date = /^\d{4}-\d{2}-\d{2}$/.test(String(req.date || '')) ? String(req.date) : today_();
    withLock_(() => {
      const s = sheet_(S_PROGRESS);
      const v = s.getDataRange().getValues();
      for (let r = v.length - 1; r >= 1; r--) {
        if (String(v[r][0]) === target && String(v[r][1]) === item) s.deleteRow(r + 1);
      }
      if (req.done) s.appendRow([target, item, date, nowStr_(), me.id]);
    });
    return payload_(me);
  },

  changePassword(req) {
    const me = auth_(req);
    if (hashPw_(String(req.oldPw || ''), me.salt) !== me.hash) fail_('현재 비밀번호가 맞지 않아요.');
    const u = setPassword_(me.id, String(req.newPw || ''));
    return { ok: true, token: makeToken_(u), me: pub_(u) };
  },

  resetPassword(req) {
    const me = auth_(req);
    if (me.role !== 'admin') fail_('관리자만 할 수 있어요.');
    setPassword_(String(req.user || ''), String(req.newPw || ''));
    return { ok: true };
  },

  saveItem(req) {
    const me = auth_(req);
    if (me.role !== 'admin') fail_('관리자만 일정을 수정할 수 있어요.');
    const it = req.item || {};
    const d = String(it.d || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) fail_('날짜 형식이 올바르지 않아요.');
    const t = String(it.t || '').trim();
    if (!t) fail_('회차 이름을 입력해 주세요.');
    const p = [1, 2, 3].indexOf(Number(it.p)) >= 0 ? String(Number(it.p)) : '1';
    const n = String(it.n || '').trim();
    withLock_(() => {
      const s = sheet_(S_SCHEDULE);
      const v = s.getDataRange().getValues();
      let row = -1;
      if (it.id) for (let r = 1; r < v.length; r++) if (String(v[r][0]) === String(it.id)) row = r + 1;
      if (row > 0) s.getRange(row, 2, 1, 4).setValues([[d, t, p, n]]);
      else s.appendRow(['q' + Date.now().toString(36), d, t, p, n]);
    });
    return payload_(me);
  },

  deleteItem(req) {
    const me = auth_(req);
    if (me.role !== 'admin') fail_('관리자만 일정을 삭제할 수 있어요.');
    const id = String(req.id || '');
    withLock_(() => {
      [[S_SCHEDULE, 0], [S_PROGRESS, 1]].forEach(([name, col]) => {
        const s = sheet_(name);
        const v = s.getDataRange().getValues();
        for (let r = v.length - 1; r >= 1; r--) if (String(v[r][col]) === id) s.deleteRow(r + 1);
      });
    });
    return payload_(me);
  },
};

/* ------------------------------------------------------------------ 데이터 */
let SS_ = null;
function ss_() {
  if (SS_) return SS_;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) fail_('아직 setup 을 실행하지 않았어요.');
  return (SS_ = SpreadsheetApp.openById(id));
}
function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) fail_('[' + name + '] 시트가 없어요. setup 을 확인해 주세요.');
  return s;
}
function rows_(name) { return sheet_(name).getDataRange().getValues().slice(1); }
function dstr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}
function users_() {
  return rows_(S_USERS).filter(r => String(r[0]).trim()).map(r => ({
    id: String(r[0]).trim(), name: String(r[1]).trim(), role: String(r[2] || 'member').trim(),
    salt: String(r[3]), hash: String(r[4]),
  }));
}
function schedule_() {
  return rows_(S_SCHEDULE).filter(r => String(r[0]).trim()).map(r => ({
    id: String(r[0]).trim(), d: dstr_(r[1]), t: String(r[2]), p: Number(r[3]) || 1, n: String(r[4] || ''),
  })).sort((a, b) => (a.d < b.d ? -1 : a.d > b.d ? 1 : 0));
}
function progress_() {
  const p = {};
  rows_(S_PROGRESS).forEach(r => {
    if (!String(r[0]).trim()) return;
    const u = String(r[0]).trim();
    (p[u] = p[u] || {})[String(r[1]).trim()] = dstr_(r[2]);
  });
  return p;
}
function payload_(me) {
  return {
    ok: true, me: pub_(me), exam: PropertiesService.getScriptProperties().getProperty('EXAM') || EXAM_DATE,
    users: users_().map(pub_), schedule: schedule_(), progress: progress_(), today: today_(),
  };
}
function pub_(u) { return { id: u.id, name: u.name, role: u.role }; }

/* ------------------------------------------------------------------ 인증 */
function hashPw_(pw, salt) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join('');
}
function randomPw_() {
  return String(Math.floor(100000 + Math.random() * 900000));
}
function secret_() {
  const s = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!s) fail_('아직 setup 을 실행하지 않았어요.');
  return s;
}
function sign_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret_()));
}
function makeToken_(u) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify({ id: u.id, h: u.hash.slice(0, 12), exp: Date.now() + TOKEN_DAYS * 864e5 }), Utilities.Charset.UTF_8);
  return body + '.' + sign_(body);
}
function auth_(req) {
  const t = String(req.token || '');
  const i = t.indexOf('.');
  if (i < 0) fail_('로그인이 필요해요.', 'AUTH');
  const body = t.slice(0, i), sig = t.slice(i + 1);
  if (sign_(body) !== sig) fail_('다시 로그인해 주세요.', 'AUTH');
  let p;
  try { p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString('UTF-8')); }
  catch (e) { fail_('다시 로그인해 주세요.', 'AUTH'); }
  if (!p.exp || p.exp < Date.now()) fail_('로그인 기간이 끝났어요. 다시 로그인해 주세요.', 'AUTH');
  const u = users_().find(x => x.id === p.id);
  if (!u || u.hash.slice(0, 12) !== p.h) fail_('비밀번호가 바뀌었어요. 다시 로그인해 주세요.', 'AUTH');
  return u;
}
function setPassword_(id, pw) {
  if (pw.length < 4) fail_('비밀번호는 4자 이상으로 정해 주세요.');
  let out = null;
  withLock_(() => {
    const s = sheet_(S_USERS);
    const v = s.getDataRange().getValues();
    for (let r = 1; r < v.length; r++) {
      if (String(v[r][0]).trim() === id) {
        const salt = Utilities.getUuid(), hash = hashPw_(pw, salt);
        s.getRange(r + 1, 4, 1, 2).setValues([[salt, hash]]);
        out = { id, name: String(v[r][1]), role: String(v[r][2] || 'member'), salt, hash };
      }
    }
  });
  if (!out) fail_('없는 사용자입니다.');
  return out;
}

/* ------------------------------------------------------------------ 공통 */
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { fn(); } finally { lock.releaseLock(); }
}
function today_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'); }
function nowStr_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }
function fail_(msg, code) { const e = new Error(msg); e.code = code || ''; throw e; }
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
