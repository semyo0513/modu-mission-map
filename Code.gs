/**
 * 모두의 작전지도 — 서버(Google Apps Script)
 * ⓒ 2026. 창순기획 Co. All rights reserved.
 *
 * [처음 한 번] 1) 구글 시트 > 확장 프로그램 > Apps Script에 이 파일을 붙여넣기
 *             2) 위쪽에서 setup 함수를 골라 실행 → 권한 허용
 *                시트가 자동으로 만들어지고, 실행 로그에 임시 비밀번호가 나옵니다.
 *             3) 배포 > 새 배포 > 웹 앱 > 실행: 나 / 액세스: 모든 사용자
 *             4) 나온 /exec 주소를 index.html의 GAS_URL에 넣기
 *
 * 화면(GitHub Pages)은 모든 요청을 doPost → dispatch_ 한 곳으로 보냅니다.
 */

/* ===== 1. 설정 ===== */
const SHEETS = {
  scenario: { name: '작전', head: ['참여코드', '제목', '장소', '공개', '미션수', '수정시각', '설정(JSON)'] },
  map: { name: '지도데이터', head: ['참여코드', '순번', '내용'] },
  record: { name: '플레이기록', head: ['기록ID', '시작시각', '참여코드', '작전', '별명', '상태', '점수', '완료미션', '전체미션', '지금미션', '일차', '처치', '인원', '문제', '오답', '시간(분)', '마지막전송'] },
  log: { name: '접속로그', head: ['시각', '동작', '참여코드', '내용'] },
};
const CHUNK = 45000;          // 셀 하나에 담는 글자 수(시트 한도 50,000)
const CACHE_SEC = 1800;       // 작전 데이터 캐시 시간
const TOKEN_SEC = 6 * 3600;   // 관리자 로그인 유지 시간
const MAX_BODY = 3000000;     // 요청 본문 최대 글자 수

/* ===== 2. 처음 설정 ===== */
/** 시트와 관리자 비밀번호를 만듭니다. 여러 번 실행해도 기존 데이터는 지워지지 않습니다. */
function setup() {
  Object.keys(SHEETS).forEach(function (k) { sheet_(k); });
  const p = PropertiesService.getScriptProperties();
  p.setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
  if (p.getProperty('ADMIN_HASH')) { console.log('이미 설정되어 있습니다. 비밀번호를 잊었다면 resetAdminPassword를 실행하세요.'); return; }
  resetAdminPassword();
}
/** 관리자 비밀번호를 새 임시 비밀번호로 바꿉니다. 실행 로그에서 확인하세요. */
function resetAdminPassword() {
  const pw = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  setPassword_(pw);
  console.log('임시 관리자 비밀번호: ' + pw + '  (로그인한 뒤 바꿔 주세요)');
}

/* ===== 3. 요청 창구 ===== */
function doGet() { return json_({ ok: true, data: '모두의 작전지도 서버가 켜져 있습니다.' }); }
function doPost(e) {
  try {
    const body = e && e.postData ? e.postData.contents : '';
    if (!body || body.length > MAX_BODY) throw new Error('요청이 비었거나 너무 큽니다.');
    const q = JSON.parse(body);
    return json_({ ok: true, data: dispatch_(String(q.action || ''), q.data || {}, String(q.token || '')) });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err), auth: !!err.auth });
  }
}
/** 공개 동작과 관리자 동작을 나누어 처리 */
function dispatch_(action, d, token) {
  const open = { list: list_, get: get_, begin: begin_, progress: progress_, ranking: ranking_, login: login_ };
  const admin = { aList: aList_, aGet: aGet_, aSave: aSave_, aDelete: aDelete_, aResults: aResults_, aPassword: aPassword_ };
  if (Object.prototype.hasOwnProperty.call(open, action)) return open[action](d);
  if (Object.prototype.hasOwnProperty.call(admin, action)) { requireAdmin_(token); return admin[action](d); }
  throw new Error('알 수 없는 요청입니다.');
}

/* ===== 4. 학생용 동작 ===== */
function list_() {
  return cached_('list', function () { return rows_('scenario').filter(function (r) { return r[3] === true; }).map(brief_); });
}
function get_(d) {
  const code = code_(d.code);
  return cached_('pub_' + code, function () {
    const c = load_(code);
    if (!c) throw new Error('참여 코드를 찾을 수 없습니다. 코드를 다시 확인해 주세요.');
    return toPublic_(c);
  });
}
/** 플레이 시작: 기록 줄 하나를 만들고 번호를 돌려줌 */
function begin_(d) {
  const code = code_(d.code), nick = text_(d.nick, 12) || '이름 없음', r = findRow_('scenario', 1, code);
  if (!r) throw new Error('참여 코드를 찾을 수 없습니다.');
  const id = Utilities.getUuid().slice(0, 13), now = new Date();
  lock_(function () {
    sheet_('record').appendRow([id, now, code, safe_(String(r.values[1])), safe_(nick), '진행 중', 0, 0, int_(d.total, 0, 200), '', 1, 0, 0, '', 0, 0, now]);
  });
  log_('시작', code, nick);
  return id;
}
/** 진행 상황 갱신: 미션을 끝낼 때, 아침이 될 때, 게임이 끝날 때 전송됨 */
function progress_(d) {
  const id = String(d.id || ''); if (!/^[0-9a-f-]{13}$/.test(id)) throw new Error('기록 번호가 올바르지 않습니다.');
  const STATES = ['진행 중', '완료', '시간 종료', '거점 함락', '인원 소진'], st = STATES.indexOf(d.state) >= 0 ? d.state : '진행 중';
  lock_(function () {
    const r = findRow_('record', 1, id); if (!r) throw new Error('기록을 찾을 수 없습니다.');
    sheet_('record').getRange(r.row, 6, 1, 12).setValues([[st, int_(d.score, 0, 1000000), int_(d.done, 0, 200), int_(d.total, 0, 200), safe_(text_(d.now, 60)), int_(d.day, 1, 999), int_(d.kill, 0, 100000), int_(d.pop, 0, 9999), /^\d+\/\d+$/.test(d.quiz) ? "'" + d.quiz : '', int_(d.wrong, 0, 9999), Math.min(9999, Math.max(0, Number(d.min) || 0)), new Date()]]);
  });
  if (st !== '진행 중') { CacheService.getScriptCache().remove('rank_' + sheet_('record').getRange(findRow_('record', 1, id).row, 3).getValue()); log_(st, '', id); }
  return true;
}
function ranking_(d) {
  const code = code_(d.code), key = 'rank_' + code, c = CacheService.getScriptCache(), hit = c.get(key);
  if (hit) return JSON.parse(hit);
  const out = rows_('record').filter(function (r) { return r[2] === code && r[5] !== '진행 중'; })
    .sort(function (a, b) { return b[6] - a[6]; }).slice(0, 10).map(function (r) { return { nick: String(r[4]), score: r[6], state: r[5] }; });
  c.put(key, JSON.stringify(out), 60);
  return out;
}

/* ===== 5. 관리자 동작 ===== */
function login_(d) {
  const c = CacheService.getScriptCache(), fail = Number(c.get('fail') || 0);
  if (fail >= 15) throw new Error('로그인 시도가 너무 많습니다. 10분 뒤에 다시 시도해 주세요.');
  if (!checkPassword_(String(d.pw || ''))) { c.put('fail', String(fail + 1), 600); Utilities.sleep(600); throw new Error('비밀번호가 맞지 않습니다.'); }
  c.remove('fail');
  const t = Utilities.getUuid() + Utilities.getUuid(); c.put('tk_' + sha_(t), '1', TOKEN_SEC); log_('관리자 로그인', '', '');
  return t;
}
function requireAdmin_(t) {
  if (t && CacheService.getScriptCache().get('tk_' + sha_(t))) return;
  const e = new Error('다시 로그인해 주세요.'); e.auth = true; throw e;
}
function aPassword_(d) {
  if (!checkPassword_(String(d.old || ''))) throw new Error('현재 비밀번호가 맞지 않습니다.');
  if (String(d.pw || '').length < 8) throw new Error('새 비밀번호는 8자 이상이어야 합니다.');
  setPassword_(String(d.pw)); log_('비밀번호 변경', '', ''); return true;
}
function aList_() { return rows_('scenario').map(brief_); }
function aGet_(d) { return load_(code_(d.code)); }
function aSave_(d) {
  const c = clean_(d.cfg || {}), map = c.map; delete c.map;
  return lock_(function () {
    const sh = sheet_('scenario'); let r = c.code ? findRow_('scenario', 1, c.code) : null;
    if (!r) { do { c.code = newCode_(); } while (findRow_('scenario', 1, c.code)); }
    const js = JSON.stringify(c); if (js.length > CHUNK) throw new Error('미션 글이 너무 깁니다. 안내 글을 줄여 주세요.');
    const row = [c.code, safe_(c.title), safe_(c.place), c.published, c.missions.length, new Date(), js];
    if (r) sh.getRange(r.row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
    // 지도는 길어서 여러 줄로 나눠 저장. 바뀌지 않았으면 다시 쓰지 않음
    const mj = JSON.stringify(map); if (mj !== readMap_(c.code)) { dropMap_(c.code); const parts = []; for (let i = 0; i < mj.length; i += CHUNK) parts.push([c.code, parts.length + 1, "'" + mj.slice(i, i + CHUNK)]); const ms = sheet_('map'); ms.getRange(ms.getLastRow() + 1, 1, parts.length, 3).setValues(parts); }
    uncache_(['list', 'pub_' + c.code]); log_('작전 저장', c.code, c.title); return c.code;
  });
}
function aDelete_(d) {
  const code = code_(d.code);
  return lock_(function () { const r = findRow_('scenario', 1, code); if (r) sheet_('scenario').deleteRow(r.row); dropMap_(code); uncache_(['list', 'pub_' + code]); log_('작전 삭제', code, ''); return true; });
}
function aResults_(d) {
  const code = code_(d.code), tz = Session.getScriptTimeZone();
  return rows_('record').filter(function (r) { return r[2] === code; }).reverse().slice(0, 500).map(function (r) {
    return { id: r[0], at: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'M/d HH:mm') : String(r[1]), nick: String(r[4]), state: r[5], score: r[6], done: r[7], total: r[8], now: r[9], day: r[10], kill: r[11], pop: r[12], quiz: String(r[13]), wrong: r[14], min: r[15] };
  });
}

/* ===== 6. 작전 데이터 ===== */
const RES_ = ['food', 'med', 'mat', 'ammo'], TYPES_ = ['collect', 'search', 'target', 'reach', 'quiz', 'build', 'pop', 'kill', 'survive'];
/** 화면에서 온 값을 허용한 항목과 범위로만 다시 조립 */
function clean_(c) {
  const m = c.map || {}; if (!Array.isArray(m.B) || !Array.isArray(m.W) || !Array.isArray(m.A)) throw new Error('지도 데이터가 없습니다.');
  const res = {}; RES_.forEach(function (r) { res[r] = int_((c.res || {})[r], 0, 9999); });
  return {
    code: c.code ? code_(c.code) : '', title: text_(c.title, 40) || '제목 없음', place: text_(c.place, 40), intro: text_(c.intro, 800), published: c.published === true, enemy: text_(c.enemy, 12) || '감염체',
    level: ['easy', 'normal', 'hard'].indexOf(c.level) >= 0 ? c.level : 'normal', order: c.order === 'all' ? 'all' : 'seq', dayLen: int_(c.dayLen, 60, 400), maxDay: int_(c.maxDay, 0, 30), pop: int_(c.pop, 8, 40), res: res, hq: text_(c.hq, 40), fill: c.fill !== false,
    missions: (Array.isArray(c.missions) ? c.missions : []).slice(0, 60).map(function (q) {
      const rw = {}; RES_.concat('pop').forEach(function (r) { const v = int_((q.rw || {})[r], 0, 999); if (v) rw[r] = v; });
      const o = { id: text_(q.id, 16).replace(/[^\w]/g, '') || Utilities.getUuid().slice(0, 8), type: TYPES_.indexOf(q.type) >= 0 ? q.type : 'collect', title: text_(q.title, 40), brief: text_(q.brief, 600), doneText: text_(q.doneText, 1000), n: int_(q.n, 1, 999), pts: int_(q.pts, 0, 1000), limit: int_(q.limit, 0, 30), rw: rw };
      if (q.res) o.res = RES_.indexOf(q.res) >= 0 ? q.res : 'food'; if (q.cat) o.cat = text_(q.cat, 5); if (q.fac) o.fac = text_(q.fac, 10); if (q.bid) o.bid = text_(q.bid, 40);
      if (typeof q.x === 'number' && typeof q.y === 'number') { o.x = int_(q.x, -2000, 2000); o.y = int_(q.y, -2000, 2000); }
      if (o.type === 'quiz') { o.q = text_(q.q, 600); o.hint = text_(q.hint, 200); o.choices = (q.choices || []).slice(0, 8).map(function (s) { return text_(s, 120); }); o.answers = (q.answers || []).slice(0, 12).map(function (s) { return text_(s, 120); }); }
      return o;
    }), map: m,
  };
}
function load_(code) {
  const r = findRow_('scenario', 1, code); if (!r) return null;
  const c = JSON.parse(r.values[6]); c.code = code; c.map = JSON.parse(readMap_(code) || 'null'); return c;
}
function readMap_(code) {
  return rows_('map').filter(function (r) { return r[0] === code; }).sort(function (a, b) { return a[1] - b[1]; }).map(function (r) { return r[2]; }).join('');
}
function dropMap_(code) {
  const sh = sheet_('map'), n = sh.getLastRow(); if (n < 2) return;
  const v = sh.getRange(2, 1, n - 1, 1).getValues(); for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === code) sh.deleteRow(i + 2);
}
function brief_(r) { return { code: r[0], title: r[1], place: r[2], published: r[3] === true, count: r[4], updated: String(r[5]) }; }
/** 학생에게는 정답 대신 해시만 보냄(index.html의 toPublic과 같은 규칙) */
function toPublic_(c) {
  c.missions.forEach(function (m) { if (m.type === 'quiz') { m.ansHash = (m.answers || []).map(function (a) { return hash_(m.id + '|' + String(a).toLowerCase().replace(/\s+/g, '')); }); delete m.answers; } });
  return c;
}
function hash_(str) {
  let h1 = 0xdeadbeef, h2 = 0x41c6ce57;
  for (let i = 0; i < str.length; i++) { const c = str.charCodeAt(i); h1 = Math.imul(h1 ^ c, 2654435761); h2 = Math.imul(h2 ^ c, 1597334677); }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
}
function newCode_() { const A = '23456789ABCDEFGHJKMNPQRSTUVWXYZ'; let s = A.charAt(8 + Math.floor(Math.random() * 23)); for (let i = 0; i < 4; i++) s += A.charAt(Math.floor(Math.random() * A.length)); return s; } // 첫 글자는 항상 영문(시트가 숫자로 바꾸지 않게)

/* ===== 7. 시트·캐시·보안 도구 ===== */
let ss_ = null;
function sheet_(k) {
  if (!ss_) { const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID'); ss_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet(); }
  const d = SHEETS[k]; let sh = ss_.getSheetByName(d.name);
  if (!sh) { sh = ss_.insertSheet(d.name); sh.getRange(1, 1, 1, d.head.length).setValues([d.head]).setFontWeight('bold').setBackground('#e4ede2'); sh.setFrozenRows(1); if (k === 'scenario') sh.getRange('A:A').setNumberFormat('@'); if (k === 'map') sh.getRange('A:A').setNumberFormat('@'); if (k === 'record') { sh.getRange('A:C').setNumberFormat('@'); sh.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm'); } }
  return sh;
}
function rows_(k) { const sh = sheet_(k), n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, SHEETS[k].head.length).getValues(); }
function findRow_(k, col, val) {
  const sh = sheet_(k), n = sh.getLastRow(); if (n < 2) return null;
  const f = sh.getRange(2, col, n - 1, 1).createTextFinder(String(val)).matchEntireCell(true).matchCase(true).findNext(); if (!f) return null;
  return { row: f.getRow(), values: sh.getRange(f.getRow(), 1, 1, SHEETS[k].head.length).getValues()[0] };
}
function lock_(fn) { const l = LockService.getScriptLock(); if (!l.tryLock(25000)) throw new Error('접속이 몰리고 있습니다. 잠시 뒤 다시 시도해 주세요.'); try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); } }
/** 큰 데이터도 담을 수 있게 압축하고 나누어 캐시 */
function cached_(key, fn) {
  const c = CacheService.getScriptCache(), n = Number(c.get(key + '_n') || 0);
  if (n) { const ks = []; for (let i = 0; i < n; i++) ks.push(key + '_' + i); const g = c.getAll(ks); if (ks.every(function (k) { return g[k]; })) return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(ks.map(function (k) { return g[k]; }).join('')), 'application/x-gzip')).getDataAsString('UTF-8')); }
  const v = fn(), z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(v), 'application/json')).getBytes()), put = {}; let i = 0;
  for (let p = 0; p < z.length; p += 90000) put[key + '_' + i++] = z.slice(p, p + 90000);
  put[key + '_n'] = String(i); try { c.putAll(put, CACHE_SEC); } catch (e) { /* 캐시는 없어도 동작 */ } return v;
}
function uncache_(keys) { CacheService.getScriptCache().removeAll(keys.map(function (k) { return k + '_n'; })); }
function sha_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function stretch_(pw, salt) { let h = salt + pw; for (let i = 0; i < 300; i++) h = sha_(salt + h); return h; }
function setPassword_(pw) { const salt = Utilities.getUuid(); PropertiesService.getScriptProperties().setProperties({ ADMIN_SALT: salt, ADMIN_HASH: stretch_(pw, salt) }); }
function checkPassword_(pw) { const p = PropertiesService.getScriptProperties(), h = p.getProperty('ADMIN_HASH'); if (!h) throw new Error('Apps Script에서 setup을 먼저 실행해 주세요.'); return stretch_(pw, p.getProperty('ADMIN_SALT')) === h; }
function code_(v) { const s = String(v || '').trim().toUpperCase(); if (!/^[A-Z0-9]{3,8}$/.test(s)) throw new Error('참여 코드가 올바르지 않습니다.'); return s; }
function text_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b-\u001f]/g, '').slice(0, n).replace(/^\s+|\s+$/g, ''); }
/** 시트에서 수식으로 실행되지 않게 처리 */
function safe_(s) { return /^[=+\-@']/.test(s) ? "'" + s : s; }
function int_(v, a, b) { const n = Math.round(Number(v)); return isNaN(n) ? a : Math.min(b, Math.max(a, n)); }
function log_(act, code, memo) { try { sheet_('log').appendRow([new Date(), act, code, safe_(String(memo || ''))]); } catch (e) { console.warn(e); } }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
