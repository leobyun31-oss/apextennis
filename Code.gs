/**
 * APEX 테니스 클럽 앱 (Google Apps Script)
 * 데이터는 이 스크립트가 붙어 있는 구글 시트의 회원, 경기, 설정, 참석, 정모 탭에 저장됩니다.
 * 계좌, 전화번호, 비밀번호, 회원 정보는 이 파일이 아니라 시트에만 적습니다.
 * @OnlyCurrentDoc
 */
const TABS = {
  members: { name: '회원', head: ['이름', '상태', '등록일시', '비밀번호(암호화)'] },
  matches: { name: '경기', head: ['ID', '날짜', 'A팀 1', 'A팀 2', 'A점수', 'B점수', 'B팀 1', 'B팀 2', '입력일시', '삭제일시'] },
  config: { name: '설정', head: ['항목', '값', '설명'] },
  votes: { name: '참석', head: ['날짜', '이름', '참석', '투표일시', '마감 후'] },
  meets: { name: '정모', head: ['날짜', '상태', '추가 코트', '변경일시', '게스트'] },
};
const KEY = { pin: '비밀번호', min: '최소 경기 수', account: '계좌', ask: '문의', code: '입장 코드' };
const REST = '쉬는 중';
const GUEST = '게스트'; // 명단에 없는 참가자. 한 경기에 세 분까지 들어갈 수 있습니다.
const STAY = 2 * 60 * 60 * 1000; // 로그인이 유효한 시간 (2시간)
const NAME_RULE = /^[가-힣A-Za-z0-9][가-힣A-Za-z0-9 ().]{0,19}$/;

// 매주 정모. day는 월요일부터 센 날짜이고, 전날 오후 6시(CLOSE)에 투표를 마감합니다.
const PLAN = [{ day: 2, start: 19, end: 22, court: 10 }, { day: 5, start: 11, end: 14, court: 2 }];
const OPENS = 9, CLOSE = 18; // 그 주 일정이 올라오는 월요일 시각, 전날 마감 시각
const HOUR = 60 * 60 * 1000, DAY = 24 * HOUR;

/** 처음 한 번 실행합니다. 다시 실행해도 이미 있는 내용은 지우지 않습니다. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Asia/Seoul');
  Object.keys(TABS).forEach(k => {
    const t = TABS[k];
    if (ss.getSheetByName(t.name)) return;
    const sh = ss.insertSheet(t.name);
    sh.getRange(1, 1, sh.getMaxRows(), t.head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, t.head.length).setValues([t.head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const have = readConfig_();
  [
    [KEY.pin, String(100000 + Math.floor(Math.random() * 900000)), '관리자 비밀번호. 경기 삭제와 명단 수정에 씁니다. 바꾸려면 값을 고치세요.'],
    [KEY.min, '5', '순위에 오르는 최소 경기 수'],
    [KEY.account, '', '클럽 안내의 회비 계좌. 로그인한 모두에게 보입니다.'],
    [KEY.ask, '', '클럽 안내의 문의처. 로그인한 모두에게 보입니다.'],
    [KEY.code, String(1000 + Math.floor(Math.random() * 9000)), '회원이 처음 들어올 때 한 번 쓰는 숫자 코드. 그다음부터는 각자 정한 비밀번호 네 자리로 들어옵니다.'],
  ].forEach(r => { if (!(r[0] in have)) sheet_('config').appendRow(r); });
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('APEX 테니스 클럽')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** GitHub Pages에 올린 화면이 보내는 요청. 아래 목록에 있는 함수만 부를 수 있습니다. */
const OPEN = { enter, choosePin, getData, addMatch, deleteMatch, deleteTests, addMember, setMemberActive, deleteMember, setMinGames, resetPin, vote, cancelMeet, addCourt, removeCourt, setGuests };
function doPost(e) {
  const out = guard_(() => {
    const q = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(OPEN, q.fn) || !Array.isArray(q.args)) fail_('처리할 수 없는 요청이에요.');
    return OPEN[q.fn].apply(null, q.args);
  });
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 화면에서 부르는 함수 ---------- */

/** 첫 화면. 비밀번호를 정한 회원은 그 번호로, 처음 온 회원은 입장 코드로 확인합니다. */
function enter(name, secret) {
  return guard_(() => {
    const who = whoIs_(name, secret);
    if (!who.pin) return { first: true, name: who.name };
    return welcome_(who);
  });
}

/** 처음 온 회원이 자기 비밀번호 네 자리를 정하고 바로 들어옵니다. */
function choosePin(name, code, pin) {
  return guard_(() => {
    pin = String(pin || '').trim();
    if (!/^[0-9]{4}$/.test(pin)) fail_('숫자 네 자리로 정해 주세요.');
    if (pin === code_()) fail_('입장 코드와 다른 번호로 정해 주세요.');
    const who = locked_(() => {
      const w = whoIs_(name, code);
      if (w.pin) fail_('이미 비밀번호를 정한 이름이에요. 본인 비밀번호로 들어와 주세요.');
      w.pin = pinHash_(w.name, pin);
      sheet_('members').getRange(rowOf_('members', w.name), 4).setValue(w.pin);
      return w;
    });
    return welcome_(who);
  });
}

function getData(key, pin) {
  return guard_(() => {
    const me = checkKey_(key), r = snapshot_();
    r.me = me;
    if (pin) unlock_(r, pin);
    return r;
  });
}

/** 로그인한 회원이 자기가 뛴 경기만 입력할 수 있습니다. 장난을 막으려고 10분에 60경기까지만 받습니다. */
function addMatch(key, m) {
  return save_(() => {
    const me = checkKey_(key), cache = CacheService.getScriptCache(), n = Number(cache.get('adds') || 0);
    if (n >= 60) fail_('짧은 시간에 너무 많이 입력됐어요. 10분 뒤에 다시 시도해 주세요.');
    const four = [].concat(m.teamA, m.teamB).map(String);
    const names = members_().filter(x => x.active).map(x => x.name);
    const a = Number(m.scoreA), b = Number(m.scoreB);
    const own = four.filter(n => n !== GUEST);
    if (four.length !== 4 || new Set(own).size !== own.length) fail_('서로 다른 선수 네 분을 골라 주세요.');
    if (!own.length) fail_('회원이 한 분 이상 있어야 해요.');
    if (own.indexOf(me) < 0) fail_(me + ' 회원님이 뛴 경기만 입력할 수 있어요.');
    if (own.some(n => names.indexOf(n) < 0)) fail_('명단에 없는 선수가 있어요. 화면을 새로고침해 주세요.');
    if (![a, b].every(n => Number.isInteger(n) && n >= 0 && n <= 20) || a + b === 0) fail_('스코어를 확인해 주세요.');
    if (!validDate_(m.date)) fail_('경기 날짜를 확인해 주세요.');
    if (!/^[\w-]{8,64}$/.test(String(m.id))) fail_('다시 시도해 주세요.');
    if (rowOf_('matches', m.id)) return; // 같은 요청이 두 번 온 경우
    sheet_('matches').appendRow([m.id, m.date, four[0], four[1], a, b, four[2], four[3], now_(), '']);
    cache.put('adds', String(n + 1), 600);
  });
}

/** 행을 지우지 않고 삭제일시만 적습니다. 시트에서 그 칸을 비우면 되살아납니다. */
function deleteMatch(pin, id) {
  return write_(pin, () => {
    const row = rowOf_('matches', id);
    if (row) sheet_('matches').getRange(row, 10).setValue(now_());
  });
}

/** ID가 test-로 시작하는 연습용 경기만 한꺼번에 삭제 표시합니다. */
function deleteTests(pin) {
  return write_(pin, () => {
    const rows = rows_('matches'), t = now_();
    if (!rows.length) return;
    sheet_('matches').getRange(2, 10, rows.length, 1)
      .setValues(rows.map(r => [r[9] === '' && String(r[0]).indexOf('test-') === 0 ? t : r[9]]));
  });
}

function addMember(pin, name) {
  return write_(pin, () => {
    name = String(name).trim();
    if (!NAME_RULE.test(name)) fail_('이름은 한글, 영문, 숫자로 20자까지 적어 주세요.');
    if (name.indexOf(GUEST) === 0) fail_('게스트는 명단에 넣지 않아도 경기 입력에서 고를 수 있어요.');
    if (members_().some(m => m.name === name)) fail_('같은 이름이 이미 있어요. 구분되게 적어 주세요. 예) 김민준B');
    sheet_('members').appendRow([name, '활동', now_()]);
  });
}

function setMemberActive(pin, name, active) {
  return write_(pin, () => {
    const row = rowOf_('members', name);
    if (!row) fail_('명단에서 찾지 못했어요.');
    sheet_('members').getRange(row, 2).setValue(active ? '활동' : REST);
  });
}

function deleteMember(pin, name) {
  return write_(pin, () => {
    if (matches_().some(m => m.teamA.concat(m.teamB).indexOf(name) >= 0)) fail_('경기 기록이 있는 회원은 삭제할 수 없어요. 쉬는 중으로 바꿔 주세요.');
    const row = rowOf_('members', name);
    if (row) sheet_('members').deleteRow(row);
  });
}

/** 비밀번호를 비워 두면 그 회원은 입장 코드로 다시 들어와 새로 정합니다. */
function resetPin(pin, name) {
  return write_(pin, () => {
    const row = rowOf_('members', name);
    if (!row) fail_('명단에서 찾지 못했어요.');
    sheet_('members').getRange(row, 4).setValue('');
  });
}

function setMinGames(pin, n) {
  return write_(pin, () => {
    n = Number(n);
    if (!Number.isInteger(n) || n < 0 || n > 50) fail_('0에서 50 사이 숫자를 적어 주세요.');
    const row = rowOf_('config', KEY.min);
    if (row) sheet_('config').getRange(row, 2).setValue(n);
    else sheet_('config').appendRow([KEY.min, n, '']);
  });
}

/** 로그인한 회원이 자기 참석 여부를 정합니다. 마감 뒤에 바꾸면 표시를 남기고, 정모가 시작되면 받지 않습니다. */
function vote(key, date, yes) {
  return save_(() => {
    const me = checkKey_(key), meet = meet_(date);
    if (!members_().some(m => m.name === me && m.active)) fail_('쉬는 중인 회원은 투표할 수 없어요. 관리자에게 복귀를 부탁해 주세요.');
    if (meet.canceled) fail_('취소된 정모예요.');
    if (meet.begun) fail_('이미 시작한 정모라 바꿀 수 없어요.');
    const word = yes ? '참석' : '불참', i = rows_('votes').findIndex(r => day_(r[0]) === date && String(r[1]).trim() === me);
    const old = i < 0 ? null : rows_('votes')[i];
    if (old && String(old[2]).trim() === word) return;
    const row = [date, me, word, now_(), meet.closed ? '마감 후' : ''];
    if (old) sheet_('votes').getRange(i + 2, 1, 1, row.length).setValues([row]);
    else sheet_('votes').appendRow(row);
  });
}

function cancelMeet(pin, date, on) {
  return write_(pin, () => saveMeet_(date, m => { m.canceled = !!on; }));
}

function addCourt(pin, date, n) {
  return write_(pin, () => saveMeet_(date, m => {
    n = Number(n);
    if (!Number.isInteger(n) || n < 1 || n > 99) fail_('코트 번호를 숫자로 적어 주세요.');
    if (n === m.court || m.extra.indexOf(n) >= 0) fail_('이미 있는 코트예요.');
    if (m.extra.length >= 5) fail_('코트는 다섯 면까지 추가할 수 있어요.');
    m.extra.push(n);
  }));
}

function removeCourt(pin, date, n) {
  return write_(pin, () => saveMeet_(date, m => { m.extra = m.extra.filter(x => x !== Number(n)); }));
}

/** 게스트는 투표를 마감한 뒤 관리자가 정모마다 인원을 정합니다. */
function setGuests(pin, date, n) {
  return write_(pin, () => saveMeet_(date, m => {
    n = Number(n);
    if (!m.closed) fail_('게스트는 투표를 마감한 뒤에 정할 수 있어요.');
    if (!Number.isInteger(n) || n < 0 || n > 8) fail_('게스트는 여덟 분까지 정할 수 있어요.');
    m.guests = n;
  }));
}

/* ---------- 내부 함수 (끝에 _가 붙으면 화면에서 부를 수 없음) ---------- */

function guard_(fn) {
  try { return fn(); } catch (e) {
    if (e.user) return { error: e.message, badPin: e.why === 'pin', badKey: e.why === 'key' };
    console.error(e.stack || e);
    return { error: '처리하지 못했어요. 잠시 후 다시 시도해 주세요.' };
  }
}

function fail_(msg, why) {
  const e = new Error(msg);
  e.user = true; e.why = why;
  throw e;
}

/** 관리자만 할 수 있는 저장 */
function write_(pin, fn) {
  return save_(fn, pin, true);
}

function save_(fn, pin, admin) {
  return guard_(() => {
    if (admin) checkPin_(pin);
    locked_(fn);
    const r = snapshot_();
    if (admin) admin_(r);
    return r;
  });
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) fail_('다른 분이 저장하는 중이에요. 잠시 후 다시 시도해 주세요.');
  try {
    const r = fn();
    SpreadsheetApp.flush();
    return r;
  } finally { lock.releaseLock(); }
}

function checkPin_(pin) {
  const real = String(readConfig_()[KEY.pin] || '').trim();
  if (!real) fail_('시트의 설정 탭에 비밀번호를 먼저 적어 주세요.');
  tries_('admin', 30, String(pin || '').trim() === real, '비밀번호가 맞지 않아요.', 'pin');
}

/** 여러 번 틀리면 30분 동안 막아 번호를 차례로 넣어 보는 시도를 늦춥니다. */
function tries_(slot, max, ok, msg, why) {
  const cache = CacheService.getScriptCache(), key = 'miss-' + encodeURIComponent(slot);
  const miss = Number(cache.get(key) || 0);
  if (miss >= max) fail_('여러 번 틀려서 잠시 막아 두었어요. 30분 뒤에 다시 시도해 주세요.');
  if (ok) return;
  cache.put(key, String(miss + 1), 1800);
  fail_(msg, why);
}

function code_() {
  const code = String(readConfig_()[KEY.code] || '').trim();
  if (!code) fail_('시트의 설정 탭에 입장 코드를 먼저 적어 주세요.');
  return code;
}

/** 이름과 번호가 맞는 회원을 돌려줍니다. 틀린 횟수는 이름마다 따로 셉니다. */
function whoIs_(name, secret) {
  const flat = v => String(v || '').replace(/\s/g, ''), who = roster_().find(m => flat(m.name) === flat(name));
  const no = '이름이나 비밀번호가 맞지 않아요. 처음이면 입장 코드를 넣어 주세요.';
  if (!who) fail_(no);
  secret = String(secret || '').trim();
  const code = code_();
  if (who.pin) tries_('m-' + who.name, 10, pinHash_(who.name, secret) === who.pin, secret === code ? '이미 비밀번호를 정한 이름이에요. 본인 비밀번호 네 자리를 넣어 주세요.' : no);
  else tries_('m-' + who.name, 10, secret === code, no);
  return who;
}

function welcome_(who) {
  const r = snapshot_();
  r.me = who.name;
  r.key = newKey_(who);
  return r;
}

function hmac_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, SpreadsheetApp.getActiveSpreadsheet().getId(), Utilities.Charset.UTF_8));
}

/** 시트에는 비밀번호 대신 되돌려 읽을 수 없는 값을 적습니다. */
function pinHash_(name, pin) { return 'h:' + hmac_('pin|' + name + '|' + pin); }

/** 열쇠는 '끝나는 시각|이름|서명'입니다. 비밀번호를 초기화하면 그 회원의 열쇠도 못 쓰게 됩니다. */
function newKey_(who) {
  const body = (Date.now() + STAY) + '|' + who.name;
  return body + '|' + hmac_(body + '|' + who.pin);
}

/** 열쇠가 맞으면 로그인한 회원 이름을 돌려줍니다. */
function checkKey_(key) {
  const p = String(key || '').split('|'), who = p.length === 3 && roster_().find(m => m.name === p[1]);
  if (!who || !who.pin || hmac_(p[0] + '|' + p[1] + '|' + who.pin) !== p[2]) fail_('다시 로그인해 주세요.', 'key');
  if (Date.now() > Number(p[0])) fail_('2시간이 지났어요. 다시 로그인해 주세요.', 'key');
  return who.name;
}

function unlock_(r, pin) {
  checkPin_(pin);
  admin_(r);
}

/** 관리자 화면에만 비밀번호를 정한 회원 이름을 알려 줍니다. */
function admin_(r) {
  r.unlocked = true;
  r.pinSet = roster_().filter(m => m.pin).map(m => m.name);
}

function snapshot_() {
  const c = readConfig_(), v = parseInt(c[KEY.min], 10);
  return {
    members: members_(), matches: matches_(), minGames: isNaN(v) ? 5 : v,
    contact: { account: c[KEY.account] || '', ask: c[KEY.ask] || '' }, meets: meets_(),
  };
}

function sheet_(k) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS[k].name);
  if (!sh) fail_('시트 준비가 필요해요. Apps Script에서 setup을 한 번 실행해 주세요.');
  return sh;
}

function rows_(k) {
  const sh = sheet_(k), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, TABS[k].head.length).getValues() : [];
}

function rowOf_(k, key) {
  const i = rows_(k).findIndex(r => String(r[0]).trim() === String(key));
  return i < 0 ? 0 : i + 2;
}

function readConfig_() {
  const o = {};
  rows_('config').forEach(r => { if (r[0] !== '') o[String(r[0]).trim()] = String(r[1]); });
  return o;
}

function roster_() {
  const seen = {};
  return rows_('members').map(r => ({ name: String(r[0]).trim(), active: String(r[1]).trim() !== REST, pin: String(r[3]).trim() }))
    .filter(m => m.name && !seen[m.name] && (seen[m.name] = true));
}

function members_() { return roster_().map(m => ({ name: m.name, active: m.active })); }

function matches_() {
  return rows_('matches').filter(r => r[0] !== '' && r[9] === '').map(r => ({
    id: String(r[0]), date: day_(r[1]),
    teamA: [String(r[2]).trim(), String(r[3]).trim()], teamB: [String(r[6]).trim(), String(r[7]).trim()],
    scoreA: Number(r[4]), scoreB: Number(r[5]), createdAt: stamp_(r[8]),
  })).filter(m => validDate_(m.date) && m.scoreA >= 0 && m.scoreB >= 0 && m.scoreA + m.scoreB > 0 && m.teamA.concat(m.teamB).every(String));
}

/** 이번 주 정모 두 번과 투표. 월요일 오전 9시 전에는 비어 있습니다. 시각은 모두 한국 시간으로 셉니다. */
function meets_() {
  const now = Date.now() + 9 * HOUR, today = Math.floor(now / DAY), mon = today - (today + 3) % 7;
  if (now < mon * DAY + OPENS * HOUR) return [];
  const set = {}, votes = rows_('votes');
  rows_('meets').forEach(r => { set[day_(r[0])] = r; });
  return PLAN.map(p => {
    const at = (mon + p.day) * DAY, date = new Date(at).toISOString().slice(0, 10), s = set[date] || [], seen = {};
    return {
      date: date, start: p.start, end: p.end, court: p.court,
      extra: String(s[2] || '').split(',').map(Number).filter(n => n > 0), canceled: String(s[1] || '').trim() === '취소', guests: Number(s[4]) || 0,
      closed: now >= at - DAY + CLOSE * HOUR, begun: now >= at + p.start * HOUR, over: now >= at + p.end * HOUR,
      votes: votes.filter(r => day_(r[0]) === date).map(r => ({ name: String(r[1]).trim(), yes: String(r[2]).trim() === '참석', late: !!r[4] }))
        .filter(v => v.name && !seen[v.name] && (seen[v.name] = true)),
    };
  });
}

function meet_(date) {
  const m = meets_().find(x => x.date === String(date));
  if (!m) fail_('이번 주 정모가 아니에요. 화면을 새로고침해 주세요.');
  return m;
}

function saveMeet_(date, change) {
  const m = meet_(date);
  if (m.over) fail_('이미 끝난 정모예요.');
  change(m);
  const i = rows_('meets').findIndex(r => day_(r[0]) === m.date), row = [m.date, m.canceled ? '취소' : '', m.extra.join(','), now_(), m.guests || ''];
  if (i < 0) sheet_('meets').appendRow(row);
  else sheet_('meets').getRange(i + 2, 1, 1, row.length).setValues([row]);
}

/* 시트에서 직접 고치면 날짜가 Date로 바뀔 수 있어 두 경우를 모두 읽습니다. */
function day_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v).trim(); }
function stamp_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss') : String(v); }
function now_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }
function validDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s))) return false;
  const d = new Date(s + 'T00:00:00Z');
  return !isNaN(d) && d.toISOString().slice(0, 10) === s;
}
