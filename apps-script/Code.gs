/**
 * 희망교회 헌금 장부 - 서버
 *
 * 이 파일이나 index.html을 고친 뒤에는 node apps-script/build.js 로 install.gs를 다시 만든다.
 * 이름이 _ 로 끝나지 않는 함수는 웹 화면에서 누구나 부를 수 있다.
 * 새 함수를 추가할 때는 _ 를 붙이거나, 반드시 session_ 으로 권한을 확인한다.
 */
const DATA = '자료', MEMBERS = '위원', LOG = '기록';
const HEAD = ['키', '내용', '번호', '위원', '시각'];
const NAME_OK = /^[가-힣A-Za-z0-9 ]{1,20}$/, SESSION_SECONDS = 21600, MAX_FAILS = 10, LOCK_SECONDS = 600, MIN_CODE = 7;

// 화면은 저장소의 최신 index.html을 가져와 쓴다. 다시 붙여 넣지 않아도 화면 수정이 반영된다.
const API = 1, PAGE_URL = 'https://raw.githubusercontent.com/z2x3c4v5/Church_budget/HEAD/index.html';

/** 가져오지 못했거나 이 서버와 맞지 않는 화면이면 함께 붙여 넣은 화면(PAGE)을 쓴다. */
function page_(fresh) {
  const cache = CacheService.getScriptCache(), saved = fresh ? null : cache.get('page');
  if (saved) return { html: saved, live: true };
  let why = '';
  try {
    const res = UrlFetchApp.fetch(PAGE_URL, { muteHttpExceptions: true }), html = res.getContentText('UTF-8');
    const api = html.match(/^const API=(\d+);/m);
    if (res.getResponseCode() !== 200) why = '응답 ' + res.getResponseCode();
    else if (!html.startsWith('<!DOCTYPE html>') || !html.trimEnd().endsWith('</html>') || !api) why = '화면 파일이 온전하지 않음';
    else if (Number(api[1]) !== API) why = '서버 프로그램(install.gs)도 새로 붙여 넣어야 함';
    else {
      try { cache.put('page', html, 300); } catch (e) { console.warn('화면을 기억하지 못함: ' + e.message); }
      return { html: html, live: true };
    }
  } catch (e) { why = e.message; }
  console.warn('최신 화면을 쓰지 못함: ' + why);
  return { html: PAGE.join('\n'), live: false, why: why };
}

/** 편집기에서 한 번 실행한다. 자동 업데이트 권한을 허용하고 되는지 로그로 알려준다. */
function checkUpdate() {
  const p = page_(true);
  console.log(p.live ? '자동 업데이트가 켜졌습니다. 이제 화면 수정은 저절로 반영됩니다.' : '자동 업데이트가 안 됩니다: ' + p.why);
}

/** 편집기에서 실행하면 위원 시트의 코드가 쓸 수 있는지 로그로 알려준다. 코드 자체는 남기지 않는다. */
function checkCodes() {
  CacheService.getScriptCache().remove('members');
  const sh = sheet_(MEMBERS), n = sh.getLastRow() - 1, seen = {};
  (n < 1 ? [] : sh.getRange(2, 1, n, 3).getValues()).forEach((r, i) => {
    const name = String(r[0]).trim(), code = digits_(r[1]), role = String(r[2]).trim(), bad = [];
    if (!name && !code && !role) return;
    if (!name) bad.push('이름이 비어 있음');
    if (code.length < MIN_CODE || code.length > 8) bad.push('코드가 숫자 ' + code.length + '자리임 (7~8자리여야 함)');
    if (!['관리자', '재정', '점검'].includes(role)) bad.push('역할 칸이 관리자, 재정, 점검 중 하나가 아님');
    if (code && seen[code]) bad.push(seen[code] + '님과 코드가 같음');
    seen[code] = seen[code] || name;
    console.log((i + 2) + '번째 줄 ' + name + ': ' + (bad.length ? bad.join(', ') : '정상'));
  });
  console.log('이 앱이 쓰는 시트: ' + SpreadsheetApp.openById(props_().getProperty('SHEET_ID')).getUrl());
}

function doGet() {
  if (!props_().getProperty('SHEET_ID')) setup();
  return HtmlService.createHtmlOutput(page_().html.replace('CLAIMED=null', 'CLAIMED=' + !!admin_())).setTitle('희망교회 헌금 장부')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 웹 앱을 처음 열 때 자동으로 실행된다. 이미 준비된 시트는 건드리지 않는다. */
function setup() {
  return locked_(() => {
    if (props_().getProperty('SHEET_ID')) return;
    const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.create('희망교회 헌금 장부 자료 (지우지 마세요)');
    const make = (name, head, rows) => {
      if (ss.getSheetByName(name)) return;
      const sh = ss.insertSheet(name), all = [head].concat(rows);
      sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
      sh.getRange(1, 1, all.length, head.length).setValues(all);
      sh.setFrozenRows(1);
    };
    make(MEMBERS, ['이름', '코드', '역할'], []);
    const seed = [['s|main', '희망교회'], ['s|daejeon', '대전 지성전'], ['s|gwangyang', '광양'],
      ['t|tithe', '십일조', false], ['t|thanks', '감사헌금', false], ['t|worship', '예배헌금', false],
      ['t|easter', '부활절', true], ['t|maekchu', '맥추감사절', true], ['t|harvest', '추수감사절', true], ['t|xmas', '성탄절', true]];
    make(DATA, HEAD, seed.map((x, i) => [x[0], JSON.stringify(x.length > 2 ? { name: x[1], special: x[2] } : { name: x[1] }), String(i + 1), '처음 설정', now_()]));
    make(LOG, ['시각', '위원', '키', '이전 내용', '새 내용'], []);
    props_().setProperty('SHEET_ID', ss.getId());
  });
}

/** 관리자가 정해졌는지만 알려준다. */
function status() { return { claimed: !!admin_() }; }

/** 첫 관리자 등록 1단계: 구글 메일로 확인 번호를 보낸다. 번호를 맞게 넣어야 등록이 끝난다. */
function register(name, email) {
  return locked_(() => {
    if (admin_()) return { error: 'claimed' };
    name = String(name || '').trim(); email = String(email || '').trim();
    if (!NAME_OK.test(name)) return { error: 'name' };
    if (!/^[\w.+-]+@[\w-]+(\.[\w-]+)+$/.test(email)) return { error: 'email' };
    if (!quota_('mails', 5)) return { error: 'wait' };
    // 다시 요청해도 같은 번호를 보내, 먼저 온 메일의 번호도 그대로 쓸 수 있게 한다
    const cache = CacheService.getScriptCache(), old = JSON.parse(cache.get('pending') || 'null');
    const code = old && old[1] === email ? old[2] : code_();
    cache.put('pending', JSON.stringify([name, email, code]), 1800);
    try { MailApp.sendEmail(email, '희망교회 헌금 장부 확인 번호', name + '님의 확인 번호는 ' + code + ' 입니다.\n\n장부 화면에 이 번호를 넣으면 관리자로 등록되고, 앞으로 이 번호가 접속 코드가 됩니다.\n다른 사람에게 알려주지 마세요. 신청한 적이 없다면 이 메일을 지우세요.'); }
    catch (e) { console.error(e); return { error: 'mail' }; }
    return { ok: true };
  });
}

/** 메일이 오지 않을 때 제작자가 Apps Script 편집기에서 실행한다. 번호는 실행 로그에만 남고 화면으로는 돌려주지 않는다. */
function showCode() {
  const p = JSON.parse(CacheService.getScriptCache().get('pending') || 'null');
  console.log(p ? p[0] + ' (' + p[1] + ') 확인 번호: ' + p[2] : '대기 중인 번호가 없습니다. 화면에서 확인 번호 받기를 먼저 누르세요.');
}

/** 첫 관리자 등록 2단계 */
function confirmAdmin(code) {
  return locked_(() => {
    if (admin_()) return { error: 'claimed' };
    const cache = CacheService.getScriptCache(), raw = cache.get('pending');
    if (Number(cache.get('fails') || 0) >= MAX_FAILS) return { error: 'locked' };
    if (!raw) return { error: 'expired' };
    const p = JSON.parse(raw);
    if (digits_(code) !== p[2]) { fail_(); return { error: 'code' }; }
    const sh = sheet_(MEMBERS);
    write_(sh, sh.getLastRow() + 1, [[p[0], p[2], '관리자']]);
    SpreadsheetApp.flush(); cache.remove('members');
    props_().setProperty('ADMIN_EMAIL', p[1]);
    cache.remove('pending');
    return issue_({ name: p[0], code: p[2], role: '관리자' });
  });
}

/** 관리자가 코드를 잊었을 때 등록된 메일로만 다시 보낸다. */
function resend() {
  return locked_(() => {
    const a = admin_(), to = props_().getProperty('ADMIN_EMAIL');
    if (!a || !to) return { error: 'none' };
    if (!quota_('resend', 1)) return { error: 'wait' };
    MailApp.sendEmail(to, '희망교회 헌금 장부 접속 코드', a.name + '님의 접속 코드는 ' + a.code + ' 입니다.\n다른 사람에게 알려주지 마세요.');
    return { ok: true };
  });
}

function login(code) {
  return locked_(() => {
    if (Number(CacheService.getScriptCache().get('fails') || 0) >= MAX_FAILS) return { error: 'locked' };
    code = digits_(code);
    let m = members_().find(m => m.code === code);
    if (!m) { // 시트에서 방금 바꾼 코드일 수 있으니 새로 읽어 한 번 더 찾는다
      CacheService.getScriptCache().remove('members');
      m = members_().find(m => m.code === code);
    }
    if (!m) { fail_(); return { error: 'code' }; }
    // 장부까지 한 번에 돌려줘서 기다리는 시간을 줄인다
    const out = issue_(m);
    if (m.role !== '점검') out.data = since_(0);
    return out;
  });
}

/** 위원 관리: 관리자만. action은 list, add(value=역할), code(새 코드), set(value=직접 정한 코드), remove */
function team(token, action, name, value) {
  const me = session_(token, '관리자');
  if (!me) return { error: 'auth' };
  return locked_(() => {
    let all = members_(), renewed = null; name = String(name || '').trim();
    if (action !== 'list') {
      const m = all.find(m => m.name === name);
      if (action === 'add') {
        if (!NAME_OK.test(name)) return { error: 'name' };
        if (m) return { error: 'exists' };
        if (value !== '재정' && value !== '점검') return { error: 'role' };
        all.push({ name: name, code: code_(), role: value });
      } else if (action === 'set') {
        const code = digits_(value);
        if (!m) return { error: 'none' };
        if (code.length < MIN_CODE || code.length > 8) return { error: 'short' };
        if (/^(\d)\1+$/.test(code) || '0123456789'.includes(code) || '9876543210'.includes(code)) return { error: 'weak' };
        if (all.some(x => x !== m && x.code === code)) return { error: 'used' };
        m.code = code;
        if (m.name === me.name) renewed = m;
      } else {
        if (!m || m.role === '관리자') return { error: 'none' };
        if (action === 'code') m.code = code_(); else if (action === 'remove') all = all.filter(x => x !== m);
        else throw new Error('잘못된 요청입니다.');
      }
      const sh = sheet_(MEMBERS), old = sh.getLastRow() - 1, rows = all.map(m => [m.name, m.code, m.role]);
      while (rows.length < old) rows.push(['', '', '']);
      write_(sh, 2, rows);
      SpreadsheetApp.flush(); CacheService.getScriptCache().remove('members');
    }
    // 자기 코드를 바꾸면 접속이 끊기지 않게 새 접속표를 준다
    return { list: all, token: renewed ? issue_(renewed).token : null };
  });
}

function logout(token) { CacheService.getScriptCache().remove('t_' + token); }

/** since 번호 이후에 바뀐 자료를 돌려준다. */
function pull(token, since) {
  if (!session_(token, '재정')) return { error: 'auth' };
  // 바뀐 것이 없으면 시트를 열지 않고 바로 답한다
  if (Number(since) > 0 && CacheService.getScriptCache().get('rev') === String(since)) return { cursor: Number(since), items: [] };
  return locked_(() => since_(since));
}

/** changes: [{k, v, base}] v가 ''이면 삭제. base가 현재 번호와 다르면 덮어쓰지 않고 현재 내용을 돌려준다. */
function push(token, changes) {
  const me = session_(token, '재정');
  if (!me) return { error: 'auth' };
  if (!Array.isArray(changes) || changes.length > 300) throw new Error('잘못된 요청입니다.');
  return locked_(() => {
    const sh = sheet_(DATA), rows = read_(), map = new Map(rows.map(r => [r.k, r]));
    let rev = rows.reduce((a, r) => Math.max(a, r.rev), 0);
    const touched = new Set(), added = [], log = [], results = [];
    changes.forEach(c => {
      const k = String(c.k), v = String(c.v || ''), old = map.get(k);
      const reply = ok => { const r = map.get(k); results.push({ k: k, ok: ok, v: r ? r.v : '', rev: r ? r.rev : 0 }); };
      if ((old ? old.v : '') === v) return reply(true);
      if ((old ? old.rev : 0) !== Number(c.base || 0) || !valid_(k, v, map)) return reply(false);
      const next = { k: k, v: v, rev: ++rev, by: me.name, at: now_() };
      log.push([next.at, me.name, k, old ? old.v : '', v]);
      if (old) { next.row = old.row; touched.add(k); } else { next.row = rows.length + 2; rows.push(next); added.push(k); }
      map.set(k, next); reply(true);
    });
    const cells = k => { const r = map.get(k); return [r.k, r.v, String(r.rev), r.by, r.at]; };
    // 새 줄도 고친 줄도 번호는 최종값으로 한 번만 쓴다
    if (log.length) CacheService.getScriptCache().remove('rev');
    if (added.length) write_(sh, map.get(added[0]).row, added.map(cells));
    touched.forEach(k => { if (!added.includes(k)) write_(sh, map.get(k).row, [cells(k)]); });
    if (log.length) { const l = sheet_(LOG); write_(l, l.getLastRow() + 1, log); SpreadsheetApp.flush(); CacheService.getScriptCache().put('rev', String(rev), SESSION_SECONDS); }
    return { results: results };
  });
}

/** 관리자 점검용. 이름과 금액은 절대 돌려주지 않는다. */
function health(token) {
  if (!session_(token, '점검')) return { error: 'auth' };
  return locked_(() => {
    const rows = read_(), live = rows.filter(r => r.v), map = new Map(rows.map(r => [r.k, r])), dates = {};
    let bad = rows.length - map.size, last = '';
    live.forEach(r => {
      if (!valid_(r.k, r.v, map)) bad++;
      if (r.k[0] === 'r') dates[r.k.split('|')[1]] = 1;
    });
    rows.forEach(r => { if (r.at > last) last = r.at; });
    const all = Object.keys(dates).sort();
    return { entries: live.filter(r => r.k[0] === 'r').length, days: all.length, latestDay: all.pop() || '', lastSaved: last, bad: bad,
      fails: Number(CacheService.getScriptCache().get('fails') || 0), log: Math.max(0, sheet_(LOG).getLastRow() - 1),
      members: members_().filter(m => m.role !== '점검').length };
  });
}

function now_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }
function since_(since) {
  let cursor = 0; const items = [];
  read_().forEach(r => { cursor = Math.max(cursor, r.rev); if (r.rev > Number(since || 0)) items.push({ k: r.k, v: r.v, rev: r.rev }); });
  CacheService.getScriptCache().put('rev', String(cursor), SESSION_SECONDS);
  return { cursor: cursor, items: items };
}
function props_() { return PropertiesService.getScriptProperties(); }
function admin_() { return members_().find(m => m.role === '관리자') || null; }
function code_() { return String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 100000000).padStart(8, '0'); }
function issue_(m) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('t_' + token, JSON.stringify([m.name, m.code]), SESSION_SECONDS);
  return { token: token, name: m.name, role: m.role };
}
function quota_(key, max) {
  const cache = CacheService.getScriptCache(), n = Number(cache.get(key) || 0);
  if (n >= max) return false;
  cache.put(key, String(n + 1), LOCK_SECONDS); return true;
}
function digits_(s) { return String(s || '').replace(/\D/g, ''); }
function fail_() { quota_('fails', MAX_FAILS); }
let book_ = null; // 한 번 실행하는 동안 다시 쓴다
function sheet_(name) {
  book_ = book_ || SpreadsheetApp.openById(props_().getProperty('SHEET_ID'));
  const s = book_.getSheetByName(name);
  if (!s) throw new Error('필요한 시트가 없습니다: ' + name + '');
  return s;
}
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}
function write_(sh, row, values) {
  const need = row + values.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 200);
  sh.getRange(row, 1, values.length, values[0].length).setNumberFormat('@').setValues(values);
}
function read_() {
  const sh = sheet_(DATA), n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, HEAD.length).getValues()
    .map((r, i) => ({ k: String(r[0]), v: String(r[1]), rev: Number(r[2]), by: String(r[3]), at: String(r[4]), row: i + 2 }));
}
/** 위원 목록은 5분 동안 기억한다. 새 코드는 바로 통하고, 시트에서 직접 지운 옛 코드는 최대 5분 뒤에 막힌다. */
function members_() {
  const cache = CacheService.getScriptCache(), raw = cache.get('members');
  if (raw) return JSON.parse(raw);
  const sh = sheet_(MEMBERS), n = sh.getLastRow() - 1;
  const list = n < 1 ? [] : sh.getRange(2, 1, n, 3).getValues().map(r => ({ name: String(r[0]).trim(), code: digits_(r[1]), role: String(r[2]).trim() }))
    .filter(m => m.name && m.code.length >= MIN_CODE && ['관리자', '재정', '점검'].includes(m.role));
  cache.put('members', JSON.stringify(list), 300);
  return list;
}
/** 매번 위원 목록과 맞춰 보므로 앱에서 코드를 바꾸거나 지우면 바로 접속이 끊긴다. */
function session_(token, role) {
  const cache = CacheService.getScriptCache(), key = 't_' + String(token || ''), raw = cache.get(key);
  if (!raw) return null;
  const s = JSON.parse(raw), m = members_().find(m => m.name === s[0] && m.code === s[1]);
  if (!m || (m.role !== role && m.role !== '관리자')) return null;
  cache.put(key, raw, SESSION_SECONDS);
  return m;
}
function valid_(k, v, map) {
  const p = k.split('|'), live = key => { const r = map.get(key); return !!(r && r.v); };
  if (!/^([stm]\|[\w-]{1,40}|w\|\d{4}-\d\d-\d\d|[re]\|\d{4}-\d\d-\d\d\|[\w-]{1,40})$/.test(k) || v.length > 4000) return false;
  if (!v) { // 장부에 쓰인 장소와 헌금 종류는 지울 수 없다
    if (p[0] !== 's' && p[0] !== 't') return true;
    return !Array.from(map.values()).some(r => { if (r.k[0] === 'm' && r.v && p[0] === 's') return JSON.parse(r.v).site === p[1]; if (r.k[0] !== 'r' || !r.v) return false; const o = JSON.parse(r.v); return p[0] === 's' ? o.site === p[1] : p[1] in o.amounts; });
  }
  let o; try { o = JSON.parse(v); } catch (e) { return false; }
  if (!o || typeof o !== 'object') return false;
  const money = x => Number.isSafeInteger(x) && x >= 0, text = x => typeof x === 'string';
  if (p[0] === 's' || p[0] === 't') return text(o.name);
  if (p[0] === 'm') return text(o.name) && (o.method === 'cash' || o.method === 'bank') && Number.isFinite(o.ord) && live('s|' + o.site); // 명단
  if (p[0] === 'e') return text(o.memo) && money(o.amount);
  if (p[0] === 'w') return Array.isArray(o.extra) && (o.counted === null || money(o.counted));
  return text(o.name) && text(o.memo) && (o.method === 'cash' || o.method === 'bank') && live('s|' + o.site) &&
    !!o.amounts && typeof o.amounts === 'object' && Object.keys(o.amounts).every(t => live('t|' + t) && money(o.amounts[t]));
}
