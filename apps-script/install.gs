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

// 아래는 화면(index.html)이다. 직접 고치지 않는다.
const PAGE = [
"<!DOCTYPE html>",
"<html lang=\"ko\">",
"<head>",
"<meta charset=\"utf-8\">",
"<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">",
"<title>희망교회 헌금 장부</title>",
"<style>",
":root{--ink:#1b1b19;--mute:#5f625c;--rule:#b5c9b8;--rule2:#4d7a5a;--head:#f0f5ef;--paper:#fff;--key:#24573a;--bad:#b42318;--hot:#fffbe0;color-scheme:light}",
"*{box-sizing:border-box}[hidden]{display:none!important}",
"body{margin:0;background:var(--paper);color:var(--ink);font:16px/1.45 \"Malgun Gothic\",\"Apple SD Gothic Neo\",\"Noto Sans KR\",sans-serif;word-break:keep-all;-webkit-text-size-adjust:100%}",
"button,input,select,textarea{font:inherit;color:inherit;border-radius:2px}",
"button{min-height:38px;cursor:pointer;border:1px solid #9aa39b;background:#fff;padding:5px 14px;white-space:nowrap}",
"button:hover{background:var(--head)}button.main{background:var(--key);border-color:var(--key);color:#fff}button.main:hover{background:#1a432c}",
"button.text{border:0;background:none;color:var(--key);padding:4px 2px;text-decoration:underline;text-underline-offset:3px}button.danger{color:var(--bad)}button.main.danger{background:var(--bad);border-color:var(--bad);color:#fff}",
"button:disabled{opacity:.55;cursor:default}:focus-visible{outline:2px solid var(--key);outline-offset:1px}",
"input,select,textarea{border:1px solid #9aa39b;background:#fff;padding:6px 9px;min-width:0;min-height:38px}",
"h1,h2,p{margin:0}h2{font-size:17px;margin-bottom:8px}",
".note{color:var(--mute);font-size:15px;max-width:64ch}.n{text-align:right}.zero{color:#767a73}",
"header{border-bottom:1px solid var(--rule2)}",
".bar{max-width:1120px;margin:auto;padding:0 20px;display:flex;gap:30px;align-items:center;min-height:54px}",
"h1{font-size:18px}nav{display:flex;gap:22px;align-self:stretch}",
"nav button{border:0;background:none;padding:4px 0;border-bottom:3px solid transparent;border-top:3px solid transparent;color:var(--mute);border-radius:0}nav button:hover{background:none;color:var(--ink)}",
"nav button[aria-current=page]{border-bottom-color:var(--key);color:var(--ink);font-weight:700}",
".who{margin-left:auto;display:flex;gap:14px;align-items:center;font-size:15px}#sync{color:var(--mute)}#sync.bad{color:var(--bad);font-weight:700}",
"main{max-width:1120px;margin:auto;padding:20px 20px 60px}section{margin-bottom:34px;min-width:0}",
".top{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:12px}.gap{flex:1}.step{width:38px;padding:0;font-size:20px}",
".day{position:relative;padding:0 8px;cursor:pointer}.day strong{font-size:26px;line-height:1.3}.day small{color:var(--mute);font-size:15px;margin-left:6px}.day:hover strong{text-decoration:underline;text-underline-offset:5px}.day:focus-within{outline:2px solid var(--key)}",
".day input{position:absolute;inset:0;width:100%;height:100%;opacity:0;cursor:pointer}.day input::-webkit-calendar-picker-indicator{position:absolute;inset:0;width:100%;height:100%;cursor:pointer}",
".sumline{font-size:16px;text-align:right}.sumline b{font-size:24px;border-bottom:3px double var(--ink);margin-left:8px;font-variant-numeric:tabular-nums}.sumline span{color:var(--mute);font-size:15px;display:block;margin-top:3px}",
".opts{display:flex;flex-wrap:wrap;gap:4px 18px;align-items:center;margin-bottom:8px;font-size:15px}.opts label{display:inline-flex;gap:6px;align-items:center;min-height:32px;cursor:pointer}.opts input{width:17px;height:17px;min-height:0;accent-color:var(--key)}",
".scroll{overflow-x:auto}",
"table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums;border-top:2px solid var(--rule2);border-bottom:2px solid var(--rule2)}",
"th,td{padding:8px 10px;border:1px solid var(--rule);text-align:left;white-space:nowrap;font-weight:400}tr>:first-child{border-left:0}tr>:last-child{border-right:0}",
"thead th{background:var(--head);color:var(--key);font-weight:700;text-align:center;border-bottom-color:var(--rule2)}",
"tbody th{font-weight:700}tfoot th,tfoot td{font-weight:700;border-top:3px double var(--rule2)}.grand{font-size:18px}",
"/* 장부: 손으로 쓰던 종이와 같은 순서 */",
".ledger{table-layout:fixed;border:0;--line:#55584f}.ledger th,.ledger td{border:0;border-bottom:1px solid var(--line);border-left:1px solid var(--line);padding:0 12px;height:44px}.ledger tr>:first-child{border-left:0}",
".ledger thead th{background:none;color:var(--ink);font-size:19px;height:48px;border-bottom-width:2px}.ledger .c-name{width:30%;text-align:left}",
".ledger td.in{padding:0}.ledger td.in input{width:100%;height:43px;min-height:0;border:0;background:none;padding:0 12px;border-radius:0;font-size:17px}.ledger .amt{text-align:right}",
".ledger td.a:hover{background:#f7f7f3}.ledger td.in input:focus{background:var(--hot);outline:2px solid var(--key);outline-offset:-2px}",
".ledger .name::-webkit-calendar-picker-indicator{display:none!important}.who1{display:flex;align-items:center}.who1 input{flex:1}",
".ledger .pname{display:block;width:100%;border:0;background:none;padding:0;min-height:42px;text-align:left;font-size:17px;white-space:normal;line-height:1.25}.pname:hover{background:none;text-decoration:underline;text-underline-offset:4px}",
".mtxt{display:block;font-size:14px;line-height:1.2;color:var(--mute);overflow:hidden;text-overflow:ellipsis;padding-bottom:5px}.pname+.mtxt{margin-top:-6px}.in .mtxt{padding:0 12px 5px}.mtxt:empty{display:none}",
".ledger .grp th{height:40px;padding:8px 0 0;font-weight:400;color:var(--mute);vertical-align:bottom}.ledger .grp div{display:flex;justify-content:space-between;align-items:center}.ledger .grp b{color:var(--ink)}",
".ledger .sub>*{font-weight:700;font-size:18px;height:48px}.ledger tfoot th,.ledger tfoot td{font-size:20px;height:62px;border-top:2px solid var(--ink);border-bottom:0}.ledger tfoot td span{border-bottom:4px double var(--ink);padding-bottom:1px}",
".st{display:inline-block;width:104px;font-size:15px;font-weight:400;color:var(--mute)}select.st{border:0;background:none;padding:0 0 0 8px;width:104px;flex:none;min-height:42px}.ledger .mtxt{padding-left:104px}.ledger .in .mtxt{padding-left:116px}.ledger .c-name .st{font-size:19px;font-weight:700;color:var(--ink)}",
".dots{border:0;background:none;padding:0 8px;color:var(--mute);min-height:40px}.way.bank{color:var(--key);font-weight:700}",
".under{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,340px);gap:40px;align-items:start}",
".calc{max-width:440px}.calc dl{border:0}.calc dl div{border:0;padding:4px}.calc dd{font-size:19px}.calc .sum{border:0;border-top:1px solid var(--ink)}.calc .last dd{font-size:22px;border-bottom:4px double var(--ink)}",
".memo-y{background:#fdf6a3;padding:16px 18px;font-size:16px}.memo-y h2{margin-bottom:6px}.memo-y p{display:flex;gap:10px;padding:5px 0}.memo-y p span{flex:1;min-width:0}.memo-y small{font-size:14px;color:#55584f}.memo-y .t{border-top:1px solid var(--ink);margin-top:6px;font-weight:700}",
".ledger .more td{height:auto}.more td>div{white-space:normal;display:flex;flex-wrap:wrap;gap:10px;align-items:center;padding:8px 0}.more label{display:flex;gap:8px;align-items:center}",
".cols{display:grid;grid-template-columns:minmax(0,1fr) 340px;gap:36px;align-items:start}",
"dl{margin:0;border-top:2px solid var(--rule2)}dl div{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:7px 4px;border-bottom:1px solid var(--rule)}dd{margin:0;font-variant-numeric:tabular-nums}dl .sum{font-weight:700;border-bottom:3px double var(--rule2)}",
".exp{display:grid;grid-template-columns:minmax(0,1fr) 110px 34px;gap:4px;margin:6px 0}.exp button{padding:0;border:0}.exp .money,#counted{text-align:right}#counted{width:140px}dl+.exp,dl+button{margin-top:6px}button+dl{margin-top:8px}",
".msg{padding:8px 0;font-weight:700}.msg:empty{display:none}.ok{color:var(--key)}.no{color:var(--bad)}",
".seg{display:inline-flex;flex-wrap:wrap}.seg button{border-radius:0;margin-left:-1px}.seg button.main,.seg button[aria-pressed=true]{background:var(--key);border-color:var(--key);color:#fff;position:relative}",
".year{font-size:22px}details.pick{margin:0 0 16px}summary{cursor:pointer;color:var(--key)}.pick div,.row{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-top:10px}",
".title{font-size:24px;font-weight:700;margin-bottom:14px}.empty{padding:24px 0}",
".notice{border:1px solid var(--rule2);background:var(--head);padding:12px 14px;margin-bottom:12px;display:flex;flex-wrap:wrap;gap:10px;align-items:center;justify-content:space-between}",
".set{display:grid;grid-template-columns:1fr 1fr;gap:0 44px;align-items:start}.set .wide{grid-column:1/-1}",
".item,.mem{display:flex;gap:8px;align-items:center;padding:5px 0;border-bottom:1px solid var(--rule)}.item input{flex:1}.tag{font-size:15px;color:var(--mute)}.mem{flex-wrap:wrap}.mem b{min-width:96px}.mem .tag{min-width:52px}.mem code{font-family:inherit;font-size:18px;font-variant-numeric:tabular-nums}",
".set section>h2{border-bottom:2px solid var(--rule2);padding-bottom:6px;margin-bottom:4px}",
"textarea{width:100%;min-height:110px;margin-top:10px;display:block}.no-n{width:24px;color:var(--mute);text-align:right;font-size:15px}.item .way,.item .up{width:auto;min-height:36px;padding:2px 8px}",
"#login{position:fixed;inset:0;background:#fff;display:grid;place-items:start center;padding:14vh 20px 20px;z-index:8;overflow:auto}",
".gate{width:min(380px,100%)}.brand{font-size:17px;border-bottom:3px double var(--rule2);padding-bottom:12px;margin-bottom:22px}.brand b{display:block;font-size:30px;line-height:1.3}",
"#login h2{font-size:18px}.stage{color:var(--key);font-size:15px}#login label{display:block;margin:12px 0 4px}#login input{width:100%;height:48px;font-size:18px}#login .pin{font-size:26px;letter-spacing:.12em;height:56px;font-variant-numeric:tabular-nums}",
"#login form button{width:100%;min-height:46px;margin-top:10px}#login details{margin-top:14px}.two{display:flex;gap:8px}",
".spin.stop{color:var(--bad)}",
"#toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:var(--ink);color:#fff;padding:10px 16px;display:flex;gap:14px;align-items:center;max-width:92vw;width:max-content;z-index:9}#toast button{background:none;color:#fff;border-color:#888}",
"#warn{color:var(--bad);border-bottom:1px solid var(--bad);padding:10px 20px;text-align:center;font-weight:700}",
"dialog{border:1px solid var(--ink);padding:22px;width:min(380px,calc(100vw - 40px));color:var(--ink)}dialog::backdrop{background:#0006}dialog p{margin-bottom:16px}dialog input{width:100%;height:50px;font-size:22px;margin-bottom:14px}dialog div{display:flex;gap:8px;justify-content:flex-end}",
"@media(max-width:900px){.cols,.set{grid-template-columns:minmax(0,1fr);gap:0}}",
"@media screen and (max-width:700px){",
" input,select,textarea{font-size:16px}.bar{padding:0 14px;flex-wrap:wrap;gap:0 14px}h1{font-size:16px;padding-top:8px}.who{padding-top:8px;gap:8px;font-size:14px}.who button{min-height:32px;padding:2px 10px}#myname{display:none}nav{width:100%;gap:0}nav button{flex:1;min-height:44px}",
" main{padding:14px 14px 50px}.top>.gap{display:none}.top .day{flex:1;text-align:center}.day strong{font-size:23px}.sumline{width:100%;display:flex;flex-wrap:wrap;align-items:baseline;justify-content:space-between;text-align:left}.top .side{width:100%;display:flex;gap:6px}.side button{flex:1}",
" .seg{width:100%}.seg button{flex:1;padding:5px 4px}",
" .tbl th,.tbl td{padding:8px 6px;font-size:15px}.tbl tr>:first-child{position:sticky;left:0;background:#fff}.tbl tr>:last-child{position:sticky;right:0;background:#fff}",
" main{padding-left:8px;padding-right:8px}.ledger{min-width:calc(78px + var(--n)*73px)}.ledger .c-name{width:78px}.st,select.st{display:block;width:auto;font-size:13px;line-height:1.25;letter-spacing:-.04em}select.st{min-height:28px;padding:0;width:100%}.ledger .mtxt{padding-left:0}.ledger .in .mtxt{padding-left:4px}.ledger .c-name .st{font-size:14px}.ledger th,.ledger td{padding:0 4px}.ledger thead th{font-size:16px;white-space:normal;line-height:1.2}",
" .ledger tr:not(.grp):not(.more)>:first-child{position:sticky;left:0;background:#fff;z-index:1}.ledger td.in input{padding:0 3px;font-size:16px;letter-spacing:-.055em}.ledger .pname{font-size:16px;padding:4px 0}.pname+.mtxt{margin-top:-2px}.in .mtxt{padding:0 4px 5px}.mtxt{white-space:normal;overflow-wrap:anywhere;word-break:normal;font-size:13px}",
" .ledger .sub>*{font-size:15px;letter-spacing:-.03em}.ledger tfoot th,.ledger tfoot td{font-size:16px;letter-spacing:-.04em}.who1{flex-direction:column;align-items:stretch}.who1 input{flex:none}.dots{min-height:26px;text-align:left;padding:0 4px}",
" .under{grid-template-columns:minmax(0,1fr);gap:0}.calc{max-width:none}.opts{font-size:15px;gap:0 14px}",
" .more td{width:100%}.more .memo{width:210px}.item .up{padding:2px 6px}}",
"@media print{@page{margin:12mm}body{font-size:11px}header,#login,.noprint,#toast,#warn,.more,.add{display:none!important}main{padding:0;max-width:none}section{margin-bottom:14px}.cols{display:block}.scroll{overflow:visible}th,td,.ledger th,.ledger td{padding:1px 6px;height:20px!important;font-size:11px!important}.memo-y p,.calc dl div{padding:1px 0}.ledger td.in input{height:20px;padding:0 6px;font-size:11px}.ledger .pname{min-height:0;font-size:11px}.pname+.mtxt{margin-top:0}.ledger .grp th{height:20px;padding:4px 0 0}.under{grid-template-columns:1fr 1fr;gap:24px}.calc dd,.calc .last dd,.memo-y{font-size:11px}.memo-y{border:1px solid #999;padding:8px}.memo-y small{font-size:10px}.dots{display:none}.st,.ledger .c-name .st{width:72px;font-size:10px}select.st{appearance:none;min-height:0;padding:0;width:72px}.ledger .mtxt,.ledger .in .mtxt{padding-left:72px}input{border:0!important;padding:0!important;min-height:0;font-size:11px}.day{padding:0}.mtxt{font-size:9px;padding:0}tr{break-inside:avoid}}",
"</style>",
"</head>",
"<body>",
"<div id=\"warn\" role=\"alert\" hidden></div>",
"<header><div class=\"bar\"><h1>희망교회 헌금 장부</h1>",
"<nav><button data-view=\"week\">주간 장부</button><button data-view=\"period\">기간 조회</button><button data-view=\"roster\">명단</button><button data-view=\"settings\">설정</button></nav>",
"<div class=\"who\" id=\"me\" hidden><span id=\"myname\"></span><span id=\"sync\" role=\"status\"></span><button id=\"logout\">나가기</button></div></div></header>",
"<main id=\"app\"></main>",
"<div id=\"login\" hidden><div class=\"gate\"><p class=\"brand\">희망교회<b>헌금 장부</b></p>",
"<div id=\"wait\"><p class=\"spin\" id=\"wait-msg\" role=\"status\">장부를 여는 중입니다</p></div>",
"<form id=\"reg\" hidden><p class=\"stage\">관리자 등록 1 / 2</p><h2>구글 아이디를 입력하세요</h2><p class=\"note\">재정위원 한 분만, 처음 한 번 등록합니다.</p><label for=\"reg-name\">이름</label><input id=\"reg-name\" required maxlength=\"20\"><label for=\"reg-mail\">구글 아이디 (Gmail 주소)</label><input id=\"reg-mail\" type=\"email\" placeholder=\"example@gmail.com\" autocomplete=\"email\" required><button class=\"main\">확인 번호 받기</button><p class=\"msg no\" role=\"alert\"></p></form>",
"<form id=\"conf\" hidden><p class=\"stage\">관리자 등록 2 / 2</p><h2>메일로 온 번호를 입력하세요</h2><p class=\"note\" id=\"conf-to\"></p><label for=\"conf-code\">번호 8자리</label><input id=\"conf-code\" class=\"pin\" inputmode=\"numeric\" autocomplete=\"one-time-code\" maxlength=\"12\" placeholder=\"········\" required><button class=\"main\">관리자로 등록</button><p class=\"msg no\" role=\"alert\"></p>",
"<details><summary>메일이 안 오나요?</summary><p class=\"note\">스팸함과 프로모션함을 먼저 확인하세요. 주소가 틀렸으면 다시 입력하면 됩니다. 여러 번 받아도 번호는 같습니다.</p></details><div class=\"two\"><button type=\"button\" id=\"again\">메일 다시 받기</button><button type=\"button\" id=\"conf-back\">주소 고치기</button></div></form>",
"<form id=\"signin\" hidden><h2>접속 코드를 입력하세요</h2><label for=\"code\">숫자 7~8자리</label><input id=\"code\" class=\"pin\" inputmode=\"numeric\" autocomplete=\"off\" maxlength=\"12\" required><button class=\"main\">들어가기</button><p class=\"msg no\" id=\"login-msg\" role=\"alert\"></p><button type=\"button\" class=\"text\" id=\"forgot\">관리자 코드를 잊었어요</button></form></div></div>",
"<dialog id=\"ask\"><p></p><input id=\"ask-num\" inputmode=\"numeric\" maxlength=\"8\" autocomplete=\"off\" aria-label=\"새 코드\" hidden><div><button value=\"no\">취소</button><button value=\"yes\" class=\"main\"></button></div></dialog>",
"<div id=\"toast\" role=\"status\" hidden></div>",
"<script>",
"'use strict';",
"const KEY='church-offering-v1';",
"const API=1; // Code.gs의 API와 같아야 자동으로 반영된다. 서버도 함께 바꿀 때만 둘 다 올린다",
"const CLAIMED=null; // 서버가 페이지를 보낼 때 true/false로 채운다",
"const SHARED=!!window.google?.script?.run; // Apps Script로 열면 공용 장부, 파일로 열면 이 기기 전용",
"const $=(s,r=document)=>r.querySelector(s), $$=(s,r=document)=>[...r.querySelectorAll(s)];",
"const esc=s=>String(s??'').replace(/[&<>\"']/g,c=>'&#'+c.charCodeAt(0)+';');",
"const won=n=>(n||0).toLocaleString('ko-KR');",
"const uid=()=>'x'+Date.now().toString(36)+Math.random().toString(36).slice(2,8);",
"const clone=o=>JSON.parse(JSON.stringify(o));",
"const pad=n=>String(n).padStart(2,'0');",
"const iso=d=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;",
"const toDate=s=>{const[y,m,d]=s.split('-').map(Number);return new Date(y,m-1,d)};",
"const shift=(s,n)=>{const d=toDate(s);d.setDate(d.getDate()+n);return iso(d)};",
"const nice=s=>{const d=toDate(s);return `${d.getFullYear()}년 ${d.getMonth()+1}월 ${d.getDate()}일 (${'일월화수목금토'[d.getDay()]})`};",
"const isDate=s=>/^\\d{4}-\\d\\d-\\d\\d$/.test(s)&&iso(toDate(s))===s;",
"",
"const DEFAULT={version:1,lastBackup:null,thousand:false,",
" sites:[{id:'main',name:'희망교회'},{id:'daejeon',name:'대전 지성전'},{id:'gwangyang',name:'광양'}],",
" types:[{id:'tithe',name:'십일조'},{id:'thanks',name:'감사헌금'},{id:'worship',name:'예배헌금'},",
"  {id:'easter',name:'부활절',special:true},{id:'maekchu',name:'맥추감사절',special:true},{id:'harvest',name:'추수감사절',special:true},{id:'xmas',name:'성탄절',special:true}],",
" members:[],weeks:{}};",
"",
"// 불러온 파일을 앱이 아는 형태로만 정리한다. 맞지 않으면 예외를 던져 기존 자료를 지킨다.",
"function clean(d){",
" const fail=m=>{throw Error(m)};",
" if(!d||d.version!==1||!Array.isArray(d.sites)||!d.sites.length||!Array.isArray(d.types)||!d.types.length||!d.weeks||typeof d.weeks!=='object')fail('헌금 장부 백업 파일이 아닙니다.');",
" const id=v=>/^[\\w-]+$/.test(v)&&!(v in {})?v:fail('백업 파일의 항목 정보가 손상되었습니다.');",
" const amt=v=>Number.isSafeInteger(v)&&v>=0?v:fail('백업 파일에 잘못된 금액이 있습니다.');",
" const o={version:1,lastBackup:isDate(d.lastBackup||'')?d.lastBackup:null,thousand:!!d.thousand,",
"  sites:d.sites.map(s=>({id:id(s.id),name:String(s.name)})),types:d.types.map(t=>({id:id(t.id),name:String(t.name),special:!!t.special})),weeks:{}};",
" const seen=new Set(),keep=(v,w)=>{v=/^[\\w-]{1,40}$/.test(v||'')&&!seen.has(w+v)?v:uid();seen.add(w+v);return v}; // 같은 사람의 줄은 매주 같은 번호를 쓴다",
" const S=new Set(o.sites.map(s=>s.id)),T=new Set(o.types.map(t=>t.id));",
" o.members=(d.members||[]).map((m,i)=>{if(!S.has(m.site))fail('백업 파일에 알 수 없는 장소가 있습니다.');return{id:keep(m.id,'m'),site:m.site,name:String(m.name||''),method:m.method==='bank'?'bank':'cash',ord:Number.isFinite(m.ord)?m.ord:i+1}}).sort((a,b)=>a.ord-b.ord);",
" for(const[k,w]of Object.entries(d.weeks)){",
"  if(!isDate(k))fail('백업 파일에 잘못된 날짜가 있습니다.');",
"  o.weeks[k]={extra:(w.extra||[]).filter(t=>T.has(t)),counted:w.counted==null?null:amt(w.counted),",
"   expenses:(w.expenses||[]).map(e=>({id:keep(e.id,k+'e'),memo:String(e.memo||''),amount:amt(e.amount||0)})),",
"   rows:(w.rows||[]).map(r=>{if(!S.has(r.site))fail('백업 파일에 알 수 없는 장소가 있습니다.');",
"    const a={};for(const[t,v]of Object.entries(r.amounts||{})){if(!T.has(t))fail('백업 파일에 알 수 없는 헌금 종류가 있습니다.');if(amt(v))a[t]=v}",
"    return{id:keep(r.id,k),site:r.site,name:String(r.name||''),method:r.method==='bank'?'bank':'cash',memo:String(r.memo||''),amounts:a}})};",
" }",
" return o;",
"}",
"function warn(m){const w=$('#warn');w.textContent=m;w.hidden=!m}",
"let locked=false;",
"function load(){",
" if(SHARED)return clone(DEFAULT);",
" let raw;try{raw=localStorage.getItem(KEY)}catch{warn('이 화면에서는 저장할 수 없습니다. 파일을 내려받아 크롬이나 엣지에서 여세요.');return clone(DEFAULT)}",
" if(!raw)return clone(DEFAULT);",
" try{return clean(JSON.parse(raw))}catch{locked=true;warn('저장된 장부를 읽지 못했습니다. 기존 자료를 지키기 위해 저장을 멈췄습니다. 설정·백업에서 백업 파일을 불러오세요.');return clone(DEFAULT)}",
"}",
"function save(){",
" if(locked)return;",
" if(SHARED)return queue();",
" try{localStorage.setItem(KEY,JSON.stringify(S))}catch{warn('저장하지 못했습니다. 지금 설정·백업에서 백업 파일을 저장하세요.')}",
"}",
"let S=load(),view='week',role='',mates=null,newMate={name:'',role:'재정'};",
"const lastSunday=()=>{const d=new Date();d.setDate(d.getDate()-d.getDay());return iso(d)};",
"let day=lastSunday(), range=null, who='', ptab='sum';",
"const open=new Set(); // 자세히 펼친 줄",
"const blank=()=>({extra:[],rows:[],expenses:[],counted:null});",
"const peek=()=>S.weeks[day]||blank();",
"const at=d=>S.weeks[d]||(S.weeks[d]=blank()),week=()=>at(day);",
"const rowSum=r=>Object.values(r.amounts).reduce((a,b)=>a+b,0);",
"const typesFor=rows=>{const used=new Set(rows.flatMap(r=>Object.keys(r.amounts)));return S.types.filter(t=>!t.special||used.has(t.id))};",
"const weekTypes=()=>{const w=peek(),v=new Set(typesFor(w.rows).map(t=>t.id));return S.types.filter(t=>v.has(t.id)||w.extra.includes(t.id))};",
"function tally(rows){",
" const m={},col={};let total=0,bank=0;for(const s of S.sites)m[s.id]={sum:0};",
" for(const r of rows)for(const[t,v]of Object.entries(r.amounts)){m[r.site][t]=(m[r.site][t]||0)+v;m[r.site].sum+=v;col[t]=(col[t]||0)+v;total+=v;if(r.method==='bank')bank+=v}",
" return{m,col,total,bank,cash:total-bank};",
"}",
"const dayName=s=>{const d=toDate(s);return `${d.getMonth()+1}월 ${d.getDate()}일 ${d.getDay()?'일월화수목금토'[d.getDay()]+'요일':'주일'}`};",
"// 확인 창. 확인을 누르면 true",
"const ask=(msg,yes,danger,num)=>new Promise(ok=>{const d=$('#ask'),b=$$('button',d);$('p',d).textContent=msg;const i=$('#ask-num');i.hidden=!num;i.value='';i.oninput=()=>i.value=i.value.replace(/\\D/g,'');i.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();b[1].click()}};b[1].textContent=yes;b[1].classList.toggle('danger',!!danger);d.returnValue='';b.forEach(x=>x.onclick=()=>d.close(x.value));d.onclose=()=>{ok(d.returnValue==='yes'&&(num?i.value:true));i.value=''};d.showModal()});",
"let toastTimer;",
"function toast(msg,undo){",
" const t=$('#toast');t.innerHTML=`<span>${esc(msg)}</span>`;",
" if(undo){const b=document.createElement('button');b.textContent='되돌리기';b.onclick=()=>{undo();save();t.hidden=true;render()};t.append(b)}",
" t.hidden=false;clearTimeout(toastTimer);toastTimer=setTimeout(()=>t.hidden=true,undo?8000:3500);",
"}",
"const cell=(v,c='')=>`<td class=\"n ${c} ${v?'':'zero'}\">${v?won(v):'-'}</td>`;",
"function matrix(rows,types){",
" const x=tally(rows);",
" return `<div class=\"scroll\"><table class=\"tbl\"><thead><tr><th>장소</th>${types.map(t=>`<th class=\"n\">${esc(t.name)}</th>`).join('')}<th class=\"n\">소합계</th></tr></thead>",
" <tbody>${S.sites.map(s=>`<tr><th>${esc(s.name)}</th>${types.map(t=>cell(x.m[s.id][t.id])).join('')}<td class=\"n\"><b>${won(x.m[s.id].sum)}</b></td></tr>`).join('')}</tbody>",
" <tfoot><tr><th>전체 합계</th>${types.map(t=>cell(x.col[t.id])).join('')}<td class=\"n grand\">${won(x.total)}</td></tr></tfoot></table></div>`;",
"}",
"const moneyText=(v,edit)=>!v?'':edit&&S.thousand?String(v/1000):won(v);",
"function parseMoney(s){",
" s=s.replace(/[,\\s원]/g,'');if(!s)return 0;",
" if(!(S.thousand?/^\\d+(\\.\\d{1,3})?$/:/^\\d+$/).test(s))return null;",
" const n=S.thousand?Math.round(Number(s)*1000):Number(s);return n<=1e11?n:null;",
"}",
"",
"// 그 주 장소의 줄. 명단 순서대로 나오고, 아직 금액이 없는 사람은 빈 줄로만 보여준다(저장하지 않음)",
"const asRow=m=>({id:m.id,site:m.site,name:m.name,method:m.method,memo:'',amounts:{},member:true});",
"const inRoster=r=>S.members.some(m=>m.id===r.id);",
"function lines(site){",
" const all=peek().rows,rest=all.filter(r=>r.site===site),out=[];",
" for(const m of S.members)if(m.site===site&&m.name){",
"  let i=rest.findIndex(r=>r.id===m.id);if(i<0)i=rest.findIndex(r=>r.name===m.name&&!inRoster(r));",
"  if(i>=0)out.push(rest.splice(i,1)[0]);else if(!all.some(r=>r.id===m.id))out.push(asRow(m));",
" }",
" return[...out,...rest];",
"}",
"const findRow=id=>peek().rows.find(r=>r.id===id);",
"function rowOf(id){let r=findRow(id);if(!r){const{member,...n}=asRow(S.members.find(m=>m.id===id));week().rows.push(r=n)}return r}",
"function renderWeek(){",
" const w=peek(),types=weekTypes(),specials=S.types.filter(t=>t.special);",
" const names=[...new Set(Object.values(S.weeks).flatMap(w=>w.rows.map(r=>r.name)).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'ko'));",
" const cols=types.length+1,place=id=>`<span class=\"st\">${esc(S.sites.find(s=>s.id===id).name)}</span>`;",
" const line=r=>{const fixed=r.member||S.members.some(m=>m.id===r.id||(m.site===r.site&&m.name===r.name)),up=open.has(r.id);return `<tr class=\"r\" data-row=\"${r.id}\"><td class=\"${fixed?'':'in'}\">${fixed?`<button class=\"pname\" data-act=\"more\" aria-expanded=\"${up}\">${place(r.site)}<span class=\"nm\">${esc(r.name)}</span></button>`:`<div class=\"who1\"><select class=\"st\" data-f=\"site\" aria-label=\"장소\">${S.sites.map(x=>`<option value=\"${x.id}\" ${x.id===r.site?'selected':''}>${esc(x.name)}</option>`).join('')}</select><input class=\"name\" data-f=\"name\" list=\"names\" value=\"${esc(r.name)}\" placeholder=\"이름\" aria-label=\"이름\"><button class=\"dots noprint\" data-act=\"more\" aria-expanded=\"${up}\" aria-label=\"이체, 메모, 삭제\">⋯</button></div>`}<span class=\"mtxt\"></span></td>",
" ${types.map(t=>`<td class=\"in a\"><input class=\"amt money\" data-t=\"${t.id}\" inputmode=\"decimal\" value=\"${moneyText(r.amounts[t.id])}\" aria-label=\"${esc(r.name)} ${esc(t.name)}\"></td>`).join('')}</tr>",
" ${up?`<tr class=\"more\" data-row=\"${r.id}\"><td colspan=\"${cols}\"><div><button class=\"way ${r.method}\" data-act=\"way\">${r.method==='bank'?'현금으로 바꾸기':'계좌이체로 바꾸기'}</button><label>메모 <input class=\"memo\" data-f=\"memo\" value=\"${esc(r.memo)}\" placeholder=\"예: 12/25\"></label>${fixed?'':`<button data-act=\"enroll\">명단에 넣기</button>`}<button class=\"danger\" data-act=\"delrow\">${fixed?'이번 주 금액 지우기':'이 줄 삭제'}</button><button data-act=\"more\">닫기</button></div></td></tr>`:''}`};",
" // 종이 순서: 본 교회 현금 → 계 → 본 교회 이체 → 다른 장소 → 합계",
" const part=(s,way)=>{const l=lines(s.id).filter(r=>!way||r.method===way),bank=way==='bank';return `<tbody data-site=\"${s.id}\" data-way=\"${way||''}\"><tr class=\"grp\"><th colspan=\"${cols}\"><div><b>${esc(s.name)}${bank?' 계좌이체':''}</b><button class=\"text noprint\" data-act=\"addrow\">+ ${bank?'이체':'이름'} 적기</button></div></th></tr>${l.map(line).join('')}${l.length&&!bank?`<tr class=\"sub\"><th>${place(s.id)}계</th>${types.map(t=>`<td class=\"n\" data-sub=\"${t.id}\"></td>`).join('')}</tr>`:''}</tbody>`};",
" const d=toDate(day);",
" $('#app').innerHTML=`<div class=\"top\"><button class=\"step noprint\" data-act=\"move\" data-n=\"-7\" aria-label=\"지난주\">‹</button><label class=\"day\"><strong>${d.getMonth()+1}/${d.getDate()}</strong><small>${day.slice(0,4)}년 ${dayName(day).split(' ').pop()}</small><input class=\"noprint\" type=\"date\" id=\"day\" value=\"${day}\" aria-label=\"장부 날짜 고르기\"></label><button class=\"step noprint\" data-act=\"move\" data-n=\"7\" aria-label=\"다음 주\">›</button>",
" ${day===lastSunday()?'':'<button class=\"noprint\" data-act=\"today\">이번 주</button>'}</div>",
" <div class=\"opts noprint\"><span>절기헌금</span>${specials.map(t=>`<label><input type=\"checkbox\" data-extra=\"${t.id}\" ${types.includes(t)?'checked':''}>${esc(t.name)}</label>`).join('')}<span class=\"gap\"></span><label><input type=\"checkbox\" id=\"thousand\" ${S.thousand?'checked':''}>천 원 단위로 적기 (10 → 10,000)</label><button data-act=\"print\">인쇄</button></div>",
" ${S.members.length?'':'<div class=\"notice noprint\"><span>명단에 이름을 넣어두면 매주 이 장부에 이름이 미리 적혀 나옵니다.</span><button class=\"main\" data-act=\"goroster\">명단 만들기</button></div>'}",
" <datalist id=\"names\">${names.map(n=>`<option value=\"${esc(n)}\">`).join('')}</datalist>",
" <section><div class=\"scroll\"><table class=\"ledger\" style=\"--n:${types.length}\"><thead><tr><th class=\"c-name\"><span class=\"st\">장소</span>이름</th>${types.map(t=>`<th>${esc(t.name)}</th>`).join('')}</tr></thead>",
" ${part(S.sites[0],'cash')}${part(S.sites[0],'bank')}${S.sites.slice(1).map(s=>part(s)).join('')}",
" <tfoot><tr><th>합계</th>${types.map(t=>`<td class=\"n\"><span data-col=\"${t.id}\"></span></td>`).join('')}</tr></tfoot></table></div><p class=\"note noprint\" style=\"margin-top:8px\">이름을 누르면 계좌이체로 바꾸거나 메모를 적을 수 있습니다.</p></section>",
" <div class=\"under\"><section class=\"calc\"><h2>현금 계산</h2><dl><div><dt>전체 합계</dt><dd id=\"total\"></dd></div><div><dt>현금 지출</dt><dd id=\"c-exp\"></dd></div></dl>",
" ${w.expenses.map(e=>`<div class=\"exp\" data-exp=\"${e.id}\"><input data-f=\"memo\" value=\"${esc(e.memo)}\" placeholder=\"지출 내역\" aria-label=\"지출 내역\"><input class=\"money\" data-f=\"amount\" inputmode=\"decimal\" value=\"${moneyText(e.amount)}\" placeholder=\"금액\" aria-label=\"지출 금액\"><button class=\"noprint\" data-act=\"delexp\" aria-label=\"지출 삭제\">×</button></div>`).join('')}",
" <button class=\"text noprint\" data-act=\"addexp\">+ 현금 지출 적기</button>",
" <dl><div class=\"sum\"><dt>지출 뺀 금액</dt><dd id=\"c-rest\"></dd></div><div><dt>계좌이체</dt><dd id=\"c-bank\"></dd></div><div class=\"sum last\"><dt>남아야 할 현금</dt><dd id=\"c-left\"></dd></div><div><dt><label for=\"counted\">실제로 센 현금</label></dt><dd><input id=\"counted\" class=\"money\" inputmode=\"decimal\" value=\"${w.counted==null?'':w.counted?moneyText(w.counted):'0'}\"></dd></div></dl><p class=\"msg\" id=\"c-msg\" role=\"status\"></p></section>",
" <section class=\"memo-y\" id=\"banks\"></section></div>",
" <section><h2>장소별 합계</h2><div id=\"sum\"></div></section>`;",
" refresh();",
"}",
"function refresh(){",
" const w=peek(),x=tally(w.rows),exp=w.expenses.reduce((a,e)=>a+e.amount,0),left=x.cash-exp;",
" $('#total').textContent=won(x.total);",
" $('#sum').innerHTML=matrix(w.rows,weekTypes());",
" $$('tbody[data-site]').forEach(b=>{const c=$$('[data-sub]',b);if(!c.length)return;const s=tally(w.rows.filter(r=>r.site===b.dataset.site&&(!b.dataset.way||r.method===b.dataset.way))).col;c.forEach(c=>c.textContent=s[c.dataset.sub]?won(s[c.dataset.sub]):'')});",
" $$('[data-col]').forEach(c=>c.textContent=won(x.col[c.dataset.col]));",
" $$('tr.r').forEach(tr=>{const r=findRow(tr.dataset.row)||S.members.find(m=>m.id===tr.dataset.row);$('.mtxt',tr).textContent=[r.method==='bank'&&!tr.closest('tbody').dataset.way?'이체':'',r.memo].filter(Boolean).join(' ')});",
" const paid=w.rows.filter(r=>r.method==='bank'&&rowSum(r));$('#banks').hidden=!paid.length;",
" $('#banks').innerHTML=`<h2>계좌이체</h2>${paid.map(r=>`<p><span><small>${esc(S.sites.find(s=>s.id===r.site).name)}</small> ${esc(r.name||'이름 없음')} <small>${esc([S.types.filter(t=>r.amounts[t.id]).map(t=>t.name).join('·'),r.memo].filter(Boolean).join(', '))}</small></span>${won(rowSum(r))}</p>`).join('')}<p class=\"t\"><span>계</span>${won(x.bank)}</p>`;",
" for(const[k,v]of Object.entries({rest:x.total-exp,bank:x.bank?-x.bank:0,exp:exp?-exp:0,left}))$('#c-'+k).textContent=won(v);",
" const m=$('#c-msg'),d=w.counted==null?null:w.counted-left;",
" m.className='msg '+(d===0?'ok':'no');m.textContent=d==null?'':d===0?'장부와 현금이 맞습니다.':`현금이 장부보다 ${won(Math.abs(d))}원 ${d>0?'많습니다':'적습니다'}.`;",
"}",
"// ---- 명단",
"const strays=()=>{const have=new Set(S.members.map(m=>m.site+'|'+m.name)),out=new Map();for(const d of Object.keys(S.weeks).sort())for(const r of S.weeks[d].rows){const k=r.site+'|'+r.name;if(r.name&&!have.has(k)&&!inRoster(r))out.set(k,{site:r.site,name:r.name,method:r.method})}return[...out.values()]};",
"function enroll(list){let ord=Math.max(0,...S.members.map(m=>m.ord)),n=0;for(const p of list){const name=p.name.trim().slice(0,40);if(!name||S.members.some(m=>m.site===p.site&&m.name===name))continue;S.members.push({id:uid(),site:p.site,name,method:p.method||'cash',ord:++ord});n++}save();return n}",
"const draft={}; // 붙여 넣던 이름",
"function renderRoster(){",
" const old=strays();",
" $('#app').innerHTML=`<p class=\"title\">명단</p><p class=\"note\" style=\"margin-bottom:16px\">여기 있는 이름이 매주 장부에 이 순서대로 미리 적혀 나옵니다. 이름을 고치면 앞으로 적는 장부부터 바뀌고, 지난 기록은 그대로입니다.</p>",
" ${old.length?`<div class=\"notice\"><span>장부에 적었지만 명단에 없는 이름이 ${old.length}명 있습니다: ${esc(old.slice(0,6).map(p=>p.name).join(', '))}${old.length>6?' 등':''}</span><button class=\"main\" data-act=\"takeall\">모두 명단에 넣기</button></div>`:''}",
" <div class=\"set\">${S.sites.map(s=>{const l=S.members.filter(m=>m.site===s.id);return `<section><h2>${esc(s.name)} ${l.length}명</h2>${l.map((m,i)=>`<div class=\"item\" data-kind=\"members\" data-id=\"${m.id}\"><span class=\"no-n\">${i+1}</span><input type=\"text\" value=\"${esc(m.name)}\" aria-label=\"이름\"><button class=\"way ${m.method}\" data-act=\"mway\" aria-label=\"평소 방법 ${m.method==='bank'?'이체':'현금'}, 누르면 바뀝니다\">${m.method==='bank'?'이체':'현금'}</button><button class=\"up\" data-act=\"mup\" ${i?'':'disabled'} aria-label=\"${esc(m.name)} 위로\">▲</button><button class=\"danger\" data-act=\"mdel\">삭제</button></div>`).join('')}",
" <textarea id=\"names-${s.id}\" data-names=\"${s.id}\" placeholder=\"한 줄에 한 명씩 적으세요\" aria-label=\"${esc(s.name)}에 넣을 이름\">${esc(draft[s.id]||'')}</textarea><div class=\"row\"><button class=\"main\" data-act=\"madd\" data-site=\"${s.id}\">${esc(s.name)} 명단에 넣기</button></div></section>`}).join('')}</div>`;",
"}",
"",
"const span=(y,a,b)=>[`${y}-${pad(a)}-01`,iso(new Date(y,b,0))];",
"const same=(a,b)=>a.join()===b.join();",
"const daysIn=()=>Object.keys(S.weeks).filter(d=>d>=range[0]&&d<=range[1]&&S.weeks[d].rows.some(rowSum)).sort();",
"function renderPeriod(){",
" range=range||span(+day.slice(0,4),1,12);",
" const days=daysIn(),rows=days.flatMap(d=>S.weeks[d].rows),types=typesFor(rows),x=tally(rows),Y=+range[0].slice(0,4);",
" const people={};for(const r of rows){if(!rowSum(r))continue;const k=JSON.stringify([r.site,r.name]);(people[k]=people[k]||{site:r.site,name:r.name,rows:[]}).rows.push(r)}",
" const list=Object.values(people).map(p=>({...p,t:tally(p.rows)})).sort((a,b)=>a.name.localeCompare(b.name,'ko'));",
" const months=Array.from({length:12},(_,i)=>i+1),label=same(range,span(Y,1,12))?`${Y}년 전체`:[1,2,3,4].filter(q=>same(range,span(Y,q*3-2,q*3))).map(q=>`${Y}년 ${q}분기 (${q*3-2}~${q*3}월)`)[0]||months.filter(m=>same(range,span(Y,m,m))).map(m=>`${Y}년 ${m}월`)[0]||`${nice(range[0])} ~ ${nice(range[1])}`;",
" const go=(t,a,b,c='')=>`<button data-act=\"range\" data-y=\"${Y}\" data-a=\"${a}\" data-b=\"${b}\" class=\"${c||(same(range,span(Y,a,b))?'main':'')}\">${t}</button>`;",
" const part=(title,list)=>`<section data-p=\"sum\"><h2>${title}</h2><div class=\"scroll\"><table class=\"tbl\"><thead><tr><th>기간</th>${head}</tr></thead><tbody>${list.map(([t,a,b])=>{const[f,l]=span(Y,a,b),k=tally(days.filter(d=>d>=f&&d<=l).flatMap(d=>S.weeks[d].rows));return `<tr><td>${go(t,a,b,'text')}</td>${types.map(y=>cell(k.col[y.id])).join('')}<td class=\"n\"><b>${won(k.total)}</b></td></tr>`}).join('')}</tbody></table></div></section>`;",
" const inside=(a,b)=>{const[f,l]=span(Y,a,b);return f>=range[0]&&l<=range[1]},qs=[1,2,3,4].filter(q=>inside(q*3-2,q*3)).map(q=>[`${q}분기`,q*3-2,q*3]),ms=months.filter(m=>inside(m,m)).map(m=>[`${m}월`,m,m]);",
" const head=`${types.map(t=>`<th class=\"n\">${esc(t.name)}</th>`).join('')}<th class=\"n\">합계</th>`;",
" const custom=!/전체|분기|월$/.test(label);",
" $('#app').innerHTML=`<div class=\"top noprint\"><button class=\"step\" data-act=\"range\" data-y=\"${Y-1}\" data-a=\"1\" data-b=\"12\" aria-label=\"${Y-1}년\">‹</button><b class=\"year\">${Y}년</b><button class=\"step\" data-act=\"range\" data-y=\"${Y+1}\" data-a=\"1\" data-b=\"12\" aria-label=\"${Y+1}년\">›</button>",
" <span class=\"seg\">${go('1년 전체',1,12)}${[1,2,3,4].map(q=>go(q+'분기',q*3-2,q*3)).join('')}</span><span class=\"gap\"></span><span class=\"side\"><button data-act=\"csv\" ${rows.length?'':'disabled'}>엑셀로 저장</button> <button data-act=\"print\">인쇄</button></span></div>",
" <details class=\"pick noprint\" ${custom?'open':''}><summary>날짜 직접 고르기</summary><div><input type=\"date\" id=\"from\" value=\"${range[0]}\" aria-label=\"시작일\"> ~ <input type=\"date\" id=\"to\" value=\"${range[1]}\" aria-label=\"종료일\"></div></details>",
" <div class=\"top\"><p class=\"title\" style=\"margin:0\">${label}</p><span class=\"gap\"></span>${rows.length?`<p class=\"sumline\"><span style=\"display:inline\">전체 합계</span><b>${won(x.total)}</b></p>`:''}</div>",
" ${rows.length?`",
" <div class=\"top noprint\"><span class=\"seg\">${[['sum','합계'],['day','날짜별'],['who','개인별']].map(([k,l])=>`<button data-act=\"ptab\" data-k=\"${k}\" aria-pressed=\"${k===ptab}\">${l}</button>`).join('')}</span></div>",
" <section data-p=\"sum\"><h2>장소별 합계</h2>${matrix(rows,types)}</section>",
" ${qs.length>1?part('분기별 합계',qs):''}${ms.length>1?part('월별 합계',ms):''}",
" <section data-p=\"day\"><h2>날짜별 합계</h2><div class=\"scroll\"><table class=\"tbl\"><thead><tr><th>날짜</th>${head}</tr></thead><tbody>${days.map(d=>{const t=tally(S.weeks[d].rows);return `<tr><td><button class=\"text\" data-act=\"open\" data-d=\"${d}\">${dayName(d)}</button></td>${types.map(y=>cell(t.col[y.id])).join('')}<td class=\"n\"><b>${won(t.total)}</b></td></tr>`}).join('')}</tbody></table></div><p class=\"note noprint\">날짜를 누르면 그날 장부가 열립니다.</p></section>",
" <section data-p=\"who\"><h2>개인별 합계</h2><div class=\"row noprint\"><input id=\"who\" type=\"search\" placeholder=\"이름 찾기\" aria-label=\"이름 찾기\" value=\"${esc(who)}\"></div><div class=\"scroll\"><table class=\"tbl\"><thead><tr><th>장소·이름</th>${head}</tr></thead><tbody>${list.map(p=>`<tr data-person=\"${esc(p.name)}\"><td><span class=\"st\">${esc(S.sites.find(s=>s.id===p.site).name)}</span><b>${esc(p.name||'(이름 없음)')}</b></td>${types.map(y=>cell(p.t.col[y.id])).join('')}<td class=\"n\"><b>${won(p.t.total)}</b></td></tr>`).join('')}</tbody></table></div><p class=\"note\">장소와 이름이 같으면 한 사람으로 합칩니다.</p></section>`",
" :'<section class=\"empty\"><p><b>이 기간에 입력한 헌금이 없습니다.</b></p></section>'}`;",
" $$('[data-p]').forEach(s=>s.hidden=s.dataset.p!==ptab);",
" filterPeople();",
"}",
"const filterPeople=()=>$$('[data-person]').forEach(r=>r.hidden=!r.dataset.person.includes(who.trim()));",
"",
"function renderSettings(){",
" const li=(k,o)=>`<div class=\"item\" data-kind=\"${k}\" data-id=\"${o.id}\"><input type=\"text\" value=\"${esc(o.name)}\" aria-label=\"이름\">${k==='types'?`<span class=\"tag\">${o.special?'절기':'매주'}</span>`:''}<button class=\"danger\" data-act=\"delitem\">삭제</button></div>`;",
" $('#app').innerHTML=`<p class=\"title\">설정</p><div class=\"set\">${role==='관리자'?'<section id=\"team\" class=\"wide\"></section>':''}",
" <section><h2>장소</h2>${S.sites.map(o=>li('sites',o)).join('')}<div class=\"row\"><button data-act=\"additem\" data-kind=\"sites\">장소 추가</button></div></section>",
" <section><h2>헌금 종류</h2>${S.types.map(o=>li('types',o)).join('')}<div class=\"row\"><button data-act=\"additem\" data-kind=\"types\">매주 헌금 추가</button><button data-act=\"additem\" data-kind=\"types\" data-special=\"1\">절기헌금 추가</button></div></section>",
" <section class=\"wide\"><h2>백업</h2><p class=\"note\">${SHARED?'입력한 내용은 자동으로 저장되고 재정위원 모두에게 보입니다. 분기마다 백업 파일을 따로 보관하세요.':'입력한 내용은 이 브라우저에만 저장됩니다. 매주 백업 파일을 저장하세요. 다른 컴퓨터에서는 그 파일을 불러오면 됩니다.'} 백업 파일에는 교인 이름과 헌금액이 들어 있습니다.</p><p ${SHARED?'hidden':''}>마지막 백업: <b>${S.lastBackup?nice(S.lastBackup):'없음'}</b></p>",
" <div class=\"row\"><button class=\"main\" data-act=\"backup\">백업 파일 저장</button><button data-act=\"restore\">백업 파일 불러오기</button><input type=\"file\" id=\"file\" accept=\".json,application/json\" hidden></div></section></div>`;",
" if(role==='관리자')renderTeam();",
"}",
"function render(){",
" $$('nav button').forEach(b=>b.dataset.view===view?b.setAttribute('aria-current','page'):b.removeAttribute('aria-current'));",
" ({week:renderWeek,period:renderPeriod,roster:renderRoster,settings:renderSettings})[view]();",
"}",
"function download(name,text,type){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([text],{type}));a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}",
"function addRow(site,way){const r={id:uid(),site,name:'',method:way||'cash',memo:'',amounts:{}};week().rows.push(r);save();render();$(`[data-row=\"${r.id}\"] .name`).focus()}",
"",
"const ACT={",
" move(b){day=shift(day,+b.dataset.n);render()},",
" print(){window.print()},",
" addrow(b){const t=b.closest('tbody').dataset;addRow(t.site,t.way)},",
" goroster(){view='roster';render();scrollTo(0,0)},",
" today(){day=lastSunday();render()},",
" ptab(b){ptab=b.dataset.k;render()},",
" way(b){const id=b.closest('[data-row]').dataset.row,r=rowOf(id);r.method=r.method==='bank'?'cash':'bank';save();render();$(`.more[data-row=\"${id}\"] .way`).focus({preventScroll:true})},",
" enroll(b){const r=findRow(b.closest('[data-row]').dataset.row);if(!r.name.trim())return toast('이름을 먼저 적으세요.');r.name=r.name.trim();const n=enroll([r]);render();toast(n?`${r.name} 이름을 명단에 넣었습니다.`:'이미 명단에 있는 이름입니다.')},",
" madd(b){const s=b.dataset.site,n=enroll((draft[s]||'').split(/[\\n,]/).map(name=>({site:s,name})));if(!n)return toast('새로 넣을 이름이 없습니다.');draft[s]='';render();toast(`${n}명을 넣었습니다.`)},",
" takeall(){const n=enroll(strays());render();toast(`${n}명을 넣었습니다.`)},",
" mway(b){const m=S.members.find(m=>m.id===b.closest('.item').dataset.id);m.method=m.method==='bank'?'cash':'bank';save();render()},",
" mup(b){const m=S.members.find(m=>m.id===b.closest('.item').dataset.id),l=S.members.filter(x=>x.site===m.site),p=l[l.indexOf(m)-1];if(!p)return;[m.ord,p.ord]=[p.ord,m.ord];S.members.sort((a,b)=>a.ord-b.ord);save();render();$(`[data-id=\"${m.id}\"] .up`).focus({preventScroll:true})},",
" mdel(b){const m=S.members.find(m=>m.id===b.closest('.item').dataset.id);S.members=S.members.filter(x=>x!==m);save();render();toast(`${m.name} 이름을 명단에서 뺐습니다. 지난 기록은 남습니다.`,()=>{S.members.push(m);S.members.sort((a,b)=>a.ord-b.ord)})},",
" more(b){const id=b.closest('[data-row]').dataset.row;open.has(id)?open.delete(id):open.add(id);render();$(`tr.r[data-row=\"${id}\"] :is(.dots,.pname)`).focus({preventScroll:true})},",
" delrow(b){const d=day,w=week(),i=w.rows.findIndex(r=>r.id===b.closest('[data-row]').dataset.row);if(i<0)return toast('지울 금액이 없습니다.');const[r]=w.rows.splice(i,1);save();render();toast(`${r.name||'한 줄'} 삭제했습니다.`,()=>at(d).rows.splice(i,0,r))},",
" addexp(){week().expenses.push({id:uid(),memo:'',amount:0});save();render();$$('[data-exp] [data-f=memo]').pop().focus()},",
" delexp(b){const d=day,w=week(),i=w.expenses.findIndex(e=>e.id===b.closest('[data-exp]').dataset.exp),[e]=w.expenses.splice(i,1);save();render();toast('지출을 삭제했습니다.',()=>at(d).expenses.splice(i,0,e))},",
" range(b){range=span(+b.dataset.y,+b.dataset.a,+b.dataset.b);render();scrollTo(0,0)},",
" open(b){day=b.dataset.d;view='week';render();scrollTo(0,0)},",
" csv(){",
"  const q=v=>{v=String(v);if(/^[=+\\-@\\t\\r]/.test(v))v=\"'\"+v;return '\"'+v.replace(/\"/g,'\"\"')+'\"'};",
"  const days=daysIn(),types=typesFor(days.flatMap(d=>S.weeks[d].rows)),out=[['날짜','장소','이름',...types.map(t=>t.name),'합계','방법','메모']];",
"  for(const d of days)for(const s of S.sites)for(const r of S.weeks[d].rows)if(r.site===s.id&&rowSum(r))out.push([d,s.name,r.name,...types.map(t=>r.amounts[t.id]||0),rowSum(r),r.method==='bank'?'이체':'현금',r.memo]);",
"  download(`헌금내역_${range[0]}_${range[1]}.csv`,'\\ufeff'+out.map(r=>r.map(q).join(',')).join('\\r\\n'),'text/csv;charset=utf-8');",
" },",
" backup(){S.lastBackup=iso(new Date());save();download(`헌금장부_백업_${S.lastBackup}.json`,JSON.stringify(S,null,1),'application/json');render()},",
" restore(){$('#file').click()},",
" additem(b){const k=b.dataset.kind,o={id:uid(),name:k==='sites'?'새 장소':'새 헌금'};if(b.dataset.special)o.special=true;S[k].push(o);save();render();const i=$(`[data-id=\"${o.id}\"] input`);i.focus();i.select()},",
" delitem(b){",
"  const{kind:k,id}=b.closest('.item').dataset,all=Object.values(S.weeks).flatMap(w=>w.rows);",
"  if((k==='sites'&&S.members.some(m=>m.site===id))||all.some(r=>k==='sites'?r.site===id:r.amounts[id]))return toast('이미 장부에 쓰인 항목이라 삭제할 수 없습니다. 이름은 바꿀 수 있습니다.');",
"  if(S[k].length===1)return toast('하나는 남아 있어야 합니다.');",
"  const i=S[k].findIndex(o=>o.id===id),[o]=S[k].splice(i,1);save();render();toast(`${o.name} 삭제했습니다.`,()=>S[k].splice(i,0,o));",
" }};",
"document.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;if(b.dataset.view){view=b.dataset.view;if(view==='period')range=null;render()}else if(b.dataset.act)ACT[b.dataset.act](b)});",
"",
"function setMoney(el,v){",
" const tr=el.closest('[data-row]'),ex=el.closest('[data-exp]'),w=week();",
" if(tr){const id=tr.dataset.row,x=v?rowOf(id):findRow(id);if(!x)return;if(v)x.amounts[el.dataset.t]=v;else delete x.amounts[el.dataset.t];",
"  if(inRoster(x)&&!rowSum(x)&&!x.memo)w.rows.splice(w.rows.indexOf(x),1)}",
" else if(ex)w.expenses.find(e=>e.id===ex.dataset.exp).amount=v;",
" else w.counted=el.value.trim()===''?null:v;",
"}",
"function getMoney(el){const tr=el.closest('[data-row]'),ex=el.closest('[data-exp]'),w=peek();return tr?w.rows.find(r=>r.id===tr.dataset.row)?.amounts[el.dataset.t]:ex?w.expenses.find(e=>e.id===ex.dataset.exp)?.amount:w.counted}",
"document.addEventListener('input',e=>{",
" const el=e.target;if(el.dataset.names){draft[el.dataset.names]=el.value;return}",
" if(el.id==='who'){who=el.value;return filterPeople()}",
" if(el.matches('.money')){const v=parseMoney(el.value);el.setCustomValidity(v==null?'x':'');el.style.background=v==null?'var(--bad-soft)':'';if(v==null)return;setMoney(el,v);if(!S.thousand&&v&&el.selectionEnd===el.value.length)el.value=won(v);save();return refresh()}",
" const f=el.dataset.f;if(!f||el.tagName!=='INPUT')return;",
" const tr=el.closest('[data-row]'),w=week();",
" (tr?rowOf(tr.dataset.row):w.expenses.find(x=>x.id===el.closest('[data-exp]').dataset.exp))[f]=el.value;save();if(tr&&f==='memo')refresh();",
"});",
"document.addEventListener('focusin',e=>{const el=e.target;if(el.matches('.money')){if(S.thousand)el.value=moneyText(getMoney(el),true);el.select()}});",
"document.addEventListener('focusout',e=>{const el=e.target;if(!el.matches('.money')||!el.isConnected)return;",
" if(parseMoney(el.value)==null)toast('숫자로 읽을 수 없어 이전 금액으로 돌렸습니다.');",
" const v=getMoney(el);el.value=el.id==='counted'&&v===0?'0':moneyText(v);el.style.background='';el.setCustomValidity('')});",
"document.addEventListener('change',async e=>{",
" const el=e.target;",
" if(el.id==='day'){if(isDate(el.value)){day=el.value;render()}}",
" else if(el.id==='from'||el.id==='to'){const a=$('#from').value,b=$('#to').value;if(!isDate(a)||!isDate(b))return;if(a>b)return toast('시작일이 종료일보다 늦습니다.');range=[a,b];render()}",
" else if(el.id==='thousand'){S.thousand=el.checked;save()}",
" else if(el.dataset.extra){const t=el.dataset.extra,w=week();",
"  if(!el.checked&&w.rows.some(r=>r.amounts[t])){el.checked=true;return toast('금액이 입력된 항목입니다. 금액을 먼저 지우세요.')}",
"  w.extra=w.extra.filter(x=>x!==t);if(el.checked)w.extra.push(t);save();render()}",
" else if(el.tagName==='SELECT'&&el.dataset.f){week().rows.find(r=>r.id===el.closest('[data-row]').dataset.row)[el.dataset.f]=el.value;save();el.dataset.f==='site'?render():refresh()}",
" else if(el.closest('.item')){const d=el.closest('.item').dataset,o=S[d.kind].find(o=>o.id===d.id);if(el.value.trim()){o.name=el.value.trim();save()}else el.value=o.name}",
" else if(el.id==='file'&&el.files[0]){",
"  try{const n=clean(JSON.parse(await el.files[0].text())),old=S,was=locked,c=Object.keys(n.weeks).length;",
"   if(Object.keys(S.weeks).length&&!await ask(`${SHARED?'모든 위원이 보는 ':''}현재 장부를 백업 파일의 내용(${c}개 날짜)으로 바꿀까요?`,'바꾸기',true)){el.value='';return}",
"   S=n;locked=false;warn('');save();const last=Object.keys(S.weeks).sort().pop();if(last)day=last;view='week';render();toast(`${c}개 날짜의 장부를 불러왔습니다.`,was?null:()=>{S=old});",
"  }catch(x){el.value='';toast(x instanceof SyntaxError?'파일을 읽을 수 없습니다. 백업 파일인지 확인하세요.':x.message)}}",
"});",
"// Enter로 다음 칸 이동, 마지막 칸에서는 새 줄 추가",
"document.addEventListener('keydown',e=>{",
" const el=e.target,tr=el.closest?.('[data-row]');if(e.key!=='Enter'||e.isComposing||!tr||el.tagName!=='INPUT')return;",
" e.preventDefault();const c=$$('.name,.amt',tr),n=c[c.indexOf(el)+1];if(c.includes(el)&&n)return n.focus();",
" const all=$$('tr.r'),i=all.findIndex(x=>x.dataset.row===tr.dataset.row),body=tr.closest('tbody'),next=all[i+1];",
" if($('.name',all[i])&&next?.closest('tbody')!==body)return addRow(body.dataset.site,body.dataset.way);",
" next?$('.name,.amt',next).focus():el.blur();",
"});",
"// 위아래 화살표로 같은 칸의 윗줄, 아랫줄로 이동",
"document.addEventListener('keydown',e=>{",
" const el=e.target;if(!/^Arrow(Up|Down)$/.test(e.key)||!el.matches?.('.amt'))return;",
" const l=$$(`.amt[data-t=\"${el.dataset.t}\"]`),n=l[l.indexOf(el)+(e.key==='ArrowUp'?-1:1)];if(n){e.preventDefault();n.focus()}",
"});",
"addEventListener('storage',e=>{if(e.key===KEY){S=load();render()}});",
"",
"// ---- 공용 장부 (Apps Script) ----",
"// 장부를 줄 단위 항목(키 → JSON)으로 펼쳐 바뀐 항목만 주고받는다. base는 서버에서 마지막으로 확인한 내용이다.",
"const sorted=a=>Object.fromEntries(Object.keys(a).sort().map(k=>[k,a[k]]));",
"function flatten(d){",
" const m=new Map(),put=(k,o)=>m.set(k,JSON.stringify(o));",
" for(const s of d.sites)put('s|'+s.id,{name:s.name});",
" for(const t of d.types)put('t|'+t.id,{name:t.name,special:!!t.special});",
" for(const m of d.members)put('m|'+m.id,{name:m.name,site:m.site,method:m.method,ord:m.ord});",
" for(const[k,w]of Object.entries(d.weeks)){",
"  if(w.extra.length||w.counted!=null)put('w|'+k,{extra:[...w.extra].sort(),counted:w.counted});",
"  for(const r of w.rows)put(`r|${k}|${r.id}`,{site:r.site,name:r.name,method:r.method,memo:r.memo,amounts:sorted(r.amounts)});",
"  for(const e of w.expenses)put(`e|${k}|${e.id}`,{memo:e.memo,amount:e.amount});",
" }",
" return m;",
"}",
"function assemble(m){",
" const d={version:1,thousand:S.thousand,sites:[],types:[],members:[],weeks:{}},wk=k=>d.weeks[k]=d.weeks[k]||blank();",
" for(const[key,v]of m){if(!v)continue;const[p,a,id]=key.split('|'),o=JSON.parse(v);",
"  if(p==='s')d.sites.push({id:a,...o});else if(p==='t')d.types.push({id:a,...o});else if(p==='m')d.members.push({id:a,...o});",
"  else if(p==='w')Object.assign(wk(a),o);else wk(a)[p==='r'?'rows':'expenses'].push({id,...o})}",
" return clean(d);",
"}",
"let base=new Map(),cursor=0,token='',syncing=false,again=false,timer,quiet=0,composing=false,ready=false;",
"const call=(fn,...a)=>new Promise((ok,no)=>google.script.run.withSuccessHandler(ok).withFailureHandler(no)[fn](...a));",
"const status=t=>{const s=$('#sync');s.textContent=t;s.className=t==='저장됨'?'':t.startsWith('저장 중')?'wait':'bad'};",
"function queue(ms=1200){status('저장 중…');clearTimeout(timer);timer=setTimeout(()=>sync(),ms)}",
"function changes(){",
" const f=flatten(S),put=[],del=[];",
" for(const[k,v]of f)if(base.get(k)?.v!==v)put.push({k,v,base:base.get(k)?.rev||0});",
" for(const[k,b]of base)if(b.v&&!f.has(k))del.push({k,v:'',base:b.rev});",
" const late=c=>/^[st]/.test(c.k);",
" return[...put,...del.filter(c=>!late(c)),...del.filter(late)];",
"}",
"// 서버 내용을 화면에 반영한다. 입력 중이던 칸과 스크롤 위치는 유지한다.",
"function adopt(m){",
" S=assemble(m);",
" const el=document.activeElement,p=el?.closest?.('#app')&&/INPUT|SELECT|TEXTAREA/.test(el.tagName)?el:null;",
" const owner=p?.closest('[data-row],[data-exp],[data-id]'),q=!p?'':p.id?'#'+p.id:(owner?['row','exp','id'].filter(a=>owner.dataset[a]).map(a=>`[data-${a}=\"${owner.dataset[a]}\"] `)[0]:'')+(p.dataset.t?`[data-t=\"${p.dataset.t}\"]`:p.dataset.f?`[data-f=\"${p.dataset.f}\"]`:p.tagName);",
" const val=p?.value,pos=p&&/^text/.test(p.type)?[p.selectionStart,p.selectionEnd]:null,sc=$$('.scroll').map(x=>x.scrollLeft);",
" render();$$('.scroll').forEach((x,i)=>x.scrollLeft=sc[i]||0);",
" const n=q&&$(q);if(n){n.focus({preventScroll:true});if(pos&&n.value===val)n.setSelectionRange(...pos)}",
"}",
"const busy=()=>composing||Date.now()<quiet;",
"function merge(items){",
" const f=flatten(S),b=new Map(base);let changed=false;",
" for(const i of items){const mine=f.get(i.k)||'',was=base.get(i.k)?.v||'';",
"  if(mine===i.v)b.set(i.k,{v:i.v,rev:i.rev});",
"  else if(mine===was){b.set(i.k,{v:i.v,rev:i.rev});i.v?f.set(i.k,i.v):f.delete(i.k);changed=true}}",
" if(changed)adopt(f);base=b;",
"}",
"async function sync(first){",
" if(syncing){again=true;return}",
" if(!token||locked)return;",
" syncing=true;again=false;clearTimeout(timer);let next=20000;",
" try{",
"  // 서버 장부를 받기 전에는 아무것도 보내지 않는다",
"  for(let c;ready&&(c=changes()).length;){",
"   status('저장 중…');const sent=c.slice(0,300),r=await call('push',token,sent);",
"   if(r.error)return expired();",
"   const f=flatten(S);let lost=0;",
"   for(const x of r.results){base.set(x.k,{v:x.v,rev:x.rev});if(!x.ok){lost++;x.v?f.set(x.k,x.v):f.delete(x.k)}}",
"   if(lost){adopt(f);toast(`다른 위원이 먼저 고친 항목 ${lost}건은 저장하지 않고 그 위원의 내용을 불러왔습니다. 확인해 주세요.`)}",
"  }",
"  const r=first?.items?first:await call('pull',token,cursor);if(r.error)return expired();",
"  if(!ready){",
"   base=new Map(r.items.map(i=>[i.k,{v:i.v,rev:i.rev}]));",
"   try{S=assemble(new Map(r.items.map(i=>[i.k,i.v])))}catch(e){locked=true;warn('장부 자료에 이상이 있어 입력을 멈췄습니다. 관리자에게 점검을 요청하세요.');gate('wait');waiting('장부 자료에 이상이 있어 열지 못했습니다.',true);return}",
"   // 예전 버전이 만든 이름 없는 임시 항목을 정리한다",
"   const rows=Object.values(S.weeks).flatMap(w=>w.rows);",
"   S.sites=S.sites.filter(s=>s.id!=='none'||s.name||rows.some(r=>r.site==='none'));S.types=S.types.filter(t=>t.id!=='none'||t.name||rows.some(r=>r.amounts.none));",
"   ready=true;cursor=r.cursor;$('#login').hidden=true;$('#code').value='';render();",
"  }else if(!busy()){merge(r.items);cursor=r.cursor}",
"  else next=4000;",
"  status(changes().length?'저장 중…':'저장됨');if(changes().length)next=300;",
" }catch(e){console.error(e);status('연결 안 됨');next=5000;if(!ready){gate('wait');waiting('장부를 불러오지 못해 다시 시도하고 있습니다. 계속되면 이 화면을 찍어 관리자에게 보내주세요. ('+String(e?.message||e).slice(0,120)+')')}}",
" finally{syncing=false;if(token&&!locked){clearTimeout(timer);timer=setTimeout(()=>sync(),again?300:next)}}",
"}",
"const loginMsg=m=>$('#login-msg').textContent=m;",
"const waiting=(m,stop)=>{$('#wait-msg').textContent=m;$('#wait-msg').classList.toggle('stop',!!stop)};",
"const gate=id=>{$('#login').hidden=false;$('#wait').hidden=id!=='wait';$$('#login form').forEach(f=>f.hidden=f.id!==id);if(id!=='wait')$('#'+id+' input').focus()};",
"function askCode(m){gate('signin');loginMsg(m||'')}",
"function renderTeam(){",
" const box=$('#team');if(!box)return;",
" box.innerHTML=`<h2>위원 관리</h2><p class=\"note\">위원에게 이 페이지 주소와 본인 코드를 전하세요. 점검 역할은 이름과 금액을 볼 수 없습니다.</p>",
" ${mates?mates.map(m=>`<div class=\"mem\" data-name=\"${esc(m.name)}\"><b>${esc(m.name)}</b><span class=\"tag\">${esc(m.role)}</span><code>${esc(m.code.replace(/^(.{4})(.{4})$/,'$1 $2'))}</code><span class=\"gap\"></span><button data-act=\"copycode\" data-code=\"${esc(m.code)}\">복사</button><button data-act=\"mate\" data-do=\"set\">코드 정하기</button>${m.role==='관리자'?'':'<button data-act=\"mate\" data-do=\"code\">무작위 코드</button><button class=\"danger\" data-act=\"mate\" data-do=\"remove\">삭제</button>'}</div>`).join(''):'<p class=\"note\">불러오는 중…</p>'}",
" <div class=\"row\"><input id=\"mate-name\" placeholder=\"위원 이름\" aria-label=\"위원 이름\" maxlength=\"20\" value=\"${esc(newMate.name)}\"><select id=\"mate-role\" aria-label=\"역할\"><option>재정</option><option ${newMate.role==='점검'?'selected':''}>점검</option></select><button class=\"main\" data-act=\"mate\" data-do=\"add\">위원 추가</button></div>`;",
" if(!mates)team('list');",
"}",
"async function team(act,name,r){",
" $$('#team button').forEach(b=>b.disabled=true);",
" try{const x=await call('team',token,act,name||'',r||'');",
"  if(x.error==='auth')return expired();",
"  if(x.error)return toast({name:'이름은 한글, 영문, 숫자로 20자까지 적어 주세요.',exists:'이미 있는 이름입니다.',short:'코드는 숫자 7자리나 8자리로 정해 주세요.',weak:'같은 숫자만 쓰거나 차례로 이어지는 번호는 쓸 수 없습니다.',used:'이 코드는 쓸 수 없습니다. 다른 번호로 정해 주세요.'}[x.error]||'처리하지 못했습니다.');",
"  if(x.token)token=x.token;",
"  mates=x.list;if(act==='add')newMate={name:'',role:'재정'};renderTeam();",
"  if(act==='add')toast(`${name}님의 코드를 만들었습니다.`);if(act==='set')toast(`${name}님의 코드를 정했습니다. 이전 코드는 막혔습니다.`);if(act==='code')toast(`${name}님의 코드를 바꿨습니다. 이전 코드는 막혔습니다.`);if(act==='remove')toast(`${name}님을 삭제했습니다.`);",
" }catch(e){console.error(e);toast('연결하지 못했습니다. 잠시 뒤 다시 시도하세요.')}",
" finally{$$('#team button').forEach(b=>b.disabled=false)}",
"}",
"ACT.copycode=async b=>{const t=b.dataset.code;let ok=false;try{await navigator.clipboard.writeText(t);ok=true}catch{const i=document.createElement('input');i.value=t;document.body.append(i);i.select();ok=document.execCommand('copy');i.remove()}toast(ok?'코드를 복사했습니다.':'복사하지 못했습니다. 코드를 직접 적어 주세요.')};",
"ACT.mate=async b=>{const d=b.dataset.do,n=b.closest('.mem')?.dataset.name;",
" if(d==='add')return newMate.name.trim()?team('add',newMate.name.trim(),newMate.role):$('#mate-name').focus();",
" if(d==='set'){const c=await ask(`${n}님이 쓸 코드를 숫자 7~8자리로 정하세요.`,'정하기',false,true);if(c)team('set',n,c);return}",
" if(await ask(d==='code'?`${n}님의 코드를 새로 만들까요? 이전 코드는 바로 막힙니다.`:`${n}님을 삭제할까요? 입력한 헌금 기록은 남습니다.`,d==='code'?'새로 만들기':'삭제',d==='remove'))team(d,n)};",
"document.addEventListener('input',e=>{if(e.target.id==='mate-name')newMate.name=e.target.value;if(e.target.id==='mate-role')newMate.role=e.target.value});",
"function expired(){token='';askCode('접속이 끝났습니다. 코드를 다시 입력하세요.'+(changes().length?' 저장하지 못한 내용은 접속하면 저장됩니다.':''))}",
"function renderHealth(h){",
" $('nav').hidden=true;",
" const li=(a,b)=>`<div><dt>${a}</dt><dd>${esc(b)}</dd></div>`,ok=!h.bad;",
" $('#app').innerHTML=`<section style=\"max-width:520px\"><h2>점검</h2><p class=\"msg ${ok?'ok':'no'}\">${ok?'자료에 이상이 없습니다.':`형식이 잘못된 자료가 ${won(h.bad)}건 있습니다. 스프레드시트의 자료 시트를 확인하세요.`}</p>",
" <dl>${li('마지막 저장',h.lastSaved||'없음')}${li('가장 최근 장부',h.latestDay?nice(h.latestDay):'없음')}${li('입력된 날짜 수',won(h.days))}${li('입력된 줄 수',won(h.entries))}${li('변경 기록 수',won(h.log))}${li('재정위원 수',won(h.members))}${li('최근 잘못 입력한 코드',won(h.fails)+'회')}</dl>",
" <p class=\"note\">교인 이름과 금액은 이 화면에 나오지 않습니다.</p><button id=\"recheck\">다시 점검</button></section>`;",
" $('#recheck').onclick=async()=>{try{const r=await call('health',token);r.error?expired():renderHealth(r)}catch{toast('점검하지 못했습니다. 잠시 뒤 다시 시도하세요.')}};",
"}",
"if(SHARED){",
" S.sites=[{id:'none',name:''}];S.types=[{id:'none',name:''}];",
" const MSG={length:'코드는 숫자 7~8자리입니다. 위원 시트에 더 짧은 번호를 적었다면 7자리 이상으로 고쳐 주세요.',mail:'메일을 보내지 못했습니다. 프로그램을 설치한 분에게 메일 보내기 권한을 확인해 달라고 하세요.',locked:'틀린 번호가 10번 들어와서 잠시 막았습니다. 10분 동안 입력하지 말고 기다린 뒤 다시 해 주세요.',code:'번호가 맞지 않습니다. 가장 최근에 온 메일의 번호인지 확인하세요.',expired:'확인 번호의 시간이 지났습니다. 메일 주소를 다시 입력해 새 번호를 받으세요.',claimed:'이미 관리자가 등록되어 있습니다. 관리자에게 접속 코드를 받으세요.',name:'이름은 한글, 영문, 숫자로 20자까지 적어 주세요.',email:'메일 주소를 확인해 주세요.',wait:'메일을 너무 자주 요청했습니다. 10분 뒤에 다시 시도하세요.'};",
" const submit=(id,fn)=>$('#'+id).onsubmit=async e=>{",
"  e.preventDefault();const b=$('#'+id+' button.main'),m=$('#'+id+' .msg');if(b.disabled)return;const label=b.textContent;b.disabled=true;b.classList.add('busy');b.textContent={reg:'메일 보내는 중',conf:'번호 확인하는 중',signin:'확인하는 중'}[id];m.textContent='';",
"  try{const r=await fn();if(r?.error){if(r.error==='claimed')askCode(MSG.claimed);else m.textContent=id==='signin'&&r.error==='code'?'코드가 맞지 않습니다. 드라이브에서 방금 바꿨다면 5분 뒤에 다시 해 주세요.':MSG[r.error]||'처리하지 못했습니다.'}}",
"  catch(x){console.error(x);if($('#'+id).hidden)gate(id);m.textContent='연결하지 못했습니다. 잠시 뒤 다시 시도하세요. ('+String(x?.message||x).slice(0,120)+')'}finally{b.disabled=false;b.classList.remove('busy');b.textContent=label;if(m.textContent&&id!=='reg')$('#'+id+' input').select()}};",
" const enter=async(r,id)=>{",
"  if(r.error)return r;",
"  waiting(id==='conf'?'등록이 끝났습니다. 장부를 여는 중입니다':'장부를 여는 중입니다');gate('wait');",
"  token=r.token;role=r.role;$('#me').hidden=false;$('#myname').textContent=r.name;",
"  if(role==='점검'){",
"   if(ready){S=clone(DEFAULT);base=new Map();cursor=0;ready=false;$('#app').innerHTML=''}",
"   const h=await call('health',token);if(h.error)return expired();",
"   $('#login').hidden=true;$('#code').value='';status('');renderHealth(h);",
"  }else{$('nav').hidden=false;await sync(r.data);if(ready&&token){$('#login').hidden=true;$('#code').value='';render()}}",
" };",
" submit('signin',async()=>$('#code').value.length<7?{error:'length'}:enter(await call('login',$('#code').value)));",
" submit('reg',async()=>{const to=$('#reg-mail').value.trim(),r=await call('register',$('#reg-name').value,to);if(r.error)return r;$('#conf-to').textContent=`${to} 로 번호를 보냈습니다. 메일이 안 보이면 스팸함도 확인하세요. 번호는 30분 동안 쓸 수 있습니다.`;gate('conf')});",
" submit('conf',async()=>{const r=await call('confirmAdmin',$('#conf-code').value);if(r.error)return r;view='settings';$('#conf-code').value='';await enter(r,'conf')});",
" // 숫자 8자리가 채워지면 버튼을 누르지 않아도 진행한다",
" for(const c of['code','conf-code'])$('#'+c).addEventListener('input',e=>{const v=e.target.value.replace(/\\D/g,'');if(v!==e.target.value)e.target.value=v;if(v.length===8)e.target.form.requestSubmit()});",
" $('#again').onclick=async e=>{const b=e.target,m=$('#conf .msg');b.disabled=true;m.textContent='';try{const r=await call('register',$('#reg-name').value,$('#reg-mail').value.trim());m.textContent=r.error?MSG[r.error]||'처리하지 못했습니다.':'';if(r.ok)toast('메일을 다시 보냈습니다.')}catch(x){console.error(x);m.textContent='연결하지 못했습니다. 잠시 뒤 다시 시도하세요.'}setTimeout(()=>b.disabled=false,20000)};",
" $('#conf-back').onclick=()=>gate('reg');",
" $('#forgot').onclick=async()=>{try{const r=await call('resend');loginMsg(r.ok?'관리자로 등록된 메일로 코드를 보냈습니다. 다른 위원은 관리자에게 물어보세요.':MSG[r.error]||'처리하지 못했습니다.')}catch{loginMsg('연결하지 못했습니다. 잠시 뒤 다시 시도하세요.')}};",
" const start=async()=>{waiting('장부를 여는 중입니다');gate('wait');try{(CLAIMED??(await call('status')).claimed)?askCode():gate('reg')}catch(e){console.error(e);waiting('연결하지 못했습니다. 페이지를 새로 고쳐 주세요. ('+String(e?.message||e).slice(0,120)+')',true)}};",
" start();",
" $('#logout').onclick=async()=>{",
"  if(ready&&changes().length){await sync();if(changes().length&&!await ask('아직 저장하지 못한 내용이 있습니다. 그래도 나갈까요?','나가기',true))return}",
"  const t=token;token='';clearTimeout(timer);call('logout',t).catch(()=>{});",
"  // 화면과 메모리에서 장부를 지운다",
"  S=clone(DEFAULT);base=new Map();cursor=0;ready=false;who='';role='';mates=null;$('#app').innerHTML='';$('#toast').hidden=true;$('#me').hidden=true;view='week';askCode();",
" };",
" addEventListener('beforeunload',e=>{if(ready&&changes().length)e.preventDefault()});",
" document.addEventListener('visibilitychange',()=>{if(ready&&token){if(document.hidden&&!changes().length)clearTimeout(timer);else sync()}});",
" document.addEventListener('compositionstart',()=>composing=true);document.addEventListener('compositionend',()=>composing=false);",
" document.addEventListener('input',()=>quiet=Date.now()+2500,true);",
" document.addEventListener('focusin',e=>{if(e.target.matches('select,input[type=date]'))quiet=Date.now()+10000});",
"}else render();",
"</script>",
"</body>",
"</html>"
];
