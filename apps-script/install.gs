/**
 * 희망교회 헌금 장부 - 서버
 *
 * 이 파일이나 index.html을 고친 뒤에는 node apps-script/build.js 로 install.gs를 다시 만든다.
 * 이름이 _ 로 끝나지 않는 함수는 웹 화면에서 누구나 부를 수 있다.
 * 새 함수를 추가할 때는 _ 를 붙이거나, 반드시 session_ 으로 권한을 확인한다.
 */
const DATA = '자료', MEMBERS = '위원', LOG = '기록';
const HEAD = ['키', '내용', '번호', '위원', '시각'];
const NAME_OK = /^[가-힣A-Za-z0-9 ]{1,20}$/, SESSION_SECONDS = 21600, MAX_FAILS = 10, LOCK_SECONDS = 600;

function doGet() {
  if (!props_().getProperty('SHEET_ID')) setup();
  return HtmlService.createHtmlOutput(PAGE.join('\n')).setTitle('희망교회 헌금 장부')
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
    const m = members_().find(m => m.code === code);
    if (!m) { fail_(); return { error: 'code' }; }
    return issue_(m);
  });
}

/** 위원 관리: 관리자만. action은 list, add, code(새 코드), remove */
function team(token, action, name, role) {
  if (!session_(token, '관리자')) return { error: 'auth' };
  return locked_(() => {
    let all = members_(); name = String(name || '').trim();
    if (action !== 'list') {
      const m = all.find(m => m.name === name);
      if (action === 'add') {
        if (!NAME_OK.test(name)) return { error: 'name' };
        if (m) return { error: 'exists' };
        if (role !== '재정' && role !== '점검') return { error: 'role' };
        all.push({ name: name, code: code_(), role: role });
      } else {
        if (!m || m.role === '관리자') return { error: 'none' };
        if (action === 'code') m.code = code_(); else if (action === 'remove') all = all.filter(x => x !== m);
        else throw new Error('잘못된 요청입니다.');
      }
      const sh = sheet_(MEMBERS), old = sh.getLastRow() - 1, rows = all.map(m => [m.name, m.code, m.role]);
      while (rows.length < old) rows.push(['', '', '']);
      write_(sh, 2, rows);
    }
    return { list: all };
  });
}

function logout(token) { CacheService.getScriptCache().remove('t_' + token); }

/** since 번호 이후에 바뀐 자료를 돌려준다. */
function pull(token, since) {
  if (!session_(token, '재정')) return { error: 'auth' };
  return locked_(() => {
    let cursor = 0; const items = [];
    read_().forEach(r => { cursor = Math.max(cursor, r.rev); if (r.rev > Number(since || 0)) items.push({ k: r.k, v: r.v, rev: r.rev }); });
    return { cursor: cursor, items: items };
  });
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
    if (added.length) write_(sh, map.get(added[0]).row, added.map(cells));
    touched.forEach(k => { if (!added.includes(k)) write_(sh, map.get(k).row, [cells(k)]); });
    if (log.length) { const l = sheet_(LOG); write_(l, l.getLastRow() + 1, log); }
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
function sheet_(name) {
  const s = SpreadsheetApp.openById(props_().getProperty('SHEET_ID')).getSheetByName(name);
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
function members_() {
  const sh = sheet_(MEMBERS), n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, 3).getValues().map(r => ({ name: String(r[0]).trim(), code: String(r[1]).trim(), role: String(r[2]).trim() }))
    .filter(m => m.name && m.code.length >= 8 && ['관리자', '재정', '점검'].includes(m.role));
}
/** 매번 위원 시트를 다시 확인하므로 코드를 바꾸거나 지우면 바로 접속이 끊긴다. */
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
  if (!/^([st]\|[\w-]{1,40}|w\|\d{4}-\d\d-\d\d|[re]\|\d{4}-\d\d-\d\d\|[\w-]{1,40})$/.test(k) || v.length > 4000) return false;
  if (!v) { // 장부에 쓰인 장소와 헌금 종류는 지울 수 없다
    if (p[0] !== 's' && p[0] !== 't') return true;
    return !Array.from(map.values()).some(r => { if (r.k[0] !== 'r' || !r.v) return false; const o = JSON.parse(r.v); return p[0] === 's' ? o.site === p[1] : p[1] in o.amounts; });
  }
  let o; try { o = JSON.parse(v); } catch (e) { return false; }
  if (!o || typeof o !== 'object') return false;
  const money = x => Number.isSafeInteger(x) && x >= 0, text = x => typeof x === 'string';
  if (p[0] === 's' || p[0] === 't') return text(o.name);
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
":root{--ink:#17231f;--mute:#5b6a64;--line:#d5ddd9;--soft:#f1f5f3;--paper:#fff;--key:#17604a;--deep:#103d30;--key-soft:#e3f0ea;--bad:#ab2f1f;--bad-soft:#fbeae7;color-scheme:light}",
"*{box-sizing:border-box}",
"body{margin:0;background:var(--soft);color:var(--ink);font:16px/1.5 Pretendard,\"Apple SD Gothic Neo\",\"Malgun Gothic\",\"Noto Sans KR\",sans-serif;word-break:keep-all}",
"button,input,select{font:inherit;color:inherit}",
"button{min-height:42px;cursor:pointer;border:1px solid var(--line);background:var(--paper);border-radius:6px;padding:7px 13px;white-space:nowrap}",
"button:hover{border-color:var(--key)}",
"button.main{background:var(--key);border-color:var(--key);color:#fff}",
"button.text{border:0;background:none;color:var(--key);padding:6px 4px}",
":focus-visible{outline:2px solid var(--key);outline-offset:1px}",
"input,select{border:1px solid var(--line);border-radius:6px;background:var(--paper);padding:7px 9px;min-width:0}",
"header{background:var(--deep);color:#fff}",
".bar{max-width:1240px;margin:auto;padding:12px 20px;display:flex;flex-wrap:wrap;gap:8px 28px;align-items:center}",
"h1{font-size:20px;margin:0}",
"nav{display:flex;gap:4px}",
"nav button{border-color:transparent;background:none;color:#d7e8e0}nav button:hover{border-color:#6f9c8b}",
"nav button[aria-current=page]{background:#fff;color:var(--deep);font-weight:700}header :focus-visible{outline-color:#fff}",
"main{max-width:1240px;margin:auto;padding:20px}",
"h2{font-size:18px;margin:0 0 10px}",
"section{background:var(--paper);border:1px solid var(--line);border-radius:12px;padding:18px;margin-bottom:18px;min-width:0}",
".tools{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:16px}",
".tools .gap{flex:1}",
".date{font-size:22px;font-weight:700;margin:0 8px 0 0}",
"#hero{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-bottom:18px}",
"#hero div{background:var(--paper);border:1px solid var(--line);border-radius:12px;padding:14px 18px;min-width:0}#hero span{display:block;color:var(--mute);font-size:15px}#hero b{font-size:22px;font-variant-numeric:tabular-nums;white-space:nowrap}",
"#hero .all{background:var(--key);border-color:var(--key);color:#fff}#hero .all span{color:#dcece5}#hero .all b{font-size:30px;line-height:1.25}",
".empty{background:var(--key-soft);border-radius:10px;padding:16px;margin-bottom:14px;display:flex;flex-wrap:wrap;gap:12px;align-items:center;justify-content:space-between}.empty p{margin:0}",
".cols{display:grid;grid-template-columns:minmax(0,1fr) 340px;gap:18px;align-items:start}",
".scroll{overflow-x:auto}",
"table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}",
"th,td{padding:9px 10px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}",
"thead th{font-size:14px;color:var(--mute);font-weight:600;border-bottom:1px solid var(--ink)}",
".n{text-align:right}",
".zero{color:#7c8983}",
"tfoot th,tfoot td{border-top:2px solid var(--ink);border-bottom:0;font-weight:700}",
".grand{color:var(--key);font-size:20px}",
".ledger td{padding:3px 4px}",
".ledger td.n{padding-right:10px}",
".ledger input,.ledger select{width:100%;border-color:transparent;background:var(--soft);padding:7px 8px}",
".ledger input:hover,.ledger select:hover{border-color:var(--line)}",
".ledger .name{width:150px}.ledger .name::-webkit-calendar-picker-indicator{display:none!important}.ledger .amt{width:112px;text-align:right}.ledger .memo{width:190px}",
".ledger select.way{width:78px}.ledger select.site{width:130px}",
".ledger tr>:first-child{position:sticky;left:0;background:var(--paper);z-index:1}",
".ledger .grp>*{background:var(--key-soft)!important;padding:8px 10px;font-weight:700;border-top:14px solid var(--paper);border-bottom:0}",
".ledger .del{color:var(--mute);border:0;background:none;padding:6px 9px}",
".ledger .del:hover{color:var(--bad)}",
"dl{margin:0}",
"dl div{display:flex;justify-content:space-between;align-items:center;gap:12px;padding:7px 0}",
"dt{color:var(--mute)}dd{margin:0;font-variant-numeric:tabular-nums;font-weight:600}",
"dl .sum{border-top:1px solid var(--ink);font-size:18px}",
"dl .sum dt{color:var(--ink);font-weight:700}",
".exp{display:grid;grid-template-columns:minmax(0,1fr) 108px 34px;gap:6px;margin:6px 0}",
".exp .money,#counted{text-align:right}",
".exp button{padding:0}",
"#counted{width:140px}",
".msg{padding:8px 10px;border-radius:6px;margin:8px 0 0;font-size:15px}",
".msg:empty{display:none}",
".ok{background:var(--key-soft);color:var(--key)}.no{background:var(--bad-soft);color:var(--bad)}",
".note{color:var(--mute);font-size:15px;margin:6px 0;max-width:70ch}",
"label.chk{display:inline-flex;gap:6px;align-items:center;margin-right:10px}",
"label.chk input{width:18px;height:18px;accent-color:var(--key)}",
".item{display:flex;gap:8px;align-items:center;margin:6px 0}.item input[type=text]{width:200px}",
"#toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:var(--ink);color:#fff;border-radius:8px;padding:10px 16px;display:flex;gap:14px;align-items:center;max-width:92vw;width:max-content;z-index:9}",
"#toast[hidden]{display:none}#toast button{background:none;color:#fff;border-color:#8a9a93}",
".who{margin-left:auto;display:flex;gap:10px;align-items:center;font-size:15px;color:#d7e8e0}.who button{background:none;border-color:#6f9c8b}#myname{color:#fff;font-weight:700}.who[hidden],[hidden]{display:none!important}",
"#login{position:fixed;inset:0;background:var(--deep);display:grid;place-items:center;padding:20px;z-index:8;overflow:auto}",
".gate{width:min(420px,100%)}.brand{color:#cfe3da;margin:0 0 18px;font-size:17px;text-align:center}.brand b{display:block;color:#fff;font-size:34px;line-height:1.2}",
"#login form,#wait{background:var(--paper);border-radius:14px;padding:28px 26px}",
"#login h2{font-size:22px;margin:0 0 4px}.step{color:var(--key);font-weight:700;margin:0 0 4px;font-size:15px}",
"#login label{display:block;margin:14px 0 4px;font-weight:600}",
"#login input{width:100%;font-size:18px;height:52px;padding:0 14px}",
"#login .pin{font-size:30px;height:66px;text-align:center;letter-spacing:.18em;font-weight:700;font-variant-numeric:tabular-nums}",
"#login form button{width:100%;min-height:48px;margin-top:10px}#login form button.main{min-height:54px;font-size:18px;font-weight:700;margin-top:16px}",
"#login details{margin-top:14px}summary{cursor:pointer;color:var(--key)}.two{display:flex;gap:8px}",
".spin{margin:0;text-align:center;font-size:18px}.spin::before,button.busy::before{content:\"\";display:inline-block;width:.95em;height:.95em;border:3px solid currentColor;border-right-color:transparent;border-radius:50%;margin-right:.55em;vertical-align:-.12em;animation:s .8s linear infinite}",
".spin.stop::before{display:none}button:disabled{opacity:.75;cursor:default}@keyframes s{to{transform:rotate(1turn)}}@media(prefers-reduced-motion:reduce){.spin::before,button.busy::before{animation-duration:4s}}",
".mem{display:flex;flex-wrap:wrap;gap:8px 14px;align-items:center;padding:8px 0;border-bottom:1px solid var(--line)}.mem b{min-width:90px}.mem code{font-size:18px;letter-spacing:1px}",
"#warn{background:var(--bad-soft);color:var(--bad);padding:10px 20px;text-align:center}",
"@media(max-width:900px){.cols{grid-template-columns:minmax(0,1fr);gap:0}main{padding:12px}section{padding:14px}.bar{padding:10px 14px}}",
"@media screen and (max-width:680px){input,select{font-size:16px}",
".bar{gap:8px}h1{font-size:18px}.who{gap:8px}nav{order:3;width:100%}nav button{flex:1;padding:7px 4px}",
"#hero{grid-template-columns:1fr 1fr 1fr;gap:8px;margin-bottom:12px}#hero div{padding:10px 12px}#hero .all{grid-column:1/-1}#hero b{font-size:16px}#hero span{font-size:14px}",
"#sum th,#sum td{padding:9px 5px;font-size:14px}#sum tr>:last-child{position:sticky;right:0;background:var(--paper);border-left:1px solid var(--line)}",
".ledger,.ledger tbody{display:block}.ledger thead,.ledger .grp td:not([data-sub=sum]){display:none}",
".ledger tr{display:block}.ledger tr>:first-child{position:static}",
".ledger .grp{display:flex;justify-content:space-between;background:var(--key-soft);border-radius:8px;padding:4px 6px;margin:14px 0 8px;font-size:18px}.ledger .grp>*{border:0;padding:6px 8px}",
".ledger tr[data-row]{display:grid;grid-template-columns:1fr 1fr;gap:8px;position:relative;border:1px solid var(--line);border-radius:10px;padding:12px;margin-bottom:10px}",
".ledger tr[data-row] td{display:block;border:0;padding:0;min-width:0}.ledger tr[data-row] td:first-child{padding-right:44px;grid-column:1/-1}",
".ledger td[data-l]::before{content:attr(data-l);display:block;font-size:14px;color:var(--mute)}",
".ledger input.name,.ledger input.amt,.ledger input.memo,.ledger select.way,.ledger select.site{width:100%;min-height:44px}.ledger .name{font-size:18px;font-weight:700}",
".ledger td.rs{order:9;grid-column:1/-1;display:flex!important;justify-content:space-between;font-weight:700;font-size:18px}.ledger td.rs::before{font-size:16px!important}",
".ledger td.memocell{grid-column:1/-1}.ledger td.delcell{position:absolute;top:12px;right:8px}.ledger .del{min-width:44px;font-size:22px}}",
"@media print{@page{margin:12mm}body{background:#fff;font-size:11px}header,#login,#hero,.noprint,#toast,#warn{display:none!important}main{padding:0;max-width:none}section{border:0;padding:0;margin-bottom:14px}.cols{display:block}.scroll{overflow:visible}th,td{padding:4px 5px}.ledger input,.ledger select{background:none;border:0;padding:2px;appearance:none;font-size:11px}.ledger{table-layout:fixed}.ledger th:first-child{width:21%}.ledger tr>:nth-last-child(2){width:23%}.ledger .name,.ledger .amt,.ledger .memo,.ledger select.way{width:100%}.exp input,#counted{border:0;padding:2px 0;font-size:11px}.ledger tr{break-inside:avoid}}",
"</style>",
"</head>",
"<body>",
"<div id=\"warn\" role=\"alert\" hidden></div>",
"<header><div class=\"bar\"><h1>희망교회 헌금 장부</h1>",
"<nav><button data-view=\"week\">주간 장부</button><button data-view=\"period\">기간 조회</button><button data-view=\"settings\">설정·백업</button></nav>",
"<div class=\"who\" id=\"me\" hidden><span id=\"myname\"></span><span id=\"sync\" role=\"status\"></span><button id=\"logout\">나가기</button></div></div></header>",
"<main id=\"app\"></main>",
"<div id=\"login\" hidden><div class=\"gate\"><p class=\"brand\">희망교회<b>헌금 장부</b></p>",
"<div id=\"wait\"><p class=\"spin\" id=\"wait-msg\" role=\"status\">장부를 여는 중입니다</p></div>",
"<form id=\"reg\" hidden><p class=\"step\">관리자 등록 1 / 2</p><h2>구글 아이디를 입력하세요</h2><p class=\"note\">재정위원 한 분만, 처음 한 번 등록합니다.</p><label for=\"reg-name\">이름</label><input id=\"reg-name\" required maxlength=\"20\"><label for=\"reg-mail\">구글 아이디 (Gmail 주소)</label><input id=\"reg-mail\" type=\"email\" placeholder=\"example@gmail.com\" autocomplete=\"email\" required><button class=\"main\">확인 번호 받기</button><p class=\"msg no\" role=\"alert\"></p></form>",
"<form id=\"conf\" hidden><p class=\"step\">관리자 등록 2 / 2</p><h2>메일로 온 번호를 입력하세요</h2><p class=\"note\" id=\"conf-to\"></p><label for=\"conf-code\">번호 8자리</label><input id=\"conf-code\" class=\"pin\" inputmode=\"numeric\" autocomplete=\"one-time-code\" maxlength=\"12\" placeholder=\"········\" required><button class=\"main\">관리자로 등록</button><p class=\"msg no\" role=\"alert\"></p>",
"<details><summary>메일이 안 오나요?</summary><p class=\"note\">스팸함과 프로모션함을 먼저 확인하세요. 주소가 틀렸으면 다시 입력하면 됩니다. 여러 번 받아도 번호는 같습니다.</p></details><div class=\"two\"><button type=\"button\" id=\"again\">메일 다시 받기</button><button type=\"button\" id=\"conf-back\">주소 고치기</button></div></form>",
"<form id=\"signin\" hidden><h2>접속 코드를 입력하세요</h2><label for=\"code\">숫자 8자리</label><input id=\"code\" class=\"pin\" inputmode=\"numeric\" autocomplete=\"off\" maxlength=\"12\" placeholder=\"········\" required><button class=\"main\">들어가기</button><p class=\"msg no\" id=\"login-msg\" role=\"alert\"></p><button type=\"button\" class=\"text\" id=\"forgot\">관리자 코드를 잊었어요</button></form></div></div>",
"<div id=\"toast\" role=\"status\" hidden></div>",
"<script>",
"'use strict';",
"const KEY='church-offering-v1';",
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
" weeks:{}};",
"",
"// 불러온 파일을 앱이 아는 형태로만 정리한다. 맞지 않으면 예외를 던져 기존 자료를 지킨다.",
"function clean(d){",
" const fail=m=>{throw Error(m)};",
" if(!d||d.version!==1||!Array.isArray(d.sites)||!d.sites.length||!Array.isArray(d.types)||!d.types.length||!d.weeks||typeof d.weeks!=='object')fail('헌금 장부 백업 파일이 아닙니다.');",
" const id=v=>/^[\\w-]+$/.test(v)&&!(v in {})?v:fail('백업 파일의 항목 정보가 손상되었습니다.');",
" const amt=v=>Number.isSafeInteger(v)&&v>=0?v:fail('백업 파일에 잘못된 금액이 있습니다.');",
" const o={version:1,lastBackup:isDate(d.lastBackup||'')?d.lastBackup:null,thousand:!!d.thousand,",
"  sites:d.sites.map(s=>({id:id(s.id),name:String(s.name)})),types:d.types.map(t=>({id:id(t.id),name:String(t.name),special:!!t.special})),weeks:{}};",
" const seen=new Set(),keep=v=>{v=/^[\\w-]{1,40}$/.test(v||'')&&!seen.has(v)?v:uid();seen.add(v);return v};",
" const S=new Set(o.sites.map(s=>s.id)),T=new Set(o.types.map(t=>t.id));",
" for(const[k,w]of Object.entries(d.weeks)){",
"  if(!isDate(k))fail('백업 파일에 잘못된 날짜가 있습니다.');",
"  o.weeks[k]={extra:(w.extra||[]).filter(t=>T.has(t)),counted:w.counted==null?null:amt(w.counted),",
"   expenses:(w.expenses||[]).map(e=>({id:keep(e.id),memo:String(e.memo||''),amount:amt(e.amount||0)})),",
"   rows:(w.rows||[]).map(r=>{if(!S.has(r.site))fail('백업 파일에 알 수 없는 장소가 있습니다.');",
"    const a={};for(const[t,v]of Object.entries(r.amounts||{})){if(!T.has(t))fail('백업 파일에 알 수 없는 헌금 종류가 있습니다.');if(amt(v))a[t]=v}",
"    return{id:keep(r.id),site:r.site,name:String(r.name||''),method:r.method==='bank'?'bank':'cash',memo:String(r.memo||''),amounts:a}})};",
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
"let day=lastSunday(), range=null, who='';",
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
"let toastTimer;",
"function toast(msg,undo){",
" const t=$('#toast');t.innerHTML=`<span>${esc(msg)}</span>`;",
" if(undo){const b=document.createElement('button');b.textContent='되돌리기';b.onclick=()=>{undo();save();t.hidden=true;render()};t.append(b)}",
" t.hidden=false;clearTimeout(toastTimer);toastTimer=setTimeout(()=>t.hidden=true,undo?8000:3500);",
"}",
"const cell=(v,c='')=>`<td class=\"n ${c} ${v?'':'zero'}\">${won(v)}</td>`;",
"function matrix(rows,types){",
" const x=tally(rows);",
" return `<div class=\"scroll\"><table><thead><tr><th>장소</th>${types.map(t=>`<th class=\"n\">${esc(t.name)}</th>`).join('')}<th class=\"n\">소합계</th></tr></thead>",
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
"function renderWeek(){",
" const w=peek(),types=weekTypes(),specials=S.types.filter(t=>t.special);",
" const names=[...new Set(Object.values(S.weeks).flatMap(w=>w.rows.map(r=>r.name)).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'ko'));",
" $('#app').innerHTML=`<div class=\"tools\"><p class=\"date\">${nice(day)}</p>",
" <span class=\"noprint\"><button data-act=\"move\" data-n=\"-7\">지난주</button> <button data-act=\"move\" data-n=\"7\">다음 주</button> <input type=\"date\" id=\"day\" value=\"${day}\" aria-label=\"장부 날짜\"></span>",
" <span class=\"gap\"></span><button class=\"noprint\" ${w.rows.length?'':'hidden'} data-act=\"copy\">지난 명단 불러오기</button><button class=\"noprint\" data-act=\"print\">인쇄</button></div><div id=\"hero\"></div>",
" <div class=\"cols\"><section><h2>헌금 합계</h2><div id=\"sum\"></div></section>",
" <section><h2>현금 맞춰보기</h2><dl><div><dt>전체 헌금</dt><dd id=\"c-total\"></dd></div><div><dt>계좌이체</dt><dd id=\"c-bank\"></dd></div><div><dt>현금 헌금</dt><dd id=\"c-cash\"></dd></div><div><dt>현금 지출</dt><dd id=\"c-exp\"></dd></div></dl>",
" ${w.expenses.map(e=>`<div class=\"exp\" data-exp=\"${e.id}\"><input data-f=\"memo\" value=\"${esc(e.memo)}\" placeholder=\"지출 내역\" aria-label=\"지출 내역\"><input class=\"money\" data-f=\"amount\" inputmode=\"decimal\" value=\"${moneyText(e.amount)}\" placeholder=\"금액\" aria-label=\"지출 금액\"><button class=\"noprint\" data-act=\"delexp\" aria-label=\"지출 삭제\">×</button></div>`).join('')}",
" <button class=\"text noprint\" data-act=\"addexp\">+ 현금 지출 추가</button>",
" <dl><div class=\"sum\"><dt>남아야 할 현금</dt><dd id=\"c-left\"></dd></div><div><dt><label for=\"counted\">실제로 센 현금</label></dt><dd><input id=\"counted\" class=\"money\" inputmode=\"decimal\" value=\"${w.counted==null?'':w.counted?moneyText(w.counted):'0'}\"></dd></div></dl><p class=\"msg\" id=\"c-msg\" role=\"status\"></p></section></div>",
" <section><h2>이름별 입력</h2><div class=\"tools noprint\"><span>절기헌금</span>${specials.map(t=>`<label class=\"chk\"><input type=\"checkbox\" data-extra=\"${t.id}\" ${types.includes(t)?'checked':''}>${esc(t.name)}</label>`).join('')}<span class=\"gap\"></span>",
" <label class=\"chk\"><input type=\"checkbox\" id=\"thousand\" ${S.thousand?'checked':''}>천 원 단위로 입력 (10 → 10,000)</label></div>",
" ${w.rows.length?'':'<div class=\"empty noprint\"><p><b>아직 입력한 헌금이 없습니다.</b><br>지난 명단을 불러오면 금액만 적으면 됩니다.</p><button class=\"main\" data-act=\"copy\">지난 명단 불러오기</button></div>'}",
" <datalist id=\"names\">${names.map(n=>`<option value=\"${esc(n)}\">`).join('')}</datalist>",
" <div class=\"scroll\"><table class=\"ledger\"><thead><tr><th>이름</th>${types.map(t=>`<th class=\"n\">${esc(t.name)}</th>`).join('')}<th class=\"n\">합계</th><th>방법</th><th class=\"noprint\">소속</th><th>메모</th><th class=\"noprint\"></th></tr></thead>",
" ${S.sites.map(s=>`<tbody data-site=\"${s.id}\"><tr class=\"grp\"><th>${esc(s.name)}</th>${types.map(t=>`<td class=\"n\" data-sub=\"${t.id}\"></td>`).join('')}<td class=\"n\" data-sub=\"sum\"></td><td></td><td class=\"noprint\"></td><td></td><td class=\"noprint\"></td></tr>",
" ${w.rows.filter(r=>r.site===s.id).map(r=>`<tr data-row=\"${r.id}\"><td><input class=\"name\" data-f=\"name\" list=\"names\" value=\"${esc(r.name)}\" placeholder=\"이름\" aria-label=\"이름\"></td>${types.map(t=>`<td data-l=\"${esc(t.name)}\"><input class=\"amt money\" data-t=\"${t.id}\" inputmode=\"decimal\" value=\"${moneyText(r.amounts[t.id])}\" aria-label=\"${esc(t.name)}\"></td>`).join('')}<td class=\"n rs\" data-l=\"합계\">${won(rowSum(r))}</td>",
" <td data-l=\"방법\"><select class=\"way\" data-f=\"method\" aria-label=\"방법\"><option value=\"cash\">현금</option><option value=\"bank\" ${r.method==='bank'?'selected':''}>이체</option></select></td>",
" <td class=\"noprint\" data-l=\"소속\"><select class=\"site\" data-f=\"site\" aria-label=\"소속\">${S.sites.map(x=>`<option value=\"${x.id}\" ${x.id===r.site?'selected':''}>${esc(x.name)}</option>`).join('')}</select></td>",
" <td class=\"memocell\" data-l=\"메모\"><input class=\"memo\" data-f=\"memo\" value=\"${esc(r.memo)}\" aria-label=\"메모\"></td><td class=\"noprint delcell\"><button class=\"del\" data-act=\"delrow\" aria-label=\"${esc(r.name||'이 줄')} 삭제\">×</button></td></tr>`).join('')}",
" <tr class=\"noprint\"><td><button class=\"text\" data-act=\"addrow\">+ 이름 추가</button></td><td colspan=\"${types.length+5}\"></td></tr></tbody>`).join('')}</table></div></section>`;",
" refresh();",
"}",
"function refresh(){",
" const w=peek(),x=tally(w.rows),exp=w.expenses.reduce((a,e)=>a+e.amount,0),left=x.cash-exp;",
" $('#hero').innerHTML=`<div class=\"all\"><span>전체 합계</span><b>${won(x.total)}원</b></div>`+S.sites.map(s=>`<div><span>${esc(s.name)}</span><b>${won(x.m[s.id].sum)}</b></div>`).join('');",
" $('#sum').innerHTML=matrix(w.rows,weekTypes());",
" $$('[data-site]').forEach(b=>$$('[data-sub]',b).forEach(c=>c.textContent=won(x.m[b.dataset.site][c.dataset.sub])));",
" $$('[data-row]').forEach(tr=>$('.rs',tr).textContent=won(rowSum(w.rows.find(r=>r.id===tr.dataset.row))));",
" for(const[k,v]of Object.entries({total:x.total,bank:x.bank?-x.bank:0,cash:x.cash,exp:exp?-exp:0,left}))$('#c-'+k).textContent=won(v);",
" const m=$('#c-msg'),d=w.counted==null?null:w.counted-left;",
" m.className='msg '+(d===0?'ok':'no');m.textContent=d==null?'':d===0?'장부와 현금이 맞습니다.':`현금이 장부보다 ${won(Math.abs(d))}원 ${d>0?'많습니다':'적습니다'}.`;",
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
" const part=(title,list)=>`<section><h2>${title}</h2><div class=\"scroll\"><table><thead><tr><th>기간</th>${head}</tr></thead><tbody>${list.map(([t,a,b])=>{const[f,l]=span(Y,a,b),k=tally(days.filter(d=>d>=f&&d<=l).flatMap(d=>S.weeks[d].rows));return `<tr><td>${go(t,a,b,'text')}</td>${types.map(y=>cell(k.col[y.id])).join('')}<td class=\"n\"><b>${won(k.total)}</b></td></tr>`}).join('')}</tbody></table></div></section>`;",
" const inside=(a,b)=>{const[f,l]=span(Y,a,b);return f>=range[0]&&l<=range[1]},qs=[1,2,3,4].filter(q=>inside(q*3-2,q*3)).map(q=>[`${q}분기`,q*3-2,q*3]),ms=months.filter(m=>inside(m,m)).map(m=>[`${m}월`,m,m]);",
" const head=`${types.map(t=>`<th class=\"n\">${esc(t.name)}</th>`).join('')}<th class=\"n\">합계</th>`;",
" $('#app').innerHTML=`<div class=\"tools noprint\"><button data-act=\"range\" data-y=\"${Y-1}\" data-a=\"1\" data-b=\"12\" aria-label=\"${Y-1}년\">‹</button><b class=\"date\" style=\"margin:0\">${Y}년</b><button data-act=\"range\" data-y=\"${Y+1}\" data-a=\"1\" data-b=\"12\" aria-label=\"${Y+1}년\">›</button>",
" ${go('1년 전체',1,12)}${[1,2,3,4].map(q=>go(q+'분기',q*3-2,q*3)).join('')}<span class=\"gap\"></span><button data-act=\"csv\" ${rows.length?'':'disabled'}>엑셀용 CSV 저장</button><button data-act=\"print\">인쇄</button></div>",
" <div class=\"tools noprint\"><span class=\"note\">직접 고르기</span><input type=\"date\" id=\"from\" value=\"${range[0]}\" aria-label=\"시작일\"> ~ <input type=\"date\" id=\"to\" value=\"${range[1]}\" aria-label=\"종료일\"></div>",
" <p class=\"date\" style=\"margin-bottom:12px\">${label}</p>",
" ${rows.length?`<section><h2>장소별 합계</h2>${matrix(rows,types)}</section>",
" ${qs.length>1?part('분기별 합계',qs):''}${ms.length>1?part('월별 합계',ms):''}",
" <section><h2>날짜별 합계</h2><div class=\"scroll\"><table><thead><tr><th>날짜</th>${head}</tr></thead><tbody>${days.map(d=>{const t=tally(S.weeks[d].rows);return `<tr><td><button class=\"text\" data-act=\"open\" data-d=\"${d}\">${nice(d)}</button></td>${types.map(y=>cell(t.col[y.id])).join('')}<td class=\"n\"><b>${won(t.total)}</b></td></tr>`}).join('')}</tbody></table></div></section>",
" <section><h2>개인별 합계</h2><div class=\"tools noprint\"><input id=\"who\" type=\"search\" placeholder=\"이름 찾기\" aria-label=\"이름 찾기\" value=\"${esc(who)}\"></div><div class=\"scroll\"><table><thead><tr><th>이름</th><th>소속</th>${head}</tr></thead><tbody>${list.map(p=>`<tr data-person=\"${esc(p.name)}\"><td>${esc(p.name||'(이름 없음)')}</td><td>${esc(S.sites.find(s=>s.id===p.site).name)}</td>${types.map(y=>cell(p.t.col[y.id])).join('')}<td class=\"n\"><b>${won(p.t.total)}</b></td></tr>`).join('')}</tbody></table></div><p class=\"note\">이름과 소속이 같으면 한 사람으로 합칩니다.</p></section>`",
" :'<section><p>이 기간에 입력한 헌금이 없습니다.</p></section>'}`;",
" filterPeople();",
"}",
"const filterPeople=()=>$$('[data-person]').forEach(r=>r.hidden=!r.dataset.person.includes(who.trim()));",
"",
"function renderSettings(){",
" const li=(k,o)=>`<div class=\"item\" data-kind=\"${k}\" data-id=\"${o.id}\"><input type=\"text\" value=\"${esc(o.name)}\" aria-label=\"이름\">${k==='types'?`<span class=\"note\">${o.special?'절기':'매주'}</span>`:''}<button data-act=\"delitem\">삭제</button></div>`;",
" $('#app').innerHTML=`${role==='관리자'?'<section id=\"team\"></section>':''}<section><h2>백업</h2><p class=\"note\">${SHARED?'입력한 내용은 공용 장부에 자동으로 저장되고 재정위원 모두에게 보입니다. 백업 파일을 불러오면 모든 위원의 장부가 바뀝니다.':'입력한 내용은 이 브라우저에만 저장됩니다. 매주 정리를 마친 뒤 백업 파일을 저장하세요. 다른 컴퓨터에서는 그 파일을 불러오면 됩니다.'}</p><p ${SHARED?'hidden':''}>마지막 백업: <b>${S.lastBackup?nice(S.lastBackup):'없음'}</b></p>",
" <div class=\"tools\"><button class=\"main\" data-act=\"backup\">백업 파일 저장</button><button data-act=\"restore\">백업 파일 불러오기</button><input type=\"file\" id=\"file\" accept=\".json,application/json\" hidden></div><p class=\"note\">백업 파일에는 교인 이름과 헌금액이 들어 있으니 보관에 주의하세요.</p></section>",
" <section><h2>장소</h2>${S.sites.map(o=>li('sites',o)).join('')}<button class=\"text\" data-act=\"additem\" data-kind=\"sites\">+ 장소 추가</button></section>",
" <section><h2>헌금 종류</h2>${S.types.map(o=>li('types',o)).join('')}<button class=\"text\" data-act=\"additem\" data-kind=\"types\">+ 매주 헌금 추가</button> <button class=\"text\" data-act=\"additem\" data-kind=\"types\" data-special=\"1\">+ 절기헌금 추가</button></section>`;",
" if(role==='관리자')renderTeam();",
"}",
"function render(){",
" $$('nav button').forEach(b=>b.dataset.view===view?b.setAttribute('aria-current','page'):b.removeAttribute('aria-current'));",
" ({week:renderWeek,period:renderPeriod,settings:renderSettings})[view]();",
"}",
"function download(name,text,type){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([text],{type}));a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}",
"function addRow(site){const r={id:uid(),site,name:'',method:'cash',memo:'',amounts:{}};week().rows.push(r);save();render();$(`[data-row=\"${r.id}\"] .name`).focus()}",
"",
"const ACT={",
" move(b){day=shift(day,+b.dataset.n);render()},",
" print(){window.print()},",
" addrow(b){addRow(b.closest('[data-site]').dataset.site)},",
" delrow(b){const d=day,w=week(),i=w.rows.findIndex(r=>r.id===b.closest('[data-row]').dataset.row),[r]=w.rows.splice(i,1);save();render();toast(`${r.name||'한 줄'} 삭제했습니다.`,()=>at(d).rows.splice(i,0,r))},",
" addexp(){week().expenses.push({id:uid(),memo:'',amount:0});save();render();$$('[data-exp] [data-f=memo]').pop().focus()},",
" delexp(b){const d=day,w=week(),i=w.expenses.findIndex(e=>e.id===b.closest('[data-exp]').dataset.exp),[e]=w.expenses.splice(i,1);save();render();toast('지출을 삭제했습니다.',()=>at(d).expenses.splice(i,0,e))},",
" copy(){",
"  const prev=Object.keys(S.weeks).filter(d=>d<day&&S.weeks[d].rows.some(r=>r.name)).sort().pop();",
"  if(!prev)return toast('불러올 이전 명단이 없습니다.');",
"  const w=week(),k=r=>JSON.stringify([r.site,r.name]),have=new Set(w.rows.map(k));let n=0;",
"  for(const r of S.weeks[prev].rows)if(r.name&&!have.has(k(r))){have.add(k(r));n++;w.rows.push({id:uid(),site:r.site,name:r.name,method:r.method,memo:'',amounts:{}})}",
"  save();render();toast(n?`${nice(prev)} 명단에서 ${n}명을 불러왔습니다. 금액은 비어 있습니다.`:'이미 모두 들어 있습니다.');",
" },",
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
"  if(all.some(r=>k==='sites'?r.site===id:r.amounts[id]))return toast('이미 장부에 쓰인 항목이라 삭제할 수 없습니다. 이름은 바꿀 수 있습니다.');",
"  if(S[k].length===1)return toast('하나는 남아 있어야 합니다.');",
"  const i=S[k].findIndex(o=>o.id===id),[o]=S[k].splice(i,1);save();render();toast(`${o.name} 삭제했습니다.`,()=>S[k].splice(i,0,o));",
" }};",
"document.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;if(b.dataset.view){view=b.dataset.view;if(view==='period')range=null;render()}else if(b.dataset.act)ACT[b.dataset.act](b)});",
"",
"function setMoney(el,v){",
" const tr=el.closest('[data-row]'),ex=el.closest('[data-exp]'),w=week();",
" if(tr){const a=w.rows.find(r=>r.id===tr.dataset.row).amounts;if(v)a[el.dataset.t]=v;else delete a[el.dataset.t]}",
" else if(ex)w.expenses.find(e=>e.id===ex.dataset.exp).amount=v;",
" else w.counted=el.value.trim()===''?null:v;",
"}",
"function getMoney(el){const tr=el.closest('[data-row]'),ex=el.closest('[data-exp]'),w=peek();return tr?w.rows.find(r=>r.id===tr.dataset.row)?.amounts[el.dataset.t]:ex?w.expenses.find(e=>e.id===ex.dataset.exp)?.amount:w.counted}",
"document.addEventListener('input',e=>{",
" const el=e.target;",
" if(el.id==='who'){who=el.value;return filterPeople()}",
" if(el.matches('.money')){const v=parseMoney(el.value);el.setCustomValidity(v==null?'x':'');el.style.background=v==null?'var(--bad-soft)':'';if(v==null)return;setMoney(el,v);save();return refresh()}",
" const f=el.dataset.f;if(!f||el.tagName!=='INPUT')return;",
" const tr=el.closest('[data-row]'),w=week();",
" (tr?w.rows.find(r=>r.id===tr.dataset.row):w.expenses.find(x=>x.id===el.closest('[data-exp]').dataset.exp))[f]=el.value;save();",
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
"   if(Object.keys(S.weeks).length&&!confirm(`${SHARED?'모든 위원이 보는 ':''}현재 장부를 백업 파일의 내용(${c}개 날짜)으로 바꿀까요?`)){el.value='';return}",
"   S=n;locked=false;warn('');save();const last=Object.keys(S.weeks).sort().pop();if(last)day=last;view='week';render();toast(`${c}개 날짜의 장부를 불러왔습니다.`,was?null:()=>{S=old});",
"  }catch(x){el.value='';toast(x instanceof SyntaxError?'파일을 읽을 수 없습니다. 백업 파일인지 확인하세요.':x.message)}}",
"});",
"// Enter로 다음 칸 이동, 마지막 칸에서는 새 줄 추가",
"document.addEventListener('keydown',e=>{",
" const el=e.target,tr=el.closest?.('[data-row]');if(e.key!=='Enter'||e.isComposing||!tr||el.tagName!=='INPUT')return;",
" e.preventDefault();const c=$$('.name,.amt',tr),n=c[c.indexOf(el)+1];if(c.includes(el)&&n)return n.focus();",
" const next=tr.nextElementSibling;next?.dataset.row?$('.name',next).focus():addRow(tr.closest('[data-site]').dataset.site);",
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
" for(const[k,w]of Object.entries(d.weeks)){",
"  if(w.extra.length||w.counted!=null)put('w|'+k,{extra:[...w.extra].sort(),counted:w.counted});",
"  for(const r of w.rows)put(`r|${k}|${r.id}`,{site:r.site,name:r.name,method:r.method,memo:r.memo,amounts:sorted(r.amounts)});",
"  for(const e of w.expenses)put(`e|${k}|${e.id}`,{memo:e.memo,amount:e.amount});",
" }",
" return m;",
"}",
"function assemble(m){",
" const d={version:1,thousand:S.thousand,sites:[],types:[],weeks:{}},wk=k=>d.weeks[k]=d.weeks[k]||blank();",
" for(const[key,v]of m){if(!v)continue;const[p,a,id]=key.split('|'),o=JSON.parse(v);",
"  if(p==='s')d.sites.push({id:a,...o});else if(p==='t')d.types.push({id:a,...o});",
"  else if(p==='w')Object.assign(wk(a),o);else wk(a)[p==='r'?'rows':'expenses'].push({id,...o})}",
" return clean(d);",
"}",
"let base=new Map(),cursor=0,token='',syncing=false,again=false,timer,quiet=0,composing=false,ready=false;",
"const call=(fn,...a)=>new Promise((ok,no)=>google.script.run.withSuccessHandler(ok).withFailureHandler(no)[fn](...a));",
"const status=t=>$('#sync').textContent=t;",
"function queue(ms=1200){status('저장 중…');clearTimeout(timer);timer=setTimeout(sync,ms)}",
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
" const el=document.activeElement,p=el?.closest?.('#app')&&/INPUT|SELECT/.test(el.tagName)?el:null;",
" const owner=p?.closest('[data-row],[data-exp],[data-id]'),q=!p?'':p.id?'#'+p.id:(owner?['row','exp','id'].filter(a=>owner.dataset[a]).map(a=>`[data-${a}=\"${owner.dataset[a]}\"] `)[0]:'')+(p.dataset.t?`[data-t=\"${p.dataset.t}\"]`:p.dataset.f?`[data-f=\"${p.dataset.f}\"]`:p.tagName);",
" const val=p?.value,pos=p&&p.type==='text'?[p.selectionStart,p.selectionEnd]:null,sc=$$('.scroll').map(x=>x.scrollLeft);",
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
"async function sync(){",
" if(syncing){again=true;return}",
" if(!token||locked)return;",
" syncing=true;again=false;clearTimeout(timer);let next=20000;",
" try{",
"  for(let c;(c=changes()).length;){",
"   status('저장 중…');const sent=c.slice(0,300),r=await call('push',token,sent);",
"   if(r.error)return expired();",
"   const f=flatten(S);let lost=0;",
"   for(const x of r.results){base.set(x.k,{v:x.v,rev:x.rev});if(!x.ok){lost++;x.v?f.set(x.k,x.v):f.delete(x.k)}}",
"   if(lost){adopt(f);toast(`다른 위원이 먼저 고친 항목 ${lost}건은 저장하지 않고 그 위원의 내용을 불러왔습니다. 확인해 주세요.`)}",
"  }",
"  const r=await call('pull',token,cursor);if(r.error)return expired();",
"  if(!ready){",
"   base=new Map(r.items.map(i=>[i.k,{v:i.v,rev:i.rev}]));",
"   try{S=assemble(new Map(r.items.map(i=>[i.k,i.v])))}catch(e){locked=true;warn('장부 자료에 이상이 있어 입력을 멈췄습니다. 관리자에게 점검을 요청하세요.');gate('wait');waiting('장부 자료에 이상이 있어 열지 못했습니다.',true);return}",
"   ready=true;cursor=r.cursor;$('#login').hidden=true;$('#code').value='';render();",
"  }else if(!busy()){merge(r.items);cursor=r.cursor}",
"  else next=4000;",
"  status(changes().length?'저장 중…':'저장됨');if(changes().length)next=300;",
" }catch(e){console.error(e);status('연결 안 됨, 다시 시도 중');next=5000;if(!ready){gate('wait');waiting('장부를 불러오지 못해 다시 시도하고 있습니다. 계속되면 이 화면을 찍어 관리자에게 보내주세요. ('+String(e?.message||e).slice(0,120)+')')}}",
" finally{syncing=false;if(token&&!locked){clearTimeout(timer);timer=setTimeout(sync,again?300:next)}}",
"}",
"const loginMsg=m=>$('#login-msg').textContent=m;",
"const waiting=(m,stop)=>{$('#wait-msg').textContent=m;$('#wait-msg').classList.toggle('stop',!!stop)};",
"const gate=id=>{$('#login').hidden=false;$('#wait').hidden=id!=='wait';$$('#login form').forEach(f=>f.hidden=f.id!==id);if(id!=='wait')$('#'+id+' input').focus()};",
"function askCode(m){gate('signin');loginMsg(m||'')}",
"function renderTeam(){",
" const box=$('#team');if(!box)return;",
" box.innerHTML=`<h2>위원 관리</h2><p class=\"note\">위원에게 이 페이지 주소와 본인 코드를 전하세요. 점검 역할은 이름과 금액을 볼 수 없습니다.</p>",
" ${mates?mates.map(m=>`<div class=\"mem\" data-name=\"${esc(m.name)}\"><b>${esc(m.name)}</b><span>${esc(m.role)}</span><code>${esc(m.code)}</code>${m.role==='관리자'?'':'<button data-act=\"mate\" data-do=\"code\">새 코드</button><button data-act=\"mate\" data-do=\"remove\">삭제</button>'}</div>`).join(''):'<p class=\"note\">불러오는 중…</p>'}",
" <div class=\"tools\" style=\"margin:14px 0 0\"><input id=\"mate-name\" placeholder=\"위원 이름\" aria-label=\"위원 이름\" maxlength=\"20\" value=\"${esc(newMate.name)}\"><select id=\"mate-role\" aria-label=\"역할\"><option>재정</option><option ${newMate.role==='점검'?'selected':''}>점검</option></select><button class=\"main\" data-act=\"mate\" data-do=\"add\">위원 추가</button></div>`;",
" if(!mates)team('list');",
"}",
"async function team(act,name,r){",
" $$('#team button').forEach(b=>b.disabled=true);",
" try{const x=await call('team',token,act,name||'',r||'');",
"  if(x.error==='auth')return expired();",
"  if(x.error)return toast({name:'이름은 한글, 영문, 숫자로 20자까지 적어 주세요.',exists:'이미 있는 이름입니다.'}[x.error]||'처리하지 못했습니다.');",
"  mates=x.list;if(act==='add')newMate.name='';renderTeam();",
"  if(act==='add')toast(`${name}님의 코드를 만들었습니다.`);if(act==='code')toast(`${name}님의 코드를 바꿨습니다. 이전 코드는 막혔습니다.`);if(act==='remove')toast(`${name}님을 삭제했습니다.`);",
" }catch(e){console.error(e);toast('연결하지 못했습니다. 잠시 뒤 다시 시도하세요.')}",
" finally{$$('#team button').forEach(b=>b.disabled=false)}",
"}",
"ACT.mate=b=>{const d=b.dataset.do,n=b.closest('.mem')?.dataset.name;",
" if(d==='add')return newMate.name.trim()?team('add',newMate.name.trim(),newMate.role):$('#mate-name').focus();",
" if(confirm(d==='code'?`${n}님의 코드를 새로 만들까요? 이전 코드는 바로 막힙니다.`:`${n}님을 삭제할까요? 입력한 헌금 기록은 남습니다.`))team(d,n)};",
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
" const MSG={mail:'메일을 보내지 못했습니다. 프로그램을 설치한 분에게 메일 보내기 권한을 확인해 달라고 하세요.',locked:'잘못된 번호를 여러 번 입력해 10분 동안 접속을 막았습니다.',code:'번호가 맞지 않습니다. 가장 최근에 온 메일의 번호인지 확인하세요.',expired:'확인 번호의 시간이 지났습니다. 메일 주소를 다시 입력해 새 번호를 받으세요.',claimed:'이미 관리자가 등록되어 있습니다. 관리자에게 접속 코드를 받으세요.',name:'이름은 한글, 영문, 숫자로 20자까지 적어 주세요.',email:'메일 주소를 확인해 주세요.',wait:'메일을 너무 자주 요청했습니다. 10분 뒤에 다시 시도하세요.'};",
" const submit=(id,fn)=>$('#'+id).onsubmit=async e=>{",
"  e.preventDefault();const b=$('#'+id+' button.main'),m=$('#'+id+' .msg');if(b.disabled)return;const label=b.textContent;b.disabled=true;b.classList.add('busy');b.textContent={reg:'메일 보내는 중',conf:'번호 확인하는 중',signin:'확인하는 중'}[id];m.textContent='';",
"  try{const r=await fn();if(r?.error){if(r.error==='claimed')askCode(MSG.claimed);else m.textContent=id==='signin'&&r.error==='code'?'코드가 맞지 않습니다.':MSG[r.error]||'처리하지 못했습니다.'}}",
"  catch(x){console.error(x);m.textContent='연결하지 못했습니다. 잠시 뒤 다시 시도하세요.'}finally{b.disabled=false;b.classList.remove('busy');b.textContent=label;if(m.textContent&&id!=='reg')$('#'+id+' input').select()}};",
" const enter=async(r,id)=>{",
"  if(r.error)return r;",
"  waiting(id==='conf'?'등록이 끝났습니다. 장부를 여는 중입니다':'장부를 여는 중입니다');gate('wait');",
"  token=r.token;role=r.role;$('#me').hidden=false;$('#myname').textContent=r.name;",
"  if(role==='점검'){",
"   if(ready){S=clone(DEFAULT);base=new Map();cursor=0;ready=false;$('#app').innerHTML=''}",
"   const h=await call('health',token);if(h.error)return expired();",
"   $('#login').hidden=true;$('#code').value='';status('');renderHealth(h);",
"  }else{$('nav').hidden=false;await sync();if(ready&&token){$('#login').hidden=true;$('#code').value='';render()}}",
" };",
" submit('signin',async()=>enter(await call('login',$('#code').value)));",
" submit('reg',async()=>{const to=$('#reg-mail').value.trim(),r=await call('register',$('#reg-name').value,to);if(r.error)return r;$('#conf-to').textContent=`${to} 로 번호를 보냈습니다. 메일이 안 보이면 스팸함도 확인하세요. 번호는 30분 동안 쓸 수 있습니다.`;gate('conf')});",
" submit('conf',async()=>{const r=await call('confirmAdmin',$('#conf-code').value);if(r.error)return r;view='settings';$('#conf-code').value='';await enter(r,'conf')});",
" // 숫자 8자리가 채워지면 버튼을 누르지 않아도 진행한다",
" for(const c of['code','conf-code'])$('#'+c).addEventListener('input',e=>{const v=e.target.value.replace(/\\D/g,'');if(v!==e.target.value)e.target.value=v;if(v.length===8)e.target.form.requestSubmit()});",
" $('#again').onclick=async e=>{const b=e.target,m=$('#conf .msg');b.disabled=true;m.textContent='';try{const r=await call('register',$('#reg-name').value,$('#reg-mail').value.trim());m.textContent=r.error?MSG[r.error]||'처리하지 못했습니다.':'';if(r.ok)toast('메일을 다시 보냈습니다.')}catch(x){console.error(x);m.textContent='연결하지 못했습니다. 잠시 뒤 다시 시도하세요.'}setTimeout(()=>b.disabled=false,20000)};",
" $('#conf-back').onclick=()=>gate('reg');",
" $('#forgot').onclick=async()=>{try{const r=await call('resend');loginMsg(r.ok?'관리자로 등록된 메일로 코드를 보냈습니다. 다른 위원은 관리자에게 물어보세요.':MSG[r.error]||'처리하지 못했습니다.')}catch{loginMsg('연결하지 못했습니다. 잠시 뒤 다시 시도하세요.')}};",
" const start=async()=>{waiting('장부를 여는 중입니다');gate('wait');try{(await call('status')).claimed?askCode():gate('reg')}catch(e){console.error(e);waiting('연결하지 못했습니다. 페이지를 새로 고쳐 주세요. ('+String(e?.message||e).slice(0,120)+')',true)}};",
" start();",
" $('#logout').onclick=async()=>{",
"  if(ready&&changes().length){await sync();if(changes().length&&!confirm('아직 저장하지 못한 내용이 있습니다. 그래도 나갈까요?'))return}",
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
