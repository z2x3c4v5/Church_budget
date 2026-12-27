/**
 * 희망교회 헌금 장부 - 서버
 * @OnlyCurrentDoc
 *
 * 이 파일이나 index.html을 고친 뒤에는 node apps-script/build.js 로 install.gs를 다시 만든다.
 * 이름이 _ 로 끝나지 않는 함수는 웹 화면에서 누구나 부를 수 있다.
 * 새 함수를 추가할 때는 _ 를 붙이거나, 반드시 session_ 으로 권한을 확인한다.
 */
const DATA = '자료', MEMBERS = '위원', LOG = '기록';
const HEAD = ['키', '내용', '번호', '위원', '시각'];
const SESSION_SECONDS = 21600, MAX_FAILS = 10, LOCK_SECONDS = 600;

function doGet() {
  if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG)) setup();
  return HtmlService.createHtmlOutput(PAGE.join('\n')).setTitle('희망교회 헌금 장부')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 웹 앱을 처음 열 때 자동으로 실행된다. 이미 준비된 시트는 건드리지 않는다. */
function setup() {
  return locked_(() => {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const make = (name, head, rows) => {
      if (ss.getSheetByName(name)) return;
      const sh = ss.insertSheet(name), all = [head].concat(rows);
      sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
      sh.getRange(1, 1, all.length, head.length).setValues(all);
      sh.setFrozenRows(1);
    };
    const code = () => String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 12), 16) % 100000000).padStart(8, '0');
    make(MEMBERS, ['이름', '코드(8자리 이상)', '역할(재정/점검)'],
      [['재정위원1', code(), '재정'], ['재정위원2', code(), '재정'], ['재정위원3', code(), '재정'], ['관리자', code(), '점검']]);
    const seed = [['s|main', '희망교회'], ['s|daejeon', '대전 지성전'], ['s|gwangyang', '광양'],
      ['t|tithe', '십일조', false], ['t|thanks', '감사헌금', false], ['t|worship', '예배헌금', false],
      ['t|easter', '부활절', true], ['t|maekchu', '맥추감사절', true], ['t|harvest', '추수감사절', true], ['t|xmas', '성탄절', true]];
    make(DATA, HEAD, seed.map((x, i) => [x[0], JSON.stringify(x.length > 2 ? { name: x[1], special: x[2] } : { name: x[1] }), String(i + 1), '처음 설정', now_()]));
    make(LOG, ['시각', '위원', '키', '이전 내용', '새 내용'], []);
  });
}

function login(code) {
  return locked_(() => {
    const cache = CacheService.getScriptCache(), fails = Number(cache.get('fails') || 0);
    if (fails >= MAX_FAILS) return { error: 'locked' };
    code = String(code || '').trim();
    const m = members_().find(m => m.code === code);
    if (!m) { cache.put('fails', String(fails + 1), LOCK_SECONDS); return { error: 'code' }; }
    const token = Utilities.getUuid() + Utilities.getUuid();
    cache.put('t_' + token, JSON.stringify([m.name, m.code]), SESSION_SECONDS);
    return { token: token, name: m.name, role: m.role };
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
      members: members_().filter(m => m.role === '재정').length };
  });
}

function now_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }
function sheet_(name) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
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
    .filter(m => m.name && m.code.length >= 8 && (m.role === '재정' || m.role === '점검'));
}
/** 매번 위원 시트를 다시 확인하므로 코드를 바꾸거나 지우면 바로 접속이 끊긴다. */
function session_(token, role) {
  const cache = CacheService.getScriptCache(), key = 't_' + String(token || ''), raw = cache.get(key);
  if (!raw) return null;
  const s = JSON.parse(raw), m = members_().find(m => m.name === s[0] && m.code === s[1]);
  if (!m || m.role !== role) return null;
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
