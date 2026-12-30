// Home Tracker: saves everything the page logs into this Google Sheet.
// 1. Paste this into Extensions > Apps Script.  2. Run "setup" once.  3. Deploy > New deployment > Web app,
//    Execute as: Me, Who has access: Anyone.  4. Paste the web app address into the Setup tab.
// "Anyone" only means the address can be reached: every request also needs the household code from the Setup tab.
const SITE = 'https://alliekeesee.github.io/home-tracker/';
const FIRST_ITEMS = [];
const FIRST_LOG = [];
const TABS = {
  Log: ['id', 'when', 'item', 'name', 'which', 'by', 'removed'],
  Items: ['id', 'name', 'category', 'number', 'per', 'askFirst', 'private', 'names', 'order', 'removed'],
  Lists: ['id', 'text', 'kind', 'store', 'link', 'by', 'added', 'done', 'removed'],
  Regulars: ['id', 'name', 'store', 'link', 'removed'],
};
const WORK = '_work';

function setup() {
  const ss = SpreadsheetApp.getActive();
  for (const name in TABS) {
    let sh = ss.getSheetByName(name);
    if (sh) continue; // never touch a tab that is already there
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (name === 'Log') sh.getRange('B2:B').setNumberFormat('ddd, mmm d, yyyy h:mm am/pm');
    if (name === 'Lists') sh.getRange('G2:H').setNumberFormat('ddd, mmm d, yyyy h:mm am/pm');
    if (name === 'Items' && FIRST_ITEMS.length) sh.getRange(2, 1, FIRST_ITEMS.length, FIRST_ITEMS[0].length).setValues(FIRST_ITEMS);
    if (name === 'Log' && FIRST_LOG.length) {
      const names = Object.fromEntries(FIRST_ITEMS.map(r => [r[0], r[1]]));
      sh.getRange(2, 1, FIRST_LOG.length, 7).setValues(FIRST_LOG.map(([id, t, item]) => [id, new Date(t), item, names[item] || item, '', '', false]));
    }
  }
  if (!ss.getSheetByName('Setup')) {
    const sh = ss.insertSheet('Setup', 0), code = Utilities.getUuid().replace(/-/g, '').slice(0, 24);
    const pass = String(100000 + parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 900000);
    sh.getRange('B1:B4').setNumberFormat('@');
    sh.getRange('A1:B6').setValues([
      ['Web app address (paste it here)', ''],
      ['Household code', code],
      ['Your private passcode (change it if you like)', pass],
      ['', ''],
      ['Open this link once on each phone', ''],
      ['Keep this tab to yourself. Anyone with the link can see and log household items.', ''],
    ]);
    sh.getRange('B5').setFormula('=IF(B1="","Paste the web app address in B1 first","' + SITE + '#setup="&ENCODEURL(TRIM(B1)&"|"&B2))');
    sh.setColumnWidth(1, 330).setColumnWidth(2, 640);
    sh.getRange('A1:A5').setFontWeight('bold');
    sh.getRange('B1').setBackground('#DCEBFF');
  }
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
}

function doGet() { return out({ ok: true, running: true }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad' }); }
  const ss = SpreadsheetApp.getActive(), [[code], [pass]] = ss.getSheetByName('Setup').getRange('B2:B3').getDisplayValues();
  if (!code || String(b.key || '') !== code.trim()) return out({ ok: false, error: 'key' });
  let owner = false;
  if (b.pass) { // 8 wrong tries lock the private view for 15 minutes
    const c = CacheService.getScriptCache(), n = Number(c.get('bad') || 0);
    if (n >= 8) return out({ ok: false, error: 'wait' });
    if (pass.trim() && String(b.pass) === pass.trim()) owner = true;
    else { c.put('bad', String(n + 1), 900); return out({ ok: false, error: 'pass' }); }
  }
  let refused = [];
  if (Array.isArray(b.ops) && b.ops.length) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return out({ ok: false, error: 'busy' });
    try { refused = write(ss, b.ops.slice(0, 100), owner); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
  return out(Object.assign({ ok: true, owner: owner, refused: refused }, read(ss, owner)));
}

const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const words = (v, max) => { const s = String(v == null ? '' : v).slice(0, max); return s ? "'" + s : ''; }; // the ' keeps text as text, never a formula
const ms = v => v instanceof Date ? v.getTime() : 0;
const yes = v => v === true || String(v).toUpperCase() === 'TRUE';
const time = v => { const n = Number(v); return n > 0 && n < Date.now() + 3e5 ? new Date(n) : null; };

function rows(ss, name) {
  const sh = ss.getSheetByName(name), n = sh.getLastRow() - 1, heads = TABS[name];
  if (n < 1) return [];
  return sh.getRange(2, 1, n, heads.length).getValues().map((r, i) => { const o = { row: i + 2 }; heads.forEach((h, k) => o[h] = r[k]); return o; }).filter(o => o.id !== '');
}

function write(ss, ops, owner) {
  const have = {}, refused = [];
  const tab = name => have[name] || (have[name] = new Map(rows(ss, name).map(o => [String(o.id), o])));
  const hidden = id => id === WORK || !tab('Items').has(id) || yes(tab('Items').get(id).private);
  for (const op of ops) {
    const v = op && op.v || {}, id = String(v.id || '');
    let name, line, okay = /^[\w-]{1,60}$/.test(id);
    if (op.k === 'log') {
      const was = tab('Log').get(id), t = time(v.t), item = String(v.i || '');
      name = 'Log'; okay = okay && !!t && (owner || (!hidden(item) && (!was || !hidden(String(was.item)))));
      const it = tab('Items').get(item);
      line = [words(id), t, words(item, 60), words(item === WORK ? 'Work clock' : it ? it.name : item, 60), words(v.w, 40), words(v.by, 24), !!v.x];
    } else if (op.k === 'item') {
      const was = tab('Items').get(id);
      name = 'Items'; okay = okay && id !== WORK && !!v.name && (owner || (!v.priv && (!was || !yes(was.private))));
      line = [words(id), words(v.name, 60), words(v.cat, 30), Math.max(1, Math.min(999, Number(v.n) || 1)), ['day', 'week', 'month', 'days'].includes(v.per) ? v.per : 'day', !!v.care, !!v.priv, words((v.who || []).join(', '), 300), Number(v.o) || 0, !!v.gone];
    } else if (op.k === 'list') {
      const was = tab('Lists').get(id);
      name = 'Lists'; okay = okay && !!v.s && (owner || (v.k === 'buy' && (!was || was.kind === 'buy')));
      line = [words(id), words(v.s, 300), words(v.k, 10), words(v.st, 10), words(v.u, 1500), words(v.by, 24), time(v.t) || new Date(), v.done ? time(v.done) || new Date() : '', !!v.gone];
    } else if (op.k === 'reg') {
      name = 'Regulars'; okay = okay && !!v.s;
      line = [words(id), words(v.s, 120), words(v.st, 10), words(v.u, 1500), !!v.gone];
    } else okay = false;
    if (!okay) { refused.push(id); continue; }
    const sh = ss.getSheetByName(name), was = tab(name).get(id), at = was ? was.row : sh.getLastRow() + 1;
    sh.getRange(at, 1, 1, line.length).setValues([line]);
    const o = { row: at }; TABS[name].forEach((h, k) => o[h] = typeof line[k] === 'string' ? line[k].replace(/^'/, '') : line[k]);
    tab(name).set(id, o);
  }
  return refused;
}

function read(ss, owner) {
  const all = rows(ss, 'Items'), hide = new Set([WORK].concat(all.filter(i => yes(i.private)).map(i => String(i.id))));
  const known = new Set(all.map(i => String(i.id)));
  const items = all.filter(i => !yes(i.removed) && (owner || !yes(i.private))).map(i => ({ id: String(i.id), name: String(i.name), cat: String(i.category), n: Number(i.number) || 1, per: String(i.per), care: yes(i.askFirst), priv: yes(i.private), who: String(i.names).split(',').map(s => s.trim()).filter(Boolean), o: Number(i.order) || 0 }));
  const now = new Date(), since = Math.min(new Date(now.getFullYear(), 0, 1).getTime(), now.getTime() - 70 * 864e5), log = [], old = {};
  for (const e of rows(ss, 'Log')) {
    const i = String(e.item), t = ms(e.when), w = String(e.which);
    if (yes(e.removed) || !t || (!owner && (hide.has(i) || !known.has(i)))) continue;
    if (t >= since) log.push([String(e.id), t, i, w, String(e.by)]);
    else { const a = (old[i] = old[i] || {})[w] = (old[i][w] || [0, 0]); a[0]++; a[1] = Math.max(a[1], t); }
  }
  const month = now.getTime() - 30 * 864e5;
  const lists = rows(ss, 'Lists').filter(l => !yes(l.removed) && (owner || l.kind === 'buy') && (!l.done || ms(l.done) > month)).map(l => ({ id: String(l.id), s: String(l.text), k: String(l.kind), st: String(l.store), u: String(l.link), by: String(l.by), t: ms(l.added), done: ms(l.done) || null }));
  const regs = rows(ss, 'Regulars').filter(r => !yes(r.removed)).map(r => ({ id: String(r.id), s: String(r.name), st: String(r.store), u: String(r.link) }));
  return { items: items, log: log, old: old, lists: lists, regs: regs };
}
