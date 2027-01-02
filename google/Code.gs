/**
 * Abaco's cassa e inventario: the data service.
 * Roles: staff (sell at list price), staffplus (sell + discounts), admin (everything), blocked. Payment is card, cash or special; all three count as revenue.
 * Lives inside the Google Sheet (Extensions > Apps Script) and is deployed as a web app.
 * The app on the tablets talks only to this script; the script is the only thing that touches the sheet.
 */
var H = {
  users:    ['username', 'salt', 'hash', 'role', 'token', 'exp'],
  products: ['id', 'name', 'category', 'variants', 'costs', 'created'],
  receipts: ['id', 'pid', 'store', 'at', 'qty', 'by'],
  sales:    ['id', 'store', 'day', 'at', 'method', 'pos', 'lines', 'total', 'iva', 'biz', 'void', 'by_name', 'discount'],
  presence: ['id', 'user', 'store', 'type', 'at', 'day', 'sent'],   // who opened / closed the till in which shop, and when
  settings: ['key', 'value']
};
var STORES = ['m1', 'm2', 'st'];
var DEFAULT_CATS = ['Camicie', 'Abiti', 'Costumi', 'T-shirt', 'Pantaloni', 'Accessori'];

function doGet() { return ContentService.createTextOutput("Abaco's API ok"); }

function doPost(e) {
  var out;
  try { out = { ok: true, data: route(JSON.parse(e.postData.contents)) }; }
  catch (err) { out = { ok: false, error: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route(r) {
  var a = r.action;
  if (a === 'status') return { hasUsers: rows('users').length > 0 };
  if (a === 'setup') return withLock(function () {
    if (rows('users').length) throw new Error('forbidden');
    addUser(r.username, r.password, 'admin');
    return login(r.username, r.password);
  });
  if (a === 'login') return login(r.username, r.password);

  var u = auth(r.token);                       // everything below needs a valid session
  if (a === 'logout') { if (r.events) withLock(function () { return addClock(u, r.events); }); setCells('users', u._row, { token: '', exp: 0 }); return true; }
  if (a === 'clock') return withLock(function () { return addClock(u, r.events); });
  if (a === 'load') return load(u, r.day);
  if (a === 'sale') return withLock(function () { return addSale(u, r.sale); });
  if (a === 'setMethod') return withLock(function () { return setMethod(u, r.id, r.method); });
  if (a === 'voidSale') return withLock(function () { return voidSale(u, r.id); });

  if (u.role !== 'admin') throw new Error('forbidden');   // everything below is admin only
  if (a === 'saveProduct') return withLock(function () { return saveProduct(u, r.product, r.receipt, r.receipts); });
  if (a === 'deleteProduct') return withLock(function () { return deleteProduct(r.id); });
  if (a === 'importProducts') return withLock(function () { return importProducts(u, r.items, r.store); });
  if (a === 'saveSettings') return withLock(function () { return saveSettings(r.patch); });
  if (a === 'createUser') return withLock(function () { addUser(r.username, r.password, r.role); return true; });
  if (a === 'setRole') return withLock(function () { return setRole(u, r.username, r.role); });
  if (a === 'setPassword') return withLock(function () { return setPassword(u, r.username, r.password); });
  if (a === 'deleteUser') return withLock(function () { return deleteUser(u, r.username); });
  throw new Error('unknown_action');
}

/* ---------- sheet helpers ---------- */
// Columns are found by their title, so moving a column or adding one in the sheet does not break the app.
var HEAD = {};
function sh(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(H[name]); HEAD[name] = H[name].slice(); return s; }
  if (!HEAD[name]) {
    var head = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), 1)).getValues()[0].map(function (x) { return String(x).trim(); });
    while (head.length && head[head.length - 1] === '') head.pop();
    H[name].forEach(function (h) { if (head.indexOf(h) < 0) { head.push(h); s.getRange(1, head.length).setValue(h); } });
    HEAD[name] = head;
  }
  return s;
}
function clean(v) { return (typeof v === 'string' && v.charAt(0) === "'") ? v.slice(1) : v; }
function rows(name) {
  var s = sh(name), head = HEAD[name], v = s.getDataRange().getValues(), key = H[name][0], out = [];
  for (var i = 1; i < v.length; i++) {
    var o = { _row: i + 1 };
    for (var j = 0; j < head.length; j++) if (head[j]) o[head[j]] = clean(v[i][j]);
    if (o[key] === '' || o[key] === null || o[key] === undefined) continue;
    out.push(o);
  }
  return out;
}
// Every text is written as text: the sheet never turns "007" into 7, "10/12" into a date, or "=..." into a formula.
function safe(v) { return (typeof v === 'string' && v !== '') ? "'" + v : v; }
function toRow(name, o) { sh(name); return HEAD[name].map(function (h) { var x = o[h]; return safe(x === undefined || x === null ? '' : x); }); }
function append(name, o) { var row = toRow(name, o); sh(name).appendRow(row); }
function appendMany(name, list) {
  if (!list.length) return;
  var s = sh(name), data = list.map(function (o) { return toRow(name, o); });
  s.getRange(s.getLastRow() + 1, 1, data.length, HEAD[name].length).setValues(data);
}
function setCells(name, row, patch) {
  var s = sh(name);
  for (var k in patch) s.getRange(row, HEAD[name].indexOf(k) + 1).setValue(safe(patch[k]));
}
function J(v, dflt) { try { return v === '' || v === null || v === undefined ? dflt : JSON.parse(v); } catch (e) { return dflt; } }
function str(v, max) { return String(v === undefined || v === null ? '' : v).replace(/^'/, '').slice(0, max || 200); }
function num(v) { var n = Number(v); return isFinite(n) ? n : 0; }
function r2(n) { return Math.round(num(n) * 100) / 100; }
function withLock(f) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);                         // two tablets writing at once: the second one waits its turn
  try { return f(); } finally { lock.releaseLock(); }
}

/* ---------- accounts ---------- */
function hashPw(salt, pw) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return b.map(function (x) { return ('0' + ((x + 256) % 256).toString(16)).slice(-2); }).join('');
}
function cleanUser(u) { return String(u || '').trim().toLowerCase(); }
function addUser(username, password, role) {
  username = cleanUser(username);
  if (!/^[a-z0-9._-]{2,30}$/.test(username) || String(password || '').length < 6) throw new Error('invalid');
  if (['admin', 'staffplus', 'staff'].indexOf(role) < 0) throw new Error('invalid');
  if (rows('users').some(function (x) { return String(x.username) === username; })) throw new Error('exists');
  var salt = Utilities.getUuid();
  append('users', { username: username, salt: salt, hash: hashPw(salt, String(password)), role: role, token: '', exp: 0 });
}
function login(username, password) {
  username = cleanUser(username);
  var cache = CacheService.getScriptCache(), key = 'fail_' + username;
  var fails = Number(cache.get(key) || 0);
  if (fails >= 8) throw new Error('locked');    // 8 wrong passwords: that username waits 10 minutes
  var u = rows('users').filter(function (x) { return String(x.username) === username; })[0];
  if (!u || u.role === 'blocked' || hashPw(String(u.salt), String(password || '')) !== String(u.hash)) {
    cache.put(key, String(fails + 1), 600);
    throw new Error('bad_login');
  }
  cache.remove(key);
  var token = Utilities.getUuid() + Utilities.getUuid();
  setCells('users', u._row, { token: token, exp: Date.now() + 30 * 864e5 });
  return { token: token, user: { username: username, role: String(u.role) } };
}
function auth(token) {
  token = String(token || '');
  if (token.length < 30) throw new Error('auth');
  var u = rows('users').filter(function (x) { return String(x.token) === token; })[0];
  if (!u || u.role === 'blocked' || num(u.exp) < Date.now()) throw new Error('auth');
  u.username = String(u.username); u.role = String(u.role);
  return u;
}
function setRole(me, username, role) {
  username = cleanUser(username);
  if (username === me.username) throw new Error('forbidden');      // an admin cannot lock themselves out
  if (['admin', 'staffplus', 'staff', 'blocked'].indexOf(role) < 0) throw new Error('invalid');
  var u = rows('users').filter(function (x) { return String(x.username) === username; })[0];
  if (!u) throw new Error('invalid');
  setCells('users', u._row, role === 'blocked' ? { role: role, token: '', exp: 0 } : { role: role });
  return true;
}
function deleteUser(me, username) {
  username = cleanUser(username);
  if (username === me.username) throw new Error('forbidden');      // an admin cannot delete themselves
  var u = rows('users').filter(function (x) { return String(x.username) === username; })[0];
  if (!u) throw new Error('invalid');
  sh('users').deleteRow(u._row);                 // past sales and presence keep the name as text
  return true;
}
function setPassword(me, username, password) {
  username = cleanUser(username);
  if (String(password || '').length < 6) throw new Error('invalid');
  var u = rows('users').filter(function (x) { return String(x.username) === username; })[0];
  if (!u) throw new Error('invalid');
  var salt = Utilities.getUuid();
  var patch = { salt: salt, hash: hashPw(salt, String(password)) };
  if (username !== me.username) { patch.token = ''; patch.exp = 0; }   // the other person must log in again
  setCells('users', u._row, patch);
  return true;
}

/* ---------- reading ---------- */
function getSettings() {
  var m = {};
  rows('settings').forEach(function (r) { m[String(r.key)] = J(r.value, null); });
  return { categories: m.categories || DEFAULT_CATS, biz: m.biz || {}, iva: m.iva || 22, seasonEnd: m.seasonEnd || '' };
}
function saleOut(s) {
  return { id: String(s.id), store: String(s.store), day: String(s.day), at: num(s.at), method: String(s.method), pos: String(s.pos),
    lines: J(s.lines, []), total: num(s.total), iva: num(s.iva) || 22, biz: J(s.biz, {}), void: s.void === true || String(s.void).toUpperCase() === 'TRUE', by_name: String(s.by_name), discount: J(s.discount, null) };
}
function load(u, day) {
  var admin = u.role === 'admin';
  if (num(u.exp) - Date.now() < 20 * 864e5) setCells('users', u._row, { exp: Date.now() + 30 * 864e5 });   // a tablet in daily use never gets logged out
  var prods = rows('products'), recs = rows('receipts'), sales = rows('sales').map(saleOut);
  var alive = {}; prods.forEach(function (p) { alive[String(p.id)] = true; });
  var st = {};                                   // stock = received - sold (cancelled sales do not count)
  function cell(p, v) { st[p] = st[p] || {}; st[p][v] = st[p][v] || { m1: 0, m2: 0, st: 0 }; return st[p][v]; }
  recs.forEach(function (r) { var q = J(r.qty, {}), pid = String(r.pid); if (!alive[pid]) return; for (var v in q) { var c = cell(pid, v); if (r.store in c) c[r.store] += num(q[v]); } });
  sales.forEach(function (s) { if (s.void) return; s.lines.forEach(function (l) { if (!alive[l.pid]) return; var c = cell(l.pid, l.vid); if (s.store in c) c[s.store] -= num(l.qty); }); });
  var out = {
    user: { username: u.username, role: u.role },
    settings: getSettings(),
    products: prods.map(function (p) { return { id: String(p.id), name: str(p.name), category: str(p.category), variants: J(p.variants, []) }; }),
    stock: st,
    sales: admin ? sales : sales.filter(function (s) { return s.day === String(day); })
  };
  out.ranking = ranking(sales, String(day));     // totals per person only: everyone may see them, nobody gets the others' sales
  if (admin) {                                   // purchase prices, stock movements and the user list never reach a cashier
    out.costs = {}; prods.forEach(function (p) { out.costs[String(p.id)] = J(p.costs, {}); });
    out.receipts = recs.filter(function (r) { return alive[String(r.pid)]; }).map(function (r) { return { pid: String(r.pid), store: String(r.store), at: num(r.at), qty: J(r.qty, {}) }; });
    out.presence = rows('presence').map(function (x) { return { id: String(x.id), user: String(x.user), store: String(x.store), type: String(x.type), at: num(x.at), day: String(x.day) }; });
    out.users = rows('users').map(function (x) { return { username: String(x.username), role: String(x.role) }; });
  }
  return out;
}

/* ---------- lost admin password ---------- */
// Only the owner of this Google Sheet can do this: menu "Abaco's" > "Reimposta una password", inside the sheet itself.
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Abaco's").addItem('Reimposta una password', 'resetPasswordFromSheet').addToUi();
}
function resetPasswordFromSheet() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt("Abaco's", 'Nome utente (es. barbara):', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var name = cleanUser(a.getResponseText());
  var u = rows('users').filter(function (x) { return String(x.username) === name; })[0];
  if (!u) { ui.alert('Utente non trovato: ' + name); return; }
  var b = ui.prompt("Abaco's", 'Nuova password per ' + name + ' (almeno 6 caratteri):', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  var pw = String(b.getResponseText() || '');
  if (pw.length < 6) { ui.alert('Password troppo corta.'); return; }
  var salt = Utilities.getUuid();
  setCells('users', u._row, { salt: salt, hash: hashPw(salt, pw), token: '', exp: 0 });
  ui.alert('Fatto. ' + name + ' può entrare con la nuova password.');
}

/* ---------- ranking ---------- */
// Who sold how much today and since Monday. Cancelled sales do not count.
function ranking(sales, day) {
  if (!/^\d{8}$/.test(day)) return { day: '', from: '', today: [], week: [] };
  var d = new Date(+day.slice(0, 4), +day.slice(4, 6) - 1, +day.slice(6));
  d.setDate(d.getDate() - (d.getDay() + 6) % 7);                                  // back to Monday
  var p2 = function (n) { return (n < 10 ? '0' : '') + n; };
  var from = d.getFullYear() + p2(d.getMonth() + 1) + p2(d.getDate());
  var T = {}, W = {};
  function add(m, s) {
    var k = s.by_name || '?', x = m[k] = m[k] || { name: k, rev: 0, pieces: 0, tickets: 0 };
    x.rev = Math.round((x.rev + num(s.total)) * 100) / 100; x.tickets++;
    s.lines.forEach(function (l) { x.pieces += num(l.qty); });
  }
  sales.forEach(function (s) {
    if (s.void || s.day < from || s.day > day) return;
    add(W, s); if (s.day === day) add(T, s);
  });
  function list(m) { return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) { return b.rev - a.rev || b.pieces - a.pieces; }); }
  return { day: day, from: from, today: list(T), week: list(W) };
}

/* ---------- presence ---------- */
// The tablet reports "in" when a cashier opens the till in a shop and "out" when she logs out.
// The name always comes from the session, never from the tablet, and an event sent twice is stored once.
function addClock(u, events) {
  if (!Array.isArray(events) || events.length > 50) throw new Error('invalid');
  var seen = {}, n = 0;
  rows('presence').forEach(function (x) { seen[String(x.id)] = true; });
  events.forEach(function (e) {
    var id = String((e && e.id) || ''), at = num(e && e.at), day = String((e && e.day) || '');
    if (!/^[A-Za-z0-9-]{6,40}$/.test(id) || seen[id] || STORES.indexOf(e.store) < 0 || ['in', 'out'].indexOf(e.type) < 0 || !(at > 0) || !/^\d{8}$/.test(day)) return;
    seen[id] = true; n++;
    append('presence', { id: id, user: String(u.username), store: e.store, type: e.type, at: at, day: day, sent: Date.now() });
  });
  return n;
}

/* ---------- writing ---------- */
function addSale(u, s) {
  if (!s || !/^[A-Z0-9-]{6,40}$/.test(String(s.id))) throw new Error('invalid');
  if (STORES.indexOf(s.store) < 0 || ['card', 'cash', 'special'].indexOf(s.method) < 0) throw new Error('invalid');
  if (!Array.isArray(s.lines) || !s.lines.length || s.lines.length > 100) throw new Error('invalid');
  // Two levels at the till: staff sells at list price; staffplus and admin may also discount.
  var wantsDiscount = s.discount && (s.discount.type === 'pct' || s.discount.type === 'eur') && num(s.discount.value) > 0;
  if (wantsDiscount && u.role !== 'admin' && u.role !== 'staffplus') throw new Error('invalid');
  var id = String(s.id);
  if (rows('sales').some(function (x) { return String(x.id) === id; })) return { id: id, duplicate: true };   // a retried send never counts twice
  var byId = {}; rows('products').forEach(function (p) { byId[String(p.id)] = p; });
  var total = 0;
  var lines = s.lines.map(function (l) {
    var qty = Math.floor(num(l.qty));
    if (qty < 1 || qty > 999) throw new Error('invalid');
    var p = byId[String(l.pid)], v = p && J(p.variants, []).filter(function (x) { return x.id === l.vid; })[0];
    // Name and price come from the catalogue whenever the article still exists, not from the tablet.
    var line = v ? { pid: String(p.id), vid: v.id, name: str(p.name, 80), label: str(v.label, 60), cat: str(p.category, 30), qty: qty, sell: r2(v.sell) }
                 : { pid: str(l.pid, 40), vid: str(l.vid, 40), name: str(l.name, 80), label: str(l.label, 60), cat: str(l.cat, 30), qty: qty, sell: r2(l.sell) };
    if (line.sell < 0) throw new Error('invalid');
    total += Math.round(line.qty * line.sell * 100);
    return line;
  });
  // Discount: a percentage or an amount in euros, recomputed here and spread over every line in proportion to its value.
  var d = s.discount, cents = 0, discount = null;
  if (d && (d.type === 'pct' || d.type === 'eur') && num(d.value) > 0) {
    cents = d.type === 'pct' ? Math.round(total * Math.min(num(d.value), 100) / 100) : Math.round(num(d.value) * 100);
    cents = Math.min(cents, total);
    if (cents > 0) discount = { type: d.type, value: r2(d.value), amount: cents / 100 };
  }
  var rem = cents;
  lines.forEach(function (l, i) {
    var share = i === lines.length - 1 ? rem : Math.min(rem, Math.round(cents * Math.round(l.qty * l.sell * 100) / (total || 1)));
    l.disc = share / 100; rem -= share;
  });
  total = (total - cents) / 100;
  var set = getSettings();
  append('sales', { id: id, store: s.store, day: str(s.day, 8).replace(/\D/g, ''), at: num(s.at) || Date.now(), method: s.method, pos: s.method === 'card' ? str(s.pos, 10) : '',
    lines: JSON.stringify(lines), total: r2(total), iva: num(set.iva) || 22, biz: JSON.stringify(set.biz || {}), void: false, by_name: u.username, discount: discount ? JSON.stringify(discount) : '' });
  return { id: id, total: r2(total) };
}
// The card did not go through and the customer pays cash: the cashier corrects the payment, within 36 hours. Admins, any time.
function setMethod(u, id, method) {
  if (['card', 'cash', 'special'].indexOf(method) < 0) throw new Error('invalid');
  var s = rows('sales').filter(function (x) { return String(x.id) === String(id); })[0];
  if (!s) throw new Error('invalid');
  var so = saleOut(s);
  if (so.void) throw new Error('invalid');
  if (u.role !== 'admin' && Date.now() - so.at > 36 * 3600 * 1000) throw new Error('forbidden');
  setCells('sales', s._row, { method: method, pos: method === 'card' ? (so.pos || 'man') : '' });
  return true;
}
function voidSale(u, id) {
  var s = rows('sales').filter(function (x) { return String(x.id) === String(id); })[0];
  if (!s) throw new Error('invalid');
  if (u.role !== 'admin' && Date.now() - num(s.at) > 36 * 3600 * 1000) throw new Error('forbidden');   // a cashier can cancel a recent sale; older ones are for the admin
  setCells('sales', s._row, { void: true });
  return true;
}
function cleanVariants(list) {
  if (!Array.isArray(list) || !list.length || list.length > 12) throw new Error('invalid');
  var vs = [], costs = {}, seen = {};
  list.forEach(function (v) {
    var id = str(v.id, 20).replace(/[^a-z0-9]/gi, ''), label = str(v.label, 60).trim(), sell = r2(v.sell);
    if (!id || seen[id] || !label || !(sell > 0)) throw new Error('invalid');
    seen[id] = true; vs.push({ id: id, label: label, sell: sell }); costs[id] = Math.max(0, r2(v.buy));
  });
  return { vs: vs, costs: costs };
}
function cleanQty(qty, vs) {
  var out = {}, n = 0;
  vs.forEach(function (v) { var q = Math.trunc(num(qty && qty[v.id])); if (q && Math.abs(q) <= 100000) { out[v.id] = q; n++; } });
  return n ? out : null;
}
function saveProduct(u, p, receipt, receipts) {
  if (!p) throw new Error('invalid');
  var name = str(p.name, 80).trim(); if (!name) throw new Error('invalid');
  var c = cleanVariants(p.variants);
  var id = p.id ? String(p.id) : '';
  if (id) {
    var old = rows('products').filter(function (x) { return String(x.id) === id; })[0];
    if (!old) throw new Error('invalid');
    setCells('products', old._row, { name: name, category: str(p.category, 30), variants: JSON.stringify(c.vs), costs: JSON.stringify(c.costs) });
  } else {
    id = Utilities.getUuid();
    append('products', { id: id, name: name, category: str(p.category, 30), variants: JSON.stringify(c.vs), costs: JSON.stringify(c.costs), created: Date.now() });
  }
  var list = Array.isArray(receipts) ? receipts.slice(0, STORES.length) : (receipt ? [receipt] : []);   // one line per shop: new stock, or a move between shops
  list.forEach(function (rc) {
    if (!rc || STORES.indexOf(rc.store) < 0) return;
    var q = cleanQty(rc.qty, c.vs);
    if (q) append('receipts', { id: Utilities.getUuid(), pid: id, store: rc.store, at: Date.now(), qty: JSON.stringify(q), by: u.username });
  });
  return { id: id };
}
function deleteProduct(id) {
  id = String(id);
  var p = rows('products').filter(function (x) { return String(x.id) === id; })[0];
  if (!p) throw new Error('invalid');
  sh('products').deleteRow(p._row);               // its sales stay in the sales tab; only the article and its stock movements go
  var rs = rows('receipts').filter(function (r) { return String(r.pid) === id; });
  for (var i = rs.length - 1; i >= 0; i--) sh('receipts').deleteRow(rs[i]._row);
  return true;
}
function importProducts(u, items, store) {
  if (!Array.isArray(items) || items.length > 500 || STORES.indexOf(store) < 0) throw new Error('invalid');
  var have = {}; rows('products').forEach(function (p) { have[str(p.name).toLowerCase()] = true; });
  var set = getSettings(), cats = set.categories.slice(), prods = [], recs = [], skipped = 0, now = Date.now();
  items.forEach(function (it) {
    var name = str(it.name, 80).trim(), key = name.toLowerCase();
    if (!name || have[key]) { skipped++; return; }
    var c; try { c = cleanVariants(it.variants); } catch (e) { skipped++; return; }
    have[key] = true;
    var cat = str(it.category, 30).trim() || cats[0] || '';
    if (cat && cats.indexOf(cat) < 0) cats.push(cat);
    var id = Utilities.getUuid(), qty = {};
    (it.variants || []).forEach(function (v) { qty[str(v.id, 20)] = v.qty; });
    prods.push({ id: id, name: name, category: cat, variants: JSON.stringify(c.vs), costs: JSON.stringify(c.costs), created: now });
    var q = cleanQty(qty, c.vs);
    if (q) recs.push({ id: Utilities.getUuid(), pid: id, store: store, at: now, qty: JSON.stringify(q), by: u.username });
  });
  appendMany('products', prods); appendMany('receipts', recs);
  if (cats.length !== set.categories.length) saveSettings({ categories: cats });
  return { added: prods.length, skipped: skipped };
}
function saveSettings(patch) {
  var clean = {};
  if (patch && Array.isArray(patch.categories)) clean.categories = patch.categories.map(function (c) { return str(c, 30).trim(); }).filter(String).slice(0, 40);
  if (patch && patch.biz) clean.biz = { name: str(patch.biz.name, 80), vat: str(patch.biz.vat, 20), note: str(patch.biz.note, 120) };
  if (patch && patch.seasonEnd !== undefined) clean.seasonEnd = /^\d{4}-\d{2}-\d{2}$/.test(String(patch.seasonEnd)) ? String(patch.seasonEnd) : '';   // the day the stock must be gone by
  if (patch && patch.iva !== undefined) { var n = num(patch.iva); clean.iva = n > 0 && n < 100 ? n : 22; }
  var existing = rows('settings');
  for (var k in clean) {
    var row = existing.filter(function (r) { return String(r.key) === k; })[0];
    if (row) setCells('settings', row._row, { value: JSON.stringify(clean[k]) });
    else append('settings', { key: k, value: JSON.stringify(clean[k]) });
  }
  return true;
}
