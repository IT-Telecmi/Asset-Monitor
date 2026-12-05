/** TeleCMI Asset Portal - Google Apps Script version.
 *  Excel files, saved copies and logins are kept in a private folder in the owner's Google Drive.
 *  Only doGet, api, setup and resetSuperAdminPassword are callable; helpers end with "_". */
var FOLDER_NAME = 'TeleCMI Asset Portal Data';
var MAX_FILE = 20 * 1024 * 1024;
var SESSION_SECONDS = 21600; // 6 hours without use
var ONLINE_MS = 60000;
var ITERATIONS = 100000;
var SUPER = 'Super Admin';
var XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('TeleCMI Asset Portal')
    .addMetaTag('viewport', 'width=device-width,initial-scale=1');
}

/** Run once from the Apps Script editor. */
function setup() {
  ownerOnly_();
  locked_(function () {
    var db = readDb_();
    if (db.users.length) { console.log('Already set up. Super Admin: ' + superNames_(db)); return; }
    var password = tempPassword_();
    db.users.push(newUser_('superadmin', password, SUPER));
    writeDb_(db);
    console.log('Portal is ready.\n  Username: superadmin\n  Temporary password: ' + password +
      '\nLog in and change it: Logins > Reset password.');
  });
}

/** Forgotten Super Admin password: run from the editor. */
function resetSuperAdminPassword() {
  ownerOnly_();
  locked_(function () {
    var db = readDb_(), u = db.users.filter(function (x) { return x.role === SUPER; })[0];
    if (!u) { console.log('No Super Admin yet. Run setup.'); return; }
    var password = tempPassword_();
    setPassword_(u, password);
    writeDb_(db);
    CacheService.getScriptCache().remove('fail:' + u.name.toLowerCase());
    console.log('Username: ' + u.name + '\n  Temporary password: ' + password);
  });
}

function api(req) {
  try {
    return route_(req || {});
  } catch (e) {
    if (e && e.status) {
      var out = { error: e.message };
      for (var k in e.extra) out[k] = e.extra[k];
      return { status: e.status, json: out };
    }
    console.error(e && e.stack || e);
    return { status: 500, json: { error: 'The server hit a problem. See Executions in Apps Script.' } };
  }
}

/* ---------- routes ---------- */
function route_(req) {
  var method = String(req.method || 'GET'), parts = String(req.path || '').split('?');
  var path = parts[0], q = query_(parts[1]), token = String(req.token || '');
  var cache = CacheService.getScriptCache();

  if (method === 'GET' && path === 'state') {
    var db0 = readDb_(), me0 = null;
    try { me0 = user_(db0, token); } catch (e) { if (!e.status) throw e; }
    return ok_({ setup: !db0.users.length, canSetup: false, user: me0 });
  }
  if (method === 'POST' && path === 'login') return login_(payload_(req));
  if (method === 'POST' && path === 'logout') { if (token) cache.remove('s:' + token); return ok_({ ok: true }); }

  var db = readDb_(), me = user_(db, token), m;

  if (path === 'users') {
    admin_(me);
    if (method === 'GET') return ok_(db.users.map(function (u) { return { name: u.name, role: u.role, created: u.created }; })
      .sort(function (a, b) { return a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1; }));
    if (method === 'POST') {
      var d = payload_(req), name = String(d.name || '').trim(), role = d.role || 'User';
      return locked_(function () {
        var db = readDb_(), me = user_(db, token);
        admin_(me);
        if (role !== 'User' && me.role !== SUPER) fail_(403, 'Only the Super Admin can create Admin logins.');
        if (['User', 'Admin', SUPER].indexOf(role) < 0) fail_(400, 'Unknown role.');
        checkFormat_(name, d.password);
        if (find_(db, name)) fail_(400, 'That username already exists.');
        db.users.push(newUser_(name, d.password, role));
        writeDb_(db);
        return ok_({ ok: true });
      });
    }
  }
  if ((m = path.match(/^users\/(.+)$/))) {
    return locked_(function () {
      var db = readDb_(), me = user_(db, token);
      admin_(me);
      var target = find_(db, decodeURIComponent(m[1]));
      if (!target) fail_(404, 'Login not found.');
      if (target.role !== 'User' && me.role !== SUPER) fail_(403, 'Only the Super Admin can change Admin logins.');
      if (method === 'PUT') {
        var password = payload_(req).password;
        checkFormat_('abc', password);
        setPassword_(target, password);
        // other sessions of that account end; the one doing the change stays
        if (target.name === me.name) cache.put('s:' + token, JSON.stringify({ n: me.name, g: target.gen }), SESSION_SECONDS);
      } else if (method === 'DELETE') {
        if (target.name === me.name) fail_(400, 'You cannot remove your own login.');
        db.users.splice(db.users.indexOf(target), 1);
      } else fail_(405, 'Not allowed.');
      writeDb_(db);
      return ok_({ ok: true });
    });
  }

  if (path === 'removed' && method === 'GET') {
    super_(me);
    return ok_(listFiles_(db, true, me, false));
  }
  if ((m = path.match(/^removed\/(\d+)$/)) && method === 'POST') {
    return locked_(function () {
      var db = readDb_();
      super_(user_(db, token));
      var f = db.files.filter(function (f) { return f.id === Number(m[1]); })[0];
      if (!f) fail_(404, 'File not found.');
      f.deleted = false;
      writeDb_(db);
      return ok_({ ok: true });
    });
  }

  if (path === 'files') {
    if (method === 'GET') return ok_(listFiles_(db, false, me, true));
    if (method === 'POST') {
      var bytes = fileBytes_(req);
      var fname = String(q.name || 'workbook.xlsx').replace(/[\\\/:*?"<>|\x00-\x1f]/g, '_').slice(-150);
      return locked_(function () {
        var db = readDb_(), me = user_(db, token), id = db.nextId++;
        var f = { id: id, name: fname, deleted: false, versions: [] };
        addVersion_(f, bytes, me.name, 'Uploaded', req.counts);
        db.files.push(f);
        writeDb_(db);
        return ok_({ id: id, v: 1 });
      });
    }
  }
  if ((m = path.match(/^files\/(\d+)(\/versions|\/ping)?$/))) {
    var fid = Number(m[1]), sub = m[2] || '', file = file_(db, fid), head = last_(file);
    if (sub === '/versions' && method === 'GET') return ok_(file.versions.slice().reverse().map(function (x) {
      return { v: x.v, at: x.at, by: x.by, note: x.note, size: x.size };
    }));
    if (sub === '/ping' && method === 'GET') {
      return ok_({ v: head.v, by: head.by, online: online_(fid, me.name, true), role: me.role });
    }
    if (!sub && method === 'GET') {
      var v = q.v === undefined ? head.v : Number(q.v);
      var ver = file.versions.filter(function (x) { return x.v === v; })[0];
      if (!ver) fail_(404, 'That version does not exist.');
      var data = DriveApp.getFileById(ver.driveId).getBlob().getBytes();
      return { status: 200, file: { b64: Utilities.base64Encode(data), v: v, name: encodeURIComponent(file.name) } };
    }
    if (!sub && method === 'PUT') {
      var body = fileBytes_(req);
      return locked_(function () { // one save at a time; a save made on an old copy is refused
        var db = readDb_(), me = user_(db, token), f = file_(db, fid), h = last_(f);
        if (String(q.base) !== String(h.v)) fail_(409, h.by + ' saved a newer version.', { v: h.v, by: h.by });
        var nv = addVersion_(f, body, me.name, q.note || 'Saved', req.counts);
        writeDb_(db);
        return ok_({ v: nv });
      });
    }
    if (!sub && method === 'DELETE') {
      return locked_(function () {
        var db = readDb_();
        super_(user_(db, token));
        file_(db, fid).deleted = true; // saved copies stay in Drive
        writeDb_(db);
        return ok_({ ok: true });
      });
    }
  }
  fail_(404, 'Not found.');
}

/* ---------- login and sessions ---------- */
function login_(d) {
  var name = String(d.name || '').trim().slice(0, 40), password = String(d.password || '').slice(0, 200);
  var cache = CacheService.getScriptCache(), key = 'fail:' + name.toLowerCase();
  var fails = JSON.parse(cache.get(key) || '[]').filter(function (t) { return Date.now() - t < 300000; });
  if (fails.length >= 5) fail_(429, 'Too many wrong passwords. Wait 5 minutes.');
  var u = find_(readDb_(), name);
  var digest = pwHash_(password, u ? u.salt : '00');
  if (!u || digest !== u.hash) {
    fails.push(Date.now());
    cache.put(key, JSON.stringify(fails), 300);
    fail_(401, 'Wrong username or password.');
  }
  var token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('s:' + token, JSON.stringify({ n: u.name, g: u.gen }), SESSION_SECONDS);
  return { status: 200, token: token, json: { user: { name: u.name, role: u.role } } };
}
function user_(db, token) {
  var cache = CacheService.getScriptCache(), raw = token ? cache.get('s:' + token) : null;
  var s = raw ? JSON.parse(raw) : null, u = s && find_(db, s.n);
  if (!u || u.gen !== s.g) fail_(401, 'Please log in.');
  cache.put('s:' + token, raw, SESSION_SECONDS);
  return { name: u.name, role: u.role };
}
function admin_(me) { if (me.role !== 'Admin' && me.role !== SUPER) fail_(403, 'Only an Admin can do this.'); }
function super_(me) { if (me.role !== SUPER) fail_(403, 'Only the Super Admin can do this.'); }
function find_(db, name) {
  name = String(name).toLowerCase();
  return db.users.filter(function (u) { return u.name.toLowerCase() === name; })[0];
}
function checkFormat_(name, password) {
  if (!/^[\w .@-]{3,40}$/.test(name || '')) fail_(400, 'Username: 3 to 40 letters, numbers, spaces, . _ @ -');
  password = String(password || '');
  if (password.length < 8 || password.length > 200) fail_(400, 'Password needs at least 8 characters.');
}
function newUser_(name, password, role) {
  var u = { name: name, role: role, created: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd-MM-yyyy') };
  setPassword_(u, password);
  return u;
}
function setPassword_(u, password) {
  u.salt = Utilities.getUuid().replace(/-/g, '');
  u.hash = pwHash_(password, u.salt);
  u.gen = Utilities.getUuid(); // changes with the password, so old sessions stop working
}
function tempPassword_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 14); }
function superNames_(db) { return db.users.filter(function (u) { return u.role === SUPER; }).map(function (u) { return u.name; }).join(', '); }
function ownerOnly_() {
  var active = Session.getActiveUser().getEmail();
  if (!active || active !== Session.getEffectiveUser().getEmail()) throw new Error('Run this from the Apps Script editor as the owner.');
}

/* ---------- storage ---------- */
function folder_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('folderId');
  if (id) return DriveApp.getFolderById(id);
  var folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('folderId', folder.getId());
  return folder;
}
function readDb_() {
  var id = PropertiesService.getScriptProperties().getProperty('dbId');
  if (!id) return { users: [], files: [], nextId: 1 };
  return JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString('UTF-8'));
}
function writeDb_(db) {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('dbId');
  if (id) DriveApp.getFileById(id).setContent(JSON.stringify(db));
  else props.setProperty('dbId', folder_().createFile('portal-db.json', JSON.stringify(db), 'application/json').getId());
}
function locked_(fn) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (e) { fail_(503, 'The portal is busy. Try again.'); }
  try { return fn(); } finally { lock.releaseLock(); }
}
function file_(db, id) {
  var f = db.files.filter(function (f) { return f.id === id && !f.deleted; })[0];
  if (!f) fail_(404, 'File not found.');
  return f;
}
function last_(f) { return f.versions[f.versions.length - 1]; }
/** Every version is a new file in Drive; nothing is ever overwritten. */
function addVersion_(f, bytes, by, note, counts) {
  var v = f.versions.length ? last_(f).v + 1 : 1;
  var blob = Utilities.newBlob(bytes, XLSX, 'file' + f.id + '_v' + ('0000' + v).slice(-5) + '.xlsx');
  var driveId = folder_().createFile(blob).getId();
  f.versions.push({ v: v, at: Date.now() / 1000, by: by, note: String(note).slice(0, 200), size: bytes.length,
    counts: cleanCounts_(counts), driveId: driveId });
  return v;
}
function cleanCounts_(value) {
  var out = {};
  try {
    var data = JSON.parse(value || '{}');
    Object.keys(data).slice(0, 60).forEach(function (k) { out[k.slice(0, 60)] = parseInt(data[k], 10) || 0; });
  } catch (e) { }
  return out;
}
function listFiles_(db, deleted, me, withDetail) {
  return db.files.filter(function (f) { return !!f.deleted === deleted; }).map(function (f) {
    var h = last_(f), row = { id: f.id, name: f.name, v: h.v, at: h.at, by: h.by };
    if (withDetail) { row.counts = h.counts; row.online = online_(f.id, me.name, false); }
    return row;
  }).sort(function (a, b) { return b.at - a.at; });
}
function online_(fid, me, mark) {
  var cache = CacheService.getScriptCache(), key = 'on:' + fid, now = Date.now();
  var seen = JSON.parse(cache.get(key) || '{}');
  Object.keys(seen).forEach(function (n) { if (now - seen[n] > ONLINE_MS) delete seen[n]; });
  if (mark) { seen[me] = now; cache.put(key, JSON.stringify(seen), 120); }
  return Object.keys(seen).filter(function (n) { return n !== me; }).sort();
}

/* ---------- requests ---------- */
function ok_(json) { return { status: 200, json: json }; }
function fail_(status, message, extra) { var e = new Error(message); e.status = status; e.extra = extra || {}; throw e; }
function query_(s) {
  var q = {};
  String(s || '').split('&').forEach(function (p) {
    var i = p.indexOf('=');
    if (i > 0) q[p.slice(0, i)] = decodeURIComponent(p.slice(i + 1));
  });
  return q;
}
function payload_(req) {
  try {
    var d = JSON.parse(String(req.body || '{}').slice(0, 10000));
    if (d && typeof d === 'object') return d;
  } catch (e) { }
  fail_(400, 'Bad request.');
}
function fileBytes_(req) {
  var b64 = String(req.file || '');
  if (b64.length > MAX_FILE * 4 / 3 + 8) fail_(413, 'The file is too large (20 MB limit).');
  var bytes;
  try {
    bytes = Utilities.base64Decode(b64);
    var names = Utilities.unzip(Utilities.newBlob(bytes, 'application/zip', 'check.zip')).map(function (x) { return x.getName(); });
    if (names.indexOf('xl/workbook.xml') < 0) throw new Error('no workbook');
  } catch (e) { fail_(400, 'That is not a valid .xlsx file.'); }
  return bytes;
}

/* ---------- password hashing: PBKDF2-HMAC-SHA256 ---------- */
var K_ = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
  0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
  0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
  0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
function compress_(h, block, w) {
  var i, x, y;
  for (i = 0; i < 16; i++) w[i] = block[i];
  for (i = 16; i < 64; i++) {
    x = w[i - 15]; y = w[i - 2];
    w[i] = (w[i - 16] + ((x >>> 7 | x << 25) ^ (x >>> 18 | x << 14) ^ (x >>> 3)) + w[i - 7] + ((y >>> 17 | y << 15) ^ (y >>> 19 | y << 13) ^ (y >>> 10))) | 0;
  }
  var a = h[0], b = h[1], c = h[2], d = h[3], e = h[4], f = h[5], g = h[6], k = h[7];
  for (i = 0; i < 64; i++) {
    var t1 = (k + ((e >>> 6 | e << 26) ^ (e >>> 11 | e << 21) ^ (e >>> 25 | e << 7)) + ((e & f) ^ (~e & g)) + K_[i] + w[i]) | 0;
    var t2 = (((a >>> 2 | a << 30) ^ (a >>> 13 | a << 19) ^ (a >>> 22 | a << 10)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
    k = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
  }
  h[0] = (h[0] + a) | 0; h[1] = (h[1] + b) | 0; h[2] = (h[2] + c) | 0; h[3] = (h[3] + d) | 0;
  h[4] = (h[4] + e) | 0; h[5] = (h[5] + f) | 0; h[6] = (h[6] + g) | 0; h[7] = (h[7] + k) | 0;
}
function start_() { return [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19]; }
/** Finish a hash from state h after "done" bytes, adding the given bytes. */
function finish_(h, bytes, done) {
  var data = bytes.slice(), bits = (done + bytes.length) * 8, w = new Array(64), block = new Array(16);
  data.push(0x80);
  while (data.length % 64 !== 56) data.push(0);
  data.push(0, 0, 0, 0, (bits >>> 24) & 255, (bits >>> 16) & 255, (bits >>> 8) & 255, bits & 255);
  h = h.slice();
  for (var o = 0; o < data.length; o += 64) {
    for (var i = 0; i < 16; i++) block[i] = (data[o + 4 * i] << 24) | (data[o + 4 * i + 1] << 16) | (data[o + 4 * i + 2] << 8) | data[o + 4 * i + 3];
    compress_(h, block, w);
  }
  return h;
}
function toBytes_(words) {
  var out = [];
  words.forEach(function (x) { out.push((x >>> 24) & 255, (x >>> 16) & 255, (x >>> 8) & 255, x & 255); });
  return out;
}
function pwHash_(password, saltHex) {
  var key = unescape(encodeURIComponent(password)).split('').map(function (c) { return c.charCodeAt(0); });
  if (key.length > 64) key = toBytes_(finish_(start_(), key, 0));
  var salt = (saltHex.match(/../g) || []).map(function (x) { return parseInt(x, 16); });
  var inner = [], outer = [], w = new Array(64), i, j;
  for (i = 0; i < 16; i++) {
    var word = 0;
    for (j = 0; j < 4; j++) word = (word << 8) | (key[4 * i + j] || 0);
    inner[i] = word ^ 0x36363636; outer[i] = word ^ 0x5c5c5c5c;
  }
  var hi = start_(), ho = start_();
  compress_(hi, inner, w); compress_(ho, outer, w);
  var u = finish_(ho, toBytes_(finish_(hi, salt.concat([0, 0, 0, 1]), 64)), 64), t = u.slice();
  var block = [0, 0, 0, 0, 0, 0, 0, 0, 0x80000000 | 0, 0, 0, 0, 0, 0, 0, (64 + 32) * 8];
  for (var n = 1; n < ITERATIONS; n++) {
    for (i = 0; i < 8; i++) block[i] = u[i];
    var a = hi.slice(); compress_(a, block, w);
    for (i = 0; i < 8; i++) block[i] = a[i];
    u = ho.slice(); compress_(u, block, w);
    for (i = 0; i < 8; i++) t[i] ^= u[i];
  }
  return toBytes_(t).map(function (b) { return ('0' + b.toString(16)).slice(-2); }).join('');
}
