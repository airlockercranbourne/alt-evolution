/* PREVIEW MODE. Runs the real backend.js inside the browser with made up members, so the team can
   click around before the Google Sheet is connected. Nothing here is saved or sent anywhere. */
(function (g) {
  var chain = function () { return new Proxy({}, { get: function (t, k) { return function () { return chain(); }; } }); };
  function Sheet(name) { this.name = name; this.v = []; }
  Sheet.prototype = {
    getMaxRows: function () { return 1000; }, getMaxColumns: function () { return 26; }, setFrozenRows: function () {},
    getDataRange: function () { var v = this.v, w = Math.max.apply(null, v.map(function (r) { return r.length; }).concat(1)); return { getValues: function () { return v.map(function (r) { r = r.slice(); while (r.length < w) r.push(''); return r; }); } }; },
    appendRow: function (r) { this.v.push(r.map(clean)); },
    getRange: function (r, c, nr, nc) {
      var v = this.v, put = function (rows) { rows.forEach(function (row, i) { while (v.length < r + i) v.push([]); row.forEach(function (x, j) { v[r - 1 + i][c - 1 + j] = clean(x); }); for (var k = 0; k < v[r - 1 + i].length; k++) if (v[r - 1 + i][k] == null) v[r - 1 + i][k] = ''; }); return chain(); };
      return { setNumberFormat: function () { return this; }, setValues: put, setValue: function (x) { return put([[x]]); } };
    }
  };
  function clean(x) { x = x == null ? '' : String(x); return x.charAt(0) === "'" ? x.slice(1) : x; }
  var tabs = {}, book = { getSheetByName: function (n) { return tabs[n] || null; }, insertSheet: function (n) { return (tabs[n] = new Sheet(n)); } };
  var files = {}, store = {}, cache = {}, seq = 0;
  var hash = function (s) { var h1 = 0xdeadbeef, h2 = 0x41c6ce57; for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i); h1 = Math.imul(h1 ^ c, 2654435761); h2 = Math.imul(h2 ^ c, 1597334677); } return (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36); };
  var file = function (id) { return { getId: function () { return id; }, getBlob: function () { return files[id]; }, setTrashed: function () {} }; };
  var folder = { getId: function () { return 'root'; }, getFoldersByName: function () { return { hasNext: function () { return true; }, next: function () { return folder; } }; }, createFolder: function () { return folder; }, createFile: function (b) { var id = 'f' + (++seq); files[id] = b; return file(id); } };
  g.SpreadsheetApp = { getActive: function () { return book; }, flush: function () {} };
  g.LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  g.CacheService = { getScriptCache: function () { return { get: function (k) { return cache[k] || null; }, put: function (k, v) { cache[k] = v; }, remove: function (k) { delete cache[k]; } }; } };
  g.PropertiesService = { getScriptProperties: function () { return { getProperty: function (k) { return store[k] || null; }, setProperty: function (k, v) { store[k] = v; } }; } };
  g.Utilities = {
    getUuid: function () { return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function () { return Math.floor(Math.random() * 16).toString(16); }); },
    formatDate: function (d, tz, f) { var p = {}; new Intl.DateTimeFormat('en-AU', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).formatToParts(d).forEach(function (x) { p[x.type] = x.value; }); return f.replace('yyyy', p.year).replace('MM', p.month).replace('dd', p.day).replace('HH', p.hour).replace('mm', p.minute); },
    computeHmacSha256Signature: function (t, s) { return hash(s + t) + hash(t + s) + hash(t); }, base64EncodeWebSafe: function (x) { return x; },
    base64Decode: function (x) { return x; }, base64Encode: function (x) { return x; },
    newBlob: function (b, type) { return { getContentType: function () { return type; }, getBytes: function () { return b; } }; }
  };
  g.DriveApp = { createFolder: function () { return folder; }, getFolderById: function () { return folder; }, getFileById: file };
  g.Drive = { Files: { create: function () { return { id: 'ocr' }; } } };
  g.DocumentApp = { openById: function () { return { getBody: function () { return { getText: function () { return g.DEMO_OCR || 'Today\n9,482\nsteps\nGoal 10,000'; } }; } }; } };
  g.ContentService = { MimeType: {}, createTextOutput: function (s) { return { s: s, setMimeType: function () { return this; } }; } };
  g.MailApp = { sendEmail: function () {} };

  g.DEMO = {
    /* Pretends it is Thursday of week 3 so every screen has something on it. ?early=1 shows it before the start. */
    seed: function (early) {
      var real = g.Date, base = early ? '2027-01-28T01:00:00Z' : '2027-02-25T01:00:00Z', shift = real.parse(base) - real.now();
      g.today_ = function () { return g.day_(new real(real.now() + shift)); };
      g.now_ = function () { return g.Utilities.formatDate(new real(real.now() + shift), 'Australia/Melbourne', 'yyyy-MM-dd HH:mm'); };
      g.setup();
      var set = function (k, v) { var r = g.all_('Settings').filter(function (x) { return x.Setting === k; })[0]; g.set_('Settings', r._r, { Value: v }); };
      set('Join code', 'demo'); set('Coach code', 'coach'); set('Recipes link', 'https://example.com'); set('How to register for recipes', '1. Tap the button below\n2. Register with your email\n3. Pick a recipe and get cooking');
      [['Female 1500', '1500'], ['Female 1700', '1700'], ['Male 2200', '2200'], ['Male 2550', '2550']].forEach(function (p) { g.add_('Meal Plans', { 'Plan name': p[0], Calories: p[1], 'Google Drive link': 'https://example.com', Active: 'YES' }); });
      var tok = {}, join = function (n, code) { return (tok[n] = g.API.signup({ name: n, email: 'demo@example.com', pin: '1234', code: code || 'demo', agree: true }).token); };
      ['Alex Demo', 'Jamie Sample', 'Riley Example', 'Casey Preview', 'Morgan Trial', 'Taylor Pretend'].forEach(function (n) { join(n); }); join('Coach Demo', 'coach');
      if (!early) Object.keys(tok).slice(0, 6).forEach(function (n, k) {
        for (var i = 0; i < 17; i++) if ((i * 7 + k) % (9 - k) !== 0) g.API.saveDay(tok[n], { date: g.plus_('2027-02-08', i), steps: 7600 + ((i * 1733 + k * 911) % 6200), water: 2 + ((i + k) % 3), sleep: 6 + ((i + k) % 3), session: (i + k) % 2 === 0, food: (i + k) % 4 !== 0 });
      });
      g.API.post(tok['Jamie Sample'], 'First session back and my legs know about it. Week 3, let\'s go!'); g.API.post(tok['Riley Example'], 'Sunrise walk done before work. 6,000 steps by 7am 💙');
      var w = g.API.wall(tok['Alex Demo'], 0).posts; g.API.cheer(tok['Casey Preview'], w[0].id); g.API.cheer(tok['Morgan Trial'], w[0].id); g.API.comment(tok['Casey Preview'], w[0].id, 'That is so good Riley!');
      g.API.ask(tok['Alex Demo'], 'Can I swap the chicken for tofu on my plan?'); g.API.ask(tok['Jamie Sample'], 'Is it ok to do my retest on a Saturday?');
      g.API.coachReply(tok['Coach Demo'], 'ask', 2, 'Yes for sure! Keep the protein about the same and you are good to go.');
      g.API.coachPlan(tok['Coach Demo'], g.all_('Members')[0].ID, 'Female 1700', 'Eat your biggest meal after training.');
      g.API.strength(tok['Alex Demo'], 'Start', [{ name: 'Block Run', v: 312 }, { name: 'BB Back Squat', v: 50, reps: 8 }, { name: 'DB Chest Press', v: 14, reps: 7 }]);
      return tok;
    },
    call: function (fn, args) { return JSON.parse(g.doPost({ postData: { contents: JSON.stringify({ fn: fn, args: args }) } }).s); }
  };
})(window);
