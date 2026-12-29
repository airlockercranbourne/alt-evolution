/**
 * ALT EVOLUTION : Google Sheets backend (Air Locker Training Cranbourne)
 * This file is pasted into the Apps Script project attached to the "ALT Evolution Data" sheet.
 * No codes, PINs or member details live in this file. They live in the sheet only.
 *
 * First time: run setup() once. It makes every tab and fills in the starting text.
 */
var TZ = 'Australia/Melbourne';
var TABS = {
  'Settings': ['Setting', 'Value', 'What it does'],
  'Members': ['ID', 'Name', 'Email', 'PIN (scrambled)', 'Coach', 'Active', 'On leaderboard', 'Joined', 'Meal plan', 'Coach note', 'PIN reset asked', 'Photo consent', 'Consent name', 'Agreed to T&Cs'],
  'Daily Log': ['Date', 'ID', 'Name', 'Steps', 'Water', 'Sleep', 'Session', 'Nutrition', 'Habits', 'Notes', 'Step photo', 'Updated'],
  'Meal Plans': ['Plan name', 'Calories', 'Google Drive link', 'Active'],
  'Learn': ['Title', 'Message', 'Link', 'Show from', 'Visible'],
  'Check in Questions': ['Question', 'Type', 'Options', 'Active'],
  'Check ins': ['Sent', 'ID', 'Name', 'Week', 'Answers', 'Coach reply'],
  'Strength Tests': ['Exercise', 'Type', 'Target', 'Active'],
  'Strength Results': ['Saved', 'ID', 'Name', 'Test', 'Exercise', 'Value', 'Reps'],
  'Body Scans': ['Saved', 'ID', 'Name', 'Stage', 'Photo', 'File'],
  'Wall': ['Post', 'Sent', 'ID', 'Name', 'Caption', 'File', 'Hidden', 'Cheers'],
  'Wall Comments': ['Post', 'Sent', 'ID', 'Name', 'Comment', 'Hidden'],
  'Questions to Coach': ['Asked', 'ID', 'Name', 'Question', 'Coach reply', 'Replied'],
  'How to Win': ['Heading', 'Text', 'Visible'],
  'Photo Guide': ['Tip', 'Text', 'Visible']
};
var START = {
  'Settings': [
    ['Start date', '2027-02-08', 'First day of the challenge (yyyy-mm-dd)'],
    ['Weeks', '6', 'How many weeks it runs'],
    ['Steps goal', '10000', 'Daily steps goal'],
    ['Water goal', '3', 'Litres a day'],
    ['Sleep goal', '7', 'Hours a night'],
    ['Habits for a win day', '4', 'How many of the 5 habits make a win day'],
    ['Join code', '', 'Members type this once when they join. Give it only to people who have paid. Blank = nobody can join yet'],
    ['Coach code', '', 'SECRET. Coaches type this when they join to get the Coach area. Blank = no new coaches'],
    ['Alert email', '', 'Where questions to the coaches are emailed. Blank = no emails'],
    ['Recipes link', '', 'The nutritionist website link for extra recipes'],
    ['How to register for recipes', '', 'Steps members follow to register for the extra recipes'],
    ['Welcome message', 'Welcome to ALT Evolution. 2027 isn\'t about starting over. It\'s about evolving.', 'Shows on the Today page']
  ],
  'Strength Tests': [
    ['Block Run', 'time', 'Run for time', 'YES'],
    ['BB Back Squat', 'weight', '6 to 8 reps', 'YES'],
    ['DB Chest Press', 'weight', '6 to 8 reps', 'YES'],
    ['BB Bent Over Row', 'weight', '8 to 10 reps', 'YES'],
    ['BB Hip Thrust', 'weight', '8 to 10 reps', 'YES']
  ],
  'Check in Questions': [
    ['How was your week overall?', 'scale', '', 'YES'],
    ['How is your energy?', 'scale', '', 'YES'],
    ['How did you go with your meal plan?', 'choice', 'Nailed it, Mostly on track, Up and down, Need some help', 'YES'],
    ['What was your win this week?', 'text', '', 'YES'],
    ['Anything you need from your coach?', 'text', '', 'YES']
  ],
  'Learn': [
    ['You don\'t need to be perfect', 'Aim for 4 out of 5 habits. That is a win day. Miss one? Start again at the next meal, the next walk or the next session.', '', '', 'YES']
  ],
  'How to Win': [
    ['What you need to enter', 'Upload your before photos and before Evolt scan at the start, then your after photos and after Evolt scan at the end.', 'YES'],
    ['Prizes and judging', 'The coaches will share the prizes and how winners are chosen before we start.', 'YES'],
    ['Your photos', 'Only you and the coaches can see your before and after photos and your Evolt scans. We will only share them if you say yes.', 'YES']
  ],
  'Photo Guide': [
    ['Same spot, same light', 'Stand in front of a plain wall. Face the light, so it is not behind you.', 'YES'],
    ['Phone at waist height', 'Prop your phone up or ask someone to help. No mirror selfies if you can avoid it.', 'YES'],
    ['Whole body in the frame', 'Head to toe, standing tall and relaxed, arms slightly away from your body.', 'YES'],
    ['Wear the same thing', 'Fitted training gear works best. Wear the same outfit for your after photos.', 'YES'],
    ['Same time of day', 'Morning before breakfast is best, for both your before and after photos.', 'YES'],
    ['Evolt scan', 'Lay it flat or take a screenshot. Check every number is sharp and nothing is cut off.', 'YES']
  ]
};

/* ---------- entry points ---------- */
function doGet() { return out_({ ok: true, res: 'ALT Evolution is running' }); }
function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    if (!API.hasOwnProperty(b.fn)) throw new Error('Unknown request');
    return out_({ ok: true, res: API[b.fn].apply(null, b.args || []) });
  } catch (err) { return out_({ ok: false, err: String((err && err.message) || err) }); }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(function (t) {
    if (ss.getSheetByName(t)) return;
    var sh = ss.insertSheet(t), h = TABS[t];
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setNumberFormat('@');
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#0033a6').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    if (START[t]) sh.getRange(2, 1, START[t].length, START[t][0].length).setValues(START[t]);
  });
  secret_(); folder_('');
}

/* ---------- helpers ---------- */
function sh_(t) { return SpreadsheetApp.getActive().getSheetByName(t); }
function all_(t) {
  var v = sh_(t).getDataRange().getValues(), h = v[0], r = [];
  for (var i = 1; i < v.length; i++) {
    if (v[i].join('') === '') continue;
    var o = { _r: i + 1 };
    for (var j = 0; j < h.length; j++) o[h[j]] = v[i][j] instanceof Date ? day_(v[i][j]) : v[i][j];
    r.push(o);
  }
  return r;
}
function safe_(v) { v = v == null ? '' : String(v); return /^[=+\-@']/.test(v) ? "'" + v : v; }
function add_(t, o) { sh_(t).appendRow(TABS[t].map(function (h) { return safe_(o[h]); })); }
function set_(t, row, o) { Object.keys(o).forEach(function (h) { sh_(t).getRange(row, TABS[t].indexOf(h) + 1).setValue(safe_(o[h])); }); }
function yes_(v) { return /^(yes|true|y|1)$/i.test(String(v).trim()); }
function n_(v) { var x = parseFloat(String(v).replace(/,/g, '')); return isFinite(x) ? x : 0; }
function clip_(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }
function day_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function today_() { return day_(new Date()); }
function plus_(iso, n) { return new Date(Date.parse(iso + 'T00:00:00Z') + n * 864e5).toISOString().slice(0, 10); }
function gap_(a, b) { return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 864e5); }
function lock_(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { SpreadsheetApp.flush(); l.releaseLock(); } }
function prop_(k, make) { var p = PropertiesService.getScriptProperties(), v = p.getProperty(k); if (!v) { v = make(); p.setProperty(k, v); } return v; }
function secret_() { return prop_('SECRET', function () { return Utilities.getUuid() + Utilities.getUuid(); }); }
function sign_(t) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(t, secret_())).replace(/=+$/, ''); }
function tidy_(s) { return String(s).toLowerCase().replace(/\s+/g, ' ').trim(); }

function cfg_() {
  var m = {}; all_('Settings').forEach(function (r) { m[r.Setting] = String(r.Value); });
  var weeks = n_(m['Weeks']) || 6, start = m['Start date'] || '2027-02-08';
  return { raw: m, pub: {
    start: start, weeks: weeks, end: plus_(start, weeks * 7 - 1), today: today_(),
    steps: n_(m['Steps goal']) || 10000, water: n_(m['Water goal']) || 3, sleep: n_(m['Sleep goal']) || 7,
    win: n_(m['Habits for a win day']) || 4, welcome: m['Welcome message'] || ''
  } };
}
function who_(token) {
  var p = String(token || '').split('.');
  var m = all_('Members').filter(function (x) { return x.ID === p[0]; })[0];
  if (!m || !m['PIN (scrambled)'] || p[1] !== sign_(m.ID + '|' + m['PIN (scrambled)'])) throw new Error('LOGIN');
  if (!yes_(m.Active)) throw new Error('Your account is paused. Please talk to one of the coaches.');
  m.coach = yes_(m.Coach);
  return m;
}
function coach_(token) { var m = who_(token); if (!m.coach) throw new Error('Coaches only'); return m; }
function token_(m) { return m.ID + '.' + sign_(m.ID + '|' + m['PIN (scrambled)']); }
function pin_(id, pin) { if (!/^\d{4}$/.test(String(pin))) throw new Error('Your PIN needs to be 4 numbers'); return sign_('pin|' + id + '|' + pin); }
function short_(name) { var p = String(name).trim().split(/\s+/); return p.length > 1 ? p[0] + ' ' + p[p.length - 1].charAt(0).toUpperCase() + '.' : p[0]; }
/* Slows down guessing. Counts wrong tries for 10 minutes. */
function tries_(key, max) {
  var c = CacheService.getScriptCache(), k = 'try_' + sign_(key).slice(0, 40), n = Number(c.get(k) || 0);
  if (n >= max) throw new Error('Too many tries. Please wait 10 minutes and try again.');
  return function () { c.put(k, String(n + 1), 600); };
}
/* Coaches and accounts named "Test ..." can use everything before the start date. */
function tester_(m) { return m.coach || /^test\b/i.test(m.Name); }

/* ---------- photos (private Drive folder) ---------- */
function folder_(sub) {
  var root = DriveApp.getFolderById(prop_('FOLDER', function () { return DriveApp.createFolder('ALT Evolution Photos (private)').getId(); }));
  if (!sub) return root;
  var it = root.getFoldersByName(sub);
  return it.hasNext() ? it.next() : root.createFolder(sub);
}
function blob_(dataUrl, name) {
  var m = /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+\/=]+)$/.exec(String(dataUrl));
  if (!m) throw new Error('That file did not look like a photo. Please try another one.');
  if (m[2].length > 6e6) throw new Error('That photo is too big. Please try a smaller one.');
  return Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + (m[1] === 'image/png' ? '.png' : '.jpg'));
}
function save_(sub, dataUrl, name) { return folder_(sub).createFile(blob_(dataUrl, name)).getId(); }

/* Finds the step count in the words Google reads off a screenshot. Returns 0 if not sure. */
function findSteps_(text) {
  var t = String(text).replace(/[\u00a0\t]/g, ' ').replace(/(\d)[ ]?[,.][ ]?(\d{3})(?!\d)/g, '$1$2').replace(/(\d) (\d{3})(?!\d)/g, '$1$2');
  var ok = function (n) { return n >= 50 && n <= 100000; }, m, re, hits = [];
  re = /(\d{2,6})\s*(?:\/|of)\s*\d{4,6}\s*steps?/gi; while ((m = re.exec(t))) if (ok(+m[1])) hits.push(+m[1]);
  if (hits.length) return hits[0];
  t = t.replace(/(?:goal|target)\s*:?\s*\d+(\s*steps?)?/gi, ' ').replace(/(?:\/|\bof\b)\s*\d{4,6}/gi, ' ');
  re = /(\d{2,6})\s*steps?\b/gi; while ((m = re.exec(t))) if (ok(+m[1])) hits.push(+m[1]);
  if (hits.length) return Math.max.apply(null, hits);
  re = /\bsteps?\b\D{0,40}?(\d{3,6})(?![\d:])/gi; while ((m = re.exec(t))) if (ok(+m[1])) hits.push(+m[1]);
  return hits.length ? hits[0] : 0;
}
function readText_(blob) {
  var f = Drive.Files.create({ name: 'step reader (safe to delete)', mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'en' });
  try { return DocumentApp.openById(f.id).getBody().getText(); } finally { DriveApp.getFileById(f.id).setTrashed(true); }
}

/* ---------- numbers ---------- */
function habits_(d, c) {
  return (n_(d.Steps) >= c.steps ? 1 : 0) + (n_(d.Water) >= c.water ? 1 : 0) + (n_(d.Sleep) >= c.sleep ? 1 : 0) + (yes_(d.Session) ? 1 : 0) + (yes_(d.Nutrition) ? 1 : 0);
}
function inPlay_(d, c) { return d.Date >= c.start && d.Date <= c.end; }
function board_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('board'); if (hit) return JSON.parse(hit);
  var c = cfg_().pub, wk = Math.max(0, Math.min(c.weeks - 1, Math.floor(gap_(c.start, c.today) / 7)));
  var from = plus_(c.start, wk * 7), to = plus_(from, 6), by = {}, total = 0;
  all_('Members').forEach(function (m) { by[m.ID] = { id: m.ID, name: short_(m.Name), show: yes_(m['On leaderboard']) && yes_(m.Active) && !yes_(m.Coach) && !/^test\b/i.test(m.Name), week: 0, all: 0, wins: 0, hab: 0 }; });
  all_('Daily Log').forEach(function (d) {
    var b = by[d.ID]; if (!b || !inPlay_(d, c)) return;
    var s = n_(d.Steps), h = n_(d.Habits);
    if (!/^test\b/i.test(d.Name)) total += s;
    b.all += s; b.hab += h; if (h >= c.win) b.wins++; if (d.Date >= from && d.Date <= to) b.week += s;
  });
  var days = Math.max(1, Math.min(c.weeks * 7, gap_(c.start, c.today) + 1));
  var list = Object.keys(by).map(function (k) { return by[k]; }).filter(function (b) { return b.show; });
  var top = function (f) { return list.filter(function (b) { return b[f] > 0; }).sort(function (a, b) { return b[f] - a[f]; }).slice(0, 10); };
  var r = { week: wk + 1, total: total,
    steps: top('week').map(function (b) { return { id: b.id, name: b.name, n: b.week }; }),
    habits: top('hab').map(function (b) { return { id: b.id, name: b.name, n: Math.round(b.hab / (days * 5) * 100), wins: b.wins }; }) };
  cache.put('board', JSON.stringify(r), 60);
  return r;
}
function fresh_() { CacheService.getScriptCache().remove('board'); }

function me_(m) {
  var c = cfg_(), mine = function (t) { return all_(t).filter(function (r) { return r.ID === m.ID; }); };
  var on = function (t, k) { return all_(t).filter(function (r) { return yes_(r[k || 'Visible']); }); };
  var plan = m['Meal plan'] ? all_('Meal Plans').filter(function (p) { return p['Plan name'] === m['Meal plan']; })[0] : null;
  return {
    cfg: c.pub, token: token_(m),
    me: { id: m.ID, name: m.Name, coach: m.coach, tester: tester_(m), board: yes_(m['On leaderboard']), consent: String(m['Photo consent']) },
    logs: mine('Daily Log').map(function (d) { return { date: d.Date, steps: n_(d.Steps), water: n_(d.Water), sleep: n_(d.Sleep), session: yes_(d.Session), food: yes_(d.Nutrition), habits: n_(d.Habits), notes: d.Notes, photo: d['Step photo'] }; }),
    plan: plan ? { name: plan['Plan name'], cal: plan.Calories, link: plan['Google Drive link'], note: m['Coach note'] } : null,
    recipes: { link: c.raw['Recipes link'] || '', how: c.raw['How to register for recipes'] || '' },
    scans: mine('Body Scans').map(function (s) { return { stage: s.Stage, slot: s.Photo, id: s.File }; }),
    tests: on('Strength Tests', 'Active').map(function (t) { return { name: t.Exercise, type: t.Type, target: t.Target }; }),
    results: mine('Strength Results').map(function (r) { return { test: r.Test, name: r.Exercise, v: n_(r.Value), reps: n_(r.Reps) }; }),
    questions: on('Check in Questions', 'Active').map(function (q) { return { q: q.Question, type: q.Type, options: String(q.Options).split(',').map(function (s) { return s.trim(); }).filter(String) }; }),
    checkins: mine('Check ins').map(function (r) { return { week: n_(r.Week), answers: JSON.parse(r.Answers || '[]'), reply: r['Coach reply'] }; }),
    asks: mine('Questions to Coach').map(function (r) { return { q: r.Question, at: r.Asked, reply: r['Coach reply'] }; }),
    learn: on('Learn').filter(function (l) { return !l['Show from'] || String(l['Show from']) <= c.pub.today; }).map(function (l) { return { title: l.Title, text: l.Message, link: l.Link }; }).reverse(),
    rules: on('How to Win').map(function (r) { return { h: r.Heading, t: r.Text }; }),
    guide: on('Photo Guide').map(function (r) { return { h: r.Tip, t: r.Text }; })
  };
}

/* ---------- what the app can ask for ---------- */
var API = {
  config: function () { return cfg_().pub; },
  terms: function () { return all_('How to Win').filter(function (r) { return yes_(r.Visible); }).map(function (r) { return { h: r.Heading, t: r.Text }; }); },

  signup: function (o) {
    o = o || {};
    var name = clip_(o.name, 60).replace(/\s+/g, ' '), c = cfg_().raw, code = tidy_(o.code || '');
    if (name.split(' ').length < 2) throw new Error('Please enter your first and last name');
    if (!/^\S+@\S+\.\S+$/.test(o.email || '')) throw new Error('Please enter your email');
    if (!o.agree) throw new Error('Please read and tick the terms first');
    var isCoach = !!c['Coach code'] && code === tidy_(c['Coach code']);
    if (!isCoach && !c['Join code']) throw new Error('Sign ups are not open yet. Please check back soon.');
    var miss = tries_('join', 60);
    if (!isCoach && code !== tidy_(c['Join code'])) { miss(); throw new Error('That join code is not right. Please check it or ask a coach.'); }
    return lock_(function () {
      if (all_('Members').some(function (m) { return tidy_(m.Name) === tidy_(name); })) throw new Error('That name has already joined. Please log in instead.');
      var id = 'm' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
      var m = { ID: id, Name: name, Email: clip_(o.email, 120), 'PIN (scrambled)': pin_(id, o.pin), Coach: isCoach ? 'YES' : '', Active: 'YES', 'On leaderboard': 'YES', Joined: now_(), 'Agreed to T&Cs': now_() };
      add_('Members', m); m.coach = isCoach;
      TABS.Members.forEach(function (h) { if (m[h] == null) m[h] = ''; });
      return me_(m);
    });
  },
  login: function (name, pin) {
    var miss = tries_('login|' + tidy_(name), 8);
    var m = all_('Members').filter(function (x) { return tidy_(x.Name) === tidy_(name); })[0];
    if (!m) { miss(); throw new Error('That name and PIN do not match. Please check both.'); }
    if (!m['PIN (scrambled)']) return { newPin: true };
    if (pin_(m.ID, pin) !== m['PIN (scrambled)']) { miss(); throw new Error('That name and PIN do not match. Please check both.'); }
    return me_(who_(token_(m)));
  },
  forgot: function (name) {
    var m = all_('Members').filter(function (x) { return tidy_(x.Name) === tidy_(name); })[0];
    if (m && m['PIN (scrambled)']) set_('Members', m._r, { 'PIN reset asked': now_() });
    return true;
  },
  /* A coach gives the member a one time code after a reset */
  newPin: function (name, code, pin) {
    var miss = tries_('newpin|' + tidy_(name), 8);
    return lock_(function () {
      var m = all_('Members').filter(function (x) { return tidy_(x.Name) === tidy_(name); })[0];
      if (!m || m['PIN (scrambled)'] || String(m['PIN reset asked']) !== 'CODE ' + clip_(code, 10)) { miss(); throw new Error('That reset code is not right. Please ask a coach.'); }
      m['PIN (scrambled)'] = pin_(m.ID, pin);
      set_('Members', m._r, { 'PIN (scrambled)': m['PIN (scrambled)'], 'PIN reset asked': '' });
      return me_(who_(token_(m)));
    });
  },
  changePin: function (token, pin) { var m = who_(token), p = pin_(m.ID, pin); set_('Members', m._r, { 'PIN (scrambled)': p }); m['PIN (scrambled)'] = p; return token_(m); },
  me: function (token) { return me_(who_(token)); },
  showMe: function (token, on) { var m = who_(token); set_('Members', m._r, { 'On leaderboard': on ? 'YES' : 'NO' }); fresh_(); return true; },
  consent: function (token, yes, name) {
    var m = who_(token); if (yes && !clip_(name, 60)) throw new Error('Please type your name to agree');
    set_('Members', m._r, { 'Photo consent': (yes ? 'YES ' : 'NO ') + now_(), 'Consent name': yes ? clip_(name, 60) : '' }); return true;
  },

  saveDay: function (token, d) {
    var m = who_(token), c = cfg_().pub, date = String(d.date);
    if (!/^\d{4}-\d\d-\d\d$/.test(date) || date > c.today) throw new Error('That day has not happened yet');
    if (!tester_(m) && (date < c.start || date > c.end)) throw new Error('That day is outside the challenge');
    var row = { Date: date, ID: m.ID, Name: m.Name, Steps: Math.min(100000, Math.max(0, Math.round(n_(d.steps)))), Water: Math.min(15, Math.max(0, n_(d.water))), Sleep: Math.min(24, Math.max(0, n_(d.sleep))), Session: d.session ? 'YES' : '', Nutrition: d.food ? 'YES' : '', Notes: clip_(d.notes, 1000), Updated: now_() };
    row.Habits = habits_(row, c);
    return lock_(function () {
      var old = all_('Daily Log').filter(function (r) { return r.ID === m.ID && r.Date === date; })[0];
      var ids = folderIds_(m.ID, d.photo); row['Step photo'] = ids || (old ? old['Step photo'] : '');
      if (old) sh_('Daily Log').getRange(old._r, 1, 1, TABS['Daily Log'].length).setValues([TABS['Daily Log'].map(function (h) { return safe_(row[h]); })]);
      else add_('Daily Log', row);
      fresh_(); return row.Habits;
    });
  },
  readSteps: function (token, dataUrl, date) {
    var m = who_(token), blob = blob_(dataUrl, m.Name + ' steps ' + clip_(date, 10)), id = folder_('Steps').createFile(blob).getId(), n = 0;
    CacheService.getScriptCache().put('step_' + id, m.ID, 21600);
    try { n = findSteps_(readText_(blob)); } catch (e) { console.warn('Step reader: ' + e); }
    return { id: id, steps: n };
  },
  board: function (token) { who_(token); return board_(); },

  saveScan: function (token, stage, slot, dataUrl) {
    var m = who_(token);
    if (['Before', 'After'].indexOf(stage) < 0 || ['Front', 'Back', 'Side 1', 'Side 2', 'Evolt scan'].indexOf(slot) < 0) throw new Error('Please pick a photo box');
    var id = save_('Body Scans', dataUrl, m.Name + ' ' + stage + ' ' + slot);
    return lock_(function () {
      var old = all_('Body Scans').filter(function (r) { return r.ID === m.ID && r.Stage === stage && r.Photo === slot; })[0];
      if (old) set_('Body Scans', old._r, { File: id, Saved: now_() });
      else add_('Body Scans', { Saved: now_(), ID: m.ID, Name: m.Name, Stage: stage, Photo: slot, File: id });
      return id;
    });
  },
  /* A photo is only sent to people allowed to see it */
  photo: function (token, id) {
    var m = who_(token);
    var ok = all_('Wall').some(function (r) { return r.File === id && (!yes_(r.Hidden) || m.coach); }) ||
      all_('Body Scans').some(function (r) { return r.File === id && (r.ID === m.ID || m.coach); }) ||
      all_('Daily Log').some(function (r) { return r['Step photo'] === id && (r.ID === m.ID || m.coach); });
    if (!id || !ok) throw new Error('Photo not found');
    var b = DriveApp.getFileById(id).getBlob();
    return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  },

  wall: function (token, skip) {
    var m = who_(token), com = all_('Wall Comments').filter(function (c) { return !yes_(c.Hidden); }), size = 10; skip = Math.max(0, n_(skip));
    var posts = all_('Wall').filter(function (p) { return !yes_(p.Hidden); }).reverse();
    return { more: posts.length > skip + size, posts: posts.slice(skip, skip + size).map(function (p) {
      var ch = String(p.Cheers || '').split(',').filter(String);
      return { id: p.Post, name: short_(p.Name), at: p.Sent, text: p.Caption, photo: p.File, mine: p.ID === m.ID, cheers: ch.length, cheered: ch.indexOf(m.ID) >= 0,
        comments: com.filter(function (c) { return c.Post === p.Post; }).map(function (c) { return { name: short_(c.Name), text: c.Comment }; }) };
    }) };
  },
  post: function (token, text, dataUrl) {
    var m = who_(token); text = clip_(text, 300); if (!text && !dataUrl) throw new Error('Add a photo or a few words first');
    var id = dataUrl ? save_('Wall', dataUrl, m.Name + ' wall') : '';
    return lock_(function () { add_('Wall', { Post: 'w' + Utilities.getUuid().slice(0, 8), Sent: now_(), ID: m.ID, Name: m.Name, Caption: text, File: id }); return true; });
  },
  cheer: function (token, post) {
    var m = who_(token);
    return lock_(function () {
      var p = all_('Wall').filter(function (r) { return r.Post === post; })[0]; if (!p) throw new Error('That post has gone');
      var c = String(p.Cheers || '').split(',').filter(String), i = c.indexOf(m.ID); if (i < 0) c.push(m.ID); else c.splice(i, 1);
      set_('Wall', p._r, { Cheers: c.join(',') }); return c.length;
    });
  },
  comment: function (token, post, text) {
    var m = who_(token); text = clip_(text, 200); if (!text) throw new Error('Write a few words first');
    return lock_(function () { add_('Wall Comments', { Post: post, Sent: now_(), ID: m.ID, Name: m.Name, Comment: text }); return true; });
  },
  hidePost: function (token, post) {
    var m = who_(token), p = all_('Wall').filter(function (r) { return r.Post === post; })[0];
    if (!p || (p.ID !== m.ID && !m.coach)) throw new Error('You can only remove your own posts');
    set_('Wall', p._r, { Hidden: 'YES' }); return true;
  },

  checkin: function (token, week, answers) {
    var m = who_(token); week = n_(week);
    return lock_(function () {
      if (all_('Check ins').some(function (r) { return r.ID === m.ID && n_(r.Week) === week; })) throw new Error('You have already checked in this week. Nice work!');
      add_('Check ins', { Sent: now_(), ID: m.ID, Name: m.Name, Week: week, Answers: JSON.stringify((answers || []).slice(0, 20).map(function (a) { return { q: clip_(a.q, 200), a: clip_(a.a, 1000) }; })) });
      return true;
    });
  },
  strength: function (token, test, list) {
    var m = who_(token); if (['Start', 'Retest'].indexOf(test) < 0) throw new Error('Please pick Start test or Retest');
    return lock_(function () {
      var done = all_('Strength Results').filter(function (r) { return r.ID === m.ID && r.Test === test; }).map(function (r) { return r.Exercise; });
      var names = all_('Strength Tests').map(function (t) { return t.Exercise; }), n = 0;
      (list || []).forEach(function (r) { if (n_(r.v) > 0 && names.indexOf(r.name) >= 0 && done.indexOf(r.name) < 0) { n++; add_('Strength Results', { Saved: now_(), ID: m.ID, Name: m.Name, Test: test, Exercise: r.name, Value: n_(r.v), Reps: n_(r.reps) || '' }); } });
      if (!n) throw new Error('Please fill in at least one test'); return n;
    });
  },
  ask: function (token, q) {
    var m = who_(token); q = clip_(q, 1000); if (!q) throw new Error('Type your question first');
    lock_(function () { add_('Questions to Coach', { Asked: now_(), ID: m.ID, Name: m.Name, Question: q }); });
    var to = cfg_().raw['Alert email'];
    if (to) try { MailApp.sendEmail(to, 'ALT Evolution question from ' + m.Name, m.Name + ' asked:\n\n' + q + '\n\nReply in the Coach area of the app.'); } catch (e) { console.warn(e); }
    return true;
  },

  /* ---------- coach area ---------- */
  coachData: function (token) {
    coach_(token); var c = cfg_().pub, logs = all_('Daily Log'), scans = all_('Body Scans'), chk = all_('Check ins'), res = all_('Strength Results');
    return {
      plans: all_('Meal Plans').filter(function (p) { return yes_(p.Active); }).map(function (p) { return { name: p['Plan name'], cal: p.Calories }; }),
      members: all_('Members').map(function (m) {
        var l = logs.filter(function (d) { return d.ID === m.ID && inPlay_(d, c); });
        return { id: m.ID, name: m.Name, email: m.Email, coach: yes_(m.Coach), active: yes_(m.Active), plan: m['Meal plan'], note: m['Coach note'], reset: String(m['PIN reset asked']), consent: String(m['Photo consent']),
          wins: l.filter(function (d) { return n_(d.Habits) >= c.win; }).length, days: l.length, steps: l.reduce(function (a, d) { return a + n_(d.Steps); }, 0), last: l.map(function (d) { return d.Date; }).sort().pop() || '',
          scans: scans.filter(function (s) { return s.ID === m.ID; }).map(function (s) { return { stage: s.Stage, slot: s.Photo, id: s.File }; }),
          strength: res.filter(function (r) { return r.ID === m.ID; }).map(function (r) { return { test: r.Test, name: r.Exercise, v: n_(r.Value), reps: n_(r.Reps) }; }) };
      }),
      asks: all_('Questions to Coach').map(function (q) { return { row: q._r, at: q.Asked, name: q.Name, q: q.Question, reply: q['Coach reply'] }; }).reverse(),
      checkins: chk.map(function (r) { return { row: r._r, name: r.Name, week: n_(r.Week), answers: JSON.parse(r.Answers || '[]'), reply: r['Coach reply'] }; }).reverse()
    };
  },
  coachPlan: function (token, id, plan, note) {
    coach_(token); var m = all_('Members').filter(function (x) { return x.ID === id; })[0]; if (!m) throw new Error('Member not found');
    if (plan && !all_('Meal Plans').some(function (p) { return p['Plan name'] === plan; })) throw new Error('That plan is not in the Meal Plans tab');
    set_('Members', m._r, { 'Meal plan': plan, 'Coach note': clip_(note, 300) }); return true;
  },
  coachReply: function (token, kind, row, text) {
    coach_(token); row = n_(row); text = clip_(text, 1500); if (row < 2) throw new Error('Not found');
    if (kind === 'ask') set_('Questions to Coach', row, { 'Coach reply': text, Replied: now_() }); else set_('Check ins', row, { 'Coach reply': text });
    return true;
  },
  coachTip: function (token, title, text, link) {
    coach_(token); if (!clip_(title, 120)) throw new Error('Add a title first');
    if (link && !/^https:\/\//.test(link)) throw new Error('The link needs to start with https://');
    add_('Learn', { Title: clip_(title, 120), Message: clip_(text, 3000), Link: clip_(link, 500), Visible: 'YES' }); return true;
  },
  coachResetPin: function (token, id) {
    coach_(token); var m = all_('Members').filter(function (x) { return x.ID === id; })[0]; if (!m) throw new Error('Member not found');
    var code = String(parseInt(sign_(Utilities.getUuid()).split('').map(function (c) { return c.charCodeAt(0) % 10; }).join('').slice(0, 6), 10) + 1000000).slice(1);
    set_('Members', m._r, { 'PIN (scrambled)': '', 'PIN reset asked': 'CODE ' + code }); return code;
  },
  coachActive: function (token, id, on) {
    coach_(token); var m = all_('Members').filter(function (x) { return x.ID === id; })[0]; if (!m) throw new Error('Member not found');
    set_('Members', m._r, { Active: on ? 'YES' : 'NO' }); fresh_(); return true;
  }
};
/* Only accepts a step photo this member uploaded themselves */
function folderIds_(memberId, id) { return id && CacheService.getScriptCache().get('step_' + id) === memberId ? id : ''; }
