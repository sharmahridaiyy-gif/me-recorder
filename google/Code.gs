/**
 * CSA M&E recorder. Paste into Extensions > Apps Script of the Google Sheet that stores everything.
 * See SETUP.md. To change a question, edit CONFIG below.
 *
 * @OnlyCurrentDoc
 */

const CONFIG = {
  title: 'M&E recorder',
  locations: ['Ghaziabad, UP', 'Delhi', 'Noida, UP', 'Project'],
  classes: ['Class 1', 'Class 2', 'Class 3', 'Class 4', 'Class 5', 'Class 6', 'Class 7', 'Class 8', 'Class 9', 'Class 10', 'Class 11', 'Class 12', 'College', 'Adult / NA'],
  genders: ['Female', 'Male', 'Other', 'Prefer not to say'],
  maxChildren: 10,
  // o: the answers saved in the Sheet. l: shorter words shown on buttons. good: the answers counted as good.
  // multi: several answers allowed. none: the answer that means "knows none". other: opens a box to type in.
  questions: [
    { k: 'q1', t: 'At what age do you think a child becomes an adult?', r: 'Knows 18 is the adult age', c: 'Adult age', g: 'The adult age',
      o: ['Below 14 years', '14–17 years', '18 years', '21 years', "I don't know"], l: ['Below 14', '14–17', '18 years', '21 years', "I don't know"], s: ['Under 14', '14–17', '18', '21', 'Unsure'], good: ['18 years'] },
    { k: 'q2', t: 'Do you know the difference between safe touch and unsafe touch?', r: 'Knows safe from unsafe touch', c: 'Knows safe and unsafe touch', g: 'Safe and unsafe touch',
      o: ['Yes', 'No'], good: ['Yes'] },
    { k: 'q3', t: 'Do you feel comfortable talking to someone you trust if you have questions or concerns about your body?', r: 'Comfortable talking to someone', c: 'Comfortable talking', g: 'Feeling comfortable talking to someone',
      o: ['Yes', 'No'], good: ['Yes'] },
    { k: 'q4', t: 'Do you think a child is ever at fault if someone touches them inappropriately?', r: "Knows it is never the child's fault", c: "Is it ever the child's fault", g: "That it is never the child's fault",
      o: ['Yes', 'No', 'Maybe'], good: ['No'] },
    { k: 'q5', t: 'Do you know what Child Sexual Abuse (CSA) means?', r: 'Knows what CSA means', c: 'Knows what CSA means', g: 'What CSA means',
      o: ['Yes', 'No'], good: ['Yes'] },
    { k: 'q6', t: 'Do you know any helpline number that you can call in an emergency?', r: 'Can name a helpline number', c: 'Helpline', g: 'Helpline numbers', multi: true,
      o: ['1098 (Childline)', '112 (Emergency)', '100 (Police)', '181 (Women helpline)', 'Other number', 'Does not know any'],
      l: ['1098 Childline', '112 Emergency', '100 Police', '181 Women', 'Other number', 'Does not know'], s: ['1098', '112', '100', '181', 'Other', 'None'],
      other: 'Other number', none: 'Does not know any' }
  ]
};

const VERSION = '3';
const T_SES = '_sessions', T_PPL = '_people', T_DEV = '_devices';
const TABS = { both: 'All forms', pre: 'Baseline', post: 'Endline' };
const PH = { pre: 'Baseline', post: 'Endline' };
const CODE_MINUTES = 10, CODE_TRIES = 5;

/* ================= the app talks to this ================= */
const OPEN = { requestCode: requestCode, verifyCode: verifyCode, signOut: signOut, load: load, save: save, addPast: addPast, addPerson: addPerson, removePerson: removePerson, exportRows: exportRows };
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(OPEN, q.fn) || !Array.isArray(q.args)) throw new Error('BAD REQUEST');
    out = { ok: OPEN[q.fn].apply(null, q.args) };
  } catch (x) {
    const known = /^(AUTH|NOT ALLOWED|BAD REQUEST)$/.test(x.message);
    if (!known) console.error(x);
    out = { err: known ? x.message : 'SERVER' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return ContentService.createTextOutput('The M&E recorder is connected. Version ' + VERSION + '. Open the app from its own link, not this one.'); }

/** Run once from the editor: creates the tabs and asks for permission. */
function setup() {
  locked_(() => { ensure_(); addHistory_(); writeTabs_(); });
  console.log('Ready. The main account is ' + mainEmail_() + '. Emails left today: ' + MailApp.getRemainingDailyQuota());
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('M&E').addItem('Refresh the answer tabs', 'refreshTabs').addItem('Add past data', 'addPastData').addToUi();
  try { if (book_().getSheetByName(T_SES)) writeTabs_(); } catch (e) { /* the menu can still refresh them */ }
}
function refreshTabs() { writeTabs_(); }

/** Adds the sessions in History.gs that are not here yet. Safe to run again: nothing is added twice or changed. */
function addPastData() {
  const n = locked_(() => { ensure_(); const n = addHistory_(); writeTabs_(); return n; });
  console.log(n + ' past sessions added.');
  return n;
}
function addHistory_() { return typeof HISTORY === 'undefined' ? 0 : addAll_(HISTORY); }

/** The main account can add past sessions from a file inside the app. */
function addPast(token, json) {
  return locked_(() => {
    const me = main_(token), given = JSON.parse(json), ok = {};
    // Facilitators named in the file can sign in straight away. They only ever get their own sessions.
    let people = 0; const list = Array.isArray(given._people) ? given._people.slice(0, 200) : [];
    delete given._people;
    list.forEach(p => {
      const email = mail_(p && p.email), name = String(p && p.name || '').trim().slice(0, 60);
      if (!email || !name || person_(email)) return;
      tab_(T_PPL).appendRow([email, safe_(name), 'facilitator', new Date()]); SpreadsheetApp.flush(); people++;
    });
    Object.keys(given).forEach(id => {
      const x = given[id]; if (!/^[\w-]{4,60}$/.test(id) || !x || typeof x !== 'object' || !x.students) return;
      const d = clean_(x, 500), n = Object.keys(d.students || {}).length; if (!n) return;
      d.facilitator = String(x.facilitator || '').trim().slice(0, 60); d.asked = d.asked || n;
      if (mail_(x.email)) d.email = mail_(x.email);
      if (x.past === true) d.past = true;
      if (x.apart === true) d.apart = true;
      if (/^\d{4}-\d\d-\d\d$/.test(x.guess)) d.guess = x.guess;
      ok[id] = d;
    });
    const added = addAll_(ok);
    if (added) writeTabs_();
    return JSON.stringify({ people: people, added: added, there: Object.keys(ok).length - added, unread: Object.keys(given).length - Object.keys(ok).length, data: pack_(me) });
  });
}
function addAll_(H) {
  const all = sessions_(), sh = tab_(T_SES), ppl = people_(), rows = [];
  Object.keys(H).forEach(id => {
    if (all[id]) return;
    const d = JSON.parse(JSON.stringify(H[id])), who = String(d.facilitator || '').trim().toLowerCase();
    const p = d.email ? null : ppl.find(x => x.role !== 'main' && x.name.trim().toLowerCase() === who);
    d.owner = mail_(d.email) || (p ? p.email : ''); delete d.email;
    rows.push([id, d.owner, JSON.stringify(d), new Date()]);
  });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
  return rows.length;
}

/* ================= signing in ================= */
/** Emails a 6-digit code, only to people on the list. */
function requestCode(email) {
  email = mail_(email);
  if (!email) return { state: 'bad' };
  return locked_(() => {
    ensure_();
    if (!person_(email)) return { state: 'unknown' };
    const cache = CacheService.getScriptCache(), key = 'sent:' + hash_(email), now = Date.now();
    const sent = JSON.parse(cache.get(key) || '[]').filter(t => now - t < 3600000);
    if (sent.length && now - sent[sent.length - 1] < 45000) return { state: 'wait' };
    if (sent.length >= 6) return { state: 'many' };
    if (MailApp.getRemainingDailyQuota() < 1) return { state: 'quota' };
    const code = String(parseInt(hash_(Utilities.getUuid() + Utilities.getUuid()).slice(0, 12), 16) % 1000000).padStart(6, '0');
    MailApp.sendEmail({
      to: email, name: CONFIG.title, subject: code + ' is your ' + CONFIG.title + ' code',
      body: 'Your code is ' + code + '.\n\nIt works for ' + CODE_MINUTES + ' minutes. If you did not ask for it, ignore this email and do not share the code.'
    });
    cache.put('code:' + hash_(email), JSON.stringify({ h: hash_(email + code), until: now + CODE_MINUTES * 60000, tries: 0 }), CODE_MINUTES * 60);
    cache.put(key, JSON.stringify(sent.concat(now)), 3600);
    return { state: 'sent' };
  });
}

function verifyCode(email, code) {
  email = mail_(email); code = String(code || '').replace(/\D/g, '');
  return locked_(() => {
    ensure_();
    const cache = CacheService.getScriptCache(), key = 'code:' + hash_(email), c = JSON.parse(cache.get(key) || 'null'), p = person_(email);
    if (!c || !p || Date.now() > c.until) return { state: 'expired' };
    if (c.h !== hash_(email + code)) {
      c.tries++;
      if (c.tries >= CODE_TRIES) { cache.remove(key); return { state: 'locked' }; }
      cache.put(key, JSON.stringify(c), Math.max(1, Math.ceil((c.until - Date.now()) / 1000)));
      return { state: 'wrong', left: CODE_TRIES - c.tries };
    }
    cache.remove(key);
    const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    tab_(T_DEV).appendRow([hash_(token), email, new Date()]);
    return { state: 'ok', token: token, data: pack_(p) };
  });
}

function signOut(token) {
  return locked_(() => { dropDevices_(r => r[0] === hash_(String(token || ''))); return true; });
}

/** Who is asking? Throws AUTH if this device is not signed in or the person was removed. */
function auth_(token) {
  const h = hash_(String(token || ''));
  const row = values_(T_DEV).find(r => r[0] === h);
  const p = row && person_(row[1]);
  if (!p) throw new Error('AUTH');
  return p;
}
function main_(token) { const p = auth_(token); if (p.role !== 'main') throw new Error('NOT ALLOWED'); return p; }

/* ================= sessions ================= */
/** A facilitator gets only their own sessions. The main account gets everyone's. */
function pack_(p) {
  const all = sessions_(), out = {};
  Object.keys(all).forEach(id => { if (p.role === 'main' || all[id].data.owner === p.email) out[id] = all[id].data; });
  const r = { me: p, sessions: out };
  if (p.role === 'main') {
    const used = {}; values_(T_DEV).forEach(d => { used[d[1]] = true; });
    r.people = people_().map(x => ({ email: x.email, name: x.name, role: x.role, used: !!used[x.email], fixed: x.email === mainEmail_() }));
    r.sheet = book_().getUrl();
  }
  return JSON.stringify(r);
}
function load(token) { return pack_(auth_(token)); }

/** changes: {sessionId: patch}. Patches are merged here, so two devices never wipe each other's answers. */
function save(token, changesJson) {
  const changes = JSON.parse(changesJson);
  return locked_(() => {
    const p = auth_(token), all = sessions_(), sh = tab_(T_SES), now = Date.now(), saved = {}, refused = [];
    Object.keys(changes).forEach(id => {
      if (!/^[\w-]{4,40}$/.test(id)) { refused.push(id); return; }
      const had = all[id];
      if (had && p.role !== 'main' && had.data.owner !== p.email) { refused.push(id); return; }
      const d = had ? had.data : { owner: p.email, facilitator: p.name, students: {} };
      merge_(d, clean_(changes[id]));
      d.updatedAt = now;
      if (!d.createdAt) d.createdAt = now;
      const row = [id, d.owner, JSON.stringify(d), new Date(now)];
      if (had) sh.getRange(had.row, 1, 1, 4).setValues([row]);
      else { sh.appendRow(row); all[id] = { row: sh.getLastRow(), data: d }; }
      saved[id] = d;
    });
    const props = PropertiesService.getScriptProperties();
    if (now - Number(props.getProperty('tabsAt') || 0) > 60000) {
      props.setProperty('tabsAt', String(now));
      try { writeTabs_(all); } catch (e) { console.error('Answer tabs not refreshed: ' + e); }
    }
    return JSON.stringify({ saved: saved, refused: refused });
  });
}

/** Keeps only the fields the app uses, with sensible values. */
function clean_(x, max) {
  max = max || CONFIG.maxChildren;
  const o = {}, str = (v, n) => String(v == null ? '' : v).slice(0, n);
  if (!x || typeof x !== 'object') return o;
  if (/^\d{4}-\d\d-\d\d$/.test(x.date)) o.date = x.date;
  if ('school' in x) o.school = str(x.school, 120);
  if ('location' in x) o.location = str(x.location, 60);
  if ('cls' in x) o.cls = str(x.cls, 120);
  if ('cat' in x) o.cat = x.cat === 'Adult' ? 'Adult' : 'Child';
  if ('present' in x) o.present = Math.max(0, Math.min(9999, parseInt(x.present, 10) || 0));
  if ('asked' in x) o.asked = Math.max(1, Math.min(max, parseInt(x.asked, 10) || 1));
  ['doneB', 'doneE', 'deleted'].forEach(k => { if (k in x) o[k] = x[k] === true; });
  if (Number(x.createdAt) > 0) o.createdAt = Number(x.createdAt);
  if (x.students && typeof x.students === 'object') {
    o.students = {};
    for (let i = 1; i <= max; i++) {
      const s = x.students['s' + i]; if (!s || typeof s !== 'object') continue;
      const t = o.students['s' + i] = {};
      if ('name' in s) t.name = str(s.name, 20);
      if ('cls' in s) t.cls = CONFIG.classes.indexOf(s.cls) >= 0 ? s.cls : '';
      if ('gender' in s && CONFIG.genders.indexOf(s.gender) >= 0) t.gender = s.gender;
      if (Number(s.age) > 0 && Number(s.age) < 120) t.age = Number(s.age);
      if (s.cat === 'Adult' || s.cat === 'Child') t.cat = s.cat;
      ['pre', 'post'].forEach(ph => {
        if (!s[ph] || typeof s[ph] !== 'object') return;
        t[ph] = {};
        CONFIG.questions.forEach(q => {
          if (q.k in s[ph]) {
            const parts = str(s[ph][q.k], 300).split('; ').filter(v => q.o.indexOf(v) >= 0);
            t[ph][q.k] = q.multi ? parts.join('; ') : (parts[0] || '');
          }
          if (q.other && (q.k + 'x') in s[ph]) t[ph][q.k + 'x'] = str(s[ph][q.k + 'x'], 40);
          if ((q.k + 'n') in s[ph]) t[ph][q.k + 'n'] = str(s[ph][q.k + 'n'], 60);
        });
      });
    }
  }
  return o;
}
function merge_(t, s) {
  Object.keys(s).forEach(k => {
    if (s[k] && typeof s[k] === 'object') { if (!t[k] || typeof t[k] !== 'object') t[k] = {}; merge_(t[k], s[k]); } else t[k] = s[k];
  });
}

/* ================= people (main account only) ================= */
function addPerson(token, name, email, role) {
  return locked_(() => {
    const me = main_(token);
    name = String(name || '').trim().slice(0, 60); email = mail_(email);
    if (!name || !email) return JSON.stringify({ state: 'bad' });
    if (person_(email)) return JSON.stringify({ state: 'exists' });
    tab_(T_PPL).appendRow([email, safe_(name), role === 'main' ? 'main' : 'facilitator', new Date()]);
    // Earlier sessions saved under this name, before accounts existed, become theirs.
    let joined = 0; const sh = tab_(T_SES), all = sessions_();
    if (role !== 'main') Object.keys(all).forEach(id => {
      const d = all[id].data;
      if (!d.owner && String(d.facilitator || '').trim().toLowerCase() === name.toLowerCase()) {
        d.owner = email; joined++;
        sh.getRange(all[id].row, 1, 1, 4).setValues([[id, email, JSON.stringify(d), new Date()]]);
      }
    });
    return JSON.stringify({ state: 'ok', joined: joined, data: pack_(me) });
  });
}
function removePerson(token, email) {
  return locked_(() => {
    const me = main_(token); email = mail_(email);
    if (email === mainEmail_() || email === me.email) return JSON.stringify({ state: 'fixed' });
    const sh = tab_(T_PPL), v = sh.getDataRange().getValues();
    for (let i = v.length - 1; i > 0; i--) if (mail_(v[i][0]) === email) sh.deleteRow(i + 1);
    dropDevices_(r => r[1] === email);
    return JSON.stringify({ state: 'ok', data: pack_(me) });
  });
}

/* ================= export ================= */
/** f: {owner, from, to, toSheet}. Returns the rows, and fills the Export tab when toSheet is true. */
function exportRows(token, f) {
  main_(token); f = f || {};
  const rows = rows_(sessions_(), ['pre', 'post'], d =>
    (!f.owner || key_(d) === f.owner) && (!f.from || (d.date || '') >= f.from) && (!f.to || (d.date || '') <= f.to));
  const out = { rows: rows };
  if (f.toSheet) out.url = locked_(() => {
    const sh = fill_('Export', rows, 0);
    SpreadsheetApp.flush();
    return book_().getUrl().replace(/\/edit.*$/, '') + '/edit#gid=' + sh.getSheetId();
  });
  return JSON.stringify(out);
}

function rows_(all, phases, keep) {
  const Q = CONFIG.questions;
  const rows = [['Form', 'Date', 'Location', 'School / centre', 'Facilitator', 'Children present', 'Children asked', 'Child #', 'Name / initials', 'Age', 'Class', 'Gender', 'Respondent Category']
    .concat(Q.map((q, i) => (i + 1) + '. ' + q.t), ['Good answers (of ' + Q.length + ')', 'Session id'])];
  Object.keys(all).map(id => [id, all[id].data]).filter(x => !x[1].deleted && (!keep || keep(x[1])))
    .sort((a, b) => String(a[1].date || '').localeCompare(String(b[1].date || '')) || (a[1].createdAt || 0) - (b[1].createdAt || 0))
    .forEach(([id, d]) => phases.forEach(ph => {
      for (let i = 1; i <= asked_(d); i++) {
        const s = (d.students || {})['s' + i] || {}, a = s[ph] || {};
        if (!Q.some(q => a[q.k])) continue;
        rows.push([PH[ph], d.date || '', d.location || '', d.school || '', d.facilitator || '', d.present || '', asked_(d), i, s.name || '', s.age || '', s.cls || d.cls || '', s.gender || '', d.cat || s.cat || 'Child']
          .concat(Q.map(q => q.multi ? String(a[q.k] || '').split('; ').filter(Boolean).map(v => v === q.other && a[q.k + 'x'] ? 'Other: ' + a[q.k + 'x'] : v).join(', ')  : (a[q.k] || '') + (a[q.k + 'n'] ? ' (' + a[q.k + 'n'] + ')' : '')),
            [Q.filter(q => good_(q, a[q.k])).length, id]));
      }
    }));
  return rows;
}
function asked_(d) { return d.asked || Object.keys(d.students || {}).length || 0; }
function key_(d) { return d.owner || 'name:' + (d.facilitator || ''); }
function good_(q, v) { return !!v && (q.multi ? String(v).split('; ').indexOf(q.none) < 0 : q.good.indexOf(v) >= 0); }

function writeTabs_(all) {
  all = all || sessions_();
  [['both', ['pre', 'post']], ['pre', ['pre']], ['post', ['post']]].forEach(([k, ph], i) => fill_(TABS[k], rows_(all, ph), i));
  const b = book_(), blank = b.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && b.getSheets().length > 1) b.deleteSheet(blank);
}
function fill_(name, rows, at) {
  const b = book_(); let sh = b.getSheetByName(name);
  if (!sh) sh = b.insertSheet(name, at);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows.map(r => r.map(safe_)));
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setWrap(true);
  return sh;
}
/** Text that starts like a formula is stored as plain text. */
function safe_(v) { return typeof v === 'string' && /^[=+\-@\t]/.test(v) ? "'" + v : v; }

/* ================= storage ================= */
function book_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function mainEmail_() {
  const props = PropertiesService.getScriptProperties(); let e = props.getProperty('mainEmail');
  if (!e) { e = mail_(Session.getEffectiveUser().getEmail()); if (e) props.setProperty('mainEmail', e); }
  return e;
}
function ensure_() {
  const b = book_();
  const make = (name, head) => { const sh = b.insertSheet(name, b.getSheets().length); sh.appendRow(head); sh.hideSheet(); return sh; };
  if (!b.getSheetByName(T_DEV)) make(T_DEV, ['device (do not edit)', 'email', 'signed in']);
  if (!b.getSheetByName(T_PPL)) make(T_PPL, ['email', 'name', 'role', 'added']).appendRow([mainEmail_(), 'Main account', 'main', new Date()]);
  if (!b.getSheetByName(T_SES)) {
    const sh = make(T_SES, ['id', 'owner', 'answers (do not edit)', 'last saved']), first = {};
    const old = b.getSheetByName('_data'); // sessions from the first Google Sheets version, if it was used
    if (old) old.getDataRange().getValues().slice(1).forEach(r => { try { if (r[0]) first[r[0]] = JSON.parse(r[1]); } catch (e) { console.error('Skipped an unreadable old session: ' + r[0]); } });
    Object.keys(first).forEach(id => sh.appendRow([id, first[id].owner || '', JSON.stringify(first[id]), new Date()]));
    addHistory_();
  }
}
function tab_(name) { let sh = book_().getSheetByName(name); if (!sh) { ensure_(); sh = book_().getSheetByName(name); } return sh; }
function values_(name) { return tab_(name).getDataRange().getValues().slice(1); }
function sessions_() {
  const out = {};
  values_(T_SES).forEach((r, i) => {
    if (!r[0]) return;
    try { const d = JSON.parse(r[2]); d.owner = r[1] || ''; out[r[0]] = { row: i + 2, data: d }; } catch (e) { console.error('Unreadable session in row ' + (i + 2)); }
  });
  return out;
}
function people_() { return values_(T_PPL).filter(r => r[0]).map(r => ({ email: mail_(r[0]), name: String(r[1]), role: r[2] === 'main' ? 'main' : 'facilitator' })); }
function person_(email) { return people_().find(p => p.email === email) || null; }
function dropDevices_(match) {
  const sh = tab_(T_DEV), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i > 0; i--) if (match(v[i])) sh.deleteRow(i + 1);
}
function mail_(e) { e = String(e || '').trim().toLowerCase(); return /^[^\s@=+\-][^\s@]*@[^\s@]+\.[^\s@]+$/.test(e) && e.length < 200 ? e : ''; }
function hash_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join(''); }
function locked_(fn) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}
