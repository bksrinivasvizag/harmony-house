'use strict';
// Harmony House: one page with links to the Harmony House apps.
// Each person signs in with a 4-digit PIN and sees only the apps an admin ticked for them,
// as in Local Control. Apps, people, ticks and the activity log are kept in one Excel file
// in OneDrive (CONFIG.FILE_PATH). Only admins see the admin pages and the link to that file.

const get = id => document.getElementById(id);
const utf8 = new TextEncoder();
const excelType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const enc = encodeURIComponent;
const norm = text => String(text ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
const blank = value => value === null || value === undefined || value === '';
const same = (a, b) => (blank(a) && blank(b)) || String(a ?? '') === String(b ?? '');
const status = message => { get('status').textContent = message || ''; };
const pad2 = n => String(n).padStart(2, '0');
// "2026-12-18 17:40" in this device's time; with seconds for the sign-out time.
function localWhen(date = new Date(), seconds = false) {
  return date.getFullYear() + '-' + pad2(date.getMonth() + 1) + '-' + pad2(date.getDate()) + ' ' +
    pad2(date.getHours()) + ':' + pad2(date.getMinutes()) + (seconds ? ':' + pad2(date.getSeconds()) : '');
}
const parseWhen = text => {
  const m = /^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/.exec(text || '');
  return m ? new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)).getTime() : 0;
};
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
// "today 10:42", "yesterday 18:05", "3 Dec 2026 09:10"
function showWhen(text) {
  const time = parseWhen(text);
  if (!time) return text || '';
  const date = new Date(time), now = new Date();
  const midnight = d => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const days = Math.round((midnight(now) - midnight(date)) / 86400000);
  const clock = pad2(date.getHours()) + ':' + pad2(date.getMinutes());
  if (days === 0) return 'today ' + clock;
  if (days === 1) return 'yesterday ' + clock;
  return date.getDate() + ' ' + MONTHS[date.getMonth()] + ' ' + date.getFullYear() + ' ' + clock;
}

// Builds an element. Text always goes in as text, never as HTML.
function el(tag, props, ...kids) {
  const node = document.createElement(tag);
  for (const [key, value] of Object.entries(props || {})) {
    if (value === undefined || value === null || value === false) continue;
    if (key === 'class') node.className = value;
    else if (key === 'text') node.textContent = value;
    else if (key.startsWith('on')) node.addEventListener(key.slice(2), value);
    else if (key === 'value' || key === 'checked' || key === 'disabled') node[key] = value;
    else node.setAttribute(key, value === true ? '' : String(value));
  }
  node.append(...kids.flat(Infinity).filter(kid => kid !== undefined && kid !== null && kid !== false && kid !== ''));
  return node;
}
function svg(markup, size = 24) {
  const box = document.createElement('span');
  box.innerHTML = `<svg width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${markup}</svg>`;
  return box.firstChild;
}

// Icons an app can have (column "Icon" in Excel). Each has its own colour.
const ICONS = {
  receipt: '<path d="M6 3h12v18l-3-2-3 2-3-2-3 2z"/><path d="M9 8h6M9 12h6M9 16h3"/>',
  bolt: '<path d="M13 3 5 14h6l-1 7 8-11h-6z"/>',
  quote: '<path d="M7 3h7l5 5v13H7z"/><path d="M14 3v5h5M10 13h6M10 17h6"/>',
  works: '<path d="M9 5H7a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2"/><rect x="9" y="3" width="6" height="4" rx="1"/><path d="m9 13 2 2 4-4"/>',
  bank: '<path d="M3 10 12 4l9 6M5 10v8M9 10v8M15 10v8M19 10v8M3 21h18"/>',
  home: '<path d="M4 11 12 4l8 7"/><path d="M6 10v10h12V10M10 20v-5h4v5"/>',
  calendar: '<rect x="4" y="5" width="16" height="16" rx="2"/><path d="M16 3v4M8 3v4M4 11h16"/>',
  cart: '<circle cx="9" cy="20" r="1.5"/><circle cx="17" cy="20" r="1.5"/><path d="M3 4h2l2.5 11h11l2-8H7"/>',
  people: '<circle cx="9" cy="8" r="3"/><path d="M3 20a6 6 0 0 1 12 0M16 4a3 3 0 0 1 0 6M21 20a6 6 0 0 0-4-5.6"/>',
  link: '<path d="M10 14a4 4 0 0 0 6 0l3-3a4 4 0 0 0-6-6l-1 1"/><path d="M14 10a4 4 0 0 0-6 0l-3 3a4 4 0 0 0 6 6l1-1"/>',
  phone: '<rect x="4" y="2" width="10" height="20" rx="2"/><path d="M8 18h2M17.5 8.5a5 5 0 0 1 0 7M20 6a8.5 8.5 0 0 1 0 12"/>',
};
const ICON_NAMES = Object.keys(ICONS);
const iconName = name => ICONS[norm(name)] ? norm(name) : 'link';
const appIcon = app => el('span', { class: 'ico c' + (ICON_NAMES.indexOf(iconName(app.icon)) % 8) }, svg(ICONS[iconName(app.icon)]));

// The apps the workbook starts with, when the first admin sets it up.
const STARTER_APPS = [
  { name: 'HH ledger', group: 'Harmony House', url: 'https://bksrinivasvizag.github.io/hh-ledger/', icon: 'receipt' },
  { name: 'HH electricity', group: 'Harmony House', url: 'https://bksrinivasvizag.github.io/hh-electricity/', icon: 'bolt' },
  { name: 'Enquiries and quotations', group: 'Harmony House', url: 'https://bksrinivasvizag.github.io/enquiries-quotations/', icon: 'quote' },
  { name: 'HH notes and works', group: 'Harmony House', url: 'https://bksrinivasvizag.github.io/hh-works/', icon: 'works' },
  { name: 'Phones and internet', group: 'Harmony House', url: 'https://bksrinivasvizag.github.io/phones-internet/', icon: 'phone' },
  { name: 'Banks ledger', group: 'Personal', url: 'https://bksrinivasvizag.github.io/bank-ledger/', icon: 'bank' },
];

// ---------------------------------------------------------------------------
// Data: the workbook's rows, and this device's changes waiting for OneDrive
// ---------------------------------------------------------------------------
let db = null;        // {apps, people, access, log, extra, otherTabs}
let base = null;      // OneDrive copy this device has: {itemId, name, eTag, cTag, webUrl, bytes, backupDay}
let pending = [];     // changes not yet saved to OneDrive
let busyRebuilding = false;
const LOG_ROWS = 2000;  // the Log tab keeps this many rows, newest first

function hash(text) {
  let value = 0x811c9dc5;
  for (const char of text) value = Math.imul(value ^ char.codePointAt(0), 0x01000193);
  return (value >>> 0).toString(36);
}
const newId = prefix => prefix + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
// Rows typed in Excel have no ID yet. They get one made from their contents, so every
// device gives the same row the same ID; it is written to the file at the next save.
function assignIds(data) {
  for (const sheet of ['apps', 'people']) {
    const seen = new Set(), counts = new Map();
    for (const record of data[sheet]) {
      if (record.id && !seen.has(record.id)) { seen.add(record.id); continue; }
      const key = sheet + norm(record.name) + (record.id || '');
      const n = (counts.get(key) || 0) + 1;
      counts.set(key, n);
      let made = 'x' + hash(key) + (n > 1 ? '-' + n : '');
      while (seen.has(made)) made += 'x';
      record.id = made;
      seen.add(made);
    }
  }
  // Access rows typed in Excel name the person and the app; find their IDs.
  const byName = (list, name) => list.find(r => norm(r.name) === norm(name));
  data.access = data.access.filter(row => {
    if (!row.person || !data.people.some(p => p.id === row.person)) row.person = byName(data.people, row.personName)?.id || '';
    if (!row.app || !data.apps.some(a => a.id === row.app)) row.app = byName(data.apps, row.appName)?.id || '';
    return row.person && row.app;
  });
}
const hasAccess = (personId, appId) => db.access.some(r => r.person === personId && r.app === appId);

// Returns the names of fields that could not be applied (changed on another device).
function applyChange(change) {
  if (change.type === 'log') {
    db.log.unshift(change.entry);
    db.log.length = Math.min(db.log.length, LOG_ROWS);
    return [];
  }
  if (change.type === 'access') {
    db.access = db.access.filter(r => !(r.person === change.person && r.app === change.app));
    if (change.allowed && db.people.some(p => p.id === change.person) && db.apps.some(a => a.id === change.app)) {
      db.access.push({ person: change.person, app: change.app, extra: {} });
    }
    return [];
  }
  const list = db[change.sheet];
  if (!list) throw new Error('Unknown change.');
  const index = list.findIndex(record => record.id === change.id);
  if (change.type === 'delete') {
    if (index >= 0) list.splice(index, 1);
    const key = change.sheet === 'apps' ? 'app' : 'person';
    db.access = db.access.filter(r => r[key] !== change.id);
    return [];
  }
  let record = list[index];
  const skipped = [];
  if (!record) {
    if (change.before) return ['*'];
    record = { id: change.id, extra: {} };
    list.push(record);
    Object.assign(record, change.fields);
    return [];
  }
  for (const [field, value] of Object.entries(change.fields)) {
    if (same(record[field], value)) continue;
    if (change.before && field in change.before && !same(record[field], change.before[field])) { skipped.push(field); continue; }
    record[field] = value;
  }
  return skipped;
}
function describeChange(change, fields) {
  const record = change.before || change.fields || {};
  return (change.type === 'delete' ? 'Removing ' : 'Change to ') + '“' + (record.name || change.sheet) + '”' +
    (fields && !fields.includes('*') ? ' (' + fields.join(', ') + ')' : '');
}
// Only the fields that really change, with their old values to notice edits made elsewhere.
function putChange(sheet, record, fields) {
  if (!record) return { type: 'put', sheet, id: newId(sheet[0]), fields, before: null };
  const changed = {}, before = {};
  for (const [field, value] of Object.entries(fields)) {
    if (same(record[field], value)) continue;
    changed[field] = value;
    before[field] = record[field] ?? null;
  }
  if (!Object.keys(changed).length) return null;
  before.name = record.name;
  return { type: 'put', sheet, id: record.id, fields: changed, before };
}
function logEntry(what, app = '', who = person()?.name || '') {
  return { type: 'log', entry: { when: localWhen(), who, what, app, device: deviceName(), extra: {} } };
}
// Applies changes here at once and saves them to OneDrive soon.
function userChanges(changes, delay = 1500) {
  changes = changes.filter(Boolean);
  if (!changes.length) return true;
  if (busyRebuilding) { status('Syncing with OneDrive. Try again in a moment.'); return false; }
  for (const change of changes) applyChange(change);
  pending.push(...changes);
  savePending();
  showSyncState();
  scheduleSync(delay);
  return true;
}
async function rebuild(bytes, changes) {
  const data = await HHXlsx.read(bytes);
  assignIds(data);
  db = data;
  const kept = [], skipped = [];
  for (const change of changes) {
    let fields;
    try { fields = applyChange(change); } catch (error) { skipped.push(describeChange(change) + ' (' + error.message.replace(/\.$/, '') + ')'); continue; }
    if (!fields.length) { kept.push(change); continue; }
    skipped.push(describeChange(change, fields));
    if (fields.includes('*')) continue;
    const rest = { ...change, fields: { ...change.fields } };
    for (const field of fields) delete rest.fields[field];
    if (Object.keys(rest.fields).length) kept.push(rest);
  }
  return { kept, skipped };
}
async function withRebuildLock(task) {
  busyRebuilding = true;
  try { return await task(); } finally { busyRebuilding = false; }
}
function exportWorkbook() {
  // The Access tab shows the names as they are now, for reading in Excel.
  const access = db.access.map(r => ({ ...r,
    personName: db.people.find(p => p.id === r.person)?.name || '',
    appName: db.apps.find(a => a.id === r.app)?.name || '' }));
  return HHXlsx.write({ ...db, access });
}
const emptyWorkbook = () => HHXlsx.write({ apps: [], people: [], access: [], log: [] });

// ---------------------------------------------------------------------------
// PINs. Only a check value is kept (PBKDF2 of the PIN with a salt of its own).
// ---------------------------------------------------------------------------
const PIN_ROUNDS = 20000;
const b64 = bytes => btoa(String.fromCharCode(...new Uint8Array(bytes)));
async function pinCheck(pin, salt, rounds = PIN_ROUNDS) {
  salt = salt || b64(crypto.getRandomValues(new Uint8Array(12)));
  const key = await crypto.subtle.importKey('raw', utf8.encode(pin), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: utf8.encode(salt), iterations: rounds }, key, 256);
  return 'p1$' + rounds + '$' + salt + '$' + b64(bits);
}
async function pinMatches(pin, check) {
  const [kind, rounds, salt] = String(check || '').split('$');
  if (kind !== 'p1' || !salt) return false;
  return (await pinCheck(pin, salt, Number(rounds))) === check;
}
// The person whose PIN this is, or null. `except`: leave that person out (to keep PINs different).
async function personWithPin(pin, except = '') {
  for (const p of db.people) if (p.id !== except && p.pin && await pinMatches(pin, p.pin)) return p;
  return null;
}
const randomPin = () => String(crypto.getRandomValues(new Uint32Array(1))[0] % 10000).padStart(4, '0');
async function freshPin(wanted, except) {
  if (wanted) return (await personWithPin(wanted, except)) ? null : wanted;
  for (;;) { const pin = randomPin(); if (!(await personWithPin(pin, except))) return pin; }
}

// Wrong PINs on this device: after 5, wait 5 minutes, then twice as long each time.
const LOCK_KEY = 'hh-pin-lock';
const lockState = () => JSON.parse(localStorage.getItem(LOCK_KEY) || '{"fails":0,"until":0,"wait":300000}');
function wrongPin() {
  const lock = lockState();
  lock.fails++;
  if (lock.fails >= 5) { lock.until = Date.now() + lock.wait; lock.wait *= 2; lock.fails = 0; }
  localStorage.setItem(LOCK_KEY, JSON.stringify(lock));
  return lock;
}

// ---------------------------------------------------------------------------
// Who is signed in on this device (stays signed in for 30 days)
// ---------------------------------------------------------------------------
const PERSON_KEY = 'hh-person', DEVICE_KEY = 'hh-device';
const SESSION_DAYS = 30;
function person() {
  if (!db) return null;
  const session = JSON.parse(localStorage.getItem(PERSON_KEY) || 'null');
  if (!session) return null;
  const p = db.people.find(x => x.id === session.id);
  const valid = p && p.active !== false && p.pin && p.pin === session.pin &&
    Date.now() - session.at < SESSION_DAYS * 86400000 && !(parseWhen(p.signedOut) > session.at);
  if (!valid) { localStorage.removeItem(PERSON_KEY); return null; }
  return p;
}
function deviceName() {
  const saved = localStorage.getItem(DEVICE_KEY);
  if (saved) return saved;
  const ua = navigator.userAgent;
  return /iPad|Macintosh.*Mobile|Macintosh.*Safari.*Version/.test(ua) && navigator.maxTouchPoints > 1 ? 'iPad'
    : /iPhone/.test(ua) ? 'iPhone' : /Android/.test(ua) ? (/Mobile/.test(ua) ? 'Android phone' : 'Android tablet')
    : /Windows/.test(ua) ? 'Windows computer' : /Mac/.test(ua) ? 'Mac' : 'Browser';
}
const isAdmin = p => Boolean(p && p.admin === true);
const hasReadyAdmin = () => db.people.some(p => p.admin === true && p.active !== false && p.pin);
const visibleApps = p => db.apps.filter(a => a.show !== false && (isAdmin(p) || hasAccess(p.id, a.id)));
// Apps in the order the admins set (the Order column); apps without one follow, in row order.
const byOrder = list => list.map((item, index) => [item, index])
  .sort(([a, i], [b, j]) => (a.order ?? Infinity) - (b.order ?? Infinity) || i - j).map(([item]) => item);
const nextOrder = () => Math.max(0, ...db.apps.map(a => a.order ?? 0)) + 1;
function grouped(list) {
  const groups = new Map();
  for (const item of byOrder(list)) {
    const group = (item.group || '').trim() || 'Other';
    if (!groups.has(group)) groups.set(group, []);
    groups.get(group).push(item);
  }
  return groups;
}

// ---------------------------------------------------------------------------
// Screens
// ---------------------------------------------------------------------------
const root = get('app');
let route = { view: 'home', tab: '', id: '' };
let notice = '';        // a message that stays until dismissed, such as a new PIN
let problemText = '';
let editingPerson = '';
let search = '';

function parseRoute() {
  const [view, tab, id] = location.hash.slice(1).split('/').map(decodeURIComponent);
  route = view === 'admin' ? { view: 'admin', tab: tab || 'access', id: id || '' } : { view: 'home', tab: '', id: '' };
}
function go(hash, replace) {
  if (replace) history.replaceState(null, '', hash); else history.pushState(null, '', hash);
  parseRoute();
  problemText = '';
  render();
}
addEventListener('popstate', () => { parseRoute(); problemText = ''; render(); });

function render() {
  const p = db ? person() : null;
  showHeader(p);
  let screen;
  if (!CONFIG.CLIENT_ID) screen = setupNeeded();
  else if (!db && needsSignIn) screen = connectScreen();
  else if (!db) screen = el('div', { class: 'card hero' }, el('p', { class: 'muted', text: offline ? 'Offline. Connect to the internet to open the app the first time.' : 'Opening…' }));
  else if (!hasReadyAdmin()) screen = firstAdminScreen();
  else if (!p) screen = pinScreen();
  else if (route.view === 'admin' && isAdmin(p)) screen = adminScreen(p);
  else screen = homeScreen(p);
  const focused = document.activeElement?.id;
  root.replaceChildren(screen);
  if (focused && get(focused) && root.contains(get(focused))) get(focused).focus();
}
function showHeader(p) {
  get('who').hidden = !p;
  get('who').replaceChildren(...(p ? [el('span', { class: 'hide-sm', text: 'Signed in: ' }), el('b', { text: p.name })] : []));
  get('signOut').hidden = !p;
  get('adminLink').hidden = !isAdmin(p) || route.view === 'admin';
  get('homeLink').hidden = !p || route.view !== 'admin';
}
get('signOut').onclick = () => {
  const p = person();
  if (p) userChanges([logEntry('Signed out', '', p.name)], 0);
  localStorage.removeItem(PERSON_KEY);
  go('#', true);
};

function messages() {
  return [
    notice && el('div', { class: 'note', role: 'status' }, el('span', { class: 'grow', text: notice }),
      el('button', { class: 'small', type: 'button', text: 'Done', onclick: () => { notice = ''; render(); } })),
    problemText && el('p', { class: 'error', role: 'alert', text: problemText, style: 'margin-bottom:12px' }),
  ];
}
function problem(text) { problemText = text || ''; render(); }

function setupNeeded() {
  return el('div', { class: 'card hero' }, el('h1', { text: 'Setup needed' }),
    el('p', { class: 'muted', text: 'The Microsoft app registration ID is missing in config.js. See SETUP.md, step 2.' }));
}
function connectScreen() {
  return el('div', { class: 'card hero' },
    el('h1', { text: 'Connect this device' }),
    el('p', { class: 'muted', text: 'An admin does this once on each device: sign in with the Harmony House Microsoft account. After that, everyone signs in here with their own PIN.' }),
    el('button', { class: 'primary', type: 'button', text: 'Sign in with Microsoft', onclick: () => signIn() }));
}

function firstAdminScreen() {
  const name = el('input', { id: 'faName', autocomplete: 'off', maxlength: 60, placeholder: 'Srinivas' });
  const pin = pinInput('faPin');
  const starter = el('input', { type: 'checkbox', checked: !db.apps.length });
  const error = el('p', { class: 'error', role: 'alert' });
  return el('form', {
    class: 'card hero',
    onsubmit: async event => {
      event.preventDefault();
      if (!name.value.trim()) { error.textContent = 'Enter your name.'; name.focus(); return; }
      if (!/^\d{4}$/.test(pin.value)) { error.textContent = 'A PIN has exactly 4 digits.'; pin.focus(); return; }
      if (await personWithPin(pin.value)) { error.textContent = 'Someone already has that PIN. Choose another.'; return; }
      const id = newId('p');
      const changes = [{ type: 'put', sheet: 'people', id, before: null,
        fields: { name: name.value.trim(), team: '', admin: true, active: true, pin: await pinCheck(pin.value), seen: localWhen() } }];
      if (starter.checked) {
        let order = nextOrder();
        for (const app of STARTER_APPS) {
          if (!db.apps.some(a => norm(a.url) === norm(app.url))) changes.push({ type: 'put', sheet: 'apps', id: newId('a'), before: null, fields: { ...app, show: true, notes: '', order: order++ } });
        }
      }
      changes.push(logEntry('Set up as the first admin', '', name.value.trim()));
      if (!userChanges(changes, 0)) return;
      startSession(db.people.find(p => p.id === id));
      go('#admin/access', true);
    },
  },
  el('h1', { text: 'Create the first admin' }),
  el('p', { class: 'muted', text: 'Nobody can sign in yet. Add yourself as the first admin. Admins tick which person may open which app, and only admins see the Excel file.' }),
  el('label', { class: 'f' }, 'Your name', name),
  el('label', { class: 'f' }, 'PIN (4 digits)', pin),
  el('label', { class: 'check' }, starter, el('span', null, 'Add the Harmony House apps to start with',
    el('span', { class: 'sub', text: STARTER_APPS.map(a => a.name).join(', ') + '. You can change the list later.' }))),
  error,
  el('button', { class: 'primary', type: 'submit', text: 'Create admin' }));
}
function pinInput(id, placeholder) {
  return el('input', { id, class: 'pin', type: 'password', inputmode: 'numeric', autocomplete: 'off', maxlength: 4, placeholder: placeholder || '••••',
    'aria-label': 'PIN', oninput: event => { event.target.value = event.target.value.replace(/\D/g, '').slice(0, 4); } });
}
function startSession(p) {
  localStorage.setItem(PERSON_KEY, JSON.stringify({ id: p.id, pin: p.pin, at: Date.now() }));
  localStorage.removeItem(LOCK_KEY);
}

function pinScreen() {
  const pin = pinInput('pin');
  const error = el('p', { class: 'error', role: 'alert' });
  const button = el('button', { class: 'primary', type: 'submit', text: 'Sign in' });
  let busy = false;
  const tryPin = async () => {
    if (busy) return;
    const lock = lockState();
    if (lock.until > Date.now()) {
      error.textContent = 'Too many wrong PINs. Try again in ' + Math.ceil((lock.until - Date.now()) / 60000) + ' min.';
      return;
    }
    if (!/^\d{4}$/.test(pin.value)) { error.textContent = 'Enter your 4-digit PIN.'; pin.focus(); return; }
    busy = true; button.disabled = true; error.textContent = 'Checking…';
    const p = await personWithPin(pin.value);
    busy = false; button.disabled = false;
    if (!p || p.active === false) {
      const after = wrongPin();
      userChanges([logEntry(p ? 'Sign-in refused: switched off' : 'Wrong PIN', '', p ? p.name : '')], 5000);
      error.textContent = p ? 'You are switched off. Ask an admin.'
        : after.until > Date.now() ? 'Too many wrong PINs. Try again in ' + Math.ceil((after.until - Date.now()) / 60000) + ' min.' : 'Wrong PIN.';
      pin.value = ''; pin.focus();
      return;
    }
    startSession(p);
    userChanges([putChange('people', p, { seen: localWhen() }), logEntry('Signed in', '', p.name)], 0);
    go('#', true);
  };
  const key = digit => el('button', { type: 'button', text: digit, 'aria-label': digit,
    onclick: () => { if (pin.value.length < 4) pin.value += digit; error.textContent = ''; if (pin.value.length === 4) tryPin(); } });
  setTimeout(() => { if (!matchMedia('(pointer:coarse)').matches) pin.focus(); }, 0);
  return el('form', { class: 'card hero', onsubmit: event => { event.preventDefault(); tryPin(); } },
    el('h1', { text: 'Sign in' }), el('p', { class: 'muted', text: 'Enter your 4-digit PIN.' }),
    pin,
    el('div', { class: 'keys' }, ['1', '2', '3', '4', '5', '6', '7', '8', '9'].map(key),
      el('button', { type: 'button', text: '⌫', 'aria-label': 'Delete', onclick: () => { pin.value = pin.value.slice(0, -1); } }),
      key('0'), button),
    error);
}

// Home: the apps of the person who is signed in, group by group.
function homeScreen(p) {
  const apps = visibleApps(p);
  const term = norm(search);
  const shown = apps.filter(a => !term || norm(a.name + ' ' + a.group).includes(term));
  const box = el('input', { id: 'search', class: 'search', type: 'search', placeholder: 'Search apps', value: search, 'aria-label': 'Search apps',
    oninput: event => { search = event.target.value; render(); } });
  const nodes = [];
  for (const [group, list] of grouped(shown)) {
    nodes.push(el('h2', { class: 'group', text: group }));
    nodes.push(el('div', { class: 'tiles' }, list.map(app => el('a', {
      class: 'tile', href: app.url, target: '_blank', rel: 'noopener',
      onclick: () => userChanges([logEntry('Opened', app.name, p.name)], 3000),
    }, appIcon(app), el('span', { class: 'grow' }, el('span', { class: 'name', text: app.name }),
      app.notes && el('span', { class: 'sub', text: app.notes, style: 'display:block' })),
    el('span', { class: 'go' }, svg('<path d="M14 5h5v5M19 5l-8 8M18 14v5H5V6h5"/>', 18))))));
  }
  return el('div', null, messages(),
    el('div', { class: 'top' }, el('h1', { class: 'title grow', text: 'My apps' }), apps.length > 6 && box),
    apps.length ? (nodes.length ? el('div', { class: 'groups' }, nodes) : el('p', { class: 'hint', text: 'No app matches “' + search + '”.' }))
      : el('p', { class: 'hint', text: isAdmin(p) ? 'No apps yet. Add the first one under Admin → Add app.' : 'No apps have been given to you yet. Ask an admin.' }));
}

// ---------------------------------------------------------------------------
// Admin: who may open what, the apps, the people, the activity log, this device
// ---------------------------------------------------------------------------
const TABS = [['access', 'Access'], ['apps', 'Apps'], ['add', 'Add app'], ['people', 'People'], ['log', 'Activity log'], ['device', 'This device']];
function adminScreen(me) {
  const editing = route.tab === 'edit' ? db.apps.find(a => a.id === route.id) : null;
  if (route.tab === 'edit' && !editing) { history.replaceState(null, '', '#admin/apps'); parseRoute(); }
  const panels = { access: accessPanel, apps: appsPanel, add: () => appForm(null), people: () => peoplePanel(me), log: logPanel, device: devicePanel };
  return el('div', null,
    messages(),
    !editing && el('nav', { class: 'tabs' }, TABS.map(([id, label]) => el('a', { href: '#admin/' + id, 'aria-current': route.tab === id ? 'page' : false, text: label }))),
    editing ? el('div', null,
      el('div', { class: 'top' }, el('a', { class: 'btn small', href: '#admin/apps', text: 'Back to apps' }), el('h1', { class: 'title grow', text: 'Edit ' + editing.name })),
      appForm(editing))
      : (panels[route.tab] || accessPanel)());
}

// Access: the people across the top, the apps down the side, group by group.
function accessPanel() {
  if (!db.apps.length || !db.people.length) return el('p', { class: 'hint', text: 'Add apps and people first. Then tick here who may open what.' });
  const people = db.people;
  const head = el('tr', null, el('th', { scope: 'col', text: 'App' }), people.map(p => el('th', { scope: 'col' },
    el('span', { class: p.active === false ? 'who off' : 'who', text: p.name }),
    el('span', { class: 'sub', text: [p.team, isAdmin(p) ? 'admin' : '', p.active === false ? 'switched off' : ''].filter(Boolean).join(' · ') }))));
  const rows = [];
  for (const [group, apps] of grouped(db.apps)) {
    rows.push(el('tr', { class: 'band' }, el('th', { scope: 'colgroup', colspan: people.length + 1, text: group })));
    for (const app of apps) {
      rows.push(el('tr', null,
        el('th', { scope: 'row' }, el('span', { class: 'name', text: app.name }), app.show === false && el('span', { class: 'tag warn', text: 'Hidden', style: 'margin-left:6px' })),
        people.map(p => el('td', null, isAdmin(p) ? el('span', { class: 'all', text: 'All', title: 'Admins see every app' }) : el('input', {
          type: 'checkbox', checked: hasAccess(p.id, app.id), 'aria-label': p.name + ', ' + app.name,
          onchange: event => {
            const allowed = event.target.checked;
            if (!userChanges([{ type: 'access', person: p.id, app: app.id, allowed },
              logEntry((allowed ? 'Access given to ' : 'Access taken from ') + p.name, app.name)])) event.target.checked = !allowed;
          },
        })))));
    }
  }
  return el('div', null,
    el('p', { class: 'muted small', style: 'margin-bottom:10px', text: 'A tick works at once on every device. Admins see every app.' }),
    el('div', { class: 'card scroll' }, el('table', { class: 'grid access' }, el('thead', null, head), el('tbody', null, rows))));
}

function field(label, props) {
  const input = el('input', Object.assign({ type: 'text' }, props));
  return { input, node: el('label', { class: 'f' }, label, input) };
}
// The form for a new app, or for changing `current`.
function appForm(current) {
  const name = field('Name', { value: current?.name || '', placeholder: 'HH ledger', maxlength: 60 });
  const url = field('Address', { value: current?.url || '', placeholder: 'https://bksrinivasvizag.github.io/hh-ledger/', maxlength: 500, inputmode: 'url', autocapitalize: 'off', spellcheck: 'false' });
  const group = field('Group', { value: current?.group || '', placeholder: 'Harmony House', maxlength: 40, list: 'groups' });
  const notes = field('Note under the name (optional)', { value: current?.notes || '', maxlength: 80 });
  const show = el('input', { type: 'checkbox', checked: current ? current.show !== false : true });
  const chosen = iconName(current?.icon || 'link');
  const icons = el('div', { class: 'iconpick', role: 'radiogroup', 'aria-label': 'Icon' }, ICON_NAMES.map(n => el('label', { title: n },
    el('input', { type: 'radio', name: 'icon', value: n, checked: n === chosen, 'aria-label': n }),
    appIcon({ icon: n }))));
  const groups = [...new Set(db.apps.map(a => a.group).filter(Boolean))];
  return el('form', {
    class: 'card grid',
    onsubmit: event => {
      event.preventDefault();
      const fields = { name: name.input.value.trim(), url: url.input.value.trim(), group: group.input.value.trim(),
        icon: icons.querySelector('input:checked')?.value || 'link', show: show.checked, notes: notes.input.value.trim() };
      if (!fields.name || !fields.url) return problem('Enter a name and an address.');
      if (!/^https?:\/\/[^\s]+$/i.test(fields.url)) return problem('The address starts with https:// (or http://).');
      if (db.apps.some(a => a.id !== current?.id && norm(a.name) === norm(fields.name))) return problem('There is already an app called ' + fields.name + '.');
      if (!current) fields.order = nextOrder();
      const change = putChange('apps', current, fields);
      if (change && !userChanges([change, logEntry(current ? 'Changed app' : 'Added app', fields.name)])) return;
      go('#admin/apps', Boolean(current));
    },
  }, name.node, url.node, group.node, notes.node, el('datalist', { id: 'groups' }, groups.map(g => el('option', { value: g }))),
  el('div', { class: 'f wide' }, el('span', { class: 'small muted', style: 'font-weight:600', text: 'Icon' }), icons),
  el('label', { class: 'check wide' }, show, el('span', null, 'Show this app',
    el('span', { class: 'sub', text: 'Untick to hide it from everyone for a while, without losing who may open it.' }))),
  el('div', { class: 'actions wide' },
    el('button', { class: 'primary', type: 'submit', text: current ? 'Save changes' : 'Add app' }),
    current && el('a', { class: 'btn', href: '#admin/apps', text: 'Cancel' })));
}

// Moves an app (within its group) or a whole group, then numbers every app 1, 2, 3… in the new order.
function moveApps(groupName, appId, step) {
  const groups = [...grouped(db.apps)];
  const at = groups.findIndex(([g]) => g === groupName);
  let what;
  if (appId) {
    const list = groups[at][1], i = list.findIndex(a => a.id === appId), j = i + step;
    if (j < 0 || j >= list.length) return;
    [list[i], list[j]] = [list[j], list[i]];
    what = 'Moved app ' + (step < 0 ? 'up' : 'down');
  } else {
    const j = at + step;
    if (j < 0 || j >= groups.length) return;
    [groups[at], groups[j]] = [groups[j], groups[at]];
    what = 'Moved group ' + groupName + ' ' + (step < 0 ? 'up' : 'down');
  }
  const changes = groups.flatMap(([, list]) => list).map((app, index) => putChange('apps', app, { order: index + 1 }));
  if (userChanges([...changes, logEntry(what, appId ? db.apps.find(a => a.id === appId)?.name : '')])) render();
}
const moveButton = (label, up, disabled, onclick) => el('button', { class: 'small icon', type: 'button', title: label, 'aria-label': label, disabled, onclick },
  svg(up ? '<path d="M6 15l6-6 6 6"/>' : '<path d="M6 9l6 6 6-6"/>', 16));

function appsPanel() {
  if (!db.apps.length) return el('p', { class: 'hint', text: 'No apps yet. Add the first one under Add app.' });
  const nodes = [];
  const groups = [...grouped(db.apps)];
  groups.forEach(([group, apps], g) => {
    nodes.push(el('div', { class: 'grouphead' }, el('h2', { class: 'group grow', text: group }),
      groups.length > 1 && moveButton('Move group ' + group + ' up', true, g === 0, () => moveApps(group, null, -1)),
      groups.length > 1 && moveButton('Move group ' + group + ' down', false, g === groups.length - 1, () => moveApps(group, null, 1))));
    nodes.push(el('div', { class: 'card' }, apps.map((app, a) => el('div', { class: app.show === false ? 'row dim' : 'row' },
      el('div', { class: 'moves' },
        moveButton('Move ' + app.name + ' up', true, a === 0, () => moveApps(group, app.id, -1)),
        moveButton('Move ' + app.name + ' down', false, a === apps.length - 1, () => moveApps(group, app.id, 1))),
      appIcon(app),
      el('div', { class: 'grow' }, el('p', { class: 'name', text: app.name }), el('p', { class: 'sub mono', text: app.url })),
      app.show === false && el('span', { class: 'tag warn', text: 'Hidden' }),
      el('span', { class: 'tag', text: db.access.filter(r => r.app === app.id).length + ' people ticked' }),
      el('div', { class: 'actions' },
        el('a', { class: 'btn small', href: app.url, target: '_blank', rel: 'noopener', text: 'Open' }),
        el('a', { class: 'btn small', href: '#admin/edit/' + enc(app.id), text: 'Edit', 'aria-label': 'Edit ' + app.name }),
        el('button', { class: 'small danger', type: 'button', text: 'Remove', 'aria-label': 'Remove ' + app.name,
          onclick: () => {
            if (!confirm('Remove ' + app.name + '? Nobody will see it any more, and its ticks are removed.')) return;
            if (userChanges([{ type: 'delete', sheet: 'apps', id: app.id, before: { name: app.name } }, logEntry('Removed app', app.name)])) render();
          } }))))));
  });
  return el('div', null,
    el('p', { class: 'muted small', style: 'margin-bottom:4px', text: 'Use the arrows to change the order of the apps, and of the groups. Everyone sees the new order.' }),
    el('div', { class: 'groups' }, nodes));
}

// People: name, team, PIN, admin. The PIN is shown once.
function peoplePanel(me) {
  const current = db.people.find(p => p.id === editingPerson);
  const name = field('Name', { value: current?.name || '', placeholder: 'Anil', maxlength: 60 });
  const team = field('Team (a label, not the PIN)', { value: current?.team || '', placeholder: 'Kitchen team', maxlength: 40 });
  const pin = field('PIN (4 digits)', { placeholder: current ? (current.pin ? 'Empty keeps their PIN' : 'Empty gives a random PIN') : 'Empty gives a random PIN',
    maxlength: 4, inputmode: 'numeric', autocomplete: 'off', oninput: e => { e.target.value = e.target.value.replace(/\D/g, '').slice(0, 4); } });
  const admin = el('input', { type: 'checkbox', checked: Boolean(current?.admin) });
  const active = el('input', { type: 'checkbox', checked: current ? current.active !== false : true });
  const otherAdmins = p => db.people.some(x => x.id !== p.id && x.admin === true && x.active !== false && x.pin);
  const form = el('form', {
    class: 'card grid',
    onsubmit: async event => {
      event.preventDefault();
      const fields = { name: name.input.value.trim(), team: team.input.value.trim(), admin: admin.checked, active: active.checked };
      if (!fields.name) return problem('Enter a name.');
      if (pin.input.value && !/^\d{4}$/.test(pin.input.value)) return problem('A PIN has exactly 4 digits.');
      if (db.people.some(p => p.id !== current?.id && norm(p.name) === norm(fields.name))) return problem('There is already someone called ' + fields.name + '.');
      if (current && (!fields.admin || !fields.active) && current.admin && !otherAdmins(current)) return problem('Keep at least one admin who may sign in.');
      let given = '';
      if (pin.input.value || !current?.pin) {
        given = await freshPin(pin.input.value, current?.id);
        if (!given) return problem('Someone else already has that PIN. Choose another, or leave it empty for a random one.');
        fields.pin = await pinCheck(given);
      }
      const change = putChange('people', current, fields);
      if (change && !userChanges([change, logEntry((current ? 'Changed person: ' : 'Added person: ') + fields.name)])) return;
      if (given) notice = 'PIN for ' + fields.name + ': ' + given + '. Give it to them now. It is not shown again.';
      if (current?.id === me.id && fields.pin) startSession(db.people.find(p => p.id === me.id));
      editingPerson = '';
      problemText = '';
      render();
    },
  }, name.node, team.node, pin.node,
  el('label', { class: 'check' }, admin, el('span', null, 'Admin', el('span', { class: 'sub', text: 'Sees every app, the admin pages and the Excel file.' }))),
  current && el('label', { class: 'check' }, active, el('span', { text: 'May sign in' })),
  el('div', { class: 'actions wide' },
    el('button', { class: 'primary', type: 'submit', text: current ? 'Save changes' : 'Add person' }),
    current && el('button', { type: 'button', text: 'Cancel', onclick: () => { editingPerson = ''; problemText = ''; render(); } })));
  const rows = db.people.map(p => el('div', { class: p.active === false ? 'row dim' : 'row' },
    el('div', { class: 'grow' }, el('p', { class: 'name', text: p.name }),
      el('p', { class: 'sub', text: [p.team, p.seen ? 'seen ' + showWhen(p.seen) : 'never signed in'].filter(Boolean).join(' · ') })),
    isAdmin(p) && el('span', { class: 'tag', text: 'Admin' }),
    p.active === false && el('span', { class: 'tag warn', text: 'Switched off' }),
    !p.pin && el('span', { class: 'tag warn', text: 'No PIN yet' }),
    el('div', { class: 'actions' },
      el('button', { class: 'small', type: 'button', text: 'New PIN', onclick: async () => {
        if (!confirm('Give ' + p.name + ' a new PIN? The old PIN stops working and they are signed out on every device.')) return;
        const given = await freshPin('', p.id);
        if (!userChanges([putChange('people', p, { pin: await pinCheck(given) }), logEntry('New PIN: ' + p.name)])) return;
        notice = 'New PIN for ' + p.name + ': ' + given + '. Give it to them now. It is not shown again.';
        if (p.id === me.id) startSession(db.people.find(x => x.id === me.id));
        render();
      } }),
      p.id !== me.id && el('button', { class: 'small', type: 'button', text: 'Sign out', onclick: () => {
        if (!confirm('Sign ' + p.name + ' out on every device? Their PIN keeps working.')) return;
        if (userChanges([putChange('people', p, { signedOut: localWhen(new Date(), true) }), logEntry('Signed out on every device: ' + p.name)])) {
          notice = p.name + ' is signed out on every device the next time each one syncs (within a few minutes, when online).';
          render();
        }
      } }),
      el('button', { class: 'small', type: 'button', text: 'Edit', onclick: () => { editingPerson = p.id; problemText = ''; render(); scrollTo(0, 0); } }),
      p.id !== me.id && el('button', { class: 'small danger', type: 'button', text: 'Remove', onclick: () => {
        if (isAdmin(p) && !otherAdmins(p)) return problem('Keep at least one admin who may sign in.');
        if (!confirm('Remove ' + p.name + '? Their PIN stops working.')) return;
        if (userChanges([{ type: 'delete', sheet: 'people', id: p.id, before: { name: p.name } }, logEntry('Removed person: ' + p.name)])) render();
      } }))));
  return el('div', { class: 'stack' }, form,
    rows.length ? el('div', { class: 'card' }, rows) : el('p', { class: 'hint', text: 'Nobody yet. Add the first person above.' }));
}

function logPanel() {
  if (!db.log.length) return el('p', { class: 'hint', text: 'Nothing has happened yet.' });
  const rows = db.log.slice(0, 300).map(e => el('tr', null,
    el('td', { style: 'white-space:nowrap', text: showWhen(e.when) }), el('td', { text: e.who || '' }),
    el('td', { text: e.what || '' }), el('td', { text: e.app || '' }), el('td', { text: e.device || '' })));
  return el('div', null,
    el('p', { class: 'muted small', style: 'margin-bottom:10px', text: 'The latest ' + rows.length + ' of ' + db.log.length + '. The Log tab in the Excel file keeps up to ' + LOG_ROWS + '. Wrong PINs are listed, never the PIN itself.' }),
    el('div', { class: 'card scroll' }, el('table', { class: 'grid' },
      el('thead', null, el('tr', null, ['When', 'Who', 'What', 'App', 'Device'].map(h => el('th', { scope: 'col', text: h })))),
      el('tbody', null, rows))));
}

// This device: its name in the log, the OneDrive connection and the Excel file.
function devicePanel() {
  const name = field('Name of this device in the activity log', { value: deviceName(), maxlength: 40, placeholder: 'Office computer' });
  return el('div', { class: 'stack' },
    el('form', { class: 'card grid', onsubmit: event => {
      event.preventDefault();
      if (name.input.value.trim()) localStorage.setItem(DEVICE_KEY, name.input.value.trim()); else localStorage.removeItem(DEVICE_KEY);
      notice = 'Saved. This device is called “' + deviceName() + '” in the activity log.';
      render();
    } }, name.node, el('div', { class: 'actions', style: 'align-self:end' }, el('button', { type: 'submit', text: 'Save name' }))),
    el('div', { class: 'card pad stack' },
      el('h2', { class: 'name', text: 'OneDrive' }),
      el('p', { class: 'muted', text: needsSignIn ? 'This device is not signed in to Microsoft. It shows the copy it keeps.' : 'Connected. Everything is kept in ' + (CONFIG.FILE_PATH || '') + '.' }),
      el('div', { class: 'actions' },
        base?.webUrl && el('a', { class: 'btn', href: base.webUrl, target: '_blank', rel: 'noopener', text: 'Open the Excel file' }),
        needsSignIn ? el('button', { type: 'button', text: 'Sign in with Microsoft', onclick: () => signIn() })
          : el('button', { type: 'button', text: 'Sync now', onclick: () => sync() }),
        !needsSignIn && el('button', { class: 'danger', type: 'button', text: 'Disconnect this device', onclick: disconnect })),
      el('p', { class: 'muted small', text: 'Disconnect signs this device out of Microsoft and removes its copy of the list. Nobody can use the app here until an admin connects it again.' })),
    el('p', { class: 'muted small', text: 'Harmony House app, version ' + VERSION + '.' }));
}
const VERSION = '1.1.0';
async function disconnect() {
  const count = pending.length;
  if (!confirm((count ? count + ' change' + (count === 1 ? ' has' : 's have') + ' not reached OneDrive yet and will be lost. ' : '') + 'Disconnect this device from OneDrive?')) return;
  localStorage.removeItem(AUTH_KEY);
  localStorage.removeItem(ACCOUNT_KEY);
  localStorage.removeItem(PERSON_KEY);
  needsSignIn = true;
  pending = [];
  base = null; db = null;
  await store('readwrite', 'base', undefined).catch(() => {});
  await store('readwrite', 'pending', undefined).catch(() => {});
  status('This device is disconnected from OneDrive.');
  go('#', true);
  showSyncState();
}

// ---------------------------------------------------------------------------
// Storage on this device (IndexedDB)
// ---------------------------------------------------------------------------
function store(mode, key, value) {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('harmony-house', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('state');
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(new Error('Storage on this device is busy.'));
    request.onsuccess = () => {
      const database = request.result;
      try {
        const transaction = database.transaction('state', mode);
        const objects = transaction.objectStore('state');
        const result = mode === 'readonly' ? objects.get(key) : value === undefined ? objects.delete(key) : objects.put(value, key);
        transaction.oncomplete = () => { database.close(); resolve(result.result); };
        transaction.onabort = () => { database.close(); reject(transaction.error); };
      } catch (error) { database.close(); reject(error); }
    };
  });
}
function savePending() {
  return store('readwrite', 'pending', pending).catch(() => status('Could not keep the changes on this device. Keep the app open until they reach OneDrive.'));
}
async function fingerprint(buffer) {
  return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', buffer)), byte => byte.toString(16).padStart(2, '0')).join('');
}

// ---------------------------------------------------------------------------
// Microsoft sign-in (authorization code flow with PKCE; no passwords or secrets are kept)
// ---------------------------------------------------------------------------
const AUTH_KEY = 'hh-auth', PKCE_KEY = 'hh-pkce', ACCOUNT_KEY = 'hh-account', SILENT_KEY = 'hh-silent-renewal';
const SCOPES = 'Files.ReadWrite offline_access';
const SIGN_IN_LIFETIME = 23 * 3600000;
class SignInNeeded extends Error {}
class Offline extends Error {}
const redirectUri = () => location.origin + location.pathname.replace(/index\.html$/, '');
const base64url = buffer => btoa(String.fromCharCode(...new Uint8Array(buffer))).replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, '');
const randomText = length => base64url(crypto.getRandomValues(new Uint8Array(length)));
async function net(url, options) {
  try { return await fetch(url, options); } catch { throw new Offline('No connection to OneDrive.'); }
}
async function signIn(prompt) {
  const verifier = randomText(48), state = randomText(16);
  localStorage.setItem(PKCE_KEY, JSON.stringify({ verifier, state, silent: prompt === 'none', hash: location.hash }));
  const challenge = base64url(await crypto.subtle.digest('SHA-256', utf8.encode(verifier)));
  const query = new URLSearchParams({ client_id: CONFIG.CLIENT_ID, response_type: 'code', redirect_uri: redirectUri(),
    response_mode: 'query', scope: SCOPES, state, code_challenge: challenge, code_challenge_method: 'S256' });
  if (prompt) query.set('prompt', prompt);
  location.assign(CONFIG.AUTHORITY + '/authorize?' + query);
}
// Microsoft limits sign-ins for web apps to 24 hours. When the app opens after that,
// it renews the sign-in without asking if the browser is still signed in to Microsoft.
async function renewSignInSilently() {
  if (!localStorage.getItem(ACCOUNT_KEY) || !navigator.onLine) return false;
  const tokens = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
  if (tokens && Date.now() - (tokens.signedInAt ?? 0) < SIGN_IN_LIFETIME) return false;
  if (Date.now() - Number(localStorage.getItem(SILENT_KEY) || 0) < 10 * 60000) return false;
  try { await fetch(CONFIG.AUTHORITY + '/authorize', { mode: 'no-cors', cache: 'no-store', signal: AbortSignal.timeout(5000) }); } catch { return false; }
  localStorage.setItem(SILENT_KEY, String(Date.now()));
  await signIn('none');
  return true;
}
async function finishSignIn() {
  const query = new URLSearchParams(location.search);
  if (!query.has('code') && !query.has('error')) return;
  const saved = JSON.parse(localStorage.getItem(PKCE_KEY) || 'null');
  history.replaceState(null, '', redirectUri() + (saved?.hash || ''));
  localStorage.removeItem(PKCE_KEY);
  if (query.has('error') && saved?.silent) throw new Error('An admin needs to sign this device in to Microsoft again. The app shows the copy it keeps.');
  if (query.has('error')) throw new Error('Sign-in was not completed. ' + (query.get('error_description') || query.get('error')));
  if (!saved || saved.state !== query.get('state')) throw new Error('Sign-in could not be verified. Please sign in again.');
  await tokenRequest({ grant_type: 'authorization_code', code: query.get('code'), redirect_uri: redirectUri(), code_verifier: saved.verifier });
}
async function tokenRequest(fields) {
  const response = await net(CONFIG.AUTHORITY + '/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: CONFIG.CLIENT_ID, scope: SCOPES, ...fields }) });
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const error = new Error(data.error_description || 'Microsoft sign-in failed.');
    error.code = data.error;
    throw error;
  }
  const previous = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
  const tokens = { access: data.access_token, expires: Date.now() + (Number(data.expires_in) - 120) * 1000, refresh: data.refresh_token ?? fields.refresh_token,
    signedInAt: fields.grant_type === 'authorization_code' ? Date.now() : previous?.signedInAt ?? 0 };
  localStorage.setItem(AUTH_KEY, JSON.stringify(tokens));
  localStorage.setItem(ACCOUNT_KEY, '1');
  return tokens;
}
async function accessToken() {
  const tokens = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
  if (!tokens) throw new SignInNeeded('This device is not signed in to Microsoft.');
  if (tokens.access && tokens.expires > Date.now()) return tokens.access;
  if (!tokens.refresh) throw new SignInNeeded('An admin needs to sign this device in to Microsoft again.');
  try { return (await tokenRequest({ grant_type: 'refresh_token', refresh_token: tokens.refresh })).access; } catch (error) {
    if (error instanceof Offline) throw error;
    localStorage.removeItem(AUTH_KEY);
    throw new SignInNeeded('The Microsoft sign-in on this device has expired. An admin needs to sign it in again.');
  }
}

// ---------------------------------------------------------------------------
// OneDrive (Microsoft Graph)
// ---------------------------------------------------------------------------
async function graph(path, options = {}, retry = true) {
  const token = await accessToken();
  const url = /^https?:/.test(path) ? path : CONFIG.GRAPH + path;
  const response = await net(url, { ...options, headers: { ...options.headers, Authorization: 'Bearer ' + token } });
  if (response.status === 401 && retry) {
    const tokens = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
    if (tokens) localStorage.setItem(AUTH_KEY, JSON.stringify({ ...tokens, access: null }));
    return graph(path, options, false);
  }
  return response;
}
async function graphError(response) {
  const data = await response.json().catch(() => ({}));
  const error = new Error(data.error?.message || 'OneDrive answered with error ' + response.status + '.');
  error.status = response.status;
  return error;
}
const filePath = () => String(CONFIG.FILE_PATH || '').split('/').filter(Boolean).map(enc).join('/');
async function remoteItem() {
  if (base?.itemId) {
    const response = await graph('/me/drive/items/' + enc(base.itemId));
    if (response.ok) return response.json();
    if (response.status !== 404) throw await graphError(response);
  }
  const response = await graph('/me/drive/root:/' + filePath());
  if (response.ok) return response.json();
  if (response.status !== 404) throw await graphError(response);
  // No workbook yet: make an empty one (OneDrive creates the folder too).
  const created = await graph('/me/drive/root:/' + filePath() + ':/content?@microsoft.graph.conflictBehavior=fail',
    { method: 'PUT', headers: { 'Content-Type': excelType }, body: emptyWorkbook() });
  if (!created.ok && created.status !== 409) throw await graphError(created);
  const again = await graph('/me/drive/root:/' + filePath());
  if (!again.ok) throw await graphError(again);
  return again.json();
}
async function download(item) {
  const url = item['@microsoft.graph.downloadUrl'];
  const response = url ? await net(url) : await graph('/me/drive/items/' + enc(item.id) + '/content');
  if (!response.ok) throw await graphError(response);
  return response.arrayBuffer();
}
let backupWarning = '';
const localDay = () => localWhen().slice(0, 10);
async function dailyBackup(item) {
  const day = localDay();
  const folder = item.parentReference?.id;
  if (base.backupDay === day || !folder || !CONFIG.BACKUP_FOLDER) return;
  try {
    const created = await graph('/me/drive/items/' + enc(folder) + '/children', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name: CONFIG.BACKUP_FOLDER, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) });
    if (!created.ok && created.status !== 409) throw await graphError(created);
    const name = base.name.replace(/\.xlsx$/i, '') + ' - Backup ' + day + '.xlsx';
    const saved = await graph('/me/drive/items/' + enc(folder) + ':/' + enc(CONFIG.BACKUP_FOLDER) + '/' + enc(name) + ':/content?@microsoft.graph.conflictBehavior=fail',
      { method: 'PUT', headers: { 'Content-Type': excelType }, body: base.bytes });
    if (!saved.ok && saved.status !== 409) throw await graphError(saved);
    base.backupDay = day;
    backupWarning = '';
  } catch (error) {
    if (error instanceof Offline || error instanceof SignInNeeded) throw error;
    backupWarning = ' Today’s backup copy could not be made: ' + error.message;
  }
}

// ---------------------------------------------------------------------------
// Sync: get the latest copy, apply this device's changes, save with a check
// that nobody else saved in between (If-Match), and repeat if they did.
// ---------------------------------------------------------------------------
let syncing = false, syncAgain = false, syncTimer = 0, lastSync = 0;
let needsSignIn = true, offline = false, syncProblem = '';
function scheduleSync(delay = 0) { clearTimeout(syncTimer); syncTimer = setTimeout(sync, delay); }
const adminHere = () => isAdmin(db ? person() : null);
async function sync() {
  if (!CONFIG.CLIENT_ID || needsSignIn) { showSyncState(); return; }
  if (syncing) { syncAgain = true; return; }
  syncing = true; syncAgain = false;
  showSyncState();
  const skipped = [];
  let saved = false, refreshed = false, opened = false;
  try {
    let unconfirmed = await store('readonly', 'unconfirmed').catch(() => null);
    for (let attempt = 0; ; attempt++) {
      const item = await remoteItem();
      offline = false;
      if (unconfirmed && base && item.id === base.itemId && item.cTag === base.cTag) {
        unconfirmed = null;
        await store('readwrite', 'unconfirmed', undefined).catch(() => {});
      }
      if (!base || item.id !== base.itemId || item.cTag !== base.cTag) {
        const bytes = await download(item);
        if (unconfirmed) {
          // OneDrive's copy is exactly what this device uploaded: those changes are already in it.
          if (await fingerprint(bytes) === unconfirmed.hash) { pending = pending.slice(unconfirmed.count); saved = true; await savePending(); }
          unconfirmed = null;
          await store('readwrite', 'unconfirmed', undefined).catch(() => {});
        }
        await withRebuildLock(async () => {
          const previous = base;
          opened = !previous; refreshed = Boolean(previous);
          base = { itemId: item.id, name: item.name, eTag: item.eTag, cTag: item.cTag, webUrl: item.webUrl, bytes, backupDay: previous?.backupDay };
          try {
            const result = await rebuild(bytes, pending);
            pending = result.kept;
            skipped.push(...result.skipped);
          } catch (error) { base = previous; throw error; }
          await store('readwrite', 'base', base);
          await savePending();
        });
      } else if (item.eTag !== base.eTag || item.webUrl !== base.webUrl) {
        base.eTag = item.eTag; base.webUrl = item.webUrl;
        await store('readwrite', 'base', base);
      }
      if (!pending.length) break;
      let bytes, count;
      await withRebuildLock(async () => { bytes = exportWorkbook(); count = pending.length; });
      await dailyBackup(item);
      unconfirmed = { hash: await fingerprint(bytes), count };
      await store('readwrite', 'unconfirmed', unconfirmed).catch(() => {});
      const response = await graph('/me/drive/items/' + enc(base.itemId) + '/content',
        { method: 'PUT', headers: { 'If-Match': base.eTag, 'Content-Type': excelType }, body: bytes });
      if (!response.ok) { unconfirmed = null; await store('readwrite', 'unconfirmed', undefined).catch(() => {}); }
      if (response.status === 412 && attempt < 4) continue;   // another device saved first: get its copy and try again
      if (!response.ok) throw await graphError(response);
      const result = await response.json();
      base = { ...base, eTag: result.eTag, cTag: result.cTag, bytes: bytes.buffer };
      pending = pending.slice(count);
      saved = true;
      await store('readwrite', 'base', base);
      await savePending();
      unconfirmed = null;
      await store('readwrite', 'unconfirmed', undefined).catch(() => {});
      if (!pending.length) break;
    }
    syncProblem = '';
    if (opened || refreshed || skipped.length) render();
    const admin = adminHere();
    const tabs = admin && db?.otherTabs?.length ? ' Note: the tab' + (db.otherTabs.length > 1 ? 's ' : ' ') + db.otherTabs.map(t => '“' + t + '”').join(', ') +
      ' in the Excel file ' + (db.otherTabs.length > 1 ? 'are' : 'is') + ' not kept when the app saves.' : '';
    if (skipped.length && admin) status('Synced. Not applied, because it was changed or removed on another device: ' + skipped.join('; ') + '.' + tabs);
    else if (admin && (saved || refreshed)) status((backupWarning + tabs).trim());
    else status('');
  } catch (error) {
    if (error instanceof SignInNeeded) { needsSignIn = true; status(error.message); render(); }
    else if (error instanceof Offline) {
      offline = true;
      status(base ? '' : 'Offline. Connect to the internet to open the app the first time.');
      if (!base) render();
    } else if (error.status === 423) {
      syncProblem = 'locked';
      status(adminHere() ? 'OneDrive says the Excel file is locked, probably because it is open in Excel. Close it there; the app will try again.' : '');
    } else {
      syncProblem = error.message;
      status('Could not sync with OneDrive. ' + error.message);
    }
  } finally {
    syncing = false;
    lastSync = Date.now();
    showSyncState();
    if (syncAgain) scheduleSync(500);
  }
}
function showSyncState() {
  const badge = get('fileState');
  const count = pending.length;
  let state = '', text = '';
  if (!CONFIG.CLIENT_ID) [state, text] = ['error', 'Setup needed'];
  else if (needsSignIn && db) [state, text] = ['signin', 'Not connected'];
  else if (offline && db) [state, text] = ['offline', 'Offline'];
  else if (syncProblem) [state, text] = ['error', 'Sync problem'];
  else if (count && adminHere()) [state, text] = ['pending', 'Saving…'];
  badge.dataset.state = state;
  badge.hidden = !state;
  badge.textContent = text;
}
addEventListener('online', () => { offline = false; scheduleSync(0); });
addEventListener('offline', () => { offline = true; showSyncState(); });
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && Date.now() - lastSync > 30000) scheduleSync(0); });
setInterval(() => {
  if (document.visibilityState !== 'visible' || syncing || needsSignIn) return;
  if (pending.length || Date.now() - lastSync > 3 * 60000) sync();
}, 30000);

async function start() {
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => {});
  parseRoute();
  if (!CONFIG.CLIENT_ID) { render(); showSyncState(); return; }
  let signInMessage = '';
  try { await finishSignIn(); } catch (error) { signInMessage = error.message; }
  parseRoute();
  if (!signInMessage && await renewSignInSilently()) { status('Renewing the Microsoft sign-in…'); return; }
  needsSignIn = !localStorage.getItem(AUTH_KEY);
  try {
    base = await store('readonly', 'base') ?? null;
    pending = await store('readonly', 'pending') ?? [];
  } catch {}
  if (base) {
    try {
      const result = await withRebuildLock(() => rebuild(base.bytes, pending));
      pending = result.kept;
    } catch (error) { base = null; status('The copy kept on this device could not be opened. ' + error.message); }
  }
  if (signInMessage) status(signInMessage);
  render();
  showSyncState();
  if (!needsSignIn) sync();
}
start();
