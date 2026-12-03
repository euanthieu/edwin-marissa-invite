/**
 * Backend for Edwin & Marissa's invitation: guest RSVPs + the admin page.
 * Paste into the sheet "Wedding Dela Pena": Extensions > Apps Script, then Deploy > Manage deployments > New version.
 *
 * Guests tab: Name | Group | Adult / Kid | RSVP | Code | Invite link | Seats | Replied at | Household
 *  - People who share a Code are on one invite (a household). Seats = how many people are on it.
 *  - RSVP (column D) is set to Yes or No per person, so the colours and counts stay per person.
 * Invites tab: Code | Sent at | Created   (made automatically; "Sent" is ticked from the admin page)
 * RSVP Responses tab: every reply, in full.
 *
 * Menu Invitation > Set admin password  — do this once before using /admin.
 */

const SITE_URL = 'https://edwin-marissa-invite.vercel.app/';
const GUESTS = 'Guests';
const RESPONSES = 'RSVP Responses';
const INVITES = 'Invites';
const COL = { name: 1, group: 2, kind: 3, rsvp: 4, code: 5, link: 6, seats: 7, at: 8, house: 9 };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Invitation')
    .addItem('Set admin password', 'setAdminPassword')
    .addItem('Make / refresh invite links', 'makeLinks')
    .addToUi();
}

/* ---------------- admin password ---------------- */

function setAdminPassword() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Admin password', 'Choose the password for the invitation admin page (at least 6 characters):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pw = r.getResponseText().trim();
  if (pw.length < 6) { ui.alert('Please use at least 6 characters.'); return; }
  const props = PropertiesService.getScriptProperties();
  props.setProperty('ADMIN_PASSWORD', pw);
  props.setProperty('TOKEN_SECRET', Utilities.getUuid()); // signs everyone out of the admin page
  ui.alert('Saved. Use this password to sign in at ' + SITE_URL + 'admin');
}

function makeToken_(pw) {
  const secret = PropertiesService.getScriptProperties().getProperty('TOKEN_SECRET') || '';
  const sig = Utilities.computeHmacSha256Signature(pw + '|admin', secret);
  return sig.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function checkToken_(token) {
  const pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  return !!pw && !!token && token === makeToken_(pw);
}

/* ---------------- web endpoints ---------------- */

/** Guest page asks: who is this invite for? */
function doGet(e) {
  if (e.parameter && e.parameter.action === 'rsvp') return rsvp_(e); // replies sent as a GET (more reliable on iPhones)
  const code = String((e.parameter && e.parameter.code) || '').toLowerCase();
  const members = code ? findHousehold_(code) : [];
  const out = members.length
    ? { label: joinNames_(members.map(m => m.name)), members: members.map(m => ({ name: m.name, kid: m.kid, rsvp: m.rsvp })) }
    : { label: null, members: [] };
  return json_(out);
}

/** Guest RSVP (form post) or admin action (JSON post). */
function doPost(e) {
  let body = null;
  try {
    if (e.postData && String(e.postData.type || '').indexOf('text/plain') === 0) body = JSON.parse(e.postData.contents);
  } catch (err) { body = null; }
  if (body && body.action) return json_(admin_(body));
  return rsvp_(e);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- guest RSVP ---------------- */

function rsvp_(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = e.parameter || {};
    const ss = SpreadsheetApp.getActive();
    const code = String(p.code || '').toLowerCase();
    let replies = [];
    try { replies = JSON.parse(p.members || '[]'); } catch (err) { replies = []; }
    if (!replies.length && p.name) replies = [{ name: p.name, going: p.attending === 'Yes' }];

    const members = code ? findHousehold_(code) : [];
    const now = new Date();
    if (members.length) {
      const sh = ss.getSheetByName(GUESTS);
      members.forEach(m => {
        const r = replies.find(x => String(x.name).toLowerCase() === m.name.toLowerCase());
        if (!r) return;
        sh.getRange(m.row, COL.rsvp).setValue(r.going ? 'Yes' : 'No');
        sh.getRange(m.row, COL.at).setValue(now);
      });
    }

    const log = responsesSheet_();
    const yes = replies.filter(r => r.going).map(r => String(r.name));
    const no = replies.filter(r => !r.going).map(r => String(r.name));
    const who = yes.length && no.length ? joinNames_(yes) + ' (not coming: ' + joinNames_(no) + ')' : joinNames_(yes.length ? yes : no);
    log.appendRow([now, clean_(code), clean_(who), yes.length ? 'Yes' : 'No', yes.length, clean_(p.phone), clean_(p.message), members.length ? 'Yes' : 'No']);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function responsesSheet_() {
  const ss = SpreadsheetApp.getActive();
  let log = ss.getSheetByName(RESPONSES);
  if (!log) {
    log = ss.insertSheet(RESPONSES);
    log.appendRow(['Received', 'Code', 'Name', 'Attending', 'Seats', 'Mobile', 'Message', 'On guest list']);
    log.setFrozenRows(1);
  }
  return log;
}

/* ---------------- admin actions ---------------- */

function admin_(req) {
  if (req.action === 'login') {
    const cache = CacheService.getScriptCache();
    const fails = Number(cache.get('fails') || 0);
    if (fails >= 10) return { ok: false, error: 'locked' };
    const pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
    if (!pw) return { ok: false, error: 'nopassword' };
    if (String(req.password || '') !== pw) {
      cache.put('fails', String(fails + 1), 600);
      Utilities.sleep(800);
      return { ok: false, error: 'wrong' };
    }
    cache.remove('fails');
    return { ok: true, token: makeToken_(pw) };
  }
  if (!checkToken_(req.token)) return { ok: false, error: 'auth' };

  if (req.action === 'list') return list_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (req.action === 'save') return save_(req);
    if (req.action === 'remove') return remove_(req);
    if (req.action === 'sent') return markSent_(req);
    return { ok: false, error: 'unknown action' };
  } finally {
    lock.releaseLock();
  }
}

function list_() {
  const guests = readGuests_().map(g => ({ row: g.row, name: g.name, group: g.group, kid: g.kid, rsvp: g.rsvp, code: g.code }));
  const inv = invitesMap_();
  const invites = {};
  Object.keys(inv).forEach(c => { invites[c] = { sent: inv[c].sent ? new Date(inv[c].sent).toISOString() : '' }; });
  return { ok: true, site: SITE_URL, guests: guests, invites: invites };
}

/** Create or edit an invite. req: { code?, members: [{ row?, name, kid, group }] } */
function save_(req) {
  const members = (req.members || []).filter(m => String(m.name || '').trim());
  if (!members.length) return { ok: false, error: 'Add at least one person.' };
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  const all = readGuests_();
  const used = new Set(all.map(g => g.code).filter(Boolean));
  let code = String(req.code || '').toLowerCase();
  if (!code) code = newCode_(members[0].name, used);
  const link = linkFor_(code);
  const keep = new Set(members.filter(m => m.row).map(m => Number(m.row)));
  const touched = new Set([code]);

  // people taken off this invite
  all.filter(g => g.code === code && !keep.has(g.row)).forEach(g => clearInvite_(sh, g));

  members.forEach(m => {
    const name = clean_(String(m.name).trim());
    const kind = m.kid ? 'Kid' : 'Adult';
    if (m.row) {
      const g = all.find(x => x.row === Number(m.row));
      if (!g) return;
      if (g.code && g.code !== code) touched.add(g.code); // moved from another invite
      sh.getRange(g.row, COL.name).setValue(name);
      sh.getRange(g.row, COL.kind).setValue(kind);
      sh.getRange(g.row, COL.code, 1, 2).setValues([[code, link]]);
      sh.getRange(g.row, COL.house).setValue(code);
    } else {
      const row = Math.max(lastGuestRow_(sh), 1) + 1;
      sh.getRange(row, 1, 1, COL.house).setValues([[name, clean_(m.group || ''), kind, '', code, link, '', '', code]]);
    }
  });
  touched.forEach(c => refreshSeats_(sh, c));
  const inv = invitesSheet_();
  if (!invitesMap_()[code]) inv.appendRow([code, '', new Date()]);
  return { ok: true, code: code, link: link };
}

function remove_(req) {
  const code = String(req.code || '').toLowerCase();
  if (!code) return { ok: false, error: 'No invite given.' };
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  readGuests_().filter(g => g.code === code).forEach(g => clearInvite_(sh, g));
  const inv = invitesSheet_();
  const vals = inv.getDataRange().getValues();
  for (let i = vals.length - 1; i >= 1; i--) if (String(vals[i][0]).toLowerCase() === code) inv.deleteRow(i + 1);
  return { ok: true };
}

function markSent_(req) {
  const code = String(req.code || '').toLowerCase();
  const inv = invitesSheet_();
  const vals = inv.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]).toLowerCase() === code) { inv.getRange(i + 1, 2).setValue(req.sent ? new Date() : ''); return { ok: true }; }
  }
  inv.appendRow([code, req.sent ? new Date() : '', new Date()]);
  return { ok: true };
}

/* ---------------- sheet helpers ---------------- */

function readGuests_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  const last = lastGuestRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, COL.house).getValues().map((r, i) => ({
    row: i + 2,
    name: titleCase_(String(r[COL.name - 1]).trim()),
    group: String(r[COL.group - 1]),
    kid: String(r[COL.kind - 1]).toLowerCase() === 'kid',
    rsvp: String(r[COL.rsvp - 1]),
    code: String(r[COL.code - 1]).trim().toLowerCase(),
    house: String(r[COL.house - 1]).trim()
  })).filter(g => g.name);
}

/** Last row with a name in column A (the summary block in J:K doesn't count). */
function lastGuestRow_(sh) {
  const vals = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]).trim()) return i + 1;
  return 1;
}

function clearInvite_(sh, g) {
  sh.getRange(g.row, COL.code, 1, 2).clearContent();
  sh.getRange(g.row, COL.seats, 1, 3).clearContent(); // seats, replied at, household
  if (g.rsvp === 'Yes' || g.rsvp === 'No') sh.getRange(g.row, COL.rsvp).clearContent();
}

function refreshSeats_(sh, code) {
  const rows = readGuests_().filter(g => g.code === code);
  rows.forEach(g => sh.getRange(g.row, COL.seats).setValue(rows.length));
}

function invitesSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(INVITES);
  if (!sh) {
    sh = ss.insertSheet(INVITES);
    sh.appendRow(['Code', 'Sent at', 'Created']);
    sh.setFrozenRows(1);
  }
  return sh;
}
function invitesMap_() {
  const vals = invitesSheet_().getDataRange().getValues();
  const out = {};
  for (let i = 1; i < vals.length; i++) if (vals[i][0]) out[String(vals[i][0]).toLowerCase()] = { sent: vals[i][1] || '', created: vals[i][2] || '' };
  return out;
}

function findHousehold_(code) {
  return readGuests_().filter(g => g.code === code);
}

/** Older bulk option: one link per Household value (column I), blank = solo. Keeps existing codes. */
function makeLinks() {
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  sh.getRange(1, COL.code, 1, 2).setValues([['Code', 'Invite link']]);
  sh.getRange(1, COL.seats, 1, 3).setValues([['Seats', 'Replied at', 'Household']]);
  const all = readGuests_();
  const used = new Set(all.map(g => g.code).filter(Boolean));
  const groups = new Map();
  all.forEach(g => {
    const key = g.house ? 'h:' + g.house.toLowerCase() : 'p:' + g.row;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(g);
  });
  groups.forEach(list => {
    let code = (list.find(g => g.code) || {}).code;
    if (!code) code = newCode_(list[0].name, used);
    list.forEach(g => {
      sh.getRange(g.row, COL.code, 1, 2).setValues([[code, linkFor_(code)]]);
      sh.getRange(g.row, COL.seats).setValue(list.length);
      if (!g.house) sh.getRange(g.row, COL.house).setValue(code);
    });
  });
}

/* ---------------- small helpers ---------------- */

function newCode_(name, used) {
  const base = slug_(String(name).split(/[\s,&]+/)[0]) || 'guest';
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  let code;
  do {
    let rnd = '';
    for (let i = 0; i < 4; i++) rnd += chars[Math.floor(Math.random() * chars.length)];
    code = base + '-' + rnd;
  } while (used.has(code));
  used.add(code);
  return code;
}
function linkFor_(code) { return SITE_URL.replace(/#.*$/, '') + '#' + code; }
function clean_(v) { return String(v || '').slice(0, 1000).replace(/^[=+\-@]/, "'$&"); } // stop formula injection
function joinNames_(a) { return a.length < 2 ? (a[0] || '') : a.slice(0, -1).join(', ') + ' & ' + a[a.length - 1]; }
function slug_(s) {
  return s.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ñ/g, 'n')
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
}
// Names typed in lowercase still show nicely ("lola lina" -> "Lola Lina"); names you capitalise yourself are left alone.
function titleCase_(s) { return s === s.toLowerCase() ? s.replace(/\b\p{L}/gu, c => c.toUpperCase()) : s; }
