/**
 * RSVP backend for Edwin & Marissa's invitation.
 * Paste into the sheet "Wedding Dela Pena": Extensions > Apps Script.
 *
 * Guests tab: Name | Group | Adult / Kid | RSVP | Code | Invite link | Seats | Replied at | Household
 *  - Column I "Household": give people who share one invite the same value (e.g. "Direk family").
 *    Leave it blank for someone invited on their own.
 *  - Invitation > Make / refresh invite links gives each household ONE code and link (columns E and F).
 *  - Each person's RSVP (column D) is set to Yes or No separately, so the colours and counts stay per person.
 * Every reply is also logged on the "RSVP Responses" tab.
 */

const SITE_URL = 'https://edwin-marissa-invite.vercel.app/';
const GUESTS = 'Guests';
const RESPONSES = 'RSVP Responses';
const COL = { name: 1, kind: 3, rsvp: 4, code: 5, link: 6, seats: 7, at: 8, house: 9 };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Invitation')
    .addItem('Make / refresh invite links', 'makeLinks')
    .addToUi();
}

/** One stable code and link per household. Safe to run again after adding guests or households. */
function makeLinks() {
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  sh.getRange(1, COL.code, 1, 2).setValues([['Code', 'Invite link']]);
  sh.getRange(1, COL.seats, 1, 3).setValues([['Seats', 'Replied at', 'Household']]);
  const last = sh.getLastRow();
  if (last < 2) return;
  const rows = sh.getRange(2, 1, last - 1, COL.house).getValues();

  // group rows: same Household value = one invite; blank = invited alone
  const groups = new Map();
  rows.forEach((r, i) => {
    const name = String(r[COL.name - 1]).trim();
    if (!name) return;
    const house = String(r[COL.house - 1]).trim();
    const key = house ? 'h:' + house.toLowerCase() : 'p:' + i;
    if (!groups.has(key)) groups.set(key, { label: house || name, idx: [] });
    groups.get(key).idx.push(i);
  });

  const used = new Set();
  groups.forEach(g => g.idx.forEach(i => { const c = String(rows[i][COL.code - 1]).trim(); if (c) used.add(c); }));

  const codes = sh.getRange(2, COL.code, last - 1, 3).getValues(); // E, F, G
  groups.forEach(g => {
    // keep a code already given to anyone in this household, so sent links keep working
    let code = g.idx.map(i => String(rows[i][COL.code - 1]).trim()).find(Boolean);
    if (!code) {
      const base = slug(g.label) || 'guest';
      code = base; let n = 2;
      while (used.has(code)) code = base + '-' + n++;
      used.add(code);
    }
    g.idx.forEach(i => {
      codes[i][0] = code;
      codes[i][1] = SITE_URL.replace(/#.*$/, '') + '#' + code;
      codes[i][2] = g.idx.length;
    });
  });
  sh.getRange(2, COL.code, last - 1, 3).setValues(codes);
}

/** Page asks: who is this invite for? */
function doGet(e) {
  const code = String((e.parameter && e.parameter.code) || '').toLowerCase();
  const members = code ? findHousehold(code) : [];
  const out = members.length
    ? { label: joinNames(members.map(m => m.name)), members: members.map(m => ({ name: m.name, kid: m.kid, rsvp: m.rsvp })) }
    : { label: null, members: [] };
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Page sends a reply: one Yes/No per household member (or a single name on the open link). */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = e.parameter || {};
    const clean = v => String(v || '').slice(0, 1000).replace(/^[=+\-@]/, "'$&"); // stop formula injection
    const ss = SpreadsheetApp.getActive();
    const code = String(p.code || '').toLowerCase();
    let replies = [];
    try { replies = JSON.parse(p.members || '[]'); } catch (err) { replies = []; }
    if (!replies.length && p.name) replies = [{ name: p.name, going: p.attending === 'Yes' }];

    const members = code ? findHousehold(code) : [];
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

    let log = ss.getSheetByName(RESPONSES);
    if (!log) {
      log = ss.insertSheet(RESPONSES);
      log.appendRow(['Received', 'Code', 'Name', 'Attending', 'Seats', 'Mobile', 'Message', 'On guest list']);
      log.setFrozenRows(1);
    }
    const yes = replies.filter(r => r.going).map(r => String(r.name));
    const no = replies.filter(r => !r.going).map(r => String(r.name));
    const who = yes.length && no.length ? joinNames(yes) + ' (not coming: ' + joinNames(no) + ')' : joinNames(yes.length ? yes : no);
    log.appendRow([now, clean(code), clean(who), yes.length ? 'Yes' : 'No', yes.length, clean(p.phone), clean(p.message), members.length ? 'Yes' : 'No']);

    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function findHousehold(code) {
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, COL.house).getValues();
  const out = [];
  rows.forEach((r, i) => {
    if (String(r[COL.code - 1]).toLowerCase() === code && String(r[COL.name - 1]).trim()) {
      out.push({ row: i + 2, name: titleCase(String(r[COL.name - 1]).trim()), kid: String(r[COL.kind - 1]).toLowerCase() === 'kid', rsvp: r[COL.rsvp - 1] });
    }
  });
  return out;
}

function joinNames(a) {
  return a.length < 2 ? (a[0] || '') : a.slice(0, -1).join(', ') + ' & ' + a[a.length - 1];
}
function slug(s) {
  return s.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ñ/g, 'n')
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
}
// Names typed in lowercase still show nicely ("lola lina" -> "Lola Lina"); names you capitalise yourself are left alone.
function titleCase(s) {
  return s === s.toLowerCase() ? s.replace(/\b\p{L}/gu, c => c.toUpperCase()) : s;
}
