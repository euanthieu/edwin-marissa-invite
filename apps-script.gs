/**
 * RSVP backend for Edwin & Marissa's invitation.
 * Paste into the sheet "Wedding Dela Pena": Extensions > Apps Script.
 *
 * Uses your existing "Guests" tab (Name | Group | Adult / Kid | RSVP).
 * It never touches columns A-C. It writes:
 *   D  RSVP        Yes / No when a guest replies
 *   E  Code        the guest's personal link code (made once, then kept)
 *   F  Invite link the link to send them
 *   G  Seats       how many people that link may reply for (default 1, edit freely)
 *   H  Replied at
 * and logs every reply in full on a new tab, "RSVP Responses".
 */

const SITE_URL = 'https://edwin-marissa-invite.vercel.app/'; // <- your published invitation URL
const GUESTS = 'Guests';
const RESPONSES = 'RSVP Responses';
const COL = { name: 1, rsvp: 4, code: 5, link: 6, seats: 7, at: 8 };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Invitation')
    .addItem('Make / refresh invite links', 'makeLinks')
    .addToUi();
}

/** Gives every guest a stable code and a personal link. Safe to run again after adding or renaming guests. */
function makeLinks() {
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  sh.getRange(1, COL.code, 1, 4).setValues([['Code', 'Invite link', 'Seats', 'Replied at']]);
  const last = sh.getLastRow();
  if (last < 2) return;
  const rows = sh.getRange(2, 1, last - 1, COL.at).getValues();
  const used = new Set(rows.map(r => String(r[COL.code - 1])).filter(Boolean));
  rows.forEach((r, i) => {
    const name = String(r[COL.name - 1]).trim();
    if (!name) return;
    let code = String(r[COL.code - 1]).trim();
    if (!code) {
      const base = slug(name) || 'guest';
      code = base; let n = 2;
      while (used.has(code)) code = base + '-' + n++;
      used.add(code);
    }
    const row = i + 2;
    sh.getRange(row, COL.code).setValue(code);
    sh.getRange(row, COL.link).setValue(SITE_URL.replace(/#.*$/, '') + '#' + code);
    if (r[COL.seats - 1] === '' || r[COL.seats - 1] === null) sh.getRange(row, COL.seats).setValue(1);
  });
}

/** Page asks: who is this link for? */
function doGet(e) {
  const code = String((e.parameter && e.parameter.code) || '').toLowerCase();
  const g = code ? findGuest(code) : null;
  const out = g ? { name: g.name, seats: g.seats, rsvp: g.rsvp } : { name: null };
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Page sends a reply. */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = e.parameter || {};
    const clean = v => String(v || '').slice(0, 1000).replace(/^[=+\-@]/, "'$&"); // stop formula injection
    const ss = SpreadsheetApp.getActive();
    let log = ss.getSheetByName(RESPONSES);
    if (!log) {
      log = ss.insertSheet(RESPONSES);
      log.appendRow(['Received', 'Code', 'Name', 'Attending', 'Seats', 'Mobile', 'Message', 'On guest list']);
      log.setFrozenRows(1);
    }
    const code = clean(p.code).toLowerCase();
    const g = code ? findGuest(code) : null;
    const now = new Date();
    log.appendRow([now, code, clean(p.name), clean(p.attending), Number(p.seats) || 0, clean(p.phone), clean(p.message), g ? 'Yes' : 'No']);
    if (g) {
      const sh = ss.getSheetByName(GUESTS);
      sh.getRange(g.row, COL.rsvp).setValue(p.attending === 'Yes' ? 'Yes (' + (Number(p.seats) || 1) + ')' : 'No');
      sh.getRange(g.row, COL.at).setValue(now);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function findGuest(code) {
  const sh = SpreadsheetApp.getActive().getSheetByName(GUESTS);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const rows = sh.getRange(2, 1, last - 1, COL.at).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][COL.code - 1]).toLowerCase() === code) {
      return { row: i + 2, name: titleCase(String(rows[i][COL.name - 1])), seats: Number(rows[i][COL.seats - 1]) || 1, rsvp: rows[i][COL.rsvp - 1] };
    }
  }
  return null;
}

function slug(s) {
  return s.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ñ/g, 'n')
    .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
}
// Names typed in lowercase still show nicely ("lola lina" -> "Lola Lina"); names you capitalise yourself are left alone.
function titleCase(s) {
  return s === s.toLowerCase() ? s.replace(/\b\p{L}/gu, c => c.toUpperCase()) : s;
}
