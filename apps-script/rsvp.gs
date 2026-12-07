/**
 * RSVP responses for the wedding invitation site (index.html).
 *
 * Paste this into the RSVP sheet: Extensions → Apps Script (replacing the old code).
 * Deployed as a Web app with
 *   Execute as:      Me
 *   Who has access:  Anyone
 * whose URL (ends in /exec) is RSVP_ENDPOINT in index.html.
 * After any edit here: Deploy → Manage deployments → Edit → Version: New version → Deploy
 * (this keeps the same URL, so index.html needs no change).
 *
 * Setup: set GUEST_LIST_ID below, then pick checkSetup in the toolbar and press Run once.
 * Google asks you to allow access to the guest-list spreadsheet; allow it.
 *
 * Layout of the RSVP tab, one row per person:
 *   A code   B name   C answer (Yes / No)   D message (shared by the party)   E time received
 *
 * Only invitation codes on the guest list are accepted. Each invitation keeps one set of rows:
 * answering again updates that invitation's rows instead of adding new ones, and an invitation
 * can't list more people than its guest-list entry has (names + open slots).
 *
 * The page sends:  code, rows = JSON [{"name":"Juan Dela Cruz","answer":"Yes"}, ...], message
 */

// The guest-list spreadsheet's ID: the long part of its URL between /d/ and /edit
const GUEST_LIST_ID = '';
const GUEST_LIST_TAB = ''; // '' = first tab; otherwise the tab's exact name
const GUEST_COLUMN = 1;    // A: names, one per line; a line that is just a number = open slots
const CODE_COLUMN = 2;     // B: invitation code
const RSVP_TAB = '';       // '' = first tab of this (RSVP) spreadsheet

function doPost(e) {
  const p = (e && e.parameter) || {};
  const invite = findInvite(p.code);
  if (!invite) return reply({ ok: false, error: 'unknown code' });

  const people = parsePeople(p.rows).slice(0, Math.max(1, invite.size));
  if (!people.length) return reply({ ok: false, error: 'no names' });

  const message = safe(p.message);
  const time = new Date();
  const values = people.map(r => [safe(invite.code), safe(r.name), r.answer === 'Yes' ? 'Yes' : 'No', message, time]);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return reply({ ok: false, error: 'busy' }); // wait up to 60 s for others saving
  const existing = []; // row numbers already holding this invitation
  try {
    const sheet = getTab(SpreadsheetApp.getActive(), RSVP_TAB);
    const key = invite.code.toLowerCase();
    sheet.getDataRange().getValues().forEach((row, i) => {
      if (String(row[0]).trim().toLowerCase() === key) existing.push(i + 1);
    });

    // Update this invitation's rows in place, add any extra people, remove rows no longer needed
    values.forEach((row, i) => {
      if (i < existing.length) sheet.getRange(existing[i], 1, 1, row.length).setValues([row]);
      else sheet.appendRow(row);
    });
    existing.slice(values.length).reverse().forEach(r => sheet.deleteRow(r));
    SpreadsheetApp.flush(); // finish writing before the next RSVP gets the lock
  } finally {
    lock.releaseLock();
  }
  return reply({ ok: true, saved: values.length, updated: Math.min(existing.length, values.length) });
}

// The guest-list entry for a code (any case): { code, size }, or null if it isn't there
function findInvite(rawCode) {
  const code = String(rawCode || '').trim().toLowerCase();
  if (!code || !GUEST_LIST_ID) return null;
  const rows = getTab(SpreadsheetApp.openById(GUEST_LIST_ID), GUEST_LIST_TAB).getDataRange().getDisplayValues();
  const row = rows.find(r => String(r[CODE_COLUMN - 1]).trim().toLowerCase() === code);
  if (!row) return null;

  let size = 0; // invited names + open slots, counted the same way as guest-list.gs
  String(row[GUEST_COLUMN - 1]).split(/\r?\n/).forEach(line => {
    const value = line.trim();
    if (!value) return;
    const slots = value.match(/^\+?\s*(\d+)(\s*slots?)?$/i); // "2", "+2" or "2 slots"
    size += slots ? Number(slots[1]) : 1;
  });
  return { code: String(row[CODE_COLUMN - 1]).trim(), size };
}

function parsePeople(json) {
  let list = [];
  try { list = JSON.parse(json || '[]'); } catch (err) { list = []; }
  return (Array.isArray(list) ? list : []).filter(r => r && String(r.name || '').trim());
}

function getTab(book, name) {
  return name ? book.getSheetByName(name) : book.getSheets()[0];
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Stops text starting with = + - @ from running as a spreadsheet formula
function safe(v) {
  const s = String(v || '').slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// Run once from the editor after setting GUEST_LIST_ID: grants access and checks both sheets
function checkSetup() {
  if (!GUEST_LIST_ID) throw new Error('Set GUEST_LIST_ID at the top of this script first.');
  const guests = getTab(SpreadsheetApp.openById(GUEST_LIST_ID), GUEST_LIST_TAB);
  const codes = guests.getDataRange().getDisplayValues().filter(r => String(r[CODE_COLUMN - 1]).trim()).length;
  const rsvp = getTab(SpreadsheetApp.getActive(), RSVP_TAB);
  console.log(`Guest list "${guests.getName()}": ${codes} rows with a code (including any header).`);
  console.log(`RSVPs go to "${rsvp.getName()}": columns A code, B name, C answer, D message, E time.`);
}
