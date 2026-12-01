/**
 * Guest-list lookup for the wedding invitation site (index.html).
 *
 * Paste this into the GUEST LIST sheet: Extensions → Apps Script.
 * Then Deploy → New deployment → Web app, with
 *   Execute as:      Me
 *   Who has access:  Anyone
 * and copy the Web app URL (ends in /exec) into GUEST_LIST_ENDPOINT in index.html.
 * After any later edit here: Deploy → Manage deployments → Edit → Version: New version → Deploy.
 *
 * Layout (first tab, one row per invitation):
 *   Column A   the guest names, one per line in the cell (Ctrl+Enter, or ⌘+Enter on Mac, for a new line).
 *              A line that is just a number (usually the last one) is how many blank
 *              name fields the guest may fill in, e.g.
 *                  Juan Dela Cruz
 *                  Maria Dela Cruz
 *                  2
 *   Column B   the invitation code used in the link (?code=k7x2), any case
 *
 * Only the row matching the requested code is returned, so the rest of the list stays private.
 */

const SHEET_NAME = '';  // '' = first tab; otherwise the tab's exact name
const GUEST_COLUMN = 1; // A
const CODE_COLUMN = 2;  // B

function doGet(e) {
  const code = String((e && e.parameter && e.parameter.code) || '').trim().toLowerCase();
  const result = { found: false, names: [], openSlots: 0 };

  if (code) {
    const book = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = SHEET_NAME ? book.getSheetByName(SHEET_NAME) : book.getSheets()[0];
    const rows = sheet.getDataRange().getDisplayValues();
    const row = rows.find(r => String(r[CODE_COLUMN - 1]).trim().toLowerCase() === code);

    if (row) {
      result.found = true;
      String(row[GUEST_COLUMN - 1]).split(/\r?\n/).forEach(line => {
        const value = line.trim();
        if (!value) return;
        const slots = value.match(/^\+?\s*(\d+)(\s*slots?)?$/i); // "2", "+2" or "2 slots"
        if (slots) result.openSlots += Number(slots[1]);
        else result.names.push(value);
      });
    }
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}
