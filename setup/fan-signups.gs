/**
 * Roller fan sign-ups: Google Apps Script that receives the form on
 * rollerhq.co.uk/fans and saves each sign-up into a Google Sheet.
 *
 * Setup steps are in setup/FAN-SIGNUPS.md. Paste this whole file into
 * Extensions > Apps Script in the Google Sheet, run setup() once, then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *
 * Nothing secret lives in this file. The web app can only ADD or UPDATE
 * sign-up rows. It never sends anything back, so nobody can read the list
 * through it.
 */

const SHEET_NAME = 'Fans';
const HEADERS = ['Signed up', 'First name', 'Surname', 'Email', 'Phone', 'City',
  'Consent', 'Consent wording', 'Source', 'Page', 'Last updated'];
// Keep this word for word the same as the tick box on the page, so you can show what people agreed to.
const CONSENT_WORDING = "Yes, Roller can email me about new music, shows and merch, and text me if I've added my number. I can unsubscribe any time.";

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Europe/London');
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange('K:K').setNumberFormat('dd/mm/yyyy hh:mm');
}

function doGet() {
  return ContentService.createTextOutput('Roller fan sign-ups are running.');
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return done_();                       // bot filled the hidden field

  const clean = (v, max) => {
    let s = String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
    if (/^[=+\-@]/.test(s)) s = "'" + s;               // stop Sheets treating it as a formula or number
    return s;
  };
  const email = String(p.email || '').trim().toLowerCase().slice(0, 120);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return done_();
  if (/^[=+\-]/.test(email)) return done_();           // never write anything Sheets would run as a formula
  if (p.consent !== 'yes') return done_();             // no consent, store nothing

  const row = {
    first: clean(p.first_name, 60), last: clean(p.surname, 60),
    phone: clean(p.phone, 20), city: clean(p.city, 60),
    source: clean(p.source, 40), page: clean(p.page, 60)
  };
  if (!row.first || !row.last || !row.city) return done_();

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const now = new Date();
    const last = sh.getLastRow();
    const emails = last > 1 ? sh.getRange(2, 4, last - 1, 1).getValues().map(r => String(r[0]).toLowerCase()) : [];
    const i = emails.indexOf(email);
    if (i > -1) {
      // Already on the list: refresh their details, keep the original sign-up date and source.
      const r = i + 2;
      sh.getRange(r, 2, 1, 6).setValues([[row.first, row.last, email, row.phone, row.city, 'yes']]);
      sh.getRange(r, 8).setValue(CONSENT_WORDING);
      sh.getRange(r, 11).setValue(now);
    } else {
      sh.appendRow([now, row.first, row.last, email, row.phone, row.city, 'yes',
        CONSENT_WORDING, row.source, row.page, now]);
    }
  } finally {
    lock.releaseLock();
  }
  return done_();
}

function done_() {
  return ContentService.createTextOutput('ok');
}
