/**
 * Roller fan sign-ups: Google Apps Script that receives the form on
 * rollerhq.co.uk/fans and saves each sign-up into a Google Sheet.
 *
 * Setup steps are in setup/FAN-SIGNUPS.md. Paste this whole file into
 * Extensions > Apps Script in the Google Sheet, run setup() once, then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 * When you change this file, use Manage deployments > Edit > New version so
 * the URL stays the same.
 *
 * Nothing secret lives in this file. The web app can only ADD or UPDATE
 * sign-up rows, and mark a fan's texts as stopped when Twilio tells it they
 * replied STOP. It never sends anything back, so nobody can read the list
 * through it.
 */

const SHEET_NAME = 'Fans';
const HEADERS = ['Signed up', 'First name', 'Surname', 'Email', 'Phone', 'City',
  'Consent', 'Consent wording', 'Source', 'Page', 'Last updated',
  'Text consent', 'Text consent wording', 'Birthday', 'Texts stopped', 'Tags', 'Emails stopped'];
// Keep these word for word the same as the tick boxes on the page, so you can show what people agreed to.
const CONSENT_WORDING = "Yes, Roller can email me about new music, shows and merch. I can unsubscribe any time.";
const TEXT_CONSENT_WORDING = "Text me too. Roller can text me about new music, shows and presales. I can reply STOP to any text to stop.";
const STOP_WORDS = ['STOP', 'STOPALL', 'UNSUBSCRIBE', 'CANCEL', 'END', 'QUIT', 'REVOKE', 'OPTOUT'];
const START_WORDS = ['START', 'YES', 'UNSTOP'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone('Europe/London');
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange('K:K').setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange('O:O').setNumberFormat('dd/mm/yyyy hh:mm');
  sh.getRange('N:N').setNumberFormat('@');   // birthday stays as typed text, e.g. 14/03
  sh.getRange('Q:Q').setNumberFormat('dd/mm/yyyy hh:mm');
}

function doGet() {
  return ContentService.createTextOutput('Roller fan sign-ups are running.');
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== undefined) return twilioInbound_(p);  // STOP / START replies forwarded by Twilio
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

  const textYes = p.text_consent === 'yes' && !!String(p.phone || '').trim();
  const bday = /^(0?[1-9]|[12]\d|3[01])\/(0?[1-9]|1[0-2])$/.test(String(p.birthday || '').trim()) ? String(p.birthday).trim() : '';
  const row = {
    first: clean(p.first_name, 60), last: clean(p.surname, 60),
    phone: textYes ? clean(p.phone, 20) : '',          // we only keep a number if they asked for texts
    city: clean(p.city, 60),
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
      // Already on the list: refresh their details, keep the original sign-up date, source and tags.
      const r = i + 2;
      const prev = sh.getRange(r, 1, 1, HEADERS.length).getValues()[0];
      const hadText = String(prev[11]).toLowerCase() === 'yes';
      sh.getRange(r, 2, 1, 6).setValues([[row.first, row.last, email, textYes ? row.phone : (hadText ? prev[4] : ''), row.city, 'yes']]);
      sh.getRange(r, 8).setValue(CONSENT_WORDING);
      sh.getRange(r, 11).setValue(now);
      if (textYes) sh.getRange(r, 12, 1, 2).setValues([['yes', TEXT_CONSENT_WORDING]]);
      if (bday) sh.getRange(r, 14).setValue(bday);
    } else {
      sh.appendRow([now, row.first, row.last, email, row.phone, row.city, 'yes',
        CONSENT_WORDING, row.source, row.page, now,
        textYes ? 'yes' : 'no', textYes ? TEXT_CONSENT_WORDING : '', bday, '', '', '']);
    }
  } finally {
    lock.releaseLock();
  }
  return done_();
}

/**
 * Twilio "A message comes in" webhook. Set it in Twilio to this web app's URL
 * plus ?key=<TWILIO_WEBHOOK_KEY>. Twilio already blocks texts to anyone who
 * replies STOP; this keeps the Sheet and the dashboard in step with it.
 */
function twilioInbound_(p) {
  const want = PropertiesService.getScriptProperties().getProperty('TWILIO_WEBHOOK_KEY');
  if (!want || p.key !== want) return twiml_();
  const word = String(p.Body || '').trim().toUpperCase();
  const type = String(p.OptOutType || '').toUpperCase();   // set when Advanced Opt-Out is on
  const isStop = type === 'STOP' || STOP_WORDS.indexOf(word) > -1;
  const isStart = type === 'START' || START_WORDS.indexOf(word) > -1;
  if (!isStop && !isStart) return twiml_();
  const from = norm_(p.From);
  if (!from) return twiml_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const last = sh.getLastRow();
    if (last < 2) return twiml_();
    const vals = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
    vals.forEach((r, i) => {
      if (norm_(r[4]) !== from) return;
      if (isStop) sh.getRange(i + 2, 15).setValue(new Date());
      else if (String(r[11]).toLowerCase() === 'yes') sh.getRange(i + 2, 15).setValue('');  // they texted START: texts back on
    });
  } finally {
    lock.releaseLock();
  }
  return twiml_();
}

function norm_(raw) {
  let s = String(raw || '').replace(/[^\d+]/g, '');
  if (s.indexOf('00') === 0) s = '+' + s.slice(2);
  if (/^07\d{9}$/.test(s)) s = '+44' + s.slice(1);
  if (/^447\d{9}$/.test(s)) s = '+' + s;
  return s;
}

function twiml_() {
  return ContentService.createTextOutput('<?xml version="1.0" encoding="UTF-8"?><Response></Response>')
    .setMimeType(ContentService.MimeType.XML);
}

function done_() {
  return ContentService.createTextOutput('ok');
}
