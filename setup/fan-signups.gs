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
 * replied STOP. The only things it ever sends back are "ok", a ticket
 * request's status (confirmed / waiting list / already) and whether an
 * event still has space, so nobody can read the list through it.
 *
 * Free ticket pages (e.g. rollerhq.co.uk/albumshoot) post with event=<id>. Each
 * request goes on that event's own tab (EVENTS[id].tab). Only people who tick
 * "join the Roller list" are also added to (or matched with) the Fans tab,
 * with their consent, tagged with the event id.
 * Capacity: Script properties > CAP_<EVENT ID> (e.g. CAP_ALBUM_SHOOT = 120),
 * counted in tickets (a plus-one is 2). Default: the cap in EVENTS. Full = waiting list.
 */

const SHEET_NAME = 'Fans';
const HEADERS = ['Signed up', 'First name', 'Surname', 'Email', 'Phone', 'City',
  'Email consent', 'Email consent wording', 'Source', 'Page', 'Last updated',
  'Text consent', 'Text consent wording', 'Birthday', 'Texts stopped', 'Tags', 'Emails stopped',
  'Country', 'Location from'];   // Location from: "ip" = rough guess from the fan's connection, "timezone" = country only, from their device, "typed" = they wrote it
// Keep these word for word the same as WORDING in fans/index.html, so you can show what people agreed to.
// Fans agree by pressing "Join the list" next to this wording (one or the other, depending on what they gave).
const CONSENT_WORDING = "By pressing Join the list, I agree Roller can email me about new music, shows, presales and merch. I can unsubscribe any time.";
const TEXT_CONSENT_WORDING = "By pressing Join the list, I agree Roller can text me about new music, shows, presales and merch. Reply STOP to any text to stop. Standard network rates may apply.";
// Free ticket events. Add one here, and a page posting event=<id>, to run another.
const EVENTS = {
  'album-shoot': { name: 'Roller album shoot, Hideout Bar, Hackney Wick, Tue 19 Jan 2027', cap: 120, tab: 'Album shoot 19 Jan' }
};
const GUEST_HEADERS = ['Requested', 'Event', 'First name', 'Surname', 'Email', 'Phone', 'Plus one', 'Plus one email', 'Tickets',
  'Status', 'Filming OK', 'Joined list', 'Came from', 'City', 'Country'];
const FILMING_WORDING = "I know the event is being filmed for Roller's album content and I may appear in photos and video that Roller shares.";
// Opt-in wording on event pages (albumshoot/index.html WORDING): a separate, unticked box next to the ticket form.
const EVENT_CONSENT_WORDING = "Ticked on an event page: Yes, Roller can email me about new music, shows, presales and merch. I can unsubscribe any time.";
const EVENT_TEXT_CONSENT_WORDING = "Ticked on an event page: Yes, Roller can text me about new music, shows, presales and merch. Reply STOP to any text to stop. Standard network rates may apply.";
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
  Object.keys(EVENTS).forEach(guestSheet_);
}

function guestSheet_(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let g = ss.getSheetByName(EVENTS[id].tab);
  if (!g) {
    g = ss.insertSheet(EVENTS[id].tab);
    g.getRange(1, 1, 1, GUEST_HEADERS.length).setValues([GUEST_HEADERS]).setFontWeight('bold');
    g.setFrozenRows(1);
    g.getRange('A:A').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  return g;
}

function doGet(e) {
  const id = String((e && e.parameter && e.parameter.event) || '');
  if (EVENTS[id]) {
    const g = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EVENTS[id].tab);
    const left = cap_(id) - (g ? used_(g, id) : 0);
    return json_({ event: id, open: left > 0 });
  }
  return ContentService.createTextOutput('Roller fan sign-ups are running.');
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.key !== undefined) return twilioInbound_(p);  // STOP / START replies forwarded by Twilio
  if (p.website) return done_();                       // bot filled the hidden field
  if (p.event !== undefined) return ticket_(p);        // free ticket request from an event page

  const clean = (v, max) => {
    let s = String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
    if (/^[=+\-@]/.test(s)) s = "'" + s;               // stop Sheets treating it as a formula or number
    return s;
  };
  // A fan signs up with EITHER an email (consent=yes) OR a mobile number (text_consent=yes).
  let email = String(p.email || '').trim().toLowerCase().slice(0, 120);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || /^[=+\-]/.test(email)) email = '';
  const emailYes = !!email && p.consent === 'yes';
  const phone = norm_(p.phone);
  const textYes = /^\+\d{8,15}$/.test(phone) && p.text_consent === 'yes';
  if (!emailYes && !textYes) return done_();           // no contact with consent, store nothing

  const bday = /^(0?[1-9]|[12]\d|3[01])\/(0?[1-9]|1[0-2])$/.test(String(p.birthday || '').trim()) ? String(p.birthday).trim() : '';
  const row = {
    first: clean(p.first_name, 60), last: clean(p.surname, 60),
    city: clean(p.city, 60) || clean(p.geo_city, 60), country: clean(p.geo_country, 60),
    locFrom: clean(p.city, 60) ? 'typed' : (clean(p.geo_city, 60) || clean(p.geo_country, 60) ? (p.geo_from === 'timezone' ? 'timezone' : 'ip') : ''),
    phone: textYes ? "'" + phone : '',                 // stored as text so +44 isn't read as a number
    source: clean(p.source, 40), page: clean(p.page, 60)
  };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const now = new Date();
    const last = sh.getLastRow();
    const vals = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
    let i = emailYes ? vals.findIndex(r => String(r[3]).toLowerCase() === email) : -1;
    if (i < 0 && textYes) i = vals.findIndex(r => norm_(r[4]) === phone);
    if (i > -1) {
      // Already on the list: add the new contact and consent, fill blanks, keep the sign-up date, source and tags.
      const r = i + 2, prev = vals[i], keep = (n, v) => v || prev[n];
      sh.getRange(r, 2, 1, 5).setValues([[keep(1, row.first), keep(2, row.last), emailYes ? email : prev[3], textYes ? row.phone : prev[4], keep(5, row.city)]]);
      if (!prev[5] && row.city || !prev[17] && row.country) sh.getRange(r, 18, 1, 2).setValues([[keep(17, row.country), prev[5] ? prev[18] : row.locFrom]]);
      if (emailYes) sh.getRange(r, 7, 1, 2).setValues([['yes', CONSENT_WORDING]]);
      if (textYes) { sh.getRange(r, 12, 1, 2).setValues([['yes', TEXT_CONSENT_WORDING]]); sh.getRange(r, 15).setValue(''); }
      if (bday) sh.getRange(r, 14).setValue(bday);
      sh.getRange(r, 11).setValue(now);
    } else {
      sh.appendRow([now, row.first, row.last, emailYes ? email : '', row.phone, row.city,
        emailYes ? 'yes' : 'no', emailYes ? CONSENT_WORDING : '', row.source, row.page, now,
        textYes ? 'yes' : 'no', textYes ? TEXT_CONSENT_WORDING : '', bday, '', '', '',
        row.country, row.locFrom]);
    }
  } finally {
    lock.releaseLock();
  }
  return done_();
}

function cap_(id) {
  const v = Number(PropertiesService.getScriptProperties().getProperty('CAP_' + id.toUpperCase().replace(/-/g, '_')));
  return v > 0 ? v : EVENTS[id].cap;
}

function used_(g, id) {
  const last = g.getLastRow();
  if (last < 2) return 0;
  return g.getRange(2, 1, last - 1, GUEST_HEADERS.length).getValues()
    .filter(r => r[1] === id && r[9] === 'confirmed').reduce((n, r) => n + (Number(r[8]) || 1), 0);
}

function ticket_(p) {
  const id = String(p.event || '');
  if (!EVENTS[id]) return json_({ status: 'unknown-event' });
  const clean = (v, max) => {
    let s = String(v || '').replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
    if (/^[=+\-@]/.test(s)) s = "'" + s;
    return s;
  };
  let email = String(p.email || '').trim().toLowerCase().slice(0, 120);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || /^[=+\-]/.test(email)) email = '';
  let phone = norm_(p.phone);
  if (!/^\+\d{8,15}$/.test(phone)) phone = '';
  const first = clean(p.first_name, 60), last = clean(p.surname, 60);
  if ((!email && !phone) || !first || p.filming !== 'yes') return json_({ status: 'invalid' });
  const optIn = p.list_optin === 'yes';
  const plus = clean(p.plus_one, 80);
  let plusEmail = String(p.plus_one_email || '').trim().toLowerCase().slice(0, 120);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(plusEmail) || /^[=+\-]/.test(plusEmail)) plusEmail = '';
  if (plus && !plusEmail) return json_({ status: 'invalid' });   // plus ones need a name AND an email
  const tickets = plus ? 2 : 1;
  const city = clean(p.geo_city, 60), country = clean(p.geo_country, 60);
  const locFrom = city || country ? (p.geo_from === 'timezone' ? 'timezone' : 'ip') : '';

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = new Date();
    const g = guestSheet_(id);
    const gl = g.getLastRow();
    const gv = gl > 1 ? g.getRange(2, 1, gl - 1, GUEST_HEADERS.length).getValues() : [];
    const mine = gv.find(r => r[1] === id && ((email && String(r[4]).toLowerCase() === email) || (phone && norm_(r[5]) === phone)));
    let status;
    if (mine) {
      status = 'already-' + mine[9];
    } else {
      status = used_(g, id) + tickets <= cap_(id) ? 'confirmed' : 'waiting list';
      g.appendRow([now, id, first, last, email, phone ? "'" + phone : '', plus, plus ? plusEmail : '', tickets, status,
        'yes: ' + FILMING_WORDING, optIn ? 'yes' : 'no', clean(p.source, 40), city, country]);
    }

    // Only people who ticked "join the Roller list" go into the Fans tab (one row per person), tagged with the event.
    if (!optIn) return json_({ status: status });
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const last2 = sh.getLastRow();
    const vals = last2 > 1 ? sh.getRange(2, 1, last2 - 1, HEADERS.length).getValues() : [];
    let i = email ? vals.findIndex(r => String(r[3]).toLowerCase() === email) : -1;
    if (i < 0 && phone) i = vals.findIndex(r => norm_(r[4]) === phone);
    const emailYes = optIn && !!email, textYes = optIn && !!phone;
    if (i > -1) {
      const r = i + 2, prev = vals[i], keep = (n, v) => prev[n] || v;
      sh.getRange(r, 2, 1, 5).setValues([[keep(1, first), keep(2, last), keep(3, email), keep(4, phone ? "'" + phone : ''), keep(5, city)]]);
      if (!prev[17] && country) sh.getRange(r, 18, 1, 2).setValues([[country, prev[18] || locFrom]]);
      if (emailYes) sh.getRange(r, 7, 1, 2).setValues([['yes', EVENT_CONSENT_WORDING]]);
      if (textYes) { sh.getRange(r, 12, 1, 2).setValues([['yes', EVENT_TEXT_CONSENT_WORDING]]); sh.getRange(r, 15).setValue(''); }
      const tags = String(prev[15] || '').split(',').map(t => t.trim()).filter(String);
      if (tags.indexOf(id) < 0) sh.getRange(r, 16).setValue(tags.concat(id).join(', '));
      sh.getRange(r, 11).setValue(now);
    } else {
      sh.appendRow([now, first, last, email, phone ? "'" + phone : '', city,
        emailYes ? 'yes' : 'no', emailYes ? EVENT_CONSENT_WORDING : '', id, clean(p.page, 60), now,
        textYes ? 'yes' : 'no', textYes ? EVENT_TEXT_CONSENT_WORDING : '', '', '', id, '',
        country, locFrom]);
    }
    return json_({ status: status });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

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
