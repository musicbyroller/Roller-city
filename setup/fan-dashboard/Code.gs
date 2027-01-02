/**
 * Roller Fan HQ: the private fan dashboard.
 *
 * A Google Apps Script web app that reads the "Roller fan list" Google Sheet
 * (the one rollerhq.co.uk/fans writes to). Only the Google accounts listed in
 * the ALLOWED_EMAILS script property can open it. Setup: setup/fan-dashboard/SETUP.md
 *
 * Deploy as: Web app, Execute as "User accessing the web app",
 * Who has access "Anyone with Google account". The allow-list below is what
 * keeps everyone else out, and the Sheet must be shared with each of you too.
 *
 * Texting (Twilio) is OFF until TEXTING_ENABLED is set to yes and the Twilio
 * script properties are filled in. Even then, nothing is sent without the
 * two-step confirm in the dashboard, and only to fans who ticked the text box.
 *
 * Newsletters (Brevo) are OFF until EMAIL_ENABLED is set to yes and the
 * Brevo script properties are filled in. Same two-step confirm, and only to
 * fans who ticked the email box and haven't unsubscribed.
 *
 * Nothing secret lives in this file. Keys go in Project Settings > Script properties.
 */

const FANS_TAB = 'Fans';
const SEGMENTS_TAB = 'Audiences';
const TEXTS_TAB = 'Texts sent';
const TEXT_LOG_TAB = 'Text log';
const CODES_TAB = 'Presale codes';
const DNC_TAB = 'Do not contact';
const DRAFTS_TAB = 'Email drafts';
const EMAILS_TAB = 'Emails sent';
const MERCH_TAB = 'Merch orders';
const TICKETS_TAB = 'Ticket sales';
const STREAM_TAB = 'Streaming';

const TAB_HEADERS = {
  [SEGMENTS_TAB]: ['Id', 'Name', 'Filters', 'Pinned', 'Created by', 'Created', 'Updated', 'Binned'],
  [TEXTS_TAB]: ['Sent', 'Sent by', 'Audience', 'Message', 'Recipients', 'Delivered to Twilio', 'Failed', 'Skipped (stopped)', 'Est. cost £'],
  [TEXT_LOG_TAB]: ['Sent', 'Batch', 'Fan', 'Phone', 'Status', 'Twilio id', 'Error'],
  [CODES_TAB]: ['Fan', 'Code', 'For', 'Created', 'Created by'],
  [DNC_TAB]: ['Email', 'Phone', 'Added', 'Reason'],
  [DRAFTS_TAB]: ['Id', 'Name', 'Subject', 'Preview text', 'Blocks', 'Updated by', 'Updated'],
  [EMAILS_TAB]: ['Sent', 'Sent by', 'Audience', 'Subject', 'Recipients', 'Brevo campaign id', 'Brevo list id'],
  [MERCH_TAB]: ['Order', 'Date', 'Email', 'Phone', 'Name', 'Items', 'Total £', 'Status', 'From', 'Imported'],
  [STREAM_TAB]: ['Date', 'Platform', 'Metric', 'Value', 'Added by'],
  [TICKETS_TAB]: ['Order', 'Event', 'Show date', 'Venue', 'Bought', 'Email', 'Phone', 'Name', 'Tickets', 'Total £', 'Status', 'Checked in', 'From', 'Imported']
};

/* ---------- Access ---------- */

function props_() { return PropertiesService.getScriptProperties(); }

function currentUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const allowed = String(props_().getProperty('ALLOWED_EMAILS') || '')
    .toLowerCase().split(/[\s,;]+/).filter(Boolean);
  if (!email || allowed.indexOf(email) === -1) {
    throw new Error('Not allowed. Ask the Roller account to add your Google email to ALLOWED_EMAILS.');
  }
  return email;
}

function ss_() {
  const id = props_().getProperty('SHEET_ID') || (typeof DEFAULT_SHEET_ID !== 'undefined' ? DEFAULT_SHEET_ID : '');
  if (!id) throw new Error('SHEET_ID script property is missing. See SETUP.md.');
  return SpreadsheetApp.openById(id);
}

function doGet() {
  let email = '';
  try { email = currentUser_(); } catch (e) {
    return HtmlService.createHtmlOutput(
      '<body style="font:16px sans-serif;background:#0b0304;color:#f4e6e2;padding:40px">' +
      '<h1>Roller Fan HQ</h1><p>This page is private. You are signed in as <b>' +
      escapeHtml_(Session.getActiveUser().getEmail() || 'an unknown account') +
      '</b>, which is not on the list.</p></body>').setTitle('Roller Fan HQ');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Roller Fan HQ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Run once from the editor: makes the extra tabs the dashboard uses. */
function setup() {
  // First run: whoever runs setup (the account that owns this project) is allowed in. Add the other band member's
  // Google email to ALLOWED_EMAILS in Project Settings > Script properties, separated by commas.
  const p = props_();
  if (!p.getProperty('ALLOWED_EMAILS')) {
    const me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
    if (me) p.setProperty('ALLOWED_EMAILS', me);
  }
  if (!p.getProperty('SHEET_ID') && typeof DEFAULT_SHEET_ID !== 'undefined') p.setProperty('SHEET_ID', DEFAULT_SHEET_ID);
  const ss = ss_();
  Object.keys(TAB_HEADERS).forEach(name => tab_(ss, name));
  const fans = ss.getSheetByName(FANS_TAB);
  if (!fans) throw new Error('No "Fans" tab. Run setup() in the sign-up script first.');
  headerIndex_(fans, 'Tags', true);
  headerIndex_(fans, 'Emails stopped', true);
  // Daily Shopify sync, only once the store is connected (see SETUP.md step 7)
  if (props_().getProperty('SHOPIFY_STORE')) {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'shopifyDailySync').forEach(t => ScriptApp.deleteTrigger(t));
    ScriptApp.newTrigger('shopifyDailySync').timeBased().everyDays(1).atHour(6).create();
  }
  // Daily streaming pull (YouTube + Deezer), only once a channel or artist id is set (see SETUP.md)
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'streamingDailySync').forEach(t => ScriptApp.deleteTrigger(t));
  if (p.getProperty('YOUTUBE_CHANNEL') || p.getProperty('DEEZER_ARTIST_ID')) {
    ScriptApp.newTrigger('streamingDailySync').timeBased().everyDays(1).atHour(7).create();
    syncStreaming_();
  }
}

function tab_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TAB_HEADERS[name].length).setValues([TAB_HEADERS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Column number (1-based) of a header in row 1; adds it at the end if create is true. */
function headerIndex_(sh, name, create) {
  const width = Math.max(sh.getLastColumn(), 1);
  const heads = sh.getRange(1, 1, 1, width).getValues()[0].map(String);
  const i = heads.indexOf(name);
  if (i > -1) return i + 1;
  if (!create) return 0;
  sh.getRange(1, width + 1).setValue(name).setFontWeight('bold');
  return width + 1;
}

/* ---------- Reading ---------- */

function readTab_(sh) {
  const last = sh.getLastRow(), width = sh.getLastColumn();
  if (last < 2 || width < 1) return [];
  const vals = sh.getRange(1, 1, last, width).getValues();
  const heads = vals.shift().map(String);
  return vals.map((r, i) => {
    const o = { _row: i + 2 };
    heads.forEach((h, j) => { o[h] = r[j]; });
    return o;
  });
}

const iso_ = v => (v instanceof Date && !isNaN(v)) ? v.toISOString() : (v ? String(v) : '');

/** Emails and phone numbers in the "Do not contact" tab. */
function blocked_(ss) {
  const sh = ss.getSheetByName(DNC_TAB);
  const out = {};
  if (!sh) return out;
  readTab_(sh).forEach(r => {
    const e = String(r['Email'] || '').trim().toLowerCase(); if (e) out[e] = true;
    const ph = normPhone_(r['Phone']); if (ph) out[ph] = true;
  });
  return out;
}

/** Any phone format to +44... style, without the UK-mobile check. */
function normPhone_(raw) {
  let s = String(raw || '').replace(/[^\d+]/g, '');
  if (s.indexOf('00') === 0) s = '+' + s.slice(2);
  if (/^07\d{9}$/.test(s)) s = '+44' + s.slice(1);
  if (/^447\d{9}$/.test(s)) s = '+' + s;
  return s;
}

/** A fan is known by their email, or by their phone if they joined by text only. */
function fanId_(email, phone) { return email ? email : (phone ? 'tel:' + phone : ''); }

function fans_(ss) {
  const sh = ss.getSheetByName(FANS_TAB);
  const blocked = blocked_(ss);
  const codes = {};
  const csh = ss.getSheetByName(CODES_TAB);
  if (csh) readTab_(csh).forEach(r => {
    const e = String(r['Fan']).toLowerCase();
    (codes[e] = codes[e] || []).push({ code: String(r['Code']), label: String(r['For'] || '') });
  });
  const merch = merchIndex_(ss);
  const tix = ticketIndex_(ss);
  return readTab_(sh).map(r => {
    const email = String(r['Email'] || '').trim().toLowerCase();
    const phone = normPhone_(r['Phone']);
    const id = fanId_(email, phone);
    return {
      id: id,
      _row: r._row,
      email: email,
      first: String(r['First name'] || ''),
      last: String(r['Surname'] || ''),
      phone: phone,
      city: String(r['City'] || '').trim(),
      country: String(r['Country'] || '').trim(),
      consent: !!email && String(r['Email consent'] || r['Consent'] || '').toLowerCase() === 'yes',
      textConsent: String(r['Text consent'] || '').toLowerCase() === 'yes',
      textsStopped: iso_(r['Texts stopped']),
      emailsStopped: iso_(r['Emails stopped']),
      birthday: String(r['Birthday'] || ''),
      source: String(r['Source'] || '').trim().toLowerCase(),
      signedUp: iso_(r['Signed up']),
      updated: iso_(r['Last updated']),
      tags: String(r['Tags'] || '').split(',').map(s => s.trim().toLowerCase()).filter(Boolean),
      codes: codes[id] || [],
      merch: merchFor_(merch, email, phone),
      live: liveFor_(tix, email, phone)
    };
  }).filter(f => f.id && !blocked[f.email] && !blocked[f.phone]);
}

/* ---------- Event guests (free-ticket pages like /albumshoot) ----------
   Each event has its own tab, written by the sign-up script. People who ticked "join the list" are already in Fans.
   Everyone else is shown as a guest: never marked as consenting, so Fan HQ can't email or text them.
   Plus-ones are left out: they never filled in the form themselves. */
// Tag shown in Fan HQ for everyone who asked for tickets to an event (key = the Event column).
const EVENT_TAGS = { 'album-shoot': 'Music video 1' };
const eventTag_ = ev => EVENT_TAGS[ev] || ev;
const PLUS_ONE_TAG = 'Plus one';
const eventTagsFor_ = e => e.plusOne ? [eventTag_(e.event), PLUS_ONE_TAG] : [eventTag_(e.event)];
function eventTabs_(ss) {
  return ss.getSheets().filter(sh => {
    if (sh.getLastRow() < 1 || sh.getLastColumn() < 3) return false;
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    return h.indexOf('Event') > -1 && h.indexOf('Joined list') > -1 && h.indexOf('Requested') > -1;
  });
}
function guests_(ss, fansList) {
  const blocked = blocked_(ss), known = {}, guests = {}, fanEvents = {};
  fansList.forEach(f => { if (f.email) known[f.email] = f.id; if (f.phone) known[f.phone] = f.id; });
  eventTabs_(ss).forEach(sh => readTab_(sh).forEach(r => {
    const email = String(r['Email'] || '').trim().toLowerCase(), phone = normPhone_(r['Phone']);
    if ((!email && !phone) || blocked[email] || blocked[phone]) return;
    const ev = { event: String(r['Event'] || sh.getName()), tab: sh.getName(), requested: iso_(r['Requested']), status: String(r['Status'] || ''),
      tickets: Number(r['Tickets']) || 1, plusOne: !!String(r['Plus one'] || '').trim(), joinedList: String(r['Joined list'] || '').toLowerCase() === 'yes' };
    const fid = known[email] || known[phone];
    if (fid) { (fanEvents[fid] = fanEvents[fid] || []).push(ev); return; }
    const id = 'guest:' + (email || phone);
    const g = guests[id] = guests[id] || { id: id, guest: true, email: email, phone: phone, first: String(r['First name'] || ''), last: String(r['Surname'] || ''),
      city: String(r['City'] || '').trim(), country: String(r['Country'] || '').trim(), source: String(r['Came from'] || '').trim().toLowerCase(),
      signedUp: ev.requested, consent: false, textConsent: false, tags: [], codes: [], events: [] };
    g.events.push(ev);
    eventTagsFor_(ev).forEach(t => { if (g.tags.indexOf(t) < 0) g.tags.push(t); });
  }));
  return { guests: Object.values(guests), fanEvents: fanEvents };
}

/** Everything the dashboard shows, in one call. */
function getData() {
  const me = currentUser_();
  const ss = ss_();
  const p = props_();
  const fansList = fans_(ss);
  const gx = guests_(ss, fansList);
  fansList.forEach(f => { f.events = gx.fanEvents[f.id] || []; f.events.forEach(e => eventTagsFor_(e).forEach(t => { f.tags = f.tags || []; if (f.tags.indexOf(t) < 0) f.tags.push(t); })); });
  const allSegs = readTab_(tab_(ss, SEGMENTS_TAB)).map(r => ({
    id: String(r['Id']), name: String(r['Name']),
    filters: safeJson_(r['Filters'], []), pinned: r['Pinned'] === true || String(r['Pinned']).toLowerCase() === 'true',
    createdBy: String(r['Created by']), updated: iso_(r['Updated']), binned: r['Binned'] ? iso_(r['Binned']) : ''
  }));
  const segs = allSegs.filter(s => !s.binned), binnedSegs = allSegs.filter(s => s.binned);
  const texts = readTab_(tab_(ss, TEXTS_TAB)).slice(-50).reverse().map(r => ({
    sent: iso_(r['Sent']), by: String(r['Sent by']), audience: String(r['Audience']),
    message: String(r['Message']), recipients: Number(r['Recipients']) || 0,
    ok: Number(r['Delivered to Twilio']) || 0, failed: Number(r['Failed']) || 0,
    stopped: Number(r['Skipped (stopped)']) || 0, cost: Number(r['Est. cost £']) || 0
  }));
  try { syncEmailUnsubs_(ss, false); } catch (e) { /* Brevo not set up or unreachable: show the Sheet as it is */ }
  const drafts = readTab_(tab_(ss, DRAFTS_TAB)).map(r => ({
    id: String(r['Id']), name: String(r['Name']), subject: String(r['Subject']), preheader: String(r['Preview text']),
    blocks: safeJson_(r['Blocks'], []), updatedBy: String(r['Updated by']), updated: iso_(r['Updated'])
  }));
  const emails = readTab_(tab_(ss, EMAILS_TAB)).slice(-50).reverse().map(r => ({
    sent: iso_(r['Sent']), by: String(r['Sent by']), audience: String(r['Audience']), subject: String(r['Subject']),
    recipients: Number(r['Recipients']) || 0, campaign: String(r['Brevo campaign id'])
  }));
  return {
    me: me,
    drafts: drafts,
    emails: emails,
    emailing: emailStatus_(ss),
    fans: fansList,
    orders: ordersFor_(ss, fansList),
    tickets: ticketsFor_(ss, fansList),
    segments: segs,
    binnedSegments: binnedSegs,
    texts: texts,
    texting: textingStatus_(),
    merch: merchStatus_(ss),
    pricePerText: Number(p.getProperty('PRICE_PER_TEXT_GBP')) || 0.045,
    guests: gx.guests,
    eventTags: Object.values(EVENT_TAGS).concat(PLUS_ONE_TAG),
    streaming: streamingRows_(ss),
    streamingAuto: streamingAuto_(),
    sheetUrl: ss.getUrl()
  };
}

function safeJson_(s, dflt) { try { return JSON.parse(s); } catch (e) { return dflt; } }

/* ---------- Audiences, tags, codes ---------- */

function saveSegment(seg) {
  const me = currentUser_();
  const name = String(seg && seg.name || '').trim().slice(0, 80);
  if (!name) throw new Error('Give the audience a name.');
  const filters = JSON.stringify(Array.isArray(seg.filters) ? seg.filters : []).slice(0, 5000);
  const sh = tab_(ss_(), SEGMENTS_TAB);
  const rows = readTab_(sh);
  const now = new Date();
  const found = seg.id && rows.find(r => String(r['Id']) === String(seg.id));
  if (found) {
    sh.getRange(found._row, 2, 1, 3).setValues([[name, filters, !!seg.pinned]]);
    sh.getRange(found._row, 7).setValue(now);
    return String(seg.id);
  }
  const id = Utilities.getUuid().slice(0, 8);
  sh.appendRow([id, cleanCell_(name), filters, !!seg.pinned, me, now, now]);
  return id;
}

/** Bin an audience: it leaves the Audiences list but can be restored. Fans are never touched. */
function binSegment(id) { return setBinned_(id, new Date()); }
function restoreSegment(id) { return setBinned_(id, ''); }
function setBinned_(id, value) {
  currentUser_();
  const sh = tab_(ss_(), SEGMENTS_TAB);
  const col = headerIndex_(sh, 'Binned', true);
  const row = readTab_(sh).find(r => String(r['Id']) === String(id));
  if (!row) throw new Error('That audience no longer exists.');
  sh.getRange(row._row, col).setValue(value);
  return true;
}

/** Delete an audience for good (only the saved filters, never the fans in it). */
function deleteSegment(id) {
  currentUser_();
  const sh = tab_(ss_(), SEGMENTS_TAB);
  const row = readTab_(sh).find(r => String(r['Id']) === String(id));
  if (row) sh.deleteRow(row._row);
  return true;
}

/**
 * Delete a fan or event guest everywhere Fan HQ keeps them: Fans, Presale codes, Merch orders, Ticket sales and event guest tabs.
 * With block, their email/phone goes on "Do not contact" so they aren't added back by an import. Send logs (Texts sent, Text log,
 * Emails sent) are kept as the record of what was sent.
 */
function deleteFan(id, block) {
  const me = currentUser_();
  const ss = ss_();
  id = String(id || '');
  let email = '', phone = '';
  if (id.indexOf('guest:') === 0) { const k = id.slice(6); if (k.charAt(0) === '+') phone = k; else email = k; }
  else { const f = fans_(ss).find(x => x.id === id); if (!f) throw new Error('That fan is no longer in the list.'); email = f.email; phone = f.phone; }
  if (!email && !phone) throw new Error('Nothing to match that fan by.');
  const isMe = (e, p) => (email && String(e || '').trim().toLowerCase() === email) || (phone && normPhone_(p) === phone);
  const removed = {};
  const sweep = (sh, test) => {
    if (!sh) return;
    const rows = readTab_(sh).filter(test).map(r => r._row).sort((a, b) => b - a);
    rows.forEach(r => sh.deleteRow(r));
    if (rows.length) removed[sh.getName()] = rows.length;
  };
  sweep(ss.getSheetByName(FANS_TAB), r => isMe(r['Email'], r['Phone']));
  sweep(ss.getSheetByName(CODES_TAB), r => String(r['Fan']).toLowerCase() === String(id).toLowerCase() || isMe(r['Fan'], r['Fan']));
  sweep(ss.getSheetByName(MERCH_TAB), r => isMe(r['Email'], r['Phone']));
  sweep(ss.getSheetByName(TICKETS_TAB), r => isMe(r['Email'], r['Phone']));
  eventTabs_(ss).forEach(sh => sweep(sh, r => isMe(r['Email'], r['Phone'])));
  if (block) tab_(ss, DNC_TAB).appendRow([email, phone ? "'" + phone : '', new Date(), 'Deleted in Fan HQ by ' + me]);
  return { removed: removed, blocked: !!block };
}

function setTags(id, tags) {
  currentUser_();
  const ss = ss_(), sh = ss.getSheetByName(FANS_TAB);
  const col = headerIndex_(sh, 'Tags', true);
  const row = fans_(ss).find(f => f.id === String(id));
  if (!row) throw new Error('Fan not found.');
  const clean = (tags || []).map(t => String(t).toLowerCase().replace(/[^a-z0-9 _-]/g, '').trim()).filter(Boolean).slice(0, 12);
  sh.getRange(row._row, col).setValue(clean.join(', '));
  return clean;
}

/** One unique presale code per fan, e.g. ROLLER-7KQ2MX. Fans who already have a code with this label keep it. */
function makeCodes(ids, label) {
  const me = currentUser_();
  label = String(label || '').trim().slice(0, 40) || 'Presale';
  const ss = ss_(), sh = tab_(ss, CODES_TAB);
  const known = {};
  fans_(ss).forEach(f => { known[f.id] = true; });
  const existing = {}, used = {};
  readTab_(sh).forEach(r => { used[String(r['Code'])] = true; if (String(r['For']) === label) existing[String(r['Fan']).toLowerCase()] = true; });
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const now = new Date(), rows = [];
  (ids || []).map(e => String(e).toLowerCase()).filter(e => known[e] && !existing[e]).forEach(e => {
    let code;
    do { code = 'ROLLER-' + Array.from({ length: 6 }, () => alphabet[Math.floor(Math.random() * alphabet.length)]).join(''); } while (used[code]);
    used[code] = true;
    rows.push([e, code, cleanCell_(label), now, me]);
  });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
  return { made: rows.length, label: label };
}

/* ---------- Streaming numbers (band totals copied from each platform's artist dashboard; no fan data) ---------- */
function streamingRows_(ss) {
  return readTab_(tab_(ss, STREAM_TAB)).map(r => ({
    date: iso_(r['Date']), platform: String(r['Platform']), metric: String(r['Metric']), value: Number(r['Value']) || 0, by: String(r['Added by'])
  })).filter(r => r.platform && r.metric && r.date);
}

/* Automatic daily pull. Free sources only: YouTube (Apps Script's built-in YouTube service, signed in as the band account)
   and Deezer's public artist page. Spotify stopped giving out follower numbers in Feb 2026, and Apple, Amazon and TIDAL have no public numbers. */
function streamingAuto_() {
  const p = props_();
  return { youtube: !!p.getProperty('YOUTUBE_CHANNEL'), deezer: !!p.getProperty('DEEZER_ARTIST_ID'),
    last: String(p.getProperty('STREAMING_LAST_SYNC') || ''), error: String(p.getProperty('STREAMING_LAST_ERROR') || '') };
}

function streamingDailySync() {
  try { syncStreaming_(); } catch (e) { /* saved in STREAMING_LAST_ERROR and shown on Home */ }
}

function syncStreamingNow() {
  currentUser_();
  return syncStreaming_();
}

function syncStreaming_() {
  const p = props_(), rows = [], errs = [], now = new Date(), who = 'auto';
  const yt = String(p.getProperty('YOUTUBE_CHANNEL') || '').trim();
  if (yt) {
    try {
      if (typeof YouTube === 'undefined') throw new Error('Turn on the YouTube Data API service in the Apps Script editor (Services, +).');
      const opt = /^UC[\w-]{20,}$/.test(yt) ? { id: yt } : { forHandle: yt.charAt(0) === '@' ? yt : '@' + yt };
      const res = YouTube.Channels.list('statistics', opt);
      const st = res && res.items && res.items[0] && res.items[0].statistics;
      if (!st) throw new Error('YouTube channel "' + yt + '" not found.');
      if (!st.hiddenSubscriberCount) rows.push([now, 'YouTube', 'Subscribers', Number(st.subscriberCount) || 0, who]);
      rows.push([now, 'YouTube', 'Views (all time)', Number(st.viewCount) || 0, who]);
    } catch (e) { errs.push('YouTube: ' + e.message); }
  }
  const dz = String(p.getProperty('DEEZER_ARTIST_ID') || '').trim();
  if (dz) {
    try {
      if (!/^\d+$/.test(dz)) throw new Error('DEEZER_ARTIST_ID should be the number from the Deezer artist link.');
      const r = UrlFetchApp.fetch('https://api.deezer.com/artist/' + dz, { muteHttpExceptions: true });
      const j = JSON.parse(r.getContentText() || '{}');
      if (j.error || typeof j.nb_fan !== 'number') throw new Error('Deezer artist ' + dz + ' not found.');
      rows.push([now, 'Deezer', 'Fans', j.nb_fan, who]);
    } catch (e) { errs.push('Deezer: ' + e.message); }
  }
  if (rows.length) { const sh = tab_(ss_(), STREAM_TAB); sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows); }
  p.setProperty('STREAMING_LAST_SYNC', now.toISOString());
  p.setProperty('STREAMING_LAST_ERROR', errs.join(' · '));
  if (errs.length && !rows.length) throw new Error(errs.join(' · '));
  return { added: rows.length, errors: errs };
}

function saveStreaming(entries) {
  const me = currentUser_();
  if (!Array.isArray(entries) || !entries.length) throw new Error('Type at least one number.');
  if (entries.length > 80) throw new Error('Too many numbers at once.');
  const now = new Date();
  const rows = entries.map(e => {
    const v = Number(e && e.value);
    if (!isFinite(v) || v < 0) throw new Error('Numbers only, please.');
    return [now, cleanCell_(String(e.platform || '').slice(0, 40)), cleanCell_(String(e.metric || '').slice(0, 60)), Math.round(v), me];
  }).filter(r => r[1] && r[2]);
  const sh = tab_(ss_(), STREAM_TAB);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
  return rows.length;
}

function cleanCell_(s) { s = String(s); return /^[=+\-@]/.test(s) ? "'" + s : s; }

/* ---------- Texting (Twilio) ---------- */

function textingStatus_() {
  const p = props_();
  const hasCreds = !!(p.getProperty('TWILIO_ACCOUNT_SID') && (p.getProperty('TWILIO_AUTH_TOKEN') || (p.getProperty('TWILIO_API_KEY') && p.getProperty('TWILIO_API_SECRET'))));
  const hasSender = !!(p.getProperty('TWILIO_FROM') || p.getProperty('TWILIO_MESSAGING_SERVICE_SID'));
  return {
    enabled: String(p.getProperty('TEXTING_ENABLED') || '').toLowerCase() === 'yes',
    hasCreds: hasCreds, hasSender: hasSender,
    testNumbers: testNumbers_().length,
    allowInternational: String(p.getProperty('ALLOW_INTERNATIONAL') || '').toLowerCase() === 'yes'
  };
}

function testNumbers_() {
  return String(props_().getProperty('TEST_NUMBERS') || '').split(/[\s,;]+/).map(ukE164_).filter(Boolean);
}

/** UK-first phone clean-up to +44 format. Returns '' if it doesn't look like a mobile we can text. */
function ukE164_(raw) {
  let s = String(raw || '').replace(/[^\d+]/g, '');
  if (!s) return '';
  if (s.indexOf('00') === 0) s = '+' + s.slice(2);
  if (s.indexOf('+') !== 0) {
    if (/^07\d{9}$/.test(s)) s = '+44' + s.slice(1);
    else if (/^447\d{9}$/.test(s)) s = '+' + s;
    else return '';
  }
  if (/^\+447\d{9}$/.test(s)) return s;
  if (/^\+\d{8,15}$/.test(s) && String(props_().getProperty('ALLOW_INTERNATIONAL') || '').toLowerCase() === 'yes') return s;
  return '';
}

/** The same rules as the dashboard preview: say who it's from and how to stop. */
function compliantBody_(body) {
  let b = String(body || '').trim();
  if (!/roller/i.test(b)) b = 'Roller: ' + b;
  if (!/\bSTOP\b/.test(b)) b += '\nReply STOP to opt out';
  return b;
}

function personalise_(body, fan, label) {
  let out = body.replace(/\{first_name\}/g, (fan.first || '').split(' ')[0] || 'you');
  if (/\{code\}/.test(out)) {
    const c = (fan.codes || []).filter(x => !label || x.label === label).pop();
    if (!c) return null;
    out = out.replace(/\{code\}/g, c.code);
  }
  return out;
}

function eligible_(f) {
  return f.textConsent && !f.textsStopped && !!ukE164_(f.phone);
}

function ukHour_() { return Number(Utilities.formatDate(new Date(), 'Europe/London', 'H')); }

/**
 * Step 1 of 2. Checks who can really be texted, works out the cost and returns
 * a one-time token. Nothing is sent here.
 */
function prepareText(req) {
  const me = currentUser_();
  const st = textingStatus_();
  const body = String(req && req.body || '').trim();
  if (!body) throw new Error('Write a message first.');
  if (body.length > 600) throw new Error('That message is too long for a text. Keep it under 600 characters.');
  const final = compliantBody_(body);
  const want = {};
  (req.ids || []).forEach(e => { want[String(e).toLowerCase()] = true; });
  const fans = fans_(ss_()).filter(f => want[f.id]);
  const ok = [], skipped = { noTextConsent: 0, stopped: 0, badNumber: 0, noCode: 0 };
  fans.forEach(f => {
    if (!f.textConsent || !f.phone) { skipped.noTextConsent++; return; }
    if (f.textsStopped) { skipped.stopped++; return; }
    if (!ukE164_(f.phone)) { skipped.badNumber++; return; }
    if (personalise_(final, f, req.codeLabel) === null) { skipped.noCode++; return; }
    ok.push(f.id);
  });
  const segs = segmentsFor_(personalise_(final, ok.length ? fans.find(f => f.id === ok[0]) : { first: 'Sam', codes: [{ code: 'ROLLER-ABC123', label: req.codeLabel || '' }] }, req.codeLabel) || final);
  const price = Number(props_().getProperty('PRICE_PER_TEXT_GBP')) || 0.045;
  const token = Utilities.getUuid();
  CacheService.getUserCache().put('text:' + token, JSON.stringify({
    by: me, ids: ok, body: final, audience: String(req.audience || 'Custom').slice(0, 80), codeLabel: req.codeLabel || ''
  }), 900);
  const h = ukHour_();
  return {
    token: token, count: ok.length, skipped: skipped, body: final,
    segments: segs, estCost: Math.round(ok.length * segs * price * 100) / 100,
    lateNight: h >= 21 || h < 8, status: st,
    confirmPhrase: 'SEND ' + ok.length
  };
}

/** Step 2 of 2. Only runs with the token from prepareText and the typed phrase "SEND <number>". */
function sendText(token, typed, allowLate) {
  const me = currentUser_();
  const st = textingStatus_();
  if (!st.enabled) throw new Error('Texting is switched off. Set TEXTING_ENABLED to yes in Script properties when you are ready.');
  if (!st.hasCreds || !st.hasSender) throw new Error('Twilio details are missing in Script properties.');
  const cache = CacheService.getUserCache();
  const raw = cache.get('text:' + token);
  if (!raw) throw new Error('This send has expired. Press Review again.');
  const job = JSON.parse(raw);
  if (job.by !== me) throw new Error('Only the person who prepared this send can confirm it.');
  if (String(typed || '').trim().toUpperCase() !== 'SEND ' + job.ids.length) throw new Error('Type SEND ' + job.ids.length + ' exactly to confirm.');
  const h = ukHour_();
  if ((h >= 21 || h < 8) && !allowLate) throw new Error('It is late in the UK. Tick "send anyway" if you really mean to text fans now.');
  cache.remove('text:' + token);   // one use only, even if something below fails

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Another send is running. Try again in a minute.');
  try {
    const ss = ss_();
    const want = {}; job.ids.forEach(e => { want[e] = true; });
    const fans = fans_(ss).filter(f => want[f.id] && eligible_(f));   // re-checked at send time
    const batchId = Utilities.getUuid().slice(0, 8);
    const now = new Date();
    const results = sendMany_(fans.map(f => ({ fan: f, to: ukE164_(f.phone), body: personalise_(job.body, f, job.codeLabel) })).filter(x => x.body));
    const log = results.map(r => [now, batchId, r.fan.id, cleanCell_(r.to), r.status, r.sid || '', r.error || '']);
    if (log.length) { const lsh = tab_(ss, TEXT_LOG_TAB); lsh.getRange(lsh.getLastRow() + 1, 1, log.length, 7).setValues(log); }
    const stoppedNow = results.filter(r => r.status === 'stopped').map(r => r.fan.id);
    if (stoppedNow.length) markStopped_(ss, stoppedNow);
    const ok = results.filter(r => r.status === 'queued').length;
    const failed = results.filter(r => r.status === 'failed').length;
    const price = Number(props_().getProperty('PRICE_PER_TEXT_GBP')) || 0.045;
    const cost = Math.round(ok * segmentsFor_(job.body) * price * 100) / 100;
    tab_(ss, TEXTS_TAB).appendRow([now, me, cleanCell_(job.audience), cleanCell_(job.body), results.length, ok, failed, stoppedNow.length, cost]);
    return { sent: ok, failed: failed, stopped: stoppedNow.length, cost: cost, errors: results.filter(r => r.error).slice(0, 5).map(r => r.error) };
  } finally {
    lock.releaseLock();
  }
}

/** Sends to the numbers in TEST_NUMBERS only (your own phones). */
function sendTestText(body, codeLabel) {
  currentUser_();
  const st = textingStatus_();
  if (!st.enabled || !st.hasCreds || !st.hasSender) throw new Error('Texting is not set up yet. See SETUP.md, step 5.');
  const nums = testNumbers_();
  if (!nums.length) throw new Error('Add your own mobile numbers to TEST_NUMBERS first.');
  const final = personalise_(compliantBody_(body), { first: 'Test', codes: [{ code: 'ROLLER-TEST01', label: codeLabel || '' }] }, codeLabel) || compliantBody_(body);
  const res = sendMany_(nums.map(n => ({ fan: { id: 'test' }, to: n, body: '[TEST] ' + final })));
  return { sent: res.filter(r => r.status === 'queued').length, errors: res.filter(r => r.error).map(r => r.error) };
}

function sendMany_(items) {
  const p = props_();
  const sid = p.getProperty('TWILIO_ACCOUNT_SID');
  const user = p.getProperty('TWILIO_API_KEY') || sid;
  const pass = p.getProperty('TWILIO_API_KEY') ? p.getProperty('TWILIO_API_SECRET') : p.getProperty('TWILIO_AUTH_TOKEN');
  const from = p.getProperty('TWILIO_FROM'), mss = p.getProperty('TWILIO_MESSAGING_SERVICE_SID');
  const url = 'https://api.twilio.com/2010-04-01/Accounts/' + encodeURIComponent(sid) + '/Messages.json';
  const auth = 'Basic ' + Utilities.base64Encode(user + ':' + pass);
  const out = [];
  for (let i = 0; i < items.length; i += 20) {
    const chunk = items.slice(i, i + 20);
    const reqs = chunk.map(it => {
      const payload = { To: it.to, Body: it.body };
      if (mss) payload.MessagingServiceSid = mss; else payload.From = from;
      return { url: url, method: 'post', payload: payload, headers: { Authorization: auth }, muteHttpExceptions: true };
    });
    const resps = UrlFetchApp.fetchAll(reqs);
    resps.forEach((r, j) => {
      const it = chunk[j], code = r.getResponseCode(), json = safeJson_(r.getContentText(), {});
      if (code >= 200 && code < 300) out.push({ fan: it.fan, to: it.to, status: 'queued', sid: json.sid });
      else if (json.code === 21610) out.push({ fan: it.fan, to: it.to, status: 'stopped', error: 'Fan has replied STOP' });
      else out.push({ fan: it.fan, to: it.to, status: 'failed', error: (json.code ? json.code + ': ' : '') + (json.message || ('HTTP ' + code)) });
    });
  }
  return out;
}

function markStopped_(ss, ids) {
  const sh = ss.getSheetByName(FANS_TAB);
  const col = headerIndex_(sh, 'Texts stopped', true);
  const set = {}; ids.forEach(e => { set[e] = true; });
  const now = new Date();
  fans_(ss).forEach(f => { if (set[f.id] && !f.textsStopped) sh.getRange(f._row, col).setValue(now); });
}

/* GSM-7 vs Unicode segment count, so the cost estimate is honest. */
function segmentsFor_(text) {
  const gsm = /^[@£$¥èéùìòÇ\nØø\rÅåΔ_ΦΓΛΩΠΨΣΘΞÆæßÉ !"#¤%&'()*+,\-./0-9:;<=>?¡A-ZÄÖÑÜ§¿a-zäöñüà^{}\\\[~\]|€]*$/;
  const ext = (String(text).match(/[\^{}\\\[~\]|€]/g) || []).length;
  if (gsm.test(text)) { const n = text.length + ext; return n <= 160 ? 1 : Math.ceil(n / 153); }
  const n = Array.from(text).length; return n <= 70 ? 1 : Math.ceil(n / 67);
}

function escapeHtml_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

/* ---------- Newsletters (Brevo) ---------- */

const BREVO = 'https://api.brevo.com/v3';

function emailStatus_(ss) {
  const p = props_();
  const limit = Number(p.getProperty('EMAIL_DAILY_LIMIT')) || 300;
  return {
    enabled: String(p.getProperty('EMAIL_ENABLED') || '').toLowerCase() === 'yes',
    hasKey: !!p.getProperty('BREVO_API_KEY'),
    hasSender: !!p.getProperty('EMAIL_FROM'),
    fromName: p.getProperty('EMAIL_FROM_NAME') || 'Roller',
    testEmails: testEmails_().length,
    dailyLimit: limit,
    sentToday: ss ? sentToday_(ss) : 0
  };
}

function testEmails_() {
  return String(props_().getProperty('TEST_EMAILS') || '').split(/[\s,;]+/).filter(e => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e));
}

function sentToday_(ss) {
  const today = Utilities.formatDate(new Date(), 'Europe/London', 'yyyy-MM-dd');
  return readTab_(tab_(ss, EMAILS_TAB)).filter(r => r['Sent'] instanceof Date &&
    Utilities.formatDate(r['Sent'], 'Europe/London', 'yyyy-MM-dd') === today).reduce((a, r) => a + (Number(r['Recipients']) || 0), 0);
}

function brevo_(method, path, body) {
  const key = props_().getProperty('BREVO_API_KEY');
  if (!key) throw new Error('BREVO_API_KEY is missing in Script properties.');
  const opt = { method: method, headers: { 'api-key': key, accept: 'application/json' }, muteHttpExceptions: true };
  if (body !== undefined) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  const r = UrlFetchApp.fetch(BREVO + path, opt);
  const code = r.getResponseCode(), json = safeJson_(r.getContentText(), {});
  if (code >= 300) throw new Error('Brevo said: ' + (json.message || ('HTTP ' + code)));
  return json;
}

/** Copies Brevo unsubscribes (and hard bounces) into the "Emails stopped" column. Runs at most every 10 minutes unless forced. */
function syncEmailUnsubs_(ss, force) {
  if (!props_().getProperty('BREVO_API_KEY')) return 0;
  const cache = CacheService.getScriptCache();
  if (!force && cache.get('brevoSync')) return 0;
  cache.put('brevoSync', '1', 600);
  const stopped = [];
  for (let offset = 0; offset < 20000; offset += 1000) {
    const page = brevo_('get', '/contacts?limit=1000&offset=' + offset);
    (page.contacts || []).forEach(c => { if (c.emailBlacklisted && c.email) stopped.push(String(c.email).toLowerCase()); });
    if (!page.contacts || page.contacts.length < 1000) break;
  }
  if (!stopped.length) return 0;
  const sh = ss.getSheetByName(FANS_TAB);
  const col = headerIndex_(sh, 'Emails stopped', true);
  const set = {}; stopped.forEach(e => { set[e] = true; });
  const now = new Date();
  let n = 0;
  readTab_(sh).forEach(r => { if (set[String(r['Email']).toLowerCase()] && !r['Emails stopped']) { sh.getRange(r._row, col).setValue(now); n++; } });
  return n;
}

function saveDraft(d) {
  const me = currentUser_();
  const sh = tab_(ss_(), DRAFTS_TAB);
  const name = String(d && d.name || d && d.subject || 'Untitled').trim().slice(0, 80);
  const blocks = JSON.stringify(Array.isArray(d.blocks) ? d.blocks : []);
  if (blocks.length > 45000) throw new Error('This newsletter is too long to save. Split it into two.');
  const row = [cleanCell_(name), cleanCell_(String(d.subject || '').slice(0, 150)), cleanCell_(String(d.preheader || '').slice(0, 150)), blocks, me, new Date()];
  const found = d.id && readTab_(sh).find(r => String(r['Id']) === String(d.id));
  if (found) { sh.getRange(found._row, 2, 1, 6).setValues([row]); return String(d.id); }
  const id = Utilities.getUuid().slice(0, 8);
  sh.appendRow([id].concat(row));
  return id;
}

function deleteDraft(id) {
  currentUser_();
  const sh = tab_(ss_(), DRAFTS_TAB);
  const row = readTab_(sh).find(r => String(r['Id']) === String(id));
  if (row) sh.deleteRow(row._row);
  return true;
}

/** Turns {first_name} into Brevo's tag and makes sure there's an unsubscribe link. */
function brevoHtml_(html) {
  let h = String(html || '').replace(/\{first_name\}/g, '{{ contact.FIRSTNAME | default : "there" }}');
  if (h.indexOf('{{ unsubscribe }}') === -1) throw new Error('The email has no unsubscribe link.');
  return h;
}

/** Step 1 of 2: who will really get it. Nothing is sent here. */
function prepareEmail(req) {
  const me = currentUser_();
  const ss = ss_();
  try { syncEmailUnsubs_(ss, true); } catch (e) { /* carry on: Brevo also refuses unsubscribed contacts itself */ }
  const subject = String(req && req.subject || '').trim();
  if (!subject) throw new Error('Add a subject line first.');
  const html = brevoHtml_(req.html);
  if (html.length > 900000) throw new Error('This email is too big. Use fewer or smaller images.');
  const want = {}; (req.ids || []).forEach(e => { want[String(e).toLowerCase()] = true; });
  const chosen = fans_(ss).filter(f => want[f.id]);
  const ok = chosen.filter(f => f.email && f.consent && !f.emailsStopped);
  const st = emailStatus_(ss);
  const token = Utilities.getUuid();
  CacheService.getUserCache().put('mail:' + token, JSON.stringify({
    by: me, emails: ok.map(f => f.email), subject: subject.slice(0, 150), preheader: String(req.preheader || '').slice(0, 150),
    html: html, audience: String(req.audience || 'Custom').slice(0, 80)
  }), 900);
  return {
    token: token, count: ok.length, stopped: chosen.length - ok.length, status: st,
    overLimit: st.sentToday + ok.length > st.dailyLimit, confirmPhrase: 'SEND ' + ok.length
  };
}

/** Step 2 of 2: makes a Brevo list of exactly these fans, a campaign, and sends it. */
function sendEmail(token, typed) {
  const me = currentUser_();
  const ss = ss_();
  const st = emailStatus_(ss);
  if (!st.enabled) throw new Error('Newsletters are switched off. Set EMAIL_ENABLED to yes in Script properties when you are ready.');
  if (!st.hasKey || !st.hasSender) throw new Error('Brevo details are missing in Script properties.');
  const cache = CacheService.getUserCache();
  const raw = cache.get('mail:' + token);
  if (!raw) throw new Error('This send has expired. Press Review again.');
  const job = JSON.parse(raw);
  if (job.by !== me) throw new Error('Only the person who prepared this send can confirm it.');
  if (String(typed || '').trim().toUpperCase() !== 'SEND ' + job.emails.length) throw new Error('Type SEND ' + job.emails.length + ' exactly to confirm.');
  if (st.sentToday + job.emails.length > st.dailyLimit) throw new Error('That would go over your daily limit of ' + st.dailyLimit + ' emails (' + st.sentToday + ' sent today). Send to a smaller audience or wait until tomorrow.');
  cache.remove('mail:' + token);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Another send is running. Try again in a minute.');
  try {
    const want = {}; job.emails.forEach(e => { want[e] = true; });
    const fans = fans_(ss).filter(f => want[f.email] && f.email && f.consent && !f.emailsStopped);   // re-checked at send time
    if (!fans.length) throw new Error('Nobody left to send to.');
    const stamp = Utilities.formatDate(new Date(), 'Europe/London', 'yyyy-MM-dd HH:mm');
    const folderId = brevoFolder_();
    const list = brevo_('post', '/contacts/lists', { name: 'Fan HQ ' + stamp + ' ' + job.audience, folderId: folderId });
    const imp = brevo_('post', '/contacts/import', {
      listIds: [list.id], updateExistingContacts: true, emptyContactsAttributes: false,
      jsonBody: fans.map(f => ({ email: f.email, attributes: { FIRSTNAME: (f.first || '').split(' ')[0], LASTNAME: f.last || '' } }))
    });
    for (let i = 0; i < 40; i++) {
      const pr = brevo_('get', '/processes/' + imp.processId);
      if (pr.status === 'completed') break;
      if (i === 39) throw new Error('Brevo is still importing the list. Nothing was sent. Try again in a few minutes.');
      Utilities.sleep(3000);
    }
    const camp = brevo_('post', '/emailCampaigns', campaignBody_(job, 'Fan HQ ' + stamp + ' ' + job.subject, { listIds: [list.id] }));
    brevo_('post', '/emailCampaigns/' + camp.id + '/sendNow');
    tab_(ss, EMAILS_TAB).appendRow([new Date(), me, cleanCell_(job.audience), cleanCell_(job.subject), fans.length, camp.id, list.id]);
    return { sent: fans.length, campaign: camp.id };
  } finally {
    lock.releaseLock();
  }
}

/** Sends the newsletter to TEST_EMAILS only (your own inboxes). */
function sendTestEmail(req) {
  currentUser_();
  const st = emailStatus_(null);
  if (!st.hasKey || !st.hasSender) throw new Error('Brevo is not set up yet. See SETUP.md, step 6.');
  const to = testEmails_();
  if (!to.length) throw new Error('Add your own email addresses to TEST_EMAILS first.');
  const job = { subject: '[TEST] ' + String(req.subject || 'Newsletter'), preheader: req.preheader || '', html: brevoHtml_(req.html) };
  const camp = brevo_('post', '/emailCampaigns', campaignBody_(job, 'Fan HQ test ' + new Date().toISOString(), undefined));
  try { brevo_('post', '/emailCampaigns/' + camp.id + '/sendTest', { emailTo: to }); }
  finally { try { brevo_('delete', '/emailCampaigns/' + camp.id); } catch (e) {} }
  return { sent: to.length };
}

function campaignBody_(job, name, recipients) {
  const p = props_();
  const body = {
    name: name.slice(0, 200),
    subject: job.subject,
    sender: { name: p.getProperty('EMAIL_FROM_NAME') || 'Roller', email: p.getProperty('EMAIL_FROM') },
    htmlContent: job.html,
    utmCampaign: String(job.subject).replace(/[^A-Za-z0-9 ]/g, '').slice(0, 60) || 'newsletter'
  };
  if (job.preheader) body.previewText = job.preheader;
  if (p.getProperty('EMAIL_REPLY_TO')) body.replyTo = p.getProperty('EMAIL_REPLY_TO');
  if (recipients) body.recipients = recipients;
  return body;
}

function brevoFolder_() {
  const p = props_();
  const known = p.getProperty('BREVO_FOLDER_ID');
  if (known) return Number(known);
  const res = brevo_('get', '/contacts/folders?limit=50&offset=0');
  const f = (res.folders || []).find(x => x.name === 'Fan HQ');
  const id = f ? f.id : brevo_('post', '/contacts/folders', { name: 'Fan HQ' }).id;
  try { p.setProperty('BREVO_FOLDER_ID', String(id)); } catch (e) {}
  return id;
}

/* ---------- Merch (Shopify) ---------- */
/* Orders live in the "Merch orders" tab, one row per order. They arrive two ways:
   1. Import: Shopify admin > Orders > Export (CSV), then "Import orders" in Fan HQ Setup.
   2. Automatic: once SHOPIFY_STORE, SHOPIFY_CLIENT_ID and SHOPIFY_CLIENT_SECRET are set, a daily sync pulls new orders.
   Orders are matched to fans by email, or by mobile number. Buyers who never joined the list are NOT added as fans
   and are never contacted from here: they only show as a count. Cancelled and refunded orders don't count. */

function merchRows_(ss) {
  const sh = ss.getSheetByName(MERCH_TAB);
  return sh ? readTab_(sh) : [];
}

function merchCounts_(r) {
  const st = String(r['Status'] || '').toLowerCase();
  return !/cancel|refund|void/.test(st);
}

function merchIndex_(ss) {
  const byEmail = {}, byPhone = {};
  merchRows_(ss).filter(merchCounts_).forEach(r => {
    const o = { order: String(r['Order']), date: iso_(r['Date']), items: String(r['Items'] || ''), total: Number(r['Total £']) || 0 };
    const e = String(r['Email'] || '').trim().toLowerCase(), ph = normPhone_(r['Phone']);
    if (e) (byEmail[e] = byEmail[e] || []).push(o);
    else if (ph) (byPhone[ph] = byPhone[ph] || []).push(o);
  });
  return { byEmail: byEmail, byPhone: byPhone };
}

function merchFor_(idx, email, phone) {
  const seen = {}, list = [];
  [].concat(email ? idx.byEmail[email] || [] : [], phone ? idx.byPhone[phone] || [] : []).forEach(o => { if (!seen[o.order]) { seen[o.order] = 1; list.push(o); } });
  if (!list.length) return null;
  list.sort((a, b) => String(b.date).localeCompare(String(a.date)));
  return { orders: list.length, spend: Math.round(list.reduce((a, o) => a + o.total, 0) * 100) / 100, last: list[0].date, items: list.slice(0, 50).map(o => o.items).filter(Boolean) };
}

function merchStatus_(ss) {
  const p = props_(), rows = merchRows_(ss).filter(merchCounts_);
  const buyers = {};
  rows.forEach(r => { const k = String(r['Email'] || '').trim().toLowerCase() || normPhone_(r['Phone']); if (k) buyers[k] = 1; });
  return {
    connected: !!(p.getProperty('SHOPIFY_STORE') && p.getProperty('SHOPIFY_CLIENT_ID') && p.getProperty('SHOPIFY_CLIENT_SECRET')),
    store: String(p.getProperty('SHOPIFY_STORE') || ''),
    lastSync: String(p.getProperty('SHOPIFY_LAST_SYNC') || ''),
    lastError: String(p.getProperty('SHOPIFY_LAST_ERROR') || ''),
    orders: rows.length,
    buyers: Object.keys(buyers).length
  };
}

/** Adds or updates orders by order number. rows: [{order, date, email, phone, name, items, total, status}] */
function upsertOrders_(ss, rows, from) {
  const sh = tab_(ss, MERCH_TAB);
  const have = {};
  readTab_(sh).forEach(r => { have[String(r['Order'])] = r._row; });
  const now = new Date(), add = [];
  let updated = 0;
  rows.forEach(o => {
    const order = String(o.order || '').trim();
    if (!order) return;
    const d = o.date ? new Date(o.date) : '';
    const vals = [cleanCell_(order), d && !isNaN(d) ? d : '', String(o.email || '').trim().toLowerCase(), cleanCell_(o.phone ? normPhone_(o.phone) || o.phone : ''),
      cleanCell_(String(o.name || '').slice(0, 80)), cleanCell_(String(o.items || '').slice(0, 300)), Number(o.total) || 0, cleanCell_(String(o.status || '')), from, now];
    if (have[order]) { sh.getRange(have[order], 1, 1, vals.length).setValues([vals]); updated++; }
    else { add.push(vals); have[order] = -1; }
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
  return { added: add.length, updated: updated };
}

/** From the dashboard: orders parsed from a Shopify orders CSV export. */
function importOrders(rows) {
  currentUser_();
  if (!Array.isArray(rows) || rows.length > 20000) throw new Error('That file looks wrong. Export orders from Shopify as CSV and try again.');
  return upsertOrders_(ss_(), rows, 'csv');
}

/** "Sync now" button. */
function syncShopifyNow() {
  currentUser_();
  return syncShopify_(true);
}

/** Daily trigger (made by setup() once SHOPIFY_STORE is set). */
function shopifyDailySync() {
  const me = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (me) { try { currentUser_(); } catch (e) { return; } }
  try { syncShopify_(false); } catch (e) { /* error is saved in SHOPIFY_LAST_ERROR and shown in Setup */ }
}

function shopifyToken_() {
  const p = props_(), cache = CacheService.getScriptCache();
  const hit = cache.get('shopify_token');
  if (hit) return hit;
  const store = String(p.getProperty('SHOPIFY_STORE') || '').replace(/^https?:\/\//, '').replace(/\.myshopify\.com.*$/, '');
  const res = UrlFetchApp.fetch('https://' + store + '.myshopify.com/admin/oauth/access_token', {
    method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'client_credentials', client_id: p.getProperty('SHOPIFY_CLIENT_ID'), client_secret: p.getProperty('SHOPIFY_CLIENT_SECRET') }
  });
  if (res.getResponseCode() !== 200) throw new Error('Shopify sign-in failed (' + res.getResponseCode() + '): ' + res.getContentText().slice(0, 200));
  const j = JSON.parse(res.getContentText());
  cache.put('shopify_token', j.access_token, Math.min(21600, Math.max(60, (Number(j.expires_in) || 3600) - 300)));
  return j.access_token;
}

function syncShopify_(full) {
  const p = props_();
  if (!p.getProperty('SHOPIFY_STORE') || !p.getProperty('SHOPIFY_CLIENT_ID') || !p.getProperty('SHOPIFY_CLIENT_SECRET')) throw new Error('Shopify is not connected yet. See SETUP.md step 7.');
  const store = String(p.getProperty('SHOPIFY_STORE')).replace(/^https?:\/\//, '').replace(/\.myshopify\.com.*$/, '');
  const version = p.getProperty('SHOPIFY_API_VERSION') || '2026-10';
  const since = !full && p.getProperty('SHOPIFY_LAST_SYNC') ? new Date(new Date(p.getProperty('SHOPIFY_LAST_SYNC')).getTime() - 2 * 86400000) : null;
  const q = 'query($c:String,$q:String){orders(first:100,after:$c,query:$q,sortKey:UPDATED_AT){pageInfo{hasNextPage endCursor} nodes{name createdAt email phone cancelledAt displayFinancialStatus totalPriceSet{shopMoney{amount currencyCode}} customer{firstName lastName} lineItems(first:20){nodes{title quantity}}}}}';
  const rows = [];
  let cursor = null, pages = 0;
  try {
    do {
      const res = UrlFetchApp.fetch('https://' + store + '.myshopify.com/admin/api/' + version + '/graphql.json', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'X-Shopify-Access-Token': shopifyToken_() },
        payload: JSON.stringify({ query: q, variables: { c: cursor, q: since ? 'updated_at:>=' + since.toISOString() : null } })
      });
      const j = JSON.parse(res.getContentText() || '{}');
      if (res.getResponseCode() !== 200 || j.errors) throw new Error('Shopify said: ' + JSON.stringify(j.errors || res.getContentText()).slice(0, 300));
      const o = j.data.orders;
      o.nodes.forEach(n => rows.push({
        order: n.name, date: n.createdAt, email: n.email, phone: n.phone,
        name: n.customer ? [n.customer.firstName, n.customer.lastName].filter(Boolean).join(' ') : '',
        items: n.lineItems.nodes.map(li => (li.quantity > 1 ? li.quantity + ' x ' : '') + li.title).join('; '),
        total: n.totalPriceSet ? Number(n.totalPriceSet.shopMoney.amount) : 0,
        status: n.cancelledAt ? 'cancelled' : String(n.displayFinancialStatus || '').toLowerCase()
      }));
      cursor = o.pageInfo.hasNextPage ? o.pageInfo.endCursor : null;
    } while (cursor && ++pages < 50);
  } catch (e) {
    p.setProperty('SHOPIFY_LAST_ERROR', new Date().toISOString() + ' ' + String(e.message || e).slice(0, 300));
    throw e;
  }
  const out = upsertOrders_(ss_(), rows, 'shopify');
  p.setProperty('SHOPIFY_LAST_SYNC', new Date().toISOString());
  p.deleteProperty('SHOPIFY_LAST_ERROR');
  return out;
}

/** Orders for the Merch page. Buyers not on the list carry no contact details, only fan: ''. */
function ordersFor_(ss, fans) {
  const byEmail = {}, byPhone = {};
  fans.forEach(f => { if (f.email) byEmail[f.email] = f.id; if (f.phone) byPhone[f.phone] = f.id; });
  return merchRows_(ss).map(r => {
    const e = String(r['Email'] || '').trim().toLowerCase(), ph = normPhone_(r['Phone']);
    return { order: String(r['Order']), date: iso_(r['Date']), items: String(r['Items'] || ''), total: Number(r['Total £']) || 0,
      status: String(r['Status'] || '').toLowerCase(), counts: merchCounts_(r), fan: (e && byEmail[e]) || (ph && byPhone[ph]) || '' };
  }).sort((a, b) => String(b.date).localeCompare(String(a.date)));
}

/* ---------- Live (ticket sales) ---------- */
/* One row per ticket order in the "Ticket sales" tab, imported from the ticket site's CSV (Fan HQ Setup > Live).
   Matched to fans by email or mobile like merch. Buyers who never joined the list are only counted, never contacted. */

function ticketRows_(ss) {
  const sh = ss.getSheetByName(TICKETS_TAB);
  return sh ? readTab_(sh) : [];
}

function ticketIndex_(ss) {
  const byEmail = {}, byPhone = {};
  ticketRows_(ss).filter(merchCounts_).forEach(r => {
    const o = { event: String(r['Event'] || ''), show: iso_(r['Show date']), tickets: Number(r['Tickets']) || 1, total: Number(r['Total £']) || 0,
      checkedIn: r['Checked in'] === true || /^(yes|true|y|1|checked in)$/i.test(String(r['Checked in'] || '')) };
    const e = String(r['Email'] || '').trim().toLowerCase(), ph = normPhone_(r['Phone']);
    if (e) (byEmail[e] = byEmail[e] || []).push(o);
    else if (ph) (byPhone[ph] = byPhone[ph] || []).push(o);
  });
  return { byEmail: byEmail, byPhone: byPhone };
}

function liveFor_(idx, email, phone) {
  const list = [].concat(email ? idx.byEmail[email] || [] : [], phone ? idx.byPhone[phone] || [] : []);
  if (!list.length) return null;
  const shows = {};
  list.forEach(o => { const k = o.event + '|' + o.show; const s = shows[k] = shows[k] || { event: o.event, show: o.show, tickets: 0, checkedIn: false }; s.tickets += o.tickets; s.checkedIn = s.checkedIn || o.checkedIn; });
  const arr = Object.keys(shows).map(k => shows[k]).sort((a, b) => String(b.show).localeCompare(String(a.show)));
  return { shows: arr.length, tickets: arr.reduce((a, s) => a + s.tickets, 0), spend: Math.round(list.reduce((a, o) => a + o.total, 0) * 100) / 100,
    attended: arr.filter(s => s.checkedIn).length, last: arr[0].show, events: arr.slice(0, 30).map(s => s.event) };
}

function ticketsFor_(ss, fans) {
  const byEmail = {}, byPhone = {};
  fans.forEach(f => { if (f.email) byEmail[f.email] = f.id; if (f.phone) byPhone[f.phone] = f.id; });
  return ticketRows_(ss).map(r => {
    const e = String(r['Email'] || '').trim().toLowerCase(), ph = normPhone_(r['Phone']);
    return { order: String(r['Order']), event: String(r['Event'] || ''), show: iso_(r['Show date']), venue: String(r['Venue'] || ''), bought: iso_(r['Bought']),
      tickets: Number(r['Tickets']) || 1, total: Number(r['Total £']) || 0, status: String(r['Status'] || '').toLowerCase(), counts: merchCounts_(r),
      checkedIn: r['Checked in'] === true || /^(yes|true|y|1|checked in)$/i.test(String(r['Checked in'] || '')), fan: (e && byEmail[e]) || (ph && byPhone[ph]) || '' };
  }).sort((a, b) => String(b.bought || b.show).localeCompare(String(a.bought || a.show)));
}

/** From the dashboard: ticket orders parsed from a ticket site's CSV. Updates by order number + event. */
function importTickets(rows) {
  currentUser_();
  if (!Array.isArray(rows) || rows.length > 50000) throw new Error('That file looks wrong. Export the orders or attendees list as CSV and try again.');
  const ss = ss_(), sh = tab_(ss, TICKETS_TAB);
  const have = {};
  readTab_(sh).forEach(r => { have[String(r['Order']) + '|' + String(r['Event'])] = r._row; });
  const now = new Date(), add = [];
  let updated = 0;
  const day = v => { const d = v ? new Date(v) : ''; return d && !isNaN(d) ? d : ''; };
  rows.forEach(o => {
    const event = String(o.event || '').trim().slice(0, 120), email = String(o.email || '').trim().toLowerCase();
    const order = String(o.order || '').trim() || 'tix-' + (email || normPhone_(o.phone)) + '@' + event;
    if (!event || !order) return;
    const vals = [cleanCell_(order), cleanCell_(event), day(o.show), cleanCell_(String(o.venue || '').slice(0, 80)), day(o.bought), email, cleanCell_(o.phone ? normPhone_(o.phone) || o.phone : ''),
      cleanCell_(String(o.name || '').slice(0, 80)), Number(o.tickets) || 1, Number(o.total) || 0, cleanCell_(String(o.status || '')), o.checkedIn ? 'yes' : '', cleanCell_(String(o.from || 'csv')), now];
    const k = cleanCell_(order) + '|' + cleanCell_(event);
    if (have[k] > 0) { sh.getRange(have[k], 1, 1, vals.length).setValues([vals]); updated++; }
    else if (!have[k]) { add.push(vals); have[k] = -1; }
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
  return { added: add.length, updated: updated };
}
