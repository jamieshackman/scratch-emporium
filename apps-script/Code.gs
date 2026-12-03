/**
 * Scratch Emporium — booking backend (Google Apps Script)
 *
 * What it does
 *  - Serves live availability from your Google Calendar(s) to booking.html
 *  - Creates bookings on a dedicated "Scratch Emporium Bookings" calendar
 *  - Logs every booking / enquiry in a private Google Sheet
 *  - Emails the client (with a calendar invite file) and you
 *  - Optional Stripe payment: holds the slot, confirms automatically once paid
 *  - Sends reminder emails ~24h before, and lets clients cancel via a link
 *
 * Setup: see apps-script/README.md. Run setup() once after pasting this in.
 */

// ===================== CONFIG — edit these =====================
const CONFIG = {
  BUSINESS_NAME: 'Scratch Emporium',
  TIMEZONE: 'Europe/London',
  ADMIN_EMAIL: '',            // where new-booking alerts go. Blank = the account running the script
  SITE_URL: 'https://jamieshackman.github.io/scratch-emporium', // swap for your own domain once connected
  ADDRESS: 'London',         // shown in confirmation emails — full address once you have premises

  BOOKINGS_OPEN: false,       // false = site shows "register interest" only. Set true once licensed.
  REQUIRE_PAYMENT: false,     // true = client pays via Stripe before the booking is confirmed

  // Extra calendars to check for busy time (your personal calendar, staff calendars…)
  // The bookings calendar is always checked. Use calendar IDs from Calendar settings.
  CHECK_CALENDAR_IDS: ['primary'],

  // Opening hours. 1 = Monday … 7 = Sunday. null = closed.
  HOURS: {
    1: null,
    2: ['11:00', '20:00'],
    3: ['11:00', '20:00'],
    4: ['11:00', '21:00'],
    5: ['11:00', '21:00'],
    6: ['10:00', '18:00'],
    7: ['11:00', '17:00'],
  },

  SLOT_STEP_MIN: 15,          // how often a start time is offered
  BUFFER_MIN: 15,             // turnaround between clients (linen, cleaning)
  MIN_NOTICE_HOURS: 12,       // can't book sooner than this
  MAX_DAYS_AHEAD: 60,         // can't book further out than this
  CANCEL_CUTOFF_HOURS: 24,    // self-service cancellation allowed up to this many hours before
  PAYMENT_HOLD_MIN: 30,       // unpaid bookings are released after this many minutes

  // pricePence: whole price in pence (e.g. 6500 = £65). paymentLink: a Stripe Payment Link URL.
  TREATMENTS: [
    { id: 'quick',     name: 'The Quick Relief',     minutes: 30, pricePence: 0, paymentLink: '' },
    { id: 'signature', name: 'The Signature',        minutes: 60, pricePence: 0, paymentLink: '' },
    { id: 'grand',     name: 'The Grand Indulgence', minutes: 90, pricePence: 0, paymentLink: '' },
  ],
};
// ===============================================================

const SHEET_HEADERS = ['Booking ID', 'Created', 'Status', 'Treatment', 'Start', 'End', 'Name', 'Email',
  'Phone', 'Notes for scratcher', 'Consent', 'Token', 'Event ID', 'Paid', 'Reminder sent'];
const COL = {}; SHEET_HEADERS.forEach(function (h, i) { COL[h] = i; });

// ---------- One-time setup ----------
function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CALENDAR_ID')) {
    const cal = CalendarApp.createCalendar(CONFIG.BUSINESS_NAME + ' Bookings', { timeZone: CONFIG.TIMEZONE, color: CalendarApp.Color.RED });
    props.setProperty('CALENDAR_ID', cal.getId());
  }
  if (!props.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create(CONFIG.BUSINESS_NAME + ' Bookings (private)');
    const b = ss.getSheets()[0]; b.setName('Bookings'); b.appendRow(SHEET_HEADERS); b.setFrozenRows(1);
    const i = ss.insertSheet('Enquiries'); i.appendRow(['Created', 'Type', 'Name', 'Email', 'Phone', 'Message']); i.setFrozenRows(1);
    props.setProperty('SHEET_ID', ss.getId());
  }
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sendReminders').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('checkPayments').timeBased().everyMinutes(10).create();
  Logger.log('Bookings calendar: ' + props.getProperty('CALENDAR_ID'));
  Logger.log('Bookings sheet: https://docs.google.com/spreadsheets/d/' + props.getProperty('SHEET_ID'));
}

// ---------- Web app entry points ----------
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'config') return json_(publicConfig_());
    if (p.action === 'slots') return json_({ ok: true, slots: slotsFor_(p.date, p.treatment) });
    if (p.action === 'cancel') return cancelPage_(p.id, p.token);
    return json_({ ok: true, service: CONFIG.BUSINESS_NAME + ' bookings' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  if (data.website) return json_({ ok: true }); // honeypot: bots fill hidden fields
  try {
    if (data.action === 'book') return json_(book_(data));
    if (data.action === 'enquiry') return json_(enquiry_(data));
    return json_({ ok: false, error: 'Unknown action.' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

// ---------- Availability ----------
function publicConfig_() {
  return {
    ok: true,
    bookingsOpen: CONFIG.BOOKINGS_OPEN,
    requirePayment: CONFIG.REQUIRE_PAYMENT,
    maxDaysAhead: CONFIG.MAX_DAYS_AHEAD,
    treatments: CONFIG.TREATMENTS.map(function (t) { return { id: t.id, name: t.name, minutes: t.minutes, pricePence: t.pricePence }; }),
  };
}

function treatment_(id) {
  const t = CONFIG.TREATMENTS.filter(function (x) { return x.id === id; })[0];
  if (!t) throw new Error('Please choose a treatment.');
  return t;
}

function localDate_(dateStr, hhmm) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr || '')) throw new Error('Please choose a date.');
  return Utilities.parseDate(dateStr + ' ' + hhmm, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
}

function slotsFor_(dateStr, treatmentId) {
  if (!CONFIG.BOOKINGS_OPEN) return [];
  const t = treatment_(treatmentId);
  const dayStart = localDate_(dateStr, '00:00');
  const dow = Number(Utilities.formatDate(dayStart, CONFIG.TIMEZONE, 'u'));
  const hours = CONFIG.HOURS[dow];
  if (!hours) return [];
  const now = Date.now();
  if (dayStart.getTime() > now + CONFIG.MAX_DAYS_AHEAD * 864e5) return [];
  const open = localDate_(dateStr, hours[0]).getTime();
  const close = localDate_(dateStr, hours[1]).getTime();
  const dayEnd = new Date(dayStart.getTime() + 864e5);
  const busy = busyIntervals_(dayStart, dayEnd);
  if (busy === 'CLOSED') return [];
  return computeSlots(open, close, t.minutes, CONFIG.SLOT_STEP_MIN, CONFIG.BUFFER_MIN, busy, now, CONFIG.MIN_NOTICE_HOURS * 36e5)
    .map(function (ms) { return Utilities.formatDate(new Date(ms), CONFIG.TIMEZONE, 'HH:mm'); });
}

/** Busy time across the bookings calendar and CHECK_CALENDAR_IDS. All-day events only block if titled "CLOSED…". */
function busyIntervals_(from, to) {
  const ids = [bookingsCalendarId_()].concat(CONFIG.CHECK_CALENDAR_IDS || []);
  const busy = [];
  for (let i = 0; i < ids.length; i++) {
    const cal = ids[i] === 'primary' ? CalendarApp.getDefaultCalendar() : CalendarApp.getCalendarById(ids[i]);
    if (!cal) continue;
    const events = cal.getEvents(from, to);
    for (let j = 0; j < events.length; j++) {
      const ev = events[j];
      if (ev.isAllDayEvent()) {
        if (/^closed/i.test(ev.getTitle())) return 'CLOSED';
        continue;
      }
      try { if (ev.getMyStatus() === CalendarApp.GuestStatus.NO) continue; } catch (e) { /* not a guest */ }
      busy.push([ev.getStartTime().getTime(), ev.getEndTime().getTime()]);
    }
  }
  return busy;
}

/**
 * Pure slot maths (also unit-tested outside Apps Script).
 * Returns start times (ms) where [start, start+duration] fits inside opening hours,
 * respects minimum notice, and keeps BUFFER minutes clear of every busy interval.
 */
function computeSlots(openMs, closeMs, durationMin, stepMin, bufferMin, busy, nowMs, minNoticeMs) {
  const dur = durationMin * 6e4, step = stepMin * 6e4, buf = bufferMin * 6e4;
  const out = [];
  for (let s = openMs; s + dur <= closeMs; s += step) {
    if (s < nowMs + minNoticeMs) continue;
    const e = s + dur;
    let clash = false;
    for (let i = 0; i < busy.length; i++) {
      if (s < busy[i][1] + buf && e + buf > busy[i][0]) { clash = true; break; }
    }
    if (!clash) out.push(s);
  }
  return out;
}

// ---------- Booking ----------
function book_(d) {
  if (!CONFIG.BOOKINGS_OPEN) throw new Error('Online booking isn’t open yet — please register your interest.');
  const t = treatment_(d.treatment);
  const name = clean_(d.name, 80), email = clean_(d.email, 120).toLowerCase(), phone = clean_(d.phone, 30);
  const notes = clean_(d.notes, 1000);
  if (name.length < 2) throw new Error('Please enter your name.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please enter a valid email.');
  if (phone.replace(/\D/g, '').length < 10) throw new Error('Please enter a valid phone number.');
  if (d.adult !== true || d.conduct !== true) throw new Error('Please confirm you are 18+ and accept the Code of Conduct.');
  if (!/^\d{2}:\d{2}$/.test(d.time || '')) throw new Error('Please choose a time.');

  // Simple abuse brake: max 3 booking attempts per email per 10 minutes
  const cache = CacheService.getScriptCache(), key = 'rate_' + email;
  const n = Number(cache.get(key) || 0);
  if (n >= 3) throw new Error('Too many attempts — please try again shortly.');
  cache.put(key, String(n + 1), 600);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (slotsFor_(d.date, t.id).indexOf(d.time) === -1) throw new Error('Sorry, that time has just gone. Please pick another.');
    const start = localDate_(d.date, d.time);
    const end = new Date(start.getTime() + t.minutes * 6e4);
    const id = 'SE-' + Utilities.formatDate(start, CONFIG.TIMEZONE, 'yyMMdd') + '-' + Utilities.getUuid().slice(0, 4).toUpperCase();
    const token = Utilities.getUuid();
    const payFirst = CONFIG.REQUIRE_PAYMENT && !!t.paymentLink;
    const status = payFirst ? 'pending_payment' : 'confirmed';

    // Calendar event holds no health info — details live in the private sheet only.
    const ev = CalendarApp.getCalendarById(bookingsCalendarId_()).createEvent(
      (payFirst ? '[HOLD] ' : '') + t.name + ' — ' + name.split(' ')[0], start, end,
      { description: 'Booking ' + id + '\nClient: ' + name + ' · ' + phone + '\nDetails in the bookings sheet.' });

    sheet_('Bookings').appendRow([id, new Date(), status, t.name, start, end, name, email, "'" + phone, notes,
      'Adult+Conduct ' + Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm'), token, ev.getId(), payFirst ? 'no' : 'n/a', '']);

    if (payFirst) {
      const url = t.paymentLink + (t.paymentLink.indexOf('?') > -1 ? '&' : '?') +
        'client_reference_id=' + encodeURIComponent(id) + '&prefilled_email=' + encodeURIComponent(email);
      return { ok: true, status: status, id: id, paymentUrl: url, holdMinutes: CONFIG.PAYMENT_HOLD_MIN };
    }
    sendConfirmation_({ id: id, token: token, treatment: t.name, start: start, end: end, name: name, email: email, phone: phone, notes: notes });
    return { ok: true, status: status, id: id, when: fmtWhen_(start) };
  } finally {
    lock.releaseLock();
  }
}

function enquiry_(d) {
  const name = clean_(d.name, 80), email = clean_(d.email, 120).toLowerCase(), phone = clean_(d.phone, 30);
  const type = clean_(d.type, 40) || 'General', msg = clean_(d.message, 1500);
  if (name.length < 2 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please enter your name and a valid email.');
  sheet_('Enquiries').appendRow([new Date(), type, name, email, "'" + phone, msg]);
  MailApp.sendEmail({ to: adminEmail_(), subject: 'New enquiry (' + type + ') — ' + name, replyTo: email,
    htmlBody: '<p><b>' + esc_(name) + '</b> · ' + esc_(email) + ' · ' + esc_(phone) + '</p><p>' + esc_(msg).replace(/\n/g, '<br>') + '</p>' });
  MailApp.sendEmail({ to: email, name: CONFIG.BUSINESS_NAME, replyTo: adminEmail_(), subject: 'Thanks — we’ve got your message',
    htmlBody: wrap_('<p>Hi ' + esc_(name.split(' ')[0]) + ',</p><p>Thanks for getting in touch about <b>' + esc_(type.toLowerCase()) +
      '</b>. We’ll be back to you shortly.</p>') });
  return { ok: true };
}

// ---------- Emails ----------
function sendConfirmation_(b) {
  const cancelUrl = ScriptApp.getService().getUrl() + '?action=cancel&id=' + encodeURIComponent(b.id) + '&token=' + encodeURIComponent(b.token);
  const html = wrap_(
    '<p>Hi ' + esc_(b.name.split(' ')[0]) + ',</p>' +
    '<p>You’re booked in.</p>' +
    '<table style="border-collapse:collapse">' +
    row_('Treatment', b.treatment) + row_('When', fmtWhen_(b.start)) + row_('Where', CONFIG.ADDRESS) + row_('Reference', b.id) + '</table>' +
    '<p>Please arrive 5 minutes early. Our <a href="' + esc_(siteUrl_('conduct.html')) + '">Code of Conduct</a> applies to every visit: this is a strictly non-sexual relaxation service.</p>' +
    '<p>Need to cancel? You can do it yourself up to ' + CONFIG.CANCEL_CUTOFF_HOURS + ' hours before: <a href="' + esc_(cancelUrl) + '">cancel this booking</a>.</p>');
  MailApp.sendEmail({ to: b.email, name: CONFIG.BUSINESS_NAME, replyTo: adminEmail_(), subject: 'Booking confirmed — ' + fmtWhen_(b.start),
    htmlBody: html, attachments: [icsBlob_(b)] });
  MailApp.sendEmail({ to: adminEmail_(), subject: 'New booking: ' + b.treatment + ' — ' + fmtWhen_(b.start), replyTo: b.email,
    htmlBody: '<p><b>' + esc_(b.name) + '</b> · ' + esc_(b.email) + ' · ' + esc_(b.phone) + '</p><p>' + esc_(b.treatment) + ', ' + fmtWhen_(b.start) +
      ' (' + b.id + ')</p><p><b>Notes:</b> ' + (esc_(b.notes) || '—') + '</p>' });
}

function sendReminders() {
  const sh = sheet_('Bookings'), rows = sh.getDataRange().getValues(), now = Date.now();
  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    if (row[COL['Status']] !== 'confirmed' || row[COL['Reminder sent']]) continue;
    const start = new Date(row[COL['Start']]).getTime();
    const hoursAway = (start - now) / 36e5;
    if (hoursAway > 0 && hoursAway <= 26) {
      MailApp.sendEmail({ to: row[COL['Email']], name: CONFIG.BUSINESS_NAME, replyTo: adminEmail_(), subject: 'See you soon — ' + fmtWhen_(new Date(start)),
        htmlBody: wrap_('<p>Hi ' + esc_(String(row[COL['Name']]).split(' ')[0]) + ',</p><p>A reminder of your <b>' + esc_(row[COL['Treatment']]) +
          '</b> on <b>' + fmtWhen_(new Date(start)) + '</b> at ' + esc_(CONFIG.ADDRESS) + '.</p><p>Reference ' + esc_(row[COL['Booking ID']]) + '.</p>') });
      sh.getRange(r + 1, COL['Reminder sent'] + 1).setValue(new Date());
    }
  }
}

// ---------- Stripe (optional) ----------
/** Every 10 min: confirm bookings whose Stripe checkout is paid; release unpaid holds. */
function checkPayments() {
  if (!CONFIG.REQUIRE_PAYMENT) return;
  const secret = PropertiesService.getScriptProperties().getProperty('STRIPE_SECRET_KEY');
  if (!secret) return;
  const sh = sheet_('Bookings'), rows = sh.getDataRange().getValues();
  const pending = {};
  for (let r = 1; r < rows.length; r++) if (rows[r][COL['Status']] === 'pending_payment') pending[rows[r][COL['Booking ID']]] = r;
  if (!Object.keys(pending).length) return;

  const since = Math.floor(Date.now() / 1000) - 2 * 86400;
  const res = UrlFetchApp.fetch('https://api.stripe.com/v1/checkout/sessions?limit=100&created[gte]=' + since,
    { headers: { Authorization: 'Bearer ' + secret }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) { Logger.log('Stripe error: ' + res.getContentText()); return; }
  const paid = {};
  JSON.parse(res.getContentText()).data.forEach(function (s) {
    if (s.payment_status === 'paid' && s.client_reference_id) paid[s.client_reference_id] = true;
  });

  Object.keys(pending).forEach(function (id) {
    const r = pending[id], row = rows[r];
    const cal = CalendarApp.getCalendarById(bookingsCalendarId_());
    const ev = cal.getEventById(row[COL['Event ID']]);
    if (paid[id]) {
      sh.getRange(r + 1, COL['Status'] + 1).setValue('confirmed');
      sh.getRange(r + 1, COL['Paid'] + 1).setValue('yes');
      if (ev) ev.setTitle(String(ev.getTitle()).replace('[HOLD] ', ''));
      sendConfirmation_({ id: id, token: row[COL['Token']], treatment: row[COL['Treatment']], start: new Date(row[COL['Start']]),
        end: new Date(row[COL['End']]), name: row[COL['Name']], email: row[COL['Email']], phone: String(row[COL['Phone']]), notes: row[COL['Notes for scratcher']] });
    } else if (Date.now() - new Date(row[COL['Created']]).getTime() > CONFIG.PAYMENT_HOLD_MIN * 6e4) {
      sh.getRange(r + 1, COL['Status'] + 1).setValue('expired_unpaid');
      if (ev) ev.deleteEvent();
      MailApp.sendEmail({ to: row[COL['Email']], name: CONFIG.BUSINESS_NAME, subject: 'Your held slot has been released',
        htmlBody: wrap_('<p>We didn’t receive payment, so your held slot has been released. You’re welcome to book again any time.</p>') });
    }
  });
}

// ---------- Cancellation ----------
function cancelPage_(id, token) {
  const t = HtmlService.createTemplate(
    '<div style="font-family:sans-serif;max-width:480px;margin:48px auto;text-align:center">' +
    '<h2 style="color:#E3241B">Cancel booking <?= id ?></h2>' +
    '<p id="msg">Are you sure you want to cancel?</p>' +
    '<button id="b" style="padding:12px 28px;border-radius:999px;border:0;background:#0A0A0A;color:#fff;font-weight:600;cursor:pointer">Yes, cancel it</button>' +
    '<script>document.getElementById("b").onclick=function(){this.disabled=true;' +
    'google.script.run.withSuccessHandler(function(m){document.getElementById("msg").textContent=m;document.getElementById("b").remove();})' +
    '.cancelBooking(<?!= JSON.stringify(id) ?>,<?!= JSON.stringify(token) ?>);};</script></div>');
  t.id = String(id || ''); t.token = String(token || '');
  return t.evaluate().setTitle('Cancel booking');
}

function cancelBooking(id, token) {
  const sh = sheet_('Bookings'), rows = sh.getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    if (row[COL['Booking ID']] !== id) continue;
    if (row[COL['Token']] !== token) return 'That link isn’t valid.';
    if (String(row[COL['Status']]).indexOf('cancel') === 0) return 'This booking is already cancelled.';
    if (new Date(row[COL['Start']]).getTime() - Date.now() < CONFIG.CANCEL_CUTOFF_HOURS * 36e5)
      return 'It’s too close to your appointment to cancel online — please reply to your confirmation email.';
    const ev = CalendarApp.getCalendarById(bookingsCalendarId_()).getEventById(row[COL['Event ID']]);
    if (ev) ev.deleteEvent();
    sh.getRange(r + 1, COL['Status'] + 1).setValue('cancelled_by_client');
    MailApp.sendEmail({ to: adminEmail_(), subject: 'Cancelled: ' + id + ' (' + row[COL['Name']] + ')',
      htmlBody: '<p>' + esc_(row[COL['Name']]) + ' cancelled ' + esc_(row[COL['Treatment']]) + ' on ' + fmtWhen_(new Date(row[COL['Start']])) +
        '.</p>' + (row[COL['Paid']] === 'yes' ? '<p><b>They paid — refund in Stripe if your policy allows.</b></p>' : '') });
    return 'Done — your booking is cancelled. We hope to see you another time.';
  }
  return 'We couldn’t find that booking.';
}

// ---------- Helpers ----------
function bookingsCalendarId_() {
  const id = PropertiesService.getScriptProperties().getProperty('CALENDAR_ID');
  if (!id) throw new Error('Run setup() first.');
  return id;
}
function sheet_(name) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Run setup() first.');
  return SpreadsheetApp.openById(id).getSheetByName(name);
}
function adminEmail_() { return CONFIG.ADMIN_EMAIL || Session.getEffectiveUser().getEmail(); }
function siteUrl_(path) { return (CONFIG.SITE_URL || '').replace(/\/$/, '') + '/' + path; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
function fmtWhen_(d) { return Utilities.formatDate(d, CONFIG.TIMEZONE, "EEEE d MMMM 'at' HH:mm"); }
function row_(k, v) { return '<tr><td style="padding:4px 16px 4px 0;color:#666">' + k + '</td><td style="padding:4px 0"><b>' + esc_(v) + '</b></td></tr>'; }
function wrap_(inner) {
  return '<div style="font-family:Helvetica,Arial,sans-serif;font-size:15px;line-height:1.6;color:#0A0A0A;max-width:560px">' +
    '<p style="font-family:Arial Black,Arial,sans-serif;font-size:22px;color:#E3241B;margin:0 0 16px">SCRATCH EMPORIUM</p>' + inner +
    '<p style="color:#666;font-size:13px;margin-top:24px">' + esc_(CONFIG.BUSINESS_NAME) + ' · ' + esc_(CONFIG.ADDRESS) + '</p></div>';
}
function icsBlob_(b) {
  const f = function (d) { return Utilities.formatDate(d, 'UTC', "yyyyMMdd'T'HHmmss'Z'"); };
  const ics = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Scratch Emporium//Bookings//EN', 'METHOD:PUBLISH', 'BEGIN:VEVENT',
    'UID:' + b.id + '@scratchemporium', 'DTSTAMP:' + f(new Date()), 'DTSTART:' + f(b.start), 'DTEND:' + f(b.end),
    'SUMMARY:' + CONFIG.BUSINESS_NAME + ' — ' + b.treatment, 'LOCATION:' + CONFIG.ADDRESS.replace(/,/g, '\\,'),
    'DESCRIPTION:Reference ' + b.id, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  return Utilities.newBlob(ics, 'text/calendar', 'scratch-emporium.ics');
}
