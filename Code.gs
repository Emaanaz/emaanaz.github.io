/**
 * Backend for Aman Sande's portfolio website (Google Apps Script).
 * - Saves page visits and contact messages in this Google Sheet
 * - Emails you when someone sends a message (reply goes straight to them)
 * - Serves the hidden admin panel (password checked here, not in the website)
 *
 * After any change: Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy.
 */
const OWNER_EMAIL = 'sandeaman03@gmail.com';
const ADMIN_PASSWORD = 'Aman@7869';

const VISIT_HEADERS = ['Time', 'Visitor ID', 'Page', 'Came from', 'Device', 'Browser', 'Screen', 'Language', 'Time zone', 'Name', 'Email'];
const MSG_HEADERS = ['Time', 'Visitor ID', 'Name', 'Email', 'Company', 'Message', 'Page', 'Read'];

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function clip_(v, n) { return String(v == null ? '' : v).slice(0, n); }

function doGet() { return out_({ ok: true, service: 'portfolio backend' }); }

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad request' }); }
  if (d.action === 'visit') return visit_(d);
  if (d.action === 'message') return message_(d);
  if (d.action === 'admin') return admin_(d);
  if (d.action === 'read') return markRead_(d);
  return out_({ ok: false, error: 'unknown action' });
}

function visit_(d) {
  sheet_('Visits', VISIT_HEADERS).appendRow([
    new Date(), clip_(d.vid, 40), clip_(d.page, 80), clip_(d.ref, 120), clip_(d.device, 20), clip_(d.browser, 20),
    clip_(d.screen, 20), clip_(d.lang, 20), clip_(d.tz, 60), clip_(d.name, 100), clip_(d.email, 150)
  ]);
  return out_({ ok: true });
}

function message_(d) {
  if (d.website) return out_({ ok: true }); // spam trap: real visitors never fill this hidden field
  const name = clip_(d.name, 100).trim(), email = clip_(d.email, 150).trim(), msg = clip_(d.message, 4000).trim();
  if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || msg.length < 5) return out_({ ok: false, error: 'invalid' });

  const cache = CacheService.getScriptCache(), key = 'm_' + clip_(d.vid, 40);
  const count = Number(cache.get(key) || 0);
  if (count >= 5) return out_({ ok: false, error: 'too many' }); // max 5 messages per visitor per hour
  cache.put(key, String(count + 1), 3600);

  sheet_('Messages', MSG_HEADERS).appendRow([new Date(), clip_(d.vid, 40), name, email, clip_(d.company, 120), msg, clip_(d.page, 80), '']);
  MailApp.sendEmail({
    to: OWNER_EMAIL,
    replyTo: email,
    name: 'Portfolio website',
    subject: 'New message from ' + name + (d.company ? ' (' + clip_(d.company, 120) + ')' : '') + ' — portfolio',
    body: 'Name: ' + name + '\nEmail: ' + email + '\nCompany: ' + (d.company || '—') + '\nPage: ' + (d.page || 'home') +
      '\n\n' + msg + '\n\n— Just reply to this mail to answer ' + name + ' directly.'
  });
  return out_({ ok: true });
}

function checkKey_(key) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 5) return 'locked'; // 5 wrong passwords → locked for 15 minutes
  if (key !== ADMIN_PASSWORD) { cache.put('fails', String(fails + 1), 900); return 'denied'; }
  return '';
}

function rows_(name, headers, limit) {
  const sh = sheet_(name, headers), last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - limit + 1);
  return sh.getRange(start, 1, last - start + 1, headers.length).getValues()
    .map(function (r, i) { return { r: r, row: start + i }; });
}

function admin_(d) {
  const bad = checkKey_(d.key);
  if (bad) return out_({ ok: false, error: bad });
  const visits = rows_('Visits', VISIT_HEADERS, 5000).map(function (x) {
    const r = x.r;
    return { time: r[0], vid: r[1], page: r[2], ref: r[3], device: r[4], browser: r[5], screen: r[6], lang: r[7], tz: r[8], name: r[9], email: r[10] };
  });
  const messages = rows_('Messages', MSG_HEADERS, 1000).map(function (x) {
    const r = x.r;
    return { row: x.row, time: r[0], vid: r[1], name: r[2], email: r[3], company: r[4], message: r[5], page: r[6], read: r[7] === 'Yes' };
  });
  return out_({ ok: true, visits: visits, messages: messages });
}

function markRead_(d) {
  const bad = checkKey_(d.key);
  if (bad) return out_({ ok: false, error: bad });
  const sh = sheet_('Messages', MSG_HEADERS), row = Number(d.row);
  if (row >= 2 && row <= sh.getLastRow()) sh.getRange(row, 8).setValue('Yes');
  return out_({ ok: true });
}

/** Run this once from the editor to create both sheets and give Gmail permission. */
function setup() {
  sheet_('Visits', VISIT_HEADERS);
  sheet_('Messages', MSG_HEADERS);
  MailApp.sendEmail(OWNER_EMAIL, 'Portfolio backend is connected', 'You will get a mail like this whenever someone messages you from your website.');
}

/** Optional daily summary mail. Triggers (clock icon) → Add trigger → dailySummary → Time-driven → Day timer. */
function dailySummary() {
  const since = new Date(Date.now() - 24 * 3600 * 1000);
  const v = rows_('Visits', VISIT_HEADERS, 5000).filter(function (x) { return x.r[0] >= since; });
  const m = rows_('Messages', MSG_HEADERS, 1000).filter(function (x) { return x.r[0] >= since; });
  if (!v.length && !m.length) return;
  const people = {};
  v.forEach(function (x) { people[x.r[1]] = true; });
  MailApp.sendEmail(OWNER_EMAIL,
    'Portfolio today: ' + v.length + ' views, ' + Object.keys(people).length + ' visitors, ' + m.length + ' messages',
    'In the last 24 hours your portfolio had ' + v.length + ' page views from ' + Object.keys(people).length +
    ' visitors and ' + m.length + ' new messages.\n\nOpen your website and tap the AS logo 5 times to open the admin panel.');
}
