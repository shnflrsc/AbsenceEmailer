/**
 * AbsenceEmailer
 * Scans an attendance sheet (row per scholar, column per date) and emails
 * scholars about new absences using a pre-written template.
 *
 * ALL settings live in Script Properties (Apps Script editor > Project Settings
 * > Script Properties). Run setupConfig() once to create every property with a
 * default value, then edit the values there. See CONFIG_DEFAULTS below for what
 * each one means.
 *
 * Value formats in Script Properties:
 *   - Lists (ABSENT_VALUES): comma-separated, e.g.  A, ABS, ABSENT
 *   - Yes/no (DRY_RUN): true or false
 *   - Numbers: plain digits
 *   - Multi-line text (BODY, SIGNATURE): type \n where a line break should go
 */

var CONFIG_DEFAULTS = {
  SPREADSHEET_ID: '',          // blank = the spreadsheet this script is attached to
  SHEET_NAME: 'Attendance',
  NOTIFIED_SHEET_NAME: 'Notified',

  HEADER_ROW: '1',             // row holding the dates
  FIRST_DATA_ROW: '2',         // first scholar row
  NAME_COL: '1',               // column A = 1
  EMAIL_COL: '2',              // column B = 2
  FIRST_DATE_COL: '3',         // dates start here (column C = 3)

  ABSENT_VALUES: 'A, ABS, ABSENT',   // case-insensitive
  SKIP_WEEKDAYS: 'FRI',        // days never emailed about (e.g. onsite days): MON,TUE,WED,THU,FRI,SAT,SUN; blank = none
  LOOKBACK_DAYS: '7',          // ignore absences older than this many days
  DATE_FORMAT: 'EEE, MMM d',   // e.g. "Tue, Oct 14"

  TRIGGER_HOUR: '8',           // hour of day for the daily run (0-23)
  DRY_RUN: 'true',             // true = log only; nothing sent or recorded
  MAX_EMAILS_PER_RUN: '50',

  SENDER_NAME: 'Scholars Program',
  REPLY_TO: '',
  CC: '',
  SIGNATURE: 'Best regards,\\nProgram Coordinator\\nScholars Program',

  SUBJECT: 'We missed you: attendance on {{dates}}',
  BODY:
    'Hi {{name}},\\n\\n' +
    'We hope you are doing well! Our attendance records show that you were ' +
    'marked absent on {{dates}}.\\n\\n' +
    'If this is a mistake, or if there is a reason you would like us to note ' +
    '(for example illness or an emergency), just reply to this email and we will ' +
    'update our records.\\n\\n' +
    'We understand that things come up. If anything is making it hard for you to ' +
    'attend, please reach out. We are happy to help you stay on track.\\n\\n' +
    'Thank you, and we look forward to seeing you at the next session!\\n\\n' +
    '{{signature}}'
};

var NUMBER_KEYS_ = ['HEADER_ROW', 'FIRST_DATA_ROW', 'NAME_COL', 'EMAIL_COL', 'FIRST_DATE_COL',
                    'LOOKBACK_DAYS', 'TRIGGER_HOUR', 'MAX_EMAILS_PER_RUN'];

/* ---------- Config (Script Properties) ---------- */

/** Creates any missing property with its default. Safe to re-run; never overwrites. */
function setupConfig() {
  var props = PropertiesService.getScriptProperties();
  var existing = props.getProperties();
  var missing = {};
  Object.keys(CONFIG_DEFAULTS).forEach(function (k) {
    if (!(k in existing)) missing[k] = CONFIG_DEFAULTS[k];
  });
  if (Object.keys(missing).length) props.setProperties(missing, false);
  return Object.keys(missing);
}

/** Reads, creates-if-missing, validates and converts all settings. */
function getConfig_() {
  setupConfig();
  var raw = PropertiesService.getScriptProperties().getProperties();
  var cfg = {};
  Object.keys(CONFIG_DEFAULTS).forEach(function (k) { cfg[k] = raw[k]; });

  NUMBER_KEYS_.forEach(function (k) {
    var n = Number(String(cfg[k]).trim());
    if (!isFinite(n) || cfg[k] === '' || n < 0) {
      throw new Error('Setting ' + k + ' must be a number, got "' + cfg[k] + '".');
    }
    cfg[k] = n;
  });
  if (cfg.TRIGGER_HOUR > 23) throw new Error('Setting TRIGGER_HOUR must be 0-23.');

  var dry = String(cfg.DRY_RUN).trim().toLowerCase();
  if (dry !== 'true' && dry !== 'false') {
    throw new Error('Setting DRY_RUN must be true or false, got "' + cfg.DRY_RUN + '".');
  }
  cfg.DRY_RUN = dry === 'true';

  cfg.ABSENT_VALUES = String(cfg.ABSENT_VALUES).split(',')
    .map(function (s) { return s.trim().toUpperCase(); })
    .filter(Boolean);
  if (!cfg.ABSENT_VALUES.length) throw new Error('Setting ABSENT_VALUES cannot be empty.');

  var dayNames = ['SUN', 'MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT'];
  cfg.SKIP_WEEKDAYS = String(cfg.SKIP_WEEKDAYS || '').split(',')
    .map(function (s) { return s.trim().toUpperCase().slice(0, 3); })
    .filter(Boolean)
    .map(function (s) {
      var i = dayNames.indexOf(s);
      if (i === -1) throw new Error('Setting SKIP_WEEKDAYS has an unknown day "' + s + '". Use MON, TUE, WED, THU, FRI, SAT, SUN.');
      return i;
    });

  ['SIGNATURE', 'BODY', 'SUBJECT'].forEach(function (k) {
    cfg[k] = String(cfg[k]).replace(/\\n/g, '\n');
  });
  ['SPREADSHEET_ID', 'SHEET_NAME', 'NOTIFIED_SHEET_NAME', 'DATE_FORMAT', 'SENDER_NAME',
   'REPLY_TO', 'CC'].forEach(function (k) { cfg[k] = String(cfg[k]).trim(); });
  return cfg;
}

/* ---------- Entry points ---------- */

/** Trigger entry point (time-driven triggers pass an event arg, so we ignore args). */
function checkAbsences() {
  runLocked_(false);
}

/** Logs what would be sent, regardless of the DRY_RUN setting. */
function testDryRun() {
  runLocked_(true);
}

function runLocked_(forceDry) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    console.warn('Another run is in progress; skipping.');
    return;
  }
  try {
    var cfg = getConfig_();
    if (forceDry) cfg.DRY_RUN = true;
    run_(cfg);
  } finally {
    lock.releaseLock();
  }
}

function run_(cfg) {
  var ss = getSpreadsheet_(cfg);
  var sheet = ss.getSheetByName(cfg.SHEET_NAME);
  if (!sheet) throw new Error('Sheet not found: "' + cfg.SHEET_NAME + '" (check SHEET_NAME).');

  var tz = ss.getSpreadsheetTimeZone();
  var values = sheet.getDataRange().getValues();
  var headers = values[cfg.HEADER_ROW - 1] || [];

  // Work with "yyyy-MM-dd" keys in the spreadsheet's time zone, so script/sheet zones can't disagree.
  var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var oldestKey = addDaysKey_(todayKey, -cfg.LOOKBACK_DAYS);
  var dateCols = [];
  for (var c = cfg.FIRST_DATE_COL - 1; c < headers.length; c++) {
    var key = headerToKey_(headers[c], tz, todayKey);
    if (!key || key > todayKey || key < oldestKey) continue;
    if (cfg.SKIP_WEEKDAYS.indexOf(weekdayOf_(key)) !== -1) continue; // e.g. onsite Fridays
    dateCols.push({ col: c, key: key });
  }

  var notified = getNotifiedSet_(ss, cfg);
  var sent = 0;
  var limit = Math.min(cfg.MAX_EMAILS_PER_RUN, MailApp.getRemainingDailyQuota());

  for (var r = cfg.FIRST_DATA_ROW - 1; r < values.length; r++) {
    if (sent >= limit) {
      console.warn('Email limit reached (' + limit + '); remaining scholars wait for next run.');
      break;
    }
    var row = values[r];
    var name = String(row[cfg.NAME_COL - 1] || '').trim();
    var email = String(row[cfg.EMAIL_COL - 1] || '').trim();
    if (!name || !validEmail_(email)) continue;

    var fresh = dateCols.filter(function (dc) {
      var cell = String(row[dc.col] || '').trim().toUpperCase();
      return cfg.ABSENT_VALUES.indexOf(cell) !== -1 && !notified[email.toLowerCase() + '|' + dc.key];
    });
    fresh = uniqueByKey_(fresh);
    if (!fresh.length) continue;

    var firstName = name.split(/\s+/)[0];
    var datesText = formatDates_(fresh.map(function (f) { return f.key; }), cfg.DATE_FORMAT);
    var htmlSig = isHtml_(cfg.SIGNATURE);
    var vars = {
      name: name,
      firstName: firstName,
      dates: datesText,
      signature: htmlSig ? htmlToText_(cfg.SIGNATURE) : cfg.SIGNATURE
    };
    var subject = fillTemplate_(cfg.SUBJECT, vars);
    var body = fillTemplate_(cfg.BODY, vars);

    // HTML signature: also send an HTML version (plain text stays as the fallback).
    var htmlBody = null;
    if (htmlSig) {
      htmlBody = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;color:#000">' +
        fillTemplate_(escapeHtml_(cfg.BODY).replace(/\n/g, '<br>'), {
          name: escapeHtml_(name),
          firstName: escapeHtml_(firstName),
          dates: escapeHtml_(datesText),
          signature: cfg.SIGNATURE
        }) + '</div>';
    }

    if (cfg.DRY_RUN) {
      console.log('[DRY RUN] To: ' + email + '\nSubject: ' + subject + '\n' + body +
        (htmlBody ? '\n[HTML version will be sent, ' + htmlBody.length + ' chars]' : ''));
      continue;
    }

    try {
      var opts = { name: cfg.SENDER_NAME };
      if (htmlBody) opts.htmlBody = htmlBody;
      if (cfg.REPLY_TO) opts.replyTo = cfg.REPLY_TO;
      if (cfg.CC) opts.cc = cfg.CC;
      MailApp.sendEmail(email, subject, body, opts);
    } catch (e) {
      console.error('Failed to email ' + email + ': ' + e); // not marked, retried next run
      continue;
    }
    sent++;
    fresh.forEach(function (f) { notified[email.toLowerCase() + '|' + f.key] = true; }); // same email on another row
    try {
      markNotified_(ss, cfg, name, email, fresh);
    } catch (e) {
      console.error('Email to ' + email + ' WAS SENT but recording it failed: ' + e +
        '. Add these date keys to the Notified sheet by hand to avoid a repeat: ' +
        fresh.map(function (f) { return f.key; }).join(', '));
    }
  }
  console.log('Done. Emails sent: ' + sent + (cfg.DRY_RUN ? ' (dry run)' : ''));
}

/* ---------- Template & formatting ---------- */

function fillTemplate_(tpl, vars) {
  return tpl.replace(/\{\{\s*(\w+)\s*\}\}/g, function (m, key) {
    return vars.hasOwnProperty(key) ? vars[key] : m;
  });
}

function formatDates_(keys, fmt) {
  var parts = keys.map(function (k) { return formatKey_(k, fmt); });
  if (parts.length <= 1) return parts.join('');
  return parts.slice(0, -1).join(', ') + ' and ' + parts[parts.length - 1];
}

/* ---------- HTML helpers ---------- */

function isHtml_(s) {
  return /<[a-z][\s\S]*>/i.test(s);
}

function escapeHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Rough plain-text version of an HTML snippet, for the email's text fallback. */
function htmlToText_(html) {
  return html
    .replace(/<\s*br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|tr|h\d)>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&#(\d+);/g, function (m, n) { return String.fromCodePoint(Number(n)); })
    .replace(/&#x([0-9a-f]+);/gi, function (m, n) { return String.fromCodePoint(parseInt(n, 16)); })
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&amp;/g, '&')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/* ---------- Date helpers (all dates are "yyyy-MM-dd" keys) ---------- */

var MONTH_NAMES_ = ['january', 'february', 'march', 'april', 'may', 'june', 'july',
                    'august', 'september', 'october', 'november', 'december'];

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

/** Returns "yyyy-MM-dd" if y/m/d is a real calendar date, else null. */
function makeKey_(y, m, d) {
  var dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
  return y + '-' + pad2_(m) + '-' + pad2_(d);
}

function addDaysKey_(key, n) {
  var p = key.split('-');
  var dt = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]) + n * 86400000);
  return dt.getUTCFullYear() + '-' + pad2_(dt.getUTCMonth() + 1) + '-' + pad2_(dt.getUTCDate());
}

/** Formats a key with a Utilities.formatDate pattern, independent of any time zone. */
function formatKey_(key, fmt) {
  var p = key.split('-');
  return Utilities.formatDate(new Date(Date.UTC(+p[0], +p[1] - 1, +p[2], 12)), 'GMT', fmt);
}

function monthNumber_(token) {
  var t = token.toLowerCase();
  if (t.length < 3) return 0;
  for (var i = 0; i < 12; i++) if (MONTH_NAMES_[i].indexOf(t) === 0) return i + 1;
  return 0;
}

/**
 * Turns a header cell into a "yyyy-MM-dd" key, or null if it is not a date.
 * Accepts real date cells and text like "OCT 14", "Oct 14, 2026", "14 Oct",
 * "10/14", "10/14/2026", "2026-10-14". Year-less text uses the current year
 * (previous year if that would be more than 31 days in the future).
 */
function headerToKey_(v, tz, todayKey) {
  if (v instanceof Date) return isNaN(v) ? null : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  if (typeof v !== 'string') return null;
  var t = v.trim().replace(/\s+/g, ' ');
  var m, mo, d, y = null;
  if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t))) return makeKey_(+m[1], +m[2], +m[3]);
  if ((m = /^(\d{1,2})\/(\d{1,2})(?:\/(\d{4}|\d{2}))?$/.exec(t))) {
    mo = +m[1]; d = +m[2];
    if (m[3]) y = m[3].length === 2 ? 2000 + Number(m[3]) : +m[3];
  } else if ((m = /^([a-z]{3,9})\.? (\d{1,2})(?:,? (\d{4}))?$/i.exec(t))) {
    mo = monthNumber_(m[1]); d = +m[2];
    if (m[3]) y = +m[3];
  } else if ((m = /^(\d{1,2}) ([a-z]{3,9})\.?(?:,? (\d{4}))?$/i.exec(t))) {
    d = +m[1]; mo = monthNumber_(m[2]);
    if (m[3]) y = +m[3];
  } else {
    return null;
  }
  if (!mo) return null;
  if (y !== null) return makeKey_(y, mo, d);
  // Year-less: pick last year, this year or next year, whichever is closest to today.
  var thisYear = +todayKey.slice(0, 4);
  var todayMs = dayMs_(todayKey);
  var best = null, bestDiff = Infinity;
  for (var yy = thisYear - 1; yy <= thisYear + 1; yy++) {
    var cand = makeKey_(yy, mo, d);
    if (!cand) continue;
    var diff = Math.abs(dayMs_(cand) - todayMs);
    if (diff < bestDiff) { best = cand; bestDiff = diff; }
  }
  return best;
}

/** 0 = Sunday ... 6 = Saturday, for a "yyyy-MM-dd" key. */
function weekdayOf_(key) {
  return new Date(dayMs_(key)).getUTCDay();
}

function dayMs_(key) {
  var p = key.split('-');
  return Date.UTC(+p[0], +p[1] - 1, +p[2]);
}

/** Keeps the first entry per date key, sorted by date. */
function uniqueByKey_(list) {
  var seen = {};
  return list.filter(function (x) {
    if (seen[x.key]) return false;
    seen[x.key] = true;
    return true;
  }).sort(function (a, b) { return a.key < b.key ? -1 : a.key > b.key ? 1 : 0; });
}

function validEmail_(e) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e);
}

/* ---------- Notified log (dedup) ---------- */

function getSpreadsheet_(cfg) {
  return cfg.SPREADSHEET_ID
    ? SpreadsheetApp.openById(cfg.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function getNotifiedSheet_(ss, cfg) {
  var sh = ss.getSheetByName(cfg.NOTIFIED_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(cfg.NOTIFIED_SHEET_NAME);
    sh.appendRow(['Timestamp', 'Name', 'Email', 'Date key']);
    sh.getRange('D:D').setNumberFormat('@'); // keep date keys as text, not auto-converted dates
    sh.hideSheet();
  }
  return sh;
}

function getNotifiedSet_(ss, cfg) {
  var sh = getNotifiedSheet_(ss, cfg);
  var set = {};
  var last = sh.getLastRow();
  if (last < 2) return set;
  var tz = ss.getSpreadsheetTimeZone();
  sh.getRange(2, 3, last - 1, 2).getValues().forEach(function (r) {
    // Sheets may have turned the key into a real date; normalize it back to yyyy-MM-dd.
    var key = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]).trim();
    set[String(r[0]).trim().toLowerCase() + '|' + key] = true;
  });
  return set;
}

function markNotified_(ss, cfg, name, email, fresh) {
  var sh = getNotifiedSheet_(ss, cfg);
  var now = new Date();
  var rows = fresh.map(function (f) { return [now, name, email.toLowerCase(), f.key]; });
  var start = sh.getLastRow() + 1;
  sh.getRange(start, 4, rows.length, 1).setNumberFormat('@');
  sh.getRange(start, 1, rows.length, 4).setValues(rows);
}

/* ---------- Ops ---------- */

/** Logs what the script sees in the sheet, step by step. Sends and records nothing. */
function diagnose() {
  var cfg = getConfig_();
  var ss = getSpreadsheet_(cfg);
  console.log('Spreadsheet: "' + ss.getName() + '"  |  tabs: ' +
    ss.getSheets().map(function (s) { return '"' + s.getName() + '"'; }).join(', '));
  var sheet = ss.getSheetByName(cfg.SHEET_NAME);
  if (!sheet) { console.log('PROBLEM: no tab named "' + cfg.SHEET_NAME + '" (check SHEET_NAME).'); return; }

  var tz = ss.getSpreadsheetTimeZone();
  var values = sheet.getDataRange().getValues();
  console.log('Tab "' + sheet.getName() + '" has ' + values.length + ' rows x ' +
    (values[0] ? values[0].length : 0) + ' columns. Today=' +
    Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd') + ', lookback=' + cfg.LOOKBACK_DAYS + ' days.');

  var headers = values[cfg.HEADER_ROW - 1];
  if (!headers) { console.log('PROBLEM: HEADER_ROW ' + cfg.HEADER_ROW + ' is past the end of the data.'); return; }
  var todayKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var oldestKey = addDaysKey_(todayKey, -cfg.LOOKBACK_DAYS);
  var usable = [];
  var keyByCol = {};
  for (var c = cfg.FIRST_DATE_COL - 1; c < headers.length; c++) {
    var h = headers[c];
    var k = headerToKey_(h, tz, todayKey);
    var note;
    if (!k) note = 'not a date';
    else {
      note = k > todayKey ? 'future (' + k + ')' : k < oldestKey ? 'too old (' + k + ')'
        : cfg.SKIP_WEEKDAYS.indexOf(weekdayOf_(k)) !== -1 ? 'skipped weekday (' + k + ')' : 'USABLE (' + k + ')';
      if (note.indexOf('USABLE') === 0) { usable.push(c); keyByCol[c] = k; }
    }
    console.log('Header col ' + (c + 1) + ': ' + JSON.stringify(h) + ' (' + typeof h + ') -> ' + note);
  }
  if (!usable.length) console.log('PROBLEM: no header date is inside the lookback window.');

  var notified = getNotifiedSet_(ss, cfg);
  var nk = Object.keys(notified);
  console.log('Notified log: ' + nk.length + ' keys loaded. Sample: ' + JSON.stringify(nk.slice(0, 5)));
  var nsh = getNotifiedSheet_(ss, cfg);
  if (nsh.getLastRow() > 1) {
    var sample = nsh.getRange(2, 3, 1, 2).getValues()[0];
    console.log('First Notified row raw values: ' + JSON.stringify(sample) +
      ' (types: ' + typeof sample[0] + ', ' + Object.prototype.toString.call(sample[1]) + ')');
  }

  for (var r = cfg.FIRST_DATA_ROW - 1; r < values.length; r++) {
    var row = values[r];
    var name = String(row[cfg.NAME_COL - 1] || '').trim();
    var email = String(row[cfg.EMAIL_COL - 1] || '').trim();
    console.log('Row ' + (r + 1) + ': name=' + JSON.stringify(name) + ' email=' + JSON.stringify(email) +
      (validEmail_(email) ? '' : '  <-- invalid/blank email, row is skipped') +
      (name ? '' : '  <-- blank name, row is skipped'));
    usable.forEach(function (c) {
      var cell = String(row[c] || '').trim();
      var isAbs = cfg.ABSENT_VALUES.indexOf(cell.toUpperCase()) !== -1;
      var lookup = email.toLowerCase() + '|' + keyByCol[c];
      console.log('   col ' + (c + 1) + ' = ' + JSON.stringify(cell) +
        (isAbs ? '  -> ABSENT, key ' + JSON.stringify(lookup) + (notified[lookup] ? ' = already notified' : ' = NEW (would be emailed)')
               : '  -> not in ABSENT_VALUES'));
    });
  }
}

function installTrigger() {
  var cfg = getConfig_();
  removeTriggers();
  ScriptApp.newTrigger('checkAbsences').timeBased().everyDays(1).atHour(cfg.TRIGGER_HOUR).create();
}

function removeTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'checkAbsences') ScriptApp.deleteTrigger(t);
  });
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Absence Emailer')
    .addItem('Dry run (preview in logs)', 'testDryRun')
    .addItem('Run now', 'checkAbsences')
    .addSeparator()
    .addItem('Install daily schedule', 'installTrigger')
    .addItem('Remove schedule', 'removeTriggers')
    .addToUi();
}
