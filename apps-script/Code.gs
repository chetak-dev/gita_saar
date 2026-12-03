// Gita Saar registration backend: Google Apps Script bound to the private "Admin Settings" spreadsheet.
// One-time setup: run setup(), then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
// setup() also starts an hourly safety job; normally the website asks for processing right after each registration.

// ========================= ADMIN SETTINGS =========================
// After any change here: Save, then Deploy > Manage deployments > ✏️ > Version: New version > Deploy.
const WHATSAPP_GROUP_LINK = 'https://chat.whatsapp.com/PASTE-INVITE-CODE-HERE';
const REGISTRATION_OPEN = true;
const ADMIN_SPREADSHEET_NAME = 'Admin Settings';
const TEAM_SPREADSHEET_NAME = 'Gita Saar Registrations 2k27';
// Shown in the confirmation email. Use 10-digit Indian mobile numbers.
const CONTACTS = [
  { name: 'Manikishore Das', phone: '8093038107' },
  { name: 'Sadhu Nitai Das', phone: '7978678028' },
];
// ==================================================================

const SHEET_BACKUP = 'All registrations (backup)';
const SHEET_TEAM = 'Registrations';
const TEAM_SHEET_PROPERTY = 'TEAM_SPREADSHEET_ID';
const TEAM_COPIED_PROPERTY = 'TEAM_COPIED_UP_TO_ROW';
const RECEIPTS_SENT_PROPERTY = 'RECEIPTS_SENT_UP_TO_ROW';
const BACKGROUND_JOB = 'processNewRegistrations';
const RECEIPTS_PER_RUN = 20;
const PROTECTION_NOTE = 'Filled in by the website';
const TIMESTAMP_FORMAT = 'dd/mm/yyyy hh:mm:ss';

const HEADERS = [
  'Timestamp', 'Full name', 'WhatsApp', 'Email', 'Gender', 'Age group',
  'Occupation', 'Address', 'Heard about us',
];
const COL = { name: 1, phone: 2, email: 3 };

const OPTIONS = {
  gender: { male: 'Male', female: 'Female' },
  ageGroup: {
    under18: 'Under 18', '18-25': '18–25', '26-35': '26–35', '36-50': '36–50', '51-65': '51–65', above65: 'Above 65',
  },
  occupation: {
    student: 'Student', professional: 'Working professional', business: 'Business',
    homemaker: 'Homemaker', retired: 'Retired', other: 'Other',
  },
  heardFrom: {
    whatsapp: 'WhatsApp', friend: 'Friend or family', temple: 'ISKCON temple or devotee',
    social: 'Facebook / Instagram', youtube: 'YouTube', poster: 'Poster or banner', other: 'Other',
  },
};

const WHATSAPP_GROUP_PATTERN = /^https:\/\/chat\.whatsapp\.com\/[A-Za-z0-9]+(\?[\w=&-]*)?$/;
// Keep in sync with EMAIL_PATTERN in assets/js/register.js; commas and semicolons would add extra recipients.
const EMAIL_PATTERN = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/;

const RECEIPT_TEXT = {
  subject: 'Your Gita Saar registration is confirmed',
  greeting: 'Hare Krishna, {name}!',
  intro: 'Your registration for Gita Saar is confirmed. Please keep this email as your receipt.',
  whatsapp: 'WhatsApp number',
  course: 'Course',
  courseValue: 'Bhagavad Gita, 18 chapters in 18 days · Online · in Odia',
  starts: 'Starts',
  startsValue: '18 January 2027',
  next: 'The class link and daily timing will be shared in the WhatsApp group.',
  join: 'Join the WhatsApp group',
  contact: 'Questions? Call or WhatsApp:',
  signature: 'ISKCON Brahmapur',
};

function doPost(e) {
  try {
    const params = (e && e.parameter) || {};
    // Sent by the website after a successful registration: copy to the team sheet and email the receipt.
    if (params.action === 'process') {
      processNewRegistrations();
      return json_({ ok: true });
    }
    // Hidden honeypot field: humans never fill it, bots usually do.
    if (params.website) return json_({ ok: true, whatsappUrl: null });
    if (!REGISTRATION_OPEN) return json_({ ok: false, error: 'closed' });

    const result = validate_(params);
    if (result.errors.length) return json_({ ok: false, error: 'validation', fields: result.errors });

    // Only the private backup is written here; processNewRegistrations copies rows to the team sheet.
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let row;
    try {
      const backup = getBackupSheet_();
      const taken = takenField_(backup, result.data);
      if (taken) return json_({ ok: false, error: 'duplicate', field: taken });
      row = toRow_(result.data);
      backup.appendRow(row);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true, whatsappUrl: whatsappUrl_() });
  } catch (error) {
    console.error(error);
    return json_({ ok: false, error: 'server' });
  }
}

// Open the web app URL in a browser to check the deployment: it should show {"ok":true,...}.
function doGet() {
  return json_({ ok: true, open: REGISTRATION_OPEN });
}

// Safe to run again at any time: it creates what is missing and copies back into the
// team sheet any registration that was deleted there by mistake.
function setup() {
  const admin = SpreadsheetApp.getActiveSpreadsheet();
  admin.setSpreadsheetTimeZone('Asia/Kolkata');
  admin.rename(ADMIN_SPREADSHEET_NAME);

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let team;
  try {
    const backup = getBackupSheet_();
    const properties = PropertiesService.getScriptProperties();
    const teamId = properties.getProperty(TEAM_SHEET_PROPERTY);
    if (teamId) {
      team = SpreadsheetApp.openById(teamId);
    } else {
      team = SpreadsheetApp.create(TEAM_SPREADSHEET_NAME);
      team.getSheets()[0].setName(SHEET_TEAM);
      properties.setProperty(TEAM_SHEET_PROPERTY, team.getId());
    }
    team.setSpreadsheetTimeZone('Asia/Kolkata');
    team.rename(TEAM_SPREADSHEET_NAME);
    const teamSheet = getOrCreateTab_(team, SHEET_TEAM);
    formatTimestamps_(backup);
    formatTimestamps_(teamSheet);
    copyMissingRows_(backup, teamSheet);
    properties.setProperty(TEAM_COPIED_PROPERTY, String(backup.getLastRow()));
    if (!properties.getProperty(RECEIPTS_SENT_PROPERTY)) {
      properties.setProperty(RECEIPTS_SENT_PROPERTY, String(backup.getLastRow()));
    }
    protectWebsiteColumns_(teamSheet);
  } finally {
    lock.releaseLock();
  }

  // Replace any older schedule (e.g. every minute) with one hourly safety run.
  ScriptApp.getProjectTriggers()
    .filter(function (trigger) { return trigger.getHandlerFunction() === BACKGROUND_JOB; })
    .forEach(function (trigger) { ScriptApp.deleteTrigger(trigger); });
  ScriptApp.newTrigger(BACKGROUND_JOB).timeBased().everyHours(1).create();
  console.log('Share ONLY this sheet with your team: ' + team.getUrl());
}

// Runs right after each registration (requested by the website) and hourly as a safety net:
// copies new registrations to the team sheet, then emails receipts.
function processNewRegistrations() {
  const backup = getBackupSheet_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    copyNewRowsToTeam_(backup);
  } finally {
    lock.releaseLock();
  }
  sendReceipts_(backup);
}

function copyNewRowsToTeam_(backup) {
  const properties = PropertiesService.getScriptProperties();
  const teamId = properties.getProperty(TEAM_SHEET_PROPERTY);
  const copiedUpTo = Number(properties.getProperty(TEAM_COPIED_PROPERTY)) || 1;
  const lastRow = backup.getLastRow();
  if (!teamId || lastRow <= copiedUpTo) return;
  const rows = backup.getRange(copiedUpTo + 1, 1, lastRow - copiedUpTo, HEADERS.length).getValues();
  const team = getOrCreateTab_(SpreadsheetApp.openById(teamId), SHEET_TEAM);
  team.getRange(team.getLastRow() + 1, 1, rows.length, HEADERS.length)
    .setValues(rows.map(function (row) { return row.map(safeCell_); }));
  properties.setProperty(TEAM_COPIED_PROPERTY, String(lastRow));
}

// Free Gmail sending allows about 100 emails a day; unsent receipts wait for the next run.
function sendReceipts_(backup) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(0)) return;
  try {
    const properties = PropertiesService.getScriptProperties();
    const sentUpTo = Number(properties.getProperty(RECEIPTS_SENT_PROPERTY)) || 1;
    const count = Math.min(backup.getLastRow() - sentUpTo, RECEIPTS_PER_RUN);
    if (count <= 0) return;
    const rows = backup.getRange(sentUpTo + 1, 1, count, HEADERS.length).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (MailApp.getRemainingDailyQuota() < 1) return;
      try {
        MailApp.sendEmail(receiptEmail_(rows[i]));
      } catch (error) {
        console.error('Receipt not sent to ' + rows[i][COL.email] + ': ' + error);
      }
      properties.setProperty(RECEIPTS_SENT_PROPERTY, String(sentUpTo + i + 1));
    }
  } finally {
    lock.releaseLock();
  }
}

function receiptEmail_(row) {
  const text = RECEIPT_TEXT;
  const greeting = text.greeting.replace('{name}', plain_(row[COL.name]));
  const details = [
    [text.whatsapp, plain_(row[COL.phone])],
    [text.course, text.courseValue],
    [text.starts, text.startsValue],
  ];
  const link = whatsappUrl_();
  const contacts = CONTACTS.map(function (c) {
    const digits = String(c.phone).replace(/\D/g, '').slice(-10);
    return { name: c.name, digits: digits, display: '+91 ' + digits.slice(0, 5) + ' ' + digits.slice(5) };
  }).filter(function (c) { return /^[6-9]\d{9}$/.test(c.digits); });

  const htmlRows = details.map(function (pair) {
    return '<tr><td style="padding:6px 16px 6px 0;color:#666">' + escapeHtml_(pair[0]) + '</td>' +
      '<td style="padding:6px 0;font-weight:600">' + escapeHtml_(pair[1]) + '</td></tr>';
  }).join('');
  const htmlBody = '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;color:#222;max-width:520px">' +
    '<p style="font-size:18px;font-weight:700;margin:0 0 8px">' + escapeHtml_(greeting) + '</p>' +
    '<p>' + escapeHtml_(text.intro) + '</p>' +
    '<table style="border-collapse:collapse;margin:12px 0">' + htmlRows + '</table>' +
    '<p>' + escapeHtml_(text.next) + '</p>' +
    (link ? '<p><a href="' + escapeHtml_(link) + '" style="display:inline-block;background:#25d366;color:#fff;' +
      'padding:10px 18px;border-radius:6px;text-decoration:none;font-weight:700">' + escapeHtml_(text.join) + '</a></p>' : '') +
    (contacts.length ? '<p style="margin-top:20px">' + escapeHtml_(text.contact) + '<br>' + contacts.map(function (c) {
      return escapeHtml_(c.name) + ': <a href="tel:+91' + c.digits + '">' + escapeHtml_(c.display) + '</a> · ' +
        '<a href="https://wa.me/91' + c.digits + '">WhatsApp</a>';
    }).join('<br>') + '</p>' : '') +
    '<p style="margin-top:20px">' + escapeHtml_(text.signature) + '</p></div>';
  const body = [greeting, '', text.intro, '']
    .concat(details.map(function (pair) { return pair[0] + ': ' + pair[1]; }))
    .concat(['', text.next].concat(link ? [text.join + ': ' + link] : []))
    .concat(contacts.length ? [''].concat([text.contact], contacts.map(function (c) { return c.name + ': ' + c.display; })) : [])
    .concat(['', text.signature])
    .join('\n');

  return {
    to: plain_(row[COL.email]),
    subject: text.subject,
    name: 'Gita Saar · ISKCON Brahmapur',
    body: body,
    htmlBody: htmlBody,
  };
}

function whatsappUrl_() {
  const link = String(WHATSAPP_GROUP_LINK).trim();
  return WHATSAPP_GROUP_PATTERN.test(link) ? link : null;
}

// The backup tab lives in the private admin spreadsheet and is never shared with the team.
function getBackupSheet_() {
  const admin = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = admin.getSheetByName(SHEET_BACKUP);
  if (!sheet) {
    const tabs = admin.getSheets();
    const blankFirstTab = tabs.length === 1 && tabs[0].getLastRow() === 0 ? tabs[0] : null;
    sheet = blankFirstTab ? blankFirstTab.setName(SHEET_BACKUP) : admin.insertSheet(SHEET_BACKUP);
  }
  ensureHeaders_(sheet);
  return sheet;
}

function getOrCreateTab_(spreadsheet, name) {
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  ensureHeaders_(sheet);
  return sheet;
}

// Also refreshes the header of a sheet that has no registrations yet.
function ensureHeaders_(sheet) {
  if (sheet.getLastRow() > 1) return;
  if (sheet.getLastColumn() > 0) sheet.getRange(1, 1, 1, sheet.getLastColumn()).clearContent();
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sheet.setFrozenRows(1);
  formatTimestamps_(sheet);
}

// Same date-time format in both sheets, so the team sheet shows the timestamp exactly as the backup.
function formatTimestamps_(sheet) {
  sheet.getRange('A2:A').setNumberFormat(TIMESTAMP_FORMAT);
}

function rowsOf_(sheet) {
  const lastRow = sheet.getLastRow();
  return lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
}

// Sheets hide the leading apostrophe that safeCell_ adds; strip it in case it is returned.
function plain_(cell) {
  return String(cell).replace(/^'/, '').trim();
}

function copyMissingRows_(from, to) {
  const existing = {};
  rowsOf_(to).forEach(function (row) { existing[plain_(row[COL.phone])] = true; });
  const missing = rowsOf_(from).filter(function (row) { return !existing[plain_(row[COL.phone])]; });
  if (missing.length) {
    to.getRange(to.getLastRow() + 1, 1, missing.length, HEADERS.length)
      .setValues(missing.map(function (row) { return row.map(safeCell_); }));
  }
}

// Every column is filled in by the website, so the team can read but not change them.
function protectWebsiteColumns_(sheet) {
  const lastDataColumn = String.fromCharCode(64 + HEADERS.length);
  const range = sheet.getRange('A:' + lastDataColumn);
  const existing = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)
    .filter(function (protection) { return protection.getDescription() === PROTECTION_NOTE; })[0];
  if (existing) {
    existing.setRange(range);
    return;
  }
  const protection = range.protect().setDescription(PROTECTION_NOTE);
  protection.removeEditors(protection.getEditors());
  if (protection.canDomainEdit()) protection.setDomainEdit(false);
}

function validate_(params) {
  const text = function (name) {
    return String(params[name] || '').replace(/\s+/g, ' ').trim();
  };
  const data = {
    name: text('name'),
    gender: text('gender'),
    ageGroup: text('ageGroup'),
    occupation: text('occupation'),
    phone: normalizePhone_(params.phone),
    email: text('email').toLowerCase(),
    address: text('address'),
    heardFrom: text('heardFrom'),
  };

  const errors = [];
  if (data.name.length < 2 || data.name.length > 80) errors.push('name');
  if (!hasOption_('gender', data.gender)) errors.push('gender');
  if (!hasOption_('ageGroup', data.ageGroup)) errors.push('ageGroup');
  if (!hasOption_('occupation', data.occupation)) errors.push('occupation');
  if (!data.phone) errors.push('phone');
  if (data.email.length > 120 || !EMAIL_PATTERN.test(data.email)) errors.push('email');
  if (data.address.length < 3 || data.address.length > 200) errors.push('address');
  if (!hasOption_('heardFrom', data.heardFrom)) errors.push('heardFrom');
  return { data: data, errors: errors };
}

function hasOption_(group, value) {
  return Object.prototype.hasOwnProperty.call(OPTIONS[group], value);
}

// Keep in sync with normalizePhone in assets/js/register.js.
function normalizePhone_(raw) {
  const text = String(raw || '').trim();
  const digits = text.replace(/\D/g, '');
  if (text.charAt(0) === '+' && text.indexOf('+91') !== 0) {
    return /^\d{8,15}$/.test(digits) ? '+' + digits : '';
  }
  let local = digits;
  if (local.length === 12 && local.indexOf('91') === 0) local = local.slice(2);
  else if (local.length === 11 && local.charAt(0) === '0') local = local.slice(1);
  return /^[6-9]\d{9}$/.test(local) ? '+91' + local : '';
}

// One registration per WhatsApp number and one per email address. Reads only those columns, for speed.
function takenField_(sheet, data) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const values = sheet.getRange(2, COL.phone + 1, lastRow - 1, COL.email - COL.phone + 1).getValues();
  const emailOffset = COL.email - COL.phone;
  if (values.some(function (row) { return plain_(row[0]) === data.phone; })) return 'phone';
  if (values.some(function (row) { return plain_(row[emailOffset]).toLowerCase() === data.email; })) return 'email';
  return null;
}

function toRow_(data) {
  const row = [
    new Date(),
    data.name,
    data.phone,
    data.email,
    OPTIONS.gender[data.gender],
    OPTIONS.ageGroup[data.ageGroup],
    OPTIONS.occupation[data.occupation],
    data.address,
    OPTIONS.heardFrom[data.heardFrom],
  ];
  return row.map(safeCell_);
}

// Stop text such as "=IMPORTXML(...)" or "+91..." from being run as a spreadsheet formula.
function safeCell_(cell) {
  return typeof cell === 'string' && /^[=+\-@\t\r]/.test(cell) ? "'" + cell : cell;
}

function escapeHtml_(text) {
  return String(text).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

function json_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}
