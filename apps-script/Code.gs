// Gita Saar registration backend: Google Apps Script bound to the private "Admin Settings" spreadsheet.
// One-time setup: run setup(), then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
// setup() also starts a 1-minute background job that copies new rows to the team sheet and emails receipts.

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
const NEXT_NUMBER_PROPERTY = 'NEXT_REGISTRATION_NUMBER';
const TEAM_COPIED_PROPERTY = 'TEAM_COPIED_UP_TO_ROW';
const RECEIPTS_SENT_PROPERTY = 'RECEIPTS_SENT_UP_TO_ROW';
const BACKGROUND_JOB = 'processNewRegistrations';
const RECEIPTS_PER_RUN = 20;
const PROTECTION_NOTE = 'Filled in by the website';

const HEADERS = [
  'Registration no.', 'Timestamp', 'Full name', 'WhatsApp', 'WhatsApp chat link', 'Email', 'Gender', 'Age group',
  'Occupation', 'Address', 'Heard about us', 'Page language',
  'Follow-up status', 'Follow-up notes',
];
const COL = { number: 0, name: 2, phone: 3, email: 5, lang: 11 };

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
  lang: { en: 'English', hi: 'Hindi', or: 'Odia' },
};

const WHATSAPP_GROUP_PATTERN = /^https:\/\/chat\.whatsapp\.com\/[A-Za-z0-9]+(\?[\w=&-]*)?$/;
// Keep in sync with EMAIL_PATTERN in assets/js/register.js; commas and semicolons would add extra recipients.
const EMAIL_PATTERN = /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/;

const RECEIPT_TEXT = {
  en: {
    subject: 'Your Gita Saar registration is confirmed',
    greeting: 'Hare Krishna, {name}!',
    intro: 'Your registration for Gita Saar is confirmed. Please keep this email as your receipt.',
    number: 'Registration no.',
    whatsapp: 'WhatsApp number',
    course: 'Course',
    courseValue: 'Bhagavad Gita, 18 chapters in 18 days · Online · in Odia',
    starts: 'Starts',
    startsValue: '18 January 2027',
    next: 'The class link and daily timing will be shared in the WhatsApp group.',
    join: 'Join the WhatsApp group',
    contact: 'Questions? Call or WhatsApp:',
    signature: 'ISKCON Brahmapur',
  },
  hi: {
    subject: 'गीता सार में आपका पंजीकरण पक्का हो गया',
    greeting: 'हरे कृष्ण, {name}!',
    intro: 'गीता सार के लिए आपका पंजीकरण पक्का हो गया है। कृपया इस ईमेल को अपनी रसीद के रूप में रखें।',
    number: 'पंजीकरण संख्या',
    whatsapp: 'व्हाट्सऐप नंबर',
    course: 'पाठ्यक्रम',
    courseValue: 'श्रीमद्भगवद्गीता, 18 दिनों में 18 अध्याय · ऑनलाइन · ओड़िया में',
    starts: 'शुरुआत',
    startsValue: '18 जनवरी 2027',
    next: 'कक्षा का लिंक और रोज़ का समय व्हाट्सऐप समूह में बताया जाएगा।',
    join: 'व्हाट्सऐप समूह से जुड़ें',
    contact: 'कोई प्रश्न? कॉल या व्हाट्सऐप करें:',
    signature: 'इस्कॉन ब्रह्मपुर',
  },
  or: {
    subject: 'ଗୀତା ସାରରେ ଆପଣଙ୍କ ପଞ୍ଜୀକରଣ ନିଶ୍ଚିତ ହେଲା',
    greeting: 'ହରେ କୃଷ୍ଣ, {name}!',
    intro: 'ଗୀତା ସାର ପାଇଁ ଆପଣଙ୍କ ପଞ୍ଜୀକରଣ ନିଶ୍ଚିତ ହୋଇଛି। ଦୟାକରି ଏହି ଇମେଲକୁ ଆପଣଙ୍କ ରସିଦ ଭାବେ ରଖନ୍ତୁ।',
    number: 'ପଞ୍ଜୀକରଣ ସଂଖ୍ୟା',
    whatsapp: 'ହ୍ୱାଟସଆପ ନମ୍ବର',
    course: 'ପାଠ୍ୟକ୍ରମ',
    courseValue: 'ଶ୍ରୀମଦ୍ଭଗବଦ୍ଗୀତା, 18 ଦିନରେ 18 ଅଧ୍ୟାୟ · ଅନଲାଇନ · ଓଡ଼ିଆରେ',
    starts: 'ଆରମ୍ଭ',
    startsValue: '18 ଜାନୁଆରୀ 2027',
    next: 'କ୍ଲାସ ଲିଙ୍କ ଓ ଦୈନିକ ସମୟ ହ୍ୱାଟସଆପ ଗ୍ରୁପରେ ଜଣାଇ ଦିଆଯିବ।',
    join: 'ହ୍ୱାଟସଆପ ଗ୍ରୁପରେ ଯୋଗ ଦିଅନ୍ତୁ',
    contact: 'କିଛି ପ୍ରଶ୍ନ? କଲ୍ କିମ୍ବା ହ୍ୱାଟସଆପ କରନ୍ତୁ:',
    signature: 'ଇସ୍କନ୍ ବ୍ରହ୍ମପୁର',
  },
};

function doPost(e) {
  try {
    const params = (e && e.parameter) || {};
    // Hidden honeypot field: humans never fill it, bots usually do.
    if (params.website) return json_({ ok: true, whatsappUrl: null });
    if (!REGISTRATION_OPEN) return json_({ ok: false, error: 'closed' });

    const result = validate_(params);
    if (result.errors.length) return json_({ ok: false, error: 'validation', fields: result.errors });

    // Only the private backup is written here; the background job copies rows to the team sheet.
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let row;
    try {
      const backup = getBackupSheet_();
      const taken = takenField_(backup, result.data);
      if (taken) return json_({ ok: false, error: 'duplicate', field: taken });
      row = toRow_(nextRegistrationNumber_(), result.data);
      backup.appendRow(row);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true, registrationNo: row[COL.number], whatsappUrl: whatsappUrl_() });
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
      team.setSpreadsheetTimeZone('Asia/Kolkata');
      team.getSheets()[0].setName(SHEET_TEAM);
      properties.setProperty(TEAM_SHEET_PROPERTY, team.getId());
    }
    team.rename(TEAM_SPREADSHEET_NAME);
    const teamSheet = getOrCreateTab_(team, SHEET_TEAM);
    copyMissingRows_(backup, teamSheet);
    properties.setProperty(TEAM_COPIED_PROPERTY, String(backup.getLastRow()));
    if (!properties.getProperty(RECEIPTS_SENT_PROPERTY)) {
      properties.setProperty(RECEIPTS_SENT_PROPERTY, String(backup.getLastRow()));
    }
    protectWebsiteColumns_(teamSheet);
  } finally {
    lock.releaseLock();
  }

  const hasJob = ScriptApp.getProjectTriggers()
    .some(function (trigger) { return trigger.getHandlerFunction() === BACKGROUND_JOB; });
  if (!hasJob) ScriptApp.newTrigger(BACKGROUND_JOB).timeBased().everyMinutes(1).create();
  console.log('Share ONLY this sheet with your team: ' + team.getUrl());
}

// Background job (every minute): copy new registrations to the team sheet, then email receipts.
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
        console.error('Receipt not sent for ' + rows[i][COL.number] + ': ' + error);
      }
      properties.setProperty(RECEIPTS_SENT_PROPERTY, String(sentUpTo + i + 1));
    }
  } finally {
    lock.releaseLock();
  }
}

function receiptEmail_(row) {
  const lang = Object.keys(OPTIONS.lang).filter(function (code) { return OPTIONS.lang[code] === row[COL.lang]; })[0] || 'en';
  const text = RECEIPT_TEXT[lang];
  const number = plain_(row[COL.number]);
  const greeting = text.greeting.replace('{name}', plain_(row[COL.name]));
  const details = [
    [text.number, number],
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
    subject: text.subject + ' (' + number + ')',
    name: 'Gita Saar · ISKCON Brahmapur',
    body: body,
    htmlBody: htmlBody,
  };
}

function nextRegistrationNumber_() {
  const properties = PropertiesService.getScriptProperties();
  const next = Number(properties.getProperty(NEXT_NUMBER_PROPERTY)) || 1;
  properties.setProperty(NEXT_NUMBER_PROPERTY, String(next + 1));
  return 'GS-' + String(next).padStart(4, '0');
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
  rowsOf_(to).forEach(function (row) { existing[plain_(row[COL.number])] = true; });
  const missing = rowsOf_(from).filter(function (row) { return !existing[plain_(row[COL.number])]; });
  if (missing.length) {
    to.getRange(to.getLastRow() + 1, 1, missing.length, HEADERS.length)
      .setValues(missing.map(function (row) { return row.map(safeCell_); }));
  }
}

// The team may edit only the follow-up columns; everything the website filled in stays as submitted.
function protectWebsiteColumns_(sheet) {
  const lastDataColumn = String.fromCharCode(64 + HEADERS.length - 2);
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
    lang: hasOption_('lang', text('lang')) ? text('lang') : 'en',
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

function toRow_(number, data) {
  const row = [
    number,
    new Date(),
    data.name,
    data.phone,
    'https://wa.me/' + data.phone.slice(1),
    data.email,
    OPTIONS.gender[data.gender],
    OPTIONS.ageGroup[data.ageGroup],
    OPTIONS.occupation[data.occupation],
    data.address,
    OPTIONS.heardFrom[data.heardFrom],
    OPTIONS.lang[data.lang],
    '',
    '',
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
