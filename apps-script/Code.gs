// Gita Saar registration backend: Google Apps Script bound to the private "Admin Settings" spreadsheet.
// One-time setup: run setup(), then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

// ========================= ADMIN SETTINGS =========================
// After any change here: Save, then Deploy > Manage deployments > ✏️ > Version: New version > Deploy.
const WHATSAPP_GROUP_LINK = 'https://chat.whatsapp.com/PASTE-INVITE-CODE-HERE';
const REGISTRATION_OPEN = true;
const ADMIN_SPREADSHEET_NAME = 'Admin Settings';
const TEAM_SPREADSHEET_NAME = 'Gita Saar Registrations 2k27';
// ==================================================================

const SHEET_BACKUP = 'All registrations (backup)';
const SHEET_TEAM = 'Registrations';
const LEGACY_TABS = ['Registrations', 'Registrations (moved to team sheet)'];
const TEAM_SHEET_PROPERTY = 'TEAM_SPREADSHEET_ID';
const PROTECTION_NOTE = 'Filled in by the website';

const HEADERS = [
  'Timestamp', 'Full name', 'WhatsApp', 'WhatsApp chat link', 'Gender', 'Age group', 'Occupation',
  'Email', 'Address', 'City / Town', 'PIN code', 'Heard about us', 'Page language', 'Consent',
  'Follow-up status', 'Follow-up notes',
];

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

function doPost(e) {
  try {
    const params = (e && e.parameter) || {};
    // Hidden honeypot field: humans never fill it, bots usually do.
    if (params.website) return json_({ ok: true, whatsappUrl: null });
    if (!REGISTRATION_OPEN) return json_({ ok: false, error: 'closed' });

    const result = validate_(params);
    if (result.errors.length) return json_({ ok: false, error: 'validation', fields: result.errors });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let duplicate = false;
    try {
      const backup = getBackupSheet_();
      duplicate = isDuplicate_(backup, result.data);
      if (!duplicate) {
        const row = toRow_(result.data);
        backup.appendRow(row);
        appendToTeamSheet_(row);
      }
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true, duplicate: duplicate, whatsappUrl: whatsappUrl_() });
  } catch (error) {
    console.error(error);
    return json_({ ok: false, error: 'server' });
  }
}

// Open the web app URL in a browser to check the deployment: it should show {"ok":true,...}.
function doGet() {
  return json_({ ok: true, open: REGISTRATION_OPEN });
}

// Safe to run again at any time: it creates what is missing, merges both sheets and
// copies back into the team sheet any registration that was deleted there by mistake.
function setup() {
  const admin = SpreadsheetApp.getActiveSpreadsheet();
  admin.setSpreadsheetTimeZone('Asia/Kolkata');
  admin.rename(ADMIN_SPREADSHEET_NAME);
  const backup = getBackupSheet_();

  const oldSettings = admin.getSheetByName('Settings');
  if (oldSettings) oldSettings.setName('Settings (old, now in Code.gs)');

  const properties = PropertiesService.getScriptProperties();
  const teamId = properties.getProperty(TEAM_SHEET_PROPERTY);
  let team;
  if (teamId) {
    team = SpreadsheetApp.openById(teamId);
    copyMissingRows_(getOrCreateTab_(team, SHEET_TEAM), backup);
  } else {
    team = SpreadsheetApp.create(TEAM_SPREADSHEET_NAME);
    team.setSpreadsheetTimeZone('Asia/Kolkata');
    team.getSheets()[0].setName(SHEET_TEAM);
    properties.setProperty(TEAM_SHEET_PROPERTY, team.getId());
  }
  team.rename(TEAM_SPREADSHEET_NAME);
  const teamSheet = getOrCreateTab_(team, SHEET_TEAM);
  copyMissingRows_(backup, teamSheet);
  protectWebsiteColumns_(teamSheet);
  console.log('Share ONLY this sheet with your team: ' + team.getUrl());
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
    const legacy = LEGACY_TABS.map(function (name) { return admin.getSheetByName(name); }).filter(Boolean)[0];
    sheet = legacy ? legacy.setName(SHEET_BACKUP) : admin.insertSheet(SHEET_BACKUP);
  }
  ensureHeaders_(sheet);
  return sheet;
}

function appendToTeamSheet_(row) {
  const teamId = PropertiesService.getScriptProperties().getProperty(TEAM_SHEET_PROPERTY);
  if (!teamId) return;
  try {
    getOrCreateTab_(SpreadsheetApp.openById(teamId), SHEET_TEAM).appendRow(row);
  } catch (error) {
    console.error('Saved in the backup, but could not copy to the team sheet: ' + error);
  }
}

function getOrCreateTab_(spreadsheet, name) {
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  ensureHeaders_(sheet);
  return sheet;
}

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() > 0) return;
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function rowsOf_(sheet) {
  const lastRow = sheet.getLastRow();
  return lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
}

// One person = same WhatsApp number + same name (family members may share a number).
function rowKey_(row) {
  return String(row[2]).replace(/^'/, '') + '|' + String(row[1]).replace(/^'/, '').trim().toLowerCase();
}

function copyMissingRows_(from, to) {
  const existing = {};
  rowsOf_(to).forEach(function (row) { existing[rowKey_(row)] = true; });
  const missing = rowsOf_(from).filter(function (row) { return !existing[rowKey_(row)]; });
  if (missing.length) {
    to.getRange(to.getLastRow() + 1, 1, missing.length, HEADERS.length)
      .setValues(missing.map(function (row) { return row.map(safeCell_); }));
  }
}

// The team may edit only the follow-up columns; everything the website filled in stays as submitted.
function protectWebsiteColumns_(sheet) {
  const alreadyProtected = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)
    .some(function (protection) { return protection.getDescription() === PROTECTION_NOTE; });
  if (alreadyProtected) return;
  const lastDataColumn = String.fromCharCode(64 + HEADERS.length - 2);
  const protection = sheet.getRange('A:' + lastDataColumn).protect().setDescription(PROTECTION_NOTE);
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
    email: text('email'),
    address: text('address'),
    city: text('city'),
    pin: text('pin'),
    heardFrom: text('heardFrom'),
    lang: hasOption_('lang', text('lang')) ? text('lang') : 'en',
  };

  const errors = [];
  if (data.name.length < 2 || data.name.length > 80) errors.push('name');
  if (!hasOption_('gender', data.gender)) errors.push('gender');
  if (!hasOption_('ageGroup', data.ageGroup)) errors.push('ageGroup');
  if (!hasOption_('occupation', data.occupation)) errors.push('occupation');
  if (!data.phone) errors.push('phone');
  if (data.email && (data.email.length > 120 || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.email))) errors.push('email');
  if (data.address.length < 3 || data.address.length > 200) errors.push('address');
  if (data.city.length < 2 || data.city.length > 60) errors.push('city');
  if (data.pin && !/^[1-9]\d{5}$/.test(data.pin)) errors.push('pin');
  if (data.heardFrom && !hasOption_('heardFrom', data.heardFrom)) errors.push('heardFrom');
  if (params.consent !== 'yes') errors.push('consent');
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

function isDuplicate_(sheet, data) {
  const key = data.phone + '|' + data.name.toLowerCase();
  return rowsOf_(sheet).some(function (row) { return rowKey_(row) === key; });
}

function toRow_(data) {
  const row = [
    new Date(),
    data.name,
    data.phone,
    'https://wa.me/' + data.phone.slice(1),
    OPTIONS.gender[data.gender],
    OPTIONS.ageGroup[data.ageGroup],
    OPTIONS.occupation[data.occupation],
    data.email,
    data.address,
    data.city,
    data.pin,
    data.heardFrom ? OPTIONS.heardFrom[data.heardFrom] : '',
    OPTIONS.lang[data.lang],
    'Yes',
    '',
    '',
  ];
  return row.map(safeCell_);
}

// Stop text such as "=IMPORTXML(...)" or "+91..." from being run as a spreadsheet formula.
function safeCell_(cell) {
  return typeof cell === 'string' && /^[=+\-@\t\r]/.test(cell) ? "'" + cell : cell;
}

function json_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}
