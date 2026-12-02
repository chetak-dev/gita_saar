// Gita Saar registration backend: Google Apps Script bound to the registrations Google Sheet.
// One-time setup: run setup(), then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

const SHEET_REGISTRATIONS = 'Registrations';
const SHEET_SETTINGS = 'Settings';
const TEAM_SHEET_PROPERTY = 'TEAM_SPREADSHEET_ID';
const TEAM_SPREADSHEET_NAME = 'Gita Saar Registrations 2k27';
const ADMIN_SPREADSHEET_NAME = 'Admin Settings';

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

    const settings = readSettings_();
    if (!settings.open) return json_({ ok: false, error: 'closed' });

    const result = validate_(params);
    if (result.errors.length) return json_({ ok: false, error: 'validation', fields: result.errors });

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let duplicate = false;
    try {
      const sheet = getRegistrationsSheet_();
      duplicate = isDuplicate_(sheet, result.data);
      if (!duplicate) sheet.appendRow(toRow_(result.data));
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true, duplicate: duplicate, whatsappUrl: settings.whatsappUrl });
  } catch (error) {
    console.error(error);
    return json_({ ok: false, error: 'server' });
  }
}

// Open the web app URL in a browser to check the deployment: it should show {"ok":true,...}.
function doGet() {
  return json_({ ok: true, open: readSettings_().open });
}

function setup() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  spreadsheet.setSpreadsheetTimeZone('Asia/Kolkata');
  getRegistrationsSheet_();

  if (!spreadsheet.getSheetByName(SHEET_SETTINGS)) {
    const settings = spreadsheet.insertSheet(SHEET_SETTINGS);
    settings.getRange(1, 1, 3, 2).setValues([
      ['Setting', 'Value'],
      ['whatsapp_group_link', 'https://chat.whatsapp.com/PASTE-INVITE-CODE-HERE'],
      ['registration_open', true],
    ]);
    settings.getRange(1, 1, 1, 2).setFontWeight('bold');
    settings.setColumnWidth(1, 220);
    settings.setColumnWidth(2, 420);
  }
}

// Run once to keep registrations in a separate spreadsheet you can share with your team,
// so team members never get access to the Settings tab or this script.
function createTeamSheet() {
  const properties = PropertiesService.getScriptProperties();
  SpreadsheetApp.getActiveSpreadsheet().rename(ADMIN_SPREADSHEET_NAME);
  const existingId = properties.getProperty(TEAM_SHEET_PROPERTY);
  if (existingId) {
    const existing = SpreadsheetApp.openById(existingId);
    existing.rename(TEAM_SPREADSHEET_NAME);
    console.log('Team sheet already set up: ' + existing.getUrl());
    return;
  }

  const team = SpreadsheetApp.create(TEAM_SPREADSHEET_NAME);
  team.setSpreadsheetTimeZone('Asia/Kolkata');
  const sheet = team.getSheets()[0].setName(SHEET_REGISTRATIONS);
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sheet.setFrozenRows(1);

  const local = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_REGISTRATIONS);
  if (local && local.getLastRow() > 1) {
    const rows = local.getRange(2, 1, local.getLastRow() - 1, HEADERS.length).getValues();
    sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows.map(function (row) { return row.map(safeCell_); }));
  }
  if (local) local.setName(SHEET_REGISTRATIONS + ' (moved to team sheet)');

  // The team may edit only the follow-up columns; everything the website filled in stays as submitted.
  const lastDataColumn = String.fromCharCode(64 + HEADERS.length - 2);
  const protection = sheet.getRange('A:' + lastDataColumn).protect().setDescription('Filled in by the website');
  protection.removeEditors(protection.getEditors());
  if (protection.canDomainEdit()) protection.setDomainEdit(false);

  properties.setProperty(TEAM_SHEET_PROPERTY, team.getId());
  console.log('Share this sheet with your team: ' + team.getUrl());
}

function getRegistrationsSheet_() {
  const teamId = PropertiesService.getScriptProperties().getProperty(TEAM_SHEET_PROPERTY);
  const spreadsheet = teamId ? SpreadsheetApp.openById(teamId) : SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SHEET_REGISTRATIONS);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_REGISTRATIONS);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readSettings_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const settings = {};
  if (sheet) {
    sheet.getDataRange().getValues().forEach(function (row) {
      settings[String(row[0]).trim()] = row[1];
    });
  }
  const link = String(settings.whatsapp_group_link || '').trim();
  const open = settings.registration_open === undefined ? 'true' : String(settings.registration_open).trim().toLowerCase();
  return {
    open: ['false', 'no', '0'].indexOf(open) === -1,
    whatsappUrl: WHATSAPP_GROUP_PATTERN.test(link) ? link : null,
  };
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
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const name = data.name.toLowerCase();
  return sheet.getRange(2, 2, lastRow - 1, 2).getValues().some(function (row) {
    return String(row[1]).replace(/^'/, '') === data.phone && String(row[0]).replace(/^'/, '').trim().toLowerCase() === name;
  });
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
