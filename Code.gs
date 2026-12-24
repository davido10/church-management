const SPREADSHEET_PROPERTY = 'EVENTS_SPREADSHEET_ID';
const SHEET_NAME = 'Events';
const HEADERS = ['ID', 'Event', 'Date', 'Time', 'Location', 'Description'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Church Events');
}

function getEvents() {
  const spreadsheet = getOrCreateSpreadsheet_();
  const sheet = getEventSheet_(spreadsheet);
  const lastRow = sheet.getLastRow();
  const events = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, HEADERS.length)
    .getDisplayValues()
    .filter(function (row) { return row[0]; })
    .map(function (row) {
      return {
        id: row[0],
        title: row[1],
        date: row[2],
        time: row[3],
        location: row[4],
        description: row[5]
      };
    });

  return { events: events, spreadsheetUrl: spreadsheet.getUrl() };
}

function saveEvent(event) {
  const cleanEvent = validateEvent_(event);
  const spreadsheet = getOrCreateSpreadsheet_();
  const sheet = getEventSheet_(spreadsheet);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const lastRow = sheet.getLastRow();
    const rows = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    const existingIndex = cleanEvent.id ? rows.findIndex(function (row) {
      return row[0] === cleanEvent.id;
    }) : -1;

    if (cleanEvent.id && existingIndex === -1) {
      throw new Error('That event no longer exists. Refresh the page and try again.');
    }

    const id = cleanEvent.id || Utilities.getUuid();
    const rowValues = [[
      id,
      cleanEvent.title,
      cleanEvent.date,
      cleanEvent.time,
      cleanEvent.location,
      cleanEvent.description
    ]];
    const targetRow = existingIndex === -1 ? sheet.getLastRow() + 1 : existingIndex + 2;
    const target = sheet.getRange(targetRow, 1, 1, HEADERS.length);
    target.setNumberFormat('@');
    target.setValues(rowValues);
    return { id: id };
  } finally {
    lock.releaseLock();
  }
}

function deleteEvent(id) {
  if (typeof id !== 'string' || !id.trim()) {
    throw new Error('A valid event ID is required.');
  }

  const sheet = getEventSheet_(getOrCreateSpreadsheet_());
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) throw new Error('That event no longer exists.');

    const rows = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    const index = rows.findIndex(function (row) { return row[0] === id; });
    if (index === -1) throw new Error('That event no longer exists.');
    sheet.deleteRow(index + 2);
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

function validateEvent_(event) {
  if (!event || typeof event !== 'object') throw new Error('Enter event details and try again.');

  const clean = {
    id: typeof event.id === 'string' ? event.id.trim() : '',
    title: cleanText_(event.title, 'Event name', 120, true),
    date: cleanText_(event.date, 'Date', 10, true),
    time: cleanText_(event.time, 'Time', 5, false),
    location: cleanText_(event.location, 'Location', 160, false),
    description: cleanText_(event.description, 'Description', 1000, false)
  };

  if (!/^\d{4}-\d{2}-\d{2}$/.test(clean.date)) throw new Error('Choose a valid event date.');
  const dateParts = clean.date.split('-').map(Number);
  const dateCheck = new Date(Date.UTC(dateParts[0], dateParts[1] - 1, dateParts[2]));
  if (dateCheck.getUTCFullYear() !== dateParts[0] || dateCheck.getUTCMonth() !== dateParts[1] - 1 || dateCheck.getUTCDate() !== dateParts[2]) {
    throw new Error('Choose a valid event date.');
  }
  if (clean.time && !/^([01]\d|2[0-3]):[0-5]\d$/.test(clean.time)) throw new Error('Choose a valid event time.');
  return clean;
}

function cleanText_(value, label, maxLength, required) {
  if (typeof value !== 'string') value = '';
  const clean = value.trim();
  if (required && !clean) throw new Error(label + ' is required.');
  if (clean.length > maxLength) throw new Error(label + ' must be ' + maxLength + ' characters or fewer.');
  return clean;
}

function getOrCreateSpreadsheet_() {
  const properties = PropertiesService.getScriptProperties();
  let id = properties.getProperty(SPREADSHEET_PROPERTY);
  if (id) return SpreadsheetApp.openById(id);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    id = properties.getProperty(SPREADSHEET_PROPERTY);
    if (!id) {
      const spreadsheet = SpreadsheetApp.create('Church Event Schedule');
      spreadsheet.getSheets()[0].setName(SHEET_NAME);
      properties.setProperty(SPREADSHEET_PROPERTY, spreadsheet.getId());
      return spreadsheet;
    }
  } finally {
    lock.releaseLock();
  }
  return SpreadsheetApp.openById(id);
}

function getEventSheet_(spreadsheet) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = spreadsheet.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#e9eef9');
      sheet.setColumnWidths(1, HEADERS.length, 150);
      sheet.setColumnWidth(2, 220);
      sheet.setColumnWidth(6, 320);
    }
    return sheet;
  } finally {
    lock.releaseLock();
  }
}
