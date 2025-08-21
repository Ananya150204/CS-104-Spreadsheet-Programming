
const CONFIG = {
  RESPONSES_SHEET_NAME: 'Form Responses 1',
  SLOTS_SHEET_NAME: 'Slots',
  EMAIL_FIELD_CANDIDATES: ['Email Address', 'Email', 'E‑mail', 'Contact Email'],
  NAME_FIELD_CANDIDATES: ['Name', 'Full Name'],
  PREFERRED_DATE_FIELD: 'Preferred Date',
  TIMEZONE: 'Asia/Kolkata',
  TOKEN_PREFIX: 'APT',
  EMAIL: {
    fromName: 'Appointments Desk',
    subject: 'Your Appointment Confirmation',
    location: 'Appointments Office',
    organizerEmail: 'no‑reply@appointments.example', // purely for ICS metadata
  }
};


function onOpen() {
  SpreadsheetApp.getUi().createMenu('Appointments')
    .addItem('Setup demo slots', 'setupSlots')
    .addItem('Reset all bookings', 'resetBookings')
    .addToUi();
}

/**
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function onFormSubmit(e) {
  if (!e || !e.range || !e.namedValues) {
    throw new Error('onFormSubmit: Missing event payload. Add an installable trigger From spreadsheet → On form submit.');
  }

  const ss = SpreadsheetApp.getActive();
  const responsesSheet = ss.getSheetByName(CONFIG.RESPONSES_SHEET_NAME);
  if (!responsesSheet) throw new Error(`Responses sheet "${CONFIG.RESPONSES_SHEET_NAME}" not found.`);

  const slotsSheet = ensureSlotsSheet_();

  // Pull respondent details
  const named = e.namedValues;
  const email = findFirstValue_(named, CONFIG.EMAIL_FIELD_CANDIDATES);
  if (!email) throw new Error('Could not locate an email field in the response. Make sure your Form collects email.');
  const name = findFirstValue_(named, CONFIG.NAME_FIELD_CANDIDATES) || 'Guest';

  // Parse optional preferred date
  let preferredDate = null;
  if (named[CONFIG.PREFERRED_DATE_FIELD] && named[CONFIG.PREFERRED_DATE_FIELD][0]) {
    preferredDate = parseDateSafe_(named[CONFIG.PREFERRED_DATE_FIELD][0]);
  }

  // Allocate a slot
  const allocation = allocateNextSlot_(slotsSheet, { preferredDate, name, email });
  if (!allocation) throw new Error('No available slots found. Please add more rows in the Slots sheet.');

  const token = allocation.token;
  const { start, end } = buildDateTimesFromRow_(allocation.rowValues);

  // Write back to the responses row in dedicated columns
  const row = e.range.getRow();
  writeBackToResponseRow_(responsesSheet, row, {
    Token: token,
    'Slot Date': Utilities.formatDate(start, CONFIG.TIMEZONE, 'yyyy‑MM‑dd'),
    'Slot Start': Utilities.formatDate(start, CONFIG.TIMEZONE, 'HH:mm'),
    'Slot End': Utilities.formatDate(end, CONFIG.TIMEZONE, 'HH:mm')
  });

  // Email confirmation + ICS
  sendConfirmationEmail_(name, email, token, start, end);
}

/** Create demo slots: today + next 4 days, 10:00–13:00 every 15 minutes. */
function setupSlots() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ensureSlotsSheet_();

  // Clear old content (keep header)
  sheet.getRange(2, 1, Math.max(0, sheet.getLastRow() - 1), 8).clearContent();

  const today = new Date();
  const tz = CONFIG.TIMEZONE;
  const startHour = 10, endHour = 13, stepMin = 15;
  const days = 5; // today + 4

  const rows = [];
  for (let d = 0; d < days; d++) {
    const date = new Date(today.getFullYear(), today.getMonth(), today.getDate() + d);
    for (let h = startHour; h < endHour; h++) {
      for (let m = 0; m < 60; m += stepMin) {
        const startStr = Utilities.formatDate(new Date(date.getFullYear(), date.getMonth(), date.getDate(), h, m), tz, 'HH:mm');
        const endDate = new Date(date.getFullYear(), date.getMonth(), date.getDate(), h, m + stepMin);
        const endStr = Utilities.formatDate(endDate, tz, 'HH:mm');
        rows.push([date, startStr, endStr, false, '', '', '', '']);
      }
    }
  }
  if (rows.length) sheet.getRange(2, 1, rows.length, 8).setValues(rows);
}

/** Reset Booked/Name/Email/Token columns. */
function resetBookings() {
  const sheet = ensureSlotsSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const rng = sheet.getRange(2, 4, lastRow - 1, 4); // D:E:F:G
  const values = rng.getValues();
  for (let i = 0; i < values.length; i++) {
    values[i][0] = false; // D Booked
    values[i][1] = '';    // E Name
    values[i][2] = '';    // F Email
    values[i][3] = '';    // G Token
  }
  rng.setValues(values);
}

// ----------------------- Core helpers ----------------------- //

/** Ensure Slots sheet exists with headers. */
function ensureSlotsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(CONFIG.SLOTS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SLOTS_SHEET_NAME);
  }
  const header = ['Date', 'Start Time', 'End Time', 'Booked', 'Name', 'Email', 'Token', 'Notes'];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
  } else {
    // Ensure headers are present
    const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    for (let i = 0; i < header.length; i++) {
      if (!existing[i]) sheet.getRange(1, i + 1).setValue(header[i]);
    }
  }
  return sheet;
}

/**
 * Allocate the next available slot (optionally from preferredDate onwards).
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {{preferredDate: Date|null, name: string, email: string}} req
 * @returns {{rowIndex:number,rowValues:any[],token:string}|null}
 */
function allocateNextSlot_(sheet, { preferredDate, name, email }) {
  const tz = CONFIG.TIMEZONE;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;

  const rng = sheet.getRange(2, 1, lastRow - 1, 8);
  const values = rng.getValues();

  // Normalize preferredDate to midnight for comparison
  let prefMid = null;
  if (preferredDate) {
    prefMid = new Date(preferredDate.getFullYear(), preferredDate.getMonth(), preferredDate.getDate());
  }

  for (let i = 0; i < values.length; i++) {
    const [date, startStr, endStr, booked] = values[i];
    if (booked === true) continue;

    if (prefMid) {
      const slotMid = new Date(date.getFullYear(), date.getMonth(), date.getDate());
      if (slotMid < prefMid) continue; // respect requested date or later
    }

    // Claim this row
    const token = makeToken_(date, i + 2); // pass sheet row index
    values[i][3] = true;       // D Booked
    values[i][4] = name;       // E Name
    values[i][5] = email;      // F Email
    values[i][6] = token;      // G Token

    // Write back only the claimed row for safety
    sheet.getRange(i + 2, 1, 1, 8).setValues([values[i]]);
    return { rowIndex: i + 2, rowValues: values[i], token };
  }
  return null; // none available
}

/** Build start/end Date objects from a Slots row. */
function buildDateTimesFromRow_(row) {
  const [date, startStr, endStr] = row;
  const tz = CONFIG.TIMEZONE;
  const [sh, sm] = String(startStr).split(':').map(Number);
  const [eh, em] = String(endStr).split(':').map(Number);
  const start = new Date(date.getFullYear(), date.getMonth(), date.getDate(), sh, sm);
  const end = new Date(date.getFullYear(), date.getMonth(), date.getDate(), eh, em);
  return { start, end };
}

/** Create a human‑friendly, unique token like APT‑20250825‑037 */
function makeToken_(date, sheetRowIndex) {
  const ymd = Utilities.formatDate(date, CONFIG.TIMEZONE, 'yyyyMMdd');
  const seq = String(sheetRowIndex).padStart(3, '0');
  return `${CONFIG.TOKEN_PREFIX}-${ymd}-${seq}`;
}

/** Find first matching value among candidate field names. */
function findFirstValue_(namedValues, candidates) {
  for (const key of candidates) {
    if (namedValues[key] && namedValues[key][0]) return String(namedValues[key][0]).trim();
  }
  // fallback: scan any key containing "mail"
  for (const k in namedValues) {
    if (/mail/i.test(k) && namedValues[k] && namedValues[k][0]) return String(namedValues[k][0]).trim();
  }
  return '';
}

/** Safely parse a date from Form string. */
function parseDateSafe_(s) {
  const tryD = new Date(s);
  if (!isNaN(tryD.getTime())) return tryD;
  // Try dd/MM/yyyy
  const m = String(s).match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (m) {
    const [_, d, mo, y] = m;
    const yy = Number(y.length === 2 ? ('20' + y) : y);
    return new Date(yy, Number(mo) - 1, Number(d));
  }
  return null;
}

/** Write (and create if missing) columns on the responses sheet. */
function writeBackToResponseRow_(sheet, rowIndex, kv) {
  // Ensure headers present, get column indices
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const needKeys = Object.keys(kv);

  const colIndex = {};
  let lastCol = headers.length;
  for (const k of needKeys) {
    let idx = headers.indexOf(k);
    if (idx === -1) {
      // create at the end
      lastCol += 1;
      sheet.getRange(1, lastCol).setValue(k);
      colIndex[k] = lastCol;
    } else {
      colIndex[k] = idx + 1;
    }
  }

  const write = [];
  const cols = [];
  for (const k of needKeys) {
    cols.push(colIndex[k]);
    write.push([kv[k]]);
  }
  // Batch write values to their respective columns
  for (let i = 0; i < cols.length; i++) {
    sheet.getRange(rowIndex, cols[i]).setValue(write[i][0]);
  }
}

/** Email confirmation with ICS attachment. */
function sendConfirmationEmail_(name, to, token, start, end) {
  const tz = CONFIG.TIMEZONE;
  const startUTC = toIcsUtc_(start);
  const endUTC = toIcsUtc_(end);

  const summary = `Appointment (${token})`;
  const description = `Hello ${name},\n\nYour appointment has been confirmed.\n\nToken: ${token}\nDate: ${Utilities.formatDate(start, tz, 'EEE, dd MMM yyyy')}\nTime: ${Utilities.formatDate(start, tz, 'HH:mm')} – ${Utilities.formatDate(end, tz, 'HH:mm')} (${tz})\nLocation: ${CONFIG.EMAIL.location}\n\nPlease arrive 5 minutes early.\n`;

  const ics = `BEGIN:VCALENDAR\n` +
    `VERSION:2.0\n` +
    `PRODID:-//Token Scheduler//EN\n` +
    `CALSCALE:GREGORIAN\n` +
    `METHOD:REQUEST\n` +
    `BEGIN:VEVENT\n` +
    `UID:${token}@scheduler\n` +
    `DTSTAMP:${toIcsUtc_(new Date())}\n` +
    `DTSTART:${startUTC}\n` +
    `DTEND:${endUTC}\n` +
    `SUMMARY:${escapeIcs_(summary)}\n` +
    `DESCRIPTION:${escapeIcs_(description)}\n` +
    `LOCATION:${escapeIcs_(CONFIG.EMAIL.location)}\n` +
    `ORGANIZER:mailto:${CONFIG.EMAIL.organizerEmail}\n` +
    `END:VEVENT\n` +
    `END:VCALENDAR`;

  const subject = `${CONFIG.EMAIL.subject} — ${token}`;
  const html = `
  <p>Hi ${safeHtml_(name)},</p>
  <p>Your appointment is confirmed.</p>
  <ul>
    <li><b>Token:</b> ${safeHtml_(token)}</li>
    <li><b>Date:</b> ${safeHtml_(Utilities.formatDate(start, tz, 'EEE, dd MMM yyyy'))}</li>
    <li><b>Time:</b> ${safeHtml_(Utilities.formatDate(start, tz, 'HH:mm'))} – ${safeHtml_(Utilities.formatDate(end, tz, 'HH:mm'))} (${safeHtml_(tz)})</li>
    <li><b>Location:</b> ${safeHtml_(CONFIG.EMAIL.location)}</li>
  </ul>
  <p>An iCalendar invite is attached — add it to your calendar with one click.</p>
  <p>Best,<br>${safeHtml_(CONFIG.EMAIL.fromName)}</p>`;

  const blob = Utilities.newBlob(ics, 'text/calendar', `${token}.ics`);
  GmailApp.sendEmail(to, subject, description, {
    htmlBody: html,
    name: CONFIG.EMAIL.fromName,
    attachments: [blob]
  });
}

// ----------------------- Utilities ----------------------- //

function toIcsUtc_(d) {
  const yyyy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');
  const HH = String(d.getUTCHours()).padStart(2, '0');
  const MM = String(d.getUTCMinutes()).padStart(2, '0');
  const SS = String(d.getUTCSeconds()).padStart(2, '0');
  return `${yyyy}${mm}${dd}T${HH}${MM}${SS}Z`;
}

function escapeIcs_(s) {
  return String(s)
    .replace(/\\/g, '\\\\')
    .replace(/\n/g, '\\n')
    .replace(/, /g, '\\, ')
    .replace(/;/g, '\\;');
}

function safeHtml_(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}
