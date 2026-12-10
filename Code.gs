/**
 * ALWAFA TAIF · 9652 Duty Schedule API
 * Deploy as a Google Apps Script Web App.
 *
 * Spreadsheet ID is fixed to the sheet supplied by the owner.
 * Set Script Property ADMIN_PIN before deploying:
 *   Apps Script → Project Settings → Script Properties → ADMIN_PIN
 *
 * JSONP is used because this API is called from a static Vercel website
 * on a different origin. Every action, including reads, requires the PIN.
 */

const SPREADSHEET_ID = '1ukz6Wjpjakozn5FBrkDKJz8b--ooP2_GK21EgBzkc8Q';
const EMPLOYEE_HEADERS = ['EMPLOYEE ID', 'EMPLOYEE NAME', 'STATUS'];
const SHIFT_HEADERS = ['SHIFT CODE', 'FIRST SHIFT', 'SECOND SHIFT', 'TOTAL HOURS'];

const DEFAULT_EMPLOYEES = [
  ['71694', 'MOJAMMEL HOSSAIN', 'ACTIVE'],
  ['22963', 'BIRAT LAL RAJBANSHI', 'ACTIVE'],
  ['303175', 'MD TAREK AZIZ', 'ACTIVE'],
  ['304281', 'SHIMUL MIAH', 'ACTIVE'],
  ['317130', 'AMIT KUMAR CHAUDHARY', 'ACTIVE'],
  ['315985', 'SOWROW MIAH', 'ACTIVE'],
  ['312993', 'NURNOBI HASAN', 'ACTIVE']
];

const DEFAULT_SHIFTS = [
  ['KSA028', '6.00 AM TO 11.00 AM', '5.00 PM TO 10.00 PM', '10 HOURS'],
  ['KSA029', '6.00 AM TO 12.00 PM', '6.00 PM TO 10.00 PM', '10 HOURS'],
  ['KSA033', '6.00 AM TO 1.00 PM', '7.00 PM TO 10.00 PM', '10 HOURS'],
  ['KSA041', '7.00 AM TO 11.00 AM', '5.00 PM TO 11.00 PM', '10 HOURS'],
  ['KSA121', '6.00 PM TO 4.00 AM', '', '10 HOURS'],
  ['KSA153', '5.00 AM TO 11.00 AM', '5.00 PM TO 11.00 PM', '12 HOURS'],
  ['KSA154', '5.00 AM TO 5.00 PM', '', '12 HOURS'],
  ['KSA178', '5.00 PM TO 5.00 AM', '', '12 HOURS']
];

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || '');
  let result;
  try {
    const action = String(p.action || 'getData');
    if (action !== 'getData') authorize_(p.pin);
    result = route_(p);
  } catch (err) {
    result = { ok: false, error: String(err && err.message || err) };
  }
  const json = JSON.stringify(result);
  if (callback) {
    if (!/^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(callback)) {
      return ContentService.createTextOutput('Invalid callback').setMimeType(ContentService.MimeType.TEXT);
    }
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  // Reserved for future server-to-server use. The Vercel website uses JSONP GET
  // so it can read the result across origins without a CORS proxy.
  return ContentService.createTextOutput(JSON.stringify({ok:false,error:'Use the website API actions.'}))
    .setMimeType(ContentService.MimeType.JSON);
}

function authorize_(pin) {
  const saved = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!saved || saved.length < 6) throw new Error('API_SETUP_REQUIRED: Set an ADMIN_PIN of at least 6 characters in Script Properties.');
  if (String(pin || '') !== saved) throw new Error('ACCESS_DENIED: Incorrect management PIN.');
}

function route_(p) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const employees = getOrCreateSheet_(ss, 'Employees', EMPLOYEE_HEADERS, DEFAULT_EMPLOYEES);
  const shifts = getOrCreateSheet_(ss, 'Shift Master', SHIFT_HEADERS, DEFAULT_SHIFTS);
  const action = String(p.action || 'getData');

  if (action === 'getData') {
    return {
      ok: true,
      employees: readRows_(employees, 3).filter(x => x.id),
      shifts: readRows_(shifts, 4).filter(x => x.code)
    };
  }

  if (action === 'saveEmployee') {
    const id = clean_(p.id, 30);
    const name = clean_(p.name, 100).toUpperCase();
    const status = String(p.status || 'ACTIVE').toUpperCase() === 'INACTIVE' ? 'INACTIVE' : 'ACTIVE';
    if (!id || !name) throw new Error('Employee ID and name are required.');
    const data = employees.getDataRange().getValues();
    let row = -1;
    for (let i = 1; i < data.length; i++) if (String(data[i][0]).trim() === id) row = i + 1;
    const values = [[safeCell_(id), safeCell_(name), status]];
    if (row > 0) employees.getRange(row, 1, 1, 3).setValues(values);
    else employees.appendRow(values[0]);
    return {ok:true, message:'Employee saved.'};
  }

  if (action === 'setEmployeeStatus') {
    const id = clean_(p.id, 30);
    const status = String(p.status || '').toUpperCase();
    if (!id || !['ACTIVE','INACTIVE'].includes(status)) throw new Error('Invalid employee status request.');
    const data = employees.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === id) {
        employees.getRange(i + 1, 3).setValue(status);
        return {ok:true, message:'Employee status updated.'};
      }
    }
    throw new Error('Employee not found.');
  }

  if (action === 'saveShift') {
    const code = clean_(p.code, 30).toUpperCase();
    const first = clean_(p.first, 60).toUpperCase();
    const second = clean_(p.second, 60).toUpperCase();
    const hours = clean_(p.hours, 30).toUpperCase();
    if (!code || !first || !hours) throw new Error('Shift code, first shift time and total hours are required.');
    const data = shifts.getDataRange().getValues();
    let row = -1;
    for (let i = 1; i < data.length; i++) if (String(data[i][0]).trim().toUpperCase() === code) row = i + 1;
    const values = [[safeCell_(code), safeCell_(first), safeCell_(second), safeCell_(hours)]];
    if (row > 0) shifts.getRange(row, 1, 1, 4).setValues(values);
    else shifts.appendRow(values[0]);
    return {ok:true, message:'Shift saved.'};
  }

  if (action === 'deleteShift') {
    const code = clean_(p.code, 30).toUpperCase();
    const data = shifts.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toUpperCase() === code) {
        shifts.deleteRow(i + 1);
        return {ok:true, message:'Shift deleted.'};
      }
    }
    throw new Error('Shift not found.');
  }

  throw new Error('Unknown action.');
}

function getOrCreateSheet_(ss, name, headers, defaults) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    if (defaults.length) sheet.getRange(2, 1, defaults.length, headers.length).setValues(defaults);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#102b58').setFontColor('#ffffff');
    sheet.autoResizeColumns(1, headers.length);
  }
  return sheet;
}

function readRows_(sheet, width) {
  if (sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getDisplayValues();
  return values.map(r => width === 3
    ? {id:r[0], name:r[1], status:(r[2] || 'ACTIVE').toUpperCase()}
    : {code:r[0], first:r[1], second:r[2], hours:r[3]});
}

function clean_(value, max) {
  return String(value || '').replace(/[<>]/g, '').trim().slice(0, max);
}

function safeCell_(value) {
  const s = String(value || '');
  return /^[=+@]/.test(s) ? "'" + s : s;
}
