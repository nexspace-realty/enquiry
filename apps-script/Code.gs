/**
 * Nexspace Realty - receiver for the enquiry form and the owner property registration form.  Version 2.
 * Adds the Enquiry Tracker tab (responses still report v: 2 so the owner form's check keeps working).
 * Lives in Extensions > Apps Script of the "Nexspace Enquiries" Google Sheet, deployed as a
 * Web app (Execute as: Me, Who has access: Anyone).
 *
 * To update: paste this whole file over Code.gs, Save, run "setup" once, then
 * Deploy > Manage deployments > (pencil) Edit > Version: New version > Deploy.  The web app URL stays the same.
 *
 * Client enquiries (enquiry form):
 *   row in the "Enquiries" tab (raw backup), row in the "Enquiry Tracker" tab (one column per detail,
 *   plus Status / Assigned to / Next follow-up / Follow-up notes for the team),
 *   PDF in Drive folder "Nexspace Enquiry PDFs", email with the PDF to nathita.t@ (cc piriya.t@).
 * Owner property registrations (form: "owner"):
 *   row in the "Owner Listings" tab, PDF in its own folder inside "Nexspace Owner Listings",
 *   email with the PDF to nathita.t@ (cc piriya.t@).
 */
const TO = 'nathita.t@nexspace-realty.com';
const CC = 'piriya.t@nexspace-realty.com';
const SHEET_NAME = 'Enquiries';
const FOLDER_NAME = 'Nexspace Enquiry PDFs';

const OWNER_TO = 'nathita.t@nexspace-realty.com';
const OWNER_CC = 'piriya.t@nexspace-realty.com';
const OWNER_SHEET_NAME = 'Owner Listings';
const OWNER_FOLDER_NAME = 'Nexspace Owner Listings';
const MAX_ATTACH_BYTES = 20 * 1024 * 1024;
const OWNER_COLUMNS = [
  'Submitted', 'Name', 'Phone', 'Email', 'LINE / WhatsApp', 'Best way to reach',
  'Property type', 'Property name', 'Unit / Address no.', 'Area (sq m)', 'Floor',
  'Bedroom', 'Bathroom', 'Maid', 'Parking', 'Listing', 'Resale price (THB)', 'Rental price (THB / month)',
  'Net price (THB)', 'Furnished', 'Appliances', 'Direction', 'Key', 'Door code / password', 'Pet', 'Rent includes',
  'TF expenses', 'Additional conditions', 'Agent / referred by', 'Source', 'Form language', 'Signed',
  'Photos', 'Drive folder', 'PDF', 'Email sent'
];
const OWNER_AUTO = ['Photos', 'Drive folder', 'PDF', 'Email sent'];

const ENQUIRY_COLUMNS = [
  'Submitted', 'Name', 'Phone', 'Email', 'LINE / WhatsApp', 'Best way to reach',
  'Property type', 'Buy', 'Rent', 'Additional conditions',
  'Agent / referred by', 'Source', 'Form language', 'Signed', 'PDF', 'Email sent'
];

// ---------- Enquiry Tracker (follow-up sheet) ----------
const TRACKER_SHEET_NAME = 'Enquiry Tracker';
const TRACKER_COLUMNS = [
  'Case no.', 'Status', 'Assigned to', 'Assigned date', 'Next follow-up', 'Follow-up notes',
  'Submitted', 'Name', 'Phone', 'LINE / WhatsApp', 'Email', 'Best way to reach',
  'Project', 'Property type', 'Interested in',
  'Buy bedrooms', 'Buy budget (THB)',
  'Rent bedrooms', 'Rent budget (THB / month)', 'Rental term', 'Move-in',
  'Nationality', 'Visa type', 'Occupation',
  'Additional conditions', 'Found us at', 'Agent / referred by', 'Source', 'Form language', 'PDF'
];
// Team members shown in the "Assigned to" dropdown. Edit this list to add or remove staff, then run setup.
const STAFF = ['Benz', 'Kade', 'Ammie', 'P Kate'];
const STATUSES = ['New', 'Contacted', 'Viewing booked', 'Negotiating', 'Closed - won', 'Closed - lost', 'On hold'];
const STATUS_COLOURS = {
  'New': '#fde2e1', 'Contacted': '#fff4cc', 'Viewing booked': '#dbeafe', 'Negotiating': '#ede4ff',
  'Closed - won': '#d9f2e3', 'Closed - lost': '#e5e7eb', 'On hold': '#f1f5f9'
};
const TRACKER_WIDTHS = {
  'Case no.': 80, 'Status': 130, 'Assigned to': 110, 'Assigned date': 115, 'Next follow-up': 115, 'Follow-up notes': 260,
  'Submitted': 150, 'Name': 160, 'Phone': 130, 'LINE / WhatsApp': 130, 'Email': 190, 'Best way to reach': 130,
  'Project': 170, 'Property type': 150, 'Interested in': 100, 'Buy bedrooms': 110, 'Buy budget (THB)': 130,
  'Rent bedrooms': 110, 'Rent budget (THB / month)': 150, 'Rental term': 170, 'Move-in': 180,
  'Nationality': 110, 'Visa type': 180, 'Occupation': 180, 'Additional conditions': 280, 'Found us at': 260,
  'Agent / referred by': 120, 'Source': 160, 'Form language': 100, 'PDF': 120
};

function tcol_(name) { return TRACKER_COLUMNS.indexOf(name) + 1; }

function nextCaseNo_() {
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty('CASE_COUNTER') || '0') + 1;
  props.setProperty('CASE_COUNTER', String(n));
  return 'E-' + ('0000' + n).slice(-4);
}

// Sets up the tracker tab: header, frozen panes, widths, status dropdown and colours, date checks, filter.
function getTracker_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TRACKER_SHEET_NAME);
  const isNew = !sh;
  if (isNew) sh = ss.insertSheet(TRACKER_SHEET_NAME, 0);
  let upgraded = false;
  if (!isNew) {
    // Older tracker without "Assigned date": insert it right after "Assigned to" so existing rows stay aligned.
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const at = head.indexOf('Assigned to');
    if (at >= 0 && head.indexOf('Assigned date') < 0) {
      sh.insertColumnAfter(at + 1); upgraded = true;
      // Names copied from agent links that are not on the staff list are cleared (they stay in "Agent / referred by").
      const n = sh.getLastRow() - 1;
      if (n > 0) {
        const rng = sh.getRange(2, at + 1, n, 1);
        rng.setValues(rng.getValues().map(r => [STAFF.indexOf(String(r[0]).trim()) >= 0 ? r[0] : '']));
      }
    }
  }
  sh.getRange(1, 1, 1, TRACKER_COLUMNS.length).setValues([TRACKER_COLUMNS])
    .setFontWeight('bold').setBackground('#1f2f8f').setFontColor('#ffffff').setVerticalAlignment('middle').setWrap(true);
  if (isNew || upgraded) formatTracker_(sh);
  return sh;
}

function formatTracker_(sh) {
  const maxRows = Math.max(sh.getMaxRows(), 1000);
  if (sh.getMaxRows() < maxRows) sh.insertRowsAfter(sh.getMaxRows(), maxRows - sh.getMaxRows());
  if (sh.getMaxColumns() > TRACKER_COLUMNS.length) sh.deleteColumns(TRACKER_COLUMNS.length + 1, sh.getMaxColumns() - TRACKER_COLUMNS.length);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  sh.setRowHeight(1, 42);
  TRACKER_COLUMNS.forEach((c, i) => sh.setColumnWidth(i + 1, TRACKER_WIDTHS[c] || 140));
  const body = n => sh.getRange(2, tcol_(n), maxRows - 1, 1);
  body('Status').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build());
  body('Assigned to').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STAFF, true).setAllowInvalid(false)
    .setHelpText('Choose a team member').build());
  ['Assigned date', 'Next follow-up'].forEach(n => body(n)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).setHelpText('Double-click to pick a date').build())
    .setNumberFormat('d mmm yyyy').setHorizontalAlignment('left'));
  body('Buy budget (THB)').setNumberFormat('#,##0');
  body('Rent budget (THB / month)').setNumberFormat('#,##0');
  body('Phone').setNumberFormat('@');
  body('Submitted').setNumberFormat('d mmm yyyy, hh:mm');
  sh.getRange(2, 1, maxRows - 1, TRACKER_COLUMNS.length).setVerticalAlignment('top').setWrap(true);
  // Light editable look for the team's follow-up columns.
  sh.getRange(2, 1, maxRows - 1, tcol_('Follow-up notes')).setBackground('#f7f8fc');
  const rules = [];
  const statusRange = body('Status');
  STATUSES.forEach(st => rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(st)
    .setBackground(STATUS_COLOURS[st]).setRanges([statusRange]).build()));
  // Next follow-up in red when it is today or overdue and the case is still open.
  const fu = sh.getRange(2, tcol_('Next follow-up'), maxRows - 1, 1);
  const fuL = String.fromCharCode(64 + tcol_('Next follow-up')), stL = String.fromCharCode(64 + tcol_('Status'));
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($' + fuL + '2<>"",$' + fuL + '2<=TODAY(),LEFT($' + stL + '2,6)<>"Closed")')
    .setBackground('#f8d7da').setFontColor('#9b1c1c').setBold(true).setRanges([fu]).build());
  sh.setConditionalFormatRules(rules);
  if (!sh.getFilter()) sh.getRange(1, 1, maxRows, TRACKER_COLUMNS.length).createFilter();
}

function today_() { const d = new Date(); d.setHours(0, 0, 0, 0); return d; }

// When someone picks a team member in "Assigned to", fill "Assigned date" with today (if empty).
// A simple trigger: it runs by itself for edits made in the sheet, no deployment needed.
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== TRACKER_SHEET_NAME || e.range.getRow() < 2) return;
    const aCol = tcol_('Assigned to'), dCol = tcol_('Assigned date');
    if (e.range.getColumn() > aCol || e.range.getLastColumn() < aCol) return;
    for (let r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
      const who = sh.getRange(r, aCol).getValue();
      const dateCell = sh.getRange(r, dCol);
      if (who && !dateCell.getValue()) dateCell.setValue(today_());
    }
  } catch (err) { console.error('onEdit: ' + err); }
}

function trackerRow_(t) {
  return TRACKER_COLUMNS.map(c => (t[c] === undefined || t[c] === null) ? '' : t[c]);
}

function addTrackerRow_(t) {
  const sh = getTracker_();
  t['Case no.'] = nextCaseNo_();
  t['Status'] = t['Status'] || 'New';
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, TRACKER_COLUMNS.length).setValues([trackerRow_(t)]);
  return { sheet: sh, row: row };
}

// Builds tracker values from a submission. Uses the form's structured details when present (form v3),
// otherwise reads what it can from the older one-line fields.
function trackerFromSubmission_(f, s) {
  s = s || {};
  const num = v => { const d = String(v || '').replace(/[^0-9]/g, ''); return d ? Number(d) : ''; };
  const t = {
    'Submitted': f['Submitted'], 'Name': f['Name'], 'Phone': f['Phone'], 'LINE / WhatsApp': f['LINE / WhatsApp'],
    'Email': f['Email'], 'Best way to reach': f['Best way to reach'], 'Additional conditions': f['Additional conditions'],
    'Agent / referred by': f['Agent / referred by'], 'Form language': f['Form language']
  };
  if (s.v) {
    Object.assign(t, {
      'Project': s.project, 'Property type': s.propertyType, 'Interested in': s.interested,
      'Buy bedrooms': s.buyBeds, 'Buy budget (THB)': num(s.buyBudget),
      'Rent bedrooms': s.rentBeds, 'Rent budget (THB / month)': num(s.rentBudget),
      'Rental term': s.term, 'Move-in': s.moveIn, 'Nationality': s.nationality, 'Visa type': s.visa,
      'Occupation': s.occupation, 'Found us at': s.foundAt, 'Source': s.source
    });
  } else {
    Object.assign(t, parseOldFields_(f));
  }
  const agent = String(t['Agent / referred by'] || '').trim().toLowerCase();
  const staff = STAFF.find(n => n.toLowerCase() === agent);
  if (!t['Assigned to'] && staff) { t['Assigned to'] = staff; t['Assigned date'] = today_(); }
  return t;
}

// Reads the one-line "Buy", "Rent", "Property type" and "Source" texts the form has always sent.
function parseOldFields_(f) {
  const pick = (text, re) => { const m = String(text || '').match(re); return m ? m[1].trim() : ''; };
  const num = v => { const d = String(v || '').replace(/[^0-9]/g, ''); return d ? Number(d) : ''; };
  const buy = String(f['Buy'] || ''), rent = String(f['Rent'] || '');
  const buyYes = /^Yes/.test(buy), rentYes = /^Yes/.test(rent);
  const ptype = String(f['Property type'] || ''), source = String(f['Source'] || '');
  const beds = text => { const parts = String(text).split(' · ').map(x => x.trim()); const b = parts.find(x => /(Studio|Bed|Any size)/.test(x) && !/:/.test(x)); return b || ''; };
  return {
    'Project': pick(ptype, /Project:\s*(.+)$/),
    'Property type': ptype.replace(/\s*·?\s*Project:.*$/, '').trim(),
    'Interested in': buyYes && rentYes ? 'Buy + Rent' : buyYes ? 'Buy' : rentYes ? 'Rent' : '',
    'Buy bedrooms': buyYes ? beds(buy) : '',
    'Buy budget (THB)': buyYes ? num(pick(buy, /Budget\s+([0-9,]+)/)) : '',
    'Rent bedrooms': rentYes ? beds(rent) : '',
    'Rent budget (THB / month)': rentYes ? num(pick(rent, /Budget\s+([0-9,]+)/)) : '',
    'Rental term': pick(rent, /Term:\s*(.+?)(?:\s+·\s+Move-in:|$)/),
    'Move-in': pick(rent, /Move-in:\s*(.+)$/),
    'Nationality': pick(rent, /Nationality:\s*([^·]+)/),
    'Visa type': pick(rent, /Visa:\s*([^·]+)/),
    'Occupation': pick(rent, /Occupation:\s*([^·]+)/),
    'Found us at': pick(source, /Found us at:\s*(.+)$/),
    'Source': source.replace(/\s*·\s*Found us at:.*$/, '')
  };
}

// Copies enquiries already in the "Enquiries" tab into the tracker (run once, from setup).
function copyExistingEnquiries_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('TRACKER_BACKFILLED') === 'yes') return 0;
  const src = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  let copied = 0;
  if (src && src.getLastRow() > 1) {
    const values = src.getRange(1, 1, src.getLastRow(), src.getLastColumn()).getDisplayValues();
    const head = values[0];
    values.slice(1).forEach(r => {
      const f = {}; head.forEach((h, i) => f[h] = r[i]);
      if (!f['Name']) return;
      const t = trackerFromSubmission_(f, null);
      t['PDF'] = f['PDF'];
      addTrackerRow_(t);
      copied++;
    });
  }
  props.setProperty('TRACKER_BACKFILLED', 'yes');
  return copied;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const data = JSON.parse(e.postData.contents);
    return data.form === 'owner' ? owner_(data) : enquiry_(data);
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function enquiry_(data) {
  const f = data.fields || {};
  const COLUMNS = ENQUIRY_COLUMNS;
  const sheet = getSheet_(SHEET_NAME, COLUMNS);
  const row = sheet.getLastRow() + 1;
  sheet.getRange(row, 1, 1, COLUMNS.length).setValues([COLUMNS.map(c => c === 'PDF' || c === 'Email sent' ? '' : (f[c] || ''))]);

  let pdfBlob = null, pdfUrl = '';
  if (data.pdfBase64) {
    pdfBlob = Utilities.newBlob(Utilities.base64Decode(data.pdfBase64), 'application/pdf', data.filename || 'Nexspace Enquiry.pdf');
    pdfUrl = getFolder_(FOLDER_NAME).createFile(pdfBlob).getUrl();
    sheet.getRange(row, COLUMNS.indexOf('PDF') + 1).setValue(pdfUrl);
  }
  const html = table_('New enquiry', COLUMNS.filter(c => c !== 'PDF' && c !== 'Email sent'), f) +
    (pdfUrl ? '<p style="font-family:Arial,sans-serif;font-size:13px;color:#5d6584">PDF also saved in Drive: <a href="' + pdfUrl + '">open</a></p>' : '');
  const opts = { cc: CC, htmlBody: html, name: 'Nexspace Enquiry Form' };
  if (pdfBlob) opts.attachments = [pdfBlob];
  if (f['Email'] && /@/.test(f['Email'])) opts.replyTo = f['Email'];
  MailApp.sendEmail(TO, data.subject || ('New enquiry: ' + (f['Name'] || '')), 'A new enquiry was submitted. See the HTML version or the attached PDF.', opts);
  sheet.getRange(row, COLUMNS.indexOf('Email sent') + 1).setValue('Yes');
  try {
    const t = trackerFromSubmission_(f, data.details);
    t['Submitted'] = new Date();
    t['PDF'] = pdfUrl;
    addTrackerRow_(t);
  } catch (err) {
    // The email and the raw row are already saved; a tracker problem must not fail the submission.
    console.error('Tracker row failed: ' + err);
  }
  return json_({ ok: true, v: 2, tracker: true });
}

function owner_(data) {
  const f = data.fields || {};
  const COLUMNS = OWNER_COLUMNS;
  const sheet = getSheet_(OWNER_SHEET_NAME, COLUMNS);
  const row = sheet.getLastRow() + 1;
  sheet.getRange(row, 1, 1, COLUMNS.length).setValues([COLUMNS.map(c => OWNER_AUTO.indexOf(c) >= 0 ? '' : (f[c] || ''))]);
  // Door codes are kept as plain text so a code like 0123 keeps its leading zero.
  sheet.getRange(row, COLUMNS.indexOf('Door code / password') + 1).setNumberFormat('@').setValue(f['Door code / password'] || '');

  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HHmm');
  const title = [f['Property name'], f['Unit / Address no.']].filter(String).join(' ') || 'Property';
  const folder = getFolder_(OWNER_FOLDER_NAME).createFolder(clean_(stamp + ' ' + title + ' - ' + (f['Name'] || 'Owner')));
  const folderUrl = folder.getUrl();
  sheet.getRange(row, COLUMNS.indexOf('Drive folder') + 1).setValue(folderUrl);

  const attachments = [];
  let bytes = 0;
  if (data.pdfBase64) {
    const pdf = Utilities.newBlob(Utilities.base64Decode(data.pdfBase64), 'application/pdf', data.filename || 'Nexspace Property Registration.pdf');
    sheet.getRange(row, COLUMNS.indexOf('PDF') + 1).setValue(folder.createFile(pdf).getUrl());
    attachments.push(pdf); bytes += pdf.getBytes().length;
  }
  const photos = (data.photos || []).slice(0, 30);
  let attachedPhotos = 0;
  photos.forEach((p, i) => {
    const blob = Utilities.newBlob(Utilities.base64Decode(p.base64), 'image/jpeg', clean_(p.name || ('photo ' + (i + 1) + '.jpg')));
    folder.createFile(blob);
    const n = blob.getBytes().length;
    if (bytes + n <= MAX_ATTACH_BYTES) { attachments.push(blob); bytes += n; attachedPhotos++; }
  });
  sheet.getRange(row, COLUMNS.indexOf('Photos') + 1).setValue(photos.length);

  let note = '<p style="font-family:Arial,sans-serif;font-size:13px;color:#5d6584">PDF' +
    (photos.length ? ' and ' + photos.length + ' owner photo' + (photos.length === 1 ? '' : 's') : '') +
    ' saved in Drive: <a href="' + folderUrl + '">open folder</a></p>';
  if (attachedPhotos < photos.length) {
    note += '<p style="font-family:Arial,sans-serif;font-size:13px;color:#b3261e">' + (photos.length - attachedPhotos) +
      ' photo(s) were too large to attach; they are in the Drive folder above.</p>';
  }
  const html = table_('New owner listing', COLUMNS.filter(c => OWNER_AUTO.indexOf(c) < 0 || c === 'Photos'), Object.assign({}, f, { 'Photos': String(photos.length) })) + note;
  const opts = { cc: OWNER_CC, htmlBody: html, name: 'Nexspace Property Registration', attachments: attachments };
  if (f['Email'] && /@/.test(f['Email'])) opts.replyTo = f['Email'];
  MailApp.sendEmail(OWNER_TO, data.subject || ('New owner listing: ' + title), 'A new property was registered. See the HTML version or the attached PDF.', opts);
  sheet.getRange(row, COLUMNS.indexOf('Email sent') + 1).setValue('Yes');
  return json_({ ok: true, v: 2, photos: photos.length });
}

function table_(heading, cols, f) {
  const rows = cols.map(c => '<tr><td style="padding:6px 12px;color:#5d6584;white-space:nowrap;vertical-align:top">' + esc_(c) +
    '</td><td style="padding:6px 12px;color:#1a2140">' + esc_(f[c] || '—').replace(/\n/g, '<br>') + '</td></tr>').join('');
  return '<div style="font-family:Arial,sans-serif"><h2 style="color:#1f2f8f;margin:0 0 12px">' + esc_(heading) + '</h2>' +
    '<table style="border-collapse:collapse;font-size:14px">' + rows + '</table></div>';
}

function clean_(s) {
  return String(s).replace(/[\\/:*?"<>|]+/g, '').trim().slice(0, 120);
}

// Opening the web app URL in a browser shows it is running; the owner form also uses this to check for version 2.
function doGet() {
  return json_({ ok: true, v: 2, tracker: true, service: 'Nexspace enquiry + property registration receiver' });
}

function setup() {
  getSheet_(SHEET_NAME, ENQUIRY_COLUMNS);
  formatTracker_(getTracker_());
  const copied = copyExistingEnquiries_();
  console.log('Enquiry Tracker ready. Existing enquiries copied: ' + copied);
  getFolder_(FOLDER_NAME);
  getSheet_(OWNER_SHEET_NAME, OWNER_COLUMNS);
  getFolder_(OWNER_FOLDER_NAME);
}

function getSheet_(name, columns) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.setFrozenRows(1);
  }
  // Keep the header row in step with the columns (new columns are added on the right).
  sh.getRange(1, 1, 1, columns.length).setValues([columns]).setFontWeight('bold');
  return sh;
}

function getFolder_(name) {
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function esc_(s) {
  return String(s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
