// Deploy once for all four landing pages. No read access to lead data is exposed.
const SPREADSHEET_ID = '1PAFypW_38WBLsTROAbTQMs0PXu3helLVBbl0Dth-i24';
const TREATMENTS = ['LHR', 'HIFU', 'Hydrafacial', 'IV Treatments'];
const HEADERS = ['Timestamp (IST)', 'Name', 'Mobile', 'Treatment', 'UTM Source', 'UTM Medium', 'UTM Campaign', 'UTM Term', 'UTM Content', 'GCLID', 'Ad Group', 'Landing Page'];

function setupSheets() {
  const book = SpreadsheetApp.openById(SPREADSHEET_ID);
  TREATMENTS.forEach(name => prepareSheet_(book, name));
}

function prepareSheet_(book, name) {
  const sheet = book.getSheetByName(name) || book.insertSheet(name);
  if (sheet.getLastRow() > 0) {
    const existing = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
    if (existing.join('|') !== HEADERS.join('|')) throw new Error('Existing sheet has different headers: ' + name);
  } else {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}

function text_(value) {
  const text = String(value == null ? '' : value).slice(0, 4000);
  // Prevent untrusted form fields from being interpreted as spreadsheet formulas.
  return /^[\s]*[=+@-]/.test(text) ? "'" + text : text;
}

function doGet() { return json_({ ok: true, service: 'Miss Skin lead backup' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!e || !e.postData || e.postData.contents.length > 50000) throw new Error('Invalid request');
    const lead = JSON.parse(e.postData.contents);
    if (lead.website || lead.company_website) throw new Error('Spam rejected');
    if (!TREATMENTS.includes(lead.treatment) || lead.sheet_name !== lead.treatment) throw new Error('Unknown treatment');
    if (!String(lead.name || '').trim() || !/^[6-9]\d{9}$/.test(String(lead.mobile || ''))) throw new Error('Invalid contact');
    if (lead.consent_agreed !== true) throw new Error('Consent required');
    if (!/^[a-zA-Z0-9_-]{10,100}$/.test(lead.submission_id || '')) throw new Error('Invalid submission ID');
    lock.waitLock(20000);
    const sheet = prepareSheet_(SpreadsheetApp.openById(SPREADSHEET_ID), lead.treatment);
    // Store submission IDs as timestamp-cell notes, keeping exactly the requested 12 columns.
    const count = sheet.getLastRow() - 1;
    if (count && sheet.getRange(2, 1, count, 1).getNotes().some(row => row[0] === lead.submission_id)) {
      return json_({ ok: true, duplicate: true });
    }
    const values = [Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss'),
      lead.name, lead.mobile, lead.treatment, lead.utm_source, lead.utm_medium,
      lead.utm_campaign, lead.utm_term, lead.utm_content, lead.gclid, lead.ad_group, lead.landing_page].map(text_);
    const row = sheet.getLastRow() + 1;
    sheet.getRange(row, 1, 1, HEADERS.length).setNumberFormat('@').setValues([values]);
    sheet.getRange(row, 1).setNote(lead.submission_id);
    SpreadsheetApp.flush();
    return json_({ ok: true });
  } catch (error) {
    console.error('Lead backup failed: ' + error.message);
    return json_({ ok: false, error: 'Submission could not be saved' });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}
