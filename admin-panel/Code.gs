/**
 * Karmona AI — Admin Panel (Google Apps Script web app)
 * Reads and updates the leads saved by the website backend in the "Karmona AI Leads" sheet.
 *
 * Deploy as: Web app · Execute as: Me · Who has access: Only myself
 * (so only the owner's Google account can open it).
 */
const SHEET_ID = '1ThdDlLcjAwkblVxWJQmzklBbb1L0rQY5H_8ahVzg9lU';
const TABS = ['Quotes', 'Audit requests', 'AI agent waitlist'];
const STATUSES = ['New', 'Contacted', 'Qualified', 'Proposal sent', 'Won', 'Lost'];
const SITE_URL = 'https://karmonaai.com';

function doGet() {
  assertOwner_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Karmona AI — Admin')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Extra safety on top of "Only myself": the viewer must be the script owner.
function assertOwner_() {
  const me = Session.getEffectiveUser().getEmail();
  const viewer = Session.getActiveUser().getEmail();
  if (!viewer || viewer !== me) throw new Error('Not authorised');
}

function getData() {
  assertOwner_();
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const leads = [];
  TABS.forEach(tab => {
    const sh = ss.getSheetByName(tab);
    if (!sh || sh.getLastRow() < 2) return;
    const values = sh.getDataRange().getValues();
    const head = values[0].map(String);
    for (let i = 1; i < values.length; i++) {
      const r = values[i];
      if (r.every(c => c === '' || c === null)) continue;
      const o = { _tab: tab, _row: i + 1 };
      head.forEach((h, j) => {
        const v = r[j];
        o[h] = v instanceof Date ? v.toISOString() : (v == null ? '' : String(v));
      });
      leads.push(o);
    }
  });
  return { leads, statuses: STATUSES, sheetUrl: ss.getUrl(), siteUrl: SITE_URL, owner: Session.getEffectiveUser().getEmail() };
}

function updateLead(tab, row, status, notes) {
  assertOwner_();
  if (TABS.indexOf(tab) < 0) throw new Error('Unknown tab');
  row = Number(row);
  if (!(row >= 2)) throw new Error('Bad row');
  if (STATUSES.indexOf(status) < 0) throw new Error('Unknown status');
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName(tab);
  if (row > sh.getLastRow()) throw new Error('Row not found');
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  let sCol = head.indexOf('Status') + 1;
  let nCol = head.indexOf('Notes') + 1;
  if (!nCol) { nCol = head.length + 1; sh.getRange(1, nCol).setValue('Notes').setFontWeight('bold').setBackground('#ffe3d8'); }
  if (sCol) sh.getRange(row, sCol).setValue(status);
  const clean = String(notes || '').slice(0, 2000);
  sh.getRange(row, nCol).setValue(/^[=+\-@]/.test(clean) ? "'" + clean : clean);
  return true;
}
