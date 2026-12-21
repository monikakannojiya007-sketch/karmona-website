/**
 * Karmona AI — website backend (Google Sheets + Apps Script, free)
 * ---------------------------------------------------------------
 * What it does
 *  - Receives every form from the website (quote, audit, waitlist)
 *  - Saves each one as a row in its own tab of this Google Sheet
 *  - Emails you an alert for every new lead
 *  - Sends the lead an automatic "we got your request" email (if they gave an email)
 *  - Blocks spam bots (honeypot), formula injection and repeat flooding
 *
 * Set up (5 minutes, once)
 *  1. Go to sheets.new → name it "Karmona AI Leads"
 *  2. Extensions → Apps Script → delete the sample code → paste this whole file → Save
 *  3. (Optional) set OWNER_EMAIL below; empty = your Google account email
 *  4. Deploy → New deployment → type: Web app
 *       Execute as: Me    |    Who has access: Anyone
 *     → Deploy → Authorize → copy the Web app URL (ends with /exec)
 *  5. Paste that URL into CONFIG.endpoint in index.html (or send it to Claude)
 */

const OWNER_EMAIL = 'karmona6ai@gmail.com';   // leave empty to use the Google account that owns this script, or put another email
const BRAND = 'Karmona AI';
const AUTO_REPLY = true;                  // send the lead a confirmation email

const TABS = { quote: 'Quotes', audit: 'Audit requests', waitlist: 'AI agent waitlist' };
const FIELDS = ['name', 'company', 'contact', 'city', 'website', 'service', 'budget', 'timeline', 'role', 'worry', 'message', 'consent'];

function doPost(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.website_hp) return json({ status: 'ignored' });                 // bot filled the hidden field
    if (!p.contact || !p.consent) return json({ status: 'missing_fields' });

    // simple flood guard: max 5 submissions per contact per 10 minutes
    const cache = CacheService.getScriptCache();
    const key = 'c_' + Utilities.base64Encode(String(p.contact)).slice(0, 200);
    const n = Number(cache.get(key) || 0);
    if (n >= 5) return json({ status: 'rate_limited' });
    cache.put(key, String(n + 1), 600);

    const tab = TABS[p.form] || 'Other';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(tab) || ss.insertSheet(tab);
    if (sh.getLastRow() === 0) {
      sh.appendRow(['Received', 'Status'].concat(FIELDS));
      sh.getRange(1, 1, 1, FIELDS.length + 2).setFontWeight('bold').setBackground('#ffe3d8');
      sh.setFrozenRows(1);
    }
    const clean = v => { v = String(v == null ? '' : v).slice(0, 2000); return /^[=+\-@]/.test(v) ? "'" + v : v; };
    sh.appendRow([new Date(), 'New'].concat(FIELDS.map(f => clean(p[f]))));

    // alert to you
    const owner = OWNER_EMAIL || Session.getEffectiveUser().getEmail();
    if (owner) {
      const lines = FIELDS.filter(f => p[f]).map(f => f + ': ' + clean(p[f])).join('\n');
      MailApp.sendEmail(owner, `[${BRAND}] New ${tab}: ${clean(p.company || p.name || p.contact)}`,
        lines + '\n\nOpen the sheet: ' + ss.getUrl());
    }

    // confirmation to the lead
    const email = String(p.contact).trim();
    if (AUTO_REPLY && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) {
      const what = { quote: 'your quote request', audit: 'your free loophole audit request', waitlist: 'your spot on the AI agent waitlist' }[p.form] || 'your request';
      MailApp.sendEmail(email, `${BRAND} — we've received ${what}`,
        `Hi ${p.name || 'there'},\n\nThank you for contacting ${BRAND}. We've received ${what} and will get back to you within one working day` +
        (p.form === 'audit' ? ' (your audit report within 48 hours)' : '') + `.\n\nTeam ${BRAND}`,
        { name: BRAND, replyTo: owner });
    }
    return json({ status: 'ok' });
  } catch (err) {
    return json({ status: 'error', message: String(err) });
  }
}

// Visit the /exec URL in a browser to check the backend is running
function doGet() { return json({ status: 'running', service: BRAND + ' website backend' }); }

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
