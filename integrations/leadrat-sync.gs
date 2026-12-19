/**
 * Radiance Everbloom — Google Sheet → LeadRat sync (Google Apps Script)
 *
 * Paste into the lead-tracker sheet: Extensions → Apps Script.
 * Every minute it looks for rows whose `leadrat_status` is empty, sends
 * them to LeadRat's Website integration API, and writes the result back
 * into `leadrat_status` / `leadrat_response`.
 *
 * Setup (once):
 *   1. Project Settings → Script properties → add LEADRAT_API_KEY
 *      (from LeadRat: Global Config → Integrations → Website → the Excel file).
 *   2. Run `installTrigger` once and allow the permissions.
 *   3. Optional: run `syncLeadsToLeadRat` by hand to push existing rows now.
 *
 * Rows whose Name starts with "TEST - " are marked SKIPPED_TEST and never sent.
 * To retry a failed row, clear its `leadrat_status` cell.
 */

const LR = {
  ENDPOINT: 'https://connect.leadrat.com/api/v1/integration/Website',
  SHEET_NAME: 'Sheet1',
  PROJECT: 'Radiance Everbloom',
  SUBSOURCE_DEFAULT: 'Landing Page', // used when a lead has no utm_source
  CITY: 'Chennai',
  STATE: 'Tamil Nadu',
  LOCATION: 'Vanagaram',
  TIMEZONE: 'Asia/Kolkata',
  MAX_PER_RUN: 50
};

function installTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncLeadsToLeadRat')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncLeadsToLeadRat').timeBased().everyMinutes(1).create();
}

function syncLeadsToLeadRat() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return; // another run is still working
  try {
    const apiKey = PropertiesService.getScriptProperties().getProperty('LEADRAT_API_KEY');
    if (!apiKey) throw new Error('Set the LEADRAT_API_KEY script property first.');

    const sheet = SpreadsheetApp.getActive().getSheetByName(LR.SHEET_NAME);
    const values = sheet.getDataRange().getValues();
    if (values.length < 2) return;
    const col = headerIndex_(values[0]);
    ['Name', 'Phone', 'leadrat_status', 'leadrat_response'].forEach(h => {
      if (col[h] === undefined) throw new Error('Missing column: ' + h);
    });

    let sent = 0;
    for (let r = 1; r < values.length && sent < LR.MAX_PER_RUN; r++) {
      const row = values[r];
      const get = h => (col[h] === undefined ? '' : String(row[col[h]] == null ? '' : row[col[h]]).trim());
      if (get('leadrat_status')) continue;              // already handled
      const name = get('Name');
      const phone = get('Phone');
      if (!name && !phone) continue;                    // empty row
      const statusCell = sheet.getRange(r + 1, col['leadrat_status'] + 1);
      const respCell = sheet.getRange(r + 1, col['leadrat_response'] + 1);

      if (/^TEST - /.test(name)) { statusCell.setValue('SKIPPED_TEST'); continue; }
      const ph = splitPhone_(phone);
      if (!ph) { statusCell.setValue('SKIPPED_NO_PHONE'); respCell.setValue('Phone: ' + phone); continue; }

      statusCell.setValue('SENDING'); SpreadsheetApp.flush();
      const result = sendLead_(apiKey, buildLead_(get, name, ph, row[col['Date']]));
      statusCell.setValue(result.ok ? 'SENT' : 'ERROR ' + result.code);
      respCell.setValue(String(result.body).slice(0, 4000));
      sent++;
    }
  } finally {
    lock.releaseLock();
  }
}

function buildLead_(get, name, ph, dateValue) {
  const pick = (...hs) => hs.map(get).find(v => v) || '';
  const utmSource = pick('utm_source', 'UTM Source');
  const utmMedium = pick('utm_medium', 'UTM Medium');
  const utmCampaign = pick('utm_campaign', 'UTM Campaign');
  const utmTerm = pick('utm_term', 'UTM Term');
  const utmContent = get('utm_content');
  const gclid = pick('GCLID', 'gclid');
  const config = get('configuration');
  const page = pick('landing_page', 'page_url');

  const when = dateValue instanceof Date ? dateValue : (dateValue ? new Date(dateValue) : new Date());
  const d = isNaN(when) ? new Date() : when;

  const notes = [
    config && 'Configuration: ' + config,
    utmSource && 'utm_source: ' + utmSource,
    utmMedium && 'utm_medium: ' + utmMedium,
    utmCampaign && 'utm_campaign: ' + utmCampaign,
    utmTerm && 'utm_term: ' + utmTerm,
    utmContent && 'utm_content: ' + utmContent,
    gclid && 'gclid: ' + gclid,
    page && 'Page: ' + page
  ].filter(Boolean).join(' | ');

  return {
    name: name || 'Website Lead',
    mobile: ph.mobile,
    countryCode: ph.countryCode,
    email: get('Email'),
    project: LR.PROJECT,
    city: LR.CITY,
    state: LR.STATE,
    location: LR.LOCATION,
    subSource: utmSource || LR.SUBSOURCE_DEFAULT,
    notes: notes,
    submittedDate: Utilities.formatDate(d, LR.TIMEZONE, 'dd-MM-yyyy'),
    submittedTime: Utilities.formatDate(d, LR.TIMEZONE, 'HH:mm:ss'),
    additionalProperties: {
      EnquiredFor: 'Buy',
      Configuration: config,
      utm_source: utmSource,
      utm_medium: utmMedium,
      utm_campaign: utmCampaign,
      utm_term: utmTerm,
      utm_content: utmContent,
      gclid: gclid
    }
  };
}

function sendLead_(apiKey, payload) {
  try {
    const res = UrlFetchApp.fetch(LR.ENDPOINT, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'API-Key': apiKey },
      payload: JSON.stringify([payload]), // LeadRat expects a list of leads
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    return { ok: code >= 200 && code < 300, code: code, body: res.getContentText() || ('HTTP ' + code) };
  } catch (e) {
    return { ok: false, code: 'EXCEPTION', body: String(e) };
  }
}

/** "+919876543210" / "919876543210" / "9876543210" → {countryCode:"91", mobile:"9876543210"} */
function splitPhone_(raw) {
  const d = String(raw || '').replace(/\D/g, '');
  const hasPlus = /^\s*\+/.test(String(raw || ''));
  if (d.length === 10 && !hasPlus) return { countryCode: '91', mobile: d };
  if (d.length === 12 && d.startsWith('91')) return { countryCode: '91', mobile: d.slice(2) };
  // country codes offered on the website form (longest first)
  const cc = ['971', '968', '966', '974', '965', '65', '60', '44', '61', '91', '1']
    .find(c => d.startsWith(c) && d.length - c.length >= 7);
  if (cc) return { countryCode: cc, mobile: d.slice(cc.length) };
  if (d.length >= 7) return { countryCode: '', mobile: d };
  return null;
}

function headerIndex_(headers) {
  const m = {};
  headers.forEach((h, i) => { const k = String(h).trim(); if (k && m[k] === undefined) m[k] = i; });
  return m;
}
