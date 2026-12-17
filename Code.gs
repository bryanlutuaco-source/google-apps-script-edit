/**
 * JFC COOP — MULTI-PURPOSE LOAN APPLICATION (Google Apps Script Web App)
 * =====================================================================
 * SETUP (one time):
 *  1. Go to https://script.google.com  →  New project.
 *  2. Paste this file into "Code.gs".
 *  3. Click  +  → HTML  → name it exactly:  Index   → paste Index.html content.
 *  4. Edit the CONFIG block below (sheet ID, logo URL, emails).
 *     In this repository the sheet ID and email addresses are PLACEHOLDERS:
 *     put your real values back in the Apps Script editor before you save.
 *  5. Select the function "setup" in the toolbar → Run → allow permissions.
 *     (This creates the response spreadsheet and prints its link in the log.)
 *  6. Deploy → New deployment → type "Web app"
 *       Execute as:      Me
 *       Who has access:  Anyone within your Workspace domain  (recommended)
 *                        or "Anyone" if non-domain members must apply.
 *  7. Copy the Web App URL and share it with members.
 *
 *  After any code change: Deploy → Manage deployments → Edit → Version: New → Deploy.
 */

const CONFIG = {
  // Responses spreadsheet "JFC Coop — Multi-Purpose Loan Applications" in your Drive.
  // PLACEHOLDER: replace with your real spreadsheet ID.
  SHEET_ID: 'YOUR_RESPONSES_SHEET_ID',
  SHEET_NAME: 'Loan Applications',

  // Private Drive folder for uploaded payslips/IDs. Blank = auto-create on first run.
  DOCS_FOLDER_ID: '',

  // The JFC Coop logo is already built into Index.html. Fill this in only to
  // swap it: https://lh3.googleusercontent.com/d/<FILE_ID> (Drive, link-shared).
  LOGO_URL: '',

  COOP_NAME: 'JFC Coop',
  PROMO_NAME: 'Christmas Loan Promo',
  COOP_FULL_NAME: "Jollibee Foods Corporation Employees' Multi-Purpose Cooperative",
  COOP_EMAIL: 'loans@example.com',   // PLACEHOLDER: the coop's loans email

  // Loan amount range a member can apply for (pesos).
  MIN_LOAN: 3000,
  MAX_LOAN: 50000,

  // Allowed terms by amount. First rule whose "upTo" covers the amount wins.
  //   ₱3,000 – ₱4,999 → 3 months · exactly ₱5,000 → 3 or 6 · above ₱5,000 → 3, 6, 9 or 12
  TERM_RULES: [
    { upTo: 4999.99, terms: [3] },
    { upTo: 5000,    terms: [3, 6] },
    { upTo: Infinity, terms: [3, 6, 9, 12] }
  ],

  SEND_CONFIRMATION_TO_APPLICANT: true,
  NOTIFY_ADMIN: true,
  ADMIN_EMAIL: 'loans@example.com',   // PLACEHOLDER: who gets new-application alerts

  TIMEZONE: 'Asia/Manila',

  // Anti-spam: max submissions per email / per signed-in account in 10 minutes.
  MAX_SUBMITS_PER_10_MIN: 3
};

/* =========================== SECURITY NOTES ===========================
 * • Everything in this .gs file runs ONLY on Google's servers. Browsers never
 *   receive it — only the HTML returned by doGet(). The spreadsheet ID, admin
 *   email and any secret below are never sent to applicants.
 * • Put real secrets (API keys, tokens) in Script Properties, NOT in code:
 *     Project Settings (⚙) → Script Properties → Add property
 *   then read them server-side with getSecret_('NAME'). This form needs no
 *   API key at all; the helper is here in case you add one later.
 * • The responses spreadsheet is created in YOUR Drive and set to PRIVATE
 *   (only you). Share it only with named coop staff, and keep 2-Step
 *   Verification on for every account with access.
 * • Deploy with "Execute as: Me" and "Who has access: Anyone within <your
 *   Workspace domain>" so only signed-in coop accounts can open the form.
 * ===================================================================== */

/** Read a secret stored in Script Properties (server-side only). */
function getSecret_(name) {
  return PropertiesService.getScriptProperties().getProperty(name);
}

const HEADERS = [
  'Timestamp', 'Reference No.', 'Status', 'Email',
  'Loan Amount', 'Terms (months)',
  'First Name', 'Middle Name', 'Last Name', 'Civil Status', 'Date of Birth',
  'Home Address (No./Street/Subd.)', 'Barangay', 'Municipality/City', 'Mobile Number',
  'Company', 'Location (Dept/Store)', 'Position', 'Employee/SAP No.', 'Date of Employment',
  'Superior Name', 'Superior Position', 'Superior Contact',
  'Data Consent', 'Promissory Note', 'Payroll Deduction Authority', 'Loan Policy Agreement',
  'Loan Proceeds Authorization', 'Certification', 'Payslip / Retained Member',
  'Typed Signature', 'Signed-in Google Account',
  'Payslip File', 'ID File', 'Documents Folder', 'Retained Member Status'
];

/* ---------------------------- WEB APP ---------------------------- */

function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  let userEmail = '';
  try { userEmail = Session.getActiveUser().getEmail() || ''; } catch (e) {}
  t.config = JSON.stringify({
    logoUrl: CONFIG.LOGO_URL,
    coopName: CONFIG.COOP_NAME,
    coopFullName: CONFIG.COOP_FULL_NAME,
    coopEmail: CONFIG.COOP_EMAIL,
    minLoan: CONFIG.MIN_LOAN,
    maxLoan: CONFIG.MAX_LOAN,
    termRules: CONFIG.TERM_RULES.map(r => ({ upTo: r.upTo === Infinity ? null : r.upTo, terms: r.terms })),
    userEmail: userEmail
  });
  return t.evaluate()
    .setTitle(CONFIG.COOP_NAME + ' | ' + CONFIG.PROMO_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // DEFAULT blocks other websites from embedding this form (anti-clickjacking).
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/** Run once from the editor to authorize, create the sheet and lock it down. */
function setup() {
  const sh = getSheet_();
  sh.getParent().setSpreadsheetTimeZone(CONFIG.TIMEZONE); // Asia/Manila
  formatColumns_(sh);
  const docs = getDocsFolder_();
  docs.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  Logger.log('Documents folder (private): ' + docs.getUrl());
  const file = DriveApp.getFileById(sh.getParent().getId());
  file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); // only you + people you add by name
  Logger.log('Responses sheet (private): ' + sh.getParent().getUrl());
  Logger.log('Editors: ' + file.getEditors().map(u => u.getEmail()).join(', ') + ' | Viewers: ' +
             (file.getViewers().map(u => u.getEmail()).join(', ') || 'none'));
}

/** Run anytime to check who can see the responses. */
function auditAccess() { setup(); }

/* --------------------------- SUBMISSION --------------------------- */

function submitLoan(d) {
  if (!d || typeof d !== 'object') throw new Error('No data received.');
  const docsIn = d.docs; delete d.docs;
  if (JSON.stringify(d).length > 20000) throw new Error('Submission too large.');
  d.docs = docsIn;
  if (d.website) return { ok: true, ref: 'MPL-000000-0000' }; // honeypot: bots fill hidden field

  // Keep only the fields we expect (ignore anything extra a tampered page sends).
  const ALLOWED = ['email','amount','terms','firstName','middleName','lastName','civilStatus','dob','address',
    'barangay','city','mobile','company','location','position','employeeNo','dateEmployed','supName',
    'supPosition','supContact','consent','agreePromissory','agree2','agree3','agreeProceeds','certify',
    'payslip','signature','docs','retainedStatus'];
  const clean = {};
  ALLOWED.forEach(k => { if (k in d) clean[k] = d[k]; });
  d = clean;

  // ---- server-side validation (never trust the browser alone) ----
  const req = ['email', 'amount', 'terms', 'firstName', 'middleName', 'lastName', 'civilStatus',
               'dob', 'address', 'barangay', 'city', 'mobile', 'company',
               'supName', 'supPosition', 'signature', 'payslip'];
  // Employment details are not required for Retained Members (the form locks them).
  const retainedCo = d.company === 'Retained Member';
  if (!retainedCo) req.push('location', 'position', 'employeeNo', 'dateEmployed');
  req.forEach(k => { if (!String(d[k] || '').trim()) throw new Error('Missing required field: ' + k); });
  const RETAINED_STATUSES = ['Employed', 'With Business', 'Unemployed'];
  if (retainedCo) {
    if (RETAINED_STATUSES.indexOf(d.retainedStatus) < 0) throw new Error('Please choose your current status (Employed, With Business or Unemployed).');
    d.location = 'N/A'; d.position = 'N/A'; d.employeeNo = 'N/A'; d.dateEmployed = '';
  } else if (d.company === "Member's Dependent") {
    if (RETAINED_STATUSES.indexOf(d.retainedStatus) < 0) throw new Error('Please choose your current status (Employed, With Business or Unemployed).');
  } else { d.retainedStatus = ''; }

  ['consent', 'agreePromissory', 'agree2', 'agree3', 'agreeProceeds', 'certify'].forEach(k => {
    if (d[k] !== true) throw new Error('All agreements must be accepted.');
  });
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.email)) throw new Error('Invalid email address.');
  if (!/^09\d{9}$/.test(String(d.mobile))) throw new Error('Mobile number must be 09xxxxxxxxx.');
  const amount = Number(d.amount);
  if (!(amount > 0)) throw new Error('Invalid loan amount.');
  if (amount < CONFIG.MIN_LOAN) throw new Error('The minimum loan amount is ₱' + CONFIG.MIN_LOAN.toLocaleString('en-PH') + '.');
  if (amount > CONFIG.MAX_LOAN) throw new Error('The maximum loan amount is ₱' + CONFIG.MAX_LOAN.toLocaleString('en-PH') + '.');
  if ([3, 6, 9, 12].indexOf(Number(d.terms)) < 0) throw new Error('Invalid loan term.');
  const allowedTerms = allowedTerms_(amount);
  if (allowedTerms.indexOf(Number(d.terms)) < 0)
    throw new Error('For ₱' + amount.toLocaleString('en-PH') + ', you can choose ' + allowedTerms.join(' or ') + ' months only.');
  if (['send', 'retained'].indexOf(d.payslip) < 0) throw new Error('Invalid document option.');
  if (retainedCo && d.payslip !== 'retained') throw new Error('Retained Members must choose "I am a Retained Member" and upload their latest company ID.');
  if (!retainedCo && d.payslip !== 'send') throw new Error('Please upload your 1-month recent payslip and valid ID. The Retained Member option is only for Retained Members.');
  const blobs = checkDocs_(d);   // validates required uploads (type, size, real file content)

  let signedIn = '';
  try { signedIn = Session.getActiveUser().getEmail() || ''; } catch (e) {}

  // Rate limit (anti-spam / anti-flooding)
  const cache = CacheService.getScriptCache();
  const rlKey = 'rl_' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, (signedIn || d.email).toLowerCase()));
  const count = Number(cache.get(rlKey) || 0);
  if (count >= CONFIG.MAX_SUBMITS_PER_10_MIN) throw new Error('Too many submissions. Please try again in 10 minutes.');
  cache.put(rlKey, String(count + 1), 600);

  // Save uploads into a private per-application folder (before taking the sheet lock).
  const fullName = [d.firstName, d.middleName, d.lastName].join(' ');
  const appFolder = getDocsFolder_().createFolder(
    Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMdd-HHmmss') + ' ' + String(fullName).slice(0, 80));
  const files = {};
  Object.keys(blobs).forEach(k => { files[k] = blobs[k].map(b => appFolder.createFile(b)); });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let ref;
  try {
    const sh = getSheet_();
    const tz = sh.getParent().getSpreadsheetTimeZone();
    const now = new Date();
    ref = 'MPL-' + Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyMMdd') + '-' +
          String(sh.getLastRow()).padStart(4, '0');

    const row = [
      now, ref, 'For Review', t_(d.email),
      amount, Number(d.terms),
      t_(d.firstName), t_(d.middleName), t_(d.lastName), t_(d.civilStatus), date_(d.dob, tz),
      t_(d.address), t_(d.barangay), t_(d.city), t_(d.mobile),
      t_(d.company), t_(d.location), t_(d.position), t_(d.employeeNo), date_(d.dateEmployed, tz),
      t_(d.supName), t_(d.supPosition), t_(d.supContact),
      'I Agree', 'I Agree', 'I Agree', 'I Agree', 'I Agree', 'I Agree',
      d.payslip === 'retained' ? 'Retained Member (uploaded company ID)' : 'Uploaded payslip & ID',
      t_(d.signature), signedIn,
      files.payslip ? files.payslip.map(f => f.getUrl()).join('\n') : '', files.id ? files.id.map(f => f.getUrl()).join('\n') : '', appFolder.getUrl(),
      t_(d.retainedStatus)
    ];
    sh.appendRow(row);
    const r = sh.getLastRow();
    sh.getRange(r, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(r, 5).setNumberFormat('₱#,##0.00');
    sh.getRange(r, 11).setNumberFormat('mmm d, yyyy');
    sh.getRange(r, 20).setNumberFormat('mmm d, yyyy');
  } finally {
    lock.releaseLock();
  }
  try {
    appFolder.setName(ref + ' — ' + fullName);
    Object.keys(files).forEach(k => files[k].forEach((f, i) => {
      const m = blobs[k][i].getContentType();
      f.setName(ref + (k === 'payslip' ? ' Payslip' : ' ID') + (files[k].length > 1 ? ' ' + (i + 1) : '') +
        (m === 'application/pdf' ? '.pdf' : m === 'image/png' ? '.png' : '.jpg'));
    }));
  } catch (e) { console.error('Rename failed: ' + e); }
  d._folderUrl = appFolder.getUrl();

  try { sendEmails_(d, ref, amount); } catch (e) { console.error('Email failed: ' + e); }
  return { ok: true, ref: ref };
}

/* ----------------------------- HELPERS ----------------------------- */

/** Terms (months) allowed for a loan amount, per CONFIG.TERM_RULES. */
function allowedTerms_(amount) {
  const rule = CONFIG.TERM_RULES.find(r => amount <= r.upTo);
  return rule ? rule.terms : [];
}

const DOC_TYPES_ = {
  'image/jpeg': b => b[0] === -1 && b[1] === -40,                       // FF D8
  'image/png': b => b[0] === -119 && b[1] === 80 && b[2] === 78,        // 89 50 4E
  'application/pdf': b => b[0] === 37 && b[1] === 80 && b[2] === 68     // %PD
};
const MAX_DOC_BYTES_ = 6 * 1024 * 1024;

/** Validate uploaded documents and turn them into Blobs. */
function checkDocs_(d) {
  const need = d.payslip === 'retained' ? ['id'] : ['payslip', 'id'];
  const docs = d.docs || {};
  const out = {};
  need.forEach(k => {
    const label = k === 'payslip' ? 'payslip' : 'ID';
    const list = Array.isArray(docs[k]) ? docs[k] : (docs[k] ? [docs[k]] : []);   // 1 or 2 files per document
    if (!list.length) throw new Error('Please upload your ' + label + '.');
    if (list.length > 2) throw new Error('You can upload up to 2 files for your ' + label + '.');
    out[k] = list.map(f => {
      if (!f || !f.data || !f.mime) throw new Error('Please upload your ' + label + '.');
      if (!DOC_TYPES_[f.mime]) throw new Error('Your ' + label + ' must be a JPG, PNG or PDF file.');
      let bytes;
      try { bytes = Utilities.base64Decode(String(f.data)); } catch (e) { throw new Error('Your ' + label + ' file could not be read.'); }
      if (bytes.length > MAX_DOC_BYTES_) throw new Error('Your ' + label + ' file is too large (max 5 MB).');
      if (!DOC_TYPES_[f.mime](bytes)) throw new Error('Your ' + label + ' file is not a valid ' + f.mime.split('/')[1].toUpperCase() + '.');
      return Utilities.newBlob(bytes, f.mime, label);
    });
  });
  return out;
}

/** Private Drive folder that holds every application's documents. */
function getDocsFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = CONFIG.DOCS_FOLDER_ID || props.getProperty('DOCS_FOLDER_ID');
  if (id) return DriveApp.getFolderById(id);
  const f = DriveApp.createFolder(CONFIG.COOP_NAME + ' — Loan Documents (CONFIDENTIAL)');
  f.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  props.setProperty('DOCS_FOLDER_ID', f.getId());
  return f;
}

/** Add any header columns missing from an older sheet (e.g. the new document columns). */
function ensureHeaders_(sh) {
  const have = sh.getLastColumn();
  if (have >= HEADERS.length) return;
  const start = have + 1, n = HEADERS.length - have;
  sh.getRange(1, start, 1, n).setValues([HEADERS.slice(have)])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground('#0A2A5E').setWrap(true)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setColumnWidths(start, n, 220);
}

function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = CONFIG.SHEET_ID || props.getProperty('SHEET_ID');
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create(CONFIG.COOP_NAME + ' — Multi-Purpose Loan Applications');
    props.setProperty('SHEET_ID', ss.getId());
  }
  let sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets()[0].getLastRow() === 0 ? ss.getSheets()[0] : ss.insertSheet();
    sh.setName(CONFIG.SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold').setFontColor('#ffffff').setBackground('#0A2A5E').setWrap(true);
    sh.setFrozenRows(1);
    sh.getRange('E:E').setNumberFormat('₱#,##0.00');
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('K:K').setNumberFormat('mmm d, yyyy');
    sh.getRange('T:T').setNumberFormat('mmm d, yyyy');
    // Status dropdown for the loans team
    sh.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['For Review', 'Approved', 'Released', 'Declined', 'On Hold'], true).build());
  }
  ensureHeaders_(sh);
  return sh;
}

/** Text cleaner: trims, caps length, blocks formula injection, keeps leading zeros. */
function t_(v) {
  let s = String(v == null ? '' : v).trim().slice(0, 500);
  if (/^[=+\-@\d]/.test(s)) s = "'" + s;
  return s;
}

/** "yyyy-mm-dd" → a date at midnight in the SPREADSHEET's time zone (no stray hours). */
function date_(v, tz) {
  const s = String(v || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return '';
  return Utilities.parseDate(s, tz || CONFIG.TIMEZONE, 'yyyy-MM-dd');
}

/** Apply display formats to the date/amount columns (whole column). */
function formatColumns_(sh) {
  const n = sh.getMaxRows() - 1;
  sh.getRange(2, 1, n, 1).setNumberFormat('yyyy-mm-dd hh:mm');   // A Timestamp
  sh.getRange(2, 5, n, 1).setNumberFormat('₱#,##0.00');          // E Loan Amount
  sh.getRange(2, 11, n, 1).setNumberFormat('mmm d, yyyy');       // K Date of Birth
  sh.getRange(2, 20, n, 1).setNumberFormat('mmm d, yyyy');       // T Date of Employment
}

/**
 * ONE-TIME FIX for rows already saved: removes the time from Date of Birth and
 * Date of Employment and shows them as dates only. Safe to run more than once.
 */
function fixDates() {
  const sh = getSheet_();
  const tz = sh.getParent().getSpreadsheetTimeZone();
  const last = sh.getLastRow();
  if (last >= 2) {
    [11, 20].forEach(col => {
      const rng = sh.getRange(2, col, last - 1, 1);
      const vals = rng.getValues().map(r => {
        const v = r[0];
        if (!(v instanceof Date)) return [v];
        // Use the date as it appears in the sheet's time zone, then store it at midnight.
        return [Utilities.parseDate(Utilities.formatDate(v, tz, 'yyyy-MM-dd'), tz, 'yyyy-MM-dd')];
      });
      rng.setValues(vals);
    });
  }
  formatColumns_(sh);
  Logger.log('Dates fixed for ' + Math.max(0, last - 1) + ' row(s).');
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function sendEmails_(d, ref, amount) {
  const peso = '₱' + amount.toLocaleString('en-PH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const name = [d.firstName, d.middleName, d.lastName].join(' ');
  const rows = [
    ['Reference No.', ref], ['Loan Amount', peso], ['Terms', d.terms + ' months'],
    ['Company', d.company], ['Mobile', d.mobile]
  ].map(r => '<tr><td style="padding:8px 12px;color:#777">' + r[0] +
    '</td><td style="padding:8px 12px;font-weight:600">' + esc_(r[1]) + '</td></tr>').join('');

  const reminder = '<p style="background:#EEF5FF;padding:12px 14px;border-radius:8px">📎 We received your ' +
    (d.payslip === 'retained' ? 'latest company ID' : '1-month payslip and valid ID') +
    '. They are stored privately and only the loans team can view them.</p>';

  const html =
    '<div style="font-family:Arial,sans-serif;max-width:560px;margin:auto;border:1px solid #eee;border-radius:12px;overflow:hidden">' +
    '<div style="background:#0A2A5E;color:#fff;padding:20px 24px"><div style="font-size:13px;opacity:.85">' +
    esc_(CONFIG.COOP_NAME) + ' · ' + esc_(CONFIG.PROMO_NAME) + ' 🎄</div><div style="font-size:20px;font-weight:700">Loan application received</div></div>' +
    '<div style="padding:20px 24px;color:#222"><p>Hi ' + esc_(d.firstName) + ',</p>' +
    '<p>Thank you! We received your Multi-Purpose Loan application. Please expect an update until December 22, 2026.</p>' +
    '<table style="border-collapse:collapse;width:100%;background:#fafafa;border-radius:8px">' + rows + '</table>' +
    reminder + '<p style="color:#888;font-size:12px">' + esc_(CONFIG.COOP_FULL_NAME) + '</p></div></div>';

  if (CONFIG.SEND_CONFIRMATION_TO_APPLICANT) {
    MailApp.sendEmail({ to: d.email, subject: '🎄 ' + CONFIG.COOP_NAME + ' ' + CONFIG.PROMO_NAME + ' – Application ' + ref, htmlBody: html,
                        replyTo: CONFIG.COOP_EMAIL, name: CONFIG.COOP_NAME });
  }
  if (CONFIG.NOTIFY_ADMIN && CONFIG.ADMIN_EMAIL) {
    MailApp.sendEmail({ to: CONFIG.ADMIN_EMAIL,
      subject: 'New ' + CONFIG.PROMO_NAME + ' application ' + ref + ' — ' + name + ' (' + peso + ')',
      htmlBody: '<p>New application from <b>' + esc_(name) + '</b> (' + esc_(d.email) + ').</p>' +
                '<p><a href="' + getSheet_().getParent().getUrl() + '">Open responses sheet</a> · ' +
                '<a href="' + d._folderUrl + '">Open uploaded documents</a></p>',
      name: CONFIG.COOP_NAME + ' Loan Form' });
  }
}
