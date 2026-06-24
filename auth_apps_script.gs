// Vivek Finance - Auth & Submissions proxy
// Deploy as Web App. Execute as: Me. Who has access: Anyone.
//
// Two responsibilities:
//   1. Authenticate against the SHEET_ID spreadsheet (looking up User ID column)
//   2. Accept form submissions and append rows into a separate "submissions"
//      spreadsheet, auto-created on first use, with 3 tabs:
//          Account Opening | KYC Form | Modification
//      Each row begins with Date | Time | User ID, then the form fields.
//
// Endpoint contract:
//   action=login (default if omitted) - body: userid, password
//   action=submit - body: form (account_opening|kyc|modification),
//                         userid, plus every form field as a flat key.

const SHEET_ID = '1taIJ5YyrJAbEJ8vLGqGScyrzWbtEeeJ_Zx_nktAn85Y';
const TZ = 'Asia/Kolkata';

const SUBMISSION_TABS = {
  'sole account opening': 'Sole Account Opening',
  'sole kyc': 'Sole KYC',
  'sole modification': 'Sole Modification',
  'joint account opening': 'Joint Account Opening',
  'joint kyc': 'Joint KYC',
  'joint modification': 'Joint Modification',
  'corporate account opening': 'Corporate Account Opening',
  'corporate kyc': 'Corporate KYC',
  'corporate modification': 'Corporate Modification',
  'huf account opening': 'HUF Account Opening',
  'huf kyc': 'HUF KYC',
  'huf modification': 'HUF Modification'
};

function doPost(e) { return handle(e); }
function doGet(e)  { return handle(e); }

function handle(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || 'login').toLowerCase();
    if (action === 'submit') return handleSubmit(params);
    return handleLogin(params);
  } catch (err) {
    return json({ ok: false, error: 'server_error', detail: String(err) });
  }
}

// ---------------------------------------------------------------------------
// Login
// ---------------------------------------------------------------------------

function handleLogin(params) {
  const userId = String(params.userid || params.userId || params.user_id || params.email || '').trim().toLowerCase();
  const password = String(params.password || '');
  if (!userId || !password) return json({ ok: false, error: 'missing_credentials' });

  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return json({ ok: false, error: 'no_users' });

  const headers = data[0].map(function (h) { return String(h).trim().toLowerCase(); });
  const userIdCol   = findCol(headers, ['user id', 'userid', 'user_id', 'username', 'login', 'id']);
  const emailCol    = findCol(headers, ['email', 'mail', 'e-mail', 'emailid', 'email id']);
  const passwordCol = findCol(headers, ['password', 'passwords', 'pwd', 'pass']);
  const activeCol   = findCol(headers, ['active', 'enabled', 'status']);

  const identityCol = userIdCol >= 0 ? userIdCol : emailCol;
  if (identityCol < 0 || passwordCol < 0) return json({ ok: false, error: 'sheet_misconfigured' });

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var rowIdentity = String(row[identityCol] || '').trim().toLowerCase();
    var rowPassword = String(row[passwordCol] || '');
    if (rowIdentity !== userId || rowPassword !== password) continue;

    if (activeCol >= 0) {
      var raw = row[activeCol];
      var v = String(raw).trim().toLowerCase();
      var isActive = raw === true || raw === 1 || v === '' || v === 'true' || v === 'yes' || v === 'y' || v === '1' || v === 'active';
      if (!isActive) return json({ ok: false, error: 'inactive' });
    }
    return json({ ok: true, userId: rowIdentity });
  }
  return json({ ok: false, error: 'invalid_credentials' });
}

// ---------------------------------------------------------------------------
// Submissions
// ---------------------------------------------------------------------------

function handleSubmit(params) {
  const formType = String(params.form || '').toLowerCase();
  const tabName = SUBMISSION_TABS[formType] || 'Submissions';

  const userId = String(params.userid || params.userId || '').trim();

  const ss = getSubmissionsSpreadsheet();
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) sheet = ss.insertSheet(tabName);

  // Combine names
  function mergeName(pfx, f, m, l) {
    var arr = [];
    if (pfx) arr.push(pfx);
    if (f) arr.push(f);
    if (m) arr.push(m);
    if (l) arr.push(l);
    return arr.join(' ').trim();
  }

  // Holder 1
  var n1 = mergeName(params.prefix || params.h1_prefix, params.firstName || params.h1_firstName, params.middleName || params.h1_middleName, params.lastName || params.h1_lastName);
  if (n1) {
    params['Holder 1 Full Name'] = n1;
    ['prefix', 'firstName', 'middleName', 'lastName', 'h1_prefix', 'h1_firstName', 'h1_middleName', 'h1_lastName'].forEach(function(k) { delete params[k]; });
  }

  // Holder 2
  var n2 = mergeName(params.h2_prefix, params.h2_firstName, params.h2_middleName, params.h2_lastName);
  if (n2) {
    params['Holder 2 Full Name'] = n2;
    ['h2_prefix', 'h2_firstName', 'h2_middleName', 'h2_lastName'].forEach(function(k) { delete params[k]; });
  }

  // Holder 3
  var n3 = mergeName(params.h3_prefix, params.h3_firstName, params.h3_middleName, params.h3_lastName);
  if (n3) {
    params['Holder 3 Full Name'] = n3;
    ['h3_prefix', 'h3_firstName', 'h3_middleName', 'h3_lastName'].forEach(function(k) { delete params[k]; });
  }

  // Existing headers (row 1)
  var headers = [];
  if (sheet.getLastColumn() > 0) {
    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function (h) { return String(h); });
  }
  // Strip any trailing empty headers
  while (headers.length && headers[headers.length - 1] === '') headers.pop();

  // Make sure the baseline headers exist (in this order at the start)
  var baseline = ['Date & Time', 'User ID'];
  baseline.forEach(function (h) { if (headers.indexOf(h) < 0) headers.unshift(h); });
  // Move baseline to the front if they crept rightward
  headers = baseline.concat(headers.filter(function (h) { return baseline.indexOf(h) < 0; }));

  // Fold in any new field names from this submission
  const SKIP = ['action', 'form', 'userid', 'userId', 'user_id', 'password'];
  Object.keys(params).forEach(function (k) {
    if (SKIP.indexOf(k) >= 0) return;
    if (headers.indexOf(k) < 0) headers.push(k);
  });

  // Persist headers
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1a1a1a').setFontColor('#f0f0f0');

  // Build row matched to header order
  const now = new Date();
  const datetime = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss');

  const row = headers.map(function (h) {
    if (h === 'Date & Time') return datetime;
    if (h === 'User ID')     return userId;
    return params[h] === undefined ? '' : params[h];
  });

  sheet.appendRow(row);

  return json({
    ok: true,
    tab: tabName,
    row: sheet.getLastRow(),
    spreadsheetUrl: ss.getUrl(),
  });
}

function getSubmissionsSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  var ssId = props.getProperty('SUBMISSIONS_SHEET_ID');
  if (ssId) {
    try { return SpreadsheetApp.openById(ssId); }
    catch (err) { ssId = null; }
  }
  const ss = SpreadsheetApp.create('Vivek Finance - Client Form Submissions');
  const tabs = Object.values(SUBMISSION_TABS);
  const defaultSheet = ss.getSheets()[0];
  tabs.forEach(function (name, idx) {
    var s = idx === 0 ? defaultSheet : ss.insertSheet(name);
    if (idx === 0) s.setName(name);
    s.getRange(1, 1, 1, 2).setValues([['Date & Time', 'User ID']])
      .setFontWeight('bold').setBackground('#1a1a1a').setFontColor('#f0f0f0');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 160);
    s.setColumnWidth(2, 140);
  });
  props.setProperty('SUBMISSIONS_SHEET_ID', ss.getId());
  return ss;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function findCol(headers, names) {
  for (var i = 0; i < names.length; i++) {
    var idx = headers.indexOf(names[i]);
    if (idx >= 0) return idx;
  }
  return -1;
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
