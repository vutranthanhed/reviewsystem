/**
 * ============================================================================
 * LEVMS v2.4 — Complete Single-File Backend (Code.gs)
 * IMPORTANT: In Google Apps Script, keep ONLY this Code.gs file (and appsscript.json).
 * Delete separate Auth.gs, BooksAndForms.gs, Workflow.gs, and Mailer.gs files
 * from the left sidebar so V8 does not throw duplicate-declaration errors.
 * ============================================================================
 */
const SYSTEM_CONFIG = {
  INITIAL_ADMIN_EMAIL: 'vutranthanh.ed@gmail.com',
  INITIAL_ADMIN_NAME: 'Dr Vu Tran-Thanh',
  INITIAL_ADMIN_PASSWORD: '14ParkRoad!',
  DRIVE_ROOT_FOLDER_NAME: 'LEVMS_Books',
  DEFAULT_FRONTEND_URL: 'https://vutranthanhed.github.io/reviewsystem/',
  LIMITS: {
    CUSTOM_FIELD_MAX: 5000,
    NARRATIVE_MAX: 30000,
    JSON_COL_MAX: 45000,
    AUTO_RECEIPT_DAILY_CAP: 40
  }
};

const FIRST_TIME_SETUP = {
  INSTITUTION_OR_GROUP_NAME: 'TERECONET Edited Volumes',
  ADMIN_NAME: SYSTEM_CONFIG.INITIAL_ADMIN_NAME,
  ADMIN_EMAIL: SYSTEM_CONFIG.INITIAL_ADMIN_EMAIL,
  ADMIN_INITIAL_PASSWORD: SYSTEM_CONFIG.INITIAL_ADMIN_PASSWORD,
  FRONTEND_URL: SYSTEM_CONFIG.DEFAULT_FRONTEND_URL
};

const LEVMS_VERSION = '2.4.0-model-a';

const SCHEMA = {
  Books: [
    'BookID', 'BookCode', 'Title', 'Subtitle', 'SenderName', 'ReplyToEmail',
    'Visibility', 'LeadEditorEmailsJSON', 'CoEditorEmailsJSON',
    'AbstractFormSchemaJSON', 'ReviewFormSchemaJSON',
    'AbstractDeadline', 'ManuscriptDeadline', 'RevisionDeadline',
    'DriveBookFolderId', 'CreatedAt', 'UpdatedAt'
  ],
  Users: [
    'UserID', 'Email', 'FullName', 'Affiliation', 'RolesJSON',
    'PasswordHash', 'PasswordSalt', 'SessionTokenHash', 'SessionExpiresAt',
    'OTPCodeHash', 'OTPExpiresAt', 'FailedAttempts', 'LockedUntil',
    'CreatedAt', 'LastLoginAt'
  ],
  Abstracts: [
    'AbstractID', 'SubmissionID', 'BookCode', 'CorrespondingEmail',
    'CorrespondingName', 'Affiliation', 'CoAuthorsJSON', 'ChapterTitle',
    'AbstractText', 'Keywords', 'CustomFieldsJSON', 'DeclarationsJSON',
    'CoEditorReviewsJSON', 'LeadDecision', 'LeadComment', 'Status',
    'SubmittedAt', 'UpdatedAt'
  ],
  Manuscripts: [
    'ManuscriptID', 'SubmissionID', 'BookCode', 'AbstractID',
    'CorrespondingEmail', 'ChapterTitle', 'CurrentRound', 'CurrentVersionLabel',
    'CurrentFileId', 'FileHistoryJSON', 'DeclarationsJSON',
    'AssignedReviewersJSON', 'Status', 'DecisionHistoryJSON',
    'DeadlineDate', 'SubmittedAt', 'UpdatedAt'
  ],
  Reviews: [
    'ReviewID', 'ManuscriptID', 'SubmissionID', 'BookCode', 'Round',
    'ReviewerEmail', 'ReviewerName', 'OneClickTokenHash', 'TokenExpiresAt',
    'Status', 'Recommendation', 'FormResponsesJSON', 'CommentsToAuthor',
    'ConfidentialCommentsToEditor', 'DueDate', 'SubmittedAt', 'UpdatedAt'
  ],
  EmailTemplates: [
    'TemplateKey', 'BookCode', 'SubjectTemplate', 'BodyTemplate', 'UpdatedAt'
  ],
  AuditLog: [
    'Timestamp', 'ActorEmail', 'Action', 'TargetID', 'BookCode', 'Summary'
  ]
};

/**
 * ============================================================================
 * STEP 2: SELECT "initializeLEVMS" IN THE TOOLBAR AND CLICK "RUN"
 * Safe to run multiple times (idempotent: never wipes data or duplicates triggers).
 * ============================================================================
 */
function initializeLEVMS() {
  const email = (FIRST_TIME_SETUP.ADMIN_EMAIL || '').trim().toLowerCase();
  const frontUrl = (FIRST_TIME_SETUP.FRONTEND_URL || '').trim();
  const pwd = FIRST_TIME_SETUP.ADMIN_INITIAL_PASSWORD || '';

  if (!email || email === 'jane.doe@gmail.com' || email.indexOf('@') === -1) {
    throw new Error('SETUP STOPPED: Please set your real ADMIN_EMAIL in FIRST_TIME_SETUP at the top of the script.');
  }
  if (!frontUrl || frontUrl.indexOf('yourusername.github.io') !== -1 || frontUrl.indexOf('yourname.github') !== -1) {
    throw new Error('SETUP STOPPED: Please set your real GitHub Pages FRONTEND_URL in FIRST_TIME_SETUP before running.');
  }
  if (pwd.length < 8) {
    throw new Error('SETUP STOPPED: ADMIN_INITIAL_PASSWORD must be at least 8 characters.');
  }

  const props = PropertiesService.getScriptProperties();
  const normalizedUrl = frontUrl.replace(/\/?$/, '/');
  const safeLabel = (FIRST_TIME_SETUP.INSTITUTION_OR_GROUP_NAME || 'LEVMS').replace(/[^\w\s\-]/g, '').trim();

  // 1. Auto-provision Private Drive Root Folder
  let folderId = props.getProperty('DRIVE_ROOT_FOLDER_ID');
  let rootFolder = null;
  if (folderId) {
    try { rootFolder = DriveApp.getFolderById(folderId); } catch (e) { rootFolder = null; }
  }
  if (!rootFolder) {
    rootFolder = DriveApp.createFolder('LEVMS_Storage_' + safeLabel);
    try {
      rootFolder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    } catch (e) { /* personal Drive defaults to private */ }
    folderId = rootFolder.getId();
    props.setProperty('DRIVE_ROOT_FOLDER_ID', folderId);
  }

  // 2. Auto-provision Master Spreadsheet
  let sheetId = props.getProperty('SPREADSHEET_ID');
  let ss = null;
  if (sheetId) {
    try { ss = SpreadsheetApp.openById(sheetId); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('LEVMS_Database_' + safeLabel);
    try {
      DriveApp.getFileById(ss.getId()).moveTo(rootFolder);
    } catch (e) { /* ignore move fallback */ }
    sheetId = ss.getId();
    props.setProperty('SPREADSHEET_ID', sheetId);
  }

  // 3. Store clean FRONTEND_URL
  props.setProperty('FRONTEND_URL', normalizedUrl);

  // 4. Verify/create 7 tabs + protect Row 1 headers + seed default templates
  verifyOrRepairSchema_(ss);
  seedDefaultEmailTemplates_(ss);

  // 5. Bootstrap initial Admin account (zero email quota used)
  bootstrapInitialAdminAccount_(ss, email, FIRST_TIME_SETUP.ADMIN_NAME || 'System Admin', pwd);

  // 6. Install single daily maintenance trigger (removes duplicates first)
  installSingleDailyTrigger_('runDailyMaintenance');

  appendAudit_(ss, email, 'SYSTEM_INIT', sheetId, 'SYSTEM', 'Initialized/verified LEVMS v2.3 instance.');

  Logger.log('============================================================');
  Logger.log('LEVMS INITIALIZED SUCCESSFULLY (' + LEVMS_VERSION + ')');
  Logger.log('Drive Storage Folder : ' + rootFolder.getUrl());
  Logger.log('Master Spreadsheet   : ' + ss.getUrl());
  Logger.log('Frontend Portal URL  : ' + normalizedUrl);
  Logger.log('Initial Admin Login  : ' + email);
  Logger.log('NEXT STEP: Deploy -> New deployment -> Web app (Execute as: Me | Access: Anyone)');
  Logger.log('============================================================');
}

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('LEVMS Admin')
      .addItem('Verify / Repair System Schema', 'menuVerifySchema')
      .addItem('Show System Connection Info', 'menuShowInfo')
      .addToUi();
  } catch (e) {}
}

function menuVerifySchema() {
  const ss = getSpreadsheet_();
  verifyOrRepairSchema_(ss);
  seedDefaultEmailTemplates_(ss);
  SpreadsheetApp.getUi().alert('LEVMS schema verified and Row-1 header protections refreshed.');
}

function menuShowInfo() {
  const props = PropertiesService.getScriptProperties();
  const msg = [
    'Version: ' + LEVMS_VERSION,
    'Spreadsheet ID: ' + (props.getProperty('SPREADSHEET_ID') || 'Not set'),
    'Drive Folder ID: ' + (props.getProperty('DRIVE_ROOT_FOLDER_ID') || 'Not set'),
    'Frontend URL: ' + (props.getProperty('FRONTEND_URL') || 'Not set'),
    'Remaining Daily Email Quota: ' + MailApp.getRemainingDailyQuota()
  ].join('\n');
  SpreadsheetApp.getUi().alert(msg);
}

function verifyOrRepairSchema_(ss) {
  const tabNames = Object.keys(SCHEMA);
  tabNames.forEach(function(tabName) {
    const expectedHeaders = SCHEMA[tabName];
    let sheet = ss.getSheetByName(tabName);
    if (!sheet) {
      sheet = ss.insertSheet(tabName);
      sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    } else if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    } else {
      const existing = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), expectedHeaders.length)).getValues()[0];
      expectedHeaders.forEach(function(h, idx) {
        if (!existing[idx]) {
          sheet.getRange(1, idx + 1).setValue(h);
        }
      });
    }
    sheet.setFrozenRows(1);
    const headerRange = sheet.getRange(1, 1, 1, expectedHeaders.length);
    headerRange.setFontWeight('bold').setBackground('#e5e7eb');

    // Apply warning-only header protection if not already protected
    const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    const hasHeaderLock = protections.some(function(p) {
      return p.getRange().getRow() === 1 && p.isWarningOnly();
    });
    if (!hasHeaderLock) {
      try {
        const prot = headerRange.protect().setDescription('LEVMS System Header Row — Do Not Rename');
        prot.setWarningOnly(true);
      } catch (e) {}
    }
  });

  // Remove default blank 'Sheet1' if empty and other sheets exist
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    try { ss.deleteSheet(defaultSheet); } catch (e) {}
  }
}

function installSingleDailyTrigger_(handlerName) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();
}

function doGet(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    return jsonResponse_({
      ok: true,
      service: 'LEVMS Backend',
      version: LEVMS_VERSION,
      configured: Boolean(props.getProperty('SPREADSHEET_ID')),
      remainingEmailQuota: MailApp.getRemainingDailyQuota()
    });
  } catch (err) {
    return jsonResponse_({ ok: false, code: 'GET_ERROR', message: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let hasLock = false;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, code: 'EMPTY_PAYLOAD', message: 'Empty request body.' });
    }
    const payload = JSON.parse(e.postData.contents);
    const action = String(payload.action || '').trim();

    if (action === 'ping') {
      const props = PropertiesService.getScriptProperties();
      return jsonResponse_({
        ok: true,
        version: LEVMS_VERSION,
        configured: Boolean(props.getProperty('SPREADSHEET_ID')),
        frontendUrl: props.getProperty('FRONTEND_URL') || '',
        remainingEmailQuota: MailApp.getRemainingDailyQuota()
      });
    }

    if (isMutatingAction_(action)) {
      hasLock = lock.tryLock(15000);
      if (!hasLock) {
        return jsonResponse_({
          ok: false,
          code: 'SERVER_BUSY',
          message: 'Another operation is currently saving to the spreadsheet. Please retry in a few seconds.'
        });
      }
    }

    const res = routeAction_(action, payload);
    return jsonResponse_(res);
  } catch (err) {
    console.error('LEVMS doPost Error:', err);
    return jsonResponse_({
      ok: false,
      code: 'BACKEND_ERROR',
      message: err && err.message ? err.message : String(err)
    });
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function isMutatingAction_(action) {
  const readOnly = {
    ping: true,
    listPublicBooks: true,
    listBooks: true,
    getSystemHealth: true,
    listUsers: true,
    listAbstracts: true,
    listManuscripts: true,
    downloadManuscriptProxy: true,
    getReviewerPortalByToken: true,
    listEmailTemplates: true
  };
  return !readOnly[action];
}

function routeAction_(action, payload) {
  const ss = getSpreadsheet_();
  switch (action) {
    // Auth & Users
    case 'loginPassword': return handleLoginPassword_(ss, payload);
    case 'requestOtp': return handleRequestOtp_(ss, payload);
    case 'verifyOtp': return handleVerifyOtp_(ss, payload);
    case 'changePassword': return handleChangePassword_(ss, payload);
    case 'logout': return handleLogout_(ss, payload);
    case 'upsertUserAccount': return handleUpsertUserAccount_(ss, payload);
    case 'listUsers': return handleListUsers_(ss, payload);
    case 'getSystemHealth': return handleGetSystemHealth_(ss, payload);
    case 'syncFrontendUrl': return handleSyncFrontendUrl_(ss, payload);

    // Books & Templates
    case 'listPublicBooks': return handleListPublicBooks_(ss);
    case 'listBooks': return handleListBooks_(ss, payload);
    case 'saveBook': return handleSaveBook_(ss, payload);
    case 'listEmailTemplates': return handleListEmailTemplates_(ss, payload);
    case 'saveEmailTemplate': return handleSaveEmailTemplate_(ss, payload);

    // Abstracts & Excel Import & Screening
    case 'submitAbstract': return handleSubmitAbstract_(ss, payload);
    case 'batchImportAbstracts': return handleBatchImportAbstracts_(ss, payload);
    case 'listAbstracts': return handleListAbstracts_(ss, payload);
    case 'submitCoEditorAbstractReview': return handleSubmitCoEditorAbstractReview_(ss, payload);
    case 'submitLeadAbstractDecision': return handleSubmitLeadAbstractDecision_(ss, payload);

    // Manuscripts & Double-Blind Review
    case 'submitManuscript': return handleSubmitManuscript_(ss, payload);
    case 'listManuscripts': return handleListManuscripts_(ss, payload);
    case 'downloadManuscriptProxy': return handleDownloadManuscriptProxy_(ss, payload);
    case 'inviteReviewer': return handleInviteReviewer_(ss, payload);
    case 'updateReviewerSharedFiles': return handleUpdateReviewerSharedFiles_(ss, payload);
    case 'getReviewerPortalByToken': return handleGetReviewerPortalByToken_(ss, payload);
    case 'respondReviewerInvite': return handleRespondReviewerInvite_(ss, payload);
    case 'submitPeerReview': return handleSubmitPeerReview_(ss, payload);
    case 'recordManuscriptDecision': return handleRecordManuscriptDecision_(ss, payload);

    default:
      throw new Error('Unknown API action: ' + action);
  }
}

// ---- Core Table & Utility Helpers ----

function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) {
    throw new Error('Backend not initialized yet. Please run initializeLEVMS() in Google Apps Script first.');
  }
  return SpreadsheetApp.openById(id);
}

function getRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('DRIVE_ROOT_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  const folderName = SYSTEM_CONFIG.DRIVE_ROOT_FOLDER_NAME || 'LEVMS_Books';
  const iter = DriveApp.getFoldersByName(folderName);
  if (iter.hasNext()) {
    const found = iter.next();
    props.setProperty('DRIVE_ROOT_FOLDER_ID', found.getId());
    return found;
  }
  throw new Error('Drive storage folder not configured. Please run initializeLEVMS().');
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function nowIso_() {
  return new Date().toISOString();
}

function sha256Hex_(input) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input, Utilities.Charset.UTF_8);
  return raw.map(function(b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? '0' + v : v;
  }).join('');
}

function randomToken_(len) {
  const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789';
  let out = '';
  for (let i = 0; i < (len || 32); i++) {
    out += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return out + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}

function safeJsonParse_(str, fallback) {
  if (!str) return fallback;
  try { return JSON.parse(str); } catch (e) { return fallback; }
}

function readTable_(ss, tabName) {
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    verifyOrRepairSchema_(ss);
    sheet = ss.getSheetByName(tabName);
  }
  const lastRow = sheet.getLastRow();
  const headers = SCHEMA[tabName];
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map(function(row, idx) {
    const obj = { _rowIndex: idx + 2 };
    headers.forEach(function(h, cIdx) {
      obj[h] = row[cIdx] === null || row[cIdx] === undefined ? '' : row[cIdx];
    });
    return obj;
  });
}

function appendRowObject_(ss, tabName, obj) {
  const sheet = ss.getSheetByName(tabName);
  const headers = SCHEMA[tabName];
  const row = headers.map(function(h) {
    return obj[h] !== undefined && obj[h] !== null ? obj[h] : '';
  });
  sheet.appendRow(row);
}

function updateRowObject_(ss, tabName, rowIndex, obj) {
  const sheet = ss.getSheetByName(tabName);
  const headers = SCHEMA[tabName];
  const row = headers.map(function(h) {
    return obj[h] !== undefined && obj[h] !== null ? obj[h] : '';
  });
  sheet.getRange(rowIndex, 1, 1, headers.length).setValues([row]);
}

function appendAudit_(ss, actorEmail, action, targetId, bookCode, summary) {
  try {
    appendRowObject_(ss, 'AuditLog', {
      Timestamp: nowIso_(),
      ActorEmail: actorEmail || 'ANONYMOUS',
      Action: action,
      TargetID: targetId || '',
      BookCode: bookCode || '',
      Summary: summary || ''
    });
  } catch (e) {}
}

function runDailyMaintenance() {
  const ss = getSpreadsheet_();
  const users = readTable_(ss, 'Users');
  const nowMs = Date.now();
  users.forEach(function(u) {
    let changed = false;
    if (u.OTPExpiresAt && new Date(u.OTPExpiresAt).getTime() < nowMs && u.OTPCodeHash) {
      u.OTPCodeHash = '';
      u.OTPExpiresAt = '';
      changed = true;
    }
    if (u.LockedUntil && new Date(u.LockedUntil).getTime() < nowMs) {
      u.LockedUntil = '';
      u.FailedAttempts = 0;
      changed = true;
    }
    if (changed) updateRowObject_(ss, 'Users', u._rowIndex, u);
  });
}


/**
 * ============================================================================
 * Auth.gs — Zero-Email Password Auth, Optional OTP, Sessions & Role Guards
 * ============================================================================
 */

function hashPassword_(plainPassword, salt) {
  return sha256Hex_(salt + '::LEVMS_V23::' + plainPassword);
}

function bootstrapInitialAdminAccount_(ss, email, fullName, initialPassword) {
  const users = readTable_(ss, 'Users');
  const existing = users.find(function(u) {
    return String(u.Email).trim().toLowerCase() === email;
  });
  if (existing) {
    const roles = safeJsonParse_(existing.RolesJSON, []);
    if (roles.indexOf('ADMIN') === -1) roles.push('ADMIN');
    if (roles.indexOf('LEAD_EDITOR') === -1) roles.push('LEAD_EDITOR');
    existing.RolesJSON = JSON.stringify(roles);
    if (!existing.PasswordHash) {
      const salt = randomToken_(16);
      existing.PasswordSalt = salt;
      existing.PasswordHash = hashPassword_(initialPassword, salt);
    }
    updateRowObject_(ss, 'Users', existing._rowIndex, existing);
    return;
  }

  const salt = randomToken_(16);
  appendRowObject_(ss, 'Users', {
    UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    Email: email,
    FullName: fullName,
    Affiliation: FIRST_TIME_SETUP.INSTITUTION_OR_GROUP_NAME || '',
    RolesJSON: JSON.stringify(['ADMIN', 'LEAD_EDITOR', 'AUTHOR']),
    PasswordHash: hashPassword_(initialPassword, salt),
    PasswordSalt: salt,
    SessionTokenHash: '',
    SessionExpiresAt: '',
    OTPCodeHash: '',
    OTPExpiresAt: '',
    FailedAttempts: 0,
    LockedUntil: '',
    CreatedAt: nowIso_(),
    LastLoginAt: ''
  });
}

function requireSession_(ss, sessionToken) {
  if (!sessionToken) throw new Error('Authentication required. Please sign in.');
  const tokenHash = sha256Hex_(String(sessionToken));
  const users = readTable_(ss, 'Users');
  const nowMs = Date.now();
  const user = users.find(function(u) {
    return u.SessionTokenHash === tokenHash && u.SessionExpiresAt && new Date(u.SessionExpiresAt).getTime() > nowMs;
  });
  if (!user) throw new Error('Your session has expired. Please sign in again.');
  user.roles = safeJsonParse_(user.RolesJSON, ['AUTHOR']);
  user.emailNorm = String(user.Email).trim().toLowerCase();
  return user;
}

function handleLoginPassword_(ss, payload) {
  const email = String(payload.email || '').trim().toLowerCase();
  const password = String(payload.password || '');
  if (!email || !password) throw new Error('Email and password are required.');

  const users = readTable_(ss, 'Users');
  const user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });
  if (!user) throw new Error('Invalid email or password.');

  if (user.LockedUntil && new Date(user.LockedUntil).getTime() > Date.now()) {
    throw new Error('Account temporarily locked after repeated failed attempts. Please wait 15 minutes or use OTP.');
  }

  if (!user.PasswordHash || !user.PasswordSalt) {
    throw new Error('No password is set on this account yet. Use "Email One-Time Code (OTP)" once, then set a password.');
  }

  const candidate = hashPassword_(password, user.PasswordSalt);
  if (candidate !== user.PasswordHash) {
    const fails = Number(user.FailedAttempts || 0) + 1;
    user.FailedAttempts = fails;
    if (fails >= 6) {
      user.LockedUntil = new Date(Date.now() + 15 * 60 * 1000).toISOString();
    }
    updateRowObject_(ss, 'Users', user._rowIndex, user);
    throw new Error('Invalid email or password.');
  }

  const rawSession = randomToken_(36);
  user.SessionTokenHash = sha256Hex_(rawSession);
  user.SessionExpiresAt = new Date(Date.now() + 7 * 24 * 3600 * 1000).toISOString();
  user.FailedAttempts = 0;
  user.LockedUntil = '';
  user.LastLoginAt = nowIso_();
  updateRowObject_(ss, 'Users', user._rowIndex, user);

  return {
    ok: true,
    sessionToken: rawSession,
    user: sanitizeUserForClient_(user)
  };
}

function handleRequestOtp_(ss, payload) {
  const email = String(payload.email || '').trim().toLowerCase();
  if (!email || email.indexOf('@') === -1) throw new Error('Enter a valid email address.');

  const users = readTable_(ss, 'Users');
  let user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });

  // Auto-create AUTHOR record if email matches an existing submission
  if (!user) {
    const abstracts = readTable_(ss, 'Abstracts');
    const matchAbs = abstracts.find(function(a) {
      return String(a.CorrespondingEmail).trim().toLowerCase() === email;
    });
    if (!matchAbs) {
      throw new Error('No registered account or chapter submission found for this email.');
    }
    const newRow = {
      UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      Email: email,
      FullName: matchAbs.CorrespondingName || email,
      Affiliation: matchAbs.Affiliation || '',
      RolesJSON: JSON.stringify(['AUTHOR']),
      PasswordHash: '',
      PasswordSalt: '',
      SessionTokenHash: '',
      SessionExpiresAt: '',
      OTPCodeHash: '',
      OTPExpiresAt: '',
      FailedAttempts: 0,
      LockedUntil: '',
      CreatedAt: nowIso_(),
      LastLoginAt: ''
    };
    appendRowObject_(ss, 'Users', newRow);
    const refreshed = readTable_(ss, 'Users');
    user = refreshed.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });
  }

  const code = String(Math.floor(100000 + Math.random() * 900000));
  user.OTPCodeHash = sha256Hex_(email + '::OTP::' + code);
  user.OTPExpiresAt = new Date(Date.now() + 15 * 60 * 1000).toISOString();
  updateRowObject_(ss, 'Users', user._rowIndex, user);

  const mailRes = sendQuotaSafeEmail_({
    to: email,
    subject: '[LEVMS] Your One-Time Sign-In Code: ' + code,
    body: 'Hello ' + (user.FullName || '') + ',\n\nYour one-time sign-in code is: ' + code + '\n\nThis code expires in 15 minutes. Tip: Once signed in, set a permanent password under Account Security so future logins require zero emails.\n',
    senderName: 'LEVMS Editorial Portal'
  });

  if (!mailRes.sent) {
    throw new Error('Unable to send OTP email because daily Gmail quota is exhausted. Please sign in with your password or contact the Lead Editor.');
  }

  return { ok: true, message: 'A 6-digit sign-in code has been sent to ' + email + '.' };
}

function handleVerifyOtp_(ss, payload) {
  const email = String(payload.email || '').trim().toLowerCase();
  const code = String(payload.otpCode || '').trim();
  if (!email || !code) throw new Error('Email and 6-digit code are required.');

  const users = readTable_(ss, 'Users');
  const user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === email; });
  if (!user || !user.OTPCodeHash || !user.OTPExpiresAt) {
    throw new Error('No active one-time code found. Please request a new code.');
  }
  if (new Date(user.OTPExpiresAt).getTime() < Date.now()) {
    throw new Error('This code has expired. Please request a new code.');
  }
  if (sha256Hex_(email + '::OTP::' + code) !== user.OTPCodeHash) {
    throw new Error('Incorrect verification code.');
  }

  const rawSession = randomToken_(36);
  user.SessionTokenHash = sha256Hex_(rawSession);
  user.SessionExpiresAt = new Date(Date.now() + 7 * 24 * 3600 * 1000).toISOString();
  user.OTPCodeHash = '';
  user.OTPExpiresAt = '';
  user.FailedAttempts = 0;
  user.LockedUntil = '';
  user.LastLoginAt = nowIso_();
  updateRowObject_(ss, 'Users', user._rowIndex, user);

  return {
    ok: true,
    sessionToken: rawSession,
    user: sanitizeUserForClient_(user)
  };
}

function handleChangePassword_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const newPassword = String(payload.newPassword || '');
  if (newPassword.length < 8) throw new Error('New password must be at least 8 characters.');

  const salt = randomToken_(16);
  actor.PasswordSalt = salt;
  actor.PasswordHash = hashPassword_(newPassword, salt);
  updateRowObject_(ss, 'Users', actor._rowIndex, actor);
  appendAudit_(ss, actor.emailNorm, 'PASSWORD_CHANGED', actor.UserID, '', 'User updated account password.');
  return { ok: true, message: 'Password updated successfully.' };
}

function handleLogout_(ss, payload) {
  try {
    const actor = requireSession_(ss, payload.sessionToken);
    actor.SessionTokenHash = '';
    actor.SessionExpiresAt = '';
    updateRowObject_(ss, 'Users', actor._rowIndex, actor);
  } catch (e) {}
  return { ok: true };
}

function handleUpsertUserAccount_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const isAdmin = actor.roles.indexOf('ADMIN') !== -1;
  const isLead = actor.roles.indexOf('LEAD_EDITOR') !== -1;
  if (!isAdmin && !isLead) {
    throw new Error('Only Administrators or Lead Editors can create or update editor/user accounts.');
  }

  const targetEmail = String(payload.email || '').trim().toLowerCase();
  const fullName = String(payload.fullName || '').trim();
  const affiliation = String(payload.affiliation || '').trim();
  const tempPassword = String(payload.tempPassword || '');
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  let requestedRoles = Array.isArray(payload.roles) ? payload.roles : ['CO_EDITOR'];

  if (!targetEmail || targetEmail.indexOf('@') === -1 || !fullName) {
    throw new Error('Valid email and full name are required.');
  }
  if (!isAdmin) {
    // Lead Editors can grant CO_EDITOR / AUTHOR / REVIEWER, not ADMIN
    requestedRoles = requestedRoles.filter(function(r) { return r !== 'ADMIN'; });
  }

  const users = readTable_(ss, 'Users');
  let user = users.find(function(u) { return String(u.Email).trim().toLowerCase() === targetEmail; });

  if (!user) {
    if (tempPassword && tempPassword.length < 8) {
      throw new Error('Temporary password must be at least 8 characters.');
    }
    const salt = tempPassword ? randomToken_(16) : '';
    const hash = tempPassword ? hashPassword_(tempPassword, salt) : '';
    appendRowObject_(ss, 'Users', {
      UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      Email: targetEmail,
      FullName: fullName,
      Affiliation: affiliation,
      RolesJSON: JSON.stringify(requestedRoles),
      PasswordHash: hash,
      PasswordSalt: salt,
      SessionTokenHash: '',
      SessionExpiresAt: '',
      OTPCodeHash: '',
      OTPExpiresAt: '',
      FailedAttempts: 0,
      LockedUntil: '',
      CreatedAt: nowIso_(),
      LastLoginAt: ''
    });
  } else {
    const merged = safeJsonParse_(user.RolesJSON, []);
    requestedRoles.forEach(function(r) {
      if (merged.indexOf(r) === -1) merged.push(r);
    });
    user.FullName = fullName || user.FullName;
    user.Affiliation = affiliation || user.Affiliation;
    user.RolesJSON = JSON.stringify(merged);
    if (tempPassword) {
      if (tempPassword.length < 8) throw new Error('Temporary password must be at least 8 characters.');
      const salt = randomToken_(16);
      user.PasswordSalt = salt;
      user.PasswordHash = hashPassword_(tempPassword, salt);
    }
    updateRowObject_(ss, 'Users', user._rowIndex, user);
  }

  // Optionally scope Co-Editor or Lead Editor directly onto a Book
  if (bookCode) {
    const books = readTable_(ss, 'Books');
    const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
    if (book) {
      if (requestedRoles.indexOf('CO_EDITOR') !== -1) {
        const coList = safeJsonParse_(book.CoEditorEmailsJSON, []);
        if (coList.indexOf(targetEmail) === -1) coList.push(targetEmail);
        book.CoEditorEmailsJSON = JSON.stringify(coList);
      }
      if (isAdmin && requestedRoles.indexOf('LEAD_EDITOR') !== -1) {
        const leadList = safeJsonParse_(book.LeadEditorEmailsJSON, []);
        if (leadList.indexOf(targetEmail) === -1) leadList.push(targetEmail);
        book.LeadEditorEmailsJSON = JSON.stringify(leadList);
      }
      book.UpdatedAt = nowIso_();
      updateRowObject_(ss, 'Books', book._rowIndex, book);
    }
  }

  appendAudit_(ss, actor.emailNorm, 'UPSERT_USER', targetEmail, bookCode, 'Roles: ' + requestedRoles.join(','));
  return { ok: true, message: 'Account saved for ' + targetEmail + '.' };
}

function handleListUsers_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  if (actor.roles.indexOf('ADMIN') === -1 && actor.roles.indexOf('LEAD_EDITOR') === -1) {
    throw new Error('Access denied.');
  }
  const users = readTable_(ss, 'Users').map(sanitizeUserForClient_);
  return { ok: true, users: users };
}

function handleGetSystemHealth_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const props = PropertiesService.getScriptProperties();
  return {
    ok: true,
    version: LEVMS_VERSION,
    frontendUrl: props.getProperty('FRONTEND_URL') || '',
    spreadsheetUrl: ss.getUrl(),
    remainingEmailQuota: MailApp.getRemainingDailyQuota(),
    isAdmin: actor.roles.indexOf('ADMIN') !== -1
  };
}

function handleSyncFrontendUrl_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  if (actor.roles.indexOf('ADMIN') === -1) throw new Error('Only Admin can update FRONTEND_URL.');
  const newUrl = String(payload.frontendUrl || '').trim();
  if (!newUrl.startsWith('http') || newUrl.indexOf('yourusername.github.io') !== -1) {
    throw new Error('Invalid frontend URL.');
  }
  const normalized = newUrl.replace(/\/?$/, '/');
  PropertiesService.getScriptProperties().setProperty('FRONTEND_URL', normalized);
  appendAudit_(ss, actor.emailNorm, 'SYNC_FRONTEND_URL', normalized, 'SYSTEM', 'Updated FRONTEND_URL');
  return { ok: true, frontendUrl: normalized };
}

function sanitizeUserForClient_(u) {
  return {
    userId: u.UserID,
    email: String(u.Email).trim().toLowerCase(),
    fullName: u.FullName,
    affiliation: u.Affiliation,
    roles: safeJsonParse_(u.RolesJSON, ['AUTHOR']),
    hasPassword: Boolean(u.PasswordHash),
    lastLoginAt: u.LastLoginAt || ''
  };
}


/**
 * ============================================================================
 * BooksAndForms.gs — Multi-Book Configuration, Roles & Custom Form Schemas
 * ============================================================================
 */

const DEFAULT_REVIEW_SCHEMA = [
  { id: 'originality_fit', label: '1. Scholarly Originality & Fit with Volume Theme', type: 'textarea', required: true },
  { id: 'conceptual_rigor', label: '2. Theoretical Framing & Conceptual Clarity', type: 'textarea', required: true },
  { id: 'methodology_evidence', label: '3. Methodological Rigor / Empirical or Analytical Evidence', type: 'textarea', required: true },
  { id: 'clarity_structure', label: '4. Organization, Academic Style & Readability', type: 'textarea', required: true }
];

function handleListPublicBooks_(ss) {
  const books = readTable_(ss, 'Books')
    .filter(function(b) { return String(b.Visibility || 'PUBLIC').toUpperCase() === 'PUBLIC'; })
    .map(formatBookForClient_);
  return { ok: true, books: books };
}

function handleListBooks_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const isAdmin = actor.roles.indexOf('ADMIN') !== -1;
  const allBooks = readTable_(ss, 'Books');

  const filtered = allBooks.filter(function(b) {
    if (isAdmin) return true;
    if (String(b.Visibility).toUpperCase() === 'PUBLIC') return true;
    const leads = safeJsonParse_(b.LeadEditorEmailsJSON, []);
    const cos = safeJsonParse_(b.CoEditorEmailsJSON, []);
    return leads.indexOf(actor.emailNorm) !== -1 || cos.indexOf(actor.emailNorm) !== -1;
  }).map(function(b) {
    const formatted = formatBookForClient_(b);
    formatted.myBookRole = getActorBookRole_(b, actor);
    return formatted;
  });

  return { ok: true, books: filtered };
}

function handleSaveBook_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const isAdmin = actor.roles.indexOf('ADMIN') !== -1;
  const isLead = actor.roles.indexOf('LEAD_EDITOR') !== -1;
  if (!isAdmin && !isLead) throw new Error('Only Admin or Lead Editors can create or edit books.');

  const bookCode = String(payload.bookCode || '').trim().toUpperCase().replace(/[^A-Z0-9\-]/g, '');
  const title = String(payload.title || '').trim();
  if (!bookCode || !title) throw new Error('BookCode (e.g., STEM27) and Title are required.');

  const books = readTable_(ss, 'Books');
  let existing = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });

  if (existing && !isAdmin) {
    const leads = safeJsonParse_(existing.LeadEditorEmailsJSON, []);
    if (leads.indexOf(actor.emailNorm) === -1) {
      throw new Error('Only an Admin or a Lead Editor of ' + bookCode + ' can modify its settings.');
    }
  }

  const leadEmails = normalizeEmailList_(payload.leadEditorEmails, actor.emailNorm);
  const coEmails = normalizeEmailList_(payload.coEditorEmails, null);
  const reviewSchema = payload.reviewFormSchema && Array.isArray(payload.reviewFormSchema) && payload.reviewFormSchema.length
    ? payload.reviewFormSchema
    : (existing ? safeJsonParse_(existing.ReviewFormSchemaJSON, DEFAULT_REVIEW_SCHEMA) : DEFAULT_REVIEW_SCHEMA);
  const abstractSchema = payload.abstractFormSchema && Array.isArray(payload.abstractFormSchema)
    ? payload.abstractFormSchema
    : (existing ? safeJsonParse_(existing.AbstractFormSchemaJSON, []) : []);

  if (!existing) {
    const rootFolder = getRootFolder_();
    const bookFolder = rootFolder.createFolder(bookCode + '_' + title.slice(0, 32).replace(/[^\w\s\-]/g, ''));
    const row = {
      BookID: 'BK-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      BookCode: bookCode,
      Title: title,
      Subtitle: String(payload.subtitle || '').trim(),
      SenderName: String(payload.senderName || (title + ' Editorial Team')).trim(),
      ReplyToEmail: String(payload.replyToEmail || actor.emailNorm).trim().toLowerCase(),
      Visibility: String(payload.visibility || 'PUBLIC').toUpperCase(),
      LeadEditorEmailsJSON: JSON.stringify(leadEmails),
      CoEditorEmailsJSON: JSON.stringify(coEmails),
      AbstractFormSchemaJSON: JSON.stringify(abstractSchema),
      ReviewFormSchemaJSON: JSON.stringify(reviewSchema),
      AbstractDeadline: String(payload.abstractDeadline || ''),
      ManuscriptDeadline: String(payload.manuscriptDeadline || ''),
      RevisionDeadline: String(payload.revisionDeadline || ''),
      DriveBookFolderId: bookFolder.getId(),
      CreatedAt: nowIso_(),
      UpdatedAt: nowIso_()
    };
    appendRowObject_(ss, 'Books', row);
    appendAudit_(ss, actor.emailNorm, 'CREATE_BOOK', bookCode, bookCode, title);
    return { ok: true, message: 'Created book ' + bookCode + '.', book: formatBookForClient_(row) };
  } else {
    existing.Title = title;
    existing.Subtitle = String(payload.subtitle !== undefined ? payload.subtitle : existing.Subtitle).trim();
    existing.SenderName = String(payload.senderName || existing.SenderName).trim();
    existing.ReplyToEmail = String(payload.replyToEmail || existing.ReplyToEmail).trim().toLowerCase();
    existing.Visibility = String(payload.visibility || existing.Visibility || 'PUBLIC').toUpperCase();
    existing.LeadEditorEmailsJSON = JSON.stringify(leadEmails);
    existing.CoEditorEmailsJSON = JSON.stringify(coEmails);
    existing.AbstractFormSchemaJSON = JSON.stringify(abstractSchema);
    existing.ReviewFormSchemaJSON = JSON.stringify(reviewSchema);
    existing.AbstractDeadline = String(payload.abstractDeadline !== undefined ? payload.abstractDeadline : existing.AbstractDeadline);
    existing.ManuscriptDeadline = String(payload.manuscriptDeadline !== undefined ? payload.manuscriptDeadline : existing.ManuscriptDeadline);
    existing.RevisionDeadline = String(payload.revisionDeadline !== undefined ? payload.revisionDeadline : existing.RevisionDeadline);
    existing.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Books', existing._rowIndex, existing);
    appendAudit_(ss, actor.emailNorm, 'UPDATE_BOOK', bookCode, bookCode, title);
    return { ok: true, message: 'Updated book ' + bookCode + '.', book: formatBookForClient_(existing) };
  }
}

function normalizeEmailList_(input, ensureEmail) {
  let arr = [];
  if (Array.isArray(input)) {
    arr = input;
  } else if (typeof input === 'string') {
    arr = input.split(/[,;\n]+/);
  }
  const clean = [];
  arr.forEach(function(item) {
    const e = String(item || '').trim().toLowerCase();
    if (e && e.indexOf('@') !== -1 && clean.indexOf(e) === -1) clean.push(e);
  });
  if (ensureEmail && clean.indexOf(ensureEmail) === -1) clean.push(ensureEmail);
  return clean;
}

function getActorBookRole_(bookRow, actor) {
  if (!actor) return 'NONE';
  if (actor.roles.indexOf('ADMIN') !== -1) return 'LEAD_EDITOR';
  const leads = safeJsonParse_(bookRow.LeadEditorEmailsJSON, []);
  if (leads.indexOf(actor.emailNorm) !== -1) return 'LEAD_EDITOR';
  const cos = safeJsonParse_(bookRow.CoEditorEmailsJSON, []);
  if (cos.indexOf(actor.emailNorm) !== -1) return 'CO_EDITOR';
  return 'AUTHOR';
}

function formatBookForClient_(b) {
  return {
    bookId: b.BookID,
    bookCode: b.BookCode,
    title: b.Title,
    subtitle: b.Subtitle,
    senderName: b.SenderName,
    replyToEmail: b.ReplyToEmail,
    visibility: b.Visibility || 'PUBLIC',
    leadEditorEmails: safeJsonParse_(b.LeadEditorEmailsJSON, []),
    coEditorEmails: safeJsonParse_(b.CoEditorEmailsJSON, []),
    abstractFormSchema: safeJsonParse_(b.AbstractFormSchemaJSON, []),
    reviewFormSchema: safeJsonParse_(b.ReviewFormSchemaJSON, DEFAULT_REVIEW_SCHEMA),
    abstractDeadline: b.AbstractDeadline || '',
    manuscriptDeadline: b.ManuscriptDeadline || '',
    revisionDeadline: b.RevisionDeadline || ''
  };
}


/**
 * ============================================================================
 * Workflow.gs — Abstracts, Approach-B Excel Import, COI Wall, Double-Blind
 * Manuscripts, Proxied Downloads & One-Click Peer Review
 * ============================================================================
 */

function hasAuthorConflict_(record, emailNorm) {
  if (!emailNorm) return false;
  if (String(record.CorrespondingEmail || '').trim().toLowerCase() === emailNorm) return true;
  const rawCo = String(record.CoAuthorsJSON || '').toLowerCase();
  return rawCo.indexOf(emailNorm) !== -1;
}

function nextSubmissionId_(abstracts, bookCode) {
  const bookAbs = abstracts.filter(function(a) { return String(a.BookCode).toUpperCase() === bookCode; });
  let maxNum = 0;
  bookAbs.forEach(function(a) {
    const m = String(a.SubmissionID || '').match(/(\d+)$/);
    if (m) {
      const n = parseInt(m[1], 10);
      if (n > maxNum) maxNum = n;
    }
  });
  const next = String(maxNum + 1).padStart(3, '0');
  return 'SUB-' + next;
}

function ensureAuthorAccountExists_(ss, email, fullName, affiliation) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanEmail || cleanEmail.indexOf('@') === -1) return;
  const users = readTable_(ss, 'Users');
  const found = users.find(function(u) { return String(u.Email).trim().toLowerCase() === cleanEmail; });
  if (!found) {
    appendRowObject_(ss, 'Users', {
      UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      Email: cleanEmail,
      FullName: fullName || cleanEmail,
      Affiliation: affiliation || '',
      RolesJSON: JSON.stringify(['AUTHOR']),
      PasswordHash: '',
      PasswordSalt: '',
      SessionTokenHash: '',
      SessionExpiresAt: '',
      OTPCodeHash: '',
      OTPExpiresAt: '',
      FailedAttempts: 0,
      LockedUntil: '',
      CreatedAt: nowIso_(),
      LastLoginAt: ''
    });
  }
}

function handleSubmitAbstract_(ss, payload) {
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  const corrEmail = String(payload.correspondingEmail || '').trim().toLowerCase();
  const corrName = String(payload.correspondingName || '').trim();
  const chapterTitle = String(payload.chapterTitle || '').trim();
  const abstractText = String(payload.abstractText || '').trim();

  if (!bookCode || !corrEmail || !corrName || !chapterTitle || !abstractText) {
    throw new Error('Book, Corresponding Name, Email, Chapter Title, and Abstract Text are required.');
  }

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
  if (!book) throw new Error('Selected volume (' + bookCode + ') was not found.');

  const abstracts = readTable_(ss, 'Abstracts');
  const subId = nextSubmissionId_(abstracts, bookCode);
  const absId = 'ABS-' + Utilities.getUuid().slice(0, 8).toUpperCase();

  const row = {
    AbstractID: absId,
    SubmissionID: subId,
    BookCode: bookCode,
    CorrespondingEmail: corrEmail,
    CorrespondingName: corrName,
    Affiliation: String(payload.affiliation || '').trim(),
    CoAuthorsJSON: JSON.stringify(payload.coAuthors || ''),
    ChapterTitle: chapterTitle,
    AbstractText: abstractText,
    Keywords: String(payload.keywords || '').trim(),
    CustomFieldsJSON: JSON.stringify(payload.customFields || {}),
    DeclarationsJSON: JSON.stringify(payload.declarations || {}),
    CoEditorReviewsJSON: JSON.stringify([]),
    LeadDecision: 'PENDING',
    LeadComment: '',
    Status: 'ABSTRACT_SUBMITTED',
    SubmittedAt: nowIso_(),
    UpdatedAt: nowIso_()
  };
  appendRowObject_(ss, 'Abstracts', row);
  ensureAuthorAccountExists_(ss, corrEmail, corrName, row.Affiliation);

  const mailRes = sendTemplatedBookEmail_(ss, book, 'ABSTRACT_RECEIVED', corrEmail, {
    AUTHOR_NAME: corrName,
    BOOK_TITLE: book.Title,
    BOOK_CODE: bookCode,
    SUBMISSION_ID: subId,
    CHAPTER_TITLE: chapterTitle,
    EDITOR_COMMENTS: 'Your abstract is now queued for editorial screening.',
    DEADLINE: book.ManuscriptDeadline || 'TBA',
    ACTION_URL: getFrontendUrl_()
  });

  appendAudit_(ss, corrEmail, 'SUBMIT_ABSTRACT', subId, bookCode, chapterTitle);
  return {
    ok: true,
    submissionId: subId,
    abstractId: absId,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}

function handleBatchImportAbstracts_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  const rows = Array.isArray(payload.rows) ? payload.rows : [];
  if (!bookCode || !rows.length) throw new Error('BookCode and non-empty rows array are required.');

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
  if (!book) throw new Error('Book ' + bookCode + ' not found.');

  const role = getActorBookRole_(book, actor);
  if (role !== 'LEAD_EDITOR') {
    throw new Error('Only a Lead Editor or Admin can batch-import Excel abstracts into ' + bookCode + '.');
  }

  let abstracts = readTable_(ss, 'Abstracts');
  let importedCount = 0;
  let skippedCount = 0;

  rows.forEach(function(item) {
    const corrEmail = String(item.correspondingEmail || '').trim().toLowerCase();
    const corrName = String(item.correspondingName || '').trim();
    const title = String(item.chapterTitle || '').trim();
    const absText = String(item.abstractText || '').trim();
    if (!corrEmail || !title || !absText) {
      skippedCount++;
      return;
    }

    let subId = String(item.submissionId || '').trim().toUpperCase();
    if (!subId) {
      subId = nextSubmissionId_(abstracts, bookCode);
    }

    const newRow = {
      AbstractID: 'ABS-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
      SubmissionID: subId,
      BookCode: bookCode,
      CorrespondingEmail: corrEmail,
      CorrespondingName: corrName || corrEmail,
      Affiliation: String(item.affiliation || '').trim(),
      CoAuthorsJSON: JSON.stringify(item.coAuthors || ''),
      ChapterTitle: title,
      AbstractText: absText,
      Keywords: String(item.keywords || '').trim(),
      CustomFieldsJSON: JSON.stringify(item.customFields || {}),
      DeclarationsJSON: JSON.stringify({ importedViaExcel: true }),
      CoEditorReviewsJSON: JSON.stringify([]),
      LeadDecision: 'PENDING',
      LeadComment: '',
      Status: 'ABSTRACT_SUBMITTED',
      SubmittedAt: nowIso_(),
      UpdatedAt: nowIso_()
    };
    appendRowObject_(ss, 'Abstracts', newRow);
    abstracts.push(newRow);
    ensureAuthorAccountExists_(ss, corrEmail, corrName, newRow.Affiliation);
    importedCount++;
  });

  appendAudit_(ss, actor.emailNorm, 'EXCEL_IMPORT_ABSTRACTS', bookCode, bookCode, 'Imported ' + importedCount + ', skipped ' + skippedCount);
  return { ok: true, importedCount: importedCount, skippedCount: skippedCount };
}

function handleListAbstracts_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  const books = readTable_(ss, 'Books');
  const bookMap = {};
  books.forEach(function(b) { bookMap[String(b.BookCode).toUpperCase()] = b; });

  const all = readTable_(ss, 'Abstracts');
  const out = [];

  all.forEach(function(a) {
    const bCode = String(a.BookCode).toUpperCase();
    if (bookCode && bCode !== bookCode) return;
    const book = bookMap[bCode];
    if (!book) return;

    const myBookRole = getActorBookRole_(book, actor);
    const isMyOwn = String(a.CorrespondingEmail).trim().toLowerCase() === actor.emailNorm;
    const conflict = hasAuthorConflict_(a, actor.emailNorm);

    if (myBookRole === 'LEAD_EDITOR' || myBookRole === 'CO_EDITOR') {
      out.push({
        abstractId: a.AbstractID,
        submissionId: a.SubmissionID,
        bookCode: bCode,
        correspondingEmail: a.CorrespondingEmail,
        correspondingName: a.CorrespondingName,
        affiliation: a.Affiliation,
        coAuthors: safeJsonParse_(a.CoAuthorsJSON, a.CoAuthorsJSON),
        chapterTitle: a.ChapterTitle,
        abstractText: a.AbstractText,
        keywords: a.Keywords,
        customFields: safeJsonParse_(a.CustomFieldsJSON, {}),
        coEditorReviews: conflict ? [] : safeJsonParse_(a.CoEditorReviewsJSON, []),
        leadDecision: a.LeadDecision || 'PENDING',
        leadComment: conflict ? '[REDACTED DUE TO AUTHOR CONFLICT OF INTEREST]' : (a.LeadComment || ''),
        status: a.Status,
        hasConflict: conflict,
        myBookRole: myBookRole,
        submittedAt: a.SubmittedAt
      });
    } else if (isMyOwn) {
      out.push({
        abstractId: a.AbstractID,
        submissionId: a.SubmissionID,
        bookCode: bCode,
        correspondingEmail: a.CorrespondingEmail,
        correspondingName: a.CorrespondingName,
        affiliation: a.Affiliation,
        coAuthors: safeJsonParse_(a.CoAuthorsJSON, a.CoAuthorsJSON),
        chapterTitle: a.ChapterTitle,
        abstractText: a.AbstractText,
        keywords: a.Keywords,
        customFields: safeJsonParse_(a.CustomFieldsJSON, {}),
        coEditorReviews: [],
        leadDecision: a.LeadDecision || 'PENDING',
        leadComment: a.LeadComment || '',
        status: a.Status,
        hasConflict: false,
        myBookRole: 'AUTHOR',
        submittedAt: a.SubmittedAt
      });
    }
  });

  return { ok: true, abstracts: out };
}

function handleSubmitCoEditorAbstractReview_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const abstractId = String(payload.abstractId || '').trim();
  const recommendation = String(payload.recommendation || '').trim().toUpperCase();
  const comment = String(payload.comment || '').trim();

  const validRecs = ['RECOMMEND_INVITE', 'RECOMMEND_INVITE_FRAMING', 'RECOMMEND_REJECT'];
  if (validRecs.indexOf(recommendation) === -1) {
    throw new Error('Invalid screening recommendation.');
  }

  const abstracts = readTable_(ss, 'Abstracts');
  const abs = abstracts.find(function(a) { return a.AbstractID === abstractId; });
  if (!abs) throw new Error('Abstract not found.');

  if (hasAuthorConflict_(abs, actor.emailNorm)) {
    throw new Error('CONFLICT OF INTEREST LOCK: You are listed as an author/co-author on this submission and cannot screen it.');
  }

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === String(abs.BookCode).toUpperCase(); });
  const role = getActorBookRole_(book, actor);
  if (role !== 'CO_EDITOR' && role !== 'LEAD_EDITOR') {
    throw new Error('Only assigned Co-Editors or Lead Editors of this book can submit abstract screenings.');
  }

  const reviews = safeJsonParse_(abs.CoEditorReviewsJSON, []);
  const existingIdx = reviews.findIndex(function(r) { return r.reviewerEmail === actor.emailNorm; });
  const entry = {
    reviewerEmail: actor.emailNorm,
    reviewerName: actor.FullName || actor.emailNorm,
    recommendation: recommendation,
    comment: comment,
    timestamp: nowIso_()
  };
  if (existingIdx >= 0) reviews[existingIdx] = entry;
  else reviews.push(entry);

  abs.CoEditorReviewsJSON = JSON.stringify(reviews);
  if (abs.Status === 'ABSTRACT_SUBMITTED') abs.Status = 'UNDER_TRIAGE';
  abs.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Abstracts', abs._rowIndex, abs);

  appendAudit_(ss, actor.emailNorm, 'COEDITOR_SCREEN_ABSTRACT', abs.SubmissionID, abs.BookCode, recommendation);
  return { ok: true, message: 'Screening recommendation recorded.' };
}

function handleSubmitLeadAbstractDecision_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const abstractId = String(payload.abstractId || '').trim();
  const decision = String(payload.decision || '').trim().toUpperCase(); // INVITED | INVITED_WITH_FRAMING | REJECTED
  const leadComment = String(payload.leadComment || '').trim();
  const sendEmailNow = payload.sendEmail !== false;

  if (['INVITED', 'INVITED_WITH_FRAMING', 'REJECTED'].indexOf(decision) === -1) {
    throw new Error('Decision must be INVITED, INVITED_WITH_FRAMING, or REJECTED.');
  }

  const abstracts = readTable_(ss, 'Abstracts');
  const abs = abstracts.find(function(a) { return a.AbstractID === abstractId; });
  if (!abs) throw new Error('Abstract not found.');

  if (hasAuthorConflict_(abs, actor.emailNorm)) {
    throw new Error('CONFLICT OF INTEREST LOCK: Another Lead Editor or Admin without author conflict must finalize this decision.');
  }

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === String(abs.BookCode).toUpperCase(); });
  if (getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
    throw new Error('Only a Lead Editor of ' + abs.BookCode + ' can record the final abstract decision.');
  }

  abs.LeadDecision = decision;
  abs.LeadComment = leadComment;
  abs.Status = decision === 'REJECTED' ? 'ABSTRACT_REJECTED' : 'INVITED_FULL_CHAPTER';
  abs.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Abstracts', abs._rowIndex, abs);

  // If invited, provision AWAITING_MANUSCRIPT slot if not already present
  if (decision !== 'REJECTED') {
    const manuscripts = readTable_(ss, 'Manuscripts');
    const existingMs = manuscripts.find(function(m) {
      return m.AbstractID === abs.AbstractID || (m.BookCode === abs.BookCode && m.SubmissionID === abs.SubmissionID);
    });
    if (!existingMs) {
      appendRowObject_(ss, 'Manuscripts', {
        ManuscriptID: 'MS-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
        SubmissionID: abs.SubmissionID,
        BookCode: abs.BookCode,
        AbstractID: abs.AbstractID,
        CorrespondingEmail: abs.CorrespondingEmail,
        ChapterTitle: abs.ChapterTitle,
        CurrentRound: 1,
        CurrentVersionLabel: 'Awaiting Upload',
        CurrentFileId: '',
        FileHistoryJSON: JSON.stringify([]),
        DeclarationsJSON: JSON.stringify({}),
        AssignedReviewersJSON: JSON.stringify([]),
        Status: 'AWAITING_MANUSCRIPT',
        DecisionHistoryJSON: JSON.stringify([]),
        DeadlineDate: book.ManuscriptDeadline || '',
        SubmittedAt: '',
        UpdatedAt: nowIso_()
      });
    }
  }

  let mailRes = { sent: false, warning: '' };
  if (sendEmailNow) {
    const tplKey = decision === 'INVITED'
      ? 'ABSTRACT_INVITE'
      : (decision === 'INVITED_WITH_FRAMING' ? 'ABSTRACT_INVITE_FRAMING' : 'ABSTRACT_REJECT');
    mailRes = sendTemplatedBookEmail_(ss, book, tplKey, abs.CorrespondingEmail, {
      AUTHOR_NAME: abs.CorrespondingName,
      BOOK_TITLE: book.Title,
      BOOK_CODE: abs.BookCode,
      SUBMISSION_ID: abs.SubmissionID,
      CHAPTER_TITLE: abs.ChapterTitle,
      EDITOR_COMMENTS: leadComment || 'No additional comments provided.',
      DEADLINE: book.ManuscriptDeadline || 'See portal for schedule',
      ACTION_URL: getFrontendUrl_()
    });
  }

  appendAudit_(ss, actor.emailNorm, 'LEAD_ABSTRACT_DECISION', abs.SubmissionID, abs.BookCode, decision);
  return {
    ok: true,
    status: abs.Status,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}

// ---- Multi-File Submission Upload, Selective Reviewer Sharing & Proxy Download ----

const FILE_CATEGORIES = {
  ANONYMOUS_MANUSCRIPT: { label: 'Anonymous Manuscript', slug: 'AnonManuscript', defaultShare: true, confidential: false },
  TITLE_PAGE:           { label: 'Title Page & Author Bios', slug: 'TitlePage_CONFIDENTIAL', defaultShare: false, confidential: true },
  FIGURES_TABLES:       { label: 'Figures, Tables & Appendices', slug: 'FiguresTables', defaultShare: true, confidential: false },
  RESPONSE_LETTER:      { label: 'Anonymized Response to Reviewers', slug: 'ResponseLetter', defaultShare: true, confidential: false },
  COVER_LETTER:         { label: 'Cover Letter to Editors', slug: 'CoverLetter_CONFIDENTIAL', defaultShare: false, confidential: true }
};

function normalizeCategory_(c) {
  const k = String(c || 'ANONYMOUS_MANUSCRIPT').trim().toUpperCase();
  return FILE_CATEGORIES[k] ? k : 'ANONYMOUS_MANUSCRIPT';
}

function getMimeByExt_(ext, fallback) {
  if (fallback && fallback !== 'application/octet-stream') return fallback;
  const map = {
    '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    '.pdf': 'application/pdf',
    '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    '.csv': 'text/csv',
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.zip': 'application/zip'
  };
  return map[ext] || 'application/octet-stream';
}

function getNormalizedFiles_(ms) {
  const raw = safeJsonParse_(ms.FileHistoryJSON, []);
  const out = raw.filter(function(f) { return f && f.fileId; }).map(function(f) {
    const cat = normalizeCategory_(f.category);
    const meta = FILE_CATEGORIES[cat];
    return {
      fileId: f.fileId,
      fileName: f.fileName || (ms.BookCode + '_' + ms.SubmissionID + '_' + (f.versionLabel || 'R1v1') + '.docx'),
      category: cat,
      categoryLabel: f.categoryLabel || meta.label,
      confidential: Boolean(meta.confidential),
      defaultReviewerShare: Boolean(meta.defaultShare),
      versionLabel: f.versionLabel || ms.CurrentVersionLabel || 'R1v1',
      round: Number(f.round || ms.CurrentRound || 1),
      mimeType: f.mimeType || 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      uploadedAt: f.uploadedAt || ms.SubmittedAt || ''
    };
  });
  if (out.length === 0 && ms.CurrentFileId) {
    out.push({
      fileId: ms.CurrentFileId,
      fileName: ms.BookCode + '_' + ms.SubmissionID + '_' + (ms.CurrentVersionLabel || 'R1v1') + '.docx',
      category: 'ANONYMOUS_MANUSCRIPT',
      categoryLabel: FILE_CATEGORIES.ANONYMOUS_MANUSCRIPT.label,
      confidential: false,
      defaultReviewerShare: true,
      versionLabel: ms.CurrentVersionLabel || 'R1v1',
      round: Number(ms.CurrentRound || 1),
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      uploadedAt: ms.SubmittedAt || ''
    });
  }
  return out;
}

function getActiveFiles_(ms, optMaxRound) {
  const latest = {};
  getNormalizedFiles_(ms).forEach(function(f) {
    if (optMaxRound && Number(f.round) > Number(optMaxRound)) return;
    latest[f.category] = f;
  });
  const order = ['ANONYMOUS_MANUSCRIPT', 'RESPONSE_LETTER', 'FIGURES_TABLES', 'TITLE_PAGE', 'COVER_LETTER'];
  const list = [];
  order.forEach(function(k) { if (latest[k]) list.push(latest[k]); });
  return list;
}

function getSharedMap_(ms) {
  const parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
  return (parsed && !Array.isArray(parsed) && parsed.sharedFilesByReviewId) ? parsed.sharedFilesByReviewId : {};
}

function saveSharedForReview_(ms, reviewId, fileIds) {
  let parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    parsed = { sharedFilesByReviewId: {} };
  }
  if (!parsed.sharedFilesByReviewId) parsed.sharedFilesByReviewId = {};
  parsed.sharedFilesByReviewId[reviewId] = fileIds;
  ms.AssignedReviewersJSON = JSON.stringify(parsed);
}

function resolveReviewerFiles_(ms, rev) {
  const all = getNormalizedFiles_(ms);
  const map = getSharedMap_(ms);
  if (Array.isArray(map[rev.ReviewID])) {
    return all.filter(function(f) {
      return !f.confidential && map[rev.ReviewID].indexOf(f.fileId) !== -1;
    });
  }
  return getActiveFiles_(ms, rev.Round).filter(function(f) {
    return !f.confidential && f.defaultReviewerShare;
  });
}

function handleSubmitManuscript_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const manuscriptId = String(payload.manuscriptId || '').trim();
  const declarations = payload.declarations || {};

  let incoming = [];
  if (Array.isArray(payload.files) && payload.files.length > 0) {
    incoming = payload.files;
  } else if (payload.fileBase64) {
    incoming = [{
      category: payload.category || 'ANONYMOUS_MANUSCRIPT',
      fileName: payload.fileName || 'manuscript.docx',
      mimeType: payload.mimeType || 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      fileBase64: payload.fileBase64,
      scrubReport: payload.scrubReport || {}
    }];
  }
  if (!manuscriptId || !incoming.length) throw new Error('Manuscript slot and at least one file are required.');

  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) { return m.ManuscriptID === manuscriptId; });
  if (!ms) throw new Error('Manuscript slot not found.');

  if (String(ms.CorrespondingEmail).trim().toLowerCase() !== actor.emailNorm && actor.roles.indexOf('ADMIN') === -1) {
    throw new Error('Only the corresponding author can upload files to this chapter.');
  }

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
  let targetFolder = null;
  if (book && book.DriveBookFolderId) {
    try { targetFolder = DriveApp.getFolderById(book.DriveBookFolderId); } catch (e) { targetFolder = null; }
  }
  if (!targetFolder) targetFolder = getRootFolder_();

  const history = getNormalizedFiles_(ms);
  const roundNum = Number(ms.CurrentRound || 1);
  const hasAnonInRound = history.some(function(f) { return f.category === 'ANONYMOUS_MANUSCRIPT' && Number(f.round) === roundNum; });
  const incomingAnon = incoming.some(function(f) { return normalizeCategory_(f.category) === 'ANONYMOUS_MANUSCRIPT'; });
  if (!hasAnonInRound && !incomingAnon) {
    throw new Error('Please upload the Anonymous Manuscript (.docx) for Round ' + roundNum + '.');
  }

  const uploaded = [];
  incoming.forEach(function(item) {
    const b64 = String(item.fileBase64 || '').trim();
    if (!b64) return;
    const cat = normalizeCategory_(item.category);
    const meta = FILE_CATEGORIES[cat];
    const orig = String(item.fileName || 'file.docx').trim();
    const mExt = orig.toLowerCase().match(/(\.[a-z0-9]{2,5})$/);
    const ext = mExt ? mExt[1] : '.docx';
    if (cat === 'ANONYMOUS_MANUSCRIPT' && ext !== '.docx') {
      throw new Error('Anonymous Manuscript must be a .docx file.');
    }

    const verIdx = history.filter(function(h) { return h.category === cat && Number(h.round) === roundNum; }).length + 1;
    const versionLabel = 'R' + roundNum + 'v' + verIdx;
    const cleanFileName = ms.BookCode + '_' + ms.SubmissionID + '_' + meta.slug + '_' + versionLabel + ext;
    const mime = getMimeByExt_(ext, item.mimeType);

    const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, cleanFileName);
    const driveFile = targetFolder.createFile(blob);

    const rec = {
      versionLabel: versionLabel,
      category: cat,
      categoryLabel: meta.label,
      confidential: meta.confidential,
      defaultReviewerShare: meta.defaultShare,
      fileName: cleanFileName,
      mimeType: mime,
      fileId: driveFile.getId(),
      round: roundNum,
      scrubReport: item.scrubReport || {},
      uploadedAt: nowIso_()
    };
    history.push(rec);
    uploaded.push(rec);
    if (cat === 'ANONYMOUS_MANUSCRIPT') {
      ms.CurrentVersionLabel = versionLabel;
      ms.CurrentFileId = driveFile.getId();
    }
  });

  ms.FileHistoryJSON = JSON.stringify(history);
  if (Object.keys(declarations).length > 0) ms.DeclarationsJSON = JSON.stringify(declarations);
  if (ms.Status === 'AWAITING_MANUSCRIPT' || ms.Status === 'REVISION_REQUESTED') {
    ms.Status = roundNum > 1 ? 'REVISED_SUBMITTED' : 'MANUSCRIPT_SUBMITTED';
  }
  ms.SubmittedAt = nowIso_();
  ms.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);

  appendAudit_(ss, actor.emailNorm, 'UPLOAD_MANUSCRIPT', ms.SubmissionID, ms.BookCode, uploaded.map(function(u){return u.fileName;}).join(', '));
  return { ok: true, uploadedFiles: uploaded, fileName: uploaded.length ? uploaded[0].fileName : '', versionLabel: ms.CurrentVersionLabel, status: ms.Status };
}

function handleListManuscripts_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  const books = readTable_(ss, 'Books');
  const bookMap = {};
  books.forEach(function(b) { bookMap[String(b.BookCode).toUpperCase()] = b; });

  const abstracts = readTable_(ss, 'Abstracts');
  const absMap = {};
  abstracts.forEach(function(a) { absMap[a.AbstractID] = a; });

  const allReviews = readTable_(ss, 'Reviews');
  const allMs = readTable_(ss, 'Manuscripts');
  const out = [];

  allMs.forEach(function(m) {
    const bCode = String(m.BookCode).toUpperCase();
    if (bookCode && bCode !== bookCode) return;
    const book = bookMap[bCode];
    if (!book) return;

    const abs = absMap[m.AbstractID] || { CorrespondingEmail: m.CorrespondingEmail, CoAuthorsJSON: '' };
    const conflict = hasAuthorConflict_(abs, actor.emailNorm);
    const myBookRole = getActorBookRole_(book, actor);
    const isMyOwn = String(m.CorrespondingEmail).trim().toLowerCase() === actor.emailNorm;
    const msReviews = allReviews.filter(function(r) { return r.ManuscriptID === m.ManuscriptID; });
    const activeFiles = getActiveFiles_(m);
    const visibleFiles = (conflict && !isMyOwn) ? activeFiles.filter(function(f) { return !f.confidential; }) : activeFiles;

    if (myBookRole === 'LEAD_EDITOR' || myBookRole === 'CO_EDITOR') {
      out.push({
        manuscriptId: m.ManuscriptID,
        submissionId: m.SubmissionID,
        bookCode: bCode,
        correspondingEmail: (conflict && !isMyOwn) ? '[Author View Only]' : m.CorrespondingEmail,
        chapterTitle: m.ChapterTitle,
        currentRound: Number(m.CurrentRound || 1),
        currentVersionLabel: m.CurrentVersionLabel,
        hasFile: visibleFiles.length > 0,
        activeFiles: visibleFiles,
        declarations: safeJsonParse_(m.DeclarationsJSON, {}),
        status: m.Status,
        deadlineDate: m.DeadlineDate,
        hasConflict: conflict,
        myBookRole: myBookRole,
        decisionHistory: safeJsonParse_(m.DecisionHistoryJSON, []),
        reviews: conflict ? [] : msReviews.map(function(r) {
          const allowed = resolveReviewerFiles_(m, r);
          return {
            reviewId: r.ReviewID,
            round: r.Round,
            reviewerName: r.ReviewerName,
            reviewerEmail: r.ReviewerEmail,
            status: r.Status,
            recommendation: r.Recommendation,
            sharedFileIds: allowed.map(function(f) { return f.fileId; }),
            formResponses: safeJsonParse_(r.FormResponsesJSON, {}),
            commentsToAuthor: r.CommentsToAuthor,
            confidentialComments: r.ConfidentialCommentsToEditor,
            dueDate: r.DueDate,
            submittedAt: r.SubmittedAt
          };
        })
      });
    } else if (isMyOwn) {
      out.push({
        manuscriptId: m.ManuscriptID,
        submissionId: m.SubmissionID,
        bookCode: bCode,
        correspondingEmail: m.CorrespondingEmail,
        chapterTitle: m.ChapterTitle,
        currentRound: Number(m.CurrentRound || 1),
        currentVersionLabel: m.CurrentVersionLabel,
        hasFile: activeFiles.length > 0,
        activeFiles: activeFiles,
        declarations: safeJsonParse_(m.DeclarationsJSON, {}),
        status: m.Status,
        deadlineDate: m.DeadlineDate,
        hasConflict: false,
        myBookRole: 'AUTHOR',
        decisionHistory: safeJsonParse_(m.DecisionHistoryJSON, []),
        reviews: (m.Status === 'REVISION_REQUESTED' || m.Status === 'ACCEPTED' || m.Status === 'REJECTED')
          ? msReviews.filter(function(r) { return r.Status === 'COMPLETED'; }).map(function(r, idx) {
              return {
                reviewId: r.ReviewID,
                round: r.Round,
                reviewerName: 'Reviewer ' + (idx + 1),
                status: r.Status,
                recommendation: r.Recommendation,
                formResponses: safeJsonParse_(r.FormResponsesJSON, {}),
                commentsToAuthor: r.CommentsToAuthor,
                confidentialComments: ''
              };
            })
          : []
      });
    }
  });

  return { ok: true, manuscripts: out };
}

function handleDownloadManuscriptProxy_(ss, payload) {
  const reqFileId = String(payload.fileId || '').trim();
  let targetFileId = '';

  if (payload.reviewToken) {
    const tokenHash = sha256Hex_(String(payload.reviewToken).trim());
    const reviews = readTable_(ss, 'Reviews');
    const rev = reviews.find(function(r) {
      return r.OneClickTokenHash === tokenHash && new Date(r.TokenExpiresAt).getTime() > Date.now();
    });
    if (!rev) throw new Error('Invalid or expired reviewer link.');
    const ms = readTable_(ss, 'Manuscripts').find(function(m) { return m.ManuscriptID === rev.ManuscriptID; });
    if (!ms) throw new Error('Manuscript not found.');
    const allowed = resolveReviewerFiles_(ms, rev);
    if (!allowed.length) throw new Error('No review files have been shared with you yet.');
    if (reqFileId) {
      const hit = allowed.find(function(f) { return f.fileId === reqFileId; });
      if (!hit) throw new Error('Access denied: This file is restricted from peer reviewers.');
      targetFileId = hit.fileId;
    } else {
      targetFileId = allowed[0].fileId;
    }
  } else {
    const actor = requireSession_(ss, payload.sessionToken);
    const ms = readTable_(ss, 'Manuscripts').find(function(m) { return m.ManuscriptID === String(payload.manuscriptId || '').trim(); });
    if (!ms) throw new Error('Manuscript not found.');
    const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
    const role = getActorBookRole_(book, actor);
    const isAuthor = String(ms.CorrespondingEmail).trim().toLowerCase() === actor.emailNorm;
    if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR' && !isAuthor) throw new Error('Access denied.');
    const allFiles = getNormalizedFiles_(ms);
    if (reqFileId) {
      const hit = allFiles.find(function(f) { return f.fileId === reqFileId; });
      if (!hit) throw new Error('File does not belong to this chapter.');
      targetFileId = hit.fileId;
    } else {
      targetFileId = ms.CurrentFileId || (allFiles.length ? allFiles[0].fileId : '');
    }
  }

  if (!targetFileId) throw new Error('No manuscript file uploaded yet.');
  const file = DriveApp.getFileById(targetFileId);
  const blob = file.getBlob();
  return {
    ok: true,
    fileName: file.getName(),
    mimeType: blob.getContentType(),
    fileBase64: Utilities.base64Encode(blob.getBytes())
  };
}

function handleInviteReviewer_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const manuscriptId = String(payload.manuscriptId || '').trim();
  const reviewerEmail = String(payload.reviewerEmail || '').trim().toLowerCase();
  const reviewerName = String(payload.reviewerName || '').trim();
  const dueDate = String(payload.dueDate || '').trim();

  if (!manuscriptId || !reviewerEmail || !reviewerName) {
    throw new Error('Manuscript, Reviewer Name, and Reviewer Email are required.');
  }

  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) { return m.ManuscriptID === manuscriptId; });
  if (!ms) throw new Error('Manuscript not found.');

  const abstracts = readTable_(ss, 'Abstracts');
  const abs = abstracts.find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
  if (hasAuthorConflict_(abs, actor.emailNorm)) {
    throw new Error('CONFLICT OF INTEREST LOCK: Conflicted editors cannot assign reviewers to their own chapter.');
  }
  if (hasAuthorConflict_(abs, reviewerEmail)) {
    throw new Error('CONFLICT OF INTEREST: The invited reviewer is listed as an author/co-author on this chapter.');
  }

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
  const role = getActorBookRole_(book, actor);
  if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR') {
    throw new Error('Only Lead Editors or Co-Editors can invite reviewers.');
  }

  const allFiles = getNormalizedFiles_(ms);
  let sharedIds = [];
  if (Array.isArray(payload.sharedFileIds)) {
    payload.sharedFileIds.forEach(function(fid) {
      const f = allFiles.find(function(x) { return x.fileId === fid; });
      if (f && !f.confidential && sharedIds.indexOf(fid) === -1) sharedIds.push(fid);
    });
  } else {
    sharedIds = getActiveFiles_(ms).filter(function(f) { return !f.confidential && f.defaultReviewerShare; }).map(function(f) { return f.fileId; });
  }

  const rawToken = randomToken_(40);
  const tokenHash = sha256Hex_(rawToken);
  const reviewId = 'REV-' + Utilities.getUuid().slice(0, 8).toUpperCase();

  appendRowObject_(ss, 'Reviews', {
    ReviewID: reviewId,
    ManuscriptID: ms.ManuscriptID,
    SubmissionID: ms.SubmissionID,
    BookCode: ms.BookCode,
    Round: ms.CurrentRound || 1,
    ReviewerEmail: reviewerEmail,
    ReviewerName: reviewerName,
    OneClickTokenHash: tokenHash,
    TokenExpiresAt: new Date(Date.now() + 60 * 24 * 3600 * 1000).toISOString(),
    Status: 'INVITED',
    Recommendation: '',
    FormResponsesJSON: JSON.stringify({}),
    CommentsToAuthor: '',
    ConfidentialCommentsToEditor: '',
    DueDate: dueDate || book.RevisionDeadline || '',
    SubmittedAt: '',
    UpdatedAt: nowIso_()
  });

  saveSharedForReview_(ms, reviewId, sharedIds);
  if (ms.Status === 'MANUSCRIPT_SUBMITTED' || ms.Status === 'REVISED_SUBMITTED') {
    ms.Status = 'UNDER_REVIEW';
  }
  ms.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);

  const oneClickUrl = getFrontendUrl_() + '?reviewToken=' + encodeURIComponent(rawToken);
  const mailRes = sendTemplatedBookEmail_(ss, book, 'REVIEWER_INVITE', reviewerEmail, {
    AUTHOR_NAME: reviewerName,
    BOOK_TITLE: book.Title,
    BOOK_CODE: ms.BookCode,
    SUBMISSION_ID: ms.SubmissionID,
    CHAPTER_TITLE: ms.ChapterTitle,
    EDITOR_COMMENTS: String(payload.personalNote || ''),
    DEADLINE: dueDate || 'within 3 weeks',
    ACTION_URL: oneClickUrl
  });

  appendAudit_(ss, actor.emailNorm, 'INVITE_REVIEWER', ms.SubmissionID, ms.BookCode, reviewerEmail);
  return {
    ok: true,
    reviewId: reviewId,
    sharedFileIds: sharedIds,
    oneClickUrl: oneClickUrl,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}

function handleUpdateReviewerSharedFiles_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const manuscriptId = String(payload.manuscriptId || '').trim();
  const reviewId = String(payload.reviewId || '').trim();
  const reqIds = Array.isArray(payload.sharedFileIds) ? payload.sharedFileIds : [];

  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) { return m.ManuscriptID === manuscriptId; });
  if (!ms) throw new Error('Manuscript not found.');

  const abs = readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
  if (hasAuthorConflict_(abs, actor.emailNorm)) throw new Error('CONFLICT OF INTEREST LOCK.');

  const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
  const role = getActorBookRole_(book, actor);
  if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR') throw new Error('Access denied.');

  const allFiles = getNormalizedFiles_(ms);
  const cleanIds = [];
  reqIds.forEach(function(fid) {
    const hit = allFiles.find(function(f) { return f.fileId === fid; });
    if (hit && !hit.confidential && cleanIds.indexOf(fid) === -1) cleanIds.push(fid);
  });

  saveSharedForReview_(ms, reviewId, cleanIds);
  ms.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
  appendAudit_(ss, actor.emailNorm, 'UPDATE_REVIEWER_FILES', ms.SubmissionID, ms.BookCode, reviewId + ' (' + cleanIds.length + ' files)');
  return { ok: true, sharedFileIds: cleanIds, message: 'Updated shared files for reviewer (' + cleanIds.length + ' anonymized file(s) enabled).' };
}

function handleGetReviewerPortalByToken_(ss, payload) {
  const rawToken = String(payload.reviewToken || '').trim();
  if (!rawToken) throw new Error('Missing review token.');
  const tokenHash = sha256Hex_(rawToken);

  const reviews = readTable_(ss, 'Reviews');
  const rev = reviews.find(function(r) {
    return r.OneClickTokenHash === tokenHash && new Date(r.TokenExpiresAt).getTime() > Date.now();
  });
  if (!rev) throw new Error('This one-click review link is invalid or has expired.');

  const ms = readTable_(ss, 'Manuscripts').find(function(m) { return m.ManuscriptID === rev.ManuscriptID; });
  const abs = ms ? readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) : null;
  const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(rev.BookCode).toUpperCase(); });
  const sharedFiles = ms ? resolveReviewerFiles_(ms, rev) : [];

  return {
    ok: true,
    assignment: {
      reviewId: rev.ReviewID,
      bookCode: rev.BookCode,
      bookTitle: book ? book.Title : rev.BookCode,
      submissionId: rev.SubmissionID,
      round: rev.Round,
      chapterTitle: ms ? ms.ChapterTitle : '',
      abstractText: abs ? abs.AbstractText : '',
      keywords: abs ? abs.Keywords : '',
      reviewerName: rev.ReviewerName,
      status: rev.Status,
      dueDate: rev.DueDate,
      hasManuscriptFile: sharedFiles.length > 0,
      sharedFiles: sharedFiles,
      reviewFormSchema: book ? safeJsonParse_(book.ReviewFormSchemaJSON, DEFAULT_REVIEW_SCHEMA) : DEFAULT_REVIEW_SCHEMA,
      existingRecommendation: rev.Recommendation || '',
      existingResponses: safeJsonParse_(rev.FormResponsesJSON, {}),
      existingCommentsToAuthor: rev.CommentsToAuthor || '',
      existingConfidential: rev.ConfidentialCommentsToEditor || ''
    }
  };
}

function handleRespondReviewerInvite_(ss, payload) {
  const rawToken = String(payload.reviewToken || '').trim();
  const response = String(payload.response || '').toUpperCase(); // ACCEPTED_INVITE | DECLINED_INVITE
  if (['ACCEPTED_INVITE', 'DECLINED_INVITE'].indexOf(response) === -1) {
    throw new Error('Invalid response.');
  }
  const tokenHash = sha256Hex_(rawToken);
  const reviews = readTable_(ss, 'Reviews');
  const rev = reviews.find(function(r) { return r.OneClickTokenHash === tokenHash; });
  if (!rev) throw new Error('Invalid review token.');

  rev.Status = response;
  rev.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Reviews', rev._rowIndex, rev);
  appendAudit_(ss, rev.ReviewerEmail, 'REVIEWER_INVITE_RESPONSE', rev.SubmissionID, rev.BookCode, response);
  return { ok: true, status: rev.Status };
}

function handleSubmitPeerReview_(ss, payload) {
  const rawToken = String(payload.reviewToken || '').trim();
  const tokenHash = sha256Hex_(rawToken);
  const reviews = readTable_(ss, 'Reviews');
  const rev = reviews.find(function(r) {
    return r.OneClickTokenHash === tokenHash && new Date(r.TokenExpiresAt).getTime() > Date.now();
  });
  if (!rev) throw new Error('Invalid or expired review token.');

  const rec = String(payload.recommendation || '').toUpperCase();
  if (['ACCEPT_AS_IS', 'MINOR_REVISION', 'MAJOR_REVISION', 'REJECT'].indexOf(rec) === -1) {
    throw new Error('Please choose an overall recommendation.');
  }

  rev.Recommendation = rec;
  rev.FormResponsesJSON = JSON.stringify(payload.formResponses || {});
  rev.CommentsToAuthor = String(payload.commentsToAuthor || '').trim();
  rev.ConfidentialCommentsToEditor = String(payload.confidentialComments || '').trim();
  rev.Status = 'COMPLETED';
  rev.SubmittedAt = nowIso_();
  rev.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Reviews', rev._rowIndex, rev);

  // Check if all active reviews for current round are completed
  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) { return m.ManuscriptID === rev.ManuscriptID; });
  if (ms) {
    const roundRevs = reviews.filter(function(r) {
      return r.ManuscriptID === ms.ManuscriptID && Number(r.Round) === Number(ms.CurrentRound) && r.Status !== 'DECLINED_INVITE';
    });
    const allDone = roundRevs.length > 0 && roundRevs.every(function(r) {
      return r.ReviewID === rev.ReviewID || r.Status === 'COMPLETED';
    });
    if (allDone) {
      ms.Status = 'REVIEWS_COMPLETED';
      ms.UpdatedAt = nowIso_();
      updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
    }
  }

  appendAudit_(ss, rev.ReviewerEmail, 'SUBMIT_PEER_REVIEW', rev.SubmissionID, rev.BookCode, rec);
  return { ok: true, message: 'Thank you—your peer review has been recorded.' };
}

function handleRecordManuscriptDecision_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const manuscriptId = String(payload.manuscriptId || '').trim();
  const decision = String(payload.decision || '').toUpperCase(); // REVISION_REQUESTED | ACCEPTED | REJECTED
  const editorComments = String(payload.editorComments || '').trim();
  const nextDeadline = String(payload.nextDeadline || '').trim();

  if (['REVISION_REQUESTED', 'ACCEPTED', 'REJECTED'].indexOf(decision) === -1) {
    throw new Error('Decision must be REVISION_REQUESTED, ACCEPTED, or REJECTED.');
  }

  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) { return m.ManuscriptID === manuscriptId; });
  if (!ms) throw new Error('Manuscript not found.');

  const abstracts = readTable_(ss, 'Abstracts');
  const abs = abstracts.find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
  if (hasAuthorConflict_(abs, actor.emailNorm)) {
    throw new Error('CONFLICT OF INTEREST LOCK: Conflicted editors cannot record decisions on their own chapter.');
  }

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
  if (getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
    throw new Error('Only a Lead Editor can finalize manuscript decisions.');
  }

  const decHistory = safeJsonParse_(ms.DecisionHistoryJSON, []);
  decHistory.push({
    round: Number(ms.CurrentRound || 1),
    decision: decision,
    editorComments: editorComments,
    decidedBy: actor.emailNorm,
    decidedAt: nowIso_()
  });

  ms.DecisionHistoryJSON = JSON.stringify(decHistory);
  ms.Status = decision;
  if (decision === 'REVISION_REQUESTED') {
    ms.CurrentRound = Number(ms.CurrentRound || 1) + 1;
    if (nextDeadline) ms.DeadlineDate = nextDeadline;
  }
  ms.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);

  const tplKey = decision === 'ACCEPTED'
    ? 'MANUSCRIPT_ACCEPTED'
    : (decision === 'REVISION_REQUESTED' ? 'MANUSCRIPT_REVISION' : 'MANUSCRIPT_REJECTED');

  const mailRes = sendTemplatedBookEmail_(ss, book, tplKey, ms.CorrespondingEmail, {
    AUTHOR_NAME: abs.CorrespondingName || ms.CorrespondingEmail,
    BOOK_TITLE: book.Title,
    BOOK_CODE: ms.BookCode,
    SUBMISSION_ID: ms.SubmissionID,
    CHAPTER_TITLE: ms.ChapterTitle,
    EDITOR_COMMENTS: editorComments || 'Please log in to the portal to view anonymized reviewer feedback.',
    DEADLINE: nextDeadline || ms.DeadlineDate || book.RevisionDeadline || 'TBA',
    ACTION_URL: getFrontendUrl_()
  });

  appendAudit_(ss, actor.emailNorm, 'MANUSCRIPT_DECISION', ms.SubmissionID, ms.BookCode, decision);
  return {
    ok: true,
    status: ms.Status,
    currentRound: ms.CurrentRound,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}


/**
 * ============================================================================
 * Mailer.gs — Per-Book Sender Names, Placeholder Interpolation & Quota Guard
 * ============================================================================
 */

const DEFAULT_EMAIL_TEMPLATES = [
  {
    key: 'ABSTRACT_RECEIVED',
    subject: '[{{BOOK_CODE}}] Abstract Received ({{SUBMISSION_ID}}): {{CHAPTER_TITLE}}',
    body: 'Dear {{AUTHOR_NAME}},\n\nThank you for submitting your chapter abstract "{{CHAPTER_TITLE}}" (Reference: {{SUBMISSION_ID}}) to "{{BOOK_TITLE}}".\n\n{{EDITOR_COMMENTS}}\n\nYou may check status updates anytime via the editorial portal:\n{{ACTION_URL}}\n\nBest regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'ABSTRACT_INVITE',
    subject: '[{{BOOK_CODE}}] Full Chapter Invitation ({{SUBMISSION_ID}}): {{CHAPTER_TITLE}}',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe are pleased to invite a full chapter manuscript based on your abstract "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for "{{BOOK_TITLE}}".\n\nEditorial Notes & Guidance:\n{{EDITOR_COMMENTS}}\n\nFull Chapter Deadline: {{DEADLINE}}\n\nPlease sign in to upload your anonymized .docx manuscript (metadata is automatically scrubbed in your browser before upload):\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'ABSTRACT_INVITE_FRAMING',
    subject: '[{{BOOK_CODE}}] Full Chapter Invitation with Framing Guidance ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe are pleased to invite a full chapter submission for "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) in "{{BOOK_TITLE}}", subject to addressing the editorial framing suggestions below as you prepare your full manuscript:\n\nRequired Framing & Scope Adjustments:\n{{EDITOR_COMMENTS}}\n\nFull Chapter Deadline: {{DEADLINE}}\nPortal Access:\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'ABSTRACT_REJECT',
    subject: '[{{BOOK_CODE}}] Editorial Decision on Abstract ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nThank you for giving us the opportunity to consider your abstract "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for "{{BOOK_TITLE}}". After careful screening against the volume scope and chapter balance, we regret that we are unable to invite a full chapter.\n\nEditorial Feedback:\n{{EDITOR_COMMENTS}}\n\nWith appreciation and best wishes,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'REVIEWER_INVITE',
    subject: '[{{BOOK_CODE}}] Peer Review Invitation: {{CHAPTER_TITLE}} ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe would be grateful for your expertise as a double-blind peer reviewer for a chapter submitted to "{{BOOK_TITLE}}".\n\nChapter Title: {{CHAPTER_TITLE}}\nTarget Review Due Date: {{DEADLINE}}\n\n{{EDITOR_COMMENTS}}\n\nOne-Click Reviewer Workspace (no account password required):\n{{ACTION_URL}}\n\nThank you for supporting scholarly peer review,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'MANUSCRIPT_REVISION',
    subject: '[{{BOOK_CODE}}] Revision Requested ({{SUBMISSION_ID}}): {{CHAPTER_TITLE}}',
    body: 'Dear {{AUTHOR_NAME}},\n\nPeer review for "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) in "{{BOOK_TITLE}}" is complete, and we invite you to submit a revised manuscript.\n\nLead Editor Synthesis & Revision Guidance:\n{{EDITOR_COMMENTS}}\n\nRevised Manuscript Deadline: {{DEADLINE}}\nSign in to read anonymized reviewer reports and upload your revised .docx chapter:\n{{ACTION_URL}}\n\nBest regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'MANUSCRIPT_ACCEPTED',
    subject: '[{{BOOK_CODE}}] Chapter Accepted ({{SUBMISSION_ID}}): {{CHAPTER_TITLE}}',
    body: 'Dear {{AUTHOR_NAME}},\n\nCongratulations! We are delighted to accept "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for publication in "{{BOOK_TITLE}}".\n\nEditorial Notes & Production Next Steps:\n{{EDITOR_COMMENTS}}\n\nPortal Link:\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'MANUSCRIPT_REJECTED',
    subject: '[{{BOOK_CODE}}] Editorial Decision on Manuscript ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nThank you for submitting "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) to "{{BOOK_TITLE}}". Following double-blind peer review, we regret that we cannot accept the chapter for publication in this volume.\n\nEditorial Summary:\n{{EDITOR_COMMENTS}}\n\nAnonymized review comments are available in the portal:\n{{ACTION_URL}}\n\nSincerely,\nEditorial Team — {{BOOK_TITLE}}'
  }
];

function seedDefaultEmailTemplates_(ss) {
  const existing = readTable_(ss, 'EmailTemplates');
  DEFAULT_EMAIL_TEMPLATES.forEach(function(tpl) {
    const found = existing.find(function(r) {
      return r.TemplateKey === tpl.key && r.BookCode === 'DEFAULT';
    });
    if (!found) {
      appendRowObject_(ss, 'EmailTemplates', {
        TemplateKey: tpl.key,
        BookCode: 'DEFAULT',
        SubjectTemplate: tpl.subject,
        BodyTemplate: tpl.body,
        UpdatedAt: nowIso_()
      });
    }
  });
}

function getFrontendUrl_() {
  const props = PropertiesService.getScriptProperties();
  let url = String(props.getProperty('FRONTEND_URL') || FIRST_TIME_SETUP.FRONTEND_URL || SYSTEM_CONFIG.DEFAULT_FRONTEND_URL || '').trim();
  if (!url || url.indexOf('yourusername.github.io') !== -1 || url.indexOf('yourname.github') !== -1) {
    throw new Error('FRONTEND_URL is still set to a placeholder. Please sync your live GitHub Pages URL in Admin Settings.');
  }
  const clean = url.replace(/\/?$/, '/');
  if (!props.getProperty('FRONTEND_URL')) props.setProperty('FRONTEND_URL', clean);
  return clean;
}

function interpolateTemplate_(str, vars) {
  let out = String(str || '');
  const map = Object.assign({}, vars || {});
  if (map.EDITOR_COMMENTS !== undefined && map.LEAD_COMMENT === undefined) {
    map.LEAD_COMMENT = map.EDITOR_COMMENTS;
  }
  Object.keys(map).forEach(function(k) {
    const re = new RegExp('\\{\\{\\s*' + k + '\\s*\\}\\}', 'g');
    out = out.replace(re, String(map[k] !== undefined && map[k] !== null ? map[k] : ''));
  });
  return out;
}

function sendQuotaSafeEmail_(opts) {
  const remaining = MailApp.getRemainingDailyQuota();
  if (remaining < 1) {
    return {
      sent: false,
      warning: 'Daily Gmail automated quota reached (0 remaining). Your record WAS SAVED safely in Google Sheets; please send this notification manually or wait for daily reset.'
    };
  }
  const mailOptions = {
    to: opts.to,
    subject: opts.subject,
    body: opts.body,
    name: opts.senderName || 'LEVMS Editorial Office'
  };
  if (opts.replyTo) mailOptions.replyTo = opts.replyTo;

  MailApp.sendEmail(mailOptions);
  return { sent: true, remaining: remaining - 1 };
}

function sendTemplatedBookEmail_(ss, book, templateKey, recipientEmail, vars) {
  const templates = readTable_(ss, 'EmailTemplates');
  let tpl = templates.find(function(t) {
    return t.TemplateKey === templateKey && String(t.BookCode).toUpperCase() === String(book.BookCode).toUpperCase();
  });
  if (!tpl) {
    tpl = templates.find(function(t) {
      return t.TemplateKey === templateKey && t.BookCode === 'DEFAULT';
    });
  }
  if (!tpl) {
    seedDefaultEmailTemplates_(ss);
    const fallback = DEFAULT_EMAIL_TEMPLATES.find(function(d) { return d.key === templateKey; });
    tpl = { SubjectTemplate: fallback.subject, BodyTemplate: fallback.body };
  }

  const subject = interpolateTemplate_(tpl.SubjectTemplate, vars);
  const body = interpolateTemplate_(tpl.BodyTemplate, vars);

  return sendQuotaSafeEmail_({
    to: recipientEmail,
    subject: subject,
    body: body,
    senderName: book.SenderName || (book.Title + ' Editorial Team'),
    replyTo: book.ReplyToEmail || undefined
  });
}

function handleListEmailTemplates_(ss, payload) {
  requireSession_(ss, payload.sessionToken);
  seedDefaultEmailTemplates_(ss);
  const rows = readTable_(ss, 'EmailTemplates').map(function(r) {
    return {
      templateKey: r.TemplateKey,
      bookCode: r.BookCode,
      subjectTemplate: r.SubjectTemplate,
      bodyTemplate: r.BodyTemplate,
      updatedAt: r.UpdatedAt
    };
  });
  return { ok: true, templates: rows };
}

function handleSaveEmailTemplate_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  if (actor.roles.indexOf('ADMIN') === -1 && actor.roles.indexOf('LEAD_EDITOR') === -1) {
    throw new Error('Only Admin or Lead Editors can edit email templates.');
  }
  const key = String(payload.templateKey || '').trim().toUpperCase();
  const bookCode = String(payload.bookCode || 'DEFAULT').trim().toUpperCase();
  const subject = String(payload.subjectTemplate || '').trim();
  const body = String(payload.bodyTemplate || '').trim();
  if (!key || !subject || !body) throw new Error('Template key, subject, and body are required.');

  const rows = readTable_(ss, 'EmailTemplates');
  const existing = rows.find(function(r) {
    return r.TemplateKey === key && String(r.BookCode).toUpperCase() === bookCode;
  });
  if (existing) {
    existing.SubjectTemplate = subject;
    existing.BodyTemplate = body;
    existing.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'EmailTemplates', existing._rowIndex, existing);
  } else {
    appendRowObject_(ss, 'EmailTemplates', {
      TemplateKey: key,
      BookCode: bookCode,
      SubjectTemplate: subject,
      BodyTemplate: body,
      UpdatedAt: nowIso_()
    });
  }
  appendAudit_(ss, actor.emailNorm, 'SAVE_EMAIL_TEMPLATE', key, bookCode, subject);
  return { ok: true, message: 'Saved email template ' + key + ' (' + bookCode + ').' };
}
