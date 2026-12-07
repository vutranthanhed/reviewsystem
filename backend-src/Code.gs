/**
 * ============================================================================
 * LEVMS v2.3 (Model A — Independent Self-Hosting Edition)
 * Turnkey Google Apps Script Backend
 * ============================================================================
 *
 * STEP 1: EDIT ONLY THESE 5 VALUES BEFORE RUNNING initializeLEVMS()
 */
const FIRST_TIME_SETUP = {
  INSTITUTION_OR_GROUP_NAME: 'My Edited Volumes Portal',
  ADMIN_NAME: 'Dr. Jane Doe',
  ADMIN_EMAIL: 'jane.doe@gmail.com',          // Lowercase email for Admin / Lead Editor login
  ADMIN_INITIAL_PASSWORD: 'ChangeMe2026!',    // Min 8 characters; change inside portal after first login
  FRONTEND_URL: 'https://yourusername.github.io/your-repo-name/' // Live GitHub Pages URL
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
  const id = PropertiesService.getScriptProperties().getProperty('DRIVE_ROOT_FOLDER_ID');
  if (!id) {
    throw new Error('Drive storage folder not configured. Please run initializeLEVMS().');
  }
  return DriveApp.getFolderById(id);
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
