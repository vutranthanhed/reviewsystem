/**
 * ============================================================================
 * LEVMS v2.5.0 — Complete Single-File Backend (Code.gs)
 * Model A: Independent Self-Hosted Turnkey Edition (In-Place Upgrade from v2.4.x)
 *
 * 100% Backwards-Compatible with existing 7-tab Google Sheets schema & tokens.
 * Upgrades in v2.5.0:
 *  - Fast batch setValues() Excel abstract import (~1-2s) + server-side deduplication
 *  - Safe Duplicate Abstract Scanner & Cleanup (UI + Sheets Admin Menu)
 *  - Fixed Abstract <-> Manuscript state sync on Re-invite / Reject
 *  - Full Peer Review Rubric (FormResponsesJSON) returned to Editors & Authors
 *  - Reviewer Link Recovery / Rotation & Author/Reviewer Friendly Reminder Emails
 *  - Strict COI check on confidential file proxy downloads
 *  - Normalized dd/MM/yyyy dates (auto-fixes M/D/YYYY cells like 2/28/2027)
 *  - In-App Audit Log viewer, Active Sheet/Drive diagnostics & Test Email sender
 *  - Word count tracking from browser .docx scrubber metadata
 *  - Bulk Mailing with tickbox status/recipient filtering, live preview & quota-safe batching
 *  - Zero hardcoded passwords in source code (safe for GitHub backups)
 *
 * IMPORTANT: In Google Apps Script, keep ONLY this Code.gs file (and appsscript.json).
 * When upgrading an existing live deployment:
 *   Deploy -> Manage deployments -> Edit (pencil) -> Version: New version -> Deploy
 *   (Do NOT click "New deployment", or the /exec URL will change!)
 * ============================================================================
 */
const SYSTEM_CONFIG = {
  INITIAL_ADMIN_EMAIL: 'vutranthanh.ed@gmail.com',
  INITIAL_ADMIN_NAME: 'Dr Vu Tran-Thanh',
  INITIAL_ADMIN_PASSWORD: 'CHANGE_ME_BEFORE_FIRST_INIT', // Never commit real passwords; existing password hashes are never overwritten
  DRIVE_ROOT_FOLDER_NAME: 'LEVMS_Books',
  DEFAULT_FRONTEND_URL: 'https://vutranthanhed.github.io/reviewsystem/',
  DEFAULT_TIMEZONE: 'Asia/Ho_Chi_Minh',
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

const LEVMS_VERSION = '2.5.2-model-a';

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
 * INITIALIZATION & GOOGLE SHEETS ADMIN MENU
 * Safe to run multiple times (idempotent: never wipes data or existing passwords).
 * ============================================================================
 */
function initializeLEVMS() {
  const email = (FIRST_TIME_SETUP.ADMIN_EMAIL || '').trim().toLowerCase();
  const frontUrl = (FIRST_TIME_SETUP.FRONTEND_URL || '').trim();
  const pwd = String(FIRST_TIME_SETUP.ADMIN_INITIAL_PASSWORD || '').trim();

  if (!email || email === 'jane.doe@gmail.com' || email.indexOf('@') === -1) {
    throw new Error('SETUP STOPPED: Please set your real ADMIN_EMAIL in FIRST_TIME_SETUP at the top of the script.');
  }
  if (!frontUrl || frontUrl.indexOf('yourusername.github.io') !== -1 || frontUrl.indexOf('yourname.github') !== -1) {
    throw new Error('SETUP STOPPED: Please set your real GitHub Pages FRONTEND_URL in FIRST_TIME_SETUP before running.');
  }

  const props = PropertiesService.getScriptProperties();
  const normalizedUrl = frontUrl.replace(/\/?$/, '/');
  const safeLabel = (FIRST_TIME_SETUP.INSTITUTION_OR_GROUP_NAME || 'LEVMS').replace(/[^\w\s\-]/g, '').trim();

  // 1. Auto-provision or reuse Private Drive Root Folder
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

  // 2. Auto-provision or reuse Master Spreadsheet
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

  // 4. Verify/create 7 tabs + protect Row 1 headers + seed any missing default templates
  verifyOrRepairSchema_(ss);
  seedDefaultEmailTemplates_(ss);

  // 5. Bootstrap initial Admin account (preserves existing password hash if already set)
  bootstrapInitialAdminAccount_(ss, email, FIRST_TIME_SETUP.ADMIN_NAME || 'System Admin', pwd);

  // 6. Install single daily maintenance trigger (removes duplicates first)
  installSingleDailyTrigger_('runDailyMaintenance');

  appendAudit_(ss, email, 'SYSTEM_INIT', sheetId, 'SYSTEM', 'Initialized/verified LEVMS ' + LEVMS_VERSION + ' instance.');

  Logger.log('============================================================');
  Logger.log('LEVMS INITIALIZED / VERIFIED SUCCESSFULLY (' + LEVMS_VERSION + ')');
  Logger.log('Drive Storage Folder : ' + rootFolder.getUrl());
  Logger.log('Master Spreadsheet   : ' + ss.getName() + ' -> ' + ss.getUrl());
  Logger.log('Frontend Portal URL  : ' + normalizedUrl);
  Logger.log('Initial Admin Login  : ' + email);
  Logger.log('NEXT STEP (Upgrade)  : Deploy -> Manage deployments -> Edit -> New version -> Deploy');
  Logger.log('============================================================');
}

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('LEVMS Admin')
      .addItem('Show System Connection Info', 'menuShowInfo')
      .addItem('Scan & Clean Duplicate Abstracts (Safe)', 'menuDeduplicateAbstracts')
      .addSeparator()
      .addItem('Verify / Repair System Schema', 'menuVerifySchema')
      .addToUi();
  } catch (e) {}
}

function menuVerifySchema() {
  const ss = getSpreadsheet_();
  verifyOrRepairSchema_(ss);
  seedDefaultEmailTemplates_(ss);
  SpreadsheetApp.getUi().alert('LEVMS schema verified and Row-1 header protections refreshed on:\n' + ss.getName());
}

function menuShowInfo() {
  const props = PropertiesService.getScriptProperties();
  const ss = getSpreadsheet_();
  let folderUrl = 'Not set';
  try { folderUrl = getRootFolder_().getUrl(); } catch (e) {}
  const dupReport = analyzeDuplicateAbstracts_(ss, '');
  const msg = [
    'Version: ' + LEVMS_VERSION,
    'Active Database Sheet: ' + ss.getName(),
    'Spreadsheet ID: ' + ss.getId(),
    'Spreadsheet URL: ' + ss.getUrl(),
    'Drive Folder URL: ' + folderUrl,
    'Frontend URL: ' + (props.getProperty('FRONTEND_URL') || 'Not set'),
    'Script Timezone: ' + (Session.getScriptTimeZone() || SYSTEM_CONFIG.DEFAULT_TIMEZONE),
    'Untouched Duplicate Abstracts Found: ' + dupReport.safeToDeleteCount,
    'Remaining Daily Email Quota: ' + MailApp.getRemainingDailyQuota()
  ].join('\n');
  SpreadsheetApp.getUi().alert(msg);
}

function menuDeduplicateAbstracts() {
  const ui = SpreadsheetApp.getUi();
  const ss = getSpreadsheet_();
  const report = analyzeDuplicateAbstracts_(ss, '');
  if (report.totalDuplicateRows === 0) {
    ui.alert('No duplicate abstracts found in ' + ss.getName() + '.');
    return;
  }
  const promptMsg = [
    'Active Database: ' + ss.getName(),
    'Duplicate groups found: ' + report.groups.length,
    'Safe untouched duplicates eligible for removal: ' + report.safeToDeleteCount,
    'Duplicates requiring manual review (have decisions/links — will NOT be deleted): ' + report.manualReviewCount,
    '',
    'Proceed to permanently delete ONLY the ' + report.safeToDeleteCount + ' untouched duplicate row(s)?'
  ].join('\n');

  const resp = ui.alert('LEVMS Safe Duplicate Cleanup', promptMsg, ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;

  const result = executeDuplicateCleanup_(ss, Session.getEffectiveUser().getEmail() || 'SHEET_ADMIN', '');
  ui.alert('Cleanup complete!\nDeleted untouched duplicate rows: ' + result.deletedCount + '\nSkipped (manual review): ' + result.skippedManualCount);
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
      hasLock = lock.tryLock(20000);
      if (!hasLock) {
        return jsonResponse_({
          ok: false,
          code: 'SERVER_BUSY',
          message: 'Another operation is currently saving to the spreadsheet. Please retry in a few seconds.'
        });
      }
    }

    resetRequestTableCache_();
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
    getAuthorPortalByToken: true,
    listEmailTemplates: true,
    listAuditLog: true,
    previewDuplicateAbstracts: true
  };
  return !readOnly[action];
}

function routeAction_(action, payload) {
  const ss = getSpreadsheet_();
  switch (action) {
    // Auth, Users & System Diagnostics
    case 'loginPassword': return handleLoginPassword_(ss, payload);
    case 'requestOtp': return handleRequestOtp_(ss, payload);
    case 'verifyOtp': return handleVerifyOtp_(ss, payload);
    case 'changePassword': return handleChangePassword_(ss, payload);
    case 'logout': return handleLogout_(ss, payload);
    case 'upsertUserAccount': return handleUpsertUserAccount_(ss, payload);
    case 'listUsers': return handleListUsers_(ss, payload);
    case 'getSystemHealth': return handleGetSystemHealth_(ss, payload);
    case 'listAuditLog': return handleListAuditLog_(ss, payload);
    case 'syncFrontendUrl': return handleSyncFrontendUrl_(ss, payload);

    // Books & Email Templates
    case 'listPublicBooks': return handleListPublicBooks_(ss);
    case 'listBooks': return handleListBooks_(ss, payload);
    case 'saveBook': return handleSaveBook_(ss, payload);
    case 'listEmailTemplates': return handleListEmailTemplates_(ss, payload);
    case 'saveEmailTemplate': return handleSaveEmailTemplate_(ss, payload);
    case 'sendTestEmailTemplate': return handleSendTestEmailTemplate_(ss, payload);

    // Abstracts, Fast Batch Import, Deduplication & Screening
    case 'submitAbstract': return handleSubmitAbstract_(ss, payload);
    case 'batchImportAbstracts': return handleBatchImportAbstracts_(ss, payload);
    case 'previewDuplicateAbstracts': return handlePreviewDuplicateAbstracts_(ss, payload);
    case 'cleanupDuplicateAbstracts': return handleCleanupDuplicateAbstracts_(ss, payload);
    case 'listAbstracts': return handleListAbstracts_(ss, payload);
    case 'submitCoEditorAbstractReview': return handleSubmitCoEditorAbstractReview_(ss, payload);
    case 'submitLeadAbstractDecision': return handleSubmitLeadAbstractDecision_(ss, payload);

    // Manuscripts, Double-Blind Review & Reminders
    case 'directInviteChapter': return handleDirectInviteChapter_(ss, payload);
    case 'withdrawChapterInvitation': return handleWithdrawChapterInvitation_(ss, payload);
    case 'submitManuscript': return handleSubmitManuscript_(ss, payload);
    case 'getAuthorPortalByToken': return handleGetAuthorPortalByToken_(ss, payload);
    case 'regenerateAuthorLink': return handleRegenerateAuthorLink_(ss, payload);
    case 'listManuscripts': return handleListManuscripts_(ss, payload);
    case 'downloadManuscriptProxy': return handleDownloadManuscriptProxy_(ss, payload);
    case 'inviteReviewer': return handleInviteReviewer_(ss, payload);
    case 'withdrawReviewerInvite': return handleWithdrawReviewerInvite_(ss, payload);
    case 'regenerateReviewerLink': return handleRegenerateReviewerLink_(ss, payload);
    case 'updateReviewerSharedFiles': return handleUpdateReviewerSharedFiles_(ss, payload);
    case 'getReviewerPortalByToken': return handleGetReviewerPortalByToken_(ss, payload);
    case 'respondReviewerInvite': return handleRespondReviewerInvite_(ss, payload);
    case 'submitPeerReview': return handleSubmitPeerReview_(ss, payload);
    case 'recordManuscriptDecision': return handleRecordManuscriptDecision_(ss, payload);
    case 'sendReminderEmail': return handleSendReminderEmail_(ss, payload);
    case 'sendBulkEmail': return handleSendBulkEmail_(ss, payload);

    default:
      throw new Error('Unknown API action: ' + action);
  }
}

// ---- Core Table & Utility Helpers ----

let _REQ_SS = null;
let _REQ_TABLE_CACHE = {};

function resetRequestTableCache_() {
  _REQ_TABLE_CACHE = {};
}

function getSpreadsheet_() {
  if (_REQ_SS) return _REQ_SS;
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) {
    throw new Error('Backend not initialized yet. Please run initializeLEVMS() in Google Apps Script first.');
  }
  _REQ_SS = SpreadsheetApp.openById(id);
  return _REQ_SS;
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

function pad2_(n) {
  const s = String(n);
  return s.length === 1 ? '0' + s : s;
}

/**
 * Formats dates consistently as dd/MM/yyyy.
 * Also safely auto-normalizes ambiguous US M/D/YYYY strings like "2/28/2027" -> "28/02/2027".
 */
function formatCleanDate_(val) {
  if (val === null || val === undefined || val === '') return '';
  const tz = Session.getScriptTimeZone() || SYSTEM_CONFIG.DEFAULT_TIMEZONE || 'Asia/Ho_Chi_Minh';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'dd/MM/yyyy');
  }
  const s = String(val).replace(/^'+/, '').trim();
  if (!s) return '';

  // ISO YYYY-MM-DD or full ISO timestamp
  const isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:$|T|\s)/);
  if (isoMatch) {
    return isoMatch[3] + '/' + isoMatch[2] + '/' + isoMatch[1];
  }

  // Slash date: dd/MM/yyyy or M/D/YYYY (when 2nd component > 12, definitely M/D/YYYY!)
  const slashMatch = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slashMatch) {
    const p1 = parseInt(slashMatch[1], 10);
    const p2 = parseInt(slashMatch[2], 10);
    const yyyy = slashMatch[3];
    if (p2 > 12 && p1 >= 1 && p1 <= 12) {
      return pad2_(p2) + '/' + pad2_(p1) + '/' + yyyy;
    }
    return pad2_(p1) + '/' + pad2_(p2) + '/' + yyyy;
  }

  // JavaScript Date.toString() form
  if (/^[A-Z][a-z]{2}\s+[A-Z][a-z]{2}\s+\d{1,2}\s+\d{4}\s+\d{2}:\d{2}:\d{2}\s+GMT/.test(s)) {
    const parsed = new Date(s);
    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, tz, 'dd/MM/yyyy');
    }
  }
  return s;
}

/**
 * Prefix date strings with leading apostrophe when storing into Google Sheets
 * so US-locale Sheets never re-parse "05/03/2027" as May 3 instead of March 5.
 */
function toSheetDateText_(val) {
  const clean = formatCleanDate_(val);
  return clean ? "'" + clean : '';
}

function normalizeTitleKey_(title) {
  return String(title || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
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
  if (_REQ_TABLE_CACHE[tabName]) {
    return _REQ_TABLE_CACHE[tabName];
  }
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    verifyOrRepairSchema_(ss);
    sheet = ss.getSheetByName(tabName);
  }
  const lastRow = sheet.getLastRow();
  const headers = SCHEMA[tabName];
  if (lastRow < 2) {
    _REQ_TABLE_CACHE[tabName] = [];
    return _REQ_TABLE_CACHE[tabName];
  }
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const rows = values.map(function(row, idx) {
    const obj = { _rowIndex: idx + 2 };
    headers.forEach(function(h, cIdx) {
      obj[h] = row[cIdx] === null || row[cIdx] === undefined ? '' : row[cIdx];
    });
    return obj;
  });
  _REQ_TABLE_CACHE[tabName] = rows;
  return rows;
}

function appendRowObject_(ss, tabName, obj) {
  const sheet = ss.getSheetByName(tabName);
  const headers = SCHEMA[tabName];
  const row = headers.map(function(h) {
    return obj[h] !== undefined && obj[h] !== null ? obj[h] : '';
  });
  sheet.appendRow(row);
  delete _REQ_TABLE_CACHE[tabName];
  if (tabName === 'Books') invalidatePublicBooksCache_();
}

function appendRowsBulk_(ss, tabName, objects) {
  if (!objects || !objects.length) return;
  const sheet = ss.getSheetByName(tabName);
  const headers = SCHEMA[tabName];
  const matrix = objects.map(function(obj) {
    return headers.map(function(h) {
      return obj[h] !== undefined && obj[h] !== null ? obj[h] : '';
    });
  });
  const startRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(startRow, 1, matrix.length, headers.length).setValues(matrix);
  delete _REQ_TABLE_CACHE[tabName];
  if (tabName === 'Books') invalidatePublicBooksCache_();
}

function updateRowObject_(ss, tabName, rowIndex, obj) {
  const sheet = ss.getSheetByName(tabName);
  const headers = SCHEMA[tabName];
  const row = headers.map(function(h) {
    return obj[h] !== undefined && obj[h] !== null ? obj[h] : '';
  });
  sheet.getRange(rowIndex, 1, 1, headers.length).setValues([row]);
  delete _REQ_TABLE_CACHE[tabName];
  if (tabName === 'Books') invalidatePublicBooksCache_();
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
 * AUTH, USERS, SYSTEM HEALTH & AUDIT LOG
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
  const isPlaceholderPwd = !initialPassword || initialPassword === 'CHANGE_ME_BEFORE_FIRST_INIT' || initialPassword === 'ChangeMe2026!';

  if (existing) {
    const roles = safeJsonParse_(existing.RolesJSON, []);
    if (roles.indexOf('ADMIN') === -1) roles.push('ADMIN');
    if (roles.indexOf('LEAD_EDITOR') === -1) roles.push('LEAD_EDITOR');
    existing.RolesJSON = JSON.stringify(roles);
    // Only set initial password if account has NO password hash yet
    if (!existing.PasswordHash) {
      if (isPlaceholderPwd || initialPassword.length < 8) {
        throw new Error('SETUP STOPPED: Admin account has no password yet. Set a real ADMIN_INITIAL_PASSWORD (min 8 chars) temporarily, run initializeLEVMS(), then clear it.');
      }
      const salt = randomToken_(16);
      existing.PasswordSalt = salt;
      existing.PasswordHash = hashPassword_(initialPassword, salt);
    }
    updateRowObject_(ss, 'Users', existing._rowIndex, existing);
    return;
  }

  if (isPlaceholderPwd || initialPassword.length < 8) {
    throw new Error('SETUP STOPPED: First-time setup requires a real ADMIN_INITIAL_PASSWORD (min 8 chars).');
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

function putSessionCache_(tokenHash, userRow) {
  try {
    const payload = {
      _rowIndex: userRow._rowIndex,
      UserID: userRow.UserID,
      Email: userRow.Email,
      FullName: userRow.FullName,
      Affiliation: userRow.Affiliation,
      RolesJSON: userRow.RolesJSON,
      SessionExpiresAt: userRow.SessionExpiresAt
    };
    CacheService.getScriptCache().put('SESS_' + tokenHash.slice(0, 32), JSON.stringify(payload), 600);
  } catch (e) {}
}

function clearSessionCache_(tokenHash) {
  if (!tokenHash) return;
  try { CacheService.getScriptCache().remove('SESS_' + tokenHash.slice(0, 32)); } catch (e) {}
}

function requireSession_(ss, sessionToken) {
  if (!sessionToken) throw new Error('Authentication required. Please sign in.');
  const tokenHash = sha256Hex_(String(sessionToken));
  const nowMs = Date.now();

  try {
    const cachedRaw = CacheService.getScriptCache().get('SESS_' + tokenHash.slice(0, 32));
    if (cachedRaw) {
      const cachedUser = JSON.parse(cachedRaw);
      if (cachedUser.SessionExpiresAt && new Date(cachedUser.SessionExpiresAt).getTime() > nowMs) {
        cachedUser.roles = safeJsonParse_(cachedUser.RolesJSON, ['AUTHOR']);
        cachedUser.emailNorm = String(cachedUser.Email).trim().toLowerCase();
        return cachedUser;
      }
    }
  } catch (e) {}

  const users = readTable_(ss, 'Users');
  const user = users.find(function(u) {
    return u.SessionTokenHash === tokenHash && u.SessionExpiresAt && new Date(u.SessionExpiresAt).getTime() > nowMs;
  });
  if (!user) throw new Error('Your session has expired. Please sign in again.');
  user.roles = safeJsonParse_(user.RolesJSON, ['AUTHOR']);
  user.emailNorm = String(user.Email).trim().toLowerCase();
  putSessionCache_(tokenHash, user);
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
  putSessionCache_(user.SessionTokenHash, user);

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
  putSessionCache_(user.SessionTokenHash, user);

  return {
    ok: true,
    sessionToken: rawSession,
    user: sanitizeUserForClient_(user)
  };
}

function handleChangePassword_(ss, payload) {
  const actorInfo = requireSession_(ss, payload.sessionToken);
  const newPassword = String(payload.newPassword || '');
  if (newPassword.length < 8) throw new Error('New password must be at least 8 characters.');

  const users = readTable_(ss, 'Users');
  const actor = users.find(function(u) { return String(u.Email).trim().toLowerCase() === actorInfo.emailNorm; });
  if (!actor) throw new Error('Account not found.');

  const salt = randomToken_(16);
  actor.PasswordSalt = salt;
  actor.PasswordHash = hashPassword_(newPassword, salt);
  updateRowObject_(ss, 'Users', actor._rowIndex, actor);
  appendAudit_(ss, actor.emailNorm, 'PASSWORD_CHANGED', actor.UserID, '', 'User updated account password.');
  return { ok: true, message: 'Password updated successfully.' };
}

function handleLogout_(ss, payload) {
  try {
    if (payload.sessionToken) {
      clearSessionCache_(sha256Hex_(String(payload.sessionToken)));
    }
    const users = readTable_(ss, 'Users');
    const tokenHash = sha256Hex_(String(payload.sessionToken || ''));
    const actor = users.find(function(u) { return u.SessionTokenHash === tokenHash; });
    if (actor) {
      actor.SessionTokenHash = '';
      actor.SessionExpiresAt = '';
      updateRowObject_(ss, 'Users', actor._rowIndex, actor);
    }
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
  const removeFromBookCode = String(payload.removeFromBookCode || '').trim().toUpperCase();
  const replaceRoles = Boolean(payload.replaceRoles);
  let requestedRoles = Array.isArray(payload.roles) ? payload.roles : ['CO_EDITOR'];

  if (!targetEmail || targetEmail.indexOf('@') === -1 || !fullName) {
    throw new Error('Valid email and full name are required.');
  }
  if (!isAdmin) {
    requestedRoles = requestedRoles.filter(function(r) { return r !== 'ADMIN'; });
  }
  if (!requestedRoles.length) requestedRoles = ['AUTHOR'];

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
    const existingRoles = safeJsonParse_(user.RolesJSON, []);
    let finalRoles;
    if (replaceRoles) {
      finalRoles = requestedRoles.slice();
      // Safeguard: never strip ADMIN from yourself
      if (targetEmail === actor.emailNorm && existingRoles.indexOf('ADMIN') !== -1 && finalRoles.indexOf('ADMIN') === -1) {
        finalRoles.push('ADMIN');
      }
    } else {
      finalRoles = existingRoles.slice();
      requestedRoles.forEach(function(r) {
        if (finalRoles.indexOf(r) === -1) finalRoles.push(r);
      });
    }
    user.FullName = fullName || user.FullName;
    if (payload.affiliation !== undefined) user.Affiliation = affiliation;
    user.RolesJSON = JSON.stringify(finalRoles);
    if (tempPassword) {
      if (tempPassword.length < 8) throw new Error('Temporary password must be at least 8 characters.');
      const salt = randomToken_(16);
      user.PasswordSalt = salt;
      user.PasswordHash = hashPassword_(tempPassword, salt);
    }
    if (user.SessionTokenHash) clearSessionCache_(user.SessionTokenHash);
    updateRowObject_(ss, 'Users', user._rowIndex, user);
  }

  // Assign Co-Editor or Lead Editor directly onto a Book
  if (bookCode) {
    const books = readTable_(ss, 'Books');
    const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
    if (book && getActorBookRole_(book, actor) === 'LEAD_EDITOR') {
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

  // Optional: remove user from a book's Co-Editor list
  if (removeFromBookCode) {
    const books = readTable_(ss, 'Books');
    const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === removeFromBookCode; });
    if (book && getActorBookRole_(book, actor) === 'LEAD_EDITOR') {
      const coList = safeJsonParse_(book.CoEditorEmailsJSON, []).filter(function(e) {
        return String(e).trim().toLowerCase() !== targetEmail;
      });
      book.CoEditorEmailsJSON = JSON.stringify(coList);
      book.UpdatedAt = nowIso_();
      updateRowObject_(ss, 'Books', book._rowIndex, book);
    }
  }

  appendAudit_(ss, actor.emailNorm, 'UPSERT_USER', targetEmail, bookCode || removeFromBookCode, 'Roles: ' + requestedRoles.join(','));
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
  const isLeadOrAdmin = actor.roles.indexOf('ADMIN') !== -1 || actor.roles.indexOf('LEAD_EDITOR') !== -1;
  let driveFolderUrl = '';
  if (isLeadOrAdmin) {
    try { driveFolderUrl = getRootFolder_().getUrl(); } catch (e) {}
  }
  let duplicateAbstractCount = 0;
  if (isLeadOrAdmin) {
    try {
      duplicateAbstractCount = analyzeDuplicateAbstracts_(ss, '').safeToDeleteCount;
    } catch (e) {}
  }

  return {
    ok: true,
    version: LEVMS_VERSION,
    frontendUrl: props.getProperty('FRONTEND_URL') || '',
    spreadsheetUrl: isLeadOrAdmin ? ss.getUrl() : '',
    spreadsheetName: isLeadOrAdmin ? ss.getName() : '',
    spreadsheetId: isLeadOrAdmin ? ss.getId() : '',
    driveFolderUrl: driveFolderUrl,
    scriptTimezone: Session.getScriptTimeZone() || SYSTEM_CONFIG.DEFAULT_TIMEZONE,
    remainingEmailQuota: MailApp.getRemainingDailyQuota(),
    duplicateAbstractCount: duplicateAbstractCount,
    isAdmin: actor.roles.indexOf('ADMIN') !== -1
  };
}

function handleListAuditLog_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const isAdmin = actor.roles.indexOf('ADMIN') !== -1;
  const isLead = actor.roles.indexOf('LEAD_EDITOR') !== -1;
  if (!isAdmin && !isLead) throw new Error('Only Administrators or Lead Editors can view the audit log.');

  const books = readTable_(ss, 'Books');
  const allowedBooks = {};
  books.forEach(function(b) {
    const role = getActorBookRole_(b, actor);
    if (isAdmin || role === 'LEAD_EDITOR' || role === 'CO_EDITOR') {
      allowedBooks[String(b.BookCode).toUpperCase()] = true;
    }
  });

  const limit = Math.min(Number(payload.limit || 200), 500);
  const filterBook = String(payload.bookCode || '').trim().toUpperCase();
  const rows = readTable_(ss, 'AuditLog');
  const entries = [];

  for (let i = rows.length - 1; i >= 0 && entries.length < limit; i--) {
    const r = rows[i];
    const bCode = String(r.BookCode || '').toUpperCase();
    if (!isAdmin && bCode && bCode !== 'SYSTEM' && bCode !== 'DEFAULT' && !allowedBooks[bCode]) continue;
    if (filterBook && bCode !== filterBook) continue;
    entries.push({
      timestamp: r.Timestamp,
      actorEmail: r.ActorEmail,
      action: r.Action,
      targetId: r.TargetID,
      bookCode: bCode,
      summary: r.Summary
    });
  }

  return {
    ok: true,
    totalCount: rows.length,
    entries: entries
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
    createdAt: u.CreatedAt || '',
    lastLoginAt: u.LastLoginAt || ''
  };
}


/**
 * ============================================================================
 * BOOKS, ROLES & CUSTOM FORM SCHEMAS
 * ============================================================================
 */

const DEFAULT_REVIEW_SCHEMA = [
  { id: 'originality_fit', label: '1. Scholarly Originality & Fit with Volume Theme', type: 'textarea', required: true },
  { id: 'conceptual_rigor', label: '2. Theoretical Framing & Conceptual Clarity', type: 'textarea', required: true },
  { id: 'methodology_evidence', label: '3. Methodological Rigor / Empirical or Analytical Evidence', type: 'textarea', required: true },
  { id: 'clarity_structure', label: '4. Organization, Academic Style & Readability', type: 'textarea', required: true }
];

function invalidatePublicBooksCache_() {
  try { CacheService.getScriptCache().remove('PUB_BOOKS_V25'); } catch (e) {}
  try { CacheService.getScriptCache().remove('PUB_BOOKS_V24'); } catch (e) {}
}

function handleListPublicBooks_(ss) {
  try {
    const cached = CacheService.getScriptCache().get('PUB_BOOKS_V25');
    if (cached) return { ok: true, books: JSON.parse(cached) };
  } catch (e) {}
  const books = readTable_(ss, 'Books')
    .filter(function(b) { return String(b.Visibility || 'PUBLIC').toUpperCase() === 'PUBLIC'; })
    .map(formatBookForClient_);
  try { CacheService.getScriptCache().put('PUB_BOOKS_V25', JSON.stringify(books), 90); } catch (e) {}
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
  if (!bookCode || !title) throw new Error('BookCode (e.g., LTI2027) and Title are required.');

  const books = readTable_(ss, 'Books');
  const existing = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });

  if (existing && !isAdmin) {
    const leads = safeJsonParse_(existing.LeadEditorEmailsJSON, []);
    if (leads.indexOf(actor.emailNorm) === -1) {
      throw new Error('Only an Admin or a Lead Editor of ' + bookCode + ' can modify its settings.');
    }
  }

  const leadEmails = payload.leadEditorEmails !== undefined
    ? normalizeEmailList_(payload.leadEditorEmails, actor.emailNorm)
    : (existing ? safeJsonParse_(existing.LeadEditorEmailsJSON, [actor.emailNorm]) : [actor.emailNorm]);
  const coEmails = payload.coEditorEmails !== undefined
    ? normalizeEmailList_(payload.coEditorEmails, null)
    : (existing ? safeJsonParse_(existing.CoEditorEmailsJSON, []) : []);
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
    if (payload.abstractDeadline !== undefined) existing.AbstractDeadline = String(payload.abstractDeadline || '');
    if (payload.manuscriptDeadline !== undefined) existing.ManuscriptDeadline = String(payload.manuscriptDeadline || '');
    if (payload.revisionDeadline !== undefined) existing.RevisionDeadline = String(payload.revisionDeadline || '');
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

function extractEmailsFromText_(raw) {
  const str = String(raw || '');
  const matches = str.match(/[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}/g) || [];
  const out = [];
  matches.forEach(function(m) {
    const clean = m.trim().toLowerCase();
    if (clean && out.indexOf(clean) === -1) out.push(clean);
  });
  return out;
}

function buildCcRecipients_(opts) {
  const primary = String(opts.primaryTo || '').trim().toLowerCase();
  const pool = [];
  if (opts.ccRaw) {
    const rawStr = Array.isArray(opts.ccRaw) ? opts.ccRaw.join(',') : String(opts.ccRaw);
    extractEmailsFromText_(rawStr).forEach(function(e) { pool.push(e); });
  }
  if (opts.ccCoAuthors && opts.coAuthorsRaw) {
    extractEmailsFromText_(opts.coAuthorsRaw).forEach(function(e) { pool.push(e); });
  }
  if (opts.ccBookTeam && opts.bookRow) {
    safeJsonParse_(opts.bookRow.LeadEditorEmailsJSON, []).forEach(function(e) { pool.push(String(e).trim().toLowerCase()); });
    safeJsonParse_(opts.bookRow.CoEditorEmailsJSON, []).forEach(function(e) { pool.push(String(e).trim().toLowerCase()); });
  }
  const deduped = [];
  pool.forEach(function(e) {
    if (e && e.indexOf('@') !== -1 && e !== primary && deduped.indexOf(e) === -1) {
      deduped.push(e);
    }
  });
  return deduped.join(', ');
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
    abstractDeadline: formatCleanDate_(b.AbstractDeadline),
    manuscriptDeadline: formatCleanDate_(b.ManuscriptDeadline),
    revisionDeadline: formatCleanDate_(b.RevisionDeadline)
  };
}


/**
 * ============================================================================
 * WORKFLOW — ABSTRACTS, FAST DEDUPLICATED IMPORT, COI WALL, DOUBLE-BLIND
 * MANUSCRIPTS, PROXIED DOWNLOADS, REMINDERS & ONE-CLICK PEER REVIEW
 * ============================================================================
 */

function hasAuthorConflict_(record, emailNorm) {
  if (!emailNorm || !record) return false;
  if (String(record.CorrespondingEmail || '').trim().toLowerCase() === emailNorm) return true;
  const rawCo = String(record.CoAuthorsJSON || '').toLowerCase();
  return rawCo.indexOf(emailNorm) !== -1;
}

function nextSubmissionId_(abstracts, bookCode, optManuscripts) {
  const code = String(bookCode || '').toUpperCase();
  let maxNum = 0;
  const scan = function(list) {
    (list || []).forEach(function(item) {
      if (String(item.BookCode || '').toUpperCase() !== code) return;
      const m = String(item.SubmissionID || '').match(/(\d+)$/);
      if (m) {
        const n = parseInt(m[1], 10);
        if (n > maxNum) maxNum = n;
      }
    });
  };
  scan(abstracts);
  scan(optManuscripts);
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
  const manuscripts = readTable_(ss, 'Manuscripts');

  // Guard against accidental double-click duplicate submission (same email + title in same book)
  const normTitle = normalizeTitleKey_(chapterTitle);
  const existingDup = abstracts.find(function(a) {
    return String(a.BookCode).toUpperCase() === bookCode &&
      String(a.CorrespondingEmail).trim().toLowerCase() === corrEmail &&
      normalizeTitleKey_(a.ChapterTitle) === normTitle;
  });
  if (existingDup) {
    throw new Error('An abstract with this title and email is already on file (Reference: ' + existingDup.SubmissionID + '). Please contact the editorial team if you need to update it.');
  }

  const subId = nextSubmissionId_(abstracts, bookCode, manuscripts);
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
    DEADLINE: formatCleanDate_(book.ManuscriptDeadline) || 'TBA',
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

/**
 * Fast O(1)-write Batch Abstract Importer with built-in server-side deduplication.
 * Uses setValues() bulk writes (1-2s instead of >30s row-by-row appendRow loops).
 */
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

  const existingAbstracts = readTable_(ss, 'Abstracts').slice();
  const existingManuscripts = readTable_(ss, 'Manuscripts');
  const existingUsers = readTable_(ss, 'Users');

  const seenSubIds = {};
  const seenEmailTitles = {};
  existingAbstracts.forEach(function(a) {
    if (String(a.BookCode).toUpperCase() !== bookCode) return;
    const sId = String(a.SubmissionID || '').trim().toUpperCase();
    if (sId) seenSubIds[sId] = true;
    const etKey = String(a.CorrespondingEmail || '').trim().toLowerCase() + '||' + normalizeTitleKey_(a.ChapterTitle);
    if (etKey !== '||') seenEmailTitles[etKey] = true;
  });

  const seenUsers = {};
  existingUsers.forEach(function(u) {
    const em = String(u.Email || '').trim().toLowerCase();
    if (em) seenUsers[em] = true;
  });

  const newAbstractRows = [];
  const newUserRows = [];
  const duplicateItems = [];
  let skippedInvalidCount = 0;

  rows.forEach(function(item) {
    const corrEmail = String(item.correspondingEmail || '').trim().toLowerCase();
    const corrName = String(item.correspondingName || '').trim();
    const title = String(item.chapterTitle || '').trim();
    const absText = String(item.abstractText || '').trim();
    if (!corrEmail || corrEmail.indexOf('@') === -1 || !title || !absText) {
      skippedInvalidCount++;
      return;
    }

    const reqSubId = String(item.submissionId || '').trim().toUpperCase();
    const etKey = corrEmail + '||' + normalizeTitleKey_(title);

    if ((reqSubId && seenSubIds[reqSubId]) || seenEmailTitles[etKey]) {
      if (duplicateItems.length < 50) {
        duplicateItems.push(reqSubId || title.slice(0, 48));
      }
      return;
    }

    let subId = reqSubId;
    if (!subId) {
      subId = nextSubmissionId_(existingAbstracts, bookCode, existingManuscripts);
    }

    const nowTs = nowIso_();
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
      SubmittedAt: nowTs,
      UpdatedAt: nowTs
    };

    seenSubIds[subId] = true;
    seenEmailTitles[etKey] = true;
    existingAbstracts.push(newRow);
    newAbstractRows.push(newRow);

    if (!seenUsers[corrEmail]) {
      seenUsers[corrEmail] = true;
      newUserRows.push({
        UserID: 'USR-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
        Email: corrEmail,
        FullName: corrName || corrEmail,
        Affiliation: newRow.Affiliation,
        RolesJSON: JSON.stringify(['AUTHOR']),
        PasswordHash: '',
        PasswordSalt: '',
        SessionTokenHash: '',
        SessionExpiresAt: '',
        OTPCodeHash: '',
        OTPExpiresAt: '',
        FailedAttempts: 0,
        LockedUntil: '',
        CreatedAt: nowTs,
        LastLoginAt: ''
      });
    }
  });

  if (newAbstractRows.length > 0) appendRowsBulk_(ss, 'Abstracts', newAbstractRows);
  if (newUserRows.length > 0) appendRowsBulk_(ss, 'Users', newUserRows);

  appendAudit_(
    ss,
    actor.emailNorm,
    'EXCEL_IMPORT_ABSTRACTS',
    bookCode,
    bookCode,
    'Imported ' + newAbstractRows.length + ', skipped duplicates: ' + duplicateItems.length + ', invalid: ' + skippedInvalidCount
  );

  return {
    ok: true,
    importedCount: newAbstractRows.length,
    duplicateCount: duplicateItems.length,
    duplicateItems: duplicateItems,
    skippedCount: skippedInvalidCount
  };
}

/**
 * Safe Duplicate Analyzer — identifies duplicate abstracts while protecting any row
 * that has a decision, comment, co-editor review, or linked Manuscript record.
 */
function analyzeDuplicateAbstracts_(ss, optBookCode) {
  const filterBook = String(optBookCode || '').trim().toUpperCase();
  const abstracts = readTable_(ss, 'Abstracts');
  const manuscripts = readTable_(ss, 'Manuscripts');

  const linkedAbstractIds = {};
  manuscripts.forEach(function(m) {
    if (m.AbstractID) linkedAbstractIds[String(m.AbstractID)] = m.ManuscriptID;
  });

  const groupsMap = {};
  abstracts.forEach(function(a) {
    const bCode = String(a.BookCode || '').trim().toUpperCase();
    if (filterBook && bCode !== filterBook) return;
    const subKey = String(a.SubmissionID || '').trim().toUpperCase();
    const etKey = String(a.CorrespondingEmail || '').trim().toLowerCase() + '||' + normalizeTitleKey_(a.ChapterTitle);
    const groupKey = subKey ? (bCode + '::SUB::' + subKey) : (bCode + '::ET::' + etKey);
    if (!groupsMap[groupKey]) groupsMap[groupKey] = [];
    groupsMap[groupKey].push(a);
  });

  const scoreRow = function(a) {
    let score = 0;
    const isLinked = Boolean(linkedAbstractIds[a.AbstractID]);
    const hasDecision = Boolean(a.LeadDecision && String(a.LeadDecision).toUpperCase() !== 'PENDING');
    const hasComment = Boolean(String(a.LeadComment || '').trim());
    const coRevs = safeJsonParse_(a.CoEditorReviewsJSON, []);
    const hasCoReviews = Array.isArray(coRevs) && coRevs.length > 0;
    const nonInitialStatus = Boolean(a.Status && String(a.Status).toUpperCase() !== 'ABSTRACT_SUBMITTED');

    if (isLinked) score += 1000;
    if (hasDecision) score += 100;
    if (hasComment) score += 50;
    if (hasCoReviews) score += 40;
    if (nonInitialStatus) score += 20;

    return {
      score: score,
      isLinked: isLinked,
      linkedManuscriptId: linkedAbstractIds[a.AbstractID] || '',
      hasDecision: hasDecision,
      hasComment: hasComment,
      hasCoReviews: hasCoReviews,
      nonInitialStatus: nonInitialStatus,
      isUntouched: !isLinked && !hasDecision && !hasComment && !hasCoReviews && !nonInitialStatus
    };
  };

  const groups = [];
  const safeRowIndices = [];
  const safeAbstractIds = [];
  let totalDuplicateRows = 0;
  let safeToDeleteCount = 0;
  let manualReviewCount = 0;

  Object.keys(groupsMap).forEach(function(k) {
    const list = groupsMap[k];
    if (list.length <= 1) return;

    const scored = list.map(function(a) {
      return { row: a, meta: scoreRow(a) };
    });

    scored.sort(function(x, y) {
      if (y.meta.score !== x.meta.score) return y.meta.score - x.meta.score;
      const t1 = new Date(x.row.SubmittedAt || 0).getTime() || 0;
      const t2 = new Date(y.row.SubmittedAt || 0).getTime() || 0;
      if (t1 !== t2) return t1 - t2;
      return x.row._rowIndex - y.row._rowIndex;
    });

    const keeper = scored[0];
    const duplicates = scored.slice(1).map(function(d) {
      totalDuplicateRows++;
      if (d.meta.isUntouched) {
        safeToDeleteCount++;
        safeRowIndices.push(d.row._rowIndex);
        safeAbstractIds.push(d.row.AbstractID);
      } else {
        manualReviewCount++;
      }
      return {
        abstractId: d.row.AbstractID,
        submissionId: d.row.SubmissionID,
        rowIndex: d.row._rowIndex,
        status: d.row.Status,
        leadDecision: d.row.LeadDecision || 'PENDING',
        submittedAt: d.row.SubmittedAt,
        safeToDelete: d.meta.isUntouched,
        linkedManuscriptId: d.meta.linkedManuscriptId
      };
    });

    groups.push({
      bookCode: keeper.row.BookCode,
      submissionId: keeper.row.SubmissionID,
      chapterTitle: keeper.row.ChapterTitle,
      correspondingName: keeper.row.CorrespondingName,
      keep: {
        abstractId: keeper.row.AbstractID,
        rowIndex: keeper.row._rowIndex,
        status: keeper.row.Status,
        leadDecision: keeper.row.LeadDecision || 'PENDING',
        linkedManuscriptId: keeper.meta.linkedManuscriptId,
        submittedAt: keeper.row.SubmittedAt
      },
      duplicates: duplicates
    });
  });

  return {
    groups: groups,
    totalDuplicateRows: totalDuplicateRows,
    safeToDeleteCount: safeToDeleteCount,
    manualReviewCount: manualReviewCount,
    safeRowIndices: safeRowIndices,
    safeAbstractIds: safeAbstractIds
  };
}

function executeDuplicateCleanup_(ss, actorEmail, optBookCode) {
  const report = analyzeDuplicateAbstracts_(ss, optBookCode);
  if (report.safeRowIndices.length === 0) {
    return {
      deletedCount: 0,
      skippedManualCount: report.manualReviewCount,
      deletedIds: []
    };
  }
  const sheet = ss.getSheetByName('Abstracts');
  // Delete strictly bottom-to-top so row indices never shift
  const sortedDesc = report.safeRowIndices.slice().sort(function(a, b) { return b - a; });
  sortedDesc.forEach(function(rowIdx) {
    sheet.deleteRow(rowIdx);
  });
  delete _REQ_TABLE_CACHE['Abstracts'];

  appendAudit_(
    ss,
    actorEmail,
    'CLEANUP_DUPLICATE_ABSTRACTS',
    optBookCode || 'ALL',
    optBookCode || 'SYSTEM',
    'Removed ' + sortedDesc.length + ' untouched duplicate abstract row(s); skipped manual review: ' + report.manualReviewCount
  );

  return {
    deletedCount: sortedDesc.length,
    skippedManualCount: report.manualReviewCount,
    deletedIds: report.safeAbstractIds
  };
}

function handlePreviewDuplicateAbstracts_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  const isAdmin = actor.roles.indexOf('ADMIN') !== -1;
  if (!isAdmin) {
    if (!bookCode) throw new Error('Specify a volume or sign in as Admin to scan all volumes.');
    const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
    if (!book || getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
      throw new Error('Only a Lead Editor or Admin can scan duplicates for ' + bookCode + '.');
    }
  }
  const report = analyzeDuplicateAbstracts_(ss, bookCode);
  return {
    ok: true,
    groups: report.groups,
    totalDuplicateRows: report.totalDuplicateRows,
    safeToDeleteCount: report.safeToDeleteCount,
    manualReviewCount: report.manualReviewCount
  };
}

function handleCleanupDuplicateAbstracts_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  const isAdmin = actor.roles.indexOf('ADMIN') !== -1;
  if (!isAdmin) {
    if (!bookCode) throw new Error('Specify a volume or sign in as Admin to clean all volumes.');
    const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
    if (!book || getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
      throw new Error('Only a Lead Editor or Admin can clean duplicates for ' + bookCode + '.');
    }
  }
  const res = executeDuplicateCleanup_(ss, actor.emailNorm, bookCode);
  return Object.assign({ ok: true }, res);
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
    const decls = safeJsonParse_(a.DeclarationsJSON, {});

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
        lastEmailSentAt: decls.lastEmailSentAt || '',
        submittedAt: a.SubmittedAt,
        updatedAt: a.UpdatedAt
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
        lastEmailSentAt: '',
        submittedAt: a.SubmittedAt,
        updatedAt: a.UpdatedAt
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

  let authorActionUrl = getFrontendUrl_();
  const manuscripts = readTable_(ss, 'Manuscripts');
  const existingMs = manuscripts.find(function(m) {
    return m.AbstractID === abs.AbstractID || (String(m.BookCode).toUpperCase() === String(abs.BookCode).toUpperCase() && m.SubmissionID === abs.SubmissionID);
  });

  if (decision !== 'REJECTED') {
    // Provision or reactivate AWAITING_MANUSCRIPT slot and issue one-click author token
    if (!existingMs) {
      const newMsRow = {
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
        AssignedReviewersJSON: JSON.stringify({ sharedFilesByReviewId: {} }),
        Status: 'AWAITING_MANUSCRIPT',
        DecisionHistoryJSON: JSON.stringify([]),
        DeadlineDate: toSheetDateText_(book.ManuscriptDeadline),
        SubmittedAt: '',
        UpdatedAt: nowIso_()
      };
      const rawAuthorToken = issueAuthorUploadToken_(newMsRow);
      appendRowObject_(ss, 'Manuscripts', newMsRow);
      authorActionUrl = buildAuthorOneClickUrl_(rawAuthorToken);
    } else {
      // Fix v2.4.4 desync: if re-inviting a previously withdrawn/rejected slot, restore active status
      if (existingMs.Status === 'INVITATION_WITHDRAWN' || existingMs.Status === 'ABSTRACT_REJECTED') {
        const existingFiles = getNormalizedFiles_(existingMs);
        existingMs.Status = existingFiles.length > 0 ? 'MANUSCRIPT_SUBMITTED' : 'AWAITING_MANUSCRIPT';
      }
      const rawAuthorToken = issueAuthorUploadToken_(existingMs);
      if (!existingMs.DeadlineDate && book.ManuscriptDeadline) {
        existingMs.DeadlineDate = toSheetDateText_(book.ManuscriptDeadline);
      }
      existingMs.UpdatedAt = nowIso_();
      updateRowObject_(ss, 'Manuscripts', existingMs._rowIndex, existingMs);
      authorActionUrl = buildAuthorOneClickUrl_(rawAuthorToken);
    }
  } else if (existingMs && existingMs.Status !== 'ACCEPTED' && existingMs.Status !== 'INVITATION_WITHDRAWN') {
    // Fix v2.4.4 desync: changing INVITED -> REJECTED revokes active upload token so rejected author cannot upload
    let parsed = safeJsonParse_(existingMs.AssignedReviewersJSON, {});
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) parsed = { sharedFilesByReviewId: {} };
    delete parsed.authorRawToken;
    delete parsed.authorTokenHash;
    delete parsed.authorTokenExpiresAt;
    existingMs.AssignedReviewersJSON = JSON.stringify(parsed);
    existingMs.Status = 'INVITATION_WITHDRAWN';
    existingMs.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Manuscripts', existingMs._rowIndex, existingMs);
  }

  const ccStr = buildCcRecipients_({
    primaryTo: abs.CorrespondingEmail,
    ccRaw: payload.ccEmails,
    ccCoAuthors: Boolean(payload.ccCoAuthors),
    coAuthorsRaw: abs.CoAuthorsJSON,
    ccBookTeam: Boolean(payload.ccBookTeam),
    bookRow: book
  });

  let mailRes = { sent: false, warning: '', cc: ccStr };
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
      DEADLINE: formatCleanDate_(book.ManuscriptDeadline) || 'See portal for schedule',
      ACTION_URL: authorActionUrl,
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });

    if (mailRes.sent) {
      const decls = safeJsonParse_(abs.DeclarationsJSON, {});
      decls.lastEmailSentAt = nowIso_();
      decls.lastEmailDecision = decision;
      abs.DeclarationsJSON = JSON.stringify(decls);
    }
  }

  updateRowObject_(ss, 'Abstracts', abs._rowIndex, abs);

  appendAudit_(ss, actor.emailNorm, 'LEAD_ABSTRACT_DECISION', abs.SubmissionID, abs.BookCode, decision + (sendEmailNow ? '' : ' [No Email]') + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
  return {
    ok: true,
    status: abs.Status,
    authorUploadUrl: authorActionUrl,
    ccSent: ccStr,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}

function handleDirectInviteChapter_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const bookCode = String(payload.bookCode || '').trim().toUpperCase();
  const corrEmail = String(payload.correspondingEmail || '').trim().toLowerCase();
  const corrName = String(payload.correspondingName || '').trim();
  const affiliation = String(payload.affiliation || '').trim();
  const coAuthors = String(payload.coAuthors || '').trim();
  const chapterTitle = String(payload.chapterTitle || '').trim();
  const abstractSummary = String(payload.abstractText || '').trim() || '[Direct Commissioned / Invited Chapter — No Separate Abstract Screening Required]';
  const keywords = String(payload.keywords || '').trim();
  const framingNotes = String(payload.editorComments || '').trim();
  const customDeadline = String(payload.deadlineDate || '').trim();
  const sendEmailNow = payload.sendEmail !== false;

  if (!bookCode || !corrEmail || corrEmail.indexOf('@') === -1 || !corrName || !chapterTitle) {
    throw new Error('Volume, Corresponding Author Name, Valid Email, and Chapter Title are required.');
  }

  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === bookCode; });
  if (!book) throw new Error('Edited volume ' + bookCode + ' was not found.');

  if (getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
    throw new Error('Only a Lead Editor or Admin of ' + bookCode + ' can issue direct chapter invitations.');
  }

  const abstracts = readTable_(ss, 'Abstracts');
  const manuscripts = readTable_(ss, 'Manuscripts');

  let subId = String(payload.customSubmissionId || '').trim().replace(/[^A-Za-z0-9\-_]/g, '');
  if (subId) {
    const dupAbs = abstracts.some(function(a) {
      return String(a.BookCode).toUpperCase() === bookCode && String(a.SubmissionID).toUpperCase() === subId.toUpperCase();
    });
    const dupMs = manuscripts.some(function(m) {
      return String(m.BookCode).toUpperCase() === bookCode && String(m.SubmissionID).toUpperCase() === subId.toUpperCase();
    });
    if (dupAbs || dupMs) {
      throw new Error('Chapter ID "' + subId + '" already exists in ' + bookCode + '. Leave blank for auto-numbering or choose a unique ID.');
    }
  } else {
    subId = nextSubmissionId_(abstracts, bookCode, manuscripts);
  }

  const absId = 'ABS-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  const msId = 'MS-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  const effectiveDeadline = formatCleanDate_(customDeadline || book.ManuscriptDeadline);

  const absRow = {
    AbstractID: absId,
    SubmissionID: subId,
    BookCode: bookCode,
    CorrespondingEmail: corrEmail,
    CorrespondingName: corrName,
    Affiliation: affiliation,
    CoAuthorsJSON: JSON.stringify(coAuthors),
    ChapterTitle: chapterTitle,
    AbstractText: abstractSummary,
    Keywords: keywords,
    CustomFieldsJSON: JSON.stringify({ invitationType: 'DIRECT_INVITE' }),
    DeclarationsJSON: JSON.stringify({ directInvitation: true, lastEmailSentAt: sendEmailNow ? nowIso_() : '' }),
    CoEditorReviewsJSON: JSON.stringify([]),
    LeadDecision: framingNotes ? 'INVITED_WITH_FRAMING' : 'INVITED',
    LeadComment: framingNotes,
    Status: 'INVITED_FULL_CHAPTER',
    SubmittedAt: nowIso_(),
    UpdatedAt: nowIso_()
  };
  appendRowObject_(ss, 'Abstracts', absRow);
  ensureAuthorAccountExists_(ss, corrEmail, corrName, affiliation);

  const msRow = {
    ManuscriptID: msId,
    SubmissionID: subId,
    BookCode: bookCode,
    AbstractID: absId,
    CorrespondingEmail: corrEmail,
    ChapterTitle: chapterTitle,
    CurrentRound: 1,
    CurrentVersionLabel: 'Awaiting Upload',
    CurrentFileId: '',
    FileHistoryJSON: JSON.stringify([]),
    DeclarationsJSON: JSON.stringify({ directInvitation: true }),
    AssignedReviewersJSON: JSON.stringify({ sharedFilesByReviewId: {} }),
    Status: 'AWAITING_MANUSCRIPT',
    DecisionHistoryJSON: JSON.stringify([]),
    DeadlineDate: toSheetDateText_(effectiveDeadline),
    SubmittedAt: '',
    UpdatedAt: nowIso_()
  };
  const rawAuthorToken = issueAuthorUploadToken_(msRow);
  appendRowObject_(ss, 'Manuscripts', msRow);

  const authorActionUrl = buildAuthorOneClickUrl_(rawAuthorToken);
  const ccStr = buildCcRecipients_({
    primaryTo: corrEmail,
    ccRaw: payload.ccEmails,
    ccCoAuthors: Boolean(payload.ccCoAuthors),
    coAuthorsRaw: coAuthors,
    ccBookTeam: Boolean(payload.ccBookTeam),
    bookRow: book
  });

  let mailRes = { sent: false, warning: '' };
  if (sendEmailNow) {
    const tplKey = String(payload.templateKey || 'DIRECT_CHAPTER_INVITE').trim().toUpperCase();
    mailRes = sendTemplatedBookEmail_(ss, book, tplKey, corrEmail, {
      AUTHOR_NAME: corrName,
      BOOK_TITLE: book.Title,
      BOOK_CODE: bookCode,
      SUBMISSION_ID: subId,
      CHAPTER_TITLE: chapterTitle,
      EDITOR_COMMENTS: framingNotes || 'We look forward to receiving your full chapter contribution.',
      DEADLINE: effectiveDeadline || 'See invitation schedule',
      ACTION_URL: authorActionUrl,
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });
  }

  appendAudit_(ss, actor.emailNorm, 'DIRECT_INVITE_CHAPTER', subId, bookCode, corrEmail + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
  return {
    ok: true,
    submissionId: subId,
    manuscriptId: msId,
    authorUploadUrl: authorActionUrl,
    ccSent: ccStr,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}

function handleWithdrawChapterInvitation_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const manuscriptId = String(payload.manuscriptId || '').trim();
  const abstractId = String(payload.abstractId || '').trim();
  const reason = String(payload.reason || '').trim();
  const sendEmailNow = payload.sendEmail !== false;

  const manuscripts = readTable_(ss, 'Manuscripts');
  const abstracts = readTable_(ss, 'Abstracts');

  let ms = manuscriptId ? manuscripts.find(function(m) { return m.ManuscriptID === manuscriptId; }) : null;
  let abs = abstractId ? abstracts.find(function(a) { return a.AbstractID === abstractId; }) : null;

  if (ms && !abs && ms.AbstractID) {
    abs = abstracts.find(function(a) { return a.AbstractID === ms.AbstractID; });
  } else if (abs && !ms) {
    ms = manuscripts.find(function(m) {
      return m.AbstractID === abs.AbstractID || (m.BookCode === abs.BookCode && m.SubmissionID === abs.SubmissionID);
    });
  }

  if (!ms && !abs) throw new Error('Target chapter or abstract invitation not found.');

  const bCode = String((ms && ms.BookCode) || (abs && abs.BookCode) || '').toUpperCase();
  const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === bCode; });
  if (!book) throw new Error('Book ' + bCode + ' not found.');

  if (getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
    throw new Error('Only a Lead Editor or Admin of ' + bCode + ' can withdraw a chapter invitation.');
  }

  const conflictTarget = abs || ms;
  if (hasAuthorConflict_(conflictTarget, actor.emailNorm)) {
    throw new Error('CONFLICT OF INTEREST LOCK: Conflicted editors cannot withdraw invitations on their own submission.');
  }

  const subId = (ms && ms.SubmissionID) || (abs && abs.SubmissionID) || '';
  const chTitle = (ms && ms.ChapterTitle) || (abs && abs.ChapterTitle) || '';
  const corrEmail = (ms && ms.CorrespondingEmail) || (abs && abs.CorrespondingEmail) || '';
  const corrName = (abs && abs.CorrespondingName) || corrEmail;

  // 1. Revoke Author & pending Reviewer tokens and mark Manuscript INVITATION_WITHDRAWN
  if (ms) {
    let parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) parsed = { sharedFilesByReviewId: {} };
    delete parsed.authorRawToken;
    delete parsed.authorTokenHash;
    delete parsed.authorTokenExpiresAt;
    delete parsed.reviewerRawTokensByReviewId;
    ms.AssignedReviewersJSON = JSON.stringify(parsed);

    const decHistory = safeJsonParse_(ms.DecisionHistoryJSON, []);
    decHistory.push({
      round: Number(ms.CurrentRound || 1),
      decision: 'INVITATION_WITHDRAWN',
      editorComments: reason,
      decidedBy: actor.emailNorm,
      decidedAt: nowIso_()
    });
    ms.DecisionHistoryJSON = JSON.stringify(decHistory);
    ms.Status = 'INVITATION_WITHDRAWN';
    ms.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);

    const reviews = readTable_(ss, 'Reviews');
    reviews.forEach(function(r) {
      if (r.ManuscriptID === ms.ManuscriptID && r.Status !== 'COMPLETED' && r.Status !== 'DECLINED_INVITE' && r.Status !== 'WITHDRAWN') {
        r.Status = 'WITHDRAWN';
        r.OneClickTokenHash = '';
        r.TokenExpiresAt = '';
        r.UpdatedAt = nowIso_();
        updateRowObject_(ss, 'Reviews', r._rowIndex, r);
      }
    });
  }

  // 2. Mark Abstract INVITATION_WITHDRAWN
  if (abs) {
    abs.LeadDecision = 'WITHDRAWN';
    if (reason) abs.LeadComment = reason;
    abs.Status = 'INVITATION_WITHDRAWN';
    abs.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Abstracts', abs._rowIndex, abs);
  }

  const ccStr = buildCcRecipients_({
    primaryTo: corrEmail,
    ccRaw: payload.ccEmails,
    ccCoAuthors: Boolean(payload.ccCoAuthors),
    coAuthorsRaw: abs ? abs.CoAuthorsJSON : '',
    ccBookTeam: Boolean(payload.ccBookTeam),
    bookRow: book
  });

  let mailRes = { sent: false, warning: '' };
  if (sendEmailNow && corrEmail) {
    mailRes = sendTemplatedBookEmail_(ss, book, 'CHAPTER_INVITE_WITHDRAWN', corrEmail, {
      AUTHOR_NAME: corrName,
      BOOK_TITLE: book.Title,
      BOOK_CODE: bCode,
      SUBMISSION_ID: subId,
      CHAPTER_TITLE: chTitle,
      EDITOR_COMMENTS: reason || 'This chapter invitation has been withdrawn by the editorial team.',
      DEADLINE: 'N/A',
      ACTION_URL: getFrontendUrl_(),
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });
  }

  appendAudit_(ss, actor.emailNorm, 'WITHDRAW_CHAPTER_INVITATION', subId, bCode, corrEmail + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
  return {
    ok: true,
    status: 'INVITATION_WITHDRAWN',
    ccSent: ccStr,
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
    const sr = (f.scrubReport && typeof f.scrubReport === 'object') ? f.scrubReport : {};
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
      wordCount: typeof sr.wordCount === 'number' ? sr.wordCount : (typeof f.wordCount === 'number' ? f.wordCount : null),
      scrubReport: sr,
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
      wordCount: null,
      scrubReport: {},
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

function saveReviewerRawToken_(ms, reviewId, rawToken) {
  let parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    parsed = { sharedFilesByReviewId: {} };
  }
  if (!parsed.reviewerRawTokensByReviewId) parsed.reviewerRawTokensByReviewId = {};
  parsed.reviewerRawTokensByReviewId[reviewId] = rawToken;
  ms.AssignedReviewersJSON = JSON.stringify(parsed);
}

function getReviewerRawToken_(ms, reviewId) {
  const parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
  if (parsed && typeof parsed === 'object' && !Array.isArray(parsed) && parsed.reviewerRawTokensByReviewId) {
    return parsed.reviewerRawTokensByReviewId[reviewId] || '';
  }
  return '';
}

function removeReviewerRawToken_(ms, reviewId) {
  const parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
  if (parsed && typeof parsed === 'object' && !Array.isArray(parsed) && parsed.reviewerRawTokensByReviewId) {
    delete parsed.reviewerRawTokensByReviewId[reviewId];
    ms.AssignedReviewersJSON = JSON.stringify(parsed);
  }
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

// ---- One-Click Author Token Helpers ----

function issueAuthorUploadToken_(ms) {
  let parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    parsed = { sharedFilesByReviewId: {} };
  }
  if (!parsed.sharedFilesByReviewId) parsed.sharedFilesByReviewId = {};

  const nowMs = Date.now();
  if (parsed.authorRawToken && parsed.authorTokenHash && parsed.authorTokenExpiresAt &&
      new Date(parsed.authorTokenExpiresAt).getTime() > (nowMs + 7 * 24 * 3600 * 1000)) {
    ms.AssignedReviewersJSON = JSON.stringify(parsed);
    return parsed.authorRawToken;
  }

  const rawToken = randomToken_(40);
  parsed.authorRawToken = rawToken;
  parsed.authorTokenHash = sha256Hex_(rawToken);
  parsed.authorTokenExpiresAt = new Date(nowMs + 180 * 24 * 3600 * 1000).toISOString();
  ms.AssignedReviewersJSON = JSON.stringify(parsed);
  return rawToken;
}

function buildAuthorOneClickUrl_(rawToken) {
  return getFrontendUrl_() + '?authorToken=' + encodeURIComponent(rawToken);
}

function buildReviewerOneClickUrl_(rawToken) {
  return getFrontendUrl_() + '?reviewToken=' + encodeURIComponent(rawToken);
}

function findManuscriptByAuthorToken_(ss, rawToken) {
  const clean = String(rawToken || '').trim();
  if (!clean) throw new Error('Missing author submission token.');
  const tokenHash = sha256Hex_(clean);
  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) {
    const parsed = safeJsonParse_(m.AssignedReviewersJSON, {});
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return false;
    if (parsed.authorTokenHash !== tokenHash) return false;
    if (parsed.authorTokenExpiresAt && new Date(parsed.authorTokenExpiresAt).getTime() < Date.now()) {
      throw new Error('This one-click submission link has expired. Please sign in with your email on the portal or contact the Lead Editor.');
    }
    return true;
  });
  if (!ms) {
    throw new Error('Invalid, expired, or withdrawn one-click submission link. Please contact the Volume Editors if you need assistance.');
  }
  if (ms.Status === 'INVITATION_WITHDRAWN') {
    throw new Error('This chapter invitation has been withdrawn. File uploads are closed.');
  }
  return ms;
}

function handleGetAuthorPortalByToken_(ss, payload) {
  const ms = findManuscriptByAuthorToken_(ss, payload.authorToken);
  const books = readTable_(ss, 'Books');
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
  const abs = readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; });
  const completedReviews = readTable_(ss, 'Reviews').filter(function(r) {
    return r.ManuscriptID === ms.ManuscriptID && r.Status === 'COMPLETED';
  });
  const showReviews = (ms.Status === 'REVISION_REQUESTED' || ms.Status === 'ACCEPTED' || ms.Status === 'REJECTED');
  const reviewFormSchema = book ? safeJsonParse_(book.ReviewFormSchemaJSON, DEFAULT_REVIEW_SCHEMA) : DEFAULT_REVIEW_SCHEMA;

  return {
    ok: true,
    portalUrl: getFrontendUrl_(),
    manuscript: {
      manuscriptId: ms.ManuscriptID,
      submissionId: ms.SubmissionID,
      bookCode: ms.BookCode,
      bookTitle: book ? book.Title : ms.BookCode,
      correspondingEmail: ms.CorrespondingEmail,
      correspondingName: abs ? abs.CorrespondingName : ms.CorrespondingEmail,
      chapterTitle: ms.ChapterTitle,
      leadComment: abs ? (abs.LeadComment || '') : '',
      currentRound: Number(ms.CurrentRound || 1),
      currentVersionLabel: ms.CurrentVersionLabel,
      status: ms.Status,
      deadlineDate: formatCleanDate_(ms.DeadlineDate || (book ? book.ManuscriptDeadline : '')),
      activeFiles: getActiveFiles_(ms),
      declarations: safeJsonParse_(ms.DeclarationsJSON, {}),
      decisionHistory: safeJsonParse_(ms.DecisionHistoryJSON, []),
      reviewFormSchema: reviewFormSchema,
      reviews: showReviews ? completedReviews.map(function(r, idx) {
        return {
          reviewId: r.ReviewID,
          round: r.Round,
          reviewerName: 'Reviewer ' + (idx + 1),
          recommendation: r.Recommendation,
          formResponses: safeJsonParse_(r.FormResponsesJSON, {}),
          commentsToAuthor: r.CommentsToAuthor
        };
      }) : []
    }
  };
}

function handleRegenerateAuthorLink_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const manuscriptId = String(payload.manuscriptId || '').trim();
  const ms = readTable_(ss, 'Manuscripts').find(function(m) { return m.ManuscriptID === manuscriptId; });
  if (!ms) throw new Error('Manuscript not found.');
  if (ms.Status === 'INVITATION_WITHDRAWN') {
    throw new Error('This chapter invitation is currently withdrawn. Re-invite the chapter before issuing a new upload link.');
  }

  const abs = readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
  if (hasAuthorConflict_(abs, actor.emailNorm)) {
    throw new Error('CONFLICT OF INTEREST LOCK: Conflicted editors cannot manage author tokens on their own submission.');
  }

  const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
  const role = getActorBookRole_(book, actor);
  if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR') {
    throw new Error('Only Lead Editors or Co-Editors can view or generate one-click author links.');
  }

  if (payload.forceNew) {
    let parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) parsed = { sharedFilesByReviewId: {} };
    delete parsed.authorRawToken;
    delete parsed.authorTokenHash;
    delete parsed.authorTokenExpiresAt;
    ms.AssignedReviewersJSON = JSON.stringify(parsed);
  }
  const rawToken = issueAuthorUploadToken_(ms);
  ms.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
  return { ok: true, authorUploadUrl: buildAuthorOneClickUrl_(rawToken) };
}

function handleSubmitManuscript_(ss, payload) {
  const declarations = payload.declarations || {};
  let ms = null;
  let actorEmail = '';

  if (payload.authorToken) {
    ms = findManuscriptByAuthorToken_(ss, payload.authorToken);
    actorEmail = String(ms.CorrespondingEmail || '').trim().toLowerCase();
  } else {
    const actor = requireSession_(ss, payload.sessionToken);
    const manuscriptId = String(payload.manuscriptId || '').trim();
    if (!manuscriptId) throw new Error('Manuscript slot is required.');
    const manuscripts = readTable_(ss, 'Manuscripts');
    ms = manuscripts.find(function(m) { return m.ManuscriptID === manuscriptId; });
    if (!ms) throw new Error('Manuscript slot not found.');
    if (String(ms.CorrespondingEmail).trim().toLowerCase() !== actor.emailNorm && actor.roles.indexOf('ADMIN') === -1) {
      throw new Error('Only the corresponding author can upload files to this chapter.');
    }
    actorEmail = actor.emailNorm;
  }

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
  if (ms.Status === 'INVITATION_WITHDRAWN') {
    throw new Error('This chapter invitation has been withdrawn. File uploads are disabled.');
  }
  if (!incoming.length) throw new Error('At least one file is required.');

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

    const sr = item.scrubReport || {};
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
      wordCount: typeof sr.wordCount === 'number' ? sr.wordCount : null,
      scrubReport: sr,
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

  appendAudit_(ss, actorEmail, 'UPLOAD_MANUSCRIPT', ms.SubmissionID, ms.BookCode, uploaded.map(function(u) {
    return u.fileName + (u.wordCount ? ' (' + u.wordCount + ' words)' : '');
  }).join(', '));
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
    const reviewFormSchema = safeJsonParse_(book.ReviewFormSchemaJSON, DEFAULT_REVIEW_SCHEMA);

    if (myBookRole === 'LEAD_EDITOR' || myBookRole === 'CO_EDITOR') {
      out.push({
        manuscriptId: m.ManuscriptID,
        submissionId: m.SubmissionID,
        bookCode: bCode,
        abstractId: m.AbstractID || '',
        correspondingName: (conflict && !isMyOwn) ? '[Author View Only]' : (abs.CorrespondingName || m.CorrespondingEmail),
        correspondingEmail: (conflict && !isMyOwn) ? '[Author View Only]' : m.CorrespondingEmail,
        coAuthors: (conflict && !isMyOwn) ? '' : safeJsonParse_(abs.CoAuthorsJSON, abs.CoAuthorsJSON || ''),
        chapterTitle: m.ChapterTitle,
        currentRound: Number(m.CurrentRound || 1),
        currentVersionLabel: m.CurrentVersionLabel,
        hasFile: visibleFiles.length > 0,
        activeFiles: visibleFiles,
        declarations: safeJsonParse_(m.DeclarationsJSON, {}),
        status: m.Status,
        deadlineDate: formatCleanDate_(m.DeadlineDate),
        submittedAt: m.SubmittedAt || '',
        updatedAt: m.UpdatedAt || '',
        hasConflict: conflict,
        myBookRole: myBookRole,
        reviewFormSchema: reviewFormSchema,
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
            hasStoredLink: Boolean(getReviewerRawToken_(m, r.ReviewID)),
            sharedFileIds: allowed.map(function(f) { return f.fileId; }),
            formResponses: safeJsonParse_(r.FormResponsesJSON, {}),
            commentsToAuthor: r.CommentsToAuthor,
            confidentialComments: r.ConfidentialCommentsToEditor,
            dueDate: formatCleanDate_(r.DueDate),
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
        deadlineDate: formatCleanDate_(m.DeadlineDate),
        submittedAt: m.SubmittedAt || '',
        updatedAt: m.UpdatedAt || '',
        hasConflict: false,
        myBookRole: 'AUTHOR',
        reviewFormSchema: reviewFormSchema,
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

  if (payload.authorToken) {
    const ms = findManuscriptByAuthorToken_(ss, payload.authorToken);
    const allFiles = getNormalizedFiles_(ms);
    if (reqFileId) {
      const hit = allFiles.find(function(f) { return f.fileId === reqFileId; });
      if (!hit) throw new Error('File does not belong to this chapter.');
      targetFileId = hit.fileId;
    } else {
      targetFileId = ms.CurrentFileId || (allFiles.length ? allFiles[0].fileId : '');
    }
  } else if (payload.reviewToken) {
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

    // Strict COI protection on confidential files for conflicted non-corresponding editors
    const abs = readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
    const conflict = hasAuthorConflict_(abs, actor.emailNorm);

    const allFiles = getNormalizedFiles_(ms);
    if (reqFileId) {
      const hit = allFiles.find(function(f) { return f.fileId === reqFileId; });
      if (!hit) throw new Error('File does not belong to this chapter.');
      if (conflict && !isAuthor && hit.confidential) {
        throw new Error('CONFLICT OF INTEREST LOCK: Confidential editorial files are restricted.');
      }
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
  const effectiveDue = formatCleanDate_(dueDate || book.RevisionDeadline || '');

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
    DueDate: toSheetDateText_(effectiveDue),
    SubmittedAt: '',
    UpdatedAt: nowIso_()
  });

  saveSharedForReview_(ms, reviewId, sharedIds);
  saveReviewerRawToken_(ms, reviewId, rawToken);
  if (ms.Status === 'MANUSCRIPT_SUBMITTED' || ms.Status === 'REVISED_SUBMITTED') {
    ms.Status = 'UNDER_REVIEW';
  }
  ms.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);

  const ccStr = buildCcRecipients_({
    primaryTo: reviewerEmail,
    ccRaw: payload.ccEmails,
    ccCoAuthors: false,
    ccBookTeam: Boolean(payload.ccBookTeam),
    bookRow: book
  });

  const oneClickUrl = buildReviewerOneClickUrl_(rawToken);
  const sendEmailNow = payload.sendEmail !== false;
  let mailRes = { sent: false, warning: '' };
  if (sendEmailNow) {
    mailRes = sendTemplatedBookEmail_(ss, book, 'REVIEWER_INVITE', reviewerEmail, {
      AUTHOR_NAME: reviewerName,
      BOOK_TITLE: book.Title,
      BOOK_CODE: ms.BookCode,
      SUBMISSION_ID: ms.SubmissionID,
      CHAPTER_TITLE: ms.ChapterTitle,
      EDITOR_COMMENTS: String(payload.personalNote || ''),
      DEADLINE: effectiveDue || 'within 3 weeks',
      ACTION_URL: oneClickUrl,
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });
  }

  appendAudit_(ss, actor.emailNorm, 'INVITE_REVIEWER', ms.SubmissionID, ms.BookCode, reviewerEmail + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
  return {
    ok: true,
    reviewId: reviewId,
    sharedFileIds: sharedIds,
    oneClickUrl: oneClickUrl,
    ccSent: ccStr,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}

function handleRegenerateReviewerLink_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const reviewId = String(payload.reviewId || '').trim();
  const forceNew = Boolean(payload.forceNew);

  if (!reviewId) throw new Error('ReviewID is required.');
  const rev = readTable_(ss, 'Reviews').find(function(r) { return r.ReviewID === reviewId; });
  if (!rev) throw new Error('Reviewer assignment not found.');
  if (rev.Status === 'WITHDRAWN' || rev.Status === 'DECLINED_INVITE') {
    throw new Error('Cannot retrieve or rotate a link for a withdrawn/declined reviewer invitation.');
  }

  const ms = readTable_(ss, 'Manuscripts').find(function(m) { return m.ManuscriptID === rev.ManuscriptID; });
  if (!ms) throw new Error('Manuscript not found.');
  const abs = readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
  if (hasAuthorConflict_(abs, actor.emailNorm)) throw new Error('CONFLICT OF INTEREST LOCK.');

  const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(rev.BookCode).toUpperCase(); });
  const role = getActorBookRole_(book, actor);
  if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR') throw new Error('Access denied.');

  let rawToken = !forceNew ? getReviewerRawToken_(ms, reviewId) : '';
  const isExpiredSoon = !rev.TokenExpiresAt || new Date(rev.TokenExpiresAt).getTime() < (Date.now() + 7 * 24 * 3600 * 1000);
  let rotated = false;

  if (!rawToken || isExpiredSoon || forceNew) {
    rawToken = randomToken_(40);
    rev.OneClickTokenHash = sha256Hex_(rawToken);
    rev.TokenExpiresAt = new Date(Date.now() + 60 * 24 * 3600 * 1000).toISOString();
    rev.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Reviews', rev._rowIndex, rev);

    saveReviewerRawToken_(ms, reviewId, rawToken);
    ms.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
    rotated = true;
  }

  return {
    ok: true,
    oneClickUrl: buildReviewerOneClickUrl_(rawToken),
    rotated: rotated
  };
}

function handleWithdrawReviewerInvite_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const reviewId = String(payload.reviewId || '').trim();
  const reason = String(payload.reason || '').trim();
  const sendEmailNow = Boolean(payload.sendEmail);

  if (!reviewId) throw new Error('ReviewID is required.');

  const reviews = readTable_(ss, 'Reviews');
  const rev = reviews.find(function(r) { return r.ReviewID === reviewId; });
  if (!rev) throw new Error('Reviewer assignment not found.');
  if (rev.Status === 'COMPLETED') {
    throw new Error('This peer review is already COMPLETED and cannot be withdrawn.');
  }
  if (rev.Status === 'WITHDRAWN') {
    throw new Error('This reviewer invitation has already been withdrawn.');
  }

  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) { return m.ManuscriptID === rev.ManuscriptID; });
  const abs = ms ? (readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms) : null;
  if (abs && hasAuthorConflict_(abs, actor.emailNorm)) {
    throw new Error('CONFLICT OF INTEREST LOCK: Conflicted editors cannot modify reviewers on their own chapter.');
  }

  const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(rev.BookCode).toUpperCase(); });
  if (!book) throw new Error('Book not found.');
  const role = getActorBookRole_(book, actor);
  if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR') {
    throw new Error('Only Lead Editors or Co-Editors can withdraw reviewer invitations.');
  }

  rev.Status = 'WITHDRAWN';
  rev.OneClickTokenHash = '';
  rev.TokenExpiresAt = '';
  rev.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Reviews', rev._rowIndex, rev);

  if (ms) {
    let parsed = safeJsonParse_(ms.AssignedReviewersJSON, {});
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      if (parsed.sharedFilesByReviewId) delete parsed.sharedFilesByReviewId[reviewId];
      if (parsed.reviewerRawTokensByReviewId) delete parsed.reviewerRawTokensByReviewId[reviewId];
      ms.AssignedReviewersJSON = JSON.stringify(parsed);
    }
    const activeRoundRevs = reviews.filter(function(r) {
      return r.ManuscriptID === ms.ManuscriptID &&
             Number(r.Round) === Number(ms.CurrentRound) &&
             r.ReviewID !== reviewId &&
             r.Status !== 'DECLINED_INVITE' &&
             r.Status !== 'WITHDRAWN';
    });
    if (activeRoundRevs.length > 0 && activeRoundRevs.every(function(r) { return r.Status === 'COMPLETED'; })) {
      ms.Status = 'REVIEWS_COMPLETED';
    } else if (activeRoundRevs.length === 0 && ms.Status === 'UNDER_REVIEW') {
      ms.Status = Number(ms.CurrentRound || 1) > 1 ? 'REVISED_SUBMITTED' : 'MANUSCRIPT_SUBMITTED';
    }
    ms.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
  }

  const ccStr = buildCcRecipients_({
    primaryTo: rev.ReviewerEmail,
    ccRaw: payload.ccEmails,
    ccCoAuthors: false,
    ccBookTeam: Boolean(payload.ccBookTeam),
    bookRow: book
  });

  let mailRes = { sent: false, warning: '' };
  if (sendEmailNow && rev.ReviewerEmail) {
    mailRes = sendTemplatedBookEmail_(ss, book, 'REVIEWER_INVITE_WITHDRAWN', rev.ReviewerEmail, {
      AUTHOR_NAME: rev.ReviewerName || rev.ReviewerEmail,
      BOOK_TITLE: book.Title,
      BOOK_CODE: rev.BookCode,
      SUBMISSION_ID: rev.SubmissionID,
      CHAPTER_TITLE: ms ? ms.ChapterTitle : rev.SubmissionID,
      EDITOR_COMMENTS: reason || 'We have reached the required number of completed reviews for this round, so you no longer need to complete this review.',
      DEADLINE: 'N/A',
      ACTION_URL: getFrontendUrl_(),
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });
  }

  appendAudit_(ss, actor.emailNorm, 'WITHDRAW_REVIEWER_INVITE', rev.SubmissionID, rev.BookCode, rev.ReviewerEmail + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
  return {
    ok: true,
    reviewId: reviewId,
    status: 'WITHDRAWN',
    msStatus: ms ? ms.Status : '',
    ccSent: ccStr,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}

function handleSendReminderEmail_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const targetType = String(payload.targetType || '').trim().toUpperCase(); // AUTHOR | REVIEWER
  const customMessage = String(payload.customMessage || '').trim();

  if (targetType === 'AUTHOR') {
    const msId = String(payload.manuscriptId || '').trim();
    const ms = readTable_(ss, 'Manuscripts').find(function(m) { return m.ManuscriptID === msId; });
    if (!ms) throw new Error('Manuscript not found.');
    if (ms.Status === 'INVITATION_WITHDRAWN') throw new Error('Cannot remind a withdrawn chapter invitation.');
    const abs = readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
    if (hasAuthorConflict_(abs, actor.emailNorm)) throw new Error('CONFLICT OF INTEREST LOCK.');
    const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(ms.BookCode).toUpperCase(); });
    const role = getActorBookRole_(book, actor);
    if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR') throw new Error('Only Lead Editors or Co-Editors can send reminders.');

    const rawToken = issueAuthorUploadToken_(ms);
    ms.UpdatedAt = nowIso_();
    updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
    const actionUrl = buildAuthorOneClickUrl_(rawToken);

    const ccStr = buildCcRecipients_({
      primaryTo: ms.CorrespondingEmail,
      ccRaw: payload.ccEmails,
      ccCoAuthors: Boolean(payload.ccCoAuthors),
      coAuthorsRaw: abs ? abs.CoAuthorsJSON : '',
      ccBookTeam: Boolean(payload.ccBookTeam),
      bookRow: book
    });

    const mailRes = sendTemplatedBookEmail_(ss, book, 'AUTHOR_REMINDER', ms.CorrespondingEmail, {
      AUTHOR_NAME: abs.CorrespondingName || ms.CorrespondingEmail,
      BOOK_TITLE: book.Title,
      BOOK_CODE: ms.BookCode,
      SUBMISSION_ID: ms.SubmissionID,
      CHAPTER_TITLE: ms.ChapterTitle,
      EDITOR_COMMENTS: customMessage || 'This is a friendly reminder regarding your upcoming chapter submission.',
      DEADLINE: formatCleanDate_(ms.DeadlineDate || book.ManuscriptDeadline) || 'See schedule',
      ACTION_URL: actionUrl,
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });

    appendAudit_(ss, actor.emailNorm, 'SEND_AUTHOR_REMINDER', ms.SubmissionID, ms.BookCode, ms.CorrespondingEmail + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
    return { ok: true, emailSent: mailRes.sent, emailWarning: mailRes.warning || '', ccSent: ccStr };
  }

  if (targetType === 'REVIEWER') {
    const revId = String(payload.reviewId || '').trim();
    const rev = readTable_(ss, 'Reviews').find(function(r) { return r.ReviewID === revId; });
    if (!rev) throw new Error('Reviewer assignment not found.');
    if (rev.Status === 'COMPLETED' || rev.Status === 'WITHDRAWN' || rev.Status === 'DECLINED_INVITE') {
      throw new Error('Reminders can only be sent to pending or accepted reviewers.');
    }
    const ms = readTable_(ss, 'Manuscripts').find(function(m) { return m.ManuscriptID === rev.ManuscriptID; });
    if (!ms) throw new Error('Manuscript not found.');
    const abs = readTable_(ss, 'Abstracts').find(function(a) { return a.AbstractID === ms.AbstractID; }) || ms;
    if (hasAuthorConflict_(abs, actor.emailNorm)) throw new Error('CONFLICT OF INTEREST LOCK.');
    const book = readTable_(ss, 'Books').find(function(b) { return String(b.BookCode).toUpperCase() === String(rev.BookCode).toUpperCase(); });
    const role = getActorBookRole_(book, actor);
    if (role !== 'LEAD_EDITOR' && role !== 'CO_EDITOR') throw new Error('Only Lead Editors or Co-Editors can send reminders.');

    // Reuse stored token or transparently issue a fresh 60-day token if none stored
    let rawToken = getReviewerRawToken_(ms, revId);
    const isExpiredSoon = !rev.TokenExpiresAt || new Date(rev.TokenExpiresAt).getTime() < (Date.now() + 7 * 24 * 3600 * 1000);
    if (!rawToken || isExpiredSoon) {
      rawToken = randomToken_(40);
      rev.OneClickTokenHash = sha256Hex_(rawToken);
      rev.TokenExpiresAt = new Date(Date.now() + 60 * 24 * 3600 * 1000).toISOString();
      rev.UpdatedAt = nowIso_();
      updateRowObject_(ss, 'Reviews', rev._rowIndex, rev);
      saveReviewerRawToken_(ms, revId, rawToken);
      ms.UpdatedAt = nowIso_();
      updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
    }

    const ccStr = buildCcRecipients_({
      primaryTo: rev.ReviewerEmail,
      ccRaw: payload.ccEmails,
      ccCoAuthors: false,
      ccBookTeam: Boolean(payload.ccBookTeam),
      bookRow: book
    });

    const mailRes = sendTemplatedBookEmail_(ss, book, 'REVIEWER_REMINDER', rev.ReviewerEmail, {
      AUTHOR_NAME: rev.ReviewerName || rev.ReviewerEmail,
      BOOK_TITLE: book.Title,
      BOOK_CODE: rev.BookCode,
      SUBMISSION_ID: rev.SubmissionID,
      CHAPTER_TITLE: ms.ChapterTitle,
      EDITOR_COMMENTS: customMessage || 'We hope you are well. This is a gentle reminder regarding your double-blind peer review.',
      DEADLINE: formatCleanDate_(rev.DueDate) || 'at your earliest convenience',
      ACTION_URL: buildReviewerOneClickUrl_(rawToken),
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });

    appendAudit_(ss, actor.emailNorm, 'SEND_REVIEWER_REMINDER', rev.SubmissionID, rev.BookCode, rev.ReviewerEmail + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
    return { ok: true, emailSent: mailRes.sent, emailWarning: mailRes.warning || '', ccSent: ccStr };
  }

  throw new Error('targetType must be AUTHOR or REVIEWER.');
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
      dueDate: formatCleanDate_(rev.DueDate),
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
  const response = String(payload.response || '').toUpperCase();
  if (['ACCEPTED_INVITE', 'DECLINED_INVITE'].indexOf(response) === -1) {
    throw new Error('Invalid response.');
  }
  if (!rawToken) throw new Error('Missing review token.');
  const tokenHash = sha256Hex_(rawToken);
  const reviews = readTable_(ss, 'Reviews');
  const rev = reviews.find(function(r) { return r.OneClickTokenHash && r.OneClickTokenHash === tokenHash; });
  if (!rev || rev.Status === 'WITHDRAWN') throw new Error('This review invitation is no longer active.');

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

  const manuscripts = readTable_(ss, 'Manuscripts');
  const ms = manuscripts.find(function(m) { return m.ManuscriptID === rev.ManuscriptID; });
  if (ms) {
    const roundRevs = reviews.filter(function(r) {
      return r.ManuscriptID === ms.ManuscriptID && Number(r.Round) === Number(ms.CurrentRound) && r.Status !== 'DECLINED_INVITE' && r.Status !== 'WITHDRAWN';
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
  const decision = String(payload.decision || '').toUpperCase();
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
  let authorActionLink = getFrontendUrl_();

  if (decision === 'REVISION_REQUESTED') {
    ms.CurrentRound = Number(ms.CurrentRound || 1) + 1;
    if (nextDeadline) ms.DeadlineDate = toSheetDateText_(nextDeadline);
    const rawAuthorToken = issueAuthorUploadToken_(ms);
    authorActionLink = buildAuthorOneClickUrl_(rawAuthorToken);
  } else {
    // Keep one-click author link active on ACCEPTED/REJECTED so author can read feedback directly
    const rawAuthorToken = issueAuthorUploadToken_(ms);
    authorActionLink = buildAuthorOneClickUrl_(rawAuthorToken);
  }
  ms.UpdatedAt = nowIso_();
  updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);

  const tplKey = decision === 'ACCEPTED'
    ? 'MANUSCRIPT_ACCEPTED'
    : (decision === 'REVISION_REQUESTED' ? 'MANUSCRIPT_REVISION' : 'MANUSCRIPT_REJECTED');

  const ccStr = buildCcRecipients_({
    primaryTo: ms.CorrespondingEmail,
    ccRaw: payload.ccEmails,
    ccCoAuthors: Boolean(payload.ccCoAuthors),
    coAuthorsRaw: abs ? abs.CoAuthorsJSON : '',
    ccBookTeam: Boolean(payload.ccBookTeam),
    bookRow: book
  });

  const sendEmailNow = payload.sendEmail !== false;
  let mailRes = { sent: false, warning: '' };
  if (sendEmailNow) {
    mailRes = sendTemplatedBookEmail_(ss, book, tplKey, ms.CorrespondingEmail, {
      AUTHOR_NAME: abs.CorrespondingName || ms.CorrespondingEmail,
      BOOK_TITLE: book.Title,
      BOOK_CODE: ms.BookCode,
      SUBMISSION_ID: ms.SubmissionID,
      CHAPTER_TITLE: ms.ChapterTitle,
      EDITOR_COMMENTS: editorComments || 'Please open the link below to view anonymized reviewer feedback.',
      DEADLINE: formatCleanDate_(nextDeadline || ms.DeadlineDate || book.RevisionDeadline) || 'TBA',
      ACTION_URL: authorActionLink,
      PORTAL_URL: getFrontendUrl_()
    }, { cc: ccStr });
  }

  appendAudit_(ss, actor.emailNorm, 'MANUSCRIPT_DECISION', ms.SubmissionID, ms.BookCode, decision + (ccStr ? ' (CC: ' + ccStr + ')' : ''));
  return {
    ok: true,
    status: ms.Status,
    currentRound: ms.CurrentRound,
    ccSent: ccStr,
    emailSent: mailRes.sent,
    emailWarning: mailRes.warning || ''
  };
}


/**
 * ============================================================================
 * MAILER — PER-BOOK SENDER NAMES, TEMPLATES, TEST SEND & QUOTA GUARD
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
    body: 'Dear {{AUTHOR_NAME}},\n\nWe are pleased to invite a full chapter manuscript based on your abstract "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for "{{BOOK_TITLE}}".\n\nEditorial Notes & Guidance:\n{{EDITOR_COMMENTS}}\n\nFull Chapter Deadline: {{DEADLINE}}\n\nOne-Click Submission Portal Link (upload directly without signing in; you may also sign in later with your email to check status):\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'ABSTRACT_INVITE_FRAMING',
    subject: '[{{BOOK_CODE}}] Full Chapter Invitation with Framing Guidance ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe are pleased to invite a full chapter submission for "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) in "{{BOOK_TITLE}}", subject to addressing the editorial framing suggestions below as you prepare your full manuscript:\n\nRequired Framing & Scope Adjustments:\n{{EDITOR_COMMENTS}}\n\nFull Chapter Deadline: {{DEADLINE}}\nOne-Click Submission Portal Link (upload directly without signing in; you may also sign in later to check status):\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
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
    body: 'Dear {{AUTHOR_NAME}},\n\nPeer review for "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) in "{{BOOK_TITLE}}" is complete, and we invite you to submit a revised manuscript.\n\nLead Editor Synthesis & Revision Guidance:\n{{EDITOR_COMMENTS}}\n\nRevised Manuscript Deadline: {{DEADLINE}}\nOne-Click Revision & Feedback Link (read anonymized reviewer reports and upload your revised package directly—no sign-in required):\n{{ACTION_URL}}\n\nBest regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'MANUSCRIPT_ACCEPTED',
    subject: '[{{BOOK_CODE}}] Chapter Accepted ({{SUBMISSION_ID}}): {{CHAPTER_TITLE}}',
    body: 'Dear {{AUTHOR_NAME}},\n\nCongratulations! We are delighted to accept "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for publication in "{{BOOK_TITLE}}".\n\nEditorial Notes & Production Next Steps:\n{{EDITOR_COMMENTS}}\n\nDirect Chapter & Feedback Link:\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'MANUSCRIPT_REJECTED',
    subject: '[{{BOOK_CODE}}] Editorial Decision on Manuscript ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nThank you for submitting "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) to "{{BOOK_TITLE}}". Following double-blind peer review, we regret that we cannot accept the chapter for publication in this volume.\n\nEditorial Summary:\n{{EDITOR_COMMENTS}}\n\nAnonymized review comments are available via your direct link:\n{{ACTION_URL}}\n\nSincerely,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'DIRECT_CHAPTER_INVITE',
    subject: '[{{BOOK_CODE}}] Invitation to Contribute Full Chapter ({{SUBMISSION_ID}}): {{CHAPTER_TITLE}}',
    body: 'Dear {{AUTHOR_NAME}},\n\nOn behalf of the editorial team, we are delighted to invite you to contribute a full chapter titled "{{CHAPTER_TITLE}}" (Reference: {{SUBMISSION_ID}}) to our edited volume "{{BOOK_TITLE}}".\n\nEditorial Notes & Framing Guidance:\n{{EDITOR_COMMENTS}}\n\nFull Chapter Submission Deadline: {{DEADLINE}}\n\nOne-Click Chapter Submission Link (upload your Title Page and anonymized .docx Manuscript directly without signing in):\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'CHAPTER_INVITE_WITHDRAWN',
    subject: '[{{BOOK_CODE}}] Update Regarding Chapter Invitation ({{SUBMISSION_ID}}): {{CHAPTER_TITLE}}',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe are writing to inform you that the chapter invitation and submission slot for "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) in "{{BOOK_TITLE}}" has been closed/withdrawn.\n\nEditorial Note:\n{{EDITOR_COMMENTS}}\n\nThank you for your interest and collegiality, and we hope to collaborate on future scholarly projects.\n\nBest regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'REVIEWER_INVITE_WITHDRAWN',
    subject: '[{{BOOK_CODE}}] Peer Review No Longer Required: {{CHAPTER_TITLE}} ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nThank you very much for your willingness to support "{{BOOK_TITLE}}". We are writing to let you know that your review for "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) is no longer required, and the one-click review link has been closed.\n\nEditorial Note:\n{{EDITOR_COMMENTS}}\n\nWe sincerely appreciate your time and hope to call upon your expertise in the future.\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'AUTHOR_REMINDER',
    subject: '[{{BOOK_CODE}}] Friendly Reminder: Chapter Submission Due {{DEADLINE}} ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe hope you are doing well. This is a friendly reminder regarding your invited chapter "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for "{{BOOK_TITLE}}".\n\n{{EDITOR_COMMENTS}}\n\nSubmission Deadline: {{DEADLINE}}\n\nOne-Click Submission Portal Link (no sign-in required):\n{{ACTION_URL}}\n\nPlease reply to this email if you need any clarification or assistance.\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'REVIEWER_REMINDER',
    subject: '[{{BOOK_CODE}}] Friendly Reminder: Peer Review Due {{DEADLINE}} ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe hope you are doing well. This is a gentle reminder regarding your double-blind peer review of "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for "{{BOOK_TITLE}}".\n\n{{EDITOR_COMMENTS}}\n\nTarget Review Due Date: {{DEADLINE}}\n\nOne-Click Reviewer Workspace (no sign-in required):\n{{ACTION_URL}}\n\nThank you very much for your valuable time and scholarship.\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  },
  {
    key: 'BULK_ANNOUNCEMENT',
    subject: '[{{BOOK_CODE}}] Editorial Update: {{BOOK_TITLE}} ({{SUBMISSION_ID}})',
    body: 'Dear {{AUTHOR_NAME}},\n\nWe hope you are doing well. We are writing with an editorial update regarding "{{CHAPTER_TITLE}}" ({{SUBMISSION_ID}}) for "{{BOOK_TITLE}}".\n\nPlease write your update or instructions here.\n\nEditorial Portal:\n{{PORTAL_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}'
  }
];

function seedDefaultEmailTemplates_(ss) {
  const existing = readTable_(ss, 'EmailTemplates');
  const missing = [];
  DEFAULT_EMAIL_TEMPLATES.forEach(function(tpl) {
    const found = existing.find(function(r) {
      return r.TemplateKey === tpl.key && r.BookCode === 'DEFAULT';
    });
    if (!found) {
      missing.push({
        TemplateKey: tpl.key,
        BookCode: 'DEFAULT',
        SubjectTemplate: tpl.subject,
        BodyTemplate: tpl.body,
        UpdatedAt: nowIso_()
      });
    }
  });
  if (missing.length > 0) {
    appendRowsBulk_(ss, 'EmailTemplates', missing);
  }
}

function getFrontendUrl_() {
  const props = PropertiesService.getScriptProperties();
  const url = String(props.getProperty('FRONTEND_URL') || FIRST_TIME_SETUP.FRONTEND_URL || SYSTEM_CONFIG.DEFAULT_FRONTEND_URL || '').trim();
  if (!url || url.indexOf('yourusername.github.io') !== -1 || url.indexOf('yourname.github') !== -1) {
    throw new Error('FRONTEND_URL is still set to a placeholder. Please sync your live GitHub Pages URL in System & Activity.');
  }
  const clean = url.replace(/\/?$/, '/');
  if (!props.getProperty('FRONTEND_URL')) props.setProperty('FRONTEND_URL', clean);
  return clean;
}

function interpolateTemplate_(str, vars) {
  let out = String(str || '');
  const map = Object.assign({}, vars || {});
  if (map.DEADLINE !== undefined) {
    map.DEADLINE = formatCleanDate_(map.DEADLINE);
  }
  if (map.EDITOR_COMMENTS !== undefined && map.LEAD_COMMENT === undefined) {
    map.LEAD_COMMENT = map.EDITOR_COMMENTS;
  }
  Object.keys(map).forEach(function(k) {
    const rawVal = map[k];
    const val = (Object.prototype.toString.call(rawVal) === '[object Date]')
      ? formatCleanDate_(rawVal)
      : String(rawVal !== undefined && rawVal !== null ? rawVal : '');
    const re = new RegExp('\\{\\{\\s*' + k + '\\s*\\}\\}', 'g');
    out = out.replace(re, val);
  });
  return out;
}

function escapeHtmlForEmail_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function plainTextToHtmlEmail_(plainText) {
  const escaped = escapeHtmlForEmail_(plainText);
  const linked = escaped.replace(/(https?:\/\/[^\s<]+)/g, function(rawUrl) {
    let cleanUrl = rawUrl;
    let trailing = '';
    const m = rawUrl.match(/([.,;:)]+)$/);
    if (m) {
      trailing = m[1];
      cleanUrl = rawUrl.slice(0, rawUrl.length - trailing.length);
    }
    return '<a href="' + cleanUrl + '" target="_blank" rel="noopener" style="color:#1155cc;text-decoration:underline;">' + cleanUrl + '</a>' + trailing;
  });
  const htmlLines = linked.replace(/\r\n/g, '\n').replace(/\n/g, '<br>');
  return '<div style="font-family: Arial, Helvetica, sans-serif; font-size: 14px; line-height: 1.58; color: #222222;">' + htmlLines + '</div>';
}

function sendQuotaSafeEmail_(opts) {
  const primaryTo = String(opts.to || '').trim().toLowerCase();
  const ccCleanList = extractEmailsFromText_(opts.cc || '').filter(function(e) { return e !== primaryTo; });
  const totalRecipients = 1 + ccCleanList.length;

  const remaining = MailApp.getRemainingDailyQuota();
  if (remaining < 1) {
    return {
      sent: false,
      warning: 'Daily Gmail automated quota reached (0 remaining). Your record WAS SAVED safely in Google Sheets; please send this notification manually or wait for daily reset.'
    };
  }

  let effectiveCc = ccCleanList.join(', ');
  let ccTruncatedWarning = '';
  if (remaining < totalRecipients) {
    const allowedCcCount = Math.max(0, remaining - 1);
    const dropped = ccCleanList.slice(allowedCcCount);
    effectiveCc = ccCleanList.slice(0, allowedCcCount).join(', ');
    ccTruncatedWarning = 'Primary email sent, but Gmail daily quota allowed only ' + allowedCcCount + ' CC recipient(s); skipped CC: ' + dropped.join(', ');
  }

  const mailOptions = {
    to: opts.to,
    subject: opts.subject,
    body: opts.body,
    htmlBody: opts.htmlBody || plainTextToHtmlEmail_(opts.body),
    name: opts.senderName || 'LEVMS Editorial Office'
  };
  if (opts.replyTo) mailOptions.replyTo = opts.replyTo;
  if (effectiveCc) mailOptions.cc = effectiveCc;

  MailApp.sendEmail(mailOptions);
  const usedCount = 1 + (effectiveCc ? effectiveCc.split(',').length : 0);
  return {
    sent: true,
    cc: effectiveCc,
    remaining: Math.max(0, remaining - usedCount),
    warning: ccTruncatedWarning
  };
}

function sendTemplatedBookEmail_(ss, book, templateKey, recipientEmail, vars, extraMailOpts) {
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
    const fallback = DEFAULT_EMAIL_TEMPLATES.find(function(d) { return d.key === templateKey; }) || DEFAULT_EMAIL_TEMPLATES[1];
    tpl = { SubjectTemplate: fallback.subject, BodyTemplate: fallback.body };
  }

  const subject = interpolateTemplate_(tpl.SubjectTemplate, vars);
  const body = interpolateTemplate_(tpl.BodyTemplate, vars);
  const extra = extraMailOpts || {};

  return sendQuotaSafeEmail_({
    to: recipientEmail,
    cc: extra.cc || '',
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

function handleSendTestEmailTemplate_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  if (actor.roles.indexOf('ADMIN') === -1 && actor.roles.indexOf('LEAD_EDITOR') === -1) {
    throw new Error('Only Admin or Lead Editors can send test emails.');
  }
  const subjectTpl = String(payload.subjectTemplate || '').trim();
  const bodyTpl = String(payload.bodyTemplate || '').trim();
  if (!subjectTpl || !bodyTpl) throw new Error('Subject and body are required for test email.');

  const books = readTable_(ss, 'Books');
  const reqBookCode = String(payload.bookCode || '').trim().toUpperCase();
  const book = books.find(function(b) { return String(b.BookCode).toUpperCase() === reqBookCode; }) || books[0] || {
    BookCode: 'SAMPLE',
    Title: 'Sample Edited Volume',
    SenderName: 'LEVMS Editorial Team',
    ReplyToEmail: actor.emailNorm,
    ManuscriptDeadline: '28/02/2027'
  };

  const sampleVars = {
    AUTHOR_NAME: actor.FullName || 'Dr. Sample Contributor',
    RECIPIENT_NAME: actor.FullName || 'Dr. Sample Contributor',
    BOOK_TITLE: book.Title,
    BOOK_CODE: book.BookCode,
    SUBMISSION_ID: 'SUB-01',
    CHAPTER_TITLE: 'Sample Chapter Title for Email Formatting Check',
    STATUS: 'Accepted',
    EDITOR_COMMENTS: '1. Clarify the theoretical framing.\n2. Keep the chapter strictly within the 6,000-word limit.',
    DEADLINE: formatCleanDate_(book.ManuscriptDeadline) || '28/02/2027',
    ACTION_URL: getFrontendUrl_() + '?authorToken=SAMPLE_TEST_PREVIEW_TOKEN',
    PORTAL_URL: getFrontendUrl_()
  };

  if (payload.previewVars && typeof payload.previewVars === 'object') {
    ['AUTHOR_NAME', 'RECIPIENT_NAME', 'BOOK_TITLE', 'BOOK_CODE', 'SUBMISSION_ID', 'CHAPTER_TITLE', 'STATUS', 'DEADLINE'].forEach(function(k) {
      if (payload.previewVars[k] !== undefined && payload.previewVars[k] !== null && String(payload.previewVars[k]).trim() !== '') {
        sampleVars[k] = String(payload.previewVars[k]);
      }
    });
    if (sampleVars.AUTHOR_NAME && !payload.previewVars.RECIPIENT_NAME) {
      sampleVars.RECIPIENT_NAME = sampleVars.AUTHOR_NAME;
    }
  }

  const subject = '[TEST PREVIEW] ' + interpolateTemplate_(subjectTpl, sampleVars);
  const body = interpolateTemplate_(bodyTpl, sampleVars);

  const mailRes = sendQuotaSafeEmail_({
    to: actor.emailNorm,
    subject: subject,
    body: body,
    senderName: book.SenderName || (book.Title + ' Editorial Team'),
    replyTo: book.ReplyToEmail || actor.emailNorm
  });

  if (!mailRes.sent) throw new Error(mailRes.warning || 'Could not send test email.');
  appendAudit_(ss, actor.emailNorm, 'SEND_TEST_EMAIL', String(payload.templateKey || 'TEMPLATE'), book.BookCode, subject);
  return { ok: true, message: 'Test email sent to ' + actor.emailNorm + ' (remaining daily quota: ' + mailRes.remaining + ').', remainingEmailQuota: mailRes.remaining };
}

function formatBulkStatusLabel_(rawStatus) {
  const s = String(rawStatus || '').trim().toUpperCase();
  const labels = {
    ABSTRACT_SUBMITTED: 'Abstract Not Reviewed (Pending)',
    UNDER_TRIAGE: 'Abstract Under Triage',
    INVITED_FULL_CHAPTER: 'Invited Full Chapter',
    ABSTRACT_REJECTED: 'Abstract Rejected',
    AWAITING_MANUSCRIPT: 'Invited — Awaiting Manuscript Upload',
    MANUSCRIPT_SUBMITTED: 'Manuscript Uploaded — Not Yet Reviewed',
    REVISED_SUBMITTED: 'Revised Manuscript Uploaded',
    UNDER_REVIEW: 'Under Peer Review',
    REVIEWS_COMPLETED: 'Reviews Completed',
    REVISION_REQUESTED: 'Revision Requested',
    ACCEPTED: 'Accepted',
    REJECTED: 'Rejected',
    INVITATION_WITHDRAWN: 'Withdrawn',
    INVITED: 'Reviewer Invited (Awaiting Response)',
    ACCEPTED_INVITE: 'Reviewer Accepted (Review Pending)',
    COMPLETED: 'Review Completed',
    DECLINED_INVITE: 'Reviewer Declined',
    WITHDRAWN: 'Withdrawn'
  };
  return labels[s] || s.replace(/_/g, ' ');
}

function handleSendBulkEmail_(ss, payload) {
  const actor = requireSession_(ss, payload.sessionToken);
  const subjectTpl = String(payload.subjectTemplate || '').trim();
  const bodyTpl = String(payload.bodyTemplate || '').trim();
  const recipients = Array.isArray(payload.recipients) ? payload.recipients : [];

  if (!subjectTpl || !bodyTpl) {
    throw new Error('Both Subject and Message Body are required for bulk mailing.');
  }
  if (recipients.length === 0) {
    throw new Error('Please select at least one recipient.');
  }
  if (recipients.length > 50) {
    throw new Error('Bulk mailing supports up to 50 recipients per batch request. Please send in smaller batches.');
  }

  const books = readTable_(ss, 'Books');
  const bookMap = {};
  books.forEach(function(b) { bookMap[String(b.BookCode).toUpperCase()] = b; });

  const abstracts = readTable_(ss, 'Abstracts');
  const absById = {};
  abstracts.forEach(function(a) { absById[a.AbstractID] = a; });

  const manuscripts = readTable_(ss, 'Manuscripts');
  const msById = {};
  const msByAbsId = {};
  const msByBookSub = {};
  manuscripts.forEach(function(m) {
    msById[m.ManuscriptID] = m;
    if (m.AbstractID) msByAbsId[m.AbstractID] = m;
    const bsKey = String(m.BookCode || '').toUpperCase() + '::' + String(m.SubmissionID || '').toUpperCase();
    if (!msByBookSub[bsKey]) msByBookSub[bsKey] = m;
  });

  const reviews = readTable_(ss, 'Reviews');
  const revById = {};
  reviews.forEach(function(r) { revById[r.ReviewID] = r; });

  const portalUrl = getFrontendUrl_();
  const needsActionUrl = /\{\{\s*ACTION_URL\s*\}\}/i.test(subjectTpl + '\n' + bodyTpl);

  const results = [];
  let sentCount = 0;
  let skippedQuotaCount = 0;
  let failedCount = 0;
  let quotaExhausted = false;
  const sentTargets = [];
  const bookCodesUsed = {};

  for (let i = 0; i < recipients.length; i++) {
    const item = recipients[i] || {};
    const recipientKey = String(item.recipientKey || ('row-' + i));
    const recipientType = String(item.recipientType || 'AUTHOR').trim().toUpperCase();

    let book = null;
    let bCode = '';
    let abs = null;
    let ms = null;
    let rev = null;
    let targetEmail = '';
    let targetName = '';
    let submissionId = '';
    let chapterTitle = '';
    let statusRaw = '';
    let deadline = '';
    let actionUrl = portalUrl;

    if (recipientType === 'REVIEWER') {
      rev = item.reviewId ? revById[item.reviewId] : null;
      if (!rev) {
        failedCount++;
        results.push({ recipientKey: recipientKey, status: 'FAILED', error: 'Reviewer assignment not found.' });
        continue;
      }
      ms = rev.ManuscriptID ? msById[rev.ManuscriptID] : null;
      abs = (ms && ms.AbstractID) ? absById[ms.AbstractID] : null;
      bCode = String(rev.BookCode || '').toUpperCase();
      book = bookMap[bCode];
      if (!book || getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
        failedCount++;
        results.push({ recipientKey: recipientKey, email: rev.ReviewerEmail, name: rev.ReviewerName, submissionId: rev.SubmissionID, bookCode: bCode, status: 'FAILED', error: 'Only a Lead Editor or Admin of ' + (bCode || 'this volume') + ' can bulk-email its recipients.' });
        continue;
      }
      if (hasAuthorConflict_(abs || ms, actor.emailNorm)) {
        failedCount++;
        results.push({ recipientKey: recipientKey, email: '', name: 'Conflicted Reviewer', submissionId: rev.SubmissionID, bookCode: bCode, status: 'FAILED', error: 'CONFLICT OF INTEREST LOCK: Cannot email reviewers on your own chapter.' });
        continue;
      }
      targetEmail = String(rev.ReviewerEmail || '').trim().toLowerCase();
      targetName = rev.ReviewerName || targetEmail;
      submissionId = rev.SubmissionID || (ms ? ms.SubmissionID : '');
      chapterTitle = ms ? ms.ChapterTitle : '';
      statusRaw = rev.Status || 'INVITED';
      deadline = formatCleanDate_(rev.DueDate) || 'at your earliest convenience';
    } else {
      ms = item.manuscriptId ? msById[item.manuscriptId] : null;
      abs = item.abstractId ? absById[item.abstractId] : null;
      if (ms && !abs && ms.AbstractID) {
        abs = absById[ms.AbstractID] || null;
      }
      if (abs && !ms) {
        const bsKey = String(abs.BookCode || '').toUpperCase() + '::' + String(abs.SubmissionID || '').toUpperCase();
        ms = msByAbsId[abs.AbstractID] || msByBookSub[bsKey] || null;
      }
      if (!abs && !ms) {
        failedCount++;
        results.push({ recipientKey: recipientKey, status: 'FAILED', error: 'Author submission record not found.' });
        continue;
      }
      bCode = String((ms && ms.BookCode) || (abs && abs.BookCode) || '').toUpperCase();
      book = bookMap[bCode];
      if (!book || getActorBookRole_(book, actor) !== 'LEAD_EDITOR') {
        failedCount++;
        results.push({ recipientKey: recipientKey, email: (ms && ms.CorrespondingEmail) || (abs && abs.CorrespondingEmail) || '', name: (abs && abs.CorrespondingName) || '', submissionId: (ms && ms.SubmissionID) || (abs && abs.SubmissionID) || '', bookCode: bCode, status: 'FAILED', error: 'Only a Lead Editor or Admin of ' + (bCode || 'this volume') + ' can bulk-email its recipients.' });
        continue;
      }
      targetEmail = String((ms && ms.CorrespondingEmail) || (abs && abs.CorrespondingEmail) || '').trim().toLowerCase();
      targetName = (abs && abs.CorrespondingName) || targetEmail;
      submissionId = (ms && ms.SubmissionID) || (abs && abs.SubmissionID) || '';
      chapterTitle = (ms && ms.ChapterTitle) || (abs && abs.ChapterTitle) || '';
      if (abs && String(abs.Status || '').toUpperCase() === 'ABSTRACT_REJECTED') {
        statusRaw = 'ABSTRACT_REJECTED';
      } else {
        statusRaw = (ms && ms.Status) || (abs && abs.Status) || 'ABSTRACT_SUBMITTED';
      }
      deadline = formatCleanDate_((ms && ms.DeadlineDate) || (ms ? book.ManuscriptDeadline : book.AbstractDeadline)) || 'TBA';
    }

    if (!targetEmail || targetEmail.indexOf('@') === -1) {
      failedCount++;
      results.push({ recipientKey: recipientKey, email: targetEmail, name: targetName, submissionId: submissionId, bookCode: bCode, status: 'FAILED', error: 'Invalid or missing recipient email address.' });
      continue;
    }

    if (quotaExhausted || MailApp.getRemainingDailyQuota() < 1) {
      quotaExhausted = true;
      skippedQuotaCount++;
      results.push({ recipientKey: recipientKey, email: targetEmail, name: targetName, submissionId: submissionId, bookCode: bCode, status: 'SKIPPED_QUOTA', error: 'Daily Gmail quota reached (0 remaining).' });
      continue;
    }

    // Only reuse/issue one-click links when {{ACTION_URL}} is actually referenced in the message
    if (needsActionUrl) {
      if (recipientType === 'REVIEWER' && rev && ms && (rev.Status === 'INVITED' || rev.Status === 'ACCEPTED_INVITE')) {
        let rawToken = getReviewerRawToken_(ms, rev.ReviewID);
        const isExpiring = !rev.TokenExpiresAt || new Date(rev.TokenExpiresAt).getTime() < (Date.now() + 7 * 24 * 3600 * 1000);
        if (!rawToken || isExpiring) {
          rawToken = randomToken_(40);
          rev.OneClickTokenHash = sha256Hex_(rawToken);
          rev.TokenExpiresAt = new Date(Date.now() + 60 * 24 * 3600 * 1000).toISOString();
          rev.UpdatedAt = nowIso_();
          updateRowObject_(ss, 'Reviews', rev._rowIndex, rev);
          saveReviewerRawToken_(ms, rev.ReviewID, rawToken);
          ms.UpdatedAt = nowIso_();
          updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
        }
        actionUrl = buildReviewerOneClickUrl_(rawToken);
      } else if (recipientType === 'AUTHOR' && ms && ms.Status !== 'INVITATION_WITHDRAWN' && statusRaw !== 'ABSTRACT_REJECTED') {
        const parsedMs = safeJsonParse_(ms.AssignedReviewersJSON, {});
        const hasValidToken = parsedMs && parsedMs.authorRawToken && parsedMs.authorTokenHash && parsedMs.authorTokenExpiresAt &&
          new Date(parsedMs.authorTokenExpiresAt).getTime() > (Date.now() + 7 * 24 * 3600 * 1000);
        let rawAuthorToken = '';
        if (hasValidToken) {
          rawAuthorToken = parsedMs.authorRawToken;
        } else {
          rawAuthorToken = issueAuthorUploadToken_(ms);
          ms.UpdatedAt = nowIso_();
          updateRowObject_(ss, 'Manuscripts', ms._rowIndex, ms);
        }
        actionUrl = buildAuthorOneClickUrl_(rawAuthorToken);
      }
    }

    const ccStr = buildCcRecipients_({
      primaryTo: targetEmail,
      ccRaw: payload.ccEmails,
      ccCoAuthors: recipientType === 'AUTHOR' && Boolean(payload.ccCoAuthors),
      coAuthorsRaw: abs ? abs.CoAuthorsJSON : '',
      ccBookTeam: Boolean(payload.ccBookTeam),
      bookRow: book
    });

    const vars = {
      AUTHOR_NAME: targetName,
      RECIPIENT_NAME: targetName,
      BOOK_TITLE: book.Title,
      BOOK_CODE: bCode,
      SUBMISSION_ID: submissionId,
      CHAPTER_TITLE: chapterTitle,
      STATUS: formatBulkStatusLabel_(statusRaw),
      DEADLINE: deadline,
      ACTION_URL: actionUrl,
      PORTAL_URL: portalUrl,
      EDITOR_COMMENTS: ''
    };

    const renderedSubject = interpolateTemplate_(subjectTpl, vars);
    const renderedBody = interpolateTemplate_(bodyTpl, vars);

    try {
      const mailRes = sendQuotaSafeEmail_({
        to: targetEmail,
        cc: ccStr,
        subject: renderedSubject,
        body: renderedBody,
        senderName: book.SenderName || (book.Title + ' Editorial Team'),
        replyTo: book.ReplyToEmail || undefined
      });

      if (!mailRes.sent) {
        quotaExhausted = true;
        skippedQuotaCount++;
        results.push({ recipientKey: recipientKey, email: targetEmail, name: targetName, submissionId: submissionId, bookCode: bCode, status: 'SKIPPED_QUOTA', error: mailRes.warning || 'Daily Gmail quota reached.' });
      } else {
        sentCount++;
        bookCodesUsed[bCode] = true;
        sentTargets.push((submissionId ? submissionId + ':' : '') + targetEmail);
        results.push({ recipientKey: recipientKey, email: targetEmail, name: targetName, submissionId: submissionId, bookCode: bCode, status: 'SENT', ccSent: mailRes.cc || '', warning: mailRes.warning || '' });
      }
    } catch (sendErr) {
      failedCount++;
      results.push({ recipientKey: recipientKey, email: targetEmail, name: targetName, submissionId: submissionId, bookCode: bCode, status: 'FAILED', error: String(sendErr && sendErr.message ? sendErr.message : sendErr) });
    }
  }

  if (sentCount > 0) {
    const booksList = Object.keys(bookCodesUsed);
    const auditBook = booksList.length === 1 ? booksList[0] : (booksList.join(', ') || 'MULTI');
    const subjSnippet = subjectTpl.replace(/\s+/g, ' ').slice(0, 80);
    const targetPreview = sentTargets.slice(0, 12).join(', ') + (sentTargets.length > 12 ? ' (+' + (sentTargets.length - 12) + ' more)' : '');
    appendAudit_(
      ss,
      actor.emailNorm,
      'BULK_EMAIL',
      sentCount + ' sent',
      auditBook,
      'Subject: "' + subjSnippet + '" | Sent: ' + sentCount +
        (skippedQuotaCount ? ', Skipped(Quota): ' + skippedQuotaCount : '') +
        (failedCount ? ', Failed: ' + failedCount : '') +
        ' | ' + targetPreview
    );
  }

  return {
    ok: true,
    results: results,
    sentCount: sentCount,
    skippedQuotaCount: skippedQuotaCount,
    failedCount: failedCount,
    quotaExhausted: quotaExhausted,
    remainingEmailQuota: MailApp.getRemainingDailyQuota()
  };
}
