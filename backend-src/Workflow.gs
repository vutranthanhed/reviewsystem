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
