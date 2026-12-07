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
