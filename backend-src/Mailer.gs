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
  const url = String(PropertiesService.getScriptProperties().getProperty('FRONTEND_URL') || '').trim();
  if (!url || url.indexOf('yourusername.github.io') !== -1 || url.indexOf('yourname.github') !== -1) {
    throw new Error('FRONTEND_URL is still set to a placeholder. Please sync your live GitHub Pages URL in Admin Settings.');
  }
  return url.replace(/\/?$/, '/');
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
