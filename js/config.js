/**
 * LEVMS v2.1 — Frontend Configuration & Namespaced Storage Keys
 */
window.LEVMS_CONFIG = {
  // Paste your Phase 1 Web App URL (`https://script.google.com/macros/s/.../exec`) below:
  GAS_WEB_APP_URL: 'PASTE_YOUR_GAS_WEB_APP_URL_HERE',

  SYSTEM_TITLE: 'EDITED VOLUME REVIEW PORTAL',
  STORAGE_KEYS: {
    SESSION: 'levms_v1_session',
    ACTIVE_WORKSPACE: 'levms_v1_workspace',
    ACTIVE_BOOK_ID: 'levms_v1_active_book'
  },
  LIMITS: {
    CUSTOM_FIELD_MAX: 5000,
    NARRATIVE_MAX: 30000,
    MAX_FILE_BYTES: 15 * 1024 * 1024
  },
  MERGE_TAGS_HELP: [
    '{{RecipientName}}', '{{BookCode}}', '{{BookTitle}}', '{{ChapterTitle}}',
    '{{SubmissionID}}', '{{Version}}', '{{ActionLink}}', '{{AcceptLink}}',
    '{{DeclineLink}}', '{{ManuscriptDeadline}}', '{{AcceptDeadline}}',
    '{{ReviewDeadline}}', '{{ReviewerCommentsBlock}}', '{{OTPCode}}'
  ]
};
