/**
 * LEVMS v2.1 — Frontend Configuration & Namespaced Storage Keys
 */
window.LEVMS_CONFIG = {
  // Paste your Phase 1 Web App URL (`https://script.google.com/macros/s/.../exec`) below:
  GAS_WEB_APP_URL: 'https://script.google.com/macros/s/AKfycbw6e7dqeJ-vXfVQGTC89ljJQiaN3USKjz7pRaVwIVT2x9uzqYwoQRIQH5RFZxMgZkWy-Q/exec',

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
