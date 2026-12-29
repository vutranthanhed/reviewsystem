/**
 * LEVMS v2.5 — Frontend Configuration (Pre-configured for reviewsystem)
 * Preserves live GAS_WEB_APP_URL and session STORAGE_KEYS for seamless in-place upgrade.
 */
window.LEVMS_CONFIG = {
  PORTAL_TITLE: "Edited Volume Review Portal",
  PORTAL_SUBTITLE: "Lightweight Edited-Volume Management System (LEVMS v2.5)",
  GAS_WEB_APP_URL: "https://script.google.com/macros/s/AKfycbw6e7dqeJ-vXfVQGTC89ljJQiaN3USKjz7pRaVwIVT2x9uzqYwoQRIQH5RFZxMgZkWy-Q/exec",
  REQUEST_TIMEOUT_MS: 60000,
  WORD_LIMIT_SOFT_MAX: 6000,
  STORAGE_KEYS: {
    SESSION_TOKEN: "levms_v23_session_token",
    USER_PROFILE: "levms_v23_user_profile",
    SELECTED_BOOK: "levms_v23_selected_book"
  }
};
