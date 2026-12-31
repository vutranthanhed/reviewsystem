/**
 * LEVMS v2.5 — CORS-Safe Google Apps Script API Client
 * Uses Content-Type: text/plain;charset=utf-8 so browsers never send blocked OPTIONS preflights.
 */
window.LEVMS_API = (function () {
  const LONG_ACTIONS = {
    batchImportAbstracts: 90000,
    submitManuscript: 90000,
    downloadManuscriptProxy: 90000,
    cleanupDuplicateAbstracts: 90000,
    sendBulkEmail: 120000
  };

  async function call(action, payload, opts) {
    const cfg = window.LEVMS_CONFIG || {};
    const endpoint = String(cfg.GAS_WEB_APP_URL || "").trim();
    const defaultTimeout = Number(cfg.REQUEST_TIMEOUT_MS || 60000);
    const timeoutMs = (opts && opts.timeoutMs) || LONG_ACTIONS[action] || defaultTimeout;

    const token = localStorage.getItem(cfg.STORAGE_KEYS.SESSION_TOKEN) || "";
    const bodyObj = Object.assign({ action: action, sessionToken: token }, payload || {});

    const controller = new AbortController();
    const timer = setTimeout(function () { controller.abort(); }, timeoutMs);

    try {
      const response = await fetch(endpoint, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify(bodyObj),
        redirect: "follow",
        signal: controller.signal
      });

      if (!response.ok) {
        throw new Error("HTTP " + response.status + " returned from Google Apps Script. Verify 'Who has access: Anyone' in Manage Deployments.");
      }

      const text = await response.text();
      let data;
      try {
        data = JSON.parse(text);
      } catch (parseErr) {
        throw new Error("Backend returned non-JSON HTML instead of data. Ensure your Web App is deployed with 'Execute as: Me' and 'Who has access: Anyone'.");
      }

      if (!data.ok) {
        throw new Error(data.message || "Operation failed on server.");
      }
      return data;
    } catch (err) {
      if (err.name === "AbortError") {
        throw new Error("Request timed out after " + Math.round(timeoutMs / 1000) + "s. Wait a moment and refresh before retrying so you do not duplicate an action.");
      }
      throw err;
    } finally {
      clearTimeout(timer);
    }
  }

  return { call: call };
})();
