/**
 * LEVMS v2.5 — Pre-Flight Configuration Validator
 * Prevents confusing blank screens or CORS crashes if js/config.js is not configured yet.
 */
(function () {
  const cfg = window.LEVMS_CONFIG || {};
  const url = String(cfg.GAS_WEB_APP_URL || "").trim();
  const problems = [];

  if (!url || url.indexOf("PASTE_YOUR_GOOGLE_APPS_SCRIPT") !== -1) {
    problems.push("<code>GAS_WEB_APP_URL</code> in <code>js/config.js</code> still contains the starter placeholder.");
  } else {
    if (url.endsWith("/dev")) {
      problems.push("<code>GAS_WEB_APP_URL</code> ends with <code>/dev</code> (test endpoint). Please deploy as a Web App and paste the production URL ending in <code>/exec</code>.");
    } else if (url.indexOf("https://script.google.com/macros/s/") !== 0 || !url.endsWith("/exec")) {
      problems.push("<code>GAS_WEB_APP_URL</code> must start with <code>https://script.google.com/macros/s/</code> and end with <code>/exec</code>.");
    }
  }

  if (problems.length > 0) {
    window.LEVMS_PREFLIGHT_BLOCKED = true;
    document.addEventListener("DOMContentLoaded", function () {
      const mount = document.getElementById("appRoot") || document.body;
      mount.innerHTML = [
        '<div class="workspace">',
        '  <div class="panel">',
        '    <div class="panel-header"><h2 class="panel-title">LEVMS v2.5 — Setup Diagnostic Check</h2><span class="badge badge-inverted">CONFIGURATION NEEDED</span></div>',
        '    <div class="panel-body">',
        '      <p><strong>Your GitHub Pages frontend is live!</strong> One configuration step remains before opening the portal:</p>',
        '      <ul>' + problems.map(function (p) { return '<li style="margin-bottom:0.4rem;">' + p + '</li>'; }).join('') + '</ul>',
        '      <div class="callout">',
        '        <strong>How to finish setup:</strong><br>',
        '        1. In Google Apps Script, deploy as a Web App (<em>Execute as: Me</em> | <em>Who has access: Anyone</em>).<br>',
        '        2. Copy the Web App URL ending in <code>/exec</code>.<br>',
        '        3. Paste the URL into <code>js/config.js</code>, commit changes, wait ~60 seconds, and refresh this page.',
        '      </div>',
        '    </div>',
        '  </div>',
        '</div>'
      ].join("\n");
    });
  }
})();
