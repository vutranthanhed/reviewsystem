/**
 * LEVMS v2.4.4 — Main Frontend Application Controller (Model A Self-Hosted Edition)
 * Includes: Full-Width HTML Emails, dd/MM/yyyy Dates, One-Click Author Submission,
 * Direct Chapter Invitations, CC Email Support & Author/Reviewer Invitation Withdrawals
 */
(function () {
  if (window.LEVMS_PREFLIGHT_BLOCKED) return;

  const cfg = window.LEVMS_CONFIG;
  const SNAPSHOT_KEY = "levms_v24_ui_snapshot";
  const cachedSnap = safeParse(localStorage.getItem(SNAPSHOT_KEY), {});
  const initialUser = safeParse(localStorage.getItem(cfg.STORAGE_KEYS.USER_PROFILE), null);

  const state = {
    user: initialUser,
    publicBooks: cachedSnap.publicBooks || [],
    books: initialUser ? (cachedSnap.books || []) : [],
    selectedBookCode: localStorage.getItem(cfg.STORAGE_KEYS.SELECTED_BOOK) || "",
    activeTab: initialUser ? "abstracts" : "publicSubmit",
    abstracts: initialUser ? (cachedSnap.abstracts || []) : [],
    manuscripts: initialUser ? (cachedSnap.manuscripts || []) : [],
    templates: initialUser ? (cachedSnap.templates || []) : [],
    loadedTabs: {
      abstracts: Boolean(initialUser && cachedSnap.abstracts),
      manuscripts: Boolean(initialUser && cachedSnap.manuscripts),
      templates: Boolean(initialUser && cachedSnap.templates)
    },
    isSyncing: false,
    syncSeq: 0,
    systemHealth: initialUser ? (cachedSnap.systemHealth || null) : null,
    excelPreview: null,
    reviewToken: new URLSearchParams(window.location.search).get("reviewToken") || "",
    reviewerAssignment: null,
    authorToken: (function () {
      const sp = new URLSearchParams(window.location.search);
      if (sp.get("authorToken")) return sp.get("authorToken");
      if (sp.get("target") === "author" && sp.get("token")) return sp.get("token");
      return "";
    })(),
    authorWorkspaceData: null
  };

  function persistSnapshot() {
    try {
      localStorage.setItem(SNAPSHOT_KEY, JSON.stringify({
        publicBooks: state.publicBooks,
        books: state.books,
        abstracts: state.abstracts,
        manuscripts: state.manuscripts,
        templates: state.templates,
        systemHealth: state.systemHealth
      }));
    } catch (e) {}
  }

  async function withBtnBusy(btnEl, busyLabel, asyncFn) {
    if (!btnEl) return asyncFn();
    if (btnEl.disabled || btnEl.classList.contains("is-busy")) return;
    const origHtml = btnEl.innerHTML;
    btnEl.disabled = true;
    btnEl.classList.add("is-busy");
    btnEl.innerHTML = '<span class="inline-spinner" aria-hidden="true"></span>' + esc(busyLabel || "Working...");
    try {
      return await asyncFn();
    } finally {
      if (document.body.contains(btnEl)) {
        btnEl.disabled = false;
        btnEl.classList.remove("is-busy");
        btnEl.innerHTML = origHtml;
      }
    }
  }

  function safeParse(str, fallback) {
    if (!str) return fallback;
    try { return JSON.parse(str); } catch (e) { return fallback; }
  }

  function esc(val) {
    return String(val === undefined || val === null ? "" : val)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function toIsoDateForInput(val) {
    const s = String(val || "").trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    const dmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (dmy) {
      return dmy[3] + "-" + dmy[2].padStart(2, "0") + "-" + dmy[1].padStart(2, "0");
    }
    return "";
  }

  function extractEmailsJs(raw) {
    const str = String(raw || "");
    const matches = str.match(/[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}/g) || [];
    const out = [];
    matches.forEach(function (m) {
      const clean = m.trim().toLowerCase();
      if (clean && out.indexOf(clean) === -1) out.push(clean);
    });
    return out;
  }

  function getBookByCode(bookCode) {
    const code = String(bookCode || "").toUpperCase();
    return (state.books || []).find(function (b) { return String(b.bookCode).toUpperCase() === code; }) || null;
  }

  function resolvePreviewCcList(prefix, primaryTo, bookCode, coAuthorsRaw, allowCoAuthors) {
    const primary = String(primaryTo || "").trim().toLowerCase();
    const rawEl = document.getElementById(prefix + "CcEmails");
    const coAuthChk = allowCoAuthors ? document.getElementById(prefix + "CcCoAuthors") : null;
    const teamChk = document.getElementById(prefix + "CcBookTeam");
    const pool = [];
    if (rawEl && rawEl.value) {
      extractEmailsJs(rawEl.value).forEach(function (e) { pool.push(e); });
    }
    if (coAuthChk && coAuthChk.checked && coAuthorsRaw) {
      extractEmailsJs(coAuthorsRaw).forEach(function (e) { pool.push(e); });
    }
    if (teamChk && teamChk.checked) {
      const bk = getBookByCode(bookCode);
      if (bk) {
        (bk.leadEditorEmails || []).forEach(function (e) { pool.push(String(e).trim().toLowerCase()); });
        (bk.coEditorEmails || []).forEach(function (e) { pool.push(String(e).trim().toLowerCase()); });
      }
    }
    return pool.filter(function (e, idx) {
      return e && e !== primary && pool.indexOf(e) === idx;
    });
  }

  function renderCcControlsHtml(prefix, allowCoAuthors, hasCoAuthorEmails) {
    return [
      '<div class="field" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:0.6rem 0.75rem;margin-bottom:0.75rem;">',
      '  <label style="margin-bottom:0.3rem;"><strong>CC / Copy Additional Recipients (Optional)</strong></label>',
      '  <input type="text" id="' + prefix + 'CcEmails" placeholder="colleague1@uni.edu, coeditor@uni.edu (comma or semicolon separated)">',
      '  <div class="flex-row" style="margin-top:0.45rem;gap:1rem;font-size:0.82rem;">',
      allowCoAuthors
        ? '    <label style="display:inline-flex;align-items:center;gap:0.35rem;cursor:pointer;margin:0;"><input type="checkbox" id="' + prefix + 'CcCoAuthors"' + (hasCoAuthorEmails ? ' checked' : '') + '> Auto-CC listed Co-Author email(s)</label>'
        : '',
      '    <label style="display:inline-flex;align-items:center;gap:0.35rem;cursor:pointer;margin:0;"><input type="checkbox" id="' + prefix + 'CcBookTeam"> Auto-CC Volume Editors (Lead &amp; Co-Editors)</label>',
      '  </div>',
      '</div>'
    ].join("");
  }

  function collectCcPayload(prefix, allowCoAuthors) {
    const rawEl = document.getElementById(prefix + "CcEmails");
    const coEl = allowCoAuthors ? document.getElementById(prefix + "CcCoAuthors") : null;
    const teamEl = document.getElementById(prefix + "CcBookTeam");
    return {
      ccEmails: rawEl ? rawEl.value.trim() : "",
      ccCoAuthors: Boolean(coEl && coEl.checked),
      ccBookTeam: Boolean(teamEl && teamEl.checked)
    };
  }

  function statusBadge(st) {
    const raw = String(st || "PENDING").toUpperCase();
    const label = raw.replace(/_/g, " ");
    let cls = "badge";
    if (/INVITED|ACCEPTED|COMPLETED/.test(raw)) cls += " badge-green";
    else if (/SUBMITTED|TRIAGE|REVIEW/.test(raw)) cls += " badge-blue";
    else if (/REVISION|AWAITING|PENDING/.test(raw)) cls += " badge-amber";
    else if (/REJECT|DECLINED|COI|WITHDRAWN/.test(raw)) cls += " badge-red";
    return '<span class="' + cls + '">' + esc(label) + '</span>';
  }

  function toast(msg, durationMs) {
    const el = document.getElementById("toastBanner");
    if (!el) return;
    el.textContent = msg;
    el.style.display = "block";
    clearTimeout(el._timer);
    el._timer = setTimeout(function () { el.style.display = "none"; }, durationMs || 4800);
  }

  function openModal(titleHtml, bodyHtml) {
    document.getElementById("modalTitle").innerHTML = titleHtml;
    document.getElementById("modalBody").innerHTML = bodyHtml;
    document.getElementById("modalBackdrop").style.display = "flex";
  }

  function closeModal() {
    document.getElementById("modalBackdrop").style.display = "none";
  }

  window.LEVMS_UI = { closeModal: closeModal };

  document.addEventListener("DOMContentLoaded", async function () {
    document.title = cfg.PORTAL_TITLE || "LEVMS Editorial Portal";
    document.getElementById("portalTitle").textContent = cfg.PORTAL_TITLE;
    document.getElementById("portalSubtitle").textContent = cfg.PORTAL_SUBTITLE;

    document.getElementById("modalCloseBtn").addEventListener("click", closeModal);
    document.getElementById("modalBackdrop").addEventListener("click", function (e) {
      if (e.target.id === "modalBackdrop") closeModal();
    });

    // One-Click Tokenized Reviewer Workspace Mode
    if (state.reviewToken) {
      await loadOneClickReviewerWorkspace();
      return;
    }

    // One-Click Tokenized Author Submission Workspace Mode
    if (state.authorToken) {
      await loadOneClickAuthorWorkspace();
      return;
    }

    // Render cached/optimistic UI on frame 1 (<16ms) before network round-trip
    renderAll();

    if (state.user) {
      await refreshAuthenticatedData();
    } else {
      await loadPublicBooks();
      renderAll();
    }
  });

  function setSyncing(flag) {
    state.isSyncing = flag;
    const indicator = document.getElementById("liveSyncPill");
    if (indicator) {
      indicator.style.display = flag ? "inline-flex" : "none";
    }
  }

  async function loadPublicBooks() {
    setSyncing(true);
    try {
      const res = await window.LEVMS_API.call("listPublicBooks", {});
      state.publicBooks = res.books || [];
      if (!state.selectedBookCode && state.publicBooks.length) {
        state.selectedBookCode = state.publicBooks[0].bookCode;
      }
      persistSnapshot();
    } catch (err) {
      toast("Backend connection note: " + err.message, 7000);
    } finally {
      setSyncing(false);
    }
  }

  async function refreshAuthenticatedData() {
    setSyncing(true);
    try {
      const [booksRes, healthRes] = await Promise.all([
        window.LEVMS_API.call("listBooks", {}),
        window.LEVMS_API.call("getSystemHealth", {})
      ]);
      state.books = booksRes.books || [];
      state.publicBooks = state.books.filter(function (b) { return b.visibility === "PUBLIC"; });
      state.systemHealth = healthRes;

      if (!state.selectedBookCode && state.books.length > 0) {
        state.selectedBookCode = state.books[0].bookCode;
        localStorage.setItem(cfg.STORAGE_KEYS.SELECTED_BOOK, state.selectedBookCode);
      }
      await loadTabContent(state.activeTab);
      persistSnapshot();

      // Warm sibling tab in background so switching tabs later is 0ms instant
      const warmTarget = state.activeTab === "abstracts" ? "manuscripts" : "abstracts";
      loadTabContent(warmTarget).then(function () { persistSnapshot(); }).catch(function () {});
    } catch (err) {
      if (/expired|Authentication required/i.test(err.message)) {
        clearSession();
        await loadPublicBooks();
      } else {
        toast("Error loading workspace: " + err.message, 6500);
      }
    } finally {
      setSyncing(false);
    }
    renderAll();
  }

  async function loadTabContent(tab) {
    if (!state.user) return;
    const bookFilter = state.selectedBookCode;
    if (tab === "abstracts") {
      const res = await window.LEVMS_API.call("listAbstracts", { bookCode: bookFilter });
      if (state.selectedBookCode === bookFilter) {
        state.abstracts = res.abstracts || [];
        state.loadedTabs.abstracts = true;
      }
    } else if (tab === "manuscripts") {
      const res = await window.LEVMS_API.call("listManuscripts", { bookCode: bookFilter });
      if (state.selectedBookCode === bookFilter) {
        state.manuscripts = res.manuscripts || [];
        state.loadedTabs.manuscripts = true;
      }
    } else if (tab === "templates") {
      const res = await window.LEVMS_API.call("listEmailTemplates", {});
      state.templates = res.templates || [];
      state.loadedTabs.templates = true;
    }
    persistSnapshot();
  }

  function clearSession() {
    localStorage.removeItem(cfg.STORAGE_KEYS.SESSION_TOKEN);
    localStorage.removeItem(cfg.STORAGE_KEYS.USER_PROFILE);
    localStorage.removeItem(SNAPSHOT_KEY);
    state.user = null;
    state.books = [];
    state.abstracts = [];
    state.manuscripts = [];
    state.templates = [];
    state.loadedTabs = { abstracts: false, manuscripts: false, templates: false };
    state.activeTab = "publicSubmit";
  }

  function isAdminOrLead() {
    if (!state.user) return false;
    return state.user.roles.indexOf("ADMIN") !== -1 || state.user.roles.indexOf("LEAD_EDITOR") !== -1;
  }

  function renderAll() {
    renderMastheadControls();
    renderNavigation();
    renderMainView();
  }

  function renderMastheadControls() {
    const box = document.getElementById("mastheadControls");
    if (!state.user) {
      box.innerHTML = '<button class="btn" id="navSignInBtn">Editor / Author Sign In</button>';
      document.getElementById("navSignInBtn").onclick = function () {
        state.activeTab = "login";
        renderAll();
      };
      return;
    }

    const bookOpts = state.books.length
      ? '<option value="">All Accessible Volumes</option>' + state.books.map(function (b) {
          const sel = b.bookCode === state.selectedBookCode ? " selected" : "";
          return '<option value="' + esc(b.bookCode) + '"' + sel + '>' + esc(b.bookCode + " — " + b.title) + '</option>';
        }).join("")
      : '<option value="">No Books Created Yet</option>';

    box.innerHTML = [
      '<select id="globalBookSelect">' + bookOpts + '</select>',
      '<span class="badge badge-inverted">' + esc(state.user.email) + ' [' + esc(state.user.roles.join(", ")) + ']</span>',
      '<button class="btn btn-sm" id="accountBtn">Password</button>',
      '<button class="btn btn-sm" id="logoutBtn">Sign Out</button>'
    ].join("");

    document.getElementById("globalBookSelect").onchange = async function (e) {
      state.selectedBookCode = e.target.value;
      localStorage.setItem(cfg.STORAGE_KEYS.SELECTED_BOOK, state.selectedBookCode);
      state.loadedTabs.abstracts = false;
      state.loadedTabs.manuscripts = false;
      setSyncing(true);
      renderNavigation();
      try {
        await loadTabContent(state.activeTab);
      } finally {
        setSyncing(false);
      }
      renderAll();
    };
    document.getElementById("accountBtn").onclick = showChangePasswordModal;
    document.getElementById("logoutBtn").onclick = function (e) {
      const btn = e.currentTarget;
      withBtnBusy(btn, "Signing out...", async function () {
        // Optimistic sign-out: clear local state immediately and fire backend logout asynchronously
        window.LEVMS_API.call("logout", {}).catch(function () {});
        clearSession();
        renderAll();
        toast("Signed out.");
        await loadPublicBooks();
        renderAll();
      });
    };
  }

  function renderNavigation() {
    const nav = document.getElementById("navTabs");
    const healthBox = document.getElementById("healthBadgeBox");

    const tabs = [{ id: "publicSubmit", label: "Submit Chapter Abstract" }];
    if (!state.user) {
      tabs.push({ id: "login", label: "Sign In" });
    } else {
      tabs.push({ id: "abstracts", label: "Abstracts & Screening" });
      tabs.push({ id: "manuscripts", label: "Manuscripts & Peer Review" });
      if (isAdminOrLead()) {
        tabs.push({ id: "booksRoles", label: "Books & Co-Editors" });
        tabs.push({ id: "templates", label: "Email Templates" });
      }
    }

    nav.innerHTML = tabs.map(function (t) {
      const cls = state.activeTab === t.id ? "tab-btn active" : "tab-btn";
      return '<button class="' + cls + '" data-tab="' + t.id + '">' + esc(t.label) + '</button>';
    }).join("");

    Array.from(nav.querySelectorAll("button")).forEach(function (btn) {
      btn.onclick = async function () {
        const nextTab = btn.getAttribute("data-tab");
        if (state.activeTab === nextTab && !state.user) return;
        state.activeTab = nextTab;
        const seq = ++state.syncSeq;

        // Instant <16ms tab switch using in-memory data before hitting network!
        if (state.user && (nextTab === "abstracts" || nextTab === "manuscripts" || nextTab === "templates")) {
          state.isSyncing = true;
          renderAll();
          try {
            await loadTabContent(nextTab);
          } catch (err) {
            toast(err.message);
          } finally {
            if (state.syncSeq === seq) {
              state.isSyncing = false;
              // Re-render only if user isn't actively typing into a search/form input
              const activeEl = document.activeElement;
              const isTyping = activeEl && (activeEl.tagName === "INPUT" || activeEl.tagName === "TEXTAREA" || activeEl.tagName === "SELECT");
              if (!isTyping) renderAll();
              else setSyncing(false);
            }
          }
        } else {
          renderAll();
        }
      };
    });

    const syncPillHtml = '<span id="liveSyncPill" class="sync-indicator" style="display:' + (state.isSyncing ? 'inline-flex' : 'none') + ';"><span class="inline-spinner"></span>Syncing...</span> ';

    if (state.user && state.systemHealth) {
      const liveBrowserUrl = (window.location.origin + window.location.pathname).replace(/\/?$/, "/");
      const savedUrl = (state.systemHealth.frontendUrl || "").replace(/\/?$/, "/");
      const mismatch = state.systemHealth.isAdmin && savedUrl !== liveBrowserUrl;

      healthBox.innerHTML = [
        syncPillHtml,
        '<span class="badge">Gmail Quota Left: ' + esc(state.systemHealth.remainingEmailQuota) + '/day</span>',
        mismatch
          ? ' <button class="btn btn-primary btn-sm" id="syncUrlBtn">Sync Browser URL to Backend</button>'
          : ' <span class="badge">URL Synced</span>'
      ].join("");

      const syncBtn = document.getElementById("syncUrlBtn");
      if (syncBtn) {
        syncBtn.onclick = async function () {
          try {
            await window.LEVMS_API.call("syncFrontendUrl", { frontendUrl: liveBrowserUrl });
            state.systemHealth.frontendUrl = liveBrowserUrl;
            toast("Synced live GitHub Pages URL to backend for action links.");
            renderNavigation();
          } catch (err) {
            toast(err.message);
          }
        };
      }
    } else {
      healthBox.innerHTML = syncPillHtml + '<span class="mono muted">Double-Blind Academic Workflow v2.4</span>';
    }
  }

  function renderMainView() {
    const main = document.getElementById("mainWorkspace");
    if (state.activeTab === "login") {
      renderLoginView(main);
    } else if (state.activeTab === "publicSubmit") {
      renderPublicSubmitView(main);
    } else if (state.activeTab === "abstracts") {
      renderAbstractsView(main);
    } else if (state.activeTab === "manuscripts") {
      renderManuscriptsView(main);
    } else if (state.activeTab === "booksRoles") {
      renderBooksAndRolesView(main);
    } else if (state.activeTab === "templates") {
      renderTemplatesView(main);
    }
  }

  // ---- 1. LOGIN VIEW (Zero-Quota Password Default + Optional OTP) ----
  function renderLoginView(container) {
    container.innerHTML = [
      '<div class="panel" style="max-width:560px;margin:0 auto;">',
      '  <div class="panel-header"><h2 class="panel-title">Editorial & Author Sign In</h2><span class="badge badge-inverted">ZERO-QUOTA PASSWORD AUTH</span></div>',
      '  <div class="panel-body">',
      '    <div class="subcard">',
      '      <strong>Option A: Password Sign In (Recommended — Uses 0 Email Quota)</strong>',
      '      <form id="pwdLoginForm" class="mt-1">',
      '        <div class="field"><label>Email Address</label><input type="email" id="loginEmail" required placeholder="editor.or.author@university.edu"></div>',
      '        <div class="field"><label>Password</label><input type="password" id="loginPassword" required placeholder="••••••••"></div>',
      '        <button type="submit" class="btn btn-primary">Sign In with Password</button>',
      '      </form>',
      '    </div>',
      '    <div class="subcard" style="margin-bottom:0;">',
      '      <strong>Option B: First-Time Author One-Time Email Code (OTP)</strong>',
      '      <p class="muted" style="margin:0.3rem 0 0.7rem 0;">Corresponding authors without a password yet can request a 6-digit code, then set a permanent password after signing in.</p>',
      '      <div class="flex-row">',
      '        <input type="email" id="otpEmail" placeholder="corresponding.author@university.edu" style="flex:1;">',
      '        <button type="button" class="btn" id="sendOtpBtn">Send 6-Digit Code</button>',
      '      </div>',
      '      <div id="otpVerifyBox" class="hidden mt-1">',
      '        <div class="flex-row">',
      '          <input type="text" id="otpCodeInput" placeholder="6-digit code" style="max-width:160px;">',
      '          <button type="button" class="btn btn-primary" id="verifyOtpBtn">Verify & Sign In</button>',
      '        </div>',
      '      </div>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    document.getElementById("pwdLoginForm").onsubmit = function (e) {
      e.preventDefault();
      const submitBtn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(submitBtn, "Signing in...", async function () {
        try {
          const res = await window.LEVMS_API.call("loginPassword", {
            email: document.getElementById("loginEmail").value,
            password: document.getElementById("loginPassword").value
          });
          await completeSignIn(res);
        } catch (err) {
          toast(err.message, 6000);
        }
      });
    };

    document.getElementById("sendOtpBtn").onclick = function (e) {
      const email = document.getElementById("otpEmail").value.trim();
      withBtnBusy(e.currentTarget, "Sending code...", async function () {
        try {
          const res = await window.LEVMS_API.call("requestOtp", { email: email });
          document.getElementById("otpVerifyBox").classList.remove("hidden");
          toast(res.message);
        } catch (err) {
          toast(err.message, 6000);
        }
      });
    };

    document.getElementById("verifyOtpBtn").onclick = function (e) {
      withBtnBusy(e.currentTarget, "Verifying...", async function () {
        try {
          const res = await window.LEVMS_API.call("verifyOtp", {
            email: document.getElementById("otpEmail").value.trim(),
            otpCode: document.getElementById("otpCodeInput").value.trim()
          });
          await completeSignIn(res);
        } catch (err) {
          toast(err.message, 6000);
        }
      });
    };
  }

  async function completeSignIn(res) {
    localStorage.setItem(cfg.STORAGE_KEYS.SESSION_TOKEN, res.sessionToken);
    localStorage.setItem(cfg.STORAGE_KEYS.USER_PROFILE, JSON.stringify(res.user));
    state.user = res.user;
    state.activeTab = "abstracts";
    state.isSyncing = true;
    renderAll();
    toast("Signed in as " + res.user.fullName);
    await refreshAuthenticatedData();
  }

  function showChangePasswordModal() {
    openModal("Account Security — Set / Change Password", [
      '<form id="changePwdForm">',
      '  <p class="muted">Setting a password allows instant zero-email sign-in across sessions.</p>',
      '  <div class="field"><label>New Password (minimum 8 characters)</label><input type="password" id="newPwdInput" minlength="8" required></div>',
      '  <button type="submit" class="btn btn-primary">Update Password</button>',
      '</form>'
    ].join(""));
    document.getElementById("changePwdForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Updating...", async function () {
        try {
          const res = await window.LEVMS_API.call("changePassword", {
            newPassword: document.getElementById("newPwdInput").value
          });
          closeModal();
          toast(res.message);
        } catch (err) {
          toast(err.message);
        }
      });
    };
  }

  // ---- 2. PUBLIC CALL FOR CHAPTERS / ABSTRACT SUBMISSION ----
  function renderPublicSubmitView(container) {
    const booksList = state.user ? state.books : state.publicBooks;
    if (!booksList.length) {
      container.innerHTML = [
        '<div class="panel">',
        '  <div class="panel-header"><h2 class="panel-title">Call for Chapter Proposals</h2></div>',
        '  <div class="panel-body">',
        '    <p>No active public volumes are open for abstract submission yet.</p>',
        '    <p class="muted">Volume Editors: Click <strong>Editor / Author Sign In</strong> above, then open <strong>Books &amp; Co-Editors</strong> to publish your first edited volume.</p>',
        '  </div>',
        '</div>'
      ].join("");
      return;
    }

    const opts = booksList.map(function (b) {
      return '<option value="' + esc(b.bookCode) + '">' + esc(b.bookCode + " — " + b.title) + (b.abstractDeadline ? " (Abstract Due: " + esc(b.abstractDeadline) + ")" : "") + '</option>';
    }).join("");

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Submit a Chapter Abstract Proposal</h2><span class="badge badge-inverted">CALL FOR CHAPTERS</span></div>',
      '  <div class="panel-body">',
      '    <form id="publicAbstractForm">',
      '      <div class="field"><label>Target Edited Volume *</label><select id="subBookCode" required>' + opts + '</select></div>',
      '      <div class="form-grid">',
      '        <div class="field"><label>Corresponding Author Full Name *</label><input type="text" id="subName" required></div>',
      '        <div class="field"><label>Corresponding Author Email *</label><input type="email" id="subEmail" required></div>',
      '        <div class="field"><label>Primary Institutional Affiliation *</label><input type="text" id="subAffil" required></div>',
      '        <div class="field"><label>Co-Authors (Name, Affiliation, Email — semicolon-separated)</label><input type="text" id="subCoAuthors" placeholder="Dr. A. Smith (Durham, a.smith@...); ..."></div>',
      '      </div>',
      '      <div class="field"><label>Proposed Chapter Title *</label><input type="text" id="subTitle" required></div>',
      '      <div class="field"><label>Chapter Abstract (250–500 words recommended) *</label><textarea id="subAbstract" rows="7" required></textarea></div>',
      '      <div class="field"><label>Keywords (3–6 keywords, semicolon-separated)</label><input type="text" id="subKeywords"></div>',
      '      <div class="subcard">',
      '        <label style="display:flex;gap:0.5rem;align-items:flex-start;cursor:pointer;">',
      '          <input type="checkbox" id="subDeclOriginal" required style="margin-top:0.25rem;">',
      '          <span><strong>Originality Declaration:</strong> I confirm this proposal represents original scholarship not currently under review or published elsewhere, and all listed co-authors approve this submission.</span>',
      '        </label>',
      '      </div>',
      '      <button type="submit" class="btn btn-primary" id="subAbsBtn">Submit Chapter Abstract</button>',
      '    </form>',
      '  </div>',
      '</div>'
    ].join("\n");

    document.getElementById("publicAbstractForm").onsubmit = async function (e) {
      e.preventDefault();
      const btn = document.getElementById("subAbsBtn");
      btn.disabled = true;
      try {
        const res = await window.LEVMS_API.call("submitAbstract", {
          bookCode: document.getElementById("subBookCode").value,
          correspondingName: document.getElementById("subName").value,
          correspondingEmail: document.getElementById("subEmail").value,
          affiliation: document.getElementById("subAffil").value,
          coAuthors: document.getElementById("subCoAuthors").value,
          chapterTitle: document.getElementById("subTitle").value,
          abstractText: document.getElementById("subAbstract").value,
          keywords: document.getElementById("subKeywords").value,
          declarations: { originalityConfirmed: true }
        });
        e.target.reset();
        toast("Abstract submitted! Reference ID: " + res.submissionId + (res.emailWarning ? " (" + res.emailWarning + ")" : ""), 7000);
      } catch (err) {
        toast(err.message, 6000);
      } finally {
        btn.disabled = false;
      }
    };
  }

  // ---- 3. ABSTRACTS, EXCEL IMPORTER & TWO-TIER SCREENING ----
  function renderAbstractsView(container) {
    const importBtnHtml = isAdminOrLead()
      ? '<button class="btn btn-primary" id="openDirectInviteFromAbsBtn">+ Direct Invite Chapter</button> <button class="btn" id="openExcelImportBtn">Import Excel (.xlsx) Abstracts</button>'
      : '';

    const q = (state.absSearch || "").toLowerCase().trim();
    const stFilter = state.absStatusFilter || "ALL";
    const filtered = state.abstracts.filter(function (a) {
      if (stFilter !== "ALL" && a.status !== stFilter) return false;
      if (!q) return true;
      const hay = [a.submissionId, a.chapterTitle, a.correspondingName, a.correspondingEmail, a.keywords].join(" ").toLowerCase();
      return hay.indexOf(q) !== -1;
    });

    const rowsHtml = filtered.length === 0
      ? '<tr><td colspan="6" class="muted">No abstracts match the current filter.</td></tr>'
      : filtered.map(function (a) {
          const origIdx = state.abstracts.indexOf(a);
          const coiBadge = a.hasConflict ? ' <span class="badge badge-red">COI Lock</span>' : '';
          const recCount = (a.coEditorReviews || []).length;
          return [
            '<tr>',
            '  <td class="mono"><strong>' + esc(a.submissionId) + '</strong><br><span class="muted">' + esc(a.bookCode) + '</span></td>',
            '  <td><strong>' + esc(a.chapterTitle) + '</strong>' + coiBadge + '<br><span class="muted">' + esc(a.keywords || "") + '</span></td>',
            '  <td>' + esc(a.correspondingName) + '<br><span class="mono muted">' + esc(a.correspondingEmail) + '</span></td>',
            '  <td>' + statusBadge(a.status) + '</td>',
            '  <td>' + (a.myBookRole === "AUTHOR" ? statusBadge(a.leadDecision) : ('<span class="muted">' + recCount + ' screen(s)</span><br>' + statusBadge(a.leadDecision))) + '</td>',
            '  <td><button class="btn btn-primary btn-sm" data-abs-idx="' + origIdx + '">' + (a.myBookRole === "AUTHOR" ? "View Details" : "Screen / Decide") + '</button></td>',
            '</tr>'
          ].join("");
        }).join("");

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header">',
      '    <h2 class="panel-title">Chapter Abstracts &amp; Two-Tier Screening</h2>',
      '    <div class="flex-row">' + importBtnHtml + '</div>',
      '  </div>',
      '  <div class="panel-body">',
      '    <div class="callout">',
      '      <strong>Workflow Guide:</strong> <em>Co-Editors</em> record screening recommendations. <em>Lead Editors</em> inspect all recommendations side-by-side, preview the decision email, and dispatch invitations.',
      '    </div>',
      '    <div class="filter-bar">',
      '      <input type="search" id="absSearchInput" placeholder="Search ID, title, author, or keyword..." value="' + esc(state.absSearch || "") + '">',
      '      <div class="flex-row">',
      '        <span class="muted">Status:</span>',
      '        <select id="absStatusSelect" style="width:auto;">',
      '          <option value="ALL"' + (stFilter === "ALL" ? " selected" : "") + '>All (' + state.abstracts.length + ')</option>',
      '          <option value="ABSTRACT_SUBMITTED"' + (stFilter === "ABSTRACT_SUBMITTED" ? " selected" : "") + '>Submitted</option>',
      '          <option value="UNDER_TRIAGE"' + (stFilter === "UNDER_TRIAGE" ? " selected" : "") + '>Under Triage</option>',
      '          <option value="INVITED_FULL_CHAPTER"' + (stFilter === "INVITED_FULL_CHAPTER" ? " selected" : "") + '>Invited Full Chapter</option>',
      '          <option value="INVITATION_WITHDRAWN"' + (stFilter === "INVITATION_WITHDRAWN" ? " selected" : "") + '>Invitation Withdrawn</option>',
      '          <option value="ABSTRACT_REJECTED"' + (stFilter === "ABSTRACT_REJECTED" ? " selected" : "") + '>Rejected</option>',
      '        </select>',
      '      </div>',
      '    </div>',
      '    <div class="table-wrap">',
      '      <table class="data-table">',
      '        <thead><tr><th>ID / Volume</th><th>Chapter Title &amp; Keywords</th><th>Corresponding Author</th><th>Status</th><th>Decision</th><th>Action</th></tr></thead>',
      '        <tbody>' + rowsHtml + '</tbody>',
      '      </table>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    const impBtn = document.getElementById("openExcelImportBtn");
    if (impBtn) impBtn.onclick = openExcelImporterModal;
    const dirAbsBtn = document.getElementById("openDirectInviteFromAbsBtn");
    if (dirAbsBtn) dirAbsBtn.onclick = openDirectInviteModal;

    document.getElementById("absSearchInput").oninput = function (e) {
      state.absSearch = e.target.value;
      renderAbstractsView(container);
      const input = document.getElementById("absSearchInput");
      input.focus();
      input.setSelectionRange(input.value.length, input.value.length);
    };
    document.getElementById("absStatusSelect").onchange = function (e) {
      state.absStatusFilter = e.target.value;
      renderAbstractsView(container);
    };

    Array.from(container.querySelectorAll("[data-abs-idx]")).forEach(function (btn) {
      btn.onclick = function () {
        openAbstractTriageModal(state.abstracts[Number(btn.getAttribute("data-abs-idx"))]);
      };
    });
  }

  function openExcelImporterModal() {
    if (!state.books.length) {
      toast("Please create an Edited Volume under 'Books & Co-Editors' before importing abstracts.");
      return;
    }
    const bookOpts = state.books.map(function (b) {
      const sel = b.bookCode === state.selectedBookCode ? " selected" : "";
      return '<option value="' + esc(b.bookCode) + '"' + sel + '>' + esc(b.bookCode + " — " + b.title) + '</option>';
    }).join("");

    openModal("Batch Import Abstracts from Excel (.xlsx) — Approach B", [
      '<div class="callout">',
      '  <strong>Standardized Template Coordination:</strong> Use <a href="./templates/LEVMS_Abstract_Import_Template.xlsx" download style="color:#000;font-weight:700;">LEVMS_Abstract_Import_Template.xlsx</a>. Anchor columns (<code>CorrespondingName</code>, <code>CorrespondingEmail</code>, <code>ChapterTitle</code>, <code>AbstractText</code>, etc.) map automatically; any extra columns are preserved inside <code>CustomFields</code>!',
      '</div>',
      '<div class="form-grid">',
      '  <div class="field"><label>Target Edited Volume</label><select id="impBookCode">' + bookOpts + '</select></div>',
      '  <div class="field"><label>Select .xlsx File</label><input type="file" id="impExcelFile" accept=".xlsx,.xls"></div>',
      '</div>',
      '<div id="excelPreviewArea" class="mt-1"></div>'
    ].join(""));

    document.getElementById("impExcelFile").onchange = async function (e) {
      const file = e.target.files[0];
      const previewEl = document.getElementById("excelPreviewArea");
      if (!file) return;
      try {
        const parsed = await window.LEVMS_EXCEL.parseExcelFile(file);
        state.excelPreview = parsed;

        const sampleRows = parsed.validRows.slice(0, 8).map(function (r) {
          const extraKeys = Object.keys(r.customFields || {});
          return '<tr><td class="mono">' + esc(r.submissionId || "(Auto)") + '</td><td>' + esc(r.correspondingName) + '<br><span class="mono muted">' + esc(r.correspondingEmail) + '</span></td><td><strong>' + esc(r.chapterTitle) + '</strong></td><td class="mono">' + esc(extraKeys.join(", ") || "—") + '</td></tr>';
        }).join("");

        previewEl.innerHTML = [
          '<div class="subcard">',
          '  <strong>Worksheet Read:</strong> <code>' + esc(parsed.sheetName) + '</code> &mdash; ',
          '  <span class="badge badge-inverted">' + parsed.validRows.length + ' Valid Row(s)</span> ',
          '  <span class="badge">' + parsed.skippedRows.length + ' Skipped Row(s)</span>',
          '</div>',
          parsed.validRows.length > 0
            ? '<div class="table-wrap mb-1"><table class="data-table"><thead><tr><th>ID</th><th>Author</th><th>Chapter Title</th><th>Custom Columns</th></tr></thead><tbody>' + sampleRows + '</tbody></table></div>' +
              '<button class="btn btn-primary" id="confirmExcelImportBtn">Import All ' + parsed.validRows.length + ' Valid Abstracts Now</button>'
            : '<p class="muted">No valid rows detected. Check that CorrespondingEmail, ChapterTitle, and AbstractText are filled in.</p>'
        ].join("");

        const confirmBtn = document.getElementById("confirmExcelImportBtn");
        if (confirmBtn) {
          confirmBtn.onclick = async function () {
            confirmBtn.disabled = true;
            try {
              const targetBook = document.getElementById("impBookCode").value;
              const res = await window.LEVMS_API.call("batchImportAbstracts", {
                bookCode: targetBook,
                rows: parsed.validRows
              });
              state.selectedBookCode = targetBook;
              closeModal();
              await loadTabContent("abstracts");
              renderAll();
              toast("Imported " + res.importedCount + " abstract(s) into " + targetBook + ".");
            } catch (err) {
              toast(err.message, 6000);
              confirmBtn.disabled = false;
            }
          };
        }
      } catch (err) {
        previewEl.innerHTML = '<div class="callout">' + esc(err.message) + '</div>';
      }
    };
  }

  function openAbstractTriageModal(a) {
    const customPairs = Object.keys(a.customFields || {}).map(function (k) {
      return '<span class="badge">' + esc(k) + ': ' + esc(a.customFields[k]) + '</span>';
    }).join(" ");

    let editorialHtml = "";

    if (a.hasConflict) {
      editorialHtml = '<div class="coi-banner">AUTHOR CONFLICT OF INTEREST LOCK: You are listed as an author/co-author on this chapter. Screening deliberations and decision controls are hidden.</div>';
    } else if (a.myBookRole === "CO_EDITOR" || a.myBookRole === "LEAD_EDITOR") {
      const existingScreenings = (a.coEditorReviews || []).length === 0
        ? '<p class="muted">No Co-Editor screening recommendations recorded yet.</p>'
        : '<div class="table-wrap mb-1"><table class="data-table"><thead><tr><th>Editor</th><th>Recommendation</th><th>Framing / Screening Notes</th></tr></thead><tbody>' +
          a.coEditorReviews.map(function (r) {
            return '<tr><td>' + esc(r.reviewerName) + '</td><td><span class="badge">' + esc(r.recommendation) + '</span></td><td>' + esc(r.comment || "—") + '</td></tr>';
          }).join("") + '</tbody></table></div>';

      const coEditorForm = [
        '<div class="subcard">',
        '  <strong>Step A: Record Co-Editor Screening Recommendation</strong>',
        '  <div class="form-grid mt-1">',
        '    <div class="field"><label>Screening Recommendation</label>',
        '      <select id="coEdRecSelect">',
        '        <option value="RECOMMEND_INVITE">RECOMMEND INVITE (FULL CHAPTER)</option>',
        '        <option value="RECOMMEND_INVITE_FRAMING">RECOMMEND INVITE WITH FRAMING SUGGESTIONS</option>',
        '        <option value="RECOMMEND_REJECT">RECOMMEND REJECT</option>',
        '      </select>',
        '    </div>',
        '  </div>',
        '  <div class="field"><label>Screening Rationale / Framing Suggestions for Author</label><textarea id="coEdRecComment" placeholder="Note strengths, fit with volume, or specific framing adjustments needed..."></textarea></div>',
        '  <button type="button" class="btn" id="saveCoEdRecBtn">Save Screening Recommendation</button>',
        '</div>'
      ].join("");

      const hasCoAuthorMail = extractEmailsJs(a.coAuthors).length > 0;
      const canWithdrawAbsInvite = (a.myBookRole === "LEAD_EDITOR" && a.status === "INVITED_FULL_CHAPTER");
      const leadDecisionForm = a.myBookRole === "LEAD_EDITOR"
        ? [
            '<div class="subcard" style="border-width:2px;">',
            '  <strong>Step B: Lead Editor Final Decision &amp; Semi-Automated Email Dispatch</strong>',
            '  <div class="field mt-1"><label>Final Editorial Decision</label>',
            '    <select id="leadDecSelect">',
            '      <option value="INVITED"' + (a.leadDecision === "INVITED" ? " selected" : "") + '>INVITE FULL CHAPTER</option>',
            '      <option value="INVITED_WITH_FRAMING"' + (a.leadDecision === "INVITED_WITH_FRAMING" ? " selected" : "") + '>INVITE FULL CHAPTER WITH FRAMING SUGGESTIONS</option>',
            '      <option value="REJECTED"' + (a.leadDecision === "REJECTED" ? " selected" : "") + '>REJECT ABSTRACT</option>',
            '    </select>',
            '  </div>',
            '  <div class="field"><label>Editorial Comments / Framing Guidance (Injected into {{EDITOR_COMMENTS}})</label>',
            '    <textarea id="leadDecComment" placeholder="Synthesize feedback or framing guidance for the author...">' + esc(a.leadComment) + '</textarea>',
            '  </div>',
            renderCcControlsHtml("leadAbs", true, hasCoAuthorMail),
            '  <div class="callout" id="liveEmailPreviewBox" style="white-space:pre-wrap;font-family:var(--font-mono);font-size:0.78rem;"></div>',
            '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.75rem;">',
            '    <input type="checkbox" id="leadSendEmailChk" checked> <span>Dispatch official decision email automatically via Gmail (uses book Sender Name)</span>',
            '  </label>',
            '  <div class="flex-row" style="justify-content:space-between;">',
            '    <button type="button" class="btn btn-primary" id="saveLeadDecBtn">Record Final Decision</button>',
            canWithdrawAbsInvite
              ? '    <button type="button" class="btn" id="withdrawAbsInviteBtn" style="border-color:#b91c1c;color:#b91c1c;">Withdraw Chapter Invitation...</button>'
              : '',
            '  </div>',
            '</div>'
          ].join("")
        : '<p class="muted"><em>Note: As Co-Editor, your screening recommendation above will be visible to the Lead Editor for final decision.</em></p>';

      editorialHtml = '<hr style="border:0;border-top:2px solid #000;margin:1rem 0;">' +
        '<h4>Recorded Co-Editor Screenings</h4>' + existingScreenings + coEditorForm + leadDecisionForm;
    } else {
      editorialHtml = [
        '<div class="subcard">',
        '  <strong>Editorial Screening Status:</strong> <span class="badge">' + esc(a.status) + '</span><br>',
        '  <div class="mt-1"><strong>Editorial Feedback / Notes:</strong><br>' + esc(a.leadComment || "Pending editorial screening.") + '</div>',
        '</div>'
      ].join("");
    }

    openModal(esc(a.submissionId + " — " + a.chapterTitle), [
      '<div class="mb-1"><strong>Author:</strong> ' + esc(a.correspondingName) + ' (' + esc(a.affiliation || "No affiliation") + ') &lt;' + esc(a.correspondingEmail) + '&gt;</div>',
      a.coAuthors ? '<div class="mb-1"><strong>Co-Authors:</strong> ' + esc(a.coAuthors) + '</div>' : '',
      customPairs ? '<div class="mb-1">' + customPairs + '</div>' : '',
      '<div class="subcard" style="white-space:pre-wrap;">' + esc(a.abstractText) + '</div>',
      editorialHtml
    ].join(""));

    const coBtn = document.getElementById("saveCoEdRecBtn");
    if (coBtn) {
      coBtn.onclick = function () {
        withBtnBusy(coBtn, "Saving...", async function () {
        try {
          await window.LEVMS_API.call("submitCoEditorAbstractReview", {
            abstractId: a.abstractId,
            recommendation: document.getElementById("coEdRecSelect").value,
            comment: document.getElementById("coEdRecComment").value
          });
          closeModal();
          await loadTabContent("abstracts");
          renderAll();
          toast("Co-Editor screening saved.");
        } catch (err) {
          toast(err.message);
        }
        });
      };
    }

    const leadSelect = document.getElementById("leadDecSelect");
    const leadCommentEl = document.getElementById("leadDecComment");
    const previewBox = document.getElementById("liveEmailPreviewBox");
    if (leadSelect && leadCommentEl && previewBox) {
      const updatePreview = function () {
        const dec = leadSelect.value;
        const comments = leadCommentEl.value.trim() || "(No additional comments entered)";
        const baseUrl = ((state.systemHealth && state.systemHealth.frontendUrl) || window.location.href.split("?")[0]).replace(/\/?$/, "/");
        const linkPreview = dec === "REJECTED"
          ? baseUrl
          : (baseUrl + "?authorToken=<one-click-author-token>");
        const ccList = resolvePreviewCcList("leadAbs", a.correspondingEmail, a.bookCode, a.coAuthors, true);
        previewBox.textContent =
          "LIVE EMAIL PREVIEW (" + dec + "):\n" +
          "To: " + a.correspondingName + " <" + a.correspondingEmail + ">\n" +
          (ccList.length ? "CC: " + ccList.join(", ") + "\n" : "CC: (None)\n") +
          "Chapter: " + a.chapterTitle + " (" + a.submissionId + ")\n" +
          "Inserted {{EDITOR_COMMENTS}}:\n" + comments + "\n" +
          "Inserted {{ACTION_URL}} (One-Click Submission): " + linkPreview;
      };
      leadSelect.onchange = updatePreview;
      leadCommentEl.oninput = updatePreview;
      ["leadAbsCcEmails", "leadAbsCcCoAuthors", "leadAbsCcBookTeam"].forEach(function (cid) {
        const el = document.getElementById(cid);
        if (el) { el.oninput = updatePreview; el.onchange = updatePreview; }
      });
      updatePreview();

      document.getElementById("saveLeadDecBtn").onclick = function (e) {
        withBtnBusy(e.currentTarget, "Saving & sending...", async function () {
        try {
          const ccData = collectCcPayload("leadAbs", true);
          const res = await window.LEVMS_API.call("submitLeadAbstractDecision", Object.assign({
            abstractId: a.abstractId,
            decision: leadSelect.value,
            leadComment: leadCommentEl.value,
            sendEmail: document.getElementById("leadSendEmailChk").checked
          }, ccData));
          closeModal();
          await Promise.all([loadTabContent("abstracts"), loadTabContent("manuscripts")]);
          renderAll();
          toast("Decision saved (" + res.status + ")." + (res.ccSent ? " CC: " + res.ccSent + "." : "") + (res.emailWarning ? " Note: " + res.emailWarning : ""));
        } catch (err) {
          toast(err.message, 6000);
        }
        });
      };

      const withdrawAbsBtn = document.getElementById("withdrawAbsInviteBtn");
      if (withdrawAbsBtn) {
        withdrawAbsBtn.onclick = function () {
          openWithdrawChapterModal({
            abstractId: a.abstractId,
            manuscriptId: "",
            bookCode: a.bookCode,
            submissionId: a.submissionId,
            chapterTitle: a.chapterTitle,
            correspondingEmail: a.correspondingEmail,
            coAuthors: a.coAuthors || ""
          });
        };
      }
    }
  }

  // ---- 4. MANUSCRIPTS, MULTI-FILE SUBMISSIONS & SELECTIVE PEER REVIEW ----
  function renderManuscriptsView(container) {
    const q = (state.msSearch || "").toLowerCase().trim();
    const filtered = state.manuscripts.filter(function (m) {
      if (!q) return true;
      return [m.submissionId, m.chapterTitle, m.correspondingEmail, m.status].join(" ").toLowerCase().indexOf(q) !== -1;
    });

    const rowsHtml = filtered.length === 0
      ? '<tr><td colspan="6" class="muted">No invited full-chapter manuscripts match the current view.</td></tr>'
      : filtered.map(function (m) {
          const origIdx = state.manuscripts.indexOf(m);
          const coi = m.hasConflict ? ' <span class="badge badge-red">COI Lock</span>' : '';
          const fileCount = (m.activeFiles || []).length;
          const fileSummary = fileCount > 0
            ? fileCount + ' active file(s) &middot; ' + esc(m.currentVersionLabel)
            : 'Awaiting author upload';
          return [
            '<tr>',
            '  <td class="mono"><strong>' + esc(m.submissionId) + '</strong><br><span class="muted">' + esc(m.bookCode) + ' &middot; R' + esc(m.currentRound) + '</span></td>',
            '  <td><strong>' + esc(m.chapterTitle) + '</strong>' + coi + '<br><span class="muted">' + fileSummary + '</span></td>',
            '  <td>' + esc(m.correspondingEmail) + '</td>',
            '  <td>' + statusBadge(m.status) + '</td>',
            '  <td>' + (m.reviews ? m.reviews.length : 0) + ' reviewer(s)</td>',
            '  <td><button class="btn btn-primary btn-sm" data-ms-idx="' + origIdx + '">Open Workspace</button></td>',
            '</tr>'
          ].join("");
        }).join("");

    const directInvBtnHtml = isAdminOrLead()
      ? '<button class="btn btn-primary" id="openDirectInviteBtn">+ Direct Invite Chapter</button>'
      : '';

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Invited Full Chapters &amp; Double-Blind Peer Review</h2><div class="flex-row">' + directInvBtnHtml + '</div></div>',
      '  <div class="panel-body">',
      '    <div class="filter-bar">',
      '      <input type="search" id="msSearchInput" placeholder="Search chapter ID, title, or author..." value="' + esc(state.msSearch || "") + '">',
      '      <span class="muted">Authors can upload separate Anonymous Manuscripts &amp; Title Pages; Editors choose exact files per reviewer.</span>',
      '    </div>',
      '    <div class="table-wrap">',
      '      <table class="data-table">',
      '        <thead><tr><th>ID / Round</th><th>Chapter Title &amp; Files</th><th>Corresponding Author</th><th>Status</th><th>Reviews</th><th>Action</th></tr></thead>',
      '        <tbody>' + rowsHtml + '</tbody>',
      '      </table>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    document.getElementById("msSearchInput").oninput = function (e) {
      state.msSearch = e.target.value;
      renderManuscriptsView(container);
      const inp = document.getElementById("msSearchInput");
      inp.focus();
      inp.setSelectionRange(inp.value.length, inp.value.length);
    };

    const dirBtn = document.getElementById("openDirectInviteBtn");
    if (dirBtn) dirBtn.onclick = openDirectInviteModal;

    Array.from(container.querySelectorAll("[data-ms-idx]")).forEach(function (btn) {
      btn.onclick = function () {
        openManuscriptModal(state.manuscripts[Number(btn.getAttribute("data-ms-idx"))]);
      };
    });
  }

  function openDirectInviteModal() {
    const leadBooks = (state.books || []).filter(function (b) { return b.myBookRole === "LEAD_EDITOR"; });
    if (!leadBooks.length) {
      toast("Only a Lead Editor or Admin of an active volume can send direct chapter invitations. Create a volume under 'Books & Co-Editors' first.");
      return;
    }
    const bookOpts = leadBooks.map(function (b) {
      const sel = b.bookCode === state.selectedBookCode ? " selected" : "";
      return '<option value="' + esc(b.bookCode) + '"' + sel + '>' + esc(b.bookCode + " — " + b.title) + '</option>';
    }).join("");

    const defaultBook = leadBooks.find(function (b) { return b.bookCode === state.selectedBookCode; }) || leadBooks[0];

    openModal("Direct Full-Chapter Invitation (Bypass Abstract Screening)", [
      '<div class="callout">',
      '  <strong>Direct Commissioned Contribution:</strong> Creates an invited chapter record and <code>AWAITING_MANUSCRIPT</code> upload slot immediately, and dispatches a one-click submission link (<code>?authorToken=...</code>) to the author (plus any CC recipients).',
      '</div>',
      '<form id="directInviteForm">',
      '  <div class="form-grid">',
      '    <div class="field"><label>Target Edited Volume *</label><select id="dirBookCode" required>' + bookOpts + '</select></div>',
      '    <div class="field"><label>Custom Chapter ID (Optional — e.g., LTI2027-Ch03)</label><input type="text" id="dirCustomSubId" placeholder="Leave blank for auto SUB-001"></div>',
      '    <div class="field"><label>Corresponding Author Full Name *</label><input type="text" id="dirName" required placeholder="Dr. Ngo Duc Huy"></div>',
      '    <div class="field"><label>Corresponding Author Email *</label><input type="email" id="dirEmail" required placeholder="author@university.edu"></div>',
      '    <div class="field"><label>Affiliation</label><input type="text" id="dirAffil" placeholder="University / Institution"></div>',
      '    <div class="field"><label>Full Chapter Deadline</label><input type="date" id="dirDeadline" value="' + esc(toIsoDateForInput(defaultBook.manuscriptDeadline)) + '"></div>',
      '  </div>',
      '  <div class="field"><label>Co-Authors (Optional — include emails if you wish to auto-CC them)</label><input type="text" id="dirCoAuthors" placeholder="Dr. B. Tran (b.tran@uni.edu); ..."></div>',
      '  <div class="field"><label>Invited Chapter Title *</label><input type="text" id="dirTitle" required placeholder="Working or commissioned chapter title"></div>',
      '  <div class="field"><label>Brief Topic Summary / Abstract Note (Optional — stored for reviewer context)</label><textarea id="dirAbstract" rows="3" placeholder="Optional chapter scope summary (visible to peer reviewers once manuscript is assigned)..."></textarea></div>',
      '  <div class="field"><label>Editorial Framing Guidance / Personal Invitation Note (Injected into {{EDITOR_COMMENTS}})</label><textarea id="dirComments" rows="3" placeholder="Optional invitation note or framing suggestions..."></textarea></div>',
      renderCcControlsHtml("dirInv", true, false),
      '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.85rem;">',
      '    <input type="checkbox" id="dirSendEmailChk" checked> <span>Send official invitation email with One-Click Upload Link immediately</span>',
      '  </label>',
      '  <button type="submit" class="btn btn-primary">Create Slot &amp; Send Direct Invitation</button>',
      '</form>'
    ].join(""));

    document.getElementById("dirBookCode").onchange = function (e) {
      const bk = getBookByCode(e.target.value);
      if (bk && bk.manuscriptDeadline) {
        document.getElementById("dirDeadline").value = toIsoDateForInput(bk.manuscriptDeadline);
      }
    };

    document.getElementById("directInviteForm").onsubmit = function (e) {
      e.preventDefault();
      const submitBtn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(submitBtn, "Inviting author...", async function () {
        try {
          const targetBook = document.getElementById("dirBookCode").value;
          const ccData = collectCcPayload("dirInv", true);
          const res = await window.LEVMS_API.call("directInviteChapter", Object.assign({
            bookCode: targetBook,
            customSubmissionId: document.getElementById("dirCustomSubId").value.trim(),
            correspondingName: document.getElementById("dirName").value.trim(),
            correspondingEmail: document.getElementById("dirEmail").value.trim(),
            affiliation: document.getElementById("dirAffil").value.trim(),
            deadlineDate: document.getElementById("dirDeadline").value,
            coAuthors: document.getElementById("dirCoAuthors").value.trim(),
            chapterTitle: document.getElementById("dirTitle").value.trim(),
            abstractText: document.getElementById("dirAbstract").value.trim(),
            editorComments: document.getElementById("dirComments").value.trim(),
            sendEmail: document.getElementById("dirSendEmailChk").checked
          }, ccData));
          state.selectedBookCode = targetBook;
          state.activeTab = "manuscripts";
          closeModal();
          await Promise.all([loadTabContent("manuscripts"), loadTabContent("abstracts")]);
          renderAll();
          toast("Direct invitation created (" + res.submissionId + ")!" + (res.ccSent ? " CC: " + res.ccSent + "." : "") + (res.emailWarning ? " (" + res.emailWarning + ")" : ""), 7000);
        } catch (err) {
          toast(err.message, 6500);
        }
      });
    };
  }

  function openWithdrawChapterModal(target) {
    const hasCoMail = extractEmailsJs(target.coAuthors).length > 0;
    openModal("Withdraw Chapter Invitation — " + esc(target.submissionId), [
      '<div class="coi-banner" style="margin-bottom:0.85rem;">',
      '  <strong>Confirm Chapter Invitation Withdrawal:</strong> This immediately revokes the author&rsquo;s one-click upload link (and any pending reviewer links) and marks <strong>' + esc(target.submissionId + " — " + target.chapterTitle) + '</strong> as <code>INVITATION WITHDRAWN</code>.',
      '</div>',
      '<form id="withdrawChapterForm">',
      '  <div class="field"><label>Editorial Reason / Courtesy Note to Author ({{EDITOR_COMMENTS}})</label>',
      '    <textarea id="wdChapReason" rows="3" placeholder="Explain briefly why the invitation or slot is being closed (e.g., passed volume deadline, author withdrawal request, scope change)..."></textarea>',
      '  </div>',
      renderCcControlsHtml("wdChap", true, hasCoMail),
      '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.85rem;">',
      '    <input type="checkbox" id="wdChapSendEmail" checked> <span>Send courtesy withdrawal notification email to ' + esc(target.correspondingEmail) + '</span>',
      '  </label>',
      '  <div class="flex-row">',
      '    <button type="submit" class="btn btn-primary" style="background:#b91c1c;border-color:#b91c1c;">Confirm &amp; Withdraw Chapter Invitation</button>',
      '    <button type="button" class="btn" id="wdChapCancelBtn">Cancel</button>',
      '  </div>',
      '</form>'
    ].join(""));

    document.getElementById("wdChapCancelBtn").onclick = closeModal;
    document.getElementById("withdrawChapterForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Withdrawing...", async function () {
        try {
          const ccData = collectCcPayload("wdChap", true);
          const res = await window.LEVMS_API.call("withdrawChapterInvitation", Object.assign({
            manuscriptId: target.manuscriptId || "",
            abstractId: target.abstractId || "",
            reason: document.getElementById("wdChapReason").value.trim(),
            sendEmail: document.getElementById("wdChapSendEmail").checked
          }, ccData));
          closeModal();
          await Promise.all([loadTabContent("manuscripts"), loadTabContent("abstracts")]);
          renderAll();
          toast("Chapter invitation withdrawn (" + target.submissionId + ")." + (res.emailWarning ? " (" + res.emailWarning + ")" : ""), 6500);
        } catch (err) {
          toast(err.message, 6500);
        }
      });
    };
  }

  function openWithdrawReviewerModal(msObj, revObj) {
    openModal("Withdraw Peer Reviewer Invitation — " + esc(revObj.reviewerName), [
      '<div class="callout">',
      '  <strong>Revoke Reviewer Access:</strong> Immediately deactivates <strong>' + esc(revObj.reviewerName) + '</strong>&rsquo;s (<code>' + esc(revObj.reviewerEmail) + '</code>) one-click review link for <strong>' + esc(msObj.submissionId) + '</strong> and marks the assignment <code>WITHDRAWN</code>.',
      '</div>',
      '<form id="withdrawReviewerForm">',
      '  <div class="field"><label>Optional Courtesy Note to Reviewer ({{EDITOR_COMMENTS}})</label>',
      '    <textarea id="wdRevReason" rows="3">We have reached the required number of completed reviews for this round, so you no longer need to complete this review. Thank you sincerely for your willingness to help.</textarea>',
      '  </div>',
      renderCcControlsHtml("wdRev", false, false),
      '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.85rem;">',
      '    <input type="checkbox" id="wdRevSendEmail" checked> <span>Send courtesy notification email to reviewer (' + esc(revObj.reviewerEmail) + ')</span>',
      '  </label>',
      '  <div class="flex-row">',
      '    <button type="submit" class="btn btn-primary" style="background:#b91c1c;border-color:#b91c1c;">Withdraw Reviewer Invitation</button>',
      '    <button type="button" class="btn" id="wdRevCancelBtn">Back to Chapter</button>',
      '  </div>',
      '</form>'
    ].join(""));

    document.getElementById("wdRevCancelBtn").onclick = function () { openManuscriptModal(msObj); };
    document.getElementById("withdrawReviewerForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Withdrawing...", async function () {
        try {
          const ccData = collectCcPayload("wdRev", false);
          const res = await window.LEVMS_API.call("withdrawReviewerInvite", Object.assign({
            reviewId: revObj.reviewId,
            reason: document.getElementById("wdRevReason").value.trim(),
            sendEmail: document.getElementById("wdRevSendEmail").checked
          }, ccData));
          await loadTabContent("manuscripts");
          renderAll();
          const refreshed = state.manuscripts.find(function (x) { return x.manuscriptId === msObj.manuscriptId; });
          if (refreshed) openManuscriptModal(refreshed);
          else closeModal();
          toast("Withdrew reviewer invitation for " + revObj.reviewerName + "." + (res.emailWarning ? " (" + res.emailWarning + ")" : ""));
        } catch (err) {
          toast(err.message, 6500);
        }
      });
    };
  }

  function openManuscriptModal(m) {
    const isAuthor = state.user && state.user.email === String(m.correspondingEmail).toLowerCase();
    const activeFiles = m.activeFiles || [];

    const filesSectionHtml = activeFiles.length === 0
      ? '<div class="subcard"><span class="badge badge-outline">No submission files uploaded yet</span></div>'
      : '<div class="subcard"><strong>Current Submission Package (Round ' + esc(m.currentRound) + ')</strong><div class="file-list-grid mt-1">' +
        activeFiles.map(function (f) {
          const visBadge = f.confidential
            ? '<span class="badge badge-lock">Editor-Only (Never sent to reviewers)</span>'
            : '<span class="badge badge-blue">Reviewable (' + esc(f.versionLabel) + ')</span>';
          return [
            '<div class="file-card">',
            '  <div><strong>' + esc(f.categoryLabel) + '</strong><br>' + visBadge + ' <span class="mono muted">' + esc(f.fileName) + '</span></div>',
            '  <button type="button" class="btn btn-sm" data-dl-fileid="' + esc(f.fileId) + '">Download</button>',
            '</div>'
          ].join("");
        }).join("") + '</div></div>';

    const hasAnonAlready = activeFiles.some(function (f) {
      return f.category === "ANONYMOUS_MANUSCRIPT" && Number(f.round) === Number(m.currentRound);
    });

    const uploadCard = (isAuthor && m.status !== "INVITATION_WITHDRAWN")
      ? [
          '<div class="subcard">',
          '  <strong>Upload Submission Files (Round ' + esc(m.currentRound) + ')</strong>',
          '  <p class="muted" style="margin:0.3rem 0 0.75rem 0;">Upload your anonymized chapter and separate editor-only Title Page. Any non-confidential <code>.docx</code> is automatically scrubbed of author XML metadata in your browser.</p>',
          '  <div class="upload-grid">',
          '    <div class="upload-slot">',
          '      <label><strong>1. Anonymous Manuscript (.docx) ' + (hasAnonAlready ? '(Replace)' : '*') + '</strong></label>',
          '      <div class="muted mb-1">Auto-scrubbed in browser; eligible for peer reviewers.</div>',
          '      <input type="file" id="upAnonDocx" accept=".docx">',
          '    </div>',
          '    <div class="upload-slot confidential">',
          '      <label><strong>2. Title Page &amp; Author Bios (.docx / .pdf)</strong></label>',
          '      <div class="muted mb-1">Locked to Editors only — blocked from reviewers.</div>',
          '      <input type="file" id="upTitlePage" accept=".docx,.pdf">',
          '    </div>',
          '    <div class="upload-slot">',
          '      <label><strong>3. Figures, Tables &amp; Appendices</strong></label>',
          '      <div class="muted mb-1">Optional (.docx, .pdf, .xlsx, .png, .zip) — ensure anonymized.</div>',
          '      <input type="file" id="upFigures" accept=".docx,.pdf,.xlsx,.csv,.png,.jpg,.zip">',
          '    </div>',
          '    <div class="upload-slot">',
          '      <label><strong>4. Anonymized Response to Reviewers</strong></label>',
          '      <div class="muted mb-1">For Round 2+ revisions (.docx / .pdf) — shared with reviewers.</div>',
          '      <input type="file" id="upResponseLetter" accept=".docx,.pdf">',
          '    </div>',
          '  </div>',
          '  <div class="field"><label><input type="checkbox" id="declBlind" checked> I confirm the Anonymous Manuscript, Figures, and Response Letter contain no author names or identifying metadata in the text.</label></div>',
          '  <div class="field"><label><input type="checkbox" id="declEthics" checked> I confirm institutional ethics approval and third-party copyright permissions where applicable.</label></div>',
          '  <div class="field"><label>Generative AI Disclosure (Optional)</label><input type="text" id="declAiNote" value="' + esc((m.declarations && m.declarations.aiDisclosure) || "") + '" placeholder="None used, or describe language-editing/tooling disclosure..."></div>',
          '  <button class="btn btn-primary" id="uploadPackageBtn">Scrub &amp; Upload Selected File(s)</button>',
          '</div>'
        ].join("")
      : "";

    let reviewAdminHtml = "";
    if (m.hasConflict) {
      reviewAdminHtml = '<div class="coi-banner mt-1">CONFLICT OF INTEREST LOCK: Reviewer identities, confidential comments, and editorial controls are hidden on your own submission.</div>';
    } else if (m.myBookRole === "LEAD_EDITOR" || m.myBookRole === "CO_EDITOR") {
      const reviewableFiles = activeFiles.filter(function (f) { return !f.confidential; });

      const revRows = (m.reviews || []).length === 0
        ? '<p class="muted">No peer reviewers invited yet.</p>'
        : '<div class="table-wrap mb-1"><table class="data-table"><thead><tr><th>Reviewer</th><th>Status &amp; Shared Files</th><th>Recommendation</th><th>Comments (Author / Confidential)</th></tr></thead><tbody>' +
          m.reviews.map(function (r, rIdx) {
            const isRevActive = (r.status !== "WITHDRAWN" && r.status !== "DECLINED_INVITE");
            const canWithdrawRev = (r.status !== "COMPLETED" && r.status !== "WITHDRAWN");
            const sharedIds = r.sharedFileIds || [];
            const fileToggles = !isRevActive
              ? '<span class="muted">Access closed</span>'
              : (reviewableFiles.length === 0
                  ? '<span class="muted">No reviewable files uploaded</span>'
                  : reviewableFiles.map(function (f) {
                      const chk = sharedIds.indexOf(f.fileId) !== -1 ? " checked" : "";
                      return '<label style="display:block;font-size:0.79rem;margin-top:0.2rem;"><input type="checkbox" data-rev-share="' + esc(r.reviewId) + '" value="' + esc(f.fileId) + '"' + chk + '> ' + esc(f.categoryLabel) + ' (' + esc(f.versionLabel) + ')</label>';
                    }).join("") +
                    '<button type="button" class="btn btn-sm mt-1" data-save-rev-files="' + esc(r.reviewId) + '">Update Shared Files</button>');

            const withdrawBtnHtml = canWithdrawRev
              ? '<div class="mt-1"><button type="button" class="btn btn-sm" style="border-color:#b91c1c;color:#b91c1c;" data-withdraw-rev-idx="' + rIdx + '">Withdraw Invite</button></div>'
              : '';

            return '<tr><td><strong>' + esc(r.reviewerName) + '</strong><br><span class="mono muted">' + esc(r.reviewerEmail) + '</span>' + (r.dueDate ? '<br><span class="muted">Due: ' + esc(r.dueDate) + '</span>' : '') + withdrawBtnHtml + '</td>' +
              '<td>R' + esc(r.round) + ' &middot; ' + statusBadge(r.status) + '<div class="mt-1">' + fileToggles + '</div></td>' +
              '<td>' + (r.recommendation ? statusBadge(r.recommendation) : "—") + '</td>' +
              '<td><strong>To Author:</strong> ' + esc(r.commentsToAuthor || "—") + '<br><strong>Confidential:</strong> ' + esc(r.confidentialComments || "—") + '</td></tr>';
          }).join("") + '</tbody></table></div>';

      const checklistHtml = activeFiles.length === 0
        ? '<div class="muted mb-1"><em>Note: Author has not uploaded files yet. You can still invite a reviewer and select shared files once uploaded.</em></div>'
        : '<div class="field"><label>Select Files to Release to This Reviewer</label>' +
          activeFiles.map(function (f) {
            if (f.confidential) {
              return '<div class="share-check-row" style="opacity:0.75;"><span><input type="checkbox" disabled> ' + esc(f.categoryLabel) + ' (<code>' + esc(f.fileName) + '</code>)</span><span class="badge badge-lock">Blocked — Editor Only</span></div>';
            }
            const defChk = f.defaultReviewerShare !== false ? " checked" : "";
            return '<label class="share-check-row" style="cursor:pointer;"><span><input type="checkbox" class="inv-share-chk" value="' + esc(f.fileId) + '"' + defChk + '> <strong>' + esc(f.categoryLabel) + '</strong> (<code>' + esc(f.fileName) + '</code>)</span><span class="badge badge-blue">Double-Blind Safe</span></label>';
          }).join("") + '</div>';

      const hasMsCoAuthorMail = extractEmailsJs(m.coAuthors).length > 0;

      const inviteForm = [
        '<div class="subcard">',
        '  <strong>Invite Double-Blind Peer Reviewer (Selective File Access + One-Click Link)</strong>',
        '  <div class="form-grid mt-1">',
        '    <div class="field"><label>Reviewer Full Name</label><input type="text" id="invRevName"></div>',
        '    <div class="field"><label>Reviewer Email</label><input type="email" id="invRevEmail"></div>',
        '    <div class="field"><label>Review Due Date</label><input type="date" id="invRevDue"></div>',
        '  </div>',
        checklistHtml,
        '  <div class="field"><label>Optional Personal Note ({{EDITOR_COMMENTS}})</label><input type="text" id="invRevNote" placeholder="Optional note included in invitation email..."></div>',
        renderCcControlsHtml("invRev", false, false),
        '  <button class="btn btn-primary" id="sendRevInviteBtn">Create One-Click Link &amp; Invite Reviewer</button>',
        '  <div id="generatedLinkBox" class="mt-1 mono"></div>',
        '</div>'
      ].join("");

      const decisionForm = m.myBookRole === "LEAD_EDITOR"
        ? [
            '<div class="subcard">',
            '  <strong>Lead Editor Round ' + esc(m.currentRound) + ' Decision</strong>',
            '  <div class="form-grid mt-1">',
            '    <div class="field"><label>Decision</label>',
            '      <select id="msDecSelect">',
            '        <option value="REVISION_REQUESTED">REQUEST REVISION (Opens Next Round)</option>',
            '        <option value="ACCEPTED">ACCEPT CHAPTER FOR PUBLICATION</option>',
            '        <option value="REJECTED">REJECT MANUSCRIPT</option>',
            '      </select>',
            '    </div>',
            '    <div class="field"><label>Revision / Production Deadline</label><input type="date" id="msNextDeadline" value="' + esc(toIsoDateForInput(m.deadlineDate)) + '"></div>',
            '  </div>',
            '  <div class="field"><label>Editorial Decision Letter / Synthesis ({{EDITOR_COMMENTS}})</label><textarea id="msEditorComments" placeholder="Summarize required revisions for the author..."></textarea></div>',
            renderCcControlsHtml("msDec", true, hasMsCoAuthorMail),
            '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.75rem;">',
            '    <input type="checkbox" id="msDecSendEmailChk" checked> <span>Send decision email automatically to author (and any CC recipients)</span>',
            '  </label>',
            '  <button class="btn btn-primary" id="saveMsDecisionBtn">Record Manuscript Decision &amp; Notify Author</button>',
            '</div>'
          ].join("")
        : "";

      const canWithdrawChapter = (m.myBookRole === "LEAD_EDITOR" && m.status !== "INVITATION_WITHDRAWN" && m.status !== "ACCEPTED");
      const authorOneClickCard = [
        '<div class="subcard">',
        '  <div class="flex-row" style="justify-content:space-between;">',
        '    <div><strong>Author Invitation &amp; One-Click Upload Link</strong><br><span class="muted">' +
             (m.status === "INVITATION_WITHDRAWN"
               ? 'This chapter invitation has been withdrawn (author upload token revoked).'
               : 'Direct upload workspace for ' + esc(m.correspondingEmail) + ' (no password or OTP required).') +
             '</span></div>',
        '    <div class="flex-row">',
        m.status !== "INVITATION_WITHDRAWN"
          ? '      <button type="button" class="btn btn-sm" id="showAuthorLinkBtn">Show / Copy Link</button> <button type="button" class="btn btn-sm" id="rotateAuthorLinkBtn" title="Invalidate previous link and generate a new token">Rotate Token</button>'
          : '',
        canWithdrawChapter
          ? '      <button type="button" class="btn btn-sm" id="withdrawChapterBtn" style="border-color:#b91c1c;color:#b91c1c;">Withdraw Chapter Invitation...</button>'
          : '',
        '    </div>',
        '  </div>',
        '  <div id="authorOneClickLinkBox" class="mt-1 mono"></div>',
        '</div>'
      ].join("");

      reviewAdminHtml = '<hr style="border:0;border-top:1px solid #e2e8f0;margin:1.2rem 0;">' + authorOneClickCard + '<h4>Peer Review &amp; Selective File Permissions</h4>' + revRows + inviteForm + decisionForm;
    } else if ((m.reviews || []).length > 0) {
      reviewAdminHtml = '<hr style="border:0;border-top:1px solid #e2e8f0;margin:1.2rem 0;"><h4>Anonymized Peer Reviewer Feedback</h4>' + m.reviews.map(function (r) {
        return '<div class="subcard"><strong>' + esc(r.reviewerName) + '</strong> ' + statusBadge(r.recommendation) + '<p style="white-space:pre-wrap;margin-bottom:0;">' + esc(r.commentsToAuthor) + '</p></div>';
      }).join("");
    }

    const latestDecisionHtml = (isAuthor && m.decisionHistory && m.decisionHistory.length > 0)
      ? '<div class="subcard"><strong>Editorial Decision Letters</strong>' +
        m.decisionHistory.map(function (d) {
          return '<div class="mt-1"><strong>Round ' + esc(d.round) + ':</strong> ' + statusBadge(d.decision) +
            (d.editorComments ? '<p style="white-space:pre-wrap;margin:0.35rem 0 0 0;">' + esc(d.editorComments) + '</p>' : '') + '</div>';
        }).join("") + '</div>'
      : '';

    openModal(esc(m.submissionId + " — " + m.chapterTitle), [
      '<div class="flex-row mb-1">' + statusBadge(m.status) + ' <span class="muted">Corresponding Author: ' + esc(m.correspondingEmail) + (m.deadlineDate ? ' &middot; Due: ' + esc(m.deadlineDate) : '') + '</span></div>',
      latestDecisionHtml,
      filesSectionHtml,
      uploadCard,
      reviewAdminHtml
    ].join(""));

    // One-Click Author Link handlers for Editors
    const showAuthLinkBtn = document.getElementById("showAuthorLinkBtn");
    const rotateAuthLinkBtn = document.getElementById("rotateAuthorLinkBtn");
    const fetchAuthorLink = function (btnEl, forceNew) {
      withBtnBusy(btnEl, forceNew ? "Rotating..." : "Loading...", async function () {
        try {
          const res = await window.LEVMS_API.call("regenerateAuthorLink", {
            manuscriptId: m.manuscriptId,
            forceNew: Boolean(forceNew)
          });
          const boxEl = document.getElementById("authorOneClickLinkBox");
          if (boxEl) {
            boxEl.innerHTML = '<input type="text" readonly value="' + esc(res.authorUploadUrl) + '" onclick="this.select()">';
          }
          if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(res.authorUploadUrl).catch(function () {});
            toast(forceNew ? "New one-click author link generated and copied!" : "One-click author link copied to clipboard!");
          } else {
            toast("One-click author link ready.");
          }
        } catch (err) {
          toast(err.message);
        }
      });
    };
    if (showAuthLinkBtn) showAuthLinkBtn.onclick = function () { fetchAuthorLink(showAuthLinkBtn, false); };
    if (rotateAuthLinkBtn) rotateAuthLinkBtn.onclick = function () { fetchAuthorLink(rotateAuthLinkBtn, true); };

    // Individual file download handlers
    Array.from(document.querySelectorAll("[data-dl-fileid]")).forEach(function (btn) {
      btn.onclick = function () {
        withBtnBusy(btn, "Downloading...", async function () {
        try {
          const res = await window.LEVMS_API.call("downloadManuscriptProxy", {
            manuscriptId: m.manuscriptId,
            fileId: btn.getAttribute("data-dl-fileid")
          });
          window.LEVMS_DOCX.triggerBase64Download(res.fileBase64, res.fileName, res.mimeType);
          toast("Downloaded " + res.fileName);
        } catch (err) {
          toast(err.message);
        }
        });
      };
    });

    // Author multi-file package upload
    const upBtn = document.getElementById("uploadPackageBtn");
    if (upBtn) {
      upBtn.onclick = async function () {
        const slots = [
          { id: "upAnonDocx", category: "ANONYMOUS_MANUSCRIPT" },
          { id: "upTitlePage", category: "TITLE_PAGE" },
          { id: "upFigures", category: "FIGURES_TABLES" },
          { id: "upResponseLetter", category: "RESPONSE_LETTER" }
        ];
        const picked = [];
        slots.forEach(function (s) {
          const el = document.getElementById(s.id);
          if (el && el.files && el.files[0]) picked.push({ file: el.files[0], category: s.category });
        });
        if (picked.length === 0) {
          toast("Please choose at least one file to upload.");
          return;
        }
        if (!hasAnonAlready && !picked.some(function (p) { return p.category === "ANONYMOUS_MANUSCRIPT"; })) {
          toast("Please include the Anonymous Manuscript (.docx) in your initial upload for this round.");
          return;
        }
        if (!document.getElementById("declBlind").checked || !document.getElementById("declEthics").checked) {
          toast("Please confirm both double-blind and ethics declarations.");
          return;
        }

        upBtn.disabled = true;
        upBtn.textContent = "Processing & Uploading File Package...";
        try {
          const preparedFiles = [];
          for (let i = 0; i < picked.length; i++) {
            const item = await window.LEVMS_DOCX.prepareCategorizedFile(picked[i].file, picked[i].category);
            preparedFiles.push(item);
          }
          const res = await window.LEVMS_API.call("submitManuscript", {
            manuscriptId: m.manuscriptId,
            files: preparedFiles,
            declarations: {
              doubleBlindConfirmed: true,
              ethicsConfirmed: true,
              aiDisclosure: document.getElementById("declAiNote").value
            }
          });
          await loadTabContent("manuscripts");
          renderAll();
          const refreshed = state.manuscripts.find(function (x) { return x.manuscriptId === m.manuscriptId; });
          if (refreshed) openManuscriptModal(refreshed);
          else closeModal();
          toast("Uploaded " + (res.uploadedFiles ? res.uploadedFiles.length : preparedFiles.length) + " file(s) successfully.");
        } catch (err) {
          toast(err.message, 6500);
          upBtn.disabled = false;
          upBtn.textContent = "Scrub & Upload Selected File(s)";
        }
      };
    }

    // Update shared files for an already-invited reviewer
    Array.from(document.querySelectorAll("[data-save-rev-files]")).forEach(function (btn) {
      btn.onclick = async function () {
        const revId = btn.getAttribute("data-save-rev-files");
        const chks = Array.from(document.querySelectorAll('[data-rev-share="' + revId + '"]:checked'));
        const selectedIds = chks.map(function (c) { return c.value; });
        btn.disabled = true;
        try {
          const res = await window.LEVMS_API.call("updateReviewerSharedFiles", {
            manuscriptId: m.manuscriptId,
            reviewId: revId,
            sharedFileIds: selectedIds
          });
          await loadTabContent("manuscripts");
          toast(res.message);
        } catch (err) {
          toast(err.message);
        } finally {
          btn.disabled = false;
        }
      };
    });

    // Withdraw chapter invitation button
    const wdChapBtn = document.getElementById("withdrawChapterBtn");
    if (wdChapBtn) {
      wdChapBtn.onclick = function () {
        openWithdrawChapterModal({
          manuscriptId: m.manuscriptId,
          abstractId: m.abstractId || "",
          bookCode: m.bookCode,
          submissionId: m.submissionId,
          chapterTitle: m.chapterTitle,
          correspondingEmail: m.correspondingEmail,
          coAuthors: m.coAuthors || ""
        });
      };
    }

    // Withdraw individual reviewer invitation buttons
    Array.from(document.querySelectorAll("[data-withdraw-rev-idx]")).forEach(function (btn) {
      btn.onclick = function () {
        const revObj = (m.reviews || [])[Number(btn.getAttribute("data-withdraw-rev-idx"))];
        if (revObj) openWithdrawReviewerModal(m, revObj);
      };
    });

    // Invite new reviewer with selected files + CC
    const invBtn = document.getElementById("sendRevInviteBtn");
    if (invBtn) {
      invBtn.onclick = function () {
        withBtnBusy(invBtn, "Inviting reviewer...", async function () {
          const sharedFileIds = Array.from(document.querySelectorAll(".inv-share-chk:checked")).map(function (c) { return c.value; });
          const ccData = collectCcPayload("invRev", false);
          try {
            const res = await window.LEVMS_API.call("inviteReviewer", Object.assign({
              manuscriptId: m.manuscriptId,
              reviewerName: document.getElementById("invRevName").value,
              reviewerEmail: document.getElementById("invRevEmail").value,
              dueDate: document.getElementById("invRevDue").value,
              personalNote: document.getElementById("invRevNote").value,
              sharedFileIds: sharedFileIds
            }, ccData));
            document.getElementById("generatedLinkBox").innerHTML =
              '<strong>One-Click Reviewer Link Ready (' + sharedFileIds.length + ' file(s) shared):</strong><br><input type="text" readonly value="' + esc(res.oneClickUrl) + '" onclick="this.select()">';
            await loadTabContent("manuscripts");
            toast("Reviewer invited!" + (res.ccSent ? " CC: " + res.ccSent + "." : "") + (res.emailWarning ? " (" + res.emailWarning + ")" : ""));
          } catch (err) {
            toast(err.message, 6000);
          }
        });
      };
    }

    const msDecBtn = document.getElementById("saveMsDecisionBtn");
    if (msDecBtn) {
      msDecBtn.onclick = function () {
        withBtnBusy(msDecBtn, "Recording & sending...", async function () {
          try {
            const ccData = collectCcPayload("msDec", true);
            const res = await window.LEVMS_API.call("recordManuscriptDecision", Object.assign({
              manuscriptId: m.manuscriptId,
              decision: document.getElementById("msDecSelect").value,
              nextDeadline: document.getElementById("msNextDeadline").value,
              editorComments: document.getElementById("msEditorComments").value,
              sendEmail: document.getElementById("msDecSendEmailChk").checked
            }, ccData));
            closeModal();
            await loadTabContent("manuscripts");
            renderAll();
            toast("Manuscript decision recorded: " + res.status + (res.ccSent ? " (CC: " + res.ccSent + ")" : ""));
          } catch (err) {
            toast(err.message);
          }
        });
      };
    }
  }

  // ---- 5. BOOKS & CO-EDITOR ACCOUNT MANAGEMENT ----
  function renderBooksAndRolesView(container) {
    const bookRows = state.books.length === 0
      ? '<tr><td colspan="5" class="muted">No edited volumes configured yet. Create your first volume below.</td></tr>'
      : state.books.map(function (b) {
          return '<tr><td class="mono"><strong>' + esc(b.bookCode) + '</strong></td><td><strong>' + esc(b.title) + '</strong><br><span class="muted">Sender: ' + esc(b.senderName) + '</span></td><td>Leads: ' + esc(b.leadEditorEmails.join(", ")) + '<br>Co-Eds: ' + esc(b.coEditorEmails.join(", ") || "None") + '</td><td><span class="badge">' + esc(b.visibility) + '</span></td><td>Abs: ' + esc(b.abstractDeadline || "—") + '<br>Full: ' + esc(b.manuscriptDeadline || "—") + '</td></tr>';
        }).join("");

    const bookOpts = '<option value="">(Optional: Assign directly to a Book)</option>' + state.books.map(function (b) {
      return '<option value="' + esc(b.bookCode) + '">' + esc(b.bookCode + " — " + b.title) + '</option>';
    }).join("");

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Active Edited Volumes</h2></div>',
      '  <div class="panel-body">',
      '    <div class="table-wrap mb-1"><table class="data-table"><thead><tr><th>Code</th><th>Volume Title &amp; Email Sender Name</th><th>Editorial Team</th><th>Visibility</th><th>Deadlines</th></tr></thead><tbody>' + bookRows + '</tbody></table></div>',
      '    <div class="subcard">',
      '      <strong>Create or Update an Edited Volume</strong>',
      '      <form id="saveBookForm" class="mt-1">',
      '        <div class="form-grid">',
      '          <div class="field"><label>Short BookCode (e.g., STEM27) *</label><input type="text" id="bkCode" required placeholder="STEM27"></div>',
      '          <div class="field"><label>Volume Title *</label><input type="text" id="bkTitle" required placeholder="Language Transitions in Higher Education STEM"></div>',
      '          <div class="field"><label>Custom Email Sender Name *</label><input type="text" id="bkSender" required placeholder="STEM27 Editorial Office"></div>',
      '          <div class="field"><label>Reply-To Email</label><input type="email" id="bkReply" value="' + esc(state.user.email) + '"></div>',
      '          <div class="field"><label>Visibility</label><select id="bkVis"><option value="PUBLIC">PUBLIC (Open Call)</option><option value="INVITE_ONLY">INVITE_ONLY</option><option value="ARCHIVED">ARCHIVED</option></select></div>',
      '          <div class="field"><label>Abstract Deadline</label><input type="date" id="bkAbsDue"></div>',
      '          <div class="field"><label>Full Manuscript Deadline</label><input type="date" id="bkMsDue"></div>',
      '          <div class="field"><label>Lead Editor Emails (comma-separated)</label><input type="text" id="bkLeads" value="' + esc(state.user.email) + '"></div>',
      '        </div>',
      '        <div class="field"><label>Co-Editor Emails (comma-separated)</label><input type="text" id="bkCoEds" placeholder="coeditor1@uni.edu, coeditor2@uni.edu"></div>',
      '        <button type="submit" class="btn btn-primary">Save Volume Configuration</button>',
      '      </form>',
      '    </div>',
      '  </div>',
      '</div>',
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Add / Update Co-Editor &amp; Team Accounts (Zero-Quota Password Setup)</h2></div>',
      '  <div class="panel-body">',
      '    <form id="upsertUserForm">',
      '      <div class="form-grid">',
      '        <div class="field"><label>Colleague Email *</label><input type="email" id="usrEmail" required></div>',
      '        <div class="field"><label>Full Name *</label><input type="text" id="usrName" required></div>',
      '        <div class="field"><label>Affiliation</label><input type="text" id="usrAffil"></div>',
      '        <div class="field"><label>Temporary Password (min 8 chars) *</label><input type="text" id="usrTempPwd" minlength="8" required placeholder="Welcome2026!"></div>',
      '        <div class="field"><label>System Role</label><select id="usrRole"><option value="CO_EDITOR">CO_EDITOR (Screens Abstracts &amp; Manages Reviews)</option><option value="LEAD_EDITOR">LEAD_EDITOR (Full Book Decision Authority)</option><option value="AUTHOR">AUTHOR</option></select></div>',
      '        <div class="field"><label>Assign to Volume</label><select id="usrBookCode">' + bookOpts + '</select></div>',
      '      </div>',
      '      <button type="submit" class="btn btn-primary">Create / Update Account</button>',
      '    </form>',
      '  </div>',
      '</div>'
    ].join("\n");

    document.getElementById("saveBookForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Saving volume...", async function () {
        try {
          const res = await window.LEVMS_API.call("saveBook", {
            bookCode: document.getElementById("bkCode").value,
            title: document.getElementById("bkTitle").value,
            senderName: document.getElementById("bkSender").value,
            replyToEmail: document.getElementById("bkReply").value,
            visibility: document.getElementById("bkVis").value,
            abstractDeadline: document.getElementById("bkAbsDue").value,
            manuscriptDeadline: document.getElementById("bkMsDue").value,
            leadEditorEmails: document.getElementById("bkLeads").value,
            coEditorEmails: document.getElementById("bkCoEds").value
          });
          state.selectedBookCode = res.book.bookCode;
          await refreshAuthenticatedData();
          toast(res.message);
        } catch (err) {
          toast(err.message);
        }
      });
    };

    document.getElementById("upsertUserForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Saving account...", async function () {
        try {
          const res = await window.LEVMS_API.call("upsertUserAccount", {
            email: document.getElementById("usrEmail").value,
            fullName: document.getElementById("usrName").value,
            affiliation: document.getElementById("usrAffil").value,
            tempPassword: document.getElementById("usrTempPwd").value,
            roles: [document.getElementById("usrRole").value],
            bookCode: document.getElementById("usrBookCode").value
          });
          e.target.reset();
          await refreshAuthenticatedData();
          toast(res.message);
        } catch (err) {
          toast(err.message);
        }
      });
    };
  }

  // ---- 6. EMAIL TEMPLATES EDITOR ----
  function renderTemplatesView(container) {
    const opts = state.templates.map(function (t, idx) {
      return '<option value="' + idx + '">' + esc(t.templateKey + " [" + t.bookCode + "]") + '</option>';
    }).join("");

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Customizable Email Templates</h2></div>',
      '  <div class="panel-body">',
      '    <div class="callout">Supported placeholders: <code>{{AUTHOR_NAME}}</code>, <code>{{BOOK_TITLE}}</code>, <code>{{BOOK_CODE}}</code>, <code>{{SUBMISSION_ID}}</code>, <code>{{CHAPTER_TITLE}}</code>, <code>{{EDITOR_COMMENTS}}</code>, <code>{{DEADLINE}}</code> (formatted <code>dd/mm/yyyy</code>), <code>{{ACTION_URL}}</code> (auto-inserts One-Click Author/Reviewer Link on invitations &amp; revisions), <code>{{PORTAL_URL}}</code>.</div>',
      '    <div class="field"><label>Select Template to Inspect / Edit</label><select id="tplSelect">' + opts + '</select></div>',
      '    <div class="field"><label>Book Override Code (Keep DEFAULT or enter specific BookCode like STEM27)</label><input type="text" id="tplBookCode"></div>',
      '    <div class="field"><label>Email Subject</label><input type="text" id="tplSubject"></div>',
      '    <div class="field"><label>Email Body</label><textarea id="tplBody" rows="9"></textarea></div>',
      '    <button class="btn btn-primary" id="saveTplBtn">Save Email Template</button>',
      '  </div>',
      '</div>'
    ].join("\n");

    const populate = function (idx) {
      const t = state.templates[idx];
      if (!t) return;
      document.getElementById("tplBookCode").value = t.bookCode;
      document.getElementById("tplSubject").value = t.subjectTemplate;
      document.getElementById("tplBody").value = t.bodyTemplate;
    };
    const sel = document.getElementById("tplSelect");
    sel.onchange = function () { populate(Number(sel.value)); };
    if (state.templates.length) populate(0);

    document.getElementById("saveTplBtn").onclick = function (e) {
      const base = state.templates[Number(sel.value)];
      if (!base) return;
      withBtnBusy(e.currentTarget, "Saving template...", async function () {
        try {
          const res = await window.LEVMS_API.call("saveEmailTemplate", {
            templateKey: base.templateKey,
            bookCode: document.getElementById("tplBookCode").value,
            subjectTemplate: document.getElementById("tplSubject").value,
            bodyTemplate: document.getElementById("tplBody").value
          });
          await loadTabContent("templates");
          renderAll();
          toast(res.message);
        } catch (err) {
          toast(err.message);
        }
      });
    };
  }

  // ---- 7. ONE-CLICK TOKENIZED REVIEWER PORTAL (?reviewToken=...) ----
  async function loadOneClickReviewerWorkspace() {
    document.getElementById("subBar").classList.add("hidden");
    const main = document.getElementById("mainWorkspace");
    try {
      const res = await window.LEVMS_API.call("getReviewerPortalByToken", { reviewToken: state.reviewToken });
      const a = res.assignment;
      state.reviewerAssignment = a;

      const sharedFiles = a.sharedFiles || [];
      const filesBoxHtml = sharedFiles.length > 0
        ? '<div class="subcard"><strong>Released Review Files (Anonymized)</strong><div class="file-list-grid mt-1">' +
          sharedFiles.map(function (f) {
            return '<div class="file-card"><div><strong>' + esc(f.categoryLabel) + '</strong><br><span class="mono muted">' + esc(f.fileName) + '</span></div>' +
              '<button type="button" class="btn btn-primary btn-sm" data-rev-dl="' + esc(f.fileId) + '">Download</button></div>';
          }).join("") + '</div></div>'
        : (a.hasManuscriptFile
            ? '<div class="mb-1"><button class="btn btn-primary" data-rev-dl="">Download Anonymized Manuscript (.docx)</button></div>'
            : '<div class="subcard"><span class="badge badge-outline">No review files released yet</span></div>');

      const customCriteriaHtml = (a.reviewFormSchema || []).map(function (field) {
        const prev = (a.existingResponses && a.existingResponses[field.id]) || "";
        return '<div class="field"><label>' + esc(field.label) + '</label><textarea data-crit-id="' + esc(field.id) + '" required>' + esc(prev) + '</textarea></div>';
      }).join("");

      main.innerHTML = [
        '<div class="panel">',
        '  <div class="panel-header"><h2 class="panel-title">Double-Blind Peer Reviewer Workspace</h2><span class="badge badge-blue">One-Click Access</span></div>',
        '  <div class="panel-body">',
        '    <div class="mb-1"><strong>Edited Volume:</strong> ' + esc(a.bookTitle) + ' (' + esc(a.bookCode) + ') &middot; <strong>Manuscript ID:</strong> ' + esc(a.submissionId) + ' (Round ' + esc(a.round) + ')</div>',
        '    <div class="mb-1"><strong>Chapter Title:</strong> ' + esc(a.chapterTitle) + ' &middot; <strong>Due Date:</strong> ' + esc(a.dueDate || "As agreed") + '</div>',
        '    <div class="subcard"><strong>Chapter Abstract</strong><p style="white-space:pre-wrap;margin-bottom:0;">' + esc(a.abstractText) + '</p></div>',
        filesBoxHtml,
        '    <div class="flex-row mb-1">',
        '      <button class="btn" id="revAcceptBtn">Accept Review Invitation</button>',
        '      <button class="btn" id="revDeclineBtn">Decline Invitation</button>',
        '      <span id="revStatusBadge">' + statusBadge(a.status) + '</span>',
        '    </div>',
        '    <hr style="border:0;border-top:1px solid #e2e8f0;margin:1.25rem 0;">',
        '    <form id="peerReviewSubmitForm">',
        '      <h4>Qualitative Peer Evaluation Form (Non-Numeric)</h4>',
        customCriteriaHtml,
        '      <div class="field"><label>Constructive Synthesis &amp; Comments to the Author *</label><textarea id="revCommentsAuthor" required>' + esc(a.existingCommentsToAuthor) + '</textarea></div>',
        '      <div class="field"><label>Confidential Comments to Volume Editors Only (Never shared with Author)</label><textarea id="revConfidential">' + esc(a.existingConfidential) + '</textarea></div>',
        '      <div class="field"><label>Overall Recommendation *</label>',
        '        <select id="revOverallRec" required>',
        '          <option value="">-- Select Recommendation --</option>',
        '          <option value="ACCEPT_AS_IS"' + (a.existingRecommendation === "ACCEPT_AS_IS" ? " selected" : "") + '>Accept Chapter As Is (or Copy-Editing Only)</option>',
        '          <option value="MINOR_REVISION"' + (a.existingRecommendation === "MINOR_REVISION" ? " selected" : "") + '>Invite Minor Revisions</option>',
        '          <option value="MAJOR_REVISION"' + (a.existingRecommendation === "MAJOR_REVISION" ? " selected" : "") + '>Invite Major Revisions</option>',
        '          <option value="REJECT"' + (a.existingRecommendation === "REJECT" ? " selected" : "") + '>Do Not Accept for Volume</option>',
        '        </select>',
        '      </div>',
        '      <button type="submit" class="btn btn-primary">Submit Completed Peer Review</button>',
        '    </form>',
        '  </div>',
        '</div>'
      ].join("\n");

      document.getElementById("revAcceptBtn").onclick = async function () {
        const r = await window.LEVMS_API.call("respondReviewerInvite", { reviewToken: state.reviewToken, response: "ACCEPTED_INVITE" });
        document.getElementById("revStatusBadge").innerHTML = statusBadge(r.status);
        toast("Thank you for accepting this review invitation.");
      };
      document.getElementById("revDeclineBtn").onclick = async function () {
        const r = await window.LEVMS_API.call("respondReviewerInvite", { reviewToken: state.reviewToken, response: "DECLINED_INVITE" });
        document.getElementById("revStatusBadge").innerHTML = statusBadge(r.status);
        toast("Invitation marked as declined. Thank you for letting the editors know.");
      };
      Array.from(main.querySelectorAll("[data-rev-dl]")).forEach(function (btn) {
        btn.onclick = async function () {
          btn.disabled = true;
          try {
            const dl = await window.LEVMS_API.call("downloadManuscriptProxy", {
              reviewToken: state.reviewToken,
              fileId: btn.getAttribute("data-rev-dl")
            });
            window.LEVMS_DOCX.triggerBase64Download(dl.fileBase64, dl.fileName, dl.mimeType);
          } catch (err) {
            toast(err.message);
          } finally {
            btn.disabled = false;
          }
        };
      });

      document.getElementById("peerReviewSubmitForm").onsubmit = async function (e) {
        e.preventDefault();
        const responses = {};
        Array.from(main.querySelectorAll("[data-crit-id]")).forEach(function (el) {
          responses[el.getAttribute("data-crit-id")] = el.value;
        });
        try {
          const submitRes = await window.LEVMS_API.call("submitPeerReview", {
            reviewToken: state.reviewToken,
            recommendation: document.getElementById("revOverallRec").value,
            formResponses: responses,
            commentsToAuthor: document.getElementById("revCommentsAuthor").value,
            confidentialComments: document.getElementById("revConfidential").value
          });
          document.getElementById("revStatusBadge").innerHTML = statusBadge("COMPLETED");
          toast(submitRes.message, 7000);
        } catch (err) {
          toast(err.message, 6000);
        }
      };
    } catch (err) {
      main.innerHTML = '<div class="panel"><div class="panel-header"><h2 class="panel-title">Reviewer Link Error</h2></div><div class="panel-body"><p>' + esc(err.message) + '</p></div></div>';
    }
  }

  // ---- 8. ONE-CLICK TOKENIZED AUTHOR SUBMISSION WORKSPACE (?authorToken=...) ----
  async function loadOneClickAuthorWorkspace() {
    document.getElementById("subBar").classList.add("hidden");
    const cleanPortalPath = window.location.origin + window.location.pathname;
    const mastheadBox = document.getElementById("mastheadControls");
    mastheadBox.innerHTML = '<a class="btn" href="' + esc(cleanPortalPath) + '">Portal Sign In (Check Status Later)</a>';

    const main = document.getElementById("mainWorkspace");
    main.innerHTML = '<div class="panel"><div class="panel-body"><span class="inline-spinner"></span> Loading your chapter submission workspace...</div></div>';

    try {
      const res = await window.LEVMS_API.call("getAuthorPortalByToken", { authorToken: state.authorToken });
      const m = res.manuscript;
      state.authorWorkspaceData = m;

      const activeFiles = m.activeFiles || [];
      const hasAnonAlready = activeFiles.some(function (f) {
        return f.category === "ANONYMOUS_MANUSCRIPT" && Number(f.round) === Number(m.currentRound);
      });

      const filesSectionHtml = activeFiles.length === 0
        ? '<div class="subcard"><span class="badge badge-amber">Awaiting Chapter File Upload (Round ' + esc(m.currentRound) + ')</span></div>'
        : '<div class="subcard"><strong>Uploaded Files on Record (Round ' + esc(m.currentRound) + ')</strong><div class="file-list-grid mt-1">' +
          activeFiles.map(function (f) {
            const visBadge = f.confidential
              ? '<span class="badge badge-lock">Confidential — Editors Only</span>'
              : '<span class="badge badge-blue">Double-Blind Scrubbed (' + esc(f.versionLabel) + ')</span>';
            return [
              '<div class="file-card">',
              '  <div><strong>' + esc(f.categoryLabel) + '</strong><br>' + visBadge + ' <span class="mono muted">' + esc(f.fileName) + '</span></div>',
              '  <button type="button" class="btn btn-sm" data-auth-dl="' + esc(f.fileId) + '">Download</button>',
              '</div>'
            ].join("");
          }).join("") + '</div></div>';

      const framingNotesHtml = m.leadComment
        ? '<div class="subcard"><strong>Initial Editorial Notes &amp; Framing Guidance</strong><p style="white-space:pre-wrap;margin:0.4rem 0 0 0;">' + esc(m.leadComment) + '</p></div>'
        : '';

      const decisionLettersHtml = (m.decisionHistory && m.decisionHistory.length > 0)
        ? '<div class="subcard"><strong>Editorial Decision &amp; Revision Guidance</strong>' +
          m.decisionHistory.map(function (d) {
            return '<div class="mt-1" style="border-top:1px solid #e2e8f0;padding-top:0.55rem;"><strong>Round ' + esc(d.round) + ' Decision:</strong> ' + statusBadge(d.decision) +
              (d.editorComments ? '<p style="white-space:pre-wrap;margin:0.35rem 0 0 0;">' + esc(d.editorComments) + '</p>' : '') + '</div>';
          }).join("") + '</div>'
        : '';

      const reviewsHtml = (m.reviews && m.reviews.length > 0)
        ? '<div class="subcard"><strong>Anonymized Peer Reviewer Reports</strong>' +
          m.reviews.map(function (r) {
            return '<div class="mt-1" style="border-top:1px solid #e2e8f0;padding-top:0.55rem;"><strong>' + esc(r.reviewerName) + ' (Round ' + esc(r.round) + ')</strong> ' + statusBadge(r.recommendation) +
              '<p style="white-space:pre-wrap;margin:0.35rem 0 0 0;">' + esc(r.commentsToAuthor || "—") + '</p></div>';
          }).join("") + '</div>'
        : '';

      main.innerHTML = [
        '<div class="panel">',
        '  <div class="panel-header">',
        '    <h2 class="panel-title">Invited Full-Chapter Submission Workspace</h2>',
        '    <span class="badge badge-green">One-Click Author Access</span>',
        '  </div>',
        '  <div class="panel-body">',
        '    <div class="callout">',
        '      <strong>Welcome, ' + esc(m.correspondingName) + '!</strong> Upload your chapter submission files directly below — no password or sign-in is required. ',
        '      To monitor peer-review status later, you can either revisit this link or sign in at <a href="' + esc(cleanPortalPath) + '">' + esc(cleanPortalPath) + '</a> using <strong>' + esc(m.correspondingEmail) + '</strong>.',
        '    </div>',
        '    <div class="mb-1"><strong>Edited Volume:</strong> ' + esc(m.bookTitle) + ' (<code>' + esc(m.bookCode) + '</code>) &middot; <strong>Chapter ID:</strong> <span class="mono"><strong>' + esc(m.submissionId) + '</strong></span> (Round ' + esc(m.currentRound) + ')</div>',
        '    <div class="mb-1"><strong>Chapter Title:</strong> ' + esc(m.chapterTitle) + ' &middot; <strong>Status:</strong> ' + statusBadge(m.status) + (m.deadlineDate ? ' &middot; <strong>Due Date:</strong> ' + esc(m.deadlineDate) : '') + '</div>',
        framingNotesHtml,
        decisionLettersHtml,
        reviewsHtml,
        filesSectionHtml,
        '    <div class="subcard">',
        '      <strong>Upload Chapter Submission Package (Round ' + esc(m.currentRound) + ')</strong>',
        '      <p class="muted" style="margin:0.3rem 0 0.75rem 0;">Submit your <strong>Title Page</strong> and <strong>Anonymous Manuscript (.docx)</strong> as separate files. Author XML properties and tracked-change names in your Anonymous Manuscript are scrubbed automatically in your browser before upload.</p>',
        '      <div class="upload-grid">',
        '        <div class="upload-slot">',
        '          <label><strong>1. Anonymous Manuscript (.docx) ' + (hasAnonAlready ? '(Replace)' : '*') + '</strong></label>',
        '          <div class="muted mb-1">Sent directly to reviewers — ensure no author names appear in the text.</div>',
        '          <input type="file" id="tokUpAnonDocx" accept=".docx">',
        '        </div>',
        '        <div class="upload-slot confidential">',
        '          <label><strong>2. Title Page &amp; Author Details (.docx / .pdf)</strong></label>',
        '          <div class="muted mb-1">Locked to Volume Editors only — never released to peer reviewers.</div>',
        '          <input type="file" id="tokUpTitlePage" accept=".docx,.pdf">',
        '        </div>',
        '        <div class="upload-slot">',
        '          <label><strong>3. Figures, Tables &amp; Appendices (Optional)</strong></label>',
        '          <div class="muted mb-1">Optional supplementary files (.docx, .pdf, .xlsx, .png, .zip) — ensure anonymized.</div>',
        '          <input type="file" id="tokUpFigures" accept=".docx,.pdf,.xlsx,.csv,.png,.jpg,.zip">',
        '        </div>',
        '        <div class="upload-slot">',
        '          <label><strong>4. Anonymized Response to Reviewers (Round 2+)</strong></label>',
        '          <div class="muted mb-1">For revised submissions (.docx / .pdf) — shared with reviewers.</div>',
        '          <input type="file" id="tokUpResponse" accept=".docx,.pdf">',
        '        </div>',
        '      </div>',
        '      <div class="field"><label><input type="checkbox" id="tokDeclBlind" checked> I confirm that the Anonymous Manuscript, Figures, and Response Letter contain no identifying author names or metadata in the document body.</label></div>',
        '      <div class="field"><label><input type="checkbox" id="tokDeclEthics" checked> I confirm institutional ethics approval, conflict-of-interest disclosures, and third-party copyright permissions where applicable.</label></div>',
        '      <div class="field"><label>Generative AI Tools Disclosure (Optional — or enter "None")</label><input type="text" id="tokDeclAi" value="' + esc((m.declarations && m.declarations.aiDisclosure) || "") + '" placeholder="None used, or specify AI language-editing/research tool usage..."></div>',
        '      <button type="button" class="btn btn-primary" id="tokUploadPackageBtn">Scrub &amp; Submit Chapter Package</button>',
        '    </div>',
        '  </div>',
        '</div>'
      ].join("\n");

      Array.from(main.querySelectorAll("[data-auth-dl]")).forEach(function (btn) {
        btn.onclick = function () {
          withBtnBusy(btn, "Downloading...", async function () {
            try {
              const dl = await window.LEVMS_API.call("downloadManuscriptProxy", {
                authorToken: state.authorToken,
                fileId: btn.getAttribute("data-auth-dl")
              });
              window.LEVMS_DOCX.triggerBase64Download(dl.fileBase64, dl.fileName, dl.mimeType);
              toast("Downloaded " + dl.fileName);
            } catch (err) {
              toast(err.message);
            }
          });
        };
      });

      const upBtn = document.getElementById("tokUploadPackageBtn");
      upBtn.onclick = function () {
        const slots = [
          { id: "tokUpAnonDocx", category: "ANONYMOUS_MANUSCRIPT" },
          { id: "tokUpTitlePage", category: "TITLE_PAGE" },
          { id: "tokUpFigures", category: "FIGURES_TABLES" },
          { id: "tokUpResponse", category: "RESPONSE_LETTER" }
        ];
        const picked = [];
        slots.forEach(function (s) {
          const el = document.getElementById(s.id);
          if (el && el.files && el.files[0]) picked.push({ file: el.files[0], category: s.category });
        });
        if (picked.length === 0) {
          toast("Please select at least one file to upload.");
          return;
        }
        if (!hasAnonAlready && !picked.some(function (p) { return p.category === "ANONYMOUS_MANUSCRIPT"; })) {
          toast("Please include your Anonymous Manuscript (.docx) in your initial upload for this round.");
          return;
        }
        if (!document.getElementById("tokDeclBlind").checked || !document.getElementById("tokDeclEthics").checked) {
          toast("Please confirm both double-blind and ethics declarations.");
          return;
        }

        withBtnBusy(upBtn, "Scrubbing & Uploading...", async function () {
          try {
            const preparedFiles = [];
            for (let i = 0; i < picked.length; i++) {
              const item = await window.LEVMS_DOCX.prepareCategorizedFile(picked[i].file, picked[i].category);
              preparedFiles.push(item);
            }
            const upRes = await window.LEVMS_API.call("submitManuscript", {
              authorToken: state.authorToken,
              files: preparedFiles,
              declarations: {
                doubleBlindConfirmed: true,
                ethicsConfirmed: true,
                aiDisclosure: document.getElementById("tokDeclAi").value
              }
            });
            toast("Chapter package uploaded (" + (upRes.uploadedFiles ? upRes.uploadedFiles.length : preparedFiles.length) + " file(s))!", 7000);
            await loadOneClickAuthorWorkspace();
          } catch (err) {
            toast(err.message, 6500);
          }
        });
      };
    } catch (err) {
      main.innerHTML = [
        '<div class="panel">',
        '  <div class="panel-header"><h2 class="panel-title">Author Submission Link Notice</h2></div>',
        '  <div class="panel-body">',
        '    <p>' + esc(err.message) + '</p>',
        '    <p class="muted">You can sign in directly with your corresponding author email address using a one-time verification code on the main portal:</p>',
        '    <a class="btn btn-primary" href="' + esc(cleanPortalPath) + '">Open Main Editorial Portal</a>',
        '  </div>',
        '</div>'
      ].join("\n");
    }
  }
})();
