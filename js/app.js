/**
 * LEVMS v2.5.0 — Main Frontend Application Controller (Model A Self-Hosted Edition)
 * In-Place Upgrade from v2.4.4 — 100% compatible with existing 7-tab Sheet & tokens.
 *
 * Key v2.5 Upgrades:
 *  - Clickable KPI progress strips on Abstracts & Manuscripts
 *  - Duplicate detection banner & safe preview/cleanup modal
 *  - Two-column Abstract Triage Workspace with Structured Abstract Reader & Prev/Next nav
 *  - Explicit Decision Cards (no accidental INVITED default) + pre-send confirmation
 *  - Real interpolated Email Preview + Live Template Studio + Test Email to Myself
 *  - Full Peer Review Rubric Display (FormResponsesJSON) for both Editors and Authors
 *  - Reviewer Link Recovery / Rotation & Author/Reviewer Friendly Reminder Modals
 *  - Live .docx 6,000-word pre-upload counter & editor word-count badges
 *  - Book Edit + Custom Form Schema Builder + Users/Team Directory
 *  - In-App System Diagnostics (Active Sheet & Drive links) + Live Audit Log viewer
 *  - One-click Excel (.xlsx) editorial tracker exports & non-flickering search/sort
 */
(function () {
  if (window.LEVMS_PREFLIGHT_BLOCKED) return;

  const cfg = window.LEVMS_CONFIG;
  const SNAPSHOT_KEY = "levms_v25_ui_snapshot";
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
    users: [],
    auditLog: [],
    loadedTabs: {
      abstracts: Boolean(initialUser && cachedSnap.abstracts),
      manuscripts: Boolean(initialUser && cachedSnap.manuscripts),
      templates: Boolean(initialUser && cachedSnap.templates),
      users: false,
      system: false
    },
    absSearch: "",
    absStatusFilter: "ALL",
    absSort: { key: "submissionId", dir: "asc" },
    msSearch: "",
    msStatusFilter: "ALL",
    msSort: { key: "submissionId", dir: "asc" },
    auditSearch: "",
    userSearch: "",
    selectedTplKey: "",
    selectedTplBook: "",
    editingBookCode: "",
    triageLayout: localStorage.getItem("levms_v25_triage_layout") || "split", // "split" | "stacked" | "tabs"
    triageFocusTab: "read", // "read" | "decide"
    triageSplitPct: Math.max(32, Math.min(70, Number(localStorage.getItem("levms_v25_triage_split")) || 54)),
    triageFontSize: localStorage.getItem("levms_v25_triage_font") || "md", // "sm" | "md" | "lg"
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
    authorWorkspaceData: null,
    bulkMail: createInitialBulkMailState()
  };

  function createInitialBulkMailState() {
    return {
      checkedKeys: {},
      activeCategories: {},
      showAllRecipients: false,
      search: "",
      dedupeByEmail: false,
      templateSelection: "",
      subject: "",
      body: "",
      ccEmails: "",
      ccCoAuthors: false,
      ccBookTeam: false,
      previewIdx: 0,
      showConfirm: false,
      isSending: false,
      cancelRequested: false,
      progress: null,
      lastReport: null,
      lastFocusedField: "bulkBody"
    };
  }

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

  function naturalCompare(a, b) {
    return String(a || "").localeCompare(String(b || ""), undefined, { numeric: true, sensitivity: "base" });
  }

  function countWords(text) {
    const clean = String(text || "").trim();
    if (!clean) return 0;
    return clean.split(/\s+/).filter(Boolean).length;
  }

  function formatShortDateTime(isoStr) {
    if (!isoStr) return "—";
    try {
      const d = new Date(isoStr);
      if (isNaN(d.getTime())) return String(isoStr);
      const dd = String(d.getDate()).padStart(2, "0");
      const mm = String(d.getMonth() + 1).padStart(2, "0");
      const yyyy = d.getFullYear();
      const hh = String(d.getHours()).padStart(2, "0");
      const mi = String(d.getMinutes()).padStart(2, "0");
      return dd + "/" + mm + "/" + yyyy + " " + hh + ":" + mi;
    } catch (e) {
      return String(isoStr);
    }
  }

  function toIsoDateForInput(val) {
    const s = String(val || "").replace(/^'+/, "").trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
    const isoPrefix = s.match(/^(\d{4}-\d{2}-\d{2})T/);
    if (isoPrefix) return isoPrefix[1];
    const slash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (slash) {
      const p1 = parseInt(slash[1], 10);
      const p2 = parseInt(slash[2], 10);
      const yyyy = slash[3];
      // Auto-correct US M/D/YYYY cells like "2/28/2027"
      if (p2 > 12 && p1 >= 1 && p1 <= 12) {
        return yyyy + "-" + String(p1).padStart(2, "0") + "-" + String(p2).padStart(2, "0");
      }
      return yyyy + "-" + String(p2).padStart(2, "0") + "-" + String(p1).padStart(2, "0");
    }
    return "";
  }

  function formatDateDisplay(val) {
    const iso = toIsoDateForInput(val);
    if (!iso) return String(val || "");
    const parts = iso.split("-");
    return parts[2] + "/" + parts[1] + "/" + parts[0];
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

  function copyToClipboard(text, successMsg) {
    if (!text) return;
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(function () {
        toast(successMsg || "Copied to clipboard.");
      }).catch(function () {
        fallbackCopy(text, successMsg);
      });
    } else {
      fallbackCopy(text, successMsg);
    }
  }

  function fallbackCopy(text, successMsg) {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand("copy"); toast(successMsg || "Copied to clipboard."); } catch (e) {}
    document.body.removeChild(ta);
  }

  function getBookByCode(bookCode) {
    const code = String(bookCode || "").toUpperCase();
    return (state.books || []).find(function (b) { return String(b.bookCode).toUpperCase() === code; }) || null;
  }

  function findTemplateForBook(tplKey, bookCode) {
    const key = String(tplKey || "").toUpperCase();
    const code = String(bookCode || "").toUpperCase();
    let found = (state.templates || []).find(function (t) {
      return String(t.templateKey).toUpperCase() === key && String(t.bookCode).toUpperCase() === code;
    });
    if (!found) {
      found = (state.templates || []).find(function (t) {
        return String(t.templateKey).toUpperCase() === key && String(t.bookCode).toUpperCase() === "DEFAULT";
      });
    }
    return found || null;
  }

  function interpolateJs(str, vars) {
    let out = String(str || "");
    Object.keys(vars || {}).forEach(function (k) {
      const val = vars[k] !== undefined && vars[k] !== null ? String(vars[k]) : "";
      out = out.replace(new RegExp("\\{\\{\\s*" + k + "\\s*\\}\\}", "g"), val);
    });
    return out;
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

  function renderCcControlsHtml(prefix, allowCoAuthors, hasCoAuthorEmails, compact) {
    const inner = [
      '  <input type="text" id="' + prefix + 'CcEmails" placeholder="colleague1@uni.edu, coeditor@uni.edu (comma or semicolon separated)">',
      '  <div class="flex-row" style="margin-top:0.45rem;gap:1rem;font-size:0.81rem;">',
      allowCoAuthors
        ? '    <label style="display:inline-flex;align-items:center;gap:0.35rem;cursor:pointer;margin:0;"><input type="checkbox" id="' + prefix + 'CcCoAuthors"' + (hasCoAuthorEmails ? ' checked' : '') + ' style="width:auto;"> Auto-CC listed Co-Author email(s)</label>'
        : '',
      '    <label style="display:inline-flex;align-items:center;gap:0.35rem;cursor:pointer;margin:0;"><input type="checkbox" id="' + prefix + 'CcBookTeam" style="width:auto;"> Auto-CC Volume Editors (Lead &amp; Co-Editors)</label>',
      '  </div>'
    ].join("");
    if (compact) return inner;
    return [
      '<div class="field" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:6px;padding:0.6rem 0.75rem;margin-bottom:0.75rem;">',
      '  <label style="margin-bottom:0.3rem;"><strong>CC / Copy Additional Recipients (Optional)</strong></label>',
      inner,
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
    if (/INVITED|ACCEPTED|COMPLETED/.test(raw) && !/WITHDRAWN/.test(raw)) cls += " badge-green";
    else if (/SUBMITTED|TRIAGE|REVIEW/.test(raw)) cls += " badge-blue";
    else if (/REVISION|AWAITING|PENDING/.test(raw)) cls += " badge-amber";
    else if (/REJECT|DECLINED|COI|WITHDRAWN/.test(raw)) cls += " badge-red";
    return '<span class="' + cls + '">' + esc(label) + '</span>';
  }

  /**
   * Parses structured abstracts (Background:, Tension(s) Addressed:, Central Question(s):,
   * Main Arguments:, Research Design:) into labeled sections with anchor IDs for jump navigation.
   */
  function parseStructuredAbstract(rawText) {
    const text = String(rawText || "").replace(/\r\n/g, "\n").trim();
    if (!text) return { sections: [], html: '<div class="muted">No abstract text provided.</div>', jumpBarHtml: "" };

    const headingRegex = /^(Background|Tension\(s\)\s*Addressed|Tensions?\s*Addressed|Central\s*Question\(s\)|Research\s*Question\(s\)|Main\s*Arguments?|Research\s*Design|Methodology|Significance|Contribution|References?)\s*:\s*$/gim;
    const matches = [];
    let m;
    while ((m = headingRegex.exec(text)) !== null) {
      matches.push({ label: m[1], index: m.index, end: m.index + m[0].length });
    }

    if (matches.length === 0) {
      return {
        sections: [],
        html: '<div class="abstract-section-body">' + esc(text) + '</div>',
        jumpBarHtml: ""
      };
    }

    const sections = [];
    if (matches[0].index > 0) {
      const lead = text.slice(0, matches[0].index).trim();
      if (lead) sections.push({ id: "abs-sec-0", label: "Summary", body: lead });
    }
    for (let i = 0; i < matches.length; i++) {
      const start = matches[i].end;
      const end = (i + 1 < matches.length) ? matches[i + 1].index : text.length;
      const body = text.slice(start, end).trim();
      if (body) sections.push({ id: "abs-sec-" + (sections.length + 1), label: matches[i].label, body: body });
    }

    const html = sections.map(function (s) {
      return [
        '<div class="abstract-section" id="' + esc(s.id) + '">',
        '  <div class="abstract-section-label">' + esc(s.label) + '</div>',
        '  <div class="abstract-section-body">' + esc(s.body) + '</div>',
        '</div>'
      ].join("");
    }).join("");

    const jumpBarHtml = sections.length > 1
      ? '<div class="section-jump-bar"><span class="muted" style="font-size:0.75rem;margin-right:0.2rem;">Jump to:</span>' +
        sections.map(function (s) {
          return '<button type="button" class="section-jump-pill" data-jump-sec="' + esc(s.id) + '">' + esc(s.label) + '</button>';
        }).join("") + '</div>'
      : "";

    return { sections: sections, html: html, jumpBarHtml: jumpBarHtml };
  }

  function renderStructuredAbstractHtml(rawText) {
    return parseStructuredAbstract(rawText).html;
  }

  /**
   * Renders qualitative Peer Review Rubric answers (FormResponsesJSON) matched to schema labels.
   */
  function renderRubricResponsesHtml(formResponses, reviewFormSchema) {
    const resp = (formResponses && typeof formResponses === "object") ? formResponses : {};
    const keys = Object.keys(resp).filter(function (k) { return String(resp[k] || "").trim() !== ""; });
    if (!keys.length) return "";

    const labelMap = {};
    (reviewFormSchema || []).forEach(function (f) {
      if (f && f.id) labelMap[f.id] = f.label || f.id;
    });

    // Order by schema first, then any extra keys
    const orderedKeys = [];
    (reviewFormSchema || []).forEach(function (f) {
      if (f && f.id && keys.indexOf(f.id) !== -1) orderedKeys.push(f.id);
    });
    keys.forEach(function (k) {
      if (orderedKeys.indexOf(k) === -1) orderedKeys.push(k);
    });

    return '<div class="rubric-grid">' + orderedKeys.map(function (k) {
      const label = labelMap[k] || k.replace(/_/g, " ");
      return [
        '<div class="rubric-item">',
        '  <div class="rubric-item-label">' + esc(label) + '</div>',
        '  <div style="white-space:pre-wrap;">' + esc(resp[k]) + '</div>',
        '</div>'
      ].join("");
    }).join("") + '</div>';
  }

  function renderWordCountBadge(wc) {
    if (typeof wc !== "number" || isNaN(wc)) return "";
    const limit = Number(cfg.WORD_LIMIT_SOFT_MAX || 6000);
    if (wc > limit) {
      return ' <span class="badge badge-amber" title="Exceeds ' + limit.toLocaleString() + '-word guideline">' + wc.toLocaleString() + ' words (over ' + limit.toLocaleString() + ')</span>';
    }
    return ' <span class="badge badge-green">' + wc.toLocaleString() + ' words</span>';
  }

  function detectClientDuplicateSet(abstracts) {
    const counts = {};
    (abstracts || []).forEach(function (a) {
      const k = String(a.bookCode || "").toUpperCase() + "::" + String(a.submissionId || "").toUpperCase();
      counts[k] = (counts[k] || 0) + 1;
    });
    const dupKeys = {};
    let extraRows = 0;
    Object.keys(counts).forEach(function (k) {
      if (counts[k] > 1) {
        dupKeys[k] = counts[k];
        extraRows += (counts[k] - 1);
      }
    });
    return { dupKeys: dupKeys, extraRows: extraRows };
  }

  function toast(msg, durationMs) {
    const el = document.getElementById("toastBanner");
    if (!el) return;
    el.textContent = msg;
    el.style.display = "block";
    clearTimeout(el._timer);
    el._timer = setTimeout(function () { el.style.display = "none"; }, durationMs || 4800);
  }

  function openModal(titleHtml, bodyHtml, opts) {
    const options = opts || {};
    const backdrop = document.getElementById("modalBackdrop");
    const box = document.getElementById("modalBox");
    if (backdrop) {
      backdrop.classList.toggle("is-fullscreen", Boolean(options.fullscreen));
    }
    if (box) {
      box.classList.toggle("modal-wide", Boolean(options.wide) && !options.fullscreen);
      box.classList.toggle("modal-fullscreen", Boolean(options.fullscreen));
    }
    document.body.style.overflow = options.fullscreen ? "hidden" : "";
    document.getElementById("modalTitle").innerHTML = titleHtml;
    const actionsEl = document.getElementById("modalHeaderActions");
    if (actionsEl) actionsEl.innerHTML = options.headerActionsHtml || "";
    document.getElementById("modalBody").innerHTML = bodyHtml;
    backdrop.style.display = "flex";
    backdrop.scrollTop = 0;
  }

  function closeModal() {
    const backdrop = document.getElementById("modalBackdrop");
    const box = document.getElementById("modalBox");
    if (backdrop) {
      backdrop.style.display = "none";
      backdrop.classList.remove("is-fullscreen");
    }
    if (box) {
      box.classList.remove("modal-fullscreen");
    }
    document.body.style.overflow = "";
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
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape") closeModal();
    });

    if (state.reviewToken) {
      await loadOneClickReviewerWorkspace();
      return;
    }

    if (state.authorToken) {
      await loadOneClickAuthorWorkspace();
      return;
    }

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

      // Warm templates & sibling tabs in background for live email previews & 0ms tab switches
      const warmPromises = [];
      if (state.activeTab !== "manuscripts") warmPromises.push(loadTabContent("manuscripts").catch(function () {}));
      if (state.activeTab !== "abstracts") warmPromises.push(loadTabContent("abstracts").catch(function () {}));
      if (isAdminOrLead() && !state.templates.length) warmPromises.push(loadTabContent("templates").catch(function () {}));
      Promise.all(warmPromises).then(function () {
        persistSnapshot();
        renderNavigation();
      });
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
    } else if (tab === "bulkMail") {
      const jobs = [
        window.LEVMS_API.call("listAbstracts", { bookCode: bookFilter }),
        window.LEVMS_API.call("listManuscripts", { bookCode: bookFilter }),
        window.LEVMS_API.call("getSystemHealth", {})
      ];
      if (!state.loadedTabs.templates) {
        jobs.push(window.LEVMS_API.call("listEmailTemplates", {}));
      }
      const results = await Promise.all(jobs);
      if (state.selectedBookCode === bookFilter) {
        state.abstracts = results[0].abstracts || [];
        state.manuscripts = results[1].manuscripts || [];
        state.systemHealth = results[2];
        state.loadedTabs.abstracts = true;
        state.loadedTabs.manuscripts = true;
      }
      if (results[3]) {
        state.templates = results[3].templates || [];
        state.loadedTabs.templates = true;
      }
    } else if (tab === "templates") {
      const res = await window.LEVMS_API.call("listEmailTemplates", {});
      state.templates = res.templates || [];
      state.loadedTabs.templates = true;
    } else if (tab === "booksRoles") {
      const [booksRes, usersRes] = await Promise.all([
        window.LEVMS_API.call("listBooks", {}),
        window.LEVMS_API.call("listUsers", {})
      ]);
      state.books = booksRes.books || [];
      state.users = usersRes.users || [];
      state.loadedTabs.users = true;
    } else if (tab === "system") {
      const [healthRes, logRes] = await Promise.all([
        window.LEVMS_API.call("getSystemHealth", {}),
        window.LEVMS_API.call("listAuditLog", { bookCode: bookFilter, limit: 200 })
      ]);
      state.systemHealth = healthRes;
      state.auditLog = logRes.entries || [];
      state.loadedTabs.system = true;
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
    state.users = [];
    state.auditLog = [];
    state.loadedTabs = { abstracts: false, manuscripts: false, templates: false, users: false, system: false };
    state.bulkMail = createInitialBulkMailState();
    state.activeTab = "publicSubmit";
  }

  function isAdminOrLead() {
    if (!state.user) return false;
    return state.user.roles.indexOf("ADMIN") !== -1 || state.user.roles.indexOf("LEAD_EDITOR") !== -1;
  }

  function canBulkMail() {
    if (!state.user) return false;
    if (isAdminOrLead()) return true;
    return (state.books || []).some(function (b) { return b.myBookRole === "LEAD_EDITOR"; });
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
      '<select id="globalBookSelect" aria-label="Active Volume">' + bookOpts + '</select>',
      '<span class="badge badge-inverted">' + esc(state.user.email) + '</span>',
      '<button class="btn btn-sm" id="accountBtn">Password</button>',
      '<button class="btn btn-sm" id="logoutBtn">Sign Out</button>'
    ].join("");

    document.getElementById("globalBookSelect").onchange = async function (e) {
      state.selectedBookCode = e.target.value;
      localStorage.setItem(cfg.STORAGE_KEYS.SELECTED_BOOK, state.selectedBookCode);
      state.loadedTabs.abstracts = false;
      state.loadedTabs.manuscripts = false;
      state.loadedTabs.system = false;
      state.bulkMail.checkedKeys = {};
      state.bulkMail.activeCategories = {};
      state.bulkMail.showConfirm = false;
      state.bulkMail.lastReport = null;
      state.bulkMail.previewIdx = 0;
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

    const tabs = [{ id: "publicSubmit", label: "Submit Abstract" }];
    if (!state.user) {
      tabs.push({ id: "login", label: "Sign In" });
    } else {
      tabs.push({ id: "abstracts", label: "Abstracts & Screening", count: state.abstracts.length });
      tabs.push({ id: "manuscripts", label: "Manuscripts & Reviews", count: state.manuscripts.length });
      if (canBulkMail()) {
        tabs.push({ id: "bulkMail", label: "Bulk Mailing" });
      }
      if (isAdminOrLead()) {
        tabs.push({ id: "booksRoles", label: "Books, Forms & Team" });
        tabs.push({ id: "templates", label: "Email Templates" });
        const dupBadgeCount = (state.systemHealth && state.systemHealth.duplicateAbstractCount) || detectClientDuplicateSet(state.abstracts).extraRows;
        tabs.push({ id: "system", label: "System & Activity", alertCount: dupBadgeCount > 0 ? dupBadgeCount : 0 });
      }
    }

    nav.innerHTML = tabs.map(function (t) {
      const cls = state.activeTab === t.id ? "tab-btn active" : "tab-btn";
      const countHtml = typeof t.count === "number" ? '<span class="tab-count">' + t.count + '</span>' : '';
      const alertHtml = t.alertCount ? '<span class="badge badge-amber" style="padding:0.04rem 0.42rem;font-size:0.7rem;">' + t.alertCount + ' dup</span>' : '';
      return '<button class="' + cls + '" data-tab="' + t.id + '">' + esc(t.label) + countHtml + alertHtml + '</button>';
    }).join("");

    Array.from(nav.querySelectorAll("button")).forEach(function (btn) {
      btn.onclick = async function () {
        const nextTab = btn.getAttribute("data-tab");
        if (state.activeTab === nextTab && !state.user) return;
        state.activeTab = nextTab;
        const seq = ++state.syncSeq;

        if (state.user && ["abstracts", "manuscripts", "bulkMail", "templates", "booksRoles", "system"].indexOf(nextTab) !== -1) {
          state.isSyncing = true;
          renderAll();
          try {
            await loadTabContent(nextTab);
          } catch (err) {
            toast(err.message);
          } finally {
            if (state.syncSeq === seq) {
              state.isSyncing = false;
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

    const syncPillHtml = '<span id="liveSyncPill" class="sync-indicator" style="display:' + (state.isSyncing ? 'inline-flex' : 'none') + ';"><span class="inline-spinner"></span>Syncing...</span>';

    if (state.user && state.systemHealth) {
      const liveBrowserUrl = (window.location.origin + window.location.pathname).replace(/\/?$/, "/");
      const savedUrl = (state.systemHealth.frontendUrl || "").replace(/\/?$/, "/");
      const mismatch = state.systemHealth.isAdmin && savedUrl !== liveBrowserUrl;
      const sheetLinkHtml = state.systemHealth.spreadsheetUrl
        ? '<a class="btn btn-sm" href="' + esc(state.systemHealth.spreadsheetUrl) + '" target="_blank" rel="noopener" title="Open the active Master Google Sheet">Active Sheet &nearr;</a>'
        : '';

      healthBox.innerHTML = [
        syncPillHtml,
        '<span class="badge">Gmail Quota: ' + esc(state.systemHealth.remainingEmailQuota) + '/day</span>',
        sheetLinkHtml,
        mismatch
          ? '<button class="btn btn-primary btn-sm" id="syncUrlBtn">Sync URL</button>'
          : '<span class="badge badge-green">v2.5 Synced</span>'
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
      healthBox.innerHTML = syncPillHtml + '<span class="mono muted">Double-Blind Academic Workflow v2.5</span>';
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
    } else if (state.activeTab === "bulkMail") {
      renderBulkMailView(main);
    } else if (state.activeTab === "booksRoles") {
      renderBooksAndRolesView(main);
    } else if (state.activeTab === "templates") {
      renderTemplatesView(main);
    } else if (state.activeTab === "system") {
      renderSystemAndActivityView(main);
    }
  }

  // ---- 1. LOGIN VIEW ----
  function renderLoginView(container) {
    container.innerHTML = [
      '<div class="panel" style="max-width:560px;margin:0 auto;">',
      '  <div class="panel-header"><h2 class="panel-title">Editorial &amp; Author Sign In</h2><span class="badge badge-inverted">ZERO-QUOTA PASSWORD AUTH</span></div>',
      '  <div class="panel-body">',
      '    <div class="subcard">',
      '      <strong>Option A: Password Sign In (Recommended &mdash; Uses 0 Email Quota)</strong>',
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
      '          <button type="button" class="btn btn-primary" id="verifyOtpBtn">Verify &amp; Sign In</button>',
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
    openModal("Account Security &mdash; Set / Change Password", [
      '<form id="changePwdForm">',
      '  <p class="muted">Setting a strong unique password allows instant zero-email sign-in across sessions and secures your editorial portal.</p>',
      '  <div class="field"><label>New Password (minimum 8 characters)</label><input type="password" id="newPwdInput" minlength="8" required></div>',
      '  <div class="field"><label>Confirm New Password</label><input type="password" id="newPwdConfirm" minlength="8" required></div>',
      '  <button type="submit" class="btn btn-primary">Update Password</button>',
      '</form>'
    ].join(""));
    document.getElementById("changePwdForm").onsubmit = function (e) {
      e.preventDefault();
      const p1 = document.getElementById("newPwdInput").value;
      const p2 = document.getElementById("newPwdConfirm").value;
      if (p1 !== p2) {
        toast("Passwords do not match.");
        return;
      }
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Updating...", async function () {
        try {
          const res = await window.LEVMS_API.call("changePassword", { newPassword: p1 });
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
        '    <p class="muted">Volume Editors: Click <strong>Editor / Author Sign In</strong> above, then open <strong>Books, Forms &amp; Team</strong> to publish your edited volume.</p>',
        '  </div>',
        '</div>'
      ].join("");
      return;
    }

    const opts = booksList.map(function (b) {
      const sel = b.bookCode === state.selectedBookCode ? " selected" : "";
      return '<option value="' + esc(b.bookCode) + '"' + sel + '>' + esc(b.bookCode + " — " + b.title) + (b.abstractDeadline ? " (Abstract Due: " + esc(b.abstractDeadline) + ")" : "") + '</option>';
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
      '        <div class="field"><label>Co-Authors (Name, Affiliation, Email &mdash; semicolon-separated)</label><input type="text" id="subCoAuthors" placeholder="Dr. A. Smith (Durham, a.smith@...); ..."></div>',
      '      </div>',
      '      <div class="field"><label>Proposed Chapter Title *</label><input type="text" id="subTitle" required></div>',
      '      <div class="field">',
      '        <div class="flex-row" style="justify-content:space-between;"><label style="margin:0;">Chapter Abstract (250&ndash;500 words recommended) *</label><span class="muted" id="pubAbsWordCount">0 words</span></div>',
      '        <textarea id="subAbstract" rows="7" required style="margin-top:0.3rem;"></textarea>',
      '      </div>',
      '      <div class="field"><label>Keywords (3&ndash;6 keywords, semicolon-separated)</label><input type="text" id="subKeywords"></div>',
      '      <div id="customAbstractFieldsMount"></div>',
      '      <div class="subcard">',
      '        <label style="display:flex;gap:0.5rem;align-items:flex-start;cursor:pointer;">',
      '          <input type="checkbox" id="subDeclOriginal" required style="margin-top:0.25rem;width:auto;">',
      '          <span><strong>Originality Declaration:</strong> I confirm this proposal represents original scholarship not currently under review or published elsewhere, and all listed co-authors approve this submission.</span>',
      '        </label>',
      '      </div>',
      '      <button type="submit" class="btn btn-primary" id="subAbsBtn">Submit Chapter Abstract</button>',
      '    </form>',
      '  </div>',
      '</div>'
    ].join("\n");

    const renderCustomAbsFields = function () {
      const chosenCode = document.getElementById("subBookCode").value;
      const bk = booksList.find(function (x) { return x.bookCode === chosenCode; });
      const schema = (bk && Array.isArray(bk.abstractFormSchema)) ? bk.abstractFormSchema : [];
      const mount = document.getElementById("customAbstractFieldsMount");
      if (!schema.length) {
        mount.innerHTML = "";
        return;
      }
      mount.innerHTML = '<div class="subcard"><strong>Additional Volume-Specific Fields</strong><div class="mt-1">' +
        schema.map(function (f) {
          const req = f.required ? " required" : "";
          const reqMark = f.required ? " *" : "";
          const fid = esc(f.id || f.label);
          if (f.type === "textarea") {
            return '<div class="field"><label>' + esc(f.label) + reqMark + '</label><textarea data-custom-abs-id="' + fid + '" data-custom-abs-label="' + esc(f.label) + '" rows="3"' + req + '></textarea></div>';
          }
          return '<div class="field"><label>' + esc(f.label) + reqMark + '</label><input type="text" data-custom-abs-id="' + fid + '" data-custom-abs-label="' + esc(f.label) + '"' + req + '></div>';
        }).join("") + '</div></div>';
    };

    document.getElementById("subBookCode").onchange = renderCustomAbsFields;
    renderCustomAbsFields();

    document.getElementById("subAbstract").oninput = function (e) {
      document.getElementById("pubAbsWordCount").textContent = countWords(e.target.value) + " words";
    };

    document.getElementById("publicAbstractForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = document.getElementById("subAbsBtn");
      withBtnBusy(btn, "Submitting abstract...", async function () {
        try {
          const customFields = {};
          Array.from(document.querySelectorAll("[data-custom-abs-id]")).forEach(function (el) {
            const label = el.getAttribute("data-custom-abs-label") || el.getAttribute("data-custom-abs-id");
            if (el.value.trim()) customFields[label] = el.value.trim();
          });
          const res = await window.LEVMS_API.call("submitAbstract", {
            bookCode: document.getElementById("subBookCode").value,
            correspondingName: document.getElementById("subName").value,
            correspondingEmail: document.getElementById("subEmail").value,
            affiliation: document.getElementById("subAffil").value,
            coAuthors: document.getElementById("subCoAuthors").value,
            chapterTitle: document.getElementById("subTitle").value,
            abstractText: document.getElementById("subAbstract").value,
            keywords: document.getElementById("subKeywords").value,
            customFields: customFields,
            declarations: { originalityConfirmed: true }
          });
          e.target.reset();
          document.getElementById("pubAbsWordCount").textContent = "0 words";
          toast("Abstract submitted! Reference ID: " + res.submissionId + (res.emailWarning ? " (" + res.emailWarning + ")" : ""), 7000);
        } catch (err) {
          toast(err.message, 6000);
        }
      });
    };
  }

  // ---- 3. ABSTRACTS, KPI STRIP, DUPLICATE CLEANUP & TWO-COLUMN TRIAGE ----
  function getFilteredSortedAbstracts() {
    const q = (state.absSearch || "").toLowerCase().trim();
    const stFilter = state.absStatusFilter || "ALL";
    const list = state.abstracts.filter(function (a) {
      if (stFilter !== "ALL" && a.status !== stFilter) return false;
      if (!q) return true;
      const hay = [a.submissionId, a.chapterTitle, a.correspondingName, a.correspondingEmail, a.affiliation, a.keywords, a.leadDecision].join(" ").toLowerCase();
      return hay.indexOf(q) !== -1;
    });

    const sortKey = state.absSort.key || "submissionId";
    const dir = state.absSort.dir === "desc" ? -1 : 1;
    list.sort(function (a, b) {
      return naturalCompare(a[sortKey], b[sortKey]) * dir;
    });
    return list;
  }

  function renderAbstractsView(container) {
    const counts = {
      ALL: state.abstracts.length,
      ABSTRACT_SUBMITTED: 0,
      UNDER_TRIAGE: 0,
      INVITED_FULL_CHAPTER: 0,
      INVITATION_WITHDRAWN: 0,
      ABSTRACT_REJECTED: 0
    };
    state.abstracts.forEach(function (a) {
      if (counts[a.status] !== undefined) counts[a.status]++;
    });

    const dupInfo = detectClientDuplicateSet(state.abstracts);
    const dupBannerHtml = (dupInfo.extraRows > 0 && isAdminOrLead())
      ? [
          '<div class="alert-warning-bar">',
          '  <div><strong>Duplicate Abstracts Detected:</strong> Found <strong>' + dupInfo.extraRows + ' duplicate row(s)</strong> sharing the same Submission ID in this view. Your decided/invited records are safe.</div>',
          '  <button class="btn btn-primary btn-sm" id="openDupCleanupBtn">Review &amp; Clean Duplicates</button>',
          '</div>'
        ].join("")
      : "";

    const actionBtnsHtml = [
      isAdminOrLead() ? '<button class="btn btn-primary" id="openDirectInviteFromAbsBtn">+ Direct Invite</button>' : '',
      isAdminOrLead() ? '<button class="btn" id="openExcelImportBtn">Import .xlsx</button>' : '',
      state.abstracts.length > 0 ? '<button class="btn" id="exportAbstractsBtn">Export .xlsx</button>' : ''
    ].join(" ");

    const stFilter = state.absStatusFilter || "ALL";
    const kpis = [
      { key: "ALL", label: "Total Shown", value: counts.ALL, cls: "kpi-slate" },
      { key: "ABSTRACT_SUBMITTED", label: "Pending", value: counts.ABSTRACT_SUBMITTED, cls: "kpi-amber" },
      { key: "UNDER_TRIAGE", label: "Under Triage", value: counts.UNDER_TRIAGE, cls: "kpi-blue" },
      { key: "INVITED_FULL_CHAPTER", label: "Invited", value: counts.INVITED_FULL_CHAPTER, cls: "kpi-green" },
      { key: "ABSTRACT_REJECTED", label: "Rejected", value: counts.ABSTRACT_REJECTED, cls: "kpi-red" },
      { key: "INVITATION_WITHDRAWN", label: "Withdrawn", value: counts.INVITATION_WITHDRAWN, cls: "kpi-slate" }
    ];

    const kpiHtml = '<div class="kpi-strip">' + kpis.map(function (k) {
      const act = stFilter === k.key ? " active" : "";
      return '<button type="button" class="kpi-card ' + k.cls + act + '" data-abs-kpi="' + k.key + '"><span class="kpi-value">' + k.value + '</span><span class="kpi-label">' + k.label + '</span></button>';
    }).join("") + '</div>';

    const sortArrow = function (k) {
      if (state.absSort.key !== k) return "";
      return state.absSort.dir === "asc" ? " &uarr;" : " &darr;";
    };

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header">',
      '    <h2 class="panel-title">Chapter Abstracts &amp; Two-Tier Screening</h2>',
      '    <div class="flex-row">' + actionBtnsHtml + '</div>',
      '  </div>',
      '  <div class="panel-body">',
      dupBannerHtml,
      kpiHtml,
      '    <div class="filter-bar">',
      '      <input type="search" id="absSearchInput" placeholder="Search ID, title, author, affiliation, or decision..." value="' + esc(state.absSearch || "") + '">',
      '      <div class="flex-row">',
      '        <span class="muted" id="absMatchCount"></span>',
      '        <select id="absStatusSelect" style="width:auto;">',
      '          <option value="ALL"' + (stFilter === "ALL" ? " selected" : "") + '>All Statuses (' + counts.ALL + ')</option>',
      '          <option value="ABSTRACT_SUBMITTED"' + (stFilter === "ABSTRACT_SUBMITTED" ? " selected" : "") + '>Pending (' + counts.ABSTRACT_SUBMITTED + ')</option>',
      '          <option value="UNDER_TRIAGE"' + (stFilter === "UNDER_TRIAGE" ? " selected" : "") + '>Under Triage (' + counts.UNDER_TRIAGE + ')</option>',
      '          <option value="INVITED_FULL_CHAPTER"' + (stFilter === "INVITED_FULL_CHAPTER" ? " selected" : "") + '>Invited Full Chapter (' + counts.INVITED_FULL_CHAPTER + ')</option>',
      '          <option value="INVITATION_WITHDRAWN"' + (stFilter === "INVITATION_WITHDRAWN" ? " selected" : "") + '>Withdrawn (' + counts.INVITATION_WITHDRAWN + ')</option>',
      '          <option value="ABSTRACT_REJECTED"' + (stFilter === "ABSTRACT_REJECTED" ? " selected" : "") + '>Rejected (' + counts.ABSTRACT_REJECTED + ')</option>',
      '        </select>',
      '      </div>',
      '    </div>',
      '    <div class="table-wrap">',
      '      <table class="data-table">',
      '        <thead><tr>',
      '          <th class="sortable-th" data-abs-sort="submissionId">ID / Vol' + sortArrow("submissionId") + '</th>',
      '          <th class="sortable-th" data-abs-sort="chapterTitle">Chapter Title' + sortArrow("chapterTitle") + '</th>',
      '          <th class="sortable-th" data-abs-sort="correspondingName">Corresponding Author' + sortArrow("correspondingName") + '</th>',
      '          <th class="sortable-th" data-abs-sort="status">Status' + sortArrow("status") + '</th>',
      '          <th class="sortable-th" data-abs-sort="leadDecision">Decision' + sortArrow("leadDecision") + '</th>',
      '          <th>Action</th>',
      '        </tr></thead>',
      '        <tbody id="absTableBody"></tbody>',
      '      </table>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    renderAbstractsTableRowsOnly(dupInfo.dupKeys);

    const dupBtn = document.getElementById("openDupCleanupBtn");
    if (dupBtn) dupBtn.onclick = openDuplicateCleanupModal;
    const impBtn = document.getElementById("openExcelImportBtn");
    if (impBtn) impBtn.onclick = openExcelImporterModal;
    const dirAbsBtn = document.getElementById("openDirectInviteFromAbsBtn");
    if (dirAbsBtn) dirAbsBtn.onclick = openDirectInviteModal;
    const expAbsBtn = document.getElementById("exportAbstractsBtn");
    if (expAbsBtn) {
      expAbsBtn.onclick = function () {
        try {
          window.LEVMS_EXCEL.exportAbstractsToXlsx(getFilteredSortedAbstracts(), state.selectedBookCode);
          toast("Exported abstracts to Excel (.xlsx).");
        } catch (err) { toast(err.message); }
      };
    }

    Array.from(container.querySelectorAll("[data-abs-kpi]")).forEach(function (btn) {
      btn.onclick = function () {
        const nextKey = btn.getAttribute("data-abs-kpi");
        state.absStatusFilter = (state.absStatusFilter === nextKey && nextKey !== "ALL") ? "ALL" : nextKey;
        renderAbstractsView(container);
      };
    });

    Array.from(container.querySelectorAll("[data-abs-sort]")).forEach(function (th) {
      th.onclick = function () {
        const key = th.getAttribute("data-abs-sort");
        if (state.absSort.key === key) {
          state.absSort.dir = state.absSort.dir === "asc" ? "desc" : "asc";
        } else {
          state.absSort = { key: key, dir: "asc" };
        }
        renderAbstractsView(container);
      };
    });

    // Non-flickering search: only updates table body, never loses input focus!
    document.getElementById("absSearchInput").oninput = function (e) {
      state.absSearch = e.target.value;
      renderAbstractsTableRowsOnly(dupInfo.dupKeys);
    };
    document.getElementById("absStatusSelect").onchange = function (e) {
      state.absStatusFilter = e.target.value;
      renderAbstractsView(container);
    };
  }

  function renderAbstractsTableRowsOnly(dupKeys) {
    const tbody = document.getElementById("absTableBody");
    const countEl = document.getElementById("absMatchCount");
    if (!tbody) return;
    const filtered = getFilteredSortedAbstracts();
    if (countEl) countEl.textContent = "Showing " + filtered.length + " of " + state.abstracts.length;

    if (filtered.length === 0) {
      tbody.innerHTML = '<tr><td colspan="6" class="muted">No abstracts match the current filter.</td></tr>';
      return;
    }

    tbody.innerHTML = filtered.map(function (a, fIdx) {
      const k = String(a.bookCode || "").toUpperCase() + "::" + String(a.submissionId || "").toUpperCase();
      const isDup = Boolean(dupKeys && dupKeys[k]);
      const coiBadge = a.hasConflict ? ' <span class="badge badge-red">COI Lock</span>' : '';
      const dupBadge = isDup ? ' <span class="badge badge-amber" title="Duplicate Submission ID">Duplicate</span>' : '';
      const methBadge = (a.customFields && a.customFields.MethodologyType)
        ? ' <span class="badge badge-outline">' + esc(a.customFields.MethodologyType) + '</span>'
        : '';
      const recCount = (a.coEditorReviews || []).length;
      let rowCls = "";
      if (isDup) rowCls = "row-dup-flag";
      else if (a.status === "INVITED_FULL_CHAPTER") rowCls = "row-invited";
      else if (a.status === "ABSTRACT_REJECTED") rowCls = "row-rejected";

      return [
        '<tr class="' + rowCls + '">',
        '  <td class="mono"><strong>' + esc(a.submissionId) + '</strong><br><span class="muted">' + esc(a.bookCode) + '</span></td>',
        '  <td><strong>' + esc(a.chapterTitle) + '</strong>' + coiBadge + dupBadge + '<div style="margin-top:0.2rem;">' + methBadge + (a.keywords ? ' <span class="muted">' + esc(a.keywords) + '</span>' : '') + '</div></td>',
        '  <td><strong>' + esc(a.correspondingName) + '</strong><br><span class="mono muted">' + esc(a.correspondingEmail) + '</span>' + (a.affiliation ? '<br><span class="muted" style="font-size:0.78rem;">' + esc(a.affiliation) + '</span>' : '') + '</td>',
        '  <td>' + statusBadge(a.status) + '</td>',
        '  <td>' + (a.myBookRole === "AUTHOR" ? statusBadge(a.leadDecision) : (recCount > 0 ? '<span class="muted">' + recCount + ' screen(s)</span><br>' : '') + statusBadge(a.leadDecision)) + '</td>',
        '  <td><button class="btn btn-primary btn-sm" data-abs-filtered-idx="' + fIdx + '">' + (a.myBookRole === "AUTHOR" ? "View" : "Screen / Decide") + '</button></td>',
        '</tr>'
      ].join("");
    }).join("");

    Array.from(tbody.querySelectorAll("[data-abs-filtered-idx]")).forEach(function (btn) {
      btn.onclick = function () {
        const idx = Number(btn.getAttribute("data-abs-filtered-idx"));
        openAbstractTriageModal(filtered, idx);
      };
    });
  }

  async function openDuplicateCleanupModal() {
    openModal("Safe Duplicate Abstract Scanner &amp; Cleanup", '<div class="subcard"><span class="inline-spinner"></span> Scanning live Google Sheet for duplicate abstract rows...</div>', { wide: true });
    try {
      const res = await window.LEVMS_API.call("previewDuplicateAbstracts", { bookCode: state.selectedBookCode });
      if (res.totalDuplicateRows === 0) {
        openModal("Safe Duplicate Abstract Scanner &amp; Cleanup", '<div class="callout"><strong>All clear!</strong> Zero duplicate abstract rows found in your active Google Sheet.</div>');
        return;
      }

      const rowsHtml = res.groups.map(function (g) {
        const keepDesc = '<span class="badge badge-green">KEEP Row ' + g.keep.rowIndex + '</span> ' +
          statusBadge(g.keep.leadDecision) +
          (g.keep.linkedManuscriptId ? ' <span class="badge badge-blue">Linked: ' + esc(g.keep.linkedManuscriptId) + '</span>' : '');
        const dupDesc = g.duplicates.map(function (d) {
          return (d.safeToDelete
            ? '<span class="badge badge-amber">REMOVE Row ' + d.rowIndex + ' (Untouched)</span>'
            : '<span class="badge badge-red">SKIP Row ' + d.rowIndex + ' (Has activity &mdash; manual review)</span>') +
            ' <span class="mono muted">' + esc(d.abstractId) + '</span>';
        }).join("<br>");
        return '<tr><td class="mono"><strong>' + esc(g.submissionId) + '</strong><br><span class="muted">' + esc(g.bookCode) + '</span></td>' +
          '<td><strong>' + esc(g.chapterTitle) + '</strong><br><span class="muted">' + esc(g.correspondingName) + '</span></td>' +
          '<td>' + keepDesc + '</td><td>' + dupDesc + '</td></tr>';
      }).join("");

      openModal("Safe Duplicate Abstract Cleanup Preview", [
        '<div class="callout">',
        '  <strong>Safety Guarantee:</strong> This tool <em>always keeps</em> rows with decisions, co-editor screenings, comments, or linked manuscripts. ',
        '  Only completely untouched duplicate copies (<code>PENDING</code>, no reviews, no manuscript link) are eligible for removal.',
        '</div>',
        '<div class="kpi-strip">',
        '  <div class="kpi-card kpi-blue"><span class="kpi-value">' + res.groups.length + '</span><span class="kpi-label">Duplicate Groups</span></div>',
        '  <div class="kpi-card kpi-amber"><span class="kpi-value">' + res.safeToDeleteCount + '</span><span class="kpi-label">Safe Untouched to Delete</span></div>',
        '  <div class="kpi-card kpi-red"><span class="kpi-value">' + res.manualReviewCount + '</span><span class="kpi-label">Protected (Manual Only)</span></div>',
        '</div>',
        '<div class="table-wrap mb-1" style="max-height:46vh;overflow-y:auto;">',
        '  <table class="data-table"><thead><tr><th>ID</th><th>Chapter &amp; Author</th><th>Record Kept</th><th>Duplicate Row(s)</th></tr></thead><tbody>' + rowsHtml + '</tbody></table>',
        '</div>',
        '<div class="flex-row" style="justify-content:space-between;">',
        res.safeToDeleteCount > 0
          ? '  <button class="btn btn-danger-solid" id="confirmCleanDupsBtn">Remove ' + res.safeToDeleteCount + ' Untouched Duplicate Row(s) Safely</button>'
          : '  <span class="muted">No untouched duplicate rows eligible for automatic deletion.</span>',
        '  <button class="btn" id="cancelCleanDupsBtn">Cancel</button>',
        '</div>'
      ].join(""), { wide: true });

      document.getElementById("cancelCleanDupsBtn").onclick = closeModal;
      const confirmBtn = document.getElementById("confirmCleanDupsBtn");
      if (confirmBtn) {
        confirmBtn.onclick = function () {
          withBtnBusy(confirmBtn, "Cleaning duplicates...", async function () {
            try {
              const cleanRes = await window.LEVMS_API.call("cleanupDuplicateAbstracts", { bookCode: state.selectedBookCode });
              closeModal();
              await refreshAuthenticatedData();
              toast("Removed " + cleanRes.deletedCount + " untouched duplicate row(s). Database is clean!", 7000);
            } catch (err) {
              toast(err.message, 6500);
            }
          });
        };
      }
    } catch (err) {
      openModal("Duplicate Scanner Error", '<div class="coi-banner">' + esc(err.message) + '</div>');
    }
  }

  function openExcelImporterModal() {
    if (!state.books.length) {
      toast("Please create an Edited Volume under 'Books, Forms & Team' before importing abstracts.");
      return;
    }
    const bookOpts = state.books.map(function (b) {
      const sel = b.bookCode === state.selectedBookCode ? " selected" : "";
      return '<option value="' + esc(b.bookCode) + '"' + sel + '>' + esc(b.bookCode + " — " + b.title) + '</option>';
    }).join("");

    openModal("Batch Import Abstracts from Excel (.xlsx) &mdash; Duplicate-Safe", [
      '<div class="callout">',
      '  <strong>Smart Duplicate Guard:</strong> Rows whose <code>SubmissionID</code> or <code>Email + Title</code> already exist in the selected volume are automatically detected and skipped—both here and on the server. ',
      '  Template: <a href="./templates/LEVMS_Abstract_Import_Template.xlsx" download style="font-weight:700;">LEVMS_Abstract_Import_Template.xlsx</a>.',
      '</div>',
      '<div class="form-grid">',
      '  <div class="field"><label>Target Edited Volume</label><select id="impBookCode">' + bookOpts + '</select></div>',
      '  <div class="field"><label>Select .xlsx File</label><input type="file" id="impExcelFile" accept=".xlsx,.xls"></div>',
      '</div>',
      '<div id="excelPreviewArea" class="mt-1"></div>'
    ].join(""), { wide: true });

    const runPreview = async function () {
      const fileEl = document.getElementById("impExcelFile");
      const file = fileEl && fileEl.files && fileEl.files[0];
      const previewEl = document.getElementById("excelPreviewArea");
      if (!file) return;
      const targetBook = document.getElementById("impBookCode").value;
      const existingInBook = state.abstracts.filter(function (a) { return String(a.bookCode).toUpperCase() === String(targetBook).toUpperCase(); });
      try {
        const parsed = await window.LEVMS_EXCEL.parseExcelFile(file, existingInBook);
        state.excelPreview = parsed;

        const sampleRows = parsed.validRows.slice(0, 10).map(function (r) {
          const extraKeys = Object.keys(r.customFields || {});
          return '<tr><td class="mono">' + esc(r.submissionId || "(Auto)") + '</td><td>' + esc(r.correspondingName) + '<br><span class="mono muted">' + esc(r.correspondingEmail) + '</span></td><td><strong>' + esc(r.chapterTitle) + '</strong></td><td class="mono">' + esc(extraKeys.join(", ") || "—") + '</td></tr>';
        }).join("");

        previewEl.innerHTML = [
          '<div class="subcard">',
          '  <strong>Worksheet Read:</strong> <code>' + esc(parsed.sheetName) + '</code> &mdash; ',
          '  <span class="badge badge-green">' + parsed.validRows.length + ' New Row(s) Ready</span> ',
          '  <span class="badge badge-amber">' + parsed.duplicateRows.length + ' Already in Volume (Will Skip)</span> ',
          '  <span class="badge">' + parsed.skippedRows.length + ' Invalid Row(s)</span>',
          '</div>',
          parsed.validRows.length > 0
            ? '<div class="table-wrap mb-1"><table class="data-table"><thead><tr><th>ID</th><th>Author</th><th>Chapter Title</th><th>Custom Columns</th></tr></thead><tbody>' + sampleRows + '</tbody></table></div>' +
              '<button class="btn btn-primary" id="confirmExcelImportBtn">Import ' + parsed.validRows.length + ' New Abstract(s) Now (Fast Batch Write)</button>'
            : '<p class="muted">No new unique rows to import for ' + esc(targetBook) + '.</p>'
        ].join("");

        const confirmBtn = document.getElementById("confirmExcelImportBtn");
        if (confirmBtn) {
          confirmBtn.onclick = function () {
            withBtnBusy(confirmBtn, "Importing batch...", async function () {
              try {
                const res = await window.LEVMS_API.call("batchImportAbstracts", {
                  bookCode: targetBook,
                  rows: parsed.validRows
                });
                state.selectedBookCode = targetBook;
                closeModal();
                await loadTabContent("abstracts");
                renderAll();
                toast("Imported " + res.importedCount + " new abstract(s) into " + targetBook + (res.duplicateCount ? " (skipped " + res.duplicateCount + " duplicate(s))." : "."), 6500);
              } catch (err) {
                toast(err.message, 6500);
              }
            });
          };
        }
      } catch (err) {
        previewEl.innerHTML = '<div class="callout">' + esc(err.message) + '</div>';
      }
    };

    document.getElementById("impExcelFile").onchange = runPreview;
    document.getElementById("impBookCode").onchange = runPreview;
  }

  function openAbstractTriageModal(filteredList, currentIndex) {
    const a = filteredList[currentIndex];
    if (!a) return;

    const absWordCount = countWords(a.abstractText);
    const parsedAbs = parseStructuredAbstract(a.abstractText);
    const customPairs = Object.keys(a.customFields || {}).map(function (k) {
      return '<span class="badge badge-blue">' + esc(k) + ': ' + esc(a.customFields[k]) + '</span>';
    }).join(" ");

    const hasPrev = currentIndex > 0;
    const hasNext = currentIndex < filteredList.length - 1;
    const navHtml = [
      '<button type="button" class="btn btn-sm" id="triagePrevBtn"' + (hasPrev ? '' : ' disabled') + '>&larr; Prev</button>',
      '<span class="muted" style="font-size:0.8rem;font-weight:600;">' + (currentIndex + 1) + ' / ' + filteredList.length + '</span>',
      '<button type="button" class="btn btn-sm" id="triageNextBtn"' + (hasNext ? '' : ' disabled') + '>Next &rarr;</button>'
    ].join("");

    const layout = state.triageLayout || "split";
    const focusTab = state.triageFocusTab || "read";
    const fontSz = state.triageFontSize || "md";

    const toolbarHtml = [
      '<div class="triage-toolbar">',
      '  <div class="flex-row" style="gap:0.65rem;">',
      '    <span class="muted" style="font-size:0.78rem;font-weight:600;">View:</span>',
      '    <div class="triage-segmented" id="triageLayoutGroup" role="group" aria-label="Workspace Layout">',
      '      <button type="button" class="triage-seg-btn' + (layout === "split" ? " active" : "") + '" data-triage-layout="split" title="Side-by-side panes (drag center divider to resize)">Side-by-Side</button>',
      '      <button type="button" class="triage-seg-btn' + (layout === "stacked" ? " active" : "") + '" data-triage-layout="stacked" title="Full-width abstract on top, full-width comments below">Stacked</button>',
      '      <button type="button" class="triage-seg-btn' + (layout === "tabs" ? " active" : "") + '" data-triage-layout="tabs" title="Switch between full-width Abstract and full-width Decision">Focus Tabs</button>',
      '    </div>',
      '    <div class="triage-segmented' + (layout === "tabs" ? "" : " hidden") + '" id="triageFocusTabGroup" role="group" aria-label="Active Focus Pane">',
      '      <button type="button" class="triage-seg-btn' + (focusTab === "read" ? " active" : "") + '" data-triage-tab="read">1. Read Abstract</button>',
      '      <button type="button" class="triage-seg-btn' + (focusTab === "decide" ? " active" : "") + '" data-triage-tab="decide">2. Write Decision &amp; Comments</button>',
      '    </div>',
      '  </div>',
      '  <div class="flex-row" style="gap:0.65rem;">',
      '    <span class="muted' + (layout === "split" ? "" : " hidden") + '" id="triageResizeHint" style="font-size:0.76rem;">Tip: Drag center bar to widen either side</span>',
      '    <div class="triage-segmented" id="triageFontGroup" role="group" aria-label="Abstract Text Size">',
      '      <button type="button" class="triage-seg-btn' + (fontSz === "sm" ? " active" : "") + '" data-triage-font="sm" title="Compact reading text">A&minus;</button>',
      '      <button type="button" class="triage-seg-btn' + (fontSz === "md" ? " active" : "") + '" data-triage-font="md" title="Comfortable reading text">A</button>',
      '      <button type="button" class="triage-seg-btn' + (fontSz === "lg" ? " active" : "") + '" data-triage-font="lg" title="Large reading text">A+</button>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("");

    const leftPaneHtml = [
      '<div class="triage-pane-left" id="triagePaneLeft">',
      '  <div class="triage-meta-strip">',
      '    <div class="flex-row" style="justify-content:space-between;align-items:flex-start;">',
      '      <div>',
      '        <strong style="font-size:0.96rem;">' + esc(a.correspondingName) + '</strong> ' + statusBadge(a.status) + ' ' + statusBadge(a.leadDecision) + '<br>',
      '        <span class="mono muted">' + esc(a.correspondingEmail) + '</span>' + (a.affiliation ? ' &middot; <span class="muted">' + esc(a.affiliation) + '</span>' : ''),
      '      </div>',
      '      <button type="button" class="btn btn-sm" id="copyAuthorEmailBtn">Copy Email</button>',
      '    </div>',
      a.coAuthors ? '    <div style="font-size:0.84rem;margin-top:0.4rem;"><strong>Co-Authors:</strong> ' + esc(a.coAuthors) + '</div>' : '',
      '    <div class="flex-row" style="margin-top:0.45rem;">' + customPairs + ' <span class="badge">' + absWordCount.toLocaleString() + ' words</span>' + (a.keywords ? ' <span class="muted">Keywords: ' + esc(a.keywords) + '</span>' : '') + '</div>',
      '  </div>',
      parsedAbs.jumpBarHtml,
      '  <div class="abstract-reader">' + parsedAbs.html + '</div>',
      '</div>'
    ].join("");

    let rightScrollHtml = "";
    let rightFooterHtml = "";

    if (a.hasConflict) {
      rightScrollHtml = '<div class="coi-banner">AUTHOR CONFLICT OF INTEREST LOCK: You are listed as an author/co-author on this chapter. Screening deliberations and decision controls are hidden.</div>';
    } else if (a.myBookRole === "CO_EDITOR" || a.myBookRole === "LEAD_EDITOR") {
      const existingScreenings = (a.coEditorReviews || []).length === 0
        ? '<p class="muted" style="margin:0.2rem 0 0.5rem 0;">No Co-Editor screening recommendations recorded yet.</p>'
        : '<div class="table-wrap mb-1"><table class="data-table"><thead><tr><th>Editor</th><th>Recommendation</th><th>Notes</th></tr></thead><tbody>' +
          a.coEditorReviews.map(function (r) {
            return '<tr><td>' + esc(r.reviewerName) + '</td><td>' + statusBadge(r.recommendation) + '</td><td>' + esc(r.comment || "—") + '</td></tr>';
          }).join("") + '</tbody></table></div>';

      const coEditorInner = [
        '  <div class="field mt-1"><label>Screening Recommendation</label>',
        '    <select id="coEdRecSelect">',
        '      <option value="RECOMMEND_INVITE">RECOMMEND INVITE (FULL CHAPTER)</option>',
        '      <option value="RECOMMEND_INVITE_FRAMING">RECOMMEND INVITE WITH FRAMING SUGGESTIONS</option>',
        '      <option value="RECOMMEND_REJECT">RECOMMEND REJECT</option>',
        '    </select>',
        '  </div>',
        '  <div class="field"><label>Screening Rationale / Framing Notes</label><textarea id="coEdRecComment" class="triage-comment-box" style="min-height:150px;" placeholder="Strengths, fit with volume, or framing adjustments..."></textarea></div>',
        '  <button type="button" class="btn btn-primary" id="saveCoEdRecBtn">Save Screening Recommendation</button>'
      ].join("");

      const coEditorBlock = a.myBookRole === "LEAD_EDITOR"
        ? '<details class="triage-disclosure"' + ((a.coEditorReviews || []).length > 0 ? ' open' : '') + '><summary><span>Co-Editor Screenings (' + (a.coEditorReviews || []).length + ')</span><span class="muted" style="font-size:0.75rem;">Click to expand</span></summary>' + existingScreenings + coEditorInner + '</details>'
        : '<div class="subcard" style="background:#ffffff;"><strong>Co-Editor Screening Recommendation</strong>' + existingScreenings + coEditorInner + '</div>';

      const alreadyDecided = a.leadDecision && a.leadDecision !== "PENDING";
      const initialChoice = alreadyDecided ? a.leadDecision : "";
      const coAuthorMails = extractEmailsJs(a.coAuthors);
      const hasCoAuthorMail = coAuthorMails.length > 0;
      const canWithdrawAbsInvite = (a.myBookRole === "LEAD_EDITOR" && a.status === "INVITED_FULL_CHAPTER");

      if (a.myBookRole === "LEAD_EDITOR") {
        const initCommentWords = countWords(a.leadComment);
        rightScrollHtml = [
          alreadyDecided
            ? '<div class="callout" style="margin-bottom:0.85rem;padding:0.6rem 0.85rem;font-size:0.82rem;"><strong>Previously decided:</strong> ' + esc(a.leadDecision.replace(/_/g, " ")) + (a.lastEmailSentAt ? ' &middot; Emailed ' + esc(formatShortDateTime(a.lastEmailSentAt)) : '') + '. Email dispatch is unchecked below so note edits do not duplicate emails.</div>'
            : '',
          '<div class="field" style="margin-bottom:0.65rem;">',
          '  <label style="font-size:0.85rem;color:var(--blue-900);">1. Final Editorial Decision' + (alreadyDecided ? '' : ' <span class="muted" style="font-weight:400;">(select one)</span>') + '</label>',
          '  <div class="decision-cards" id="leadDecCards">',
          '    <button type="button" class="decision-card' + (initialChoice === "INVITED" ? " selected-invite" : "") + '" data-dec-choice="INVITED"><span class="decision-card-title">Invite Chapter</span><span class="decision-card-sub">Full chapter slot</span></button>',
          '    <button type="button" class="decision-card' + (initialChoice === "INVITED_WITH_FRAMING" ? " selected-framing" : "") + '" data-dec-choice="INVITED_WITH_FRAMING"><span class="decision-card-title">Invite + Framing</span><span class="decision-card-sub">With guidance notes</span></button>',
          '    <button type="button" class="decision-card' + (initialChoice === "REJECTED" ? " selected-reject" : "") + '" data-dec-choice="REJECTED"><span class="decision-card-title">Reject Abstract</span><span class="decision-card-sub">Decline proposal</span></button>',
          '  </div>',
          '  <input type="hidden" id="leadDecValue" value="' + esc(initialChoice) + '">',
          '</div>',
          '<div class="field">',
          '  <div class="flex-row" style="justify-content:space-between;margin-bottom:0.3rem;">',
          '    <label for="leadDecComment" style="margin:0;font-size:0.85rem;color:var(--blue-900);">2. Editorial Comments / Framing Guidance (<code>{{EDITOR_COMMENTS}}</code>)</label>',
          '    <span class="muted" id="leadCommentWordCount" style="font-size:0.78rem;">' + initCommentWords + ' words</span>',
          '  </div>',
          '  <textarea id="leadDecComment" class="triage-comment-box" placeholder="Write clear, constructive framing guidance or rejection feedback for the author...">' + esc(a.leadComment) + '</textarea>',
          '</div>',
          '<details class="triage-disclosure" id="leadCcDisclosure">',
          '  <summary><span>CC / Additional Recipients (Optional)</span><span class="badge" id="leadCcSummaryBadge">' + (hasCoAuthorMail ? (coAuthorMails.length + ' auto-CC') : 'None') + '</span></summary>',
          renderCcControlsHtml("leadAbs", true, hasCoAuthorMail, true),
          '</details>',
          '<details class="triage-disclosure" id="leadEmailPreviewDisclosure">',
          '  <summary><span>Preview Rendered Email</span><span class="muted" id="leadEmailSummaryLine" style="font-size:0.76rem;">Click to inspect before sending</span></summary>',
          '  <div class="email-preview-frame" id="liveEmailPreviewBox"></div>',
          '</details>',
          coEditorBlock
        ].join("");

        rightFooterHtml = [
          '<div id="leadConfirmHost"></div>',
          '<div class="flex-row" style="justify-content:space-between;align-items:center;">',
          '  <label style="display:inline-flex;gap:0.45rem;align-items:center;font-size:0.84rem;cursor:pointer;margin:0;">',
          '    <input type="checkbox" id="leadSendEmailChk"' + (alreadyDecided ? '' : ' checked') + ' style="width:auto;">',
          '    <span>' + (alreadyDecided ? 'Resend decision email via Gmail' : 'Send official decision email via Gmail') + '</span>',
          '  </label>',
          '  <div class="flex-row">',
          canWithdrawAbsInvite
            ? '    <button type="button" class="btn btn-danger btn-sm" id="withdrawAbsInviteBtn">Withdraw Invitation...</button>'
            : '',
          '    <button type="button" class="btn btn-primary" id="saveLeadDecBtn">' + (alreadyDecided ? 'Update Decision' : 'Record Final Decision') + '</button>',
          '  </div>',
          '</div>'
        ].join("");
      } else {
        rightScrollHtml = coEditorBlock + '<p class="muted"><em>As Co-Editor, your screening recommendation is visible to the Lead Editor for final decision.</em></p>';
      }
    } else {
      rightScrollHtml = [
        '<div class="subcard" style="background:#ffffff;">',
        '  <strong>Editorial Screening Status:</strong> ' + statusBadge(a.status) + '<br>',
        '  <div class="mt-1"><strong>Editorial Feedback / Notes:</strong><div style="white-space:pre-wrap;margin-top:0.35rem;">' + esc(a.leadComment || "Pending editorial screening.") + '</div></div>',
        '</div>'
      ].join("");
    }

    const rightPaneHtml = [
      '<div class="triage-pane-right" id="triagePaneRight">',
      '  <div class="triage-right-scroll">' + rightScrollHtml + '</div>',
      rightFooterHtml ? ('  <div class="triage-right-footer">' + rightFooterHtml + '</div>') : '',
      '</div>'
    ].join("");

    const bodyClasses = "triage-body layout-" + layout + " active-" + focusTab + " font-" + fontSz;
    const modalHtml = [
      toolbarHtml,
      '<div class="' + bodyClasses + '" id="triageBody" style="--triage-left:' + state.triageSplitPct + '%;">',
      leftPaneHtml,
      '  <div class="triage-resizer" id="triageResizer" title="Drag to resize panes (double-click to reset)"></div>',
      rightPaneHtml,
      '</div>'
    ].join("");

    openModal(
      '<span class="mono">' + esc(a.submissionId) + '</span> &mdash; ' + esc(a.chapterTitle),
      modalHtml,
      { fullscreen: true, headerActionsHtml: navHtml }
    );

    const triageBody = document.getElementById("triageBody");
    const initialCommentVal = a.leadComment || "";
    const initialDecisionVal = (a.leadDecision && a.leadDecision !== "PENDING") ? a.leadDecision : "";

    // Guard against accidentally losing typed comments on Prev / Next
    const navigateTo = function (targetIdx) {
      const commentBox = document.getElementById("leadDecComment");
      const decInput = document.getElementById("leadDecValue");
      const dirtyComment = commentBox && commentBox.value !== initialCommentVal;
      const dirtyDec = decInput && decInput.value !== initialDecisionVal;
      if ((dirtyComment || dirtyDec) && !window.confirm("You have unsaved decision or comment changes on " + a.submissionId + ". Leave without saving?")) {
        return;
      }
      openAbstractTriageModal(filteredList, targetIdx);
    };

    const prevBtn = document.getElementById("triagePrevBtn");
    const nextBtn = document.getElementById("triageNextBtn");
    if (prevBtn && hasPrev) prevBtn.onclick = function () { navigateTo(currentIndex - 1); };
    if (nextBtn && hasNext) nextBtn.onclick = function () { navigateTo(currentIndex + 1); };

    // Layout mode switcher (toggles CSS classes in-place — preserves all typed text!)
    Array.from(document.querySelectorAll("[data-triage-layout]")).forEach(function (btn) {
      btn.onclick = function () {
        const nextLayout = btn.getAttribute("data-triage-layout");
        state.triageLayout = nextLayout;
        try { localStorage.setItem("levms_v25_triage_layout", nextLayout); } catch (e) {}
        triageBody.classList.remove("layout-split", "layout-stacked", "layout-tabs");
        triageBody.classList.add("layout-" + nextLayout);
        Array.from(document.querySelectorAll("[data-triage-layout]")).forEach(function (b) {
          b.classList.toggle("active", b === btn);
        });
        const focusGroup = document.getElementById("triageFocusTabGroup");
        if (focusGroup) focusGroup.classList.toggle("hidden", nextLayout !== "tabs");
        const hint = document.getElementById("triageResizeHint");
        if (hint) hint.classList.toggle("hidden", nextLayout !== "split");
      };
    });

    // Focus tab switcher (Read Abstract vs Write Decision & Comments)
    Array.from(document.querySelectorAll("[data-triage-tab]")).forEach(function (btn) {
      btn.onclick = function () {
        const nextFocus = btn.getAttribute("data-triage-tab");
        state.triageFocusTab = nextFocus;
        triageBody.classList.remove("active-read", "active-decide");
        triageBody.classList.add("active-" + nextFocus);
        Array.from(document.querySelectorAll("[data-triage-tab]")).forEach(function (b) {
          b.classList.toggle("active", b === btn);
        });
      };
    });

    // Reading font-size toggle
    Array.from(document.querySelectorAll("[data-triage-font]")).forEach(function (btn) {
      btn.onclick = function () {
        const nextFont = btn.getAttribute("data-triage-font");
        state.triageFontSize = nextFont;
        try { localStorage.setItem("levms_v25_triage_font", nextFont); } catch (e) {}
        triageBody.classList.remove("font-sm", "font-md", "font-lg");
        triageBody.classList.add("font-" + nextFont);
        Array.from(document.querySelectorAll("[data-triage-font]")).forEach(function (b) {
          b.classList.toggle("active", b === btn);
        });
      };
    });

    // Draggable Split Divider
    const resizer = document.getElementById("triageResizer");
    if (resizer) {
      resizer.ondblclick = function () {
        state.triageSplitPct = 54;
        triageBody.style.setProperty("--triage-left", "54%");
        try { localStorage.setItem("levms_v25_triage_split", "54"); } catch (e) {}
      };
      resizer.onmousedown = function (ev) {
        ev.preventDefault();
        resizer.classList.add("is-dragging");
        document.body.style.cursor = "col-resize";
        document.body.style.userSelect = "none";
        const onMove = function (moveEv) {
          const rect = triageBody.getBoundingClientRect();
          if (!rect.width) return;
          const pct = Math.round(((moveEv.clientX - rect.left) / rect.width) * 100);
          const clamped = Math.max(32, Math.min(70, pct));
          state.triageSplitPct = clamped;
          triageBody.style.setProperty("--triage-left", clamped + "%");
        };
        const onUp = function () {
          resizer.classList.remove("is-dragging");
          document.body.style.cursor = "";
          document.body.style.userSelect = "";
          try { localStorage.setItem("levms_v25_triage_split", String(state.triageSplitPct)); } catch (e) {}
          document.removeEventListener("mousemove", onMove);
          document.removeEventListener("mouseup", onUp);
        };
        document.addEventListener("mousemove", onMove);
        document.addEventListener("mouseup", onUp);
      };
    }

    // Section Jump Pills inside Reading Pane
    Array.from(document.querySelectorAll("[data-jump-sec]")).forEach(function (pill) {
      pill.onclick = function () {
        const target = document.getElementById(pill.getAttribute("data-jump-sec"));
        if (target) target.scrollIntoView({ behavior: "smooth", block: "start" });
      };
    });

    const copyEmailBtn = document.getElementById("copyAuthorEmailBtn");
    if (copyEmailBtn) {
      copyEmailBtn.onclick = function () { copyToClipboard(a.correspondingEmail, "Copied " + a.correspondingEmail); };
    }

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
            await loadTabContent("abstracts");
            renderAll();
            const updatedList = getFilteredSortedAbstracts();
            const newIdx = updatedList.findIndex(function (x) { return x.abstractId === a.abstractId; });
            if (newIdx >= 0) openAbstractTriageModal(updatedList, newIdx);
            else closeModal();
            toast("Co-Editor screening saved.");
          } catch (err) {
            toast(err.message);
          }
        });
      };
    }

    const leadValEl = document.getElementById("leadDecValue");
    const leadCommentEl = document.getElementById("leadDecComment");
    const previewBox = document.getElementById("liveEmailPreviewBox");
    if (leadValEl && leadCommentEl && previewBox) {
      const updatePreview = function () {
        const wcEl = document.getElementById("leadCommentWordCount");
        if (wcEl) wcEl.textContent = countWords(leadCommentEl.value) + " words";

        const ccList = resolvePreviewCcList("leadAbs", a.correspondingEmail, a.bookCode, a.coAuthors, true);
        const ccBadge = document.getElementById("leadCcSummaryBadge");
        if (ccBadge) {
          ccBadge.textContent = ccList.length ? (ccList.length + " CC") : "None";
          ccBadge.className = ccList.length ? "badge badge-blue" : "badge";
        }

        const dec = leadValEl.value;
        const sumLine = document.getElementById("leadEmailSummaryLine");
        if (!dec) {
          if (sumLine) sumLine.textContent = "Select a decision first";
          previewBox.innerHTML = '<div class="email-preview-body muted">Select a decision card above (Invite, Invite + Framing, or Reject) to preview the exact email that will be sent.</div>';
          return;
        }
        const bk = getBookByCode(a.bookCode) || { title: a.bookCode, manuscriptDeadline: "" };
        const tplKey = dec === "INVITED" ? "ABSTRACT_INVITE" : (dec === "INVITED_WITH_FRAMING" ? "ABSTRACT_INVITE_FRAMING" : "ABSTRACT_REJECT");
        const tpl = findTemplateForBook(tplKey, a.bookCode);
        const baseUrl = ((state.systemHealth && state.systemHealth.frontendUrl) || window.location.href.split("?")[0]).replace(/\/?$/, "/");
        const vars = {
          AUTHOR_NAME: a.correspondingName,
          BOOK_TITLE: bk.title || a.bookCode,
          BOOK_CODE: a.bookCode,
          SUBMISSION_ID: a.submissionId,
          CHAPTER_TITLE: a.chapterTitle,
          EDITOR_COMMENTS: leadCommentEl.value.trim() || "(No editorial comments entered yet)",
          DEADLINE: bk.manuscriptDeadline || "See portal for schedule",
          ACTION_URL: dec === "REJECTED" ? baseUrl : (baseUrl + "?authorToken=<one-click-author-token>"),
          PORTAL_URL: baseUrl
        };
        const subj = tpl ? interpolateJs(tpl.subjectTemplate, vars) : ("[" + a.bookCode + "] " + dec + " (" + a.submissionId + ")");
        const body = tpl ? interpolateJs(tpl.bodyTemplate, vars) : vars.EDITOR_COMMENTS;
        if (sumLine) sumLine.textContent = "To: " + a.correspondingEmail + (ccList.length ? (" +" + ccList.length + " CC") : "");

        previewBox.innerHTML = [
          '<div class="email-preview-head">',
          '  <div><strong>To:</strong> ' + esc(a.correspondingName) + ' &lt;' + esc(a.correspondingEmail) + '&gt;</div>',
          ccList.length ? '  <div><strong>CC:</strong> ' + esc(ccList.join(", ")) + '</div>' : '',
          '  <div><strong>Subject:</strong> ' + esc(subj) + '</div>',
          '</div>',
          '<div class="email-preview-body" style="max-height:280px;">' + esc(body) + '</div>'
        ].join("");
      };

      Array.from(document.querySelectorAll("[data-dec-choice]")).forEach(function (card) {
        card.onclick = function () {
          const val = card.getAttribute("data-dec-choice");
          leadValEl.value = val;
          Array.from(document.querySelectorAll("[data-dec-choice]")).forEach(function (c) {
            c.classList.remove("selected-invite", "selected-framing", "selected-reject");
          });
          if (val === "INVITED") card.classList.add("selected-invite");
          else if (val === "INVITED_WITH_FRAMING") card.classList.add("selected-framing");
          else if (val === "REJECTED") card.classList.add("selected-reject");
          document.getElementById("leadConfirmHost").innerHTML = "";
          updatePreview();
        };
      });

      leadCommentEl.oninput = updatePreview;
      ["leadAbsCcEmails", "leadAbsCcCoAuthors", "leadAbsCcBookTeam"].forEach(function (cid) {
        const el = document.getElementById(cid);
        if (el) { el.oninput = updatePreview; el.onchange = updatePreview; }
      });
      updatePreview();

      const executeSaveDecision = function (btnEl) {
        const dec = leadValEl.value;
        const sendNow = document.getElementById("leadSendEmailChk").checked;
        withBtnBusy(btnEl, sendNow ? "Saving & sending..." : "Saving...", async function () {
          try {
            const ccData = collectCcPayload("leadAbs", true);
            const res = await window.LEVMS_API.call("submitLeadAbstractDecision", Object.assign({
              abstractId: a.abstractId,
              decision: dec,
              leadComment: leadCommentEl.value,
              sendEmail: sendNow
            }, ccData));
            await Promise.all([loadTabContent("abstracts"), loadTabContent("manuscripts")]);
            renderAll();
            const nextFiltered = getFilteredSortedAbstracts();
            if (nextFiltered.length > 0 && currentIndex < nextFiltered.length) {
              openAbstractTriageModal(nextFiltered, Math.min(currentIndex, nextFiltered.length - 1));
            } else {
              closeModal();
            }
            toast("Decision saved (" + res.status + ")." + (res.emailSent ? " Email sent." : " (No email sent)") + (res.ccSent ? " CC: " + res.ccSent + "." : "") + (res.emailWarning ? " Note: " + res.emailWarning : ""), 6500);
          } catch (err) {
            toast(err.message, 6500);
          }
        });
      };

      document.getElementById("saveLeadDecBtn").onclick = function (e) {
        const dec = leadValEl.value;
        if (!dec) {
          toast("Please select a decision card (Invite, Invite + Framing, or Reject) first.");
          return;
        }
        const sendNow = document.getElementById("leadSendEmailChk").checked;
        if (!sendNow) {
          executeSaveDecision(e.currentTarget);
          return;
        }
        const ccList = resolvePreviewCcList("leadAbs", a.correspondingEmail, a.bookCode, a.coAuthors, true);
        const host = document.getElementById("leadConfirmHost");
        host.innerHTML = [
          '<div class="confirm-box mb-1" style="margin-top:0;">',
          '  <strong>Confirm Email Dispatch:</strong> Record <code>' + esc(dec.replace(/_/g, " ")) + '</code> and email <strong>' + esc(a.correspondingEmail) + '</strong>' + (ccList.length ? ' (CC: ' + esc(ccList.join(", ")) + ')' : '') + '?',
          '  <div class="flex-row mt-1">',
          '    <button type="button" class="btn btn-primary btn-sm" id="confirmDispatchDecBtn">Yes, Save &amp; Send Email</button>',
          '    <button type="button" class="btn btn-sm" id="cancelDispatchDecBtn">Cancel</button>',
          '  </div>',
          '</div>'
        ].join("");
        document.getElementById("cancelDispatchDecBtn").onclick = function () { host.innerHTML = ""; };
        document.getElementById("confirmDispatchDecBtn").onclick = function (ev) { executeSaveDecision(ev.currentTarget); };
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

  // ---- 4. MANUSCRIPTS, KPI STRIP, MULTI-FILE SUBMISSIONS, RUBRICS & REMINDERS ----
  function getFilteredSortedManuscripts() {
    const q = (state.msSearch || "").toLowerCase().trim();
    const stFilter = state.msStatusFilter || "ALL";
    const list = state.manuscripts.filter(function (m) {
      if (stFilter === "SUBMITTED_ANY") {
        if (m.status !== "MANUSCRIPT_SUBMITTED" && m.status !== "REVISED_SUBMITTED") return false;
      } else if (stFilter === "CLOSED_ANY") {
        if (m.status !== "INVITATION_WITHDRAWN" && m.status !== "REJECTED") return false;
      } else if (stFilter !== "ALL" && m.status !== stFilter) {
        return false;
      }
      if (!q) return true;
      return [m.submissionId, m.chapterTitle, m.correspondingName, m.correspondingEmail, m.status].join(" ").toLowerCase().indexOf(q) !== -1;
    });
    const sortKey = state.msSort.key || "submissionId";
    const dir = state.msSort.dir === "desc" ? -1 : 1;
    list.sort(function (a, b) {
      return naturalCompare(a[sortKey], b[sortKey]) * dir;
    });
    return list;
  }

  function renderManuscriptsView(container) {
    const counts = {
      ALL: state.manuscripts.length,
      AWAITING_MANUSCRIPT: 0,
      SUBMITTED_ANY: 0,
      UNDER_REVIEW: 0,
      REVIEWS_COMPLETED: 0,
      REVISION_REQUESTED: 0,
      ACCEPTED: 0,
      CLOSED_ANY: 0
    };
    state.manuscripts.forEach(function (m) {
      if (m.status === "AWAITING_MANUSCRIPT") counts.AWAITING_MANUSCRIPT++;
      else if (m.status === "MANUSCRIPT_SUBMITTED" || m.status === "REVISED_SUBMITTED") counts.SUBMITTED_ANY++;
      else if (m.status === "UNDER_REVIEW") counts.UNDER_REVIEW++;
      else if (m.status === "REVIEWS_COMPLETED") counts.REVIEWS_COMPLETED++;
      else if (m.status === "REVISION_REQUESTED") counts.REVISION_REQUESTED++;
      else if (m.status === "ACCEPTED") counts.ACCEPTED++;
      else if (m.status === "INVITATION_WITHDRAWN" || m.status === "REJECTED") counts.CLOSED_ANY++;
    });

    const stFilter = state.msStatusFilter || "ALL";
    const kpis = [
      { key: "ALL", label: "Total Chapters", value: counts.ALL, cls: "kpi-slate" },
      { key: "AWAITING_MANUSCRIPT", label: "Awaiting Upload", value: counts.AWAITING_MANUSCRIPT, cls: "kpi-amber" },
      { key: "SUBMITTED_ANY", label: "Uploaded", value: counts.SUBMITTED_ANY, cls: "kpi-blue" },
      { key: "UNDER_REVIEW", label: "Under Review", value: counts.UNDER_REVIEW, cls: "kpi-blue" },
      { key: "REVIEWS_COMPLETED", label: "Reviews Done", value: counts.REVIEWS_COMPLETED, cls: "kpi-green" },
      { key: "REVISION_REQUESTED", label: "Revisions", value: counts.REVISION_REQUESTED, cls: "kpi-amber" },
      { key: "ACCEPTED", label: "Accepted", value: counts.ACCEPTED, cls: "kpi-green" },
      { key: "CLOSED_ANY", label: "Withdrawn / Rej.", value: counts.CLOSED_ANY, cls: "kpi-red" }
    ];

    const kpiHtml = '<div class="kpi-strip">' + kpis.map(function (k) {
      const act = stFilter === k.key ? " active" : "";
      return '<button type="button" class="kpi-card ' + k.cls + act + '" data-ms-kpi="' + k.key + '"><span class="kpi-value">' + k.value + '</span><span class="kpi-label">' + k.label + '</span></button>';
    }).join("") + '</div>';

    const headerBtns = [
      isAdminOrLead() ? '<button class="btn btn-primary" id="openDirectInviteBtn">+ Direct Invite Chapter</button>' : '',
      state.manuscripts.length > 0 ? '<button class="btn" id="exportMsBtn">Export .xlsx</button>' : ''
    ].join(" ");

    const sortArrow = function (k) {
      if (state.msSort.key !== k) return "";
      return state.msSort.dir === "asc" ? " &uarr;" : " &darr;";
    };

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Invited Full Chapters &amp; Double-Blind Peer Review</h2><div class="flex-row">' + headerBtns + '</div></div>',
      '  <div class="panel-body">',
      kpiHtml,
      '    <div class="filter-bar">',
      '      <input type="search" id="msSearchInput" placeholder="Search chapter ID, title, author, or status..." value="' + esc(state.msSearch || "") + '">',
      '      <span class="muted" id="msMatchCount"></span>',
      '    </div>',
      '    <div class="table-wrap">',
      '      <table class="data-table">',
      '        <thead><tr>',
      '          <th class="sortable-th" data-ms-sort="submissionId">ID / Round' + sortArrow("submissionId") + '</th>',
      '          <th class="sortable-th" data-ms-sort="chapterTitle">Chapter Title &amp; Files' + sortArrow("chapterTitle") + '</th>',
      '          <th class="sortable-th" data-ms-sort="correspondingEmail">Author &amp; Deadline' + sortArrow("correspondingEmail") + '</th>',
      '          <th class="sortable-th" data-ms-sort="status">Status' + sortArrow("status") + '</th>',
      '          <th>Reviews</th>',
      '          <th>Action</th>',
      '        </tr></thead>',
      '        <tbody id="msTableBody"></tbody>',
      '      </table>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    renderManuscriptsTableRowsOnly();

    Array.from(container.querySelectorAll("[data-ms-kpi]")).forEach(function (btn) {
      btn.onclick = function () {
        const key = btn.getAttribute("data-ms-kpi");
        state.msStatusFilter = (state.msStatusFilter === key && key !== "ALL") ? "ALL" : key;
        renderManuscriptsView(container);
      };
    });

    Array.from(container.querySelectorAll("[data-ms-sort]")).forEach(function (th) {
      th.onclick = function () {
        const key = th.getAttribute("data-ms-sort");
        if (state.msSort.key === key) {
          state.msSort.dir = state.msSort.dir === "asc" ? "desc" : "asc";
        } else {
          state.msSort = { key: key, dir: "asc" };
        }
        renderManuscriptsView(container);
      };
    });

    document.getElementById("msSearchInput").oninput = function (e) {
      state.msSearch = e.target.value;
      renderManuscriptsTableRowsOnly();
    };

    const dirBtn = document.getElementById("openDirectInviteBtn");
    if (dirBtn) dirBtn.onclick = openDirectInviteModal;
    const expMsBtn = document.getElementById("exportMsBtn");
    if (expMsBtn) {
      expMsBtn.onclick = function () {
        try {
          window.LEVMS_EXCEL.exportManuscriptsToXlsx(getFilteredSortedManuscripts(), state.selectedBookCode);
          toast("Exported manuscripts to Excel (.xlsx).");
        } catch (err) { toast(err.message); }
      };
    }
  }

  function renderManuscriptsTableRowsOnly() {
    const tbody = document.getElementById("msTableBody");
    const countEl = document.getElementById("msMatchCount");
    if (!tbody) return;
    const filtered = getFilteredSortedManuscripts();
    if (countEl) countEl.textContent = "Showing " + filtered.length + " of " + state.manuscripts.length;

    if (filtered.length === 0) {
      tbody.innerHTML = '<tr><td colspan="6" class="muted">No invited full-chapter manuscripts match the current view.</td></tr>';
      return;
    }

    tbody.innerHTML = filtered.map(function (m) {
      const origIdx = state.manuscripts.indexOf(m);
      const coi = m.hasConflict ? ' <span class="badge badge-red">COI Lock</span>' : '';
      const activeFiles = m.activeFiles || [];
      const anonFile = activeFiles.find(function (f) { return f.category === "ANONYMOUS_MANUSCRIPT"; });
      const wcBadge = anonFile ? renderWordCountBadge(anonFile.wordCount) : '';
      const fileSummary = activeFiles.length > 0
        ? activeFiles.length + ' active file(s) &middot; ' + esc(m.currentVersionLabel)
        : 'Awaiting author upload';

      const activeRevs = (m.reviews || []).filter(function (r) { return r.status !== "WITHDRAWN" && r.status !== "DECLINED_INVITE"; });
      const doneRevs = activeRevs.filter(function (r) { return r.status === "COMPLETED"; });
      const revSummary = activeRevs.length === 0
        ? '<span class="muted">None assigned</span>'
        : '<strong>' + doneRevs.length + '/' + activeRevs.length + '</strong> completed';

      return [
        '<tr>',
        '  <td class="mono"><strong>' + esc(m.submissionId) + '</strong><br><span class="muted">' + esc(m.bookCode) + ' &middot; R' + esc(m.currentRound) + '</span></td>',
        '  <td><strong>' + esc(m.chapterTitle) + '</strong>' + coi + '<br><span class="muted">' + fileSummary + '</span>' + wcBadge + '</td>',
        '  <td>' + esc(m.correspondingName || m.correspondingEmail) + '<br><span class="mono muted">' + esc(m.correspondingEmail) + '</span>' + (m.deadlineDate ? '<br><span class="muted" style="font-size:0.78rem;">Due: ' + esc(formatDateDisplay(m.deadlineDate)) + '</span>' : '') + '</td>',
        '  <td>' + statusBadge(m.status) + '</td>',
        '  <td>' + revSummary + '</td>',
        '  <td><button class="btn btn-primary btn-sm" data-ms-idx="' + origIdx + '">Open Workspace</button></td>',
        '</tr>'
      ].join("");
    }).join("");

    Array.from(tbody.querySelectorAll("[data-ms-idx]")).forEach(function (btn) {
      btn.onclick = function () {
        openManuscriptModal(state.manuscripts[Number(btn.getAttribute("data-ms-idx"))]);
      };
    });
  }

  function openReminderModal(opts) {
    const isAuthor = opts.targetType === "AUTHOR";
    const title = isAuthor
      ? ("Send Friendly Reminder to Author &mdash; " + esc(opts.submissionId))
      : ("Send Friendly Reminder to Reviewer &mdash; " + esc(opts.recipientName));

    openModal(title, [
      '<div class="callout">',
      '  <strong>Includes Active One-Click Link:</strong> Sends your <code>' + (isAuthor ? 'AUTHOR_REMINDER' : 'REVIEWER_REMINDER') + '</code> template directly to <strong>' + esc(opts.recipientEmail) + '</strong> with their live one-click portal URL.',
      '</div>',
      '<form id="sendReminderForm">',
      '  <div class="field"><label>Personal Reminder Note (<code>{{EDITOR_COMMENTS}}</code>)</label>',
      '    <textarea id="remCustomMsg" rows="4">' + esc(isAuthor
        ? "We hope your chapter drafting is progressing smoothly. Please upload your Title Page and anonymized manuscript via the one-click link below by the deadline, or let us know if you need any assistance."
        : "We hope you are well. This is a gentle reminder regarding your peer review. Please let us know if you need a brief extension—we greatly appreciate your time and expertise.") + '</textarea>',
      '  </div>',
      renderCcControlsHtml("remSend", isAuthor, isAuthor && extractEmailsJs(opts.coAuthors).length > 0),
      '  <div class="flex-row">',
      '    <button type="submit" class="btn btn-primary">Send Reminder Email</button>',
      '    <button type="button" class="btn" id="remBackBtn">Back to Chapter</button>',
      '  </div>',
      '</form>'
    ].join(""));

    document.getElementById("remBackBtn").onclick = function () {
      if (opts.returnMs) openManuscriptModal(opts.returnMs);
      else closeModal();
    };
    document.getElementById("sendReminderForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Sending reminder...", async function () {
        try {
          const ccData = collectCcPayload("remSend", isAuthor);
          const res = await window.LEVMS_API.call("sendReminderEmail", Object.assign({
            targetType: opts.targetType,
            manuscriptId: opts.manuscriptId || "",
            reviewId: opts.reviewId || "",
            customMessage: document.getElementById("remCustomMsg").value.trim()
          }, ccData));
          toast(res.emailSent ? ("Reminder sent to " + opts.recipientEmail + (res.ccSent ? " (CC: " + res.ccSent + ")" : "") + ".") : (res.emailWarning || "Reminder could not be sent."), 6000);
          if (opts.returnMs) openManuscriptModal(opts.returnMs);
          else closeModal();
        } catch (err) {
          toast(err.message, 6500);
        }
      });
    };
  }

  function openDirectInviteModal() {
    const leadBooks = (state.books || []).filter(function (b) { return b.myBookRole === "LEAD_EDITOR"; });
    if (!leadBooks.length) {
      toast("Only a Lead Editor or Admin of an active volume can send direct chapter invitations.");
      return;
    }
    const bookOpts = leadBooks.map(function (b) {
      const sel = b.bookCode === state.selectedBookCode ? " selected" : "";
      return '<option value="' + esc(b.bookCode) + '"' + sel + '>' + esc(b.bookCode + " — " + b.title) + '</option>';
    }).join("");

    const defaultBook = leadBooks.find(function (b) { return b.bookCode === state.selectedBookCode; }) || leadBooks[0];

    openModal("Direct Full-Chapter Invitation (Bypass Abstract Screening)", [
      '<div class="callout">',
      '  <strong>Direct Commissioned Contribution:</strong> Creates an invited chapter record and <code>AWAITING_MANUSCRIPT</code> upload slot immediately, and dispatches a one-click submission link (<code>?authorToken=...</code>).',
      '</div>',
      '<form id="directInviteForm">',
      '  <div class="form-grid">',
      '    <div class="field"><label>Target Edited Volume *</label><select id="dirBookCode" required>' + bookOpts + '</select></div>',
      '    <div class="field"><label>Custom Chapter ID (Optional &mdash; e.g., LTI2027-Ch03)</label><input type="text" id="dirCustomSubId" placeholder="Leave blank for auto SUB-038"></div>',
      '    <div class="field"><label>Corresponding Author Full Name *</label><input type="text" id="dirName" required></div>',
      '    <div class="field"><label>Corresponding Author Email *</label><input type="email" id="dirEmail" required></div>',
      '    <div class="field"><label>Affiliation</label><input type="text" id="dirAffil"></div>',
      '    <div class="field"><label>Full Chapter Deadline</label><input type="date" id="dirDeadline" value="' + esc(toIsoDateForInput(defaultBook.manuscriptDeadline)) + '"></div>',
      '  </div>',
      '  <div class="field"><label>Co-Authors (Optional &mdash; include emails if you wish to auto-CC them)</label><input type="text" id="dirCoAuthors"></div>',
      '  <div class="field"><label>Invited Chapter Title *</label><input type="text" id="dirTitle" required></div>',
      '  <div class="field"><label>Brief Topic Summary / Abstract Note (Optional)</label><textarea id="dirAbstract" rows="3"></textarea></div>',
      '  <div class="field"><label>Editorial Framing Guidance / Personal Invitation Note (<code>{{EDITOR_COMMENTS}}</code>)</label><textarea id="dirComments" rows="3"></textarea></div>',
      renderCcControlsHtml("dirInv", true, false),
      '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.85rem;">',
      '    <input type="checkbox" id="dirSendEmailChk" checked style="width:auto;"> <span>Send official invitation email with One-Click Upload Link immediately</span>',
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
    openModal("Withdraw Chapter Invitation &mdash; " + esc(target.submissionId), [
      '<div class="coi-banner" style="margin-bottom:0.85rem;">',
      '  <strong>Confirm Chapter Invitation Withdrawal:</strong> This immediately revokes the author&rsquo;s one-click upload link (and any pending reviewer links) and marks <strong>' + esc(target.submissionId + " — " + target.chapterTitle) + '</strong> as <code>INVITATION WITHDRAWN</code>.',
      '</div>',
      '<form id="withdrawChapterForm">',
      '  <div class="field"><label>Editorial Reason / Courtesy Note to Author (<code>{{EDITOR_COMMENTS}}</code>)</label>',
      '    <textarea id="wdChapReason" rows="3" placeholder="Explain briefly why the invitation or slot is being closed..."></textarea>',
      '  </div>',
      renderCcControlsHtml("wdChap", true, hasCoMail),
      '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.85rem;">',
      '    <input type="checkbox" id="wdChapSendEmail" checked style="width:auto;"> <span>Send courtesy withdrawal notification email to ' + esc(target.correspondingEmail) + '</span>',
      '  </label>',
      '  <div class="flex-row">',
      '    <button type="submit" class="btn btn-danger-solid">Confirm &amp; Withdraw Chapter Invitation</button>',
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
    openModal("Withdraw Peer Reviewer Invitation &mdash; " + esc(revObj.reviewerName), [
      '<div class="callout">',
      '  <strong>Revoke Reviewer Access:</strong> Immediately deactivates <strong>' + esc(revObj.reviewerName) + '</strong>&rsquo;s (<code>' + esc(revObj.reviewerEmail) + '</code>) one-click review link for <strong>' + esc(msObj.submissionId) + '</strong> and marks the assignment <code>WITHDRAWN</code>.',
      '</div>',
      '<form id="withdrawReviewerForm">',
      '  <div class="field"><label>Optional Courtesy Note to Reviewer (<code>{{EDITOR_COMMENTS}}</code>)</label>',
      '    <textarea id="wdRevReason" rows="3">We have reached the required number of completed reviews for this round, so you no longer need to complete this review. Thank you sincerely for your willingness to help.</textarea>',
      '  </div>',
      renderCcControlsHtml("wdRev", false, false),
      '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.85rem;">',
      '    <input type="checkbox" id="wdRevSendEmail" checked style="width:auto;"> <span>Send courtesy notification email to reviewer (' + esc(revObj.reviewerEmail) + ')</span>',
      '  </label>',
      '  <div class="flex-row">',
      '    <button type="submit" class="btn btn-danger-solid">Withdraw Reviewer Invitation</button>',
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

  function wireLiveWordCountPreview(inputId, outputId) {
    const inp = document.getElementById(inputId);
    const out = document.getElementById(outputId);
    if (!inp || !out) return;
    inp.addEventListener("change", async function () {
      const f = inp.files && inp.files[0];
      if (!f) { out.innerHTML = ""; return; }
      out.innerHTML = '<span class="muted"><span class="inline-spinner"></span>Checking word count...</span>';
      try {
        const info = await window.LEVMS_DOCX.inspectDocxWordCount(f);
        if (!info) { out.innerHTML = ""; return; }
        if (info.exceedsWordLimit) {
          out.innerHTML = '<span class="badge badge-amber">Detected ' + info.wordCount.toLocaleString() + ' words &mdash; exceeds the ' + info.softMax.toLocaleString() + '-word guideline</span>';
        } else {
          out.innerHTML = '<span class="badge badge-green">Detected ' + info.wordCount.toLocaleString() + ' words (within ' + info.softMax.toLocaleString() + '-word limit)</span>';
        }
      } catch (e) {
        out.innerHTML = "";
      }
    });
  }

  function openManuscriptModal(m) {
    const isAuthor = state.user && state.user.email === String(m.correspondingEmail).toLowerCase();
    const activeFiles = m.activeFiles || [];
    const bk = getBookByCode(m.bookCode);
    const reviewSchema = m.reviewFormSchema || (bk && bk.reviewFormSchema) || [];

    const filesSectionHtml = activeFiles.length === 0
      ? '<div class="subcard"><span class="badge badge-outline">No submission files uploaded yet</span></div>'
      : '<div class="subcard"><strong>Current Submission Package (Round ' + esc(m.currentRound) + ')</strong><div class="file-list-grid mt-1">' +
        activeFiles.map(function (f) {
          const visBadge = f.confidential
            ? '<span class="badge badge-lock">Editor-Only</span>'
            : '<span class="badge badge-blue">Reviewable (' + esc(f.versionLabel) + ')</span>';
          const wcBadge = renderWordCountBadge(f.wordCount);
          return [
            '<div class="file-card">',
            '  <div><strong>' + esc(f.categoryLabel) + '</strong><br>' + visBadge + wcBadge + '<br><span class="mono muted">' + esc(f.fileName) + '</span></div>',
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
          '      <div id="upAnonWordCount" class="mt-1"></div>',
          '    </div>',
          '    <div class="upload-slot confidential">',
          '      <label><strong>2. Title Page &amp; Author Bios (.docx / .pdf)</strong></label>',
          '      <div class="muted mb-1">Locked to Editors only &mdash; blocked from reviewers.</div>',
          '      <input type="file" id="upTitlePage" accept=".docx,.pdf">',
          '    </div>',
          '    <div class="upload-slot">',
          '      <label><strong>3. Figures, Tables &amp; Appendices</strong></label>',
          '      <div class="muted mb-1">Optional (.docx, .pdf, .xlsx, .png, .zip) &mdash; ensure anonymized.</div>',
          '      <input type="file" id="upFigures" accept=".docx,.pdf,.xlsx,.csv,.png,.jpg,.zip">',
          '    </div>',
          '    <div class="upload-slot">',
          '      <label><strong>4. Anonymized Response to Reviewers</strong></label>',
          '      <div class="muted mb-1">For Round 2+ revisions (.docx / .pdf) &mdash; shared with reviewers.</div>',
          '      <input type="file" id="upResponseLetter" accept=".docx,.pdf">',
          '    </div>',
          '  </div>',
          '  <div class="field"><label style="display:flex;gap:0.45rem;align-items:center;"><input type="checkbox" id="declBlind" checked style="width:auto;"> I confirm the Anonymous Manuscript, Figures, and Response Letter contain no author names or identifying metadata.</label></div>',
          '  <div class="field"><label style="display:flex;gap:0.45rem;align-items:center;"><input type="checkbox" id="declEthics" checked style="width:auto;"> I confirm institutional ethics approval and third-party copyright permissions where applicable.</label></div>',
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

      const revCards = (m.reviews || []).length === 0
        ? '<p class="muted">No peer reviewers invited yet.</p>'
        : m.reviews.map(function (r, rIdx) {
            const isRevActive = (r.status !== "WITHDRAWN" && r.status !== "DECLINED_INVITE");
            const canWithdrawRev = (r.status !== "COMPLETED" && r.status !== "WITHDRAWN");
            const canRemindRev = (r.status === "INVITED" || r.status === "ACCEPTED_INVITE");
            const sharedIds = r.sharedFileIds || [];

            const fileToggles = !isRevActive
              ? '<span class="muted">Access closed</span>'
              : (reviewableFiles.length === 0
                  ? '<span class="muted">No reviewable files uploaded yet</span>'
                  : '<div class="flex-row" style="gap:0.75rem;margin-top:0.35rem;">' +
                    reviewableFiles.map(function (f) {
                      const chk = sharedIds.indexOf(f.fileId) !== -1 ? " checked" : "";
                      return '<label style="display:inline-flex;align-items:center;gap:0.3rem;font-size:0.8rem;cursor:pointer;"><input type="checkbox" data-rev-share="' + esc(r.reviewId) + '" value="' + esc(f.fileId) + '"' + chk + ' style="width:auto;"> ' + esc(f.categoryLabel) + ' (' + esc(f.versionLabel) + ')</label>';
                    }).join("") +
                    '<button type="button" class="btn btn-sm" data-save-rev-files="' + esc(r.reviewId) + '">Save Files</button></div>');

            const revActions = [
              isRevActive ? '<button type="button" class="btn btn-sm" data-copy-rev-link="' + esc(r.reviewId) + '">Copy Link</button>' : '',
              isRevActive ? '<button type="button" class="btn btn-sm" data-rotate-rev-link="' + esc(r.reviewId) + '">Rotate Link</button>' : '',
              canRemindRev ? '<button type="button" class="btn btn-sm" data-remind-rev-idx="' + rIdx + '">Remind...</button>' : '',
              canWithdrawRev ? '<button type="button" class="btn btn-danger btn-sm" data-withdraw-rev-idx="' + rIdx + '">Withdraw</button>' : ''
            ].join(" ");

            const rubricHtml = renderRubricResponsesHtml(r.formResponses, reviewSchema);
            const feedbackBlock = (r.status === "COMPLETED" || rubricHtml || r.commentsToAuthor || r.confidentialComments)
              ? [
                  '<div class="mt-1" style="border-top:1px solid #e2e8f0;padding-top:0.65rem;">',
                  rubricHtml ? '  <strong style="font-size:0.84rem;">Qualitative Rubric Responses</strong>' + rubricHtml : '',
                  '  <div class="subcard" style="background:#ffffff;margin-bottom:0.5rem;"><strong>Comments to Author:</strong><div style="white-space:pre-wrap;margin-top:0.25rem;">' + esc(r.commentsToAuthor || "—") + '</div></div>',
                  r.confidentialComments ? '  <div class="subcard" style="background:#fffbeb;border-color:#fde68a;margin-bottom:0;"><strong>Confidential to Editors:</strong><div style="white-space:pre-wrap;margin-top:0.25rem;">' + esc(r.confidentialComments) + '</div></div>' : '',
                  '</div>'
                ].join("")
              : "";

            return [
              '<div class="subcard">',
              '  <div class="flex-row" style="justify-content:space-between;align-items:flex-start;">',
              '    <div>',
              '      <strong>' + esc(r.reviewerName) + '</strong> <span class="mono muted">&lt;' + esc(r.reviewerEmail) + '&gt;</span> ',
              '      <span class="badge">R' + esc(r.round) + '</span> ' + statusBadge(r.status) + (r.recommendation ? ' ' + statusBadge(r.recommendation) : ''),
              (r.dueDate ? '<div class="muted" style="font-size:0.79rem;margin-top:0.15rem;">Due: ' + esc(formatDateDisplay(r.dueDate)) + (r.submittedAt ? ' &middot; Submitted ' + esc(formatShortDateTime(r.submittedAt)) : '') + '</div>' : ''),
              '    </div>',
              '    <div class="flex-row">' + revActions + '</div>',
              '  </div>',
              '  <div id="revLinkBox-' + esc(r.reviewId) + '" class="mt-1 mono"></div>',
              '  <div class="mt-1" style="font-size:0.82rem;"><strong>Shared Files:</strong> ' + fileToggles + '</div>',
              feedbackBlock,
              '</div>'
            ].join("");
          }).join("");

      const checklistHtml = activeFiles.length === 0
        ? '<div class="muted mb-1"><em>Note: Author has not uploaded files yet. You can still invite a reviewer and enable shared files once uploaded.</em></div>'
        : '<div class="field"><label>Select Files to Release to This Reviewer</label>' +
          activeFiles.map(function (f) {
            if (f.confidential) {
              return '<div class="share-check-row" style="opacity:0.72;"><span><input type="checkbox" disabled style="width:auto;"> ' + esc(f.categoryLabel) + ' (<code>' + esc(f.fileName) + '</code>)</span><span class="badge badge-lock">Blocked &mdash; Editor Only</span></div>';
            }
            const defChk = f.defaultReviewerShare !== false ? " checked" : "";
            return '<label class="share-check-row" style="cursor:pointer;"><span><input type="checkbox" class="inv-share-chk" value="' + esc(f.fileId) + '"' + defChk + ' style="width:auto;"> <strong>' + esc(f.categoryLabel) + '</strong> (<code>' + esc(f.fileName) + '</code>)</span><span class="badge badge-blue">Double-Blind Safe</span></label>';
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
        '  <div class="field"><label>Optional Personal Note (<code>{{EDITOR_COMMENTS}}</code>)</label><input type="text" id="invRevNote" placeholder="Optional note included in invitation email..."></div>',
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
            '        <option value="">-- Select Manuscript Decision --</option>',
            '        <option value="REVISION_REQUESTED">REQUEST REVISION (Opens Next Round)</option>',
            '        <option value="ACCEPTED">ACCEPT CHAPTER FOR PUBLICATION</option>',
            '        <option value="REJECTED">REJECT MANUSCRIPT</option>',
            '      </select>',
            '    </div>',
            '    <div class="field"><label>Revision / Production Deadline</label><input type="date" id="msNextDeadline" value="' + esc(toIsoDateForInput(m.deadlineDate)) + '"></div>',
            '  </div>',
            '  <div class="field"><label>Editorial Decision Letter / Synthesis (<code>{{EDITOR_COMMENTS}}</code>)</label><textarea id="msEditorComments" class="triage-comment-box" style="min-height:170px;" placeholder="Synthesize reviewer feedback and required revisions for the author..."></textarea></div>',
            renderCcControlsHtml("msDec", true, hasMsCoAuthorMail),
            '  <label style="display:flex;gap:0.5rem;align-items:center;margin-bottom:0.75rem;">',
            '    <input type="checkbox" id="msDecSendEmailChk" checked style="width:auto;"> <span>Send decision email automatically to author (and any CC recipients)</span>',
            '  </label>',
            '  <button class="btn btn-primary" id="saveMsDecisionBtn">Record Manuscript Decision &amp; Notify Author</button>',
            '</div>'
          ].join("")
        : "";

      const canWithdrawChapter = (m.myBookRole === "LEAD_EDITOR" && m.status !== "INVITATION_WITHDRAWN" && m.status !== "ACCEPTED");
      const canRemindAuthor = (m.status === "AWAITING_MANUSCRIPT" || m.status === "REVISION_REQUESTED");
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
        canRemindAuthor
          ? '      <button type="button" class="btn btn-sm" id="remindAuthorBtn">Send Reminder...</button>'
          : '',
        canWithdrawChapter
          ? '      <button type="button" class="btn btn-danger btn-sm" id="withdrawChapterBtn">Withdraw Invitation...</button>'
          : '',
        '    </div>',
        '  </div>',
        '  <div id="authorOneClickLinkBox" class="mt-1 mono"></div>',
        '</div>'
      ].join("");

      reviewAdminHtml = '<hr style="border:0;border-top:1px solid #e2e8f0;margin:1.1rem 0;">' + authorOneClickCard + '<h4>Peer Review Assignments &amp; Evaluation Reports</h4>' + revCards + inviteForm + decisionForm;
    } else if ((m.reviews || []).length > 0) {
      reviewAdminHtml = '<hr style="border:0;border-top:1px solid #e2e8f0;margin:1.1rem 0;"><h4>Anonymized Peer Reviewer Feedback</h4>' + m.reviews.map(function (r) {
        return '<div class="subcard"><strong>' + esc(r.reviewerName) + ' (Round ' + esc(r.round) + ')</strong> ' + statusBadge(r.recommendation) +
          renderRubricResponsesHtml(r.formResponses, reviewSchema) +
          '<div class="mt-1"><strong>Summary Comments to Author:</strong><p style="white-space:pre-wrap;margin:0.3rem 0 0 0;">' + esc(r.commentsToAuthor || "—") + '</p></div></div>';
      }).join("");
    }

    const latestDecisionHtml = (isAuthor && m.decisionHistory && m.decisionHistory.length > 0)
      ? '<div class="subcard"><strong>Editorial Decision Letters</strong>' +
        m.decisionHistory.map(function (d) {
          return '<div class="mt-1"><strong>Round ' + esc(d.round) + ':</strong> ' + statusBadge(d.decision) +
            (d.editorComments ? '<p style="white-space:pre-wrap;margin:0.35rem 0 0 0;">' + esc(d.editorComments) + '</p>' : '') + '</div>';
        }).join("") + '</div>'
      : '';

    openModal('<span class="mono">' + esc(m.submissionId) + '</span> &mdash; ' + esc(m.chapterTitle), [
      '<div class="flex-row mb-1">' + statusBadge(m.status) + ' <span class="muted">Author: <strong>' + esc(m.correspondingName || m.correspondingEmail) + '</strong> (' + esc(m.correspondingEmail) + ')' + (m.deadlineDate ? ' &middot; Due: <strong>' + esc(formatDateDisplay(m.deadlineDate)) + '</strong>' : '') + '</span></div>',
      latestDecisionHtml,
      filesSectionHtml,
      uploadCard,
      reviewAdminHtml
    ].join(""), { wide: true });

    wireLiveWordCountPreview("upAnonDocx", "upAnonWordCount");

    // Author One-Click Link handlers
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
          copyToClipboard(res.authorUploadUrl, forceNew ? "New one-click author link generated and copied!" : "One-click author link copied!");
        } catch (err) {
          toast(err.message);
        }
      });
    };
    if (showAuthLinkBtn) showAuthLinkBtn.onclick = function () { fetchAuthorLink(showAuthLinkBtn, false); };
    if (rotateAuthLinkBtn) rotateAuthLinkBtn.onclick = function () { fetchAuthorLink(rotateAuthLinkBtn, true); };

    const remAuthBtn = document.getElementById("remindAuthorBtn");
    if (remAuthBtn) {
      remAuthBtn.onclick = function () {
        openReminderModal({
          targetType: "AUTHOR",
          manuscriptId: m.manuscriptId,
          submissionId: m.submissionId,
          recipientName: m.correspondingName || m.correspondingEmail,
          recipientEmail: m.correspondingEmail,
          coAuthors: m.coAuthors || "",
          returnMs: m
        });
      };
    }

    // Individual file downloads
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
      upBtn.onclick = function () {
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
        if (picked.length === 0) { toast("Please choose at least one file to upload."); return; }
        if (!hasAnonAlready && !picked.some(function (p) { return p.category === "ANONYMOUS_MANUSCRIPT"; })) {
          toast("Please include the Anonymous Manuscript (.docx) in your initial upload for this round.");
          return;
        }
        if (!document.getElementById("declBlind").checked || !document.getElementById("declEthics").checked) {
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
          }
        });
      };
    }

    // Reviewer link copy / rotate / remind / withdraw / shared files
    const wireRevLink = function (attr, forceNew) {
      Array.from(document.querySelectorAll("[" + attr + "]")).forEach(function (btn) {
        btn.onclick = function () {
          const revId = btn.getAttribute(attr);
          withBtnBusy(btn, forceNew ? "Rotating..." : "Loading...", async function () {
            try {
              const res = await window.LEVMS_API.call("regenerateReviewerLink", { reviewId: revId, forceNew: forceNew });
              const box = document.getElementById("revLinkBox-" + revId);
              if (box) box.innerHTML = '<input type="text" readonly value="' + esc(res.oneClickUrl) + '" onclick="this.select()">';
              copyToClipboard(res.oneClickUrl, res.rotated ? "New reviewer link generated and copied!" : "Reviewer one-click link copied!");
            } catch (err) { toast(err.message); }
          });
        };
      });
    };
    wireRevLink("data-copy-rev-link", false);
    wireRevLink("data-rotate-rev-link", true);

    Array.from(document.querySelectorAll("[data-remind-rev-idx]")).forEach(function (btn) {
      btn.onclick = function () {
        const revObj = (m.reviews || [])[Number(btn.getAttribute("data-remind-rev-idx"))];
        if (revObj) {
          openReminderModal({
            targetType: "REVIEWER",
            reviewId: revObj.reviewId,
            submissionId: m.submissionId,
            recipientName: revObj.reviewerName,
            recipientEmail: revObj.reviewerEmail,
            returnMs: m
          });
        }
      };
    });

    Array.from(document.querySelectorAll("[data-save-rev-files]")).forEach(function (btn) {
      btn.onclick = function () {
        const revId = btn.getAttribute("data-save-rev-files");
        const chks = Array.from(document.querySelectorAll('[data-rev-share="' + revId + '"]:checked'));
        const selectedIds = chks.map(function (c) { return c.value; });
        withBtnBusy(btn, "Saving...", async function () {
          try {
            const res = await window.LEVMS_API.call("updateReviewerSharedFiles", {
              manuscriptId: m.manuscriptId,
              reviewId: revId,
              sharedFileIds: selectedIds
            });
            await loadTabContent("manuscripts");
            toast(res.message);
          } catch (err) { toast(err.message); }
        });
      };
    });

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

    Array.from(document.querySelectorAll("[data-withdraw-rev-idx]")).forEach(function (btn) {
      btn.onclick = function () {
        const revObj = (m.reviews || [])[Number(btn.getAttribute("data-withdraw-rev-idx"))];
        if (revObj) openWithdrawReviewerModal(m, revObj);
      };
    });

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
            await loadTabContent("manuscripts");
            renderAll();
            const refreshed = state.manuscripts.find(function (x) { return x.manuscriptId === m.manuscriptId; });
            if (refreshed) openManuscriptModal(refreshed);
            copyToClipboard(res.oneClickUrl, "Reviewer invited & one-click link copied!" + (res.emailWarning ? " (" + res.emailWarning + ")" : ""));
          } catch (err) {
            toast(err.message, 6000);
          }
        });
      };
    }

    const msDecBtn = document.getElementById("saveMsDecisionBtn");
    if (msDecBtn) {
      msDecBtn.onclick = function () {
        const decVal = document.getElementById("msDecSelect").value;
        if (!decVal) {
          toast("Please select a manuscript decision first.");
          return;
        }
        withBtnBusy(msDecBtn, "Recording & sending...", async function () {
          try {
            const ccData = collectCcPayload("msDec", true);
            const res = await window.LEVMS_API.call("recordManuscriptDecision", Object.assign({
              manuscriptId: m.manuscriptId,
              decision: decVal,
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

  // ---- 5. BOOKS, CUSTOM FORM SCHEMAS & TEAM DIRECTORY ----
  function renderBooksAndRolesView(container) {
    const editBook = state.editingBookCode ? getBookByCode(state.editingBookCode) : null;

    const bookRows = state.books.length === 0
      ? '<tr><td colspan="6" class="muted">No edited volumes configured yet. Create your first volume below.</td></tr>'
      : state.books.map(function (b) {
          return [
            '<tr>',
            '  <td class="mono"><strong>' + esc(b.bookCode) + '</strong></td>',
            '  <td><strong>' + esc(b.title) + '</strong>' + (b.subtitle ? '<br><span class="muted">' + esc(b.subtitle) + '</span>' : '') + '<br><span class="muted" style="font-size:0.78rem;">Sender: ' + esc(b.senderName) + ' &middot; Reply-To: ' + esc(b.replyToEmail) + '</span></td>',
            '  <td style="font-size:0.83rem;"><strong>Leads:</strong> ' + esc(b.leadEditorEmails.join(", ")) + '<br><strong>Co-Eds:</strong> ' + esc(b.coEditorEmails.join(", ") || "None") + '</td>',
            '  <td><span class="badge">' + esc(b.visibility) + '</span></td>',
            '  <td style="font-size:0.82rem;">Abs: ' + esc(b.abstractDeadline || "—") + '<br>Full: ' + esc(b.manuscriptDeadline || "—") + '<br>Rev: ' + esc(b.revisionDeadline || "—") + '</td>',
            '  <td><div class="flex-row"><button type="button" class="btn btn-sm" data-edit-book="' + esc(b.bookCode) + '">Edit</button><button type="button" class="btn btn-sm" data-schema-book="' + esc(b.bookCode) + '">Edit Forms</button></div></td>',
            '</tr>'
          ].join("");
        }).join("");

    const bookOpts = '<option value="">(Optional: Assign directly to a Volume)</option>' + state.books.map(function (b) {
      return '<option value="' + esc(b.bookCode) + '">' + esc(b.bookCode + " — " + b.title) + '</option>';
    }).join("");

    const qUser = (state.userSearch || "").toLowerCase().trim();
    const filteredUsers = (state.users || []).filter(function (u) {
      if (!qUser) return true;
      return [u.fullName, u.email, u.affiliation, (u.roles || []).join(" ")].join(" ").toLowerCase().indexOf(qUser) !== -1;
    });

    const userRows = !state.loadedTabs.users
      ? '<tr><td colspan="5" class="muted"><span class="inline-spinner"></span> Loading team &amp; user directory...</td></tr>'
      : (filteredUsers.length === 0
          ? '<tr><td colspan="5" class="muted">No accounts match your filter.</td></tr>'
          : filteredUsers.map(function (u) {
              const roleBadges = (u.roles || []).map(function (r) {
                const cls = r === "ADMIN" ? "badge-inverted" : (r === "LEAD_EDITOR" ? "badge-blue" : (r === "CO_EDITOR" ? "badge-green" : ""));
                return '<span class="badge ' + cls + '">' + esc(r) + '</span>';
              }).join(" ");
              const pwdBadge = u.hasPassword
                ? '<span class="badge badge-green">Password Set</span>'
                : '<span class="badge badge-outline">OTP / Link Only</span>';
              return [
                '<tr>',
                '  <td><strong>' + esc(u.fullName) + '</strong><br><span class="mono muted">' + esc(u.email) + '</span></td>',
                '  <td class="muted">' + esc(u.affiliation || "—") + '</td>',
                '  <td>' + roleBadges + '</td>',
                '  <td>' + pwdBadge + (u.lastLoginAt ? '<br><span class="muted" style="font-size:0.75rem;">Last: ' + esc(formatShortDateTime(u.lastLoginAt)) + '</span>' : '') + '</td>',
                '  <td><button type="button" class="btn btn-sm" data-prefill-user="' + esc(u.email) + '">Edit</button></td>',
                '</tr>'
              ].join("");
            }).join(""));

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Active Edited Volumes</h2></div>',
      '  <div class="panel-body">',
      '    <div class="table-wrap mb-1"><table class="data-table"><thead><tr><th>Code</th><th>Volume Title &amp; Sender</th><th>Editorial Team</th><th>Visibility</th><th>Deadlines</th><th>Actions</th></tr></thead><tbody>' + bookRows + '</tbody></table></div>',
      '    <div class="subcard" id="bookFormCard">',
      '      <div class="flex-row" style="justify-content:space-between;">',
      '        <strong>' + (editBook ? ('Editing Volume: ' + esc(editBook.bookCode)) : 'Create a New Edited Volume') + '</strong>',
      editBook ? '        <button type="button" class="btn btn-sm" id="cancelEditBookBtn">Switch to Create New</button>' : '',
      '      </div>',
      '      <form id="saveBookForm" class="mt-1">',
      '        <div class="form-grid">',
      '          <div class="field"><label>Short BookCode (e.g., LTI2027) *</label><input type="text" id="bkCode" required value="' + esc(editBook ? editBook.bookCode : "") + '"' + (editBook ? ' readonly style="background:#f1f5f9;"' : ' placeholder="LTI2027"') + '></div>',
      '          <div class="field"><label>Volume Title *</label><input type="text" id="bkTitle" required value="' + esc(editBook ? editBook.title : "") + '"></div>',
      '          <div class="field"><label>Subtitle (Optional)</label><input type="text" id="bkSubtitle" value="' + esc(editBook ? editBook.subtitle : "") + '"></div>',
      '          <div class="field"><label>Custom Email Sender Name *</label><input type="text" id="bkSender" required value="' + esc(editBook ? editBook.senderName : "") + '"></div>',
      '          <div class="field"><label>Reply-To Email</label><input type="email" id="bkReply" value="' + esc(editBook ? editBook.replyToEmail : state.user.email) + '"></div>',
      '          <div class="field"><label>Visibility</label><select id="bkVis">',
      '            <option value="PUBLIC"' + (editBook && editBook.visibility === "PUBLIC" ? " selected" : "") + '>PUBLIC (Open Call)</option>',
      '            <option value="INVITE_ONLY"' + (editBook && editBook.visibility === "INVITE_ONLY" ? " selected" : "") + '>INVITE_ONLY</option>',
      '            <option value="ARCHIVED"' + (editBook && editBook.visibility === "ARCHIVED" ? " selected" : "") + '>ARCHIVED</option>',
      '          </select></div>',
      '          <div class="field"><label>Abstract Deadline</label><input type="date" id="bkAbsDue" value="' + esc(editBook ? toIsoDateForInput(editBook.abstractDeadline) : "") + '"></div>',
      '          <div class="field"><label>Full Manuscript Deadline</label><input type="date" id="bkMsDue" value="' + esc(editBook ? toIsoDateForInput(editBook.manuscriptDeadline) : "") + '"></div>',
      '          <div class="field"><label>Revision Deadline</label><input type="date" id="bkRevDue" value="' + esc(editBook ? toIsoDateForInput(editBook.revisionDeadline) : "") + '"></div>',
      '        </div>',
      '        <div class="form-grid">',
      '          <div class="field"><label>Lead Editor Emails (comma-separated)</label><input type="text" id="bkLeads" value="' + esc(editBook ? editBook.leadEditorEmails.join(", ") : state.user.email) + '"></div>',
      '          <div class="field"><label>Co-Editor Emails (comma-separated)</label><input type="text" id="bkCoEds" value="' + esc(editBook ? editBook.coEditorEmails.join(", ") : "") + '" placeholder="coeditor1@uni.edu, coeditor2@uni.edu"></div>',
      '        </div>',
      '        <button type="submit" class="btn btn-primary">' + (editBook ? ('Save Changes to ' + esc(editBook.bookCode)) : 'Create Volume') + '</button>',
      '      </form>',
      '    </div>',
      '  </div>',
      '</div>',
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Editorial Team &amp; User Accounts (' + (state.users || []).length + ')</h2></div>',
      '  <div class="panel-body">',
      '    <div class="subcard">',
      '      <strong>Create or Update Team Account (Zero-Quota Password Setup)</strong>',
      '      <form id="upsertUserForm" class="mt-1">',
      '        <div class="form-grid">',
      '          <div class="field"><label>Email *</label><input type="email" id="usrEmail" required></div>',
      '          <div class="field"><label>Full Name *</label><input type="text" id="usrName" required></div>',
      '          <div class="field"><label>Affiliation</label><input type="text" id="usrAffil"></div>',
      '          <div class="field"><label>Password (min 8 chars &mdash; leave blank to keep current)</label><input type="text" id="usrTempPwd" minlength="8" placeholder="Leave blank when updating roles only"></div>',
      '          <div class="field"><label>System Role</label><select id="usrRole"><option value="CO_EDITOR">CO_EDITOR (Screens Abstracts &amp; Manages Reviews)</option><option value="LEAD_EDITOR">LEAD_EDITOR (Full Book Decision Authority)</option><option value="AUTHOR">AUTHOR</option></select></div>',
      '          <div class="field"><label>Assign to Volume</label><select id="usrBookCode">' + bookOpts + '</select></div>',
      '        </div>',
      '        <button type="submit" class="btn btn-primary">Save Account</button>',
      '      </form>',
      '    </div>',
      '    <div class="filter-bar">',
      '      <input type="search" id="userSearchInput" placeholder="Filter users by name, email, affiliation, or role..." value="' + esc(state.userSearch || "") + '">',
      '      <span class="muted">Showing ' + filteredUsers.length + ' account(s)</span>',
      '    </div>',
      '    <div class="table-wrap" style="max-height:420px;overflow-y:auto;">',
      '      <table class="data-table"><thead><tr><th>Name &amp; Email</th><th>Affiliation</th><th>Roles</th><th>Auth Status</th><th>Action</th></tr></thead><tbody>' + userRows + '</tbody></table>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    Array.from(container.querySelectorAll("[data-edit-book]")).forEach(function (btn) {
      btn.onclick = function () {
        state.editingBookCode = btn.getAttribute("data-edit-book");
        renderBooksAndRolesView(container);
        document.getElementById("bookFormCard").scrollIntoView({ behavior: "smooth", block: "center" });
      };
    });

    const cancelEditBk = document.getElementById("cancelEditBookBtn");
    if (cancelEditBk) {
      cancelEditBk.onclick = function () {
        state.editingBookCode = "";
        renderBooksAndRolesView(container);
      };
    }

    Array.from(container.querySelectorAll("[data-schema-book]")).forEach(function (btn) {
      btn.onclick = function () {
        const bk = getBookByCode(btn.getAttribute("data-schema-book"));
        if (bk) openBookFormSchemasModal(bk);
      };
    });

    Array.from(container.querySelectorAll("[data-prefill-user]")).forEach(function (btn) {
      btn.onclick = function () {
        const em = btn.getAttribute("data-prefill-user");
        const u = (state.users || []).find(function (x) { return x.email === em; });
        if (!u) return;
        document.getElementById("usrEmail").value = u.email;
        document.getElementById("usrName").value = u.fullName;
        document.getElementById("usrAffil").value = u.affiliation || "";
        document.getElementById("usrTempPwd").value = "";
        const roleEl = document.getElementById("usrRole");
        if (u.roles.indexOf("LEAD_EDITOR") !== -1) roleEl.value = "LEAD_EDITOR";
        else if (u.roles.indexOf("CO_EDITOR") !== -1) roleEl.value = "CO_EDITOR";
        else roleEl.value = "AUTHOR";
        document.getElementById("upsertUserForm").scrollIntoView({ behavior: "smooth", block: "center" });
        toast("Loaded " + u.fullName + " into account form.");
      };
    });

    document.getElementById("userSearchInput").oninput = function (e) {
      state.userSearch = e.target.value;
      renderBooksAndRolesView(container);
      const inp = document.getElementById("userSearchInput");
      if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
    };

    document.getElementById("saveBookForm").onsubmit = function (e) {
      e.preventDefault();
      const btn = e.target.querySelector('button[type="submit"]');
      withBtnBusy(btn, "Saving volume...", async function () {
        try {
          const res = await window.LEVMS_API.call("saveBook", {
            bookCode: document.getElementById("bkCode").value,
            title: document.getElementById("bkTitle").value,
            subtitle: document.getElementById("bkSubtitle").value,
            senderName: document.getElementById("bkSender").value,
            replyToEmail: document.getElementById("bkReply").value,
            visibility: document.getElementById("bkVis").value,
            abstractDeadline: document.getElementById("bkAbsDue").value,
            manuscriptDeadline: document.getElementById("bkMsDue").value,
            revisionDeadline: document.getElementById("bkRevDue").value,
            leadEditorEmails: document.getElementById("bkLeads").value,
            coEditorEmails: document.getElementById("bkCoEds").value
          });
          state.selectedBookCode = res.book.bookCode;
          state.editingBookCode = "";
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
          await loadTabContent("booksRoles");
          renderAll();
          toast(res.message);
        } catch (err) {
          toast(err.message);
        }
      });
    };
  }

  function openBookFormSchemasModal(bk) {
    let revItems = (bk.reviewFormSchema || []).map(function (x) { return Object.assign({}, x); });
    let absItems = (bk.abstractFormSchema || []).map(function (x) { return Object.assign({}, x); });

    const renderBuilder = function () {
      const renderList = function (items, prefix) {
        if (!items.length) return '<p class="muted">No custom fields defined yet.</p>';
        return items.map(function (item, idx) {
          return [
            '<div class="schema-row">',
            '  <input type="text" data-' + prefix + '-label="' + idx + '" value="' + esc(item.label || "") + '" placeholder="Field / Criterion Label">',
            '  <select data-' + prefix + '-type="' + idx + '"><option value="textarea"' + (item.type !== "text" ? " selected" : "") + '>Long Text</option><option value="text"' + (item.type === "text" ? " selected" : "") + '>Short Text</option></select>',
            '  <label style="display:inline-flex;align-items:center;gap:0.25rem;font-size:0.78rem;margin:0;"><input type="checkbox" data-' + prefix + '-req="' + idx + '"' + (item.required ? " checked" : "") + ' style="width:auto;"> Req.</label>',
            '  <button type="button" class="btn btn-danger btn-sm" data-' + prefix + '-del="' + idx + '">&times;</button>',
            '</div>'
          ].join("");
        }).join("");
      };

      openModal("Customize Forms &amp; Peer Review Rubric &mdash; " + esc(bk.bookCode), [
        '<div class="callout">Customize the qualitative Peer Review Rubric questions shown to reviewers (and displayed back to editors &amp; authors) as well as any extra Abstract Submission fields for <strong>' + esc(bk.bookCode) + '</strong>.</div>',
        '<div class="subcard">',
        '  <div class="flex-row" style="justify-content:space-between;margin-bottom:0.5rem;"><strong>Peer Review Rubric Criteria (' + revItems.length + ')</strong><button type="button" class="btn btn-sm" id="addRevCritBtn">+ Add Criterion</button></div>',
        renderList(revItems, "rev"),
        '</div>',
        '<div class="subcard">',
        '  <div class="flex-row" style="justify-content:space-between;margin-bottom:0.5rem;"><strong>Custom Abstract Form Fields (' + absItems.length + ')</strong><button type="button" class="btn btn-sm" id="addAbsFieldBtn">+ Add Abstract Field</button></div>',
        renderList(absItems, "abs"),
        '</div>',
        '<div class="flex-row">',
        '  <button type="button" class="btn btn-primary" id="saveSchemasBtn">Save Form Schemas</button>',
        '  <button type="button" class="btn" id="cancelSchemasBtn">Cancel</button>',
        '</div>'
      ].join(""), { wide: true });

      const syncFromDom = function () {
        revItems.forEach(function (it, idx) {
          const l = document.querySelector('[data-rev-label="' + idx + '"]');
          const t = document.querySelector('[data-rev-type="' + idx + '"]');
          const r = document.querySelector('[data-rev-req="' + idx + '"]');
          if (l) it.label = l.value.trim();
          if (t) it.type = t.value;
          if (r) it.required = r.checked;
        });
        absItems.forEach(function (it, idx) {
          const l = document.querySelector('[data-abs-label="' + idx + '"]');
          const t = document.querySelector('[data-abs-type="' + idx + '"]');
          const r = document.querySelector('[data-abs-req="' + idx + '"]');
          if (l) it.label = l.value.trim();
          if (t) it.type = t.value;
          if (r) it.required = r.checked;
        });
      };

      document.getElementById("addRevCritBtn").onclick = function () {
        syncFromDom();
        revItems.push({ id: "crit_" + Date.now().toString(36), label: "", type: "textarea", required: true });
        renderBuilder();
      };
      document.getElementById("addAbsFieldBtn").onclick = function () {
        syncFromDom();
        absItems.push({ id: "absf_" + Date.now().toString(36), label: "", type: "text", required: false });
        renderBuilder();
      };
      Array.from(document.querySelectorAll("[data-rev-del]")).forEach(function (btn) {
        btn.onclick = function () { syncFromDom(); revItems.splice(Number(btn.getAttribute("data-rev-del")), 1); renderBuilder(); };
      });
      Array.from(document.querySelectorAll("[data-abs-del]")).forEach(function (btn) {
        btn.onclick = function () { syncFromDom(); absItems.splice(Number(btn.getAttribute("data-abs-del")), 1); renderBuilder(); };
      });
      document.getElementById("cancelSchemasBtn").onclick = closeModal;
      document.getElementById("saveSchemasBtn").onclick = function (e) {
        syncFromDom();
        const cleanRev = revItems.filter(function (x) { return x.label; });
        const cleanAbs = absItems.filter(function (x) { return x.label; });
        if (!cleanRev.length) { toast("Keep at least 1 Peer Review Rubric criterion."); return; }
        withBtnBusy(e.currentTarget, "Saving schemas...", async function () {
          try {
            const res = await window.LEVMS_API.call("saveBook", {
              bookCode: bk.bookCode,
              title: bk.title,
              reviewFormSchema: cleanRev,
              abstractFormSchema: cleanAbs
            });
            closeModal();
            await refreshAuthenticatedData();
            toast(res.message);
          } catch (err) { toast(err.message); }
        });
      };
    };

    renderBuilder();
  }

  // ---- 6. EMAIL TEMPLATES STUDIO (LIVE PREVIEW + PLACEHOLDER CHIPS + TEST SEND) ----
  function renderTemplatesView(container) {
    let selectedIdx = 0;
    if (state.selectedTplKey) {
      const hit = state.templates.findIndex(function (t) {
        return t.templateKey === state.selectedTplKey && (!state.selectedTplBook || t.bookCode === state.selectedTplBook);
      });
      if (hit >= 0) selectedIdx = hit;
    }

    const opts = state.templates.map(function (t, idx) {
      return '<option value="' + idx + '"' + (idx === selectedIdx ? " selected" : "") + '>' + esc(t.templateKey + " [" + t.bookCode + "]") + '</option>';
    }).join("");

    const placeholders = [
      "{{AUTHOR_NAME}}", "{{BOOK_TITLE}}", "{{BOOK_CODE}}", "{{SUBMISSION_ID}}",
      "{{CHAPTER_TITLE}}", "{{EDITOR_COMMENTS}}", "{{DEADLINE}}", "{{ACTION_URL}}", "{{PORTAL_URL}}"
    ];
    const chipsHtml = placeholders.map(function (p) {
      return '<button type="button" class="chip-btn" data-insert-ph="' + esc(p) + '">' + esc(p) + '</button>';
    }).join("");

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Email Templates Studio</h2><span class="badge badge-blue">' + state.templates.length + ' Templates</span></div>',
      '  <div class="panel-body">',
      '    <div class="tpl-split">',
      '      <div>',
      '        <div class="form-grid">',
      '          <div class="field"><label>Template to Edit</label><select id="tplSelect">' + opts + '</select></div>',
      '          <div class="field"><label>Scope (DEFAULT or specific BookCode)</label><input type="text" id="tplBookCode"></div>',
      '        </div>',
      '        <div class="field"><label>Email Subject</label><input type="text" id="tplSubject"></div>',
      '        <div class="field"><label>Click any placeholder chip to insert into the email body:</label><div class="chip-bar">' + chipsHtml + '</div></div>',
      '        <div class="field"><label>Email Body</label><textarea id="tplBody" rows="13"></textarea></div>',
      '        <div id="tplWordingHint"></div>',
      '        <div class="flex-row">',
      '          <button class="btn btn-primary" id="saveTplBtn">Save Email Template</button>',
      '          <button class="btn" id="sendTestTplBtn">Send Test Email to Myself (' + esc(state.user.email) + ')</button>',
      '        </div>',
      '      </div>',
      '      <div>',
      '        <div class="subcard" style="margin-bottom:0;">',
      '          <strong>Live Rendered Preview (Sample Chapter)</strong>',
      '          <div class="email-preview-frame mt-1" id="tplLivePreview"></div>',
      '        </div>',
      '      </div>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    const updateLivePreview = function () {
      const bk = getBookByCode(state.selectedBookCode) || state.books[0] || {
        bookCode: "LTI2027",
        title: "Sample Edited Volume",
        senderName: "Editorial Team",
        manuscriptDeadline: "28/02/2027"
      };
      const baseUrl = ((state.systemHealth && state.systemHealth.frontendUrl) || window.location.href.split("?")[0]).replace(/\/?$/, "/");
      const curTpl = state.templates[Number(document.getElementById("tplSelect").value)];
      const isOneClickTpl = curTpl && /INVITE|REVISION|REMINDER/.test(curTpl.templateKey);
      const vars = {
        AUTHOR_NAME: "Dr. Sample Author",
        BOOK_TITLE: bk.title,
        BOOK_CODE: bk.bookCode,
        SUBMISSION_ID: "SUB-01",
        CHAPTER_TITLE: "Sample Chapter Title for Live Preview",
        EDITOR_COMMENTS: "1. Clarify the theoretical framing.\n2. Keep within the 6,000-word limit.",
        DEADLINE: bk.manuscriptDeadline || "28/02/2027",
        ACTION_URL: isOneClickTpl ? (baseUrl + "?authorToken=SAMPLE_ONE_CLICK_LINK") : baseUrl,
        PORTAL_URL: baseUrl
      };
      const subj = interpolateJs(document.getElementById("tplSubject").value, vars);
      const body = interpolateJs(document.getElementById("tplBody").value, vars);

      document.getElementById("tplLivePreview").innerHTML = [
        '<div class="email-preview-head">',
        '  <div><strong>From:</strong> ' + esc(bk.senderName || "Editorial Team") + '</div>',
        '  <div><strong>Subject:</strong> ' + esc(subj) + '</div>',
        '</div>',
        '<div class="email-preview-body">' + esc(body) + '</div>'
      ].join("");

      // Helpful tip if a one-click link template still asks the author to "sign in"
      const hintEl = document.getElementById("tplWordingHint");
      if (isOneClickTpl && /please\s+sign\s+in|sign\s+in\s+to\s+(upload|read)/i.test(document.getElementById("tplBody").value)) {
        hintEl.innerHTML = '<div class="callout" style="margin-bottom:0.75rem;font-size:0.82rem;"><strong>Tip:</strong> <code>{{ACTION_URL}}</code> is already a <strong>zero-login One-Click Link</strong>. Consider updating "sign in" wording to "open your one-click link below (no sign-in required)" so authors are not confused.</div>';
      } else {
        hintEl.innerHTML = "";
      }
    };

    const populate = function (idx) {
      const t = state.templates[idx];
      if (!t) return;
      state.selectedTplKey = t.templateKey;
      state.selectedTplBook = t.bookCode;
      document.getElementById("tplBookCode").value = t.bookCode;
      document.getElementById("tplSubject").value = t.subjectTemplate;
      document.getElementById("tplBody").value = t.bodyTemplate;
      updateLivePreview();
    };

    const sel = document.getElementById("tplSelect");
    sel.onchange = function () { populate(Number(sel.value)); };
    document.getElementById("tplSubject").oninput = updateLivePreview;
    document.getElementById("tplBody").oninput = updateLivePreview;

    Array.from(container.querySelectorAll("[data-insert-ph]")).forEach(function (chip) {
      chip.onclick = function () {
        const ph = chip.getAttribute("data-insert-ph");
        const ta = document.getElementById("tplBody");
        const start = ta.selectionStart || ta.value.length;
        const end = ta.selectionEnd || ta.value.length;
        ta.value = ta.value.slice(0, start) + ph + ta.value.slice(end);
        ta.focus();
        ta.setSelectionRange(start + ph.length, start + ph.length);
        updateLivePreview();
      };
    });

    if (state.templates.length) populate(selectedIdx);

    document.getElementById("saveTplBtn").onclick = function (e) {
      const base = state.templates[Number(sel.value)];
      if (!base) return;
      const targetBook = document.getElementById("tplBookCode").value.trim().toUpperCase() || "DEFAULT";
      state.selectedTplKey = base.templateKey;
      state.selectedTplBook = targetBook;
      withBtnBusy(e.currentTarget, "Saving template...", async function () {
        try {
          const res = await window.LEVMS_API.call("saveEmailTemplate", {
            templateKey: base.templateKey,
            bookCode: targetBook,
            subjectTemplate: document.getElementById("tplSubject").value,
            bodyTemplate: document.getElementById("tplBody").value
          });
          await loadTabContent("templates");
          renderAll();
          toast(res.message);
        } catch (err) { toast(err.message); }
      });
    };

    document.getElementById("sendTestTplBtn").onclick = function (e) {
      const base = state.templates[Number(sel.value)];
      withBtnBusy(e.currentTarget, "Sending test...", async function () {
        try {
          const res = await window.LEVMS_API.call("sendTestEmailTemplate", {
            templateKey: base ? base.templateKey : "PREVIEW",
            bookCode: state.selectedBookCode,
            subjectTemplate: document.getElementById("tplSubject").value,
            bodyTemplate: document.getElementById("tplBody").value
          });
          toast(res.message, 6500);
        } catch (err) { toast(err.message, 6500); }
      });
    };
  }

  // ---- 6B. BULK MAILING WORKSPACE (TICKBOX FILTERING, LIVE PREVIEW & BATCHED SENDER) ----
  const BULK_CATEGORY_GROUPS = [
    {
      id: "authors_abstract",
      title: "Authors — Abstract Stage & Withdrawn",
      items: [
        { key: "ABS_NOT_REVIEWED", label: "Abstracts Not Reviewed", hint: "Pending screening (0 reviews)", tone: "amber" },
        { key: "ABS_UNDER_TRIAGE", label: "Abstracts Under Triage", hint: "Co-editor screened, awaiting lead decision", tone: "blue" },
        { key: "ABS_REJECTED", label: "Abstracts Rejected", hint: "Not invited for full chapter", tone: "red" },
        { key: "WITHDRAWN", label: "Withdrawn", hint: "Authors / invitations withdrawn", tone: "slate" }
      ]
    },
    {
      id: "authors_manuscript",
      title: "Authors — Full Manuscript Stage",
      items: [
        { key: "MS_AWAITING_UPLOAD", label: "Invited — Awaiting Upload", hint: "Invited chapters not yet uploaded", tone: "amber" },
        { key: "MS_NOT_REVIEWED", label: "Manuscripts Not Reviewed", hint: "Uploaded, no peer review assigned yet", tone: "amber" },
        { key: "MS_UNDER_REVIEW", label: "Under Peer Review", hint: "Assigned to reviewers, review in progress", tone: "blue" },
        { key: "MS_REVIEWS_COMPLETED", label: "Peer Reviews Completed", hint: "Reviews done, awaiting editorial decision", tone: "green" },
        { key: "MS_REVISION_REQUESTED", label: "Revision Requested", hint: "Waiting for author revised manuscript", tone: "amber" },
        { key: "MS_ACCEPTED", label: "Accepted Chapters", hint: "Accepted for publication", tone: "green" },
        { key: "MS_REJECTED", label: "Manuscripts Rejected", hint: "Rejected after peer review", tone: "red" }
      ]
    },
    {
      id: "reviewers",
      title: "Peer Reviewers (Optional)",
      items: [
        { key: "REV_INVITED", label: "Invited — Awaiting Response", hint: "Reviewer has not responded yet", tone: "amber" },
        { key: "REV_PENDING", label: "Accepted — Review Pending", hint: "Accepted invite, report not submitted", tone: "blue" },
        { key: "REV_COMPLETED", label: "Review Completed", hint: "Submitted peer reviews (e.g., thank-you)", tone: "green" },
        { key: "REV_CLOSED", label: "Declined / Withdrawn", hint: "Declined or withdrawn reviewer invites", tone: "slate" }
      ]
    }
  ];

  const BULK_STARTER_PRESETS = [
    {
      id: "STARTER_UPDATE",
      label: "Starter: General Editorial Update",
      subject: "[{{BOOK_CODE}}] Editorial Update: {{BOOK_TITLE}} ({{SUBMISSION_ID}})",
      body: "Dear {{AUTHOR_NAME}},\n\nWe hope you are doing well. We are writing with an editorial update regarding \"{{CHAPTER_TITLE}}\" ({{SUBMISSION_ID}}) for \"{{BOOK_TITLE}}\".\n\n[Write your message here]\n\nEditorial Portal:\n{{PORTAL_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}"
    },
    {
      id: "STARTER_UNREVIEWED",
      label: "Starter: Screening / Review Status Update",
      subject: "[{{BOOK_CODE}}] Status Update on Your Submission ({{SUBMISSION_ID}})",
      body: "Dear {{AUTHOR_NAME}},\n\nThank you for your patience regarding \"{{CHAPTER_TITLE}}\" ({{SUBMISSION_ID}}) submitted to \"{{BOOK_TITLE}}\".\n\nYour submission is currently queued for editorial review (Status: {{STATUS}}). We will be in touch with formal feedback shortly.\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}"
    },
    {
      id: "STARTER_UPLOAD_REMINDER",
      label: "Starter: Manuscript Upload Reminder (with One-Click Link)",
      subject: "[{{BOOK_CODE}}] Reminder: Chapter Manuscript Due {{DEADLINE}} ({{SUBMISSION_ID}})",
      body: "Dear {{AUTHOR_NAME}},\n\nWe hope your chapter drafting is progressing well. This is a friendly reminder regarding \"{{CHAPTER_TITLE}}\" ({{SUBMISSION_ID}}) for \"{{BOOK_TITLE}}\".\n\nTarget Submission Deadline: {{DEADLINE}}\n\nPlease use your direct one-click upload link below (no sign-in required):\n{{ACTION_URL}}\n\nPlease reply to this email if you need any clarification or a brief extension.\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}"
    },
    {
      id: "STARTER_ACCEPTED",
      label: "Starter: Accepted Chapters — Next Steps",
      subject: "[{{BOOK_CODE}}] Next Steps for Your Accepted Chapter ({{SUBMISSION_ID}})",
      body: "Dear {{AUTHOR_NAME}},\n\nCongratulations once again on the acceptance of \"{{CHAPTER_TITLE}}\" ({{SUBMISSION_ID}}) for \"{{BOOK_TITLE}}\".\n\nWe are now preparing the volume for the next production stage. [Add formatting, copyediting, or timeline instructions here.]\n\nDirect Chapter Link:\n{{ACTION_URL}}\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}"
    },
    {
      id: "STARTER_WITHDRAWN",
      label: "Starter: Follow-up for Withdrawn Submissions",
      subject: "[{{BOOK_CODE}}] Follow-up Regarding {{BOOK_TITLE}} ({{SUBMISSION_ID}})",
      body: "Dear {{AUTHOR_NAME}},\n\nWe are writing to follow up regarding \"{{CHAPTER_TITLE}}\" ({{SUBMISSION_ID}}) for \"{{BOOK_TITLE}}\".\n\n[Write your message here]\n\nThank you for your collegiality, and we hope to collaborate on future scholarly projects.\n\nWarm regards,\nEditorial Team — {{BOOK_TITLE}}"
    },
    {
      id: "STARTER_REV_THANKYOU",
      label: "Starter: Thank You to Peer Reviewers",
      subject: "[{{BOOK_CODE}}] Thank You for Your Peer Review — {{BOOK_TITLE}}",
      body: "Dear {{AUTHOR_NAME}},\n\nThank you very much for generously contributing your time and scholarly expertise to review \"{{CHAPTER_TITLE}}\" ({{SUBMISSION_ID}}) for \"{{BOOK_TITLE}}\".\n\nYour constructive feedback has been invaluable to the authors and editorial team.\n\nWith sincere appreciation,\nEditorial Team — {{BOOK_TITLE}}"
    }
  ];

  function formatBulkStatusLabelJs(rawStatus) {
    const s = String(rawStatus || "").trim().toUpperCase();
    const map = {
      ABSTRACT_SUBMITTED: "Abstract Not Reviewed (Pending)",
      UNDER_TRIAGE: "Abstract Under Triage",
      INVITED_FULL_CHAPTER: "Invited Full Chapter",
      ABSTRACT_REJECTED: "Abstract Rejected",
      AWAITING_MANUSCRIPT: "Invited — Awaiting Manuscript Upload",
      MANUSCRIPT_SUBMITTED: "Manuscript Uploaded — Not Yet Reviewed",
      REVISED_SUBMITTED: "Revised Manuscript Uploaded",
      UNDER_REVIEW: "Under Peer Review",
      REVIEWS_COMPLETED: "Reviews Completed",
      REVISION_REQUESTED: "Revision Requested",
      ACCEPTED: "Accepted",
      REJECTED: "Rejected",
      INVITATION_WITHDRAWN: "Withdrawn",
      INVITED: "Reviewer Invited (Awaiting Response)",
      ACCEPTED_INVITE: "Reviewer Accepted (Review Pending)",
      COMPLETED: "Review Completed",
      DECLINED_INVITE: "Reviewer Declined",
      WITHDRAWN: "Withdrawn"
    };
    return map[s] || s.replace(/_/g, " ");
  }

  function buildBulkMailDirectory() {
    const isAdmin = Boolean(state.user && state.user.roles.indexOf("ADMIN") !== -1);
    const allowedBooks = {};
    (state.books || []).forEach(function (b) {
      if (isAdmin || b.myBookRole === "LEAD_EDITOR") {
        allowedBooks[String(b.bookCode).toUpperCase()] = b;
      }
    });

    const msByAbsId = {};
    const msByBookSub = {};
    const eligibleMs = [];
    (state.manuscripts || []).forEach(function (m) {
      const bCode = String(m.bookCode || "").toUpperCase();
      if (!allowedBooks[bCode]) return;
      eligibleMs.push(m);
      if (m.abstractId) msByAbsId[m.abstractId] = m;
      const bsKey = bCode + "::" + String(m.submissionId || "").toUpperCase();
      if (!msByBookSub[bsKey]) msByBookSub[bsKey] = m;
    });

    // Deduplicate abstract rows sharing BookCode + SubmissionID (preferring decided / manuscript-linked record)
    const absGroups = {};
    const absOrder = [];
    (state.abstracts || []).forEach(function (a, idx) {
      const bCode = String(a.bookCode || "").toUpperCase();
      if (!allowedBooks[bCode]) return;
      const bsKey = bCode + "::" + String(a.submissionId || a.abstractId || idx).toUpperCase();
      if (!absGroups[bsKey]) {
        absGroups[bsKey] = [];
        absOrder.push(bsKey);
      }
      absGroups[bsKey].push({ row: a, idx: idx });
    });

    const dedupedAbstracts = absOrder.map(function (k) {
      const items = absGroups[k];
      if (items.length === 1) return items[0].row;
      items.sort(function (x, y) {
        const score = function (a) {
          let s = 0;
          if (msByAbsId[a.abstractId]) s += 100;
          if (a.leadDecision && String(a.leadDecision).toUpperCase() !== "PENDING") s += 40;
          if (a.status && a.status !== "ABSTRACT_SUBMITTED") s += 20;
          if ((a.coEditorReviews || []).length > 0) s += 10;
          return s;
        };
        const diff = score(y.row) - score(x.row);
        return diff !== 0 ? diff : (x.idx - y.idx);
      });
      return items[0].row;
    });

    const items = [];
    const usedMsIds = {};

    const classifyManuscriptStatus = function (msStatus) {
      const st = String(msStatus || "").toUpperCase();
      if (st === "AWAITING_MANUSCRIPT") return "MS_AWAITING_UPLOAD";
      if (st === "MANUSCRIPT_SUBMITTED" || st === "REVISED_SUBMITTED") return "MS_NOT_REVIEWED";
      if (st === "UNDER_REVIEW") return "MS_UNDER_REVIEW";
      if (st === "REVIEWS_COMPLETED") return "MS_REVIEWS_COMPLETED";
      if (st === "REVISION_REQUESTED") return "MS_REVISION_REQUESTED";
      if (st === "ACCEPTED") return "MS_ACCEPTED";
      if (st === "REJECTED") return "MS_REJECTED";
      if (st === "INVITATION_WITHDRAWN") return "WITHDRAWN";
      return "MS_AWAITING_UPLOAD";
    };

    dedupedAbstracts.forEach(function (abs) {
      const bCode = String(abs.bookCode || "").toUpperCase();
      const book = allowedBooks[bCode];
      const bsKey = bCode + "::" + String(abs.submissionId || "").toUpperCase();
      const ms = msByAbsId[abs.abstractId] || msByBookSub[bsKey] || null;
      if (ms) usedMsIds[ms.manuscriptId] = true;

      let categoryKey = "ABS_NOT_REVIEWED";
      let statusRaw = abs.status || "ABSTRACT_SUBMITTED";
      if (abs.status === "ABSTRACT_REJECTED") {
        categoryKey = "ABS_REJECTED";
        statusRaw = "ABSTRACT_REJECTED";
      } else if ((ms && ms.status === "INVITATION_WITHDRAWN") || (!ms && abs.status === "INVITATION_WITHDRAWN")) {
        categoryKey = "WITHDRAWN";
        statusRaw = "INVITATION_WITHDRAWN";
      } else if (ms) {
        categoryKey = classifyManuscriptStatus(ms.status);
        statusRaw = ms.status;
      } else if (abs.status === "UNDER_TRIAGE") {
        categoryKey = "ABS_UNDER_TRIAGE";
      } else if (abs.status === "INVITED_FULL_CHAPTER") {
        categoryKey = "MS_AWAITING_UPLOAD";
      } else {
        categoryKey = "ABS_NOT_REVIEWED";
      }

      const rawEmail = (ms && ms.correspondingEmail && ms.correspondingEmail.indexOf("@") !== -1)
        ? ms.correspondingEmail
        : (abs.correspondingEmail || "");
      const cleanEmail = String(rawEmail).trim().toLowerCase();
      const cleanName = abs.correspondingName || (ms && ms.correspondingName && ms.correspondingName !== "[Author View Only]" ? ms.correspondingName : "") || cleanEmail;
      const coAuthors = abs.coAuthors || (ms ? ms.coAuthors : "") || "";
      const deadline = (ms && ms.deadlineDate) || (book ? (ms ? book.manuscriptDeadline : book.abstractDeadline) : "") || "";
      const canOneClick = Boolean(ms && ms.status !== "INVITATION_WITHDRAWN" && abs.status !== "ABSTRACT_REJECTED");

      items.push({
        recipientKey: "AUTH::" + bCode + "::" + (ms ? ms.manuscriptId : abs.abstractId),
        recipientType: "AUTHOR",
        categoryKey: categoryKey,
        bookCode: bCode,
        bookTitle: book ? book.title : bCode,
        submissionId: (ms && ms.submissionId) || abs.submissionId || "",
        abstractId: abs.abstractId || "",
        manuscriptId: ms ? ms.manuscriptId : "",
        reviewId: "",
        name: cleanName,
        email: cleanEmail,
        hasValidEmail: cleanEmail.indexOf("@") !== -1,
        coAuthors: coAuthors,
        coAuthorEmails: extractEmailsJs(coAuthors),
        chapterTitle: (ms && ms.chapterTitle) || abs.chapterTitle || "",
        statusRaw: statusRaw,
        statusLabel: formatBulkStatusLabelJs(statusRaw),
        deadline: formatDateDisplay(deadline) || "TBA",
        canOneClickLink: canOneClick
      });
    });

    // Include any manuscripts that don't have a matching abstract row in the view
    eligibleMs.forEach(function (ms) {
      if (usedMsIds[ms.manuscriptId]) return;
      const bCode = String(ms.bookCode || "").toUpperCase();
      const book = allowedBooks[bCode];
      const cleanEmail = (ms.correspondingEmail && ms.correspondingEmail.indexOf("@") !== -1)
        ? String(ms.correspondingEmail).trim().toLowerCase()
        : "";
      const cleanName = (ms.correspondingName && ms.correspondingName !== "[Author View Only]")
        ? ms.correspondingName
        : (cleanEmail || "[Email Hidden - COI]");
      items.push({
        recipientKey: "AUTH::" + bCode + "::" + ms.manuscriptId,
        recipientType: "AUTHOR",
        categoryKey: classifyManuscriptStatus(ms.status),
        bookCode: bCode,
        bookTitle: book ? book.title : bCode,
        submissionId: ms.submissionId || "",
        abstractId: ms.abstractId || "",
        manuscriptId: ms.manuscriptId,
        reviewId: "",
        name: cleanName,
        email: cleanEmail,
        hasValidEmail: cleanEmail.indexOf("@") !== -1,
        coAuthors: ms.coAuthors || "",
        coAuthorEmails: extractEmailsJs(ms.coAuthors || ""),
        chapterTitle: ms.chapterTitle || "",
        statusRaw: ms.status || "AWAITING_MANUSCRIPT",
        statusLabel: formatBulkStatusLabelJs(ms.status),
        deadline: formatDateDisplay(ms.deadlineDate || (book ? book.manuscriptDeadline : "")) || "TBA",
        canOneClickLink: ms.status !== "INVITATION_WITHDRAWN"
      });
    });

    // Peer Reviewers from eligible non-conflicted manuscripts
    eligibleMs.forEach(function (ms) {
      if (ms.hasConflict) return;
      const bCode = String(ms.bookCode || "").toUpperCase();
      const book = allowedBooks[bCode];
      (ms.reviews || []).forEach(function (rev) {
        const rSt = String(rev.status || "INVITED").toUpperCase();
        let cat = "REV_INVITED";
        if (rSt === "ACCEPTED_INVITE") cat = "REV_PENDING";
        else if (rSt === "COMPLETED") cat = "REV_COMPLETED";
        else if (rSt === "DECLINED_INVITE" || rSt === "WITHDRAWN") cat = "REV_CLOSED";

        const cleanEmail = String(rev.reviewerEmail || "").trim().toLowerCase();
        items.push({
          recipientKey: "REV::" + bCode + "::" + rev.reviewId,
          recipientType: "REVIEWER",
          categoryKey: cat,
          bookCode: bCode,
          bookTitle: book ? book.title : bCode,
          submissionId: ms.submissionId || "",
          abstractId: "",
          manuscriptId: ms.manuscriptId,
          reviewId: rev.reviewId,
          name: rev.reviewerName || cleanEmail,
          email: cleanEmail,
          hasValidEmail: cleanEmail.indexOf("@") !== -1,
          coAuthors: "",
          coAuthorEmails: [],
          chapterTitle: ms.chapterTitle || "",
          statusRaw: rSt,
          statusLabel: formatBulkStatusLabelJs(rSt),
          deadline: formatDateDisplay(rev.dueDate) || "TBA",
          canOneClickLink: rSt === "INVITED" || rSt === "ACCEPTED_INVITE"
        });
      });
    });

    items.sort(function (a, b) {
      if (a.recipientType !== b.recipientType) return a.recipientType === "AUTHOR" ? -1 : 1;
      const bkCmp = naturalCompare(a.bookCode, b.bookCode);
      if (bkCmp !== 0) return bkCmp;
      return naturalCompare(a.submissionId, b.submissionId);
    });

    return items;
  }

  function resolveBulkRecipientCc(item, bm) {
    const primary = String(item.email || "").trim().toLowerCase();
    const pool = [];
    if (bm.ccEmails) {
      extractEmailsJs(bm.ccEmails).forEach(function (e) { pool.push(e); });
    }
    if (item.recipientType === "AUTHOR" && bm.ccCoAuthors && item.coAuthorEmails && item.coAuthorEmails.length) {
      item.coAuthorEmails.forEach(function (e) { pool.push(e); });
    }
    if (bm.ccBookTeam) {
      const bk = getBookByCode(item.bookCode);
      if (bk) {
        (bk.leadEditorEmails || []).forEach(function (e) { pool.push(String(e).trim().toLowerCase()); });
        (bk.coEditorEmails || []).forEach(function (e) { pool.push(String(e).trim().toLowerCase()); });
      }
    }
    return pool.filter(function (e, idx) {
      return e && e !== primary && pool.indexOf(e) === idx;
    });
  }

  function computeBulkSelectionSummary(directory, bm) {
    const rawSelected = directory.filter(function (item) {
      return Boolean(bm.checkedKeys[item.recipientKey]) && item.hasValidEmail;
    });

    const seenEmails = {};
    let duplicateEmailRows = 0;
    const dedupedList = [];
    rawSelected.forEach(function (item) {
      if (seenEmails[item.email]) {
        duplicateEmailRows++;
      } else {
        seenEmails[item.email] = true;
        dedupedList.push(item);
      }
    });

    const effectiveTargets = bm.dedupeByEmail ? dedupedList : rawSelected;
    let estimatedQuotaCost = 0;
    let totalCcCount = 0;
    effectiveTargets.forEach(function (item) {
      const ccList = resolveBulkRecipientCc(item, bm);
      totalCcCount += ccList.length;
      estimatedQuotaCost += 1 + ccList.length;
    });

    return {
      rawSelected: rawSelected,
      effectiveTargets: effectiveTargets,
      uniqueEmailCount: Object.keys(seenEmails).length,
      duplicateEmailRows: duplicateEmailRows,
      totalCcCount: totalCcCount,
      estimatedQuotaCost: estimatedQuotaCost
    };
  }

  function getVisibleBulkRecipients(directory, bm) {
    const activeCatKeys = Object.keys(bm.activeCategories).filter(function (k) { return Boolean(bm.activeCategories[k]); });
    const q = (bm.search || "").toLowerCase().trim();

    return directory.filter(function (item) {
      if (!bm.showAllRecipients && activeCatKeys.length > 0) {
        if (!bm.activeCategories[item.categoryKey] && !bm.checkedKeys[item.recipientKey]) return false;
      } else if (!bm.showAllRecipients && activeCatKeys.length === 0) {
        // Show manually checked items if any, otherwise prompt user to tick a category or "Show all"
        if (!bm.checkedKeys[item.recipientKey]) return false;
      }
      if (!q) return true;
      const hay = [item.submissionId, item.bookCode, item.name, item.email, item.chapterTitle, item.statusLabel, item.recipientType].join(" ").toLowerCase();
      return hay.indexOf(q) !== -1;
    });
  }

  function renderBulkMailView(container) {
    const bm = state.bulkMail;
    const directory = buildBulkMailDirectory();

    // Prune any checkedKeys no longer in current directory
    const validKeySet = {};
    directory.forEach(function (item) { validKeySet[item.recipientKey] = true; });
    Object.keys(bm.checkedKeys).forEach(function (k) {
      if (!validKeySet[k]) delete bm.checkedKeys[k];
    });

    const byCat = {};
    directory.forEach(function (item) {
      if (!byCat[item.categoryKey]) byCat[item.categoryKey] = [];
      byCat[item.categoryKey].push(item);
    });

    const dupInfo = detectClientDuplicateSet(state.abstracts);
    const dupBannerHtml = (dupInfo.extraRows > 0 && isAdminOrLead())
      ? [
          '<div class="alert-warning-bar">',
          '  <div><strong>Duplicate Abstract Rows Detected (' + dupInfo.extraRows + '):</strong> Bulk Mailing automatically deduplicates by Submission ID so invited authors are not emailed as unreviewed. You can also clean those extra rows permanently.</div>',
          '  <button type="button" class="btn btn-sm" id="bulkOpenDupBtn">Review Duplicates</button>',
          '</div>'
        ].join("")
      : "";

    const activeVolLabel = state.selectedBookCode
      ? ("Volume: " + esc(state.selectedBookCode))
      : "All Accessible Volumes";
    const quotaRemaining = state.systemHealth ? Number(state.systemHealth.remainingEmailQuota || 0) : 0;

    // Build Category Tickbox Grid
    const catGridHtml = '<div class="bulk-cat-grid">' + BULK_CATEGORY_GROUPS.map(function (grp) {
      const grpItemsHtml = grp.items.map(function (cat) {
        const list = (byCat[cat.key] || []).filter(function (x) { return x.hasValidEmail; });
        const total = list.length;
        const checkedInCat = list.filter(function (x) { return Boolean(bm.checkedKeys[x.recipientKey]); }).length;
        const allChecked = total > 0 && checkedInCat === total;
        const partial = checkedInCat > 0 && checkedInCat < total;
        const itemCls = "bulk-cat-item" + (allChecked ? " is-checked" : (partial ? " is-partial" : "")) + (total === 0 ? " is-empty" : "");
        const countLabel = partial ? (checkedInCat + "/" + total) : String(total);
        return [
          '<label class="' + itemCls + '" data-bulk-cat-label="' + cat.key + '">',
          '  <span class="bulk-cat-left">',
          '    <input type="checkbox" data-bulk-cat="' + cat.key + '"' + (allChecked ? ' checked' : '') + (total === 0 ? ' disabled' : '') + '>',
          '    <span class="bulk-cat-text">',
          '      <span class="bulk-cat-name">' + esc(cat.label) + '</span>',
          '      <span class="bulk-cat-hint">' + esc(cat.hint) + '</span>',
          '    </span>',
          '  </span>',
          '  <span class="bulk-cat-count tone-' + cat.tone + '" data-bulk-cat-count="' + cat.key + '">' + esc(countLabel) + '</span>',
          '</label>'
        ].join("");
      }).join("");

      return [
        '<div class="bulk-cat-group">',
        '  <div class="bulk-cat-group-head">',
        '    <span class="bulk-cat-group-title">' + esc(grp.title) + '</span>',
        '    <span class="flex-row" style="gap:0.45rem;">',
        '      <button type="button" class="bulk-link-btn" data-bulk-grp-all="' + grp.id + '">Tick all</button>',
        '      <span class="muted" style="font-size:0.7rem;">&middot;</span>',
        '      <button type="button" class="bulk-link-btn" data-bulk-grp-none="' + grp.id + '">Clear</button>',
        '    </span>',
        '  </div>',
        grpItemsHtml,
        '</div>'
      ].join("");
    }).join("") + '</div>';

    // Template Dropdown Options (Starters + Saved Sheet Templates)
    const tplOptionsHtml = [
      '<option value="">-- Choose a starter or saved template --</option>',
      '<optgroup label="Quick Starters">',
      BULK_STARTER_PRESETS.map(function (p) {
        return '<option value="PRESET::' + esc(p.id) + '"' + (bm.templateSelection === ("PRESET::" + p.id) ? " selected" : "") + '>' + esc(p.label) + '</option>';
      }).join(""),
      '</optgroup>',
      state.templates.length > 0
        ? '<optgroup label="Saved Email Templates">' + state.templates.map(function (t, idx) {
            const val = "TPL::" + idx;
            return '<option value="' + val + '"' + (bm.templateSelection === val ? " selected" : "") + '>' + esc(t.templateKey + " [" + t.bookCode + "]") + '</option>';
          }).join("") + '</optgroup>'
        : ''
    ].join("");

    const placeholders = [
      "{{AUTHOR_NAME}}", "{{BOOK_TITLE}}", "{{BOOK_CODE}}", "{{SUBMISSION_ID}}",
      "{{CHAPTER_TITLE}}", "{{STATUS}}", "{{DEADLINE}}", "{{ACTION_URL}}", "{{PORTAL_URL}}"
    ];
    const chipsHtml = placeholders.map(function (p) {
      return '<button type="button" class="chip-btn" data-bulk-ph="' + esc(p) + '">' + esc(p) + '</button>';
    }).join("");

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header">',
      '    <div>',
      '      <h2 class="panel-title">Bulk Mailing &mdash; Step 1: Choose Recipients</h2>',
      '      <div class="muted" style="font-size:0.82rem;margin-top:0.15rem;">Tick any combination of author or reviewer status groups below, then fine-tune individual recipients in the checklist.</div>',
      '    </div>',
      '    <div class="flex-row">',
      '      <span class="badge badge-blue">' + activeVolLabel + '</span>',
      '      <span class="badge badge-inverted" id="bulkHeaderSelBadge">0 Selected</span>',
      '      <button type="button" class="btn btn-sm" id="bulkRefreshBtn">Refresh List</button>',
      '    </div>',
      '  </div>',
      '  <div class="panel-body">',
      dupBannerHtml,
      '    <div class="bulk-preset-bar">',
      '      <span class="bulk-preset-label">Quick Tick:</span>',
      '      <button type="button" class="btn btn-sm" data-bulk-preset="NOT_REVIEWED">Not Reviewed (Abstracts + Manuscripts)</button>',
      '      <button type="button" class="btn btn-sm" data-bulk-preset="AWAITING_ACTION">Awaiting Upload / Revision</button>',
      '      <button type="button" class="btn btn-sm" data-bulk-preset="ACCEPTED">Accepted Chapters</button>',
      '      <button type="button" class="btn btn-sm" data-bulk-preset="WITHDRAWN">Withdrawn</button>',
      '      <button type="button" class="btn btn-sm" data-bulk-preset="ALL_AUTHORS">All Authors</button>',
      '      <button type="button" class="btn btn-sm" data-bulk-preset="PENDING_REVIEWERS">Pending Reviewers</button>',
      '      <button type="button" class="btn btn-sm" data-bulk-preset="CLEAR_ALL">Clear All</button>',
      '    </div>',
      catGridHtml,
      '    <div class="filter-bar">',
      '      <input type="search" id="bulkSearchInput" placeholder="Filter checklist by ID, author/reviewer name, email, title, or status..." value="' + esc(bm.search || "") + '">',
      '      <div class="flex-row">',
      '        <label style="display:inline-flex;align-items:center;gap:0.35rem;cursor:pointer;font-size:0.82rem;margin:0;">',
      '          <input type="checkbox" id="bulkShowAllChk"' + (bm.showAllRecipients ? ' checked' : '') + ' style="width:auto;margin:0;"> Show all recipients (' + directory.length + ')',
      '        </label>',
      '        <button type="button" class="btn btn-sm" id="bulkTickShownBtn">Tick Shown</button>',
      '        <button type="button" class="btn btn-sm" id="bulkUntickShownBtn">Untick Shown</button>',
      '        <span class="muted" id="bulkListSummary"></span>',
      '      </div>',
      '    </div>',
      '    <div class="table-wrap bulk-recipient-wrap">',
      '      <table class="data-table">',
      '        <thead><tr>',
      '          <th class="bulk-checkbox-cell"><input type="checkbox" id="bulkMasterChk" title="Tick / untick all shown"></th>',
      '          <th>ID / Role</th>',
      '          <th>Recipient</th>',
      '          <th>Chapter Title</th>',
      '          <th>Current Status</th>',
      '        </tr></thead>',
      '        <tbody id="bulkRecipientTbody"></tbody>',
      '      </table>',
      '    </div>',
      '  </div>',
      '</div>',

      '<div class="panel">',
      '  <div class="panel-header">',
      '    <h2 class="panel-title">Step 2: Compose, Preview &amp; Send</h2>',
      '    <span class="badge">Gmail Quota Remaining: <strong id="bulkQuotaHeaderVal" style="margin-left:0.25rem;">' + esc(quotaRemaining) + '</strong>/day</span>',
      '  </div>',
      '  <div class="panel-body">',
      '    <div class="tpl-split">',
      '      <div>',
      '        <div class="field">',
      '          <label>Load Starter or Saved Template (Optional)</label>',
      '          <div class="flex-row">',
      '            <select id="bulkTplSelect" style="flex:1;">' + tplOptionsHtml + '</select>',
      '            <button type="button" class="btn" id="bulkApplyTplBtn">Apply Template</button>',
      '          </div>',
      '        </div>',
      '        <div class="field"><label>Email Subject</label><input type="text" id="bulkSubject" placeholder="[{{BOOK_CODE}}] Editorial Update: {{BOOK_TITLE}}" value="' + esc(bm.subject || "") + '"></div>',
      '        <div class="field"><label>Click a placeholder chip to insert into Subject or Message Body:</label><div class="chip-bar">' + chipsHtml + '</div></div>',
      '        <div class="field"><label>Message Body</label><textarea id="bulkBody" rows="11" placeholder="Dear {{AUTHOR_NAME}},\n\nWrite your message here...">' + esc(bm.body || "") + '</textarea></div>',
      '        <div class="subcard" style="padding:0.75rem 0.9rem;margin-bottom:0.85rem;">',
      '          <div style="margin-bottom:0.55rem;">',
      '            <label style="display:inline-flex;align-items:center;gap:0.4rem;cursor:pointer;font-size:0.83rem;font-weight:600;margin:0;">',
      '              <input type="checkbox" id="bulkDedupeEmailChk"' + (bm.dedupeByEmail ? ' checked' : '') + ' style="width:auto;margin:0;">',
      '              Send at most 1 email per unique email address',
      '            </label>',
      '            <div class="muted" id="bulkDedupeHint" style="font-size:0.77rem;margin-top:0.15rem;"></div>',
      '          </div>',
      '          <div style="border-top:1px solid #e2e8f0;padding-top:0.55rem;">',
      '            <label style="display:block;font-size:0.82rem;font-weight:600;margin-bottom:0.3rem;">CC / Copy Additional Recipients (Optional &mdash; each CC uses 1 Gmail quota)</label>',
      '            <input type="text" id="bulkCcEmails" placeholder="coeditor@uni.edu, assistant@uni.edu (comma or semicolon separated)" value="' + esc(bm.ccEmails || "") + '">',
      '            <div class="flex-row" style="margin-top:0.45rem;gap:1rem;font-size:0.81rem;">',
      '              <label style="display:inline-flex;align-items:center;gap:0.35rem;cursor:pointer;margin:0;"><input type="checkbox" id="bulkCcCoAuthors"' + (bm.ccCoAuthors ? ' checked' : '') + ' style="width:auto;margin:0;"> Auto-CC listed Co-Author email(s)</label>',
      '              <label style="display:inline-flex;align-items:center;gap:0.35rem;cursor:pointer;margin:0;"><input type="checkbox" id="bulkCcBookTeam"' + (bm.ccBookTeam ? ' checked' : '') + ' style="width:auto;margin:0;"> Auto-CC Volume Editors (Lead &amp; Co-Editors)</label>',
      '            </div>',
      '          </div>',
      '        </div>',
      '        <div class="bulk-quota-strip" id="bulkQuotaStrip"></div>',
      '        <div class="flex-row">',
      '          <button type="button" class="btn btn-primary" id="bulkReviewSendBtn">Review &amp; Send</button>',
      '          <button type="button" class="btn" id="bulkTestEmailBtn">Send Test Email to Myself (' + esc(state.user.email) + ')</button>',
      '        </div>',
      '        <div id="bulkConfirmSlot"></div>',
      '        <div id="bulkProgressSlot"></div>',
      '        <div id="bulkReportSlot"></div>',
      '      </div>',
      '      <div>',
      '        <div class="subcard" style="margin-bottom:0;">',
      '          <div class="flex-row" style="justify-content:space-between;">',
      '            <strong>Live Per-Recipient Email Preview</strong>',
      '            <span class="muted" id="bulkPreviewCountLabel" style="font-size:0.78rem;"></span>',
      '          </div>',
      '          <div class="bulk-preview-nav" id="bulkPreviewNav"></div>',
      '          <div class="email-preview-frame" id="bulkLivePreviewFrame"></div>',
      '          <div id="bulkActionUrlNote" style="margin-top:0.65rem;"></div>',
      '        </div>',
      '      </div>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    // ---- In-Place Dynamic Updaters (Zero Focus Loss) ----
    const syncCategoryCheckboxes = function () {
      BULK_CATEGORY_GROUPS.forEach(function (grp) {
        grp.items.forEach(function (cat) {
          const list = (byCat[cat.key] || []).filter(function (x) { return x.hasValidEmail; });
          const total = list.length;
          const checkedCount = list.filter(function (x) { return Boolean(bm.checkedKeys[x.recipientKey]); }).length;
          const cb = container.querySelector('input[data-bulk-cat="' + cat.key + '"]');
          const lbl = container.querySelector('[data-bulk-cat-label="' + cat.key + '"]');
          const cnt = container.querySelector('[data-bulk-cat-count="' + cat.key + '"]');
          if (cb) {
            cb.checked = total > 0 && checkedCount === total;
            cb.indeterminate = checkedCount > 0 && checkedCount < total;
          }
          if (lbl) {
            lbl.classList.toggle("is-checked", total > 0 && checkedCount === total);
            lbl.classList.toggle("is-partial", checkedCount > 0 && checkedCount < total);
          }
          if (cnt) {
            cnt.textContent = (checkedCount > 0 && checkedCount < total) ? (checkedCount + "/" + total) : String(total);
          }
        });
      });
    };

    const renderRecipientTable = function () {
      const tbody = document.getElementById("bulkRecipientTbody");
      const masterChk = document.getElementById("bulkMasterChk");
      const summaryEl = document.getElementById("bulkListSummary");
      if (!tbody) return;

      const visible = getVisibleBulkRecipients(directory, bm);
      const validVisible = visible.filter(function (x) { return x.hasValidEmail; });
      const checkedVisible = validVisible.filter(function (x) { return Boolean(bm.checkedKeys[x.recipientKey]); });

      if (masterChk) {
        masterChk.disabled = validVisible.length === 0;
        masterChk.checked = validVisible.length > 0 && checkedVisible.length === validVisible.length;
        masterChk.indeterminate = checkedVisible.length > 0 && checkedVisible.length < validVisible.length;
      }

      const selInfo = computeBulkSelectionSummary(directory, bm);
      const headerBadge = document.getElementById("bulkHeaderSelBadge");
      if (headerBadge) {
        headerBadge.textContent = selInfo.effectiveTargets.length + " Selected";
      }
      if (summaryEl) {
        summaryEl.textContent = "Showing " + visible.length + " · Selected " + selInfo.effectiveTargets.length + " (" + selInfo.uniqueEmailCount + " unique email" + (selInfo.uniqueEmailCount === 1 ? "" : "s") + ")";
      }

      if (visible.length === 0) {
        const msg = directory.length === 0
          ? "No submissions or reviewers found in the currently selected volume."
          : (bm.search
              ? "No recipients match your search filter."
              : "Tick one or more status boxes above — or check \"Show all recipients\" to hand-pick individuals.");
        tbody.innerHTML = '<tr><td colspan="5" class="muted" style="text-align:center;padding:1.25rem;">' + esc(msg) + '</td></tr>';
        return;
      }

      tbody.innerHTML = visible.map(function (item) {
        const isChecked = Boolean(bm.checkedKeys[item.recipientKey]) && item.hasValidEmail;
        const roleBadge = item.recipientType === "REVIEWER"
          ? '<span class="badge badge-outline">Reviewer</span>'
          : '<span class="badge badge-blue">Author</span>';
        const coHint = (item.recipientType === "AUTHOR" && item.coAuthorEmails.length > 0)
          ? '<br><span class="muted" style="font-size:0.74rem;">+' + item.coAuthorEmails.length + ' co-author email(s)</span>'
          : '';
        const emailCell = item.hasValidEmail
          ? '<span class="mono muted">' + esc(item.email) + '</span>'
          : '<span class="badge badge-red">No valid email</span>';
        return [
          '<tr class="' + (isChecked ? 'bulk-row-checked' : '') + '">',
          '  <td class="bulk-checkbox-cell"><input type="checkbox" data-bulk-row="' + esc(item.recipientKey) + '"' + (isChecked ? ' checked' : '') + (!item.hasValidEmail || bm.isSending ? ' disabled' : '') + '></td>',
          '  <td class="mono"><strong>' + esc(item.submissionId || "—") + '</strong><br><span class="muted">' + esc(item.bookCode) + '</span> ' + roleBadge + '</td>',
          '  <td><strong>' + esc(item.name) + '</strong><br>' + emailCell + coHint + '</td>',
          '  <td>' + esc(item.chapterTitle || "—") + '</td>',
          '  <td>' + statusBadge(item.statusRaw) + '</td>',
          '</tr>'
        ].join("");
      }).join("");

      Array.from(tbody.querySelectorAll("input[data-bulk-row]")).forEach(function (cb) {
        cb.onchange = function () {
          const key = cb.getAttribute("data-bulk-row");
          if (cb.checked) bm.checkedKeys[key] = true;
          else delete bm.checkedKeys[key];
          bm.showConfirm = false;
          syncCategoryCheckboxes();
          renderRecipientTable();
          updateComposeMetaAndPreview();
        };
      });
    };

    const renderConfirmBox = function (selInfo) {
      const slot = document.getElementById("bulkConfirmSlot");
      if (!slot) return;
      if (!bm.showConfirm || bm.isSending) {
        slot.innerHTML = "";
        return;
      }

      const targets = selInfo.effectiveTargets;
      const quotaNow = state.systemHealth ? Number(state.systemHealth.remainingEmailQuota || 0) : 0;
      const overQuota = selInfo.estimatedQuotaCost > quotaNow;

      // Summarize breakdown by category
      const catCounts = {};
      const catLabels = {};
      BULK_CATEGORY_GROUPS.forEach(function (g) {
        g.items.forEach(function (c) { catLabels[c.key] = c.label; });
      });
      targets.forEach(function (t) {
        catCounts[t.categoryKey] = (catCounts[t.categoryKey] || 0) + 1;
      });
      const breakdownHtml = Object.keys(catCounts).map(function (k) {
        return '<span class="badge" style="margin:0.15rem 0.25rem 0.15rem 0;">' + esc(catLabels[k] || k) + ': ' + catCounts[k] + '</span>';
      }).join("");

      slot.innerHTML = [
        '<div class="confirm-box">',
        '  <strong>Confirm Bulk Mailing</strong>',
        '  <div style="margin-top:0.35rem;">You are about to send <strong>' + targets.length + ' personalized email(s)</strong> (estimated Gmail quota cost: <strong>' + selInfo.estimatedQuotaCost + '</strong> including ' + selInfo.totalCcCount + ' CC recipient(s)).</div>',
        '  <div style="margin-top:0.35rem;">' + breakdownHtml + '</div>',
        overQuota
          ? '  <div style="margin-top:0.45rem;color:#991b1b;font-weight:600;">Quota Notice: Estimated recipients (' + selInfo.estimatedQuotaCost + ') exceed remaining daily Gmail quota (' + quotaNow + '). Emails will stop safely when quota reaches 0 and any unsent recipients will be listed for retry.</div>'
          : '',
        '  <div class="flex-row mt-1">',
        '    <button type="button" class="btn btn-primary" id="bulkConfirmSendNowBtn">Confirm &amp; Send ' + targets.length + ' Email(s) Now</button>',
        '    <button type="button" class="btn" id="bulkCancelConfirmBtn">Cancel</button>',
        '  </div>',
        '</div>'
      ].join("");

      document.getElementById("bulkCancelConfirmBtn").onclick = function () {
        bm.showConfirm = false;
        renderConfirmBox(selInfo);
      };
      document.getElementById("bulkConfirmSendNowBtn").onclick = function () {
        executeBulkSend(targets);
      };
    };

    const renderProgressAndReport = function () {
      const progSlot = document.getElementById("bulkProgressSlot");
      const repSlot = document.getElementById("bulkReportSlot");
      if (progSlot) {
        if (bm.isSending && bm.progress) {
          const pct = bm.progress.total > 0 ? Math.round((bm.progress.done / bm.progress.total) * 100) : 0;
          progSlot.innerHTML = [
            '<div class="bulk-progress-box">',
            '  <div class="flex-row" style="justify-content:space-between;">',
            '    <strong><span class="inline-spinner"></span>Sending Batch ' + bm.progress.batchIndex + ' of ' + bm.progress.batchTotal + ' (' + bm.progress.done + ' / ' + bm.progress.total + ' processed)</strong>',
            '    <button type="button" class="btn btn-sm btn-danger" id="bulkStopSendBtn"' + (bm.cancelRequested ? ' disabled' : '') + '>' + (bm.cancelRequested ? 'Stopping after batch...' : 'Stop After Current Batch') + '</button>',
            '  </div>',
            '  <div class="quota-bar-track"><div class="quota-bar-fill" style="width:' + pct + '%;"></div></div>',
            '  <div class="muted" style="font-size:0.78rem;">Please keep this tab open until sending completes.</div>',
            '</div>'
          ].join("");
          const stopBtn = document.getElementById("bulkStopSendBtn");
          if (stopBtn) {
            stopBtn.onclick = function () {
              bm.cancelRequested = true;
              renderProgressAndReport();
            };
          }
        } else {
          progSlot.innerHTML = "";
        }
      }

      if (repSlot) {
        if (!bm.isSending && bm.lastReport) {
          const r = bm.lastReport;
          const unsentItems = (r.results || []).filter(function (x) { return x.status !== "SENT"; });
          const rowsHtml = (r.results || []).map(function (item) {
            let stBadge = '<span class="badge badge-green">SENT</span>';
            if (item.status === "SKIPPED_QUOTA") stBadge = '<span class="badge badge-amber">QUOTA SKIPPED</span>';
            else if (item.status === "NOT_SENT_CANCELLED") stBadge = '<span class="badge">STOPPED</span>';
            else if (item.status !== "SENT") stBadge = '<span class="badge badge-red">FAILED</span>';
            const detail = item.error || item.warning || (item.ccSent ? ("CC: " + item.ccSent) : "Delivered");
            return [
              '<tr>',
              '  <td class="mono">' + esc(item.submissionId || "—") + '</td>',
              '  <td>' + esc(item.name || "") + '<br><span class="mono muted">' + esc(item.email || "") + '</span></td>',
              '  <td>' + stBadge + '</td>',
              '  <td class="muted" style="font-size:0.78rem;">' + esc(detail) + '</td>',
              '</tr>'
            ].join("");
          }).join("");

          repSlot.innerHTML = [
            '<div class="subcard mt-1" style="margin-bottom:0;">',
            '  <div class="flex-row" style="justify-content:space-between;">',
            '    <strong>Last Bulk Mailing Report (' + esc(formatShortDateTime(r.completedAt)) + ')</strong>',
            '    <div class="flex-row">',
            '      <span class="badge badge-green">Sent: ' + r.sentCount + '</span>',
            r.skippedQuotaCount > 0 ? '      <span class="badge badge-amber">Quota Skipped: ' + r.skippedQuotaCount + '</span>' : '',
            r.failedCount > 0 ? '      <span class="badge badge-red">Failed: ' + r.failedCount + '</span>' : '',
            '    </div>',
            '  </div>',
            '  <div class="flex-row mt-1">',
            unsentItems.length > 0
              ? '    <button type="button" class="btn btn-sm btn-primary" id="bulkKeepUnsentBtn">Keep Only Unsent Selected (' + unsentItems.length + ')</button>'
              : '',
            '    <button type="button" class="btn btn-sm" id="bulkCopyReportBtn">Copy Delivery Report</button>',
            '    <button type="button" class="btn btn-sm" id="bulkClearReportBtn">Dismiss</button>',
            '  </div>',
            '  <div class="table-wrap bulk-report-wrap">',
            '    <table class="data-table"><thead><tr><th>ID</th><th>Recipient</th><th>Result</th><th>Details</th></tr></thead><tbody>' + rowsHtml + '</tbody></table>',
            '  </div>',
            '</div>'
          ].join("");

          const keepBtn = document.getElementById("bulkKeepUnsentBtn");
          if (keepBtn) {
            keepBtn.onclick = function () {
              const unsentSet = {};
              unsentItems.forEach(function (u) { if (u.recipientKey) unsentSet[u.recipientKey] = true; });
              bm.checkedKeys = unsentSet;
              bm.activeCategories = {};
              bm.showConfirm = false;
              syncCategoryCheckboxes();
              renderRecipientTable();
              updateComposeMetaAndPreview();
              toast("Kept only the " + unsentItems.length + " unsent recipient(s) selected.");
            };
          }
          const copyBtn = document.getElementById("bulkCopyReportBtn");
          if (copyBtn) {
            copyBtn.onclick = function () {
              const lines = [
                "LEVMS Bulk Mailing Report — " + formatShortDateTime(r.completedAt),
                "Subject: " + r.subject,
                "Sent: " + r.sentCount + " | Quota Skipped: " + r.skippedQuotaCount + " | Failed: " + r.failedCount,
                ""
              ].concat((r.results || []).map(function (x) {
                return [x.status, x.bookCode || "", x.submissionId || "", x.name || "", x.email || "", x.error || x.warning || ""].join("\t");
              }));
              copyToClipboard(lines.join("\n"), "Copied delivery report to clipboard.");
            };
          }
          const clearRepBtn = document.getElementById("bulkClearReportBtn");
          if (clearRepBtn) {
            clearRepBtn.onclick = function () {
              bm.lastReport = null;
              renderProgressAndReport();
            };
          }
        } else {
          repSlot.innerHTML = "";
        }
      }
    };

    const updateComposeMetaAndPreview = function () {
      const selInfo = computeBulkSelectionSummary(directory, bm);
      const targets = selInfo.effectiveTargets;
      const quotaNow = state.systemHealth ? Number(state.systemHealth.remainingEmailQuota || 0) : 0;

      const qHeaderEl = document.getElementById("bulkQuotaHeaderVal");
      if (qHeaderEl) qHeaderEl.textContent = String(quotaNow);

      const dedupeHint = document.getElementById("bulkDedupeHint");
      if (dedupeHint) {
        if (selInfo.duplicateEmailRows > 0) {
          dedupeHint.textContent = bm.dedupeByEmail
            ? ("Collapsed " + selInfo.duplicateEmailRows + " extra row(s) sharing an email address — sending 1 email per unique person.")
            : ("Note: " + selInfo.duplicateEmailRows + " selected row(s) share an email address with another selected row. Tick above to email each address only once.");
        } else {
          dedupeHint.textContent = "Useful for volume-wide announcements when an author has multiple chapters.";
        }
      }

      const quotaStrip = document.getElementById("bulkQuotaStrip");
      if (quotaStrip) {
        const overQuota = selInfo.estimatedQuotaCost > quotaNow;
        quotaStrip.className = "bulk-quota-strip" + (overQuota ? " is-warn" : "");
        quotaStrip.innerHTML = [
          '<span><strong>' + targets.length + '</strong> email(s) to send' + (selInfo.totalCcCount > 0 ? (' + <strong>' + selInfo.totalCcCount + '</strong> CC') : '') + '</span>',
          '<span>Estimated Quota Use: <strong>' + selInfo.estimatedQuotaCost + '</strong> / ' + quotaNow + ' remaining today' + (overQuota ? ' (Exceeds daily quota)' : '') + '</span>'
        ].join("");
      }

      const sendBtn = document.getElementById("bulkReviewSendBtn");
      if (sendBtn) {
        const ready = targets.length > 0 && bm.subject.trim() !== "" && bm.body.trim() !== "" && !bm.isSending;
        sendBtn.disabled = !ready;
        sendBtn.textContent = targets.length > 0
          ? ("Review & Send to " + targets.length + " Recipient" + (targets.length === 1 ? "" : "s"))
          : "Select Recipients to Send";
      }

      const testBtn = document.getElementById("bulkTestEmailBtn");
      if (testBtn) {
        testBtn.disabled = bm.subject.trim() === "" || bm.body.trim() === "" || bm.isSending;
      }

      // Live Per-Recipient Preview
      const previewCountEl = document.getElementById("bulkPreviewCountLabel");
      const previewNavEl = document.getElementById("bulkPreviewNav");
      const previewFrameEl = document.getElementById("bulkLivePreviewFrame");
      const actionNoteEl = document.getElementById("bulkActionUrlNote");

      if (bm.previewIdx >= targets.length) bm.previewIdx = 0;
      if (bm.previewIdx < 0) bm.previewIdx = 0;

      const sampleItem = targets[bm.previewIdx] || directory[0] || {
        recipientType: "AUTHOR",
        bookCode: state.selectedBookCode || (state.books[0] ? state.books[0].bookCode : "VOL"),
        bookTitle: (getBookByCode(state.selectedBookCode) || state.books[0] || { title: "Sample Edited Volume" }).title,
        submissionId: "SUB-01",
        name: "Dr. Sample Author",
        email: "author@university.edu",
        coAuthorEmails: [],
        chapterTitle: "Sample Chapter Title",
        statusLabel: "Accepted",
        deadline: "28/02/2027",
        canOneClickLink: true
      };

      const usingSampleFallback = targets.length === 0;
      if (previewCountEl) {
        previewCountEl.textContent = usingSampleFallback
          ? "Sample preview (no recipients ticked yet)"
          : ("Recipient " + (bm.previewIdx + 1) + " of " + targets.length);
      }

      if (previewNavEl) {
        if (targets.length > 1) {
          const opts = targets.map(function (t, i) {
            return '<option value="' + i + '"' + (i === bm.previewIdx ? ' selected' : '') + '>' + esc((t.submissionId ? t.submissionId + " — " : "") + t.name + " (" + t.email + ")") + '</option>';
          }).join("");
          previewNavEl.innerHTML = [
            '<button type="button" class="btn btn-sm" id="bulkPrevRecBtn" title="Previous recipient">&larr;</button>',
            '<select id="bulkPreviewRecSel">' + opts + '</select>',
            '<button type="button" class="btn btn-sm" id="bulkNextRecBtn" title="Next recipient">&rarr;</button>'
          ].join("");
          document.getElementById("bulkPrevRecBtn").onclick = function () {
            bm.previewIdx = (bm.previewIdx - 1 + targets.length) % targets.length;
            updateComposeMetaAndPreview();
          };
          document.getElementById("bulkNextRecBtn").onclick = function () {
            bm.previewIdx = (bm.previewIdx + 1) % targets.length;
            updateComposeMetaAndPreview();
          };
          document.getElementById("bulkPreviewRecSel").onchange = function (e) {
            bm.previewIdx = Number(e.target.value) || 0;
            updateComposeMetaAndPreview();
          };
        } else {
          previewNavEl.innerHTML = "";
        }
      }

      const bk = getBookByCode(sampleItem.bookCode) || state.books[0] || {
        bookCode: sampleItem.bookCode,
        title: sampleItem.bookTitle,
        senderName: "LEVMS Editorial Team",
        replyToEmail: state.user.email
      };
      const baseUrl = ((state.systemHealth && state.systemHealth.frontendUrl) || window.location.href.split("?")[0]).replace(/\/?$/, "/");
      const previewActionUrl = sampleItem.canOneClickLink
        ? (baseUrl + (sampleItem.recipientType === "REVIEWER" ? "?reviewToken=LIVE_ONE_CLICK_TOKEN" : "?authorToken=LIVE_ONE_CLICK_TOKEN"))
        : baseUrl;

      const vars = {
        AUTHOR_NAME: sampleItem.name,
        RECIPIENT_NAME: sampleItem.name,
        BOOK_TITLE: bk.title || sampleItem.bookTitle,
        BOOK_CODE: sampleItem.bookCode,
        SUBMISSION_ID: sampleItem.submissionId || "—",
        CHAPTER_TITLE: sampleItem.chapterTitle || "—",
        STATUS: sampleItem.statusLabel || "—",
        DEADLINE: sampleItem.deadline || "TBA",
        ACTION_URL: previewActionUrl,
        PORTAL_URL: baseUrl,
        EDITOR_COMMENTS: ""
      };

      const ccList = resolveBulkRecipientCc(sampleItem, bm);
      const renderedSubj = bm.subject.trim() ? interpolateJs(bm.subject, vars) : "(Enter a subject line to preview)";
      const renderedBody = bm.body.trim() ? interpolateJs(bm.body, vars) : "(Write your message on the left to see the personalized preview for each recipient.)";

      if (previewFrameEl) {
        previewFrameEl.innerHTML = [
          '<div class="email-preview-head">',
          '  <div><strong>From:</strong> ' + esc(bk.senderName || (bk.title + " Editorial Team")) + (bk.replyToEmail ? ' <span class="muted">(Reply-To: ' + esc(bk.replyToEmail) + ')</span>' : '') + '</div>',
          '  <div><strong>To:</strong> ' + esc(sampleItem.name) + ' &lt;' + esc(sampleItem.email) + '&gt;</div>',
          ccList.length > 0 ? '  <div><strong>CC:</strong> ' + esc(ccList.join(", ")) + '</div>' : '',
          '  <div><strong>Subject:</strong> ' + esc(renderedSubj) + '</div>',
          '</div>',
          '<div class="email-preview-body">' + esc(renderedBody) + '</div>'
        ].join("");
      }

      if (actionNoteEl) {
        const usesActionUrl = /\{\{\s*ACTION_URL\s*\}\}/i.test(bm.subject + "\n" + bm.body);
        if (usesActionUrl) {
          const nonLinkCount = targets.filter(function (t) { return !t.canOneClickLink; }).length;
          actionNoteEl.innerHTML = '<div class="callout" style="margin-bottom:0;font-size:0.8rem;"><strong>One-Click Link Behavior:</strong> Authors with active chapter invitations and pending reviewers receive their personal one-click link for <code>{{ACTION_URL}}</code>.' +
            (nonLinkCount > 0 ? (' The ' + nonLinkCount + ' abstract-stage/withdrawn/closed recipient(s) in your selection will receive the main portal URL instead.') : '') +
            '</div>';
        } else {
          actionNoteEl.innerHTML = "";
        }
      }

      renderConfirmBox(selInfo);
    };

    const executeBulkSend = async function (targets) {
      if (!targets.length || bm.isSending) return;
      const BATCH_SIZE = 10;
      bm.isSending = true;
      bm.cancelRequested = false;
      bm.showConfirm = false;
      bm.lastReport = null;
      bm.progress = {
        done: 0,
        total: targets.length,
        batchIndex: 0,
        batchTotal: Math.ceil(targets.length / BATCH_SIZE)
      };

      updateComposeMetaAndPreview();
      renderRecipientTable();
      renderProgressAndReport();

      const allResults = [];
      let totalSent = 0;
      let totalQuotaSkipped = 0;
      let totalFailed = 0;
      let quotaExhausted = false;
      let stoppedEarly = false;

      for (let start = 0; start < targets.length; start += BATCH_SIZE) {
        const batch = targets.slice(start, start + BATCH_SIZE);

        if (bm.cancelRequested) {
          stoppedEarly = true;
          batch.forEach(function (t) {
            allResults.push({
              recipientKey: t.recipientKey,
              email: t.email,
              name: t.name,
              submissionId: t.submissionId,
              bookCode: t.bookCode,
              status: "NOT_SENT_CANCELLED",
              error: "Stopped by editor before this batch."
            });
          });
          continue;
        }

        if (quotaExhausted) {
          batch.forEach(function (t) {
            totalQuotaSkipped++;
            allResults.push({
              recipientKey: t.recipientKey,
              email: t.email,
              name: t.name,
              submissionId: t.submissionId,
              bookCode: t.bookCode,
              status: "SKIPPED_QUOTA",
              error: "Daily Gmail quota reached (0 remaining)."
            });
          });
          continue;
        }

        bm.progress.batchIndex = Math.floor(start / BATCH_SIZE) + 1;
        renderProgressAndReport();

        const payloadRecipients = batch.map(function (t) {
          return {
            recipientKey: t.recipientKey,
            recipientType: t.recipientType,
            bookCode: t.bookCode,
            abstractId: t.abstractId || "",
            manuscriptId: t.manuscriptId || "",
            reviewId: t.reviewId || ""
          };
        });

        try {
          const res = await window.LEVMS_API.call("sendBulkEmail", {
            subjectTemplate: bm.subject.trim(),
            bodyTemplate: bm.body.trim(),
            ccEmails: bm.ccEmails.trim(),
            ccCoAuthors: Boolean(bm.ccCoAuthors),
            ccBookTeam: Boolean(bm.ccBookTeam),
            recipients: payloadRecipients
          });
          (res.results || []).forEach(function (r) { allResults.push(r); });
          totalSent += Number(res.sentCount || 0);
          totalQuotaSkipped += Number(res.skippedQuotaCount || 0);
          totalFailed += Number(res.failedCount || 0);
          if (res.quotaExhausted) quotaExhausted = true;
          if (state.systemHealth && typeof res.remainingEmailQuota === "number") {
            state.systemHealth.remainingEmailQuota = res.remainingEmailQuota;
            persistSnapshot();
            renderNavigation();
          }
          bm.progress.done = Math.min(targets.length, start + batch.length);
          renderProgressAndReport();
        } catch (err) {
          const errMsg = err && err.message ? err.message : String(err);
          batch.forEach(function (t) {
            totalFailed++;
            allResults.push({
              recipientKey: t.recipientKey,
              email: t.email,
              name: t.name,
              submissionId: t.submissionId,
              bookCode: t.bookCode,
              status: "FAILED",
              error: errMsg
            });
          });
          // Mark any remaining batches stopped so we do not hammer a failing endpoint
          for (let rem = start + BATCH_SIZE; rem < targets.length; rem++) {
            const rt = targets[rem];
            allResults.push({
              recipientKey: rt.recipientKey,
              email: rt.email,
              name: rt.name,
              submissionId: rt.submissionId,
              bookCode: rt.bookCode,
              status: "NOT_SENT_CANCELLED",
              error: "Aborted after previous batch error."
            });
          }
          stoppedEarly = true;
          toast("Bulk send interrupted: " + errMsg, 7000);
          break;
        }
      }

      bm.isSending = false;
      bm.cancelRequested = false;
      bm.progress = null;
      bm.lastReport = {
        sentCount: totalSent,
        skippedQuotaCount: totalQuotaSkipped,
        failedCount: totalFailed,
        quotaExhausted: quotaExhausted,
        stoppedEarly: stoppedEarly,
        subject: bm.subject.trim(),
        completedAt: new Date().toISOString(),
        results: allResults
      };

      syncCategoryCheckboxes();
      renderRecipientTable();
      updateComposeMetaAndPreview();
      renderProgressAndReport();

      toast("Bulk mailing finished: " + totalSent + " sent" +
        (totalQuotaSkipped ? (", " + totalQuotaSkipped + " quota-skipped") : "") +
        (totalFailed ? (", " + totalFailed + " failed") : "") + ".", 7000);
    };

    // ---- Wire All Interactive Controls ----
    const dupBtn = document.getElementById("bulkOpenDupBtn");
    if (dupBtn) dupBtn.onclick = openDuplicateCleanupModal;

    const refreshBtn = document.getElementById("bulkRefreshBtn");
    if (refreshBtn) {
      refreshBtn.onclick = function (e) {
        withBtnBusy(e.currentTarget, "Refreshing...", async function () {
          try {
            await loadTabContent("bulkMail");
            renderAll();
            toast("Recipient list and Gmail quota refreshed.");
          } catch (err) { toast(err.message); }
        });
      };
    }

    // Category Tickboxes
    Array.from(container.querySelectorAll("input[data-bulk-cat]")).forEach(function (cb) {
      cb.onchange = function () {
        if (bm.isSending) { syncCategoryCheckboxes(); return; }
        const catKey = cb.getAttribute("data-bulk-cat");
        const list = (byCat[catKey] || []).filter(function (x) { return x.hasValidEmail; });
        if (cb.checked) {
          bm.activeCategories[catKey] = true;
          list.forEach(function (x) { bm.checkedKeys[x.recipientKey] = true; });
        } else {
          delete bm.activeCategories[catKey];
          list.forEach(function (x) { delete bm.checkedKeys[x.recipientKey]; });
        }
        bm.showConfirm = false;
        syncCategoryCheckboxes();
        renderRecipientTable();
        updateComposeMetaAndPreview();
      };
    });

    // Group-level "Tick all" / "Clear" links
    Array.from(container.querySelectorAll("[data-bulk-grp-all]")).forEach(function (btn) {
      btn.onclick = function () {
        if (bm.isSending) return;
        const gid = btn.getAttribute("data-bulk-grp-all");
        const grp = BULK_CATEGORY_GROUPS.find(function (g) { return g.id === gid; });
        if (!grp) return;
        grp.items.forEach(function (cat) {
          const list = (byCat[cat.key] || []).filter(function (x) { return x.hasValidEmail; });
          if (list.length > 0) {
            bm.activeCategories[cat.key] = true;
            list.forEach(function (x) { bm.checkedKeys[x.recipientKey] = true; });
          }
        });
        bm.showConfirm = false;
        syncCategoryCheckboxes();
        renderRecipientTable();
        updateComposeMetaAndPreview();
      };
    });

    Array.from(container.querySelectorAll("[data-bulk-grp-none]")).forEach(function (btn) {
      btn.onclick = function () {
        if (bm.isSending) return;
        const gid = btn.getAttribute("data-bulk-grp-none");
        const grp = BULK_CATEGORY_GROUPS.find(function (g) { return g.id === gid; });
        if (!grp) return;
        grp.items.forEach(function (cat) {
          delete bm.activeCategories[cat.key];
          (byCat[cat.key] || []).forEach(function (x) { delete bm.checkedKeys[x.recipientKey]; });
        });
        bm.showConfirm = false;
        syncCategoryCheckboxes();
        renderRecipientTable();
        updateComposeMetaAndPreview();
      };
    });

    // Quick-Tick Presets
    const PRESET_MAP = {
      NOT_REVIEWED: ["ABS_NOT_REVIEWED", "MS_NOT_REVIEWED"],
      AWAITING_ACTION: ["MS_AWAITING_UPLOAD", "MS_REVISION_REQUESTED"],
      ACCEPTED: ["MS_ACCEPTED"],
      WITHDRAWN: ["WITHDRAWN"],
      ALL_AUTHORS: [
        "ABS_NOT_REVIEWED", "ABS_UNDER_TRIAGE", "ABS_REJECTED", "WITHDRAWN",
        "MS_AWAITING_UPLOAD", "MS_NOT_REVIEWED", "MS_UNDER_REVIEW",
        "MS_REVIEWS_COMPLETED", "MS_REVISION_REQUESTED", "MS_ACCEPTED", "MS_REJECTED"
      ],
      PENDING_REVIEWERS: ["REV_INVITED", "REV_PENDING"],
      CLEAR_ALL: []
    };

    Array.from(container.querySelectorAll("[data-bulk-preset]")).forEach(function (btn) {
      btn.onclick = function () {
        if (bm.isSending) return;
        const presetId = btn.getAttribute("data-bulk-preset");
        const cats = PRESET_MAP[presetId] || [];
        bm.activeCategories = {};
        bm.checkedKeys = {};
        cats.forEach(function (cKey) {
          const list = (byCat[cKey] || []).filter(function (x) { return x.hasValidEmail; });
          if (list.length > 0) {
            bm.activeCategories[cKey] = true;
            list.forEach(function (x) { bm.checkedKeys[x.recipientKey] = true; });
          }
        });
        bm.showConfirm = false;
        bm.previewIdx = 0;
        syncCategoryCheckboxes();
        renderRecipientTable();
        updateComposeMetaAndPreview();
      };
    });

    // Search, Show All & Master Checklist Controls
    document.getElementById("bulkSearchInput").oninput = function (e) {
      bm.search = e.target.value;
      renderRecipientTable();
    };
    document.getElementById("bulkShowAllChk").onchange = function (e) {
      bm.showAllRecipients = e.target.checked;
      renderRecipientTable();
    };

    const setAllShown = function (flag) {
      if (bm.isSending) return;
      const visible = getVisibleBulkRecipients(directory, bm);
      visible.forEach(function (item) {
        if (!item.hasValidEmail) return;
        if (flag) bm.checkedKeys[item.recipientKey] = true;
        else delete bm.checkedKeys[item.recipientKey];
      });
      bm.showConfirm = false;
      syncCategoryCheckboxes();
      renderRecipientTable();
      updateComposeMetaAndPreview();
    };

    document.getElementById("bulkMasterChk").onchange = function (e) { setAllShown(e.target.checked); };
    document.getElementById("bulkTickShownBtn").onclick = function () { setAllShown(true); };
    document.getElementById("bulkUntickShownBtn").onclick = function () { setAllShown(false); };

    // Compose Controls
    const subjEl = document.getElementById("bulkSubject");
    const bodyEl = document.getElementById("bulkBody");
    const tplSelEl = document.getElementById("bulkTplSelect");

    subjEl.onfocus = function () { bm.lastFocusedField = "bulkSubject"; };
    bodyEl.onfocus = function () { bm.lastFocusedField = "bulkBody"; };
    subjEl.oninput = function () { bm.subject = subjEl.value; bm.showConfirm = false; updateComposeMetaAndPreview(); };
    bodyEl.oninput = function () { bm.body = bodyEl.value; bm.showConfirm = false; updateComposeMetaAndPreview(); };

    document.getElementById("bulkApplyTplBtn").onclick = function () {
      if (bm.isSending) return;
      const val = tplSelEl.value;
      if (!val) { toast("Choose a starter or saved template first."); return; }
      bm.templateSelection = val;
      if (val.indexOf("PRESET::") === 0) {
        const pid = val.slice(8);
        const preset = BULK_STARTER_PRESETS.find(function (p) { return p.id === pid; });
        if (preset) {
          bm.subject = preset.subject;
          bm.body = preset.body;
        }
      } else if (val.indexOf("TPL::") === 0) {
        const idx = Number(val.slice(5));
        const tpl = state.templates[idx];
        if (tpl) {
          bm.subject = tpl.subjectTemplate || "";
          bm.body = tpl.bodyTemplate || "";
        }
      }
      subjEl.value = bm.subject;
      bodyEl.value = bm.body;
      bm.showConfirm = false;
      updateComposeMetaAndPreview();
      toast("Template loaded into composer.");
    };

    Array.from(container.querySelectorAll("[data-bulk-ph]")).forEach(function (chip) {
      chip.onclick = function () {
        const ph = chip.getAttribute("data-bulk-ph");
        const targetEl = bm.lastFocusedField === "bulkSubject" ? subjEl : bodyEl;
        const start = targetEl.selectionStart !== null ? targetEl.selectionStart : targetEl.value.length;
        const end = targetEl.selectionEnd !== null ? targetEl.selectionEnd : targetEl.value.length;
        targetEl.value = targetEl.value.slice(0, start) + ph + targetEl.value.slice(end);
        targetEl.focus();
        targetEl.setSelectionRange(start + ph.length, start + ph.length);
        bm.subject = subjEl.value;
        bm.body = bodyEl.value;
        bm.showConfirm = false;
        updateComposeMetaAndPreview();
      };
    });

    document.getElementById("bulkDedupeEmailChk").onchange = function (e) {
      bm.dedupeByEmail = e.target.checked;
      bm.showConfirm = false;
      renderRecipientTable();
      updateComposeMetaAndPreview();
    };
    document.getElementById("bulkCcEmails").oninput = function (e) {
      bm.ccEmails = e.target.value;
      bm.showConfirm = false;
      updateComposeMetaAndPreview();
    };
    document.getElementById("bulkCcCoAuthors").onchange = function (e) {
      bm.ccCoAuthors = e.target.checked;
      bm.showConfirm = false;
      updateComposeMetaAndPreview();
    };
    document.getElementById("bulkCcBookTeam").onchange = function (e) {
      bm.ccBookTeam = e.target.checked;
      bm.showConfirm = false;
      updateComposeMetaAndPreview();
    };

    document.getElementById("bulkReviewSendBtn").onclick = function () {
      const selInfo = computeBulkSelectionSummary(directory, bm);
      if (selInfo.effectiveTargets.length === 0) { toast("Tick at least one recipient first."); return; }
      if (!bm.subject.trim() || !bm.body.trim()) { toast("Enter both a subject and message body."); return; }
      bm.showConfirm = true;
      renderConfirmBox(selInfo);
    };

    document.getElementById("bulkTestEmailBtn").onclick = function (e) {
      if (!bm.subject.trim() || !bm.body.trim()) { toast("Enter a subject and message body first."); return; }
      const selInfo = computeBulkSelectionSummary(directory, bm);
      const sample = selInfo.effectiveTargets[bm.previewIdx] || directory[0] || null;
      withBtnBusy(e.currentTarget, "Sending test...", async function () {
        try {
          const res = await window.LEVMS_API.call("sendTestEmailTemplate", {
            templateKey: "BULK_MAIL_TEST",
            bookCode: (sample && sample.bookCode) || state.selectedBookCode,
            subjectTemplate: bm.subject.trim(),
            bodyTemplate: bm.body.trim(),
            previewVars: sample ? {
              AUTHOR_NAME: sample.name,
              BOOK_TITLE: sample.bookTitle,
              BOOK_CODE: sample.bookCode,
              SUBMISSION_ID: sample.submissionId,
              CHAPTER_TITLE: sample.chapterTitle,
              STATUS: sample.statusLabel,
              DEADLINE: sample.deadline
            } : null
          });
          if (state.systemHealth && typeof res.remainingEmailQuota === "number") {
            state.systemHealth.remainingEmailQuota = res.remainingEmailQuota;
            persistSnapshot();
            renderNavigation();
            updateComposeMetaAndPreview();
          }
          toast(res.message, 6500);
        } catch (err) { toast(err.message, 6500); }
      });
    };

    // Initial render of dynamic sections
    syncCategoryCheckboxes();
    renderRecipientTable();
    updateComposeMetaAndPreview();
    renderProgressAndReport();
  }

  // ---- 7. SYSTEM DIAGNOSTICS & LIVE AUDIT LOG VIEW ----
  function renderSystemAndActivityView(container) {
    const h = state.systemHealth || {};
    const quota = Number(h.remainingEmailQuota || 0);
    const quotaPct = Math.max(0, Math.min(100, quota)); // Standard personal Gmail quota is 100/day
    const dupCount = Number(h.duplicateAbstractCount || 0);

    const qLog = (state.auditSearch || "").toLowerCase().trim();
    const filteredLog = (state.auditLog || []).filter(function (e) {
      if (!qLog) return true;
      return [e.timestamp, e.actorEmail, e.action, e.targetId, e.bookCode, e.summary].join(" ").toLowerCase().indexOf(qLog) !== -1;
    });

    const logRows = !state.loadedTabs.system
      ? '<tr><td colspan="5" class="muted"><span class="inline-spinner"></span> Loading live audit log...</td></tr>'
      : (filteredLog.length === 0
          ? '<tr><td colspan="5" class="muted">No audit log entries match the current filter.</td></tr>'
          : filteredLog.map(function (e) {
              return [
                '<tr>',
                '  <td class="mono muted" style="white-space:nowrap;">' + esc(formatShortDateTime(e.timestamp)) + '</td>',
                '  <td><span class="badge badge-blue">' + esc(e.action) + '</span></td>',
                '  <td class="mono">' + esc(e.targetId || "—") + (e.bookCode ? '<br><span class="muted">' + esc(e.bookCode) + '</span>' : '') + '</td>',
                '  <td class="muted">' + esc(e.actorEmail) + '</td>',
                '  <td>' + esc(e.summary || "—") + '</td>',
                '</tr>'
              ].join("");
            }).join(""));

    container.innerHTML = [
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Live System Connection &amp; Database Hygiene</h2><span class="badge badge-inverted">' + esc(h.version || "v2.5") + '</span></div>',
      '  <div class="panel-body">',
      '    <div class="form-grid">',
      '      <div class="subcard" style="margin-bottom:0;">',
      '        <strong>Active Master Database (Google Sheet)</strong>',
      '        <div class="mt-1"><strong>Name:</strong> ' + esc(h.spreadsheetName || "Connected Master Sheet") + '</div>',
      '        <div class="mono muted" style="word-break:break-all;margin-top:0.2rem;">ID: ' + esc(h.spreadsheetId || "—") + '</div>',
      '        <div class="muted" style="margin-top:0.2rem;">Timezone: ' + esc(h.scriptTimezone || "—") + '</div>',
      '        <div class="flex-row mt-1">',
      h.spreadsheetUrl ? '          <a class="btn btn-primary btn-sm" href="' + esc(h.spreadsheetUrl) + '" target="_blank" rel="noopener">Open Active Google Sheet &nearr;</a>' : '',
      h.driveFolderUrl ? '          <a class="btn btn-sm" href="' + esc(h.driveFolderUrl) + '" target="_blank" rel="noopener">Open Drive Storage &nearr;</a>' : '',
      '        </div>',
      '      </div>',
      '      <div class="subcard" style="margin-bottom:0;">',
      '        <strong>Daily Gmail Quota &amp; Maintenance</strong>',
      '        <div class="mt-1"><strong>' + esc(quota) + '</strong> automated emails remaining today</div>',
      '        <div class="quota-bar-track"><div class="quota-bar-fill" style="width:' + quotaPct + '%;"></div></div>',
      '        <div class="mt-1"><strong>Untouched Duplicate Abstracts:</strong> ' + (dupCount > 0 ? '<span class="badge badge-amber">' + dupCount + ' found</span>' : '<span class="badge badge-green">0 duplicates</span>') + '</div>',
      '        <div class="flex-row mt-1">',
      '          <button type="button" class="btn btn-sm' + (dupCount > 0 ? ' btn-primary' : '') + '" id="sysDupScanBtn">Scan &amp; Clean Duplicate Abstracts</button>',
      '          <button type="button" class="btn btn-sm" id="sysRefreshBtn">Refresh Diagnostics</button>',
      '        </div>',
      '      </div>',
      '    </div>',
      '  </div>',
      '</div>',
      '<div class="panel">',
      '  <div class="panel-header"><h2 class="panel-title">Live Editorial Activity Log (AuditLog)</h2><span class="badge">' + filteredLog.length + ' entries</span></div>',
      '  <div class="panel-body">',
      '    <div class="filter-bar">',
      '      <input type="search" id="auditSearchInput" placeholder="Filter by action, SUB-ID, email, or summary..." value="' + esc(state.auditSearch || "") + '">',
      '      <span class="muted">Newest actions from your active Google Sheet appear at the top.</span>',
      '    </div>',
      '    <div class="table-wrap" style="max-height:520px;overflow-y:auto;">',
      '      <table class="data-table"><thead><tr><th>Timestamp</th><th>Action</th><th>Target / Vol</th><th>Actor</th><th>Summary</th></tr></thead><tbody>' + logRows + '</tbody></table>',
      '    </div>',
      '  </div>',
      '</div>'
    ].join("\n");

    document.getElementById("sysDupScanBtn").onclick = openDuplicateCleanupModal;
    document.getElementById("sysRefreshBtn").onclick = function (e) {
      withBtnBusy(e.currentTarget, "Refreshing...", async function () {
        await loadTabContent("system");
        renderAll();
        toast("Diagnostics & audit log refreshed.");
      });
    };
    document.getElementById("auditSearchInput").oninput = function (e) {
      state.auditSearch = e.target.value;
      renderSystemAndActivityView(container);
      const inp = document.getElementById("auditSearchInput");
      if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
    };
  }

  // ---- 8. ONE-CLICK TOKENIZED REVIEWER PORTAL (?reviewToken=...) ----
  async function loadOneClickReviewerWorkspace() {
    document.getElementById("subBar").classList.add("hidden");
    const main = document.getElementById("mainWorkspace");
    main.innerHTML = '<div class="panel"><div class="panel-body"><span class="inline-spinner"></span> Loading peer review workspace...</div></div>';
    try {
      const res = await window.LEVMS_API.call("getReviewerPortalByToken", { reviewToken: state.reviewToken });
      const a = res.assignment;
      state.reviewerAssignment = a;

      const sharedFiles = a.sharedFiles || [];
      const filesBoxHtml = sharedFiles.length > 0
        ? '<div class="subcard"><strong>Released Review Files (Anonymized)</strong><div class="file-list-grid mt-1">' +
          sharedFiles.map(function (f) {
            return '<div class="file-card"><div><strong>' + esc(f.categoryLabel) + '</strong>' + renderWordCountBadge(f.wordCount) + '<br><span class="mono muted">' + esc(f.fileName) + '</span></div>' +
              '<button type="button" class="btn btn-primary btn-sm" data-rev-dl="' + esc(f.fileId) + '">Download</button></div>';
          }).join("") + '</div></div>'
        : (a.hasManuscriptFile
            ? '<div class="mb-1"><button class="btn btn-primary" data-rev-dl="">Download Anonymized Manuscript (.docx)</button></div>'
            : '<div class="subcard"><span class="badge badge-outline">No review files released yet</span></div>');

      const customCriteriaHtml = (a.reviewFormSchema || []).map(function (field) {
        const prev = (a.existingResponses && a.existingResponses[field.id]) || "";
        return '<div class="field"><label>' + esc(field.label) + (field.required !== false ? ' *' : '') + '</label><textarea data-crit-id="' + esc(field.id) + '"' + (field.required !== false ? ' required' : '') + '>' + esc(prev) + '</textarea></div>';
      }).join("");

      main.innerHTML = [
        '<div class="panel">',
        '  <div class="panel-header"><h2 class="panel-title">Double-Blind Peer Reviewer Workspace</h2><span class="badge badge-blue">One-Click Access</span></div>',
        '  <div class="panel-body">',
        '    <div class="mb-1"><strong>Edited Volume:</strong> ' + esc(a.bookTitle) + ' (' + esc(a.bookCode) + ') &middot; <strong>Manuscript ID:</strong> ' + esc(a.submissionId) + ' (Round ' + esc(a.round) + ')</div>',
        '    <div class="mb-1"><strong>Chapter Title:</strong> ' + esc(a.chapterTitle) + ' &middot; <strong>Due Date:</strong> ' + esc(a.dueDate || "As agreed") + '</div>',
        '    <div class="abstract-reader" style="max-height:320px;">' + renderStructuredAbstractHtml(a.abstractText) + '</div>',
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
        '      <button type="submit" class="btn btn-primary" id="revSubmitBtn">Submit Completed Peer Review</button>',
        '    </form>',
        '  </div>',
        '</div>'
      ].join("\n");

      document.getElementById("revAcceptBtn").onclick = function (e) {
        withBtnBusy(e.currentTarget, "Accepting...", async function () {
          const r = await window.LEVMS_API.call("respondReviewerInvite", { reviewToken: state.reviewToken, response: "ACCEPTED_INVITE" });
          document.getElementById("revStatusBadge").innerHTML = statusBadge(r.status);
          toast("Thank you for accepting this review invitation.");
        });
      };
      document.getElementById("revDeclineBtn").onclick = function (e) {
        withBtnBusy(e.currentTarget, "Updating...", async function () {
          const r = await window.LEVMS_API.call("respondReviewerInvite", { reviewToken: state.reviewToken, response: "DECLINED_INVITE" });
          document.getElementById("revStatusBadge").innerHTML = statusBadge(r.status);
          toast("Invitation marked as declined. Thank you for letting the editors know.");
        });
      };
      Array.from(main.querySelectorAll("[data-rev-dl]")).forEach(function (btn) {
        btn.onclick = function () {
          withBtnBusy(btn, "Downloading...", async function () {
            try {
              const dl = await window.LEVMS_API.call("downloadManuscriptProxy", {
                reviewToken: state.reviewToken,
                fileId: btn.getAttribute("data-rev-dl")
              });
              window.LEVMS_DOCX.triggerBase64Download(dl.fileBase64, dl.fileName, dl.mimeType);
            } catch (err) { toast(err.message); }
          });
        };
      });

      document.getElementById("peerReviewSubmitForm").onsubmit = function (e) {
        e.preventDefault();
        const responses = {};
        Array.from(main.querySelectorAll("[data-crit-id]")).forEach(function (el) {
          responses[el.getAttribute("data-crit-id")] = el.value;
        });
        withBtnBusy(document.getElementById("revSubmitBtn"), "Submitting review...", async function () {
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
          } catch (err) { toast(err.message, 6000); }
        });
      };
    } catch (err) {
      main.innerHTML = '<div class="panel"><div class="panel-header"><h2 class="panel-title">Reviewer Link Error</h2></div><div class="panel-body"><p>' + esc(err.message) + '</p></div></div>';
    }
  }

  // ---- 9. ONE-CLICK TOKENIZED AUTHOR SUBMISSION WORKSPACE (?authorToken=...) ----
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
      const reviewSchema = m.reviewFormSchema || [];
      const hasAnonAlready = activeFiles.some(function (f) {
        return f.category === "ANONYMOUS_MANUSCRIPT" && Number(f.round) === Number(m.currentRound);
      });

      const filesSectionHtml = activeFiles.length === 0
        ? '<div class="subcard"><span class="badge badge-amber">Awaiting Chapter File Upload (Round ' + esc(m.currentRound) + ')</span></div>'
        : '<div class="subcard"><strong>Uploaded Files on Record (Round ' + esc(m.currentRound) + ')</strong><div class="file-list-grid mt-1">' +
          activeFiles.map(function (f) {
            const visBadge = f.confidential
              ? '<span class="badge badge-lock">Confidential &mdash; Editors Only</span>'
              : '<span class="badge badge-blue">Double-Blind Scrubbed (' + esc(f.versionLabel) + ')</span>';
            return [
              '<div class="file-card">',
              '  <div><strong>' + esc(f.categoryLabel) + '</strong><br>' + visBadge + renderWordCountBadge(f.wordCount) + '<br><span class="mono muted">' + esc(f.fileName) + '</span></div>',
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
            return '<div class="mt-1" style="border-top:1px solid #e2e8f0;padding-top:0.6rem;"><strong>' + esc(r.reviewerName) + ' (Round ' + esc(r.round) + ')</strong> ' + statusBadge(r.recommendation) +
              renderRubricResponsesHtml(r.formResponses, reviewSchema) +
              '<div class="mt-1"><strong>Summary Comments:</strong><p style="white-space:pre-wrap;margin:0.3rem 0 0 0;">' + esc(r.commentsToAuthor || "—") + '</p></div></div>';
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
        '      <strong>Welcome, ' + esc(m.correspondingName) + '!</strong> Upload your chapter submission files directly below &mdash; no password or sign-in is required. ',
        '      To monitor peer-review status later, you can revisit this link anytime or sign in at <a href="' + esc(cleanPortalPath) + '">' + esc(cleanPortalPath) + '</a> using <strong>' + esc(m.correspondingEmail) + '</strong>.',
        '    </div>',
        '    <div class="mb-1"><strong>Edited Volume:</strong> ' + esc(m.bookTitle) + ' (<code>' + esc(m.bookCode) + '</code>) &middot; <strong>Chapter ID:</strong> <span class="mono"><strong>' + esc(m.submissionId) + '</strong></span> (Round ' + esc(m.currentRound) + ')</div>',
        '    <div class="mb-1"><strong>Chapter Title:</strong> ' + esc(m.chapterTitle) + ' &middot; <strong>Status:</strong> ' + statusBadge(m.status) + (m.deadlineDate ? ' &middot; <strong>Due Date:</strong> ' + esc(formatDateDisplay(m.deadlineDate)) : '') + '</div>',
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
        '          <div class="muted mb-1">Sent directly to reviewers &mdash; ensure no author names appear in the text.</div>',
        '          <input type="file" id="tokUpAnonDocx" accept=".docx">',
        '          <div id="tokUpWordCount" class="mt-1"></div>',
        '        </div>',
        '        <div class="upload-slot confidential">',
        '          <label><strong>2. Title Page &amp; Author Details (.docx / .pdf)</strong></label>',
        '          <div class="muted mb-1">Locked to Volume Editors only &mdash; never released to peer reviewers.</div>',
        '          <input type="file" id="tokUpTitlePage" accept=".docx,.pdf">',
        '        </div>',
        '        <div class="upload-slot">',
        '          <label><strong>3. Figures, Tables &amp; Appendices (Optional)</strong></label>',
        '          <div class="muted mb-1">Optional supplementary files (.docx, .pdf, .xlsx, .png, .zip) &mdash; ensure anonymized.</div>',
        '          <input type="file" id="tokUpFigures" accept=".docx,.pdf,.xlsx,.csv,.png,.jpg,.zip">',
        '        </div>',
        '        <div class="upload-slot">',
        '          <label><strong>4. Anonymized Response to Reviewers (Round 2+)</strong></label>',
        '          <div class="muted mb-1">For revised submissions (.docx / .pdf) &mdash; shared with reviewers.</div>',
        '          <input type="file" id="tokUpResponse" accept=".docx,.pdf">',
        '        </div>',
        '      </div>',
        '      <div class="field"><label style="display:flex;gap:0.45rem;align-items:center;"><input type="checkbox" id="tokDeclBlind" checked style="width:auto;"> I confirm that the Anonymous Manuscript, Figures, and Response Letter contain no identifying author names or metadata.</label></div>',
        '      <div class="field"><label style="display:flex;gap:0.45rem;align-items:center;"><input type="checkbox" id="tokDeclEthics" checked style="width:auto;"> I confirm institutional ethics approval, conflict-of-interest disclosures, and third-party copyright permissions where applicable.</label></div>',
        '      <div class="field"><label>Generative AI Tools Disclosure (Optional &mdash; or enter "None")</label><input type="text" id="tokDeclAi" value="' + esc((m.declarations && m.declarations.aiDisclosure) || "") + '" placeholder="None used, or specify AI language-editing/research tool usage..."></div>',
        '      <button type="button" class="btn btn-primary" id="tokUploadPackageBtn">Scrub &amp; Submit Chapter Package</button>',
        '    </div>',
        '  </div>',
        '</div>'
      ].join("\n");

      wireLiveWordCountPreview("tokUpAnonDocx", "tokUpWordCount");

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
            } catch (err) { toast(err.message); }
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
        if (picked.length === 0) { toast("Please select at least one file to upload."); return; }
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
